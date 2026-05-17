from fastapi import FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from pymongo import MongoClient, ASCENDING, DESCENDING
from pymongo.errors import DuplicateKeyError
from dotenv import load_dotenv
from bson import ObjectId
from pydantic import BaseModel, Field
from typing import Optional, List
import pandas as pd
import json
import os
import re
import random
from datetime import datetime

# ─────────────────────────────────────────────
# Bootstrap
# ─────────────────────────────────────────────
load_dotenv()

app = FastAPI(
    title="Matshwao MobiQuiz API",
    description="Road-signs quiz API for Botswana driving tests",
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# ─────────────────────────────────────────────
# MongoDB
# ─────────────────────────────────────────────
MONGO_URI = os.getenv("MONGO_URI")
client = MongoClient(MONGO_URI)
db = client["matshwao_db"]

questions_col   = db["questions"]
users_col       = db["users"]
savedtests_col  = db["savedtests"]
userlogs_col    = db["userlogs"]
drivingschools_col = db["drivingschools"]

# ─────────────────────────────────────────────
# Helper – parse image URL embedded in question text
# ─────────────────────────────────────────────
IMG_PATTERN = re.compile(r'"img\s*=\s*(https?://\S+)"')

def _extract_img(text: str):
    """Pull the image URL out of question text, return (clean_text, url|None)."""
    if not isinstance(text, str):
        return text, None
    m = IMG_PATTERN.search(text)
    if m:
        url = m.group(1)
        clean = IMG_PATTERN.sub("", text).strip()
        return clean, url
    return text, None

def _clean_row(row: dict, category: str, quiz_date: str) -> dict:
    """Normalise one spreadsheet row into a question document."""
    question_text = row.get("Question", "")
    question_text, img_url = _extract_img(question_text)

    # The answer column is sometimes 'Answer', sometimes 'Answar'
    answer = row.get("Answer", row.get("Answar"))

    return {
        "question": question_text,
        "image_url": img_url,
        "option_1": row.get("Option 1"),
        "option_2": row.get("Option 2"),
        "option_3": row.get("Option 3"),
        "option_4": row.get("Option 4"),
        "answer": int(answer) if pd.notna(answer) else None,
        "reason": row.get("Reason for Answar") if pd.notna(row.get("Reason for Answar", float("nan"))) else None,
        "category": category,
        "quiz_date": quiz_date,           # e.g. "4_Dec"
        "is_mock_exam": category == "Mock Exam",
    }

# ─────────────────────────────────────────────
# Pydantic models
# ─────────────────────────────────────────────
class UserCreate(BaseModel):
    mobile_number: str
    username: str
    password: str
    gender: Optional[str] = None
    mobile_network: Optional[str] = None
    user_type: str = "FrontEndUser"

class UserUpdate(BaseModel):
    username: Optional[str] = None
    password: Optional[str] = None
    gender: Optional[str] = None
    mobile_network: Optional[str] = None
    account_status: Optional[str] = None
    logged_in: Optional[str] = None
    number_of_tests: Optional[str] = None

class TestResultCreate(BaseModel):
    user_phone: str
    quiz_level_name: str
    score: int
    total_questions: int
    total_score: int

class AnswerSubmission(BaseModel):
    question_id: str
    selected_option: int   # 1-4

# ─────────────────────────────────────────────
# Utility
# ─────────────────────────────────────────────
def _doc(doc: dict) -> dict:
    """Convert ObjectId to string for JSON serialisation."""
    if doc and "_id" in doc:
        doc["_id"] = str(doc["_id"])
    return doc

QUIZ_FILES = {
    "4_Dec":  "MobiQuiz_4_Dec.xlsx",
    "6_Dec":  "MobiQuiz_6_Dec.xlsx",
    "11_Nov": "MobiQuiz_11_Nov.xlsx",
    "24_Nov": "MobiQuiz_24_Nov.xlsx",
    "25_Nov": "MobiQuiz_25_Nov.xlsx",
    "26_Nov": "MobiQuiz_26_Nov.xlsx",
    "27_Nov": "MobiQuiz_27_Nov.xlsx",
}

SKIP_SHEETS = {"Global"}  # metadata sheet, not questions

# ─────────────────────────────────────────────────────────────────
# ROOT
# ─────────────────────────────────────────────────────────────────
@app.get("/", tags=["Health"])
def home():
    return {"message": "Matshwao MobiQuiz API is running ✅"}

# ─────────────────────────────────────────────────────────────────
# SEED  –  POST /seed
# Loads all xlsx files + JSON into MongoDB (idempotent via upsert)
# ─────────────────────────────────────────────────────────────────
@app.post("/seed", tags=["Admin"])
def seed_database(
    data_dir: str = Query(".", description="Directory containing the xlsx & json files"),
    json_file: str = Query("matshwao-botswana-export.json"),
):
    """
    Parse every MobiQuiz xlsx workbook and the Firebase JSON export,
    then upsert everything into MongoDB.
    """
    # Normalise path — handles Windows backslashes and trailing slashes
    data_dir = os.path.normpath(data_dir.strip())

    if not os.path.isdir(data_dir):
        raise HTTPException(
            status_code=400,
            detail=f"Directory not found: '{data_dir}'. "
                   f"Use forward slashes or double backslashes, e.g. C:/path/to/data"
        )

    results = {"questions": 0, "users": 0, "savedtests": 0, "userlogs": 0, "drivingschools": 0}
    errors = []

    # ── Questions from xlsx ──────────────────────────────────────
    questions_col.create_index(
        [("question", ASCENDING), ("category", ASCENDING), ("quiz_date", ASCENDING)],
        unique=True,
    )

    for label, filename in QUIZ_FILES.items():
        path = os.path.join(data_dir, filename)
        if not os.path.exists(path):
            continue
        xl = pd.read_excel(path, sheet_name=None)
        for sheet_name, df in xl.items():
            if sheet_name in SKIP_SHEETS:
                continue
            df = df.dropna(subset=["Question"])
            for _, row in df.iterrows():
                doc = _clean_row(row.to_dict(), sheet_name, label)
                if not doc["question"]:
                    continue
                try:
                    questions_col.update_one(
                        {
                            "question": doc["question"],
                            "category": doc["category"],
                            "quiz_date": doc["quiz_date"],
                        },
                        {"$set": doc},
                        upsert=True,
                    )
                    results["questions"] += 1
                except Exception:
                    pass

    # ── Users / logs / tests / schools from JSON ─────────────────
    json_path = os.path.join(data_dir, json_file)
    if os.path.exists(json_path):
        with open(json_path) as f:
            export = json.load(f)

        # users  (key = mobile number)
        users_col.create_index("mobile_number", unique=True)
        for phone, u in export.get("users", {}).items():
            doc = {
                "mobile_number": phone,
                "username": u.get("username"),
                "password": u.get("password"),
                "gender": u.get("gender"),
                "mobile_network": u.get("mobile_Network"),
                "account_status": u.get("account_Status"),
                "activation": u.get("activation"),
                "activation_expiry": u.get("activation_Expiry"),
                "logged_in": u.get("loggedIn"),
                "number_of_tests": u.get("number_Of_Tests"),
                "user_type": u.get("user_Type"),
                "date_created": u.get("date"),
            }
            try:
                users_col.update_one({"mobile_number": phone}, {"$set": doc}, upsert=True)
                results["users"] += 1
            except Exception:
                pass

        # saved tests
        for phone, tests in export.get("savedtests", {}).items():
            for t in tests:
                doc = {
                    "user_phone": phone,
                    "quiz_level_name": t.get("quizlevelname"),
                    "score": t.get("score"),
                    "total_questions": t.get("totalNoQuestions"),
                    "total_score": t.get("total_score"),
                    "attempts": t.get("attempts"),
                    "date_of_quiz": t.get("dateofquiz"),
                }
                savedtests_col.insert_one(doc)
                results["savedtests"] += 1

        # user logs
        for log in export.get("userlogs", []):
            userlogs_col.insert_one(log)
            results["userlogs"] += 1

        # driving schools
        drivingschools_col.create_index("phone", unique=True)
        for phone, s in export.get("drivingschools", {}).items():
            doc = {
                "phone": phone,
                "company_name": s.get("mCompnayName"),
                "full_names": s.get("mFullNames"),
                "gender": s.get("mGender"),
                "location": s.get("mLocation"),
                "mobile_network": s.get("mMobileNetwork"),
                "url_pic": s.get("mUrlPic"),
                "ward": s.get("mWard"),
            }
            try:
                drivingschools_col.update_one({"phone": phone}, {"$set": doc}, upsert=True)
                results["drivingschools"] += 1
            except Exception:
                pass

    return {"status": "seeded", "counts": results}


# ─────────────────────────────────────────────────────────────────
# QUESTIONS
# ─────────────────────────────────────────────────────────────────
@app.get("/questions", tags=["Questions"])
def get_questions(
    category: Optional[str] = None,
    quiz_date: Optional[str] = None,
    is_mock_exam: Optional[bool] = None,
    has_image: Optional[bool] = None,
    limit: int = Query(20, le=100),
    skip: int = 0,
):
    """
    List questions with optional filters.

    - **category**: e.g. `Road signs`, `Mock Exam`, `Right of way`
    - **quiz_date**: e.g. `4_Dec`, `11_Nov`
    - **is_mock_exam**: `true` to return only mock-exam questions
    - **has_image**: `true` to return only questions that carry an image URL
    """
    query = {}
    if category:
        query["category"] = category
    if quiz_date:
        query["quiz_date"] = quiz_date
    if is_mock_exam is not None:
        query["is_mock_exam"] = is_mock_exam
    if has_image is not None:
        query["image_url"] = {"$ne": None} if has_image else None

    docs = list(questions_col.find(query, {"_id": 1, "question": 1, "image_url": 1,
                                           "option_1": 1, "option_2": 1, "option_3": 1,
                                           "option_4": 1, "answer": 1, "reason": 1, "category": 1, "quiz_date": 1,
                                           "is_mock_exam": 1})
                .skip(skip).limit(limit))
    return [_doc(d) for d in docs]


@app.get("/questions/categories", tags=["Questions"])
def list_categories():
    """Return all distinct question categories."""
    return {"categories": questions_col.distinct("category")}


@app.get("/questions/random", tags=["Questions"])
def random_questions(
    category: Optional[str] = None,
    count: int = Query(10, le=30),
):
    """
    Return `count` random questions, optionally filtered by category.
    Great for generating a practice test on the fly.
    """
    query = {}
    if category:
        query["category"] = category
    pipeline = [{"$match": query}, {"$sample": {"size": count}}]
    docs = list(questions_col.aggregate(pipeline))
    return [_doc(d) for d in docs]


@app.get("/questions/mock-exam", tags=["Questions"])
def mock_exam(quiz_date: Optional[str] = None):
    """Return a full 30-question mock exam (random if no date specified)."""
    query = {"is_mock_exam": True}
    if quiz_date:
        query["quiz_date"] = quiz_date
    pipeline = [{"$match": query}, {"$sample": {"size": 30}}]
    docs = list(questions_col.aggregate(pipeline))
    return [_doc(d) for d in docs]


@app.get("/questions/{question_id}", tags=["Questions"])
def get_question(question_id: str):
    """Fetch a single question by its MongoDB ObjectId."""
    try:
        doc = questions_col.find_one({"_id": ObjectId(question_id)})
    except Exception:
        raise HTTPException(status_code=400, detail="Invalid question_id format")
    if not doc:
        raise HTTPException(status_code=404, detail="Question not found")
    return _doc(doc)


@app.post("/questions/{question_id}/check", tags=["Questions"])
def check_answer(question_id: str, submission: AnswerSubmission):
    """
    Submit an answer for a question and get instant feedback.
    Returns whether the answer is correct and the explanation if available.
    """
    try:
        doc = questions_col.find_one({"_id": ObjectId(question_id)})
    except Exception:
        raise HTTPException(status_code=400, detail="Invalid question_id format")
    if not doc:
        raise HTTPException(status_code=404, detail="Question not found")

    correct = doc.get("answer")
    is_correct = submission.selected_option == correct
    return {
        "is_correct": is_correct,
        "correct_option": correct,
        "reason": doc.get("reason"),
    }


# ─────────────────────────────────────────────────────────────────
# USERS
# ─────────────────────────────────────────────────────────────────
@app.get("/users", tags=["Users"])
def list_users(limit: int = Query(20, le=100), skip: int = 0):
    """List all users (passwords excluded)."""
    docs = list(users_col.find({}, {"password": 0}).skip(skip).limit(limit))
    return [_doc(d) for d in docs]


@app.get("/users/{mobile_number}", tags=["Users"])
def get_user(mobile_number: str):
    """Fetch a user by mobile number."""
    doc = users_col.find_one({"mobile_number": mobile_number}, {"password": 0})
    if not doc:
        raise HTTPException(status_code=404, detail="User not found")
    return _doc(doc)


@app.post("/users", tags=["Users"])
def create_user(user: UserCreate):
    """Register a new user."""
    doc = {
        "mobile_number": user.mobile_number,
        "username": user.username,
        "password": user.password,
        "gender": user.gender,
        "mobile_network": user.mobile_network,
        "user_type": user.user_type,
        "account_status": "Active",
        "logged_in": "UserLoggedOut",
        "number_of_tests": "0",
        "date_created": datetime.utcnow().isoformat(),
    }
    try:
        result = users_col.insert_one(doc)
        return {"inserted_id": str(result.inserted_id), "mobile_number": user.mobile_number}
    except DuplicateKeyError:
        raise HTTPException(status_code=409, detail="Mobile number already registered")


@app.patch("/users/{mobile_number}", tags=["Users"])
def update_user(mobile_number: str, updates: UserUpdate):
    """Update a user's profile fields."""
    update_data = {k: v for k, v in updates.dict().items() if v is not None}
    if not update_data:
        raise HTTPException(status_code=400, detail="No fields to update")
    result = users_col.update_one({"mobile_number": mobile_number}, {"$set": update_data})
    if result.matched_count == 0:
        raise HTTPException(status_code=404, detail="User not found")
    return {"updated": True, "mobile_number": mobile_number}


@app.delete("/users/{mobile_number}", tags=["Users"])
def delete_user(mobile_number: str):
    """Delete a user account."""
    result = users_col.delete_one({"mobile_number": mobile_number})
    if result.deleted_count == 0:
        raise HTTPException(status_code=404, detail="User not found")
    return {"deleted": True, "mobile_number": mobile_number}


# ─────────────────────────────────────────────────────────────────
# AUTH (simple)
# ─────────────────────────────────────────────────────────────────
class LoginRequest(BaseModel):
    mobile_number: str
    password: str

@app.post("/auth/login", tags=["Auth"])
def login(creds: LoginRequest):
    """Validate credentials and mark user as logged in."""
    user = users_col.find_one({"mobile_number": creds.mobile_number})
    if not user or user.get("password") != creds.password:
        raise HTTPException(status_code=401, detail="Invalid credentials")
    users_col.update_one(
        {"mobile_number": creds.mobile_number},
        {"$set": {"logged_in": "UserLoggedIn"}},
    )
    return {"status": "logged_in", "username": user.get("username"), "user_type": user.get("user_type")}


@app.post("/auth/logout/{mobile_number}", tags=["Auth"])
def logout(mobile_number: str):
    """Mark a user as logged out."""
    result = users_col.update_one(
        {"mobile_number": mobile_number},
        {"$set": {"logged_in": "UserLoggedOut"}},
    )
    if result.matched_count == 0:
        raise HTTPException(status_code=404, detail="User not found")
    return {"status": "logged_out"}


# ─────────────────────────────────────────────────────────────────
# SAVED TESTS / RESULTS
# ─────────────────────────────────────────────────────────────────
@app.get("/results/{mobile_number}", tags=["Results"])
def get_user_results(mobile_number: str):
    """Fetch all saved test results for a user."""
    docs = list(savedtests_col.find(
        {"user_phone": mobile_number},
        {"_id": 0}
    ).sort("date_of_quiz", DESCENDING))
    return docs


@app.post("/results", tags=["Results"])
def save_result(result: TestResultCreate):
    """Save a completed test result for a user."""
    doc = {
        "user_phone": result.user_phone,
        "quiz_level_name": result.quiz_level_name,
        "score": result.score,
        "total_questions": result.total_questions,
        "total_score": result.total_score,
        "date_of_quiz": datetime.utcnow().strftime("%Y/%m/%d %H:%M:%S"),
        "attempts": 1,
    }
    # Increment attempts if the user already has a record for this level
    existing = savedtests_col.find_one(
        {"user_phone": result.user_phone, "quiz_level_name": result.quiz_level_name}
    )
    if existing:
        doc["attempts"] = existing.get("attempts", 1) + 1

    ins = savedtests_col.insert_one(doc)

    # Also bump number_of_tests on the user document
    users_col.update_one(
        {"mobile_number": result.user_phone},
        {"$inc": {"number_of_tests_int": 1}},
    )
    return {"inserted_id": str(ins.inserted_id)}


@app.get("/results/{mobile_number}/stats", tags=["Results"])
def user_stats(mobile_number: str):
    """
    Aggregate pass/fail stats per category for a given user.
    A score >= 75 % of total_questions is considered a pass.
    """
    pipeline = [
        {"$match": {"user_phone": mobile_number}},
        {"$addFields": {
            "passed": {"$gte": [
                {"$divide": ["$score", "$total_questions"]}, 0.75
            ]}
        }},
        {"$group": {
            "_id": "$quiz_level_name",
            "total_attempts": {"$sum": 1},
            "passes": {"$sum": {"$cond": ["$passed", 1, 0]}},
            "avg_score": {"$avg": "$score"},
            "best_score": {"$max": "$score"},
        }},
        {"$sort": {"_id": ASCENDING}},
    ]
    stats = list(savedtests_col.aggregate(pipeline))
    return {"mobile_number": mobile_number, "stats": stats}


# ─────────────────────────────────────────────────────────────────
# DRIVING SCHOOLS
# ─────────────────────────────────────────────────────────────────
@app.get("/driving-schools", tags=["Driving Schools"])
def list_driving_schools(location: Optional[str] = None, limit: int = Query(20, le=100)):
    """List registered driving schools, optionally filtered by location."""
    query = {}
    if location:
        query["location"] = {"$regex": location, "$options": "i"}
    docs = list(drivingschools_col.find(query).limit(limit))
    return [_doc(d) for d in docs]


@app.get("/driving-schools/{phone}", tags=["Driving Schools"])
def get_driving_school(phone: str):
    """Fetch a single driving school by phone number."""
    doc = drivingschools_col.find_one({"phone": phone})
    if not doc:
        raise HTTPException(status_code=404, detail="Driving school not found")
    return _doc(doc)


# ─────────────────────────────────────────────────────────────────
# USER LOGS
# ─────────────────────────────────────────────────────────────────
@app.get("/logs", tags=["Logs"])
def get_logs(
    mobile_number: Optional[str] = None,
    limit: int = Query(50, le=200),
    skip: int = 0,
):
    """Retrieve activity logs, optionally filtered by mobile number."""
    query = {}
    if mobile_number:
        query["mobile_Number"] = mobile_number
    docs = list(userlogs_col.find(query, {"_id": 0}).skip(skip).limit(limit))
    return docs


# ─────────────────────────────────────────────────────────────────
# LEADERBOARD
# ─────────────────────────────────────────────────────────────────
@app.get("/leaderboard", tags=["Leaderboard"])
def leaderboard(
    quiz_level: Optional[str] = None,
    top_n: int = Query(10, le=50),
):
    """
    Top users ranked by their best score in a given quiz category.
    If no category is given, ranks by overall total_score.
    """
    match = {}
    if quiz_level:
        match["quiz_level_name"] = quiz_level

    pipeline = [
        {"$match": match} if match else {"$match": {}},
        {"$group": {
            "_id": "$user_phone",
            "best_score": {"$max": "$score"},
            "total_score": {"$sum": "$total_score"},
            "attempts": {"$sum": 1},
        }},
        {"$sort": {"best_score": DESCENDING}},
        {"$limit": top_n},
        {"$lookup": {
            "from": "users",
            "localField": "_id",
            "foreignField": "mobile_number",
            "as": "user_info",
        }},
        {"$addFields": {
            "username": {"$arrayElemAt": ["$user_info.username", 0]},
        }},
        {"$project": {"user_info": 0}},
    ]

    leaders = list(savedtests_col.aggregate(pipeline))
    for i, doc in enumerate(leaders):
        doc["rank"] = i + 1
    return leaders
