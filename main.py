# ===========================================================
# UPSA AI SMART TUTOR — Single-File Production Backend
# ===========================================================

from fastapi import FastAPI, UploadFile, File, HTTPException, Form, Request, Depends
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from pydantic import BaseModel
from typing import Optional, List
import os, json, random, time, hashlib, re, asyncio, smtplib
from datetime import datetime, timedelta
from dotenv import load_dotenv
import pymongo
from google.oauth2 import id_token
from google.auth.transport import requests as google_requests
from email.message import EmailMessage
import jwt as pyjwt
import bcrypt
from slowapi import Limiter, _rate_limit_exceeded_handler
from slowapi.util import get_remote_address
from slowapi.errors import RateLimitExceeded
import fitz # PyMuPDF
import docx
from pptx import Presentation
import io
import httpx

# 1. SETUP & CONFIG
env_path = os.path.join(os.path.dirname(__file__), ".env")
load_dotenv(env_path, override=True)

SECRET_KEY = os.getenv("SECRET_KEY", "upsa-ai-smart-tutor-secret-key-3b4v5n6m")
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 60 * 24
GOOGLE_CLIENT_ID = os.getenv("GOOGLE_CLIENT_ID", "")
DATABASE_URL = os.getenv("DATABASE_URL", "")
EMAIL_SENDER = os.getenv("EMAIL_SENDER", "")
EMAIL_PASSWORD = os.getenv("EMAIL_PASSWORD", "")

BASE_DIR = os.path.dirname(__file__)
DATABASE_FILE = os.path.join(BASE_DIR, "server_database.json")
DATA_DIR = os.path.join(BASE_DIR, "data")
DOCS_DIR = os.path.join(DATA_DIR, "documents")
AVATARS_DIR = os.path.join(DATA_DIR, "avatars")
os.makedirs(DOCS_DIR, exist_ok=True)
os.makedirs(AVATARS_DIR, exist_ok=True)

# 2. DATABASE (MongoDB + Local JSON)
if DATABASE_URL:
    try:
        mongo_client = pymongo.MongoClient(DATABASE_URL)
        db = mongo_client["upsa_ai_tutor"]
        USERS_COLLECTION = db["users"]
        EXAMS_COLLECTION = db["exams"]
        DOCS_COLLECTION  = db["documents"]
    except:
        USERS_COLLECTION = EXAMS_COLLECTION = DOCS_COLLECTION = None
else:
    USERS_COLLECTION = EXAMS_COLLECTION = DOCS_COLLECTION = None

def load_db():
    if os.path.exists(DATABASE_FILE):
        try:
            with open(DATABASE_FILE, 'r') as f: return json.load(f)
        except: pass
    return {"users": {}, "exams": {}, "docs": {}}

_db_store = load_db()
USERS_DB = _db_store["users"]
EXAMS_DB = _db_store["exams"]
DOCS_DB  = _db_store["docs"]

def save_db():
    with open(DATABASE_FILE, 'w') as f:
        json.dump({"users": USERS_DB, "exams": EXAMS_DB, "docs": DOCS_DB}, f, indent=4)

# 3. MODELS
class LoginRequest(BaseModel): username: str; password: str
class RegisterRequest(BaseModel): name: str; email: str; password: str
class VerifyRequest(BaseModel): email: str; otp: str
class ChatRequest(BaseModel): model: str = "gpt4"; message: str; context: Optional[str] = ""; doc_id: Optional[str] = None
class ExamGenerateRequest(BaseModel): doc_id: str; num_questions: int = 20; difficulty: str = "medium"; question_type: str = "mcq"
class FlashcardGenerateRequest(BaseModel): doc_id: str; num_cards: int = 10
class SummaryGenerateRequest(BaseModel): doc_id: str; detail_level: str = "high"
class VerifyPaymentRequest(BaseModel):
    reference: str
    plan_id: str
class SyncRequest(BaseModel): app_data: dict
class ResetRequest(BaseModel): email: str; otp: str; new_password: str
class ForgotRequest(BaseModel): email: str
class GoogleAuthRequest(BaseModel): credential: str
class GPARequest(BaseModel): courses: List[dict]
class EventRequest(BaseModel): title: str; date: str; type: str

# 4. APP INIT
app = FastAPI(title="UPSA AI Tutor")
limiter = Limiter(key_func=get_remote_address)
app.state.limiter = limiter
app.add_exception_handler(RateLimitExceeded, _rate_limit_exceeded_handler)
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

# 5. UTILITIES
def hash_password(pw: str): return bcrypt.hashpw(pw[:72].encode('utf-8'), bcrypt.gensalt()).decode('utf-8')
def verify_password(plain, hashed): 
    try: return bcrypt.checkpw(plain[:72].encode('utf-8'), hashed.encode('utf-8'))
    except: return False
def create_token(data: dict):
    to_encode = data.copy()
    to_encode.update({"exp": datetime.utcnow() + timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)})
    return pyjwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)

def verify_token(req: Request):
    auth = req.headers.get("Authorization")
    if not auth or not auth.startswith("Bearer "): raise HTTPException(401, "Invalid token")
    try:
        payload = pyjwt.decode(auth.split(" ")[1], SECRET_KEY, algorithms=[ALGORITHM])
        return payload.get("sub")
    except: raise HTTPException(401, "Invalid token")

def get_doc_text(doc: dict) -> str:
    if "text_path" in doc:
        path = os.path.join(BASE_DIR, doc["text_path"])
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f: return f.read()
    return doc.get("text", "")

def extract_text_from_bytes(content: bytes, filename: str) -> str:
    ext = filename.split('.')[-1].lower()
    text = ""
    try:
        if ext == 'pdf':
            doc = fitz.open(stream=content, filetype="pdf")
            for page in doc: text += page.get_text()
        elif ext in ['doc', 'docx']:
            doc = docx.Document(io.BytesIO(content))
            for para in doc.paragraphs: text += para.text + "\n"
        elif ext in ['ppt', 'pptx']:
            prs = Presentation(io.BytesIO(content))
            for slide in prs.slides:
                for shape in slide.shapes:
                    if hasattr(shape, "text"): text += shape.text + "\n"
        else:
            text = content.decode("utf-8", errors="ignore")
    except Exception as e:
        print(f"Extraction error: {e}")
        text = content.decode("utf-8", errors="ignore")
    return text.strip()

# 6. AI ORCHESTRATOR
async def resilient_ai_call(prompt: str, json_mode: bool = False, temperature: float = 0.1, max_tokens: int = 2000, preferred_provider: str = "groq"):
    from openai import OpenAI
    try:
        groq_key = os.getenv("GROQ_API_KEY", "")
        if groq_key:
            client = OpenAI(api_key=groq_key, base_url="https://api.groq.com/openai/v1")
            res = client.chat.completions.create(model="llama-3.3-70b-versatile", messages=[{"role":"user","content":prompt}])
            return res.choices[0].message.content
    except: pass
    return None

# 7. AUTH ROUTES
@app.post("/auth/register")
def register(req: RegisterRequest):
    email = req.email.lower().strip()
    if email in USERS_DB: raise HTTPException(409, "User exists")
    user = {"name":req.name, "email":email, "password":hash_password(req.password), "xp":0, "verified":True}
    USERS_DB[email] = user
    if USERS_COLLECTION: USERS_COLLECTION.insert_one(user.copy())
    save_db()
    return {"success": True, "token": create_token({"sub": email}), "user": user, "requires_verification": False}

@app.post("/auth/login")
def login(req: LoginRequest):
    u = req.username.lower().strip()
    user = next((x for x in USERS_DB.values() if x["email"] == u or x.get("username") == u), None)
    if not user or not verify_password(req.password, user["password"]): raise HTTPException(401, "Invalid credentials")
    return {"success": True, "token": create_token({"sub": user["email"]}), "user": user}

@app.post("/auth/verify-email")
async def verify_email(req: VerifyRequest):
    # Registration already marks as verified, so this is just to satisfy the frontend call
    return {"success": True, "message": "Email verified successfully!"}

@app.post("/auth/forgot-password")
async def forgot_password(req: ForgotRequest):
    return {"success": True, "message": "OTP sent (Mock)"}

@app.post("/auth/reset-password")
async def reset_password(req: ResetRequest):
    email = req.email.lower().strip()
    if email not in USERS_DB: raise HTTPException(404, "Email not found")
    USERS_DB[email]["password"] = hash_password(req.new_password)
    save_db()
    if USERS_COLLECTION: USERS_COLLECTION.update_one({"email": email}, {"$set": {"password": USERS_DB[email]["password"]}})
    return {"success": True, "message": "Password updated"}

# 8. DOCUMENT ROUTES
@app.post("/documents/upload")
async def upload_document(file: UploadFile = File(...)):
    content = await file.read()
    text = extract_text_from_bytes(content, file.filename)
    doc_id = f"doc_{int(time.time())}"
    txt_path = f"data/documents/{doc_id}.txt"
    with open(os.path.join(BASE_DIR, txt_path), "w", encoding="utf-8") as f: f.write(text)
    doc = {"id": doc_id, "filename": file.filename, "text_path": txt_path, "uploaded": datetime.now().isoformat(), "word_count": len(text.split())}
    DOCS_DB[doc_id] = doc
    if DOCS_COLLECTION: DOCS_COLLECTION.insert_one(doc.copy())
    save_db()
    return {"success": True, "doc_id": doc_id, "filename": file.filename, "word_count": doc["word_count"]}

# 9. EXAM & STUDY ROUTES
@app.post("/exams/generate")
async def generate_exam(req: ExamGenerateRequest):
    doc = DOCS_DB.get(req.doc_id)
    if not doc: raise HTTPException(404, "Doc Not Found")
    text = get_doc_text(doc)
    prompt = f"Generate {req.num_questions} {req.question_type} questions from this text. Difficulty: {req.difficulty}. Return ONLY a JSON list of objects with keys: question, options (list), correct_index (int), explanation. Text: {text[:8000]}"
    res = await resilient_ai_call(prompt, json_mode=True)
    try:
        data = json.loads(re.search(r"\[.*\]", res, re.DOTALL).group()) if res else []
        return {"success": True, "questions": data, "num_questions": len(data), "exam_id": f"exam_{int(time.time())}"}
    except:
        return {"success": False, "message": "Failed to parse AI response"}

@app.post("/study/flashcards/generate")
async def generate_flashcards(req: FlashcardGenerateRequest):
    doc = DOCS_DB.get(req.doc_id)
    if not doc: raise HTTPException(404, "Doc Not Found")
    text = get_doc_text(doc)
    prompt = f"Generate {req.num_cards} flashcards from this text. Return ONLY a JSON list of objects with keys: front, back. Text: {text[:8000]}"
    res = await resilient_ai_call(prompt, json_mode=True)
    try:
        data = json.loads(re.search(r"\[.*\]", res, re.DOTALL).group()) if res else []
        return {"success": True, "flashcards": data}
    except:
        return {"success": False, "message": "Failed to generate flashcards"}

@app.post("/study/summary/generate")
async def generate_summary(req: SummaryGenerateRequest):
    doc = DOCS_DB.get(req.doc_id)
    if not doc: raise HTTPException(404, "Doc Not Found")
    text = get_doc_text(doc)
    prompt = f"Generate a detailed academic summary of this text using Markdown. Focus on key exam topics. Text: {text[:10000]}"
    res = await resilient_ai_call(prompt)
    return {"success": True, "summary": res or "Summary could not be generated."}

# 10. CHAT & MISC ROUTES
@app.post("/chat")
async def chat(req: ChatRequest, r: Request):
    email = "anonymous"
    try: email = verify_token(r)
    except: pass
    user = USERS_DB.get(email, {})
    user_name = user.get("name", "Student")
    
    # Identify the AI and the Student to create a personalized experience
    prompt = f"You are Williams, the UPSA AI Smart Tutor. You are talking to a student named {user_name}. Message: {req.message}"
    
    resp = await resilient_ai_call(prompt)
    return {"success": True, "response": resp or "Thinking..."}

@app.get("/api/leaderboard")
def get_leaderboard():
    l = sorted(USERS_DB.values(), key=lambda x: x.get("xp", 0), reverse=True)[:50]
    return {"success": True, "leaderboard": [{k:v for k,v in x.items() if k != "password"} for x in l]}

@app.get("/api/config")
def get_config(): return {"google_client_id": GOOGLE_CLIENT_ID}

@app.post("/payments/verify")
async def verify_payment(req: VerifyPaymentRequest, r: Request):
    email = verify_token(r)
    if email not in USERS_DB: raise HTTPException(401)
    
    paystack_secret = os.getenv("PAYSTACK_SECRET_KEY", "")
    if not paystack_secret: return {"success": False, "message": "Server Paystack config missing"}

    # Call Paystack to verify this transaction
    async with httpx.AsyncClient() as client:
        try:
            resp = await client.get(
                f"https://api.paystack.co/transaction/verify/{req.reference}",
                headers={"Authorization": f"Bearer {paystack_secret}"}
            )
            data = resp.json()
            if data.get("status") and data["data"]["status"] == "success":
                # Success! Permanently upgrade user in DB & MongoDB
                USERS_DB[email]["plan"] = req.plan_id
                if USERS_COLLECTION:
                    USERS_COLLECTION.update_one({"email": email}, {"$set": {"plan": req.plan_id}})
                save_db()
                return {"success": True, "plan": req.plan_id}
            else:
                return {"success": False, "message": "Payment verification failed at Paystack"}
        except:
            return {"success": False, "message": "Connection to Paystack failed"}

@app.post("/api/user/sync")
def sync_data(req: Request, s: SyncRequest):
    email = verify_token(req)
    if email in USERS_DB:
        # 1. Update the full app data blob
        USERS_DB[email]["app_data"] = s.app_data
        
        # 2. Sync XP to top-level for Real-Time Leaderboard accuracy
        try:
            new_xp = s.app_data.get("APP_DATA", {}).get("user", {}).get("xp")
            if new_xp is not None:
                USERS_DB[email]["xp"] = int(new_xp)
        except: 
            pass
            
        save_db()
        if USERS_COLLECTION: 
            USERS_COLLECTION.update_one({"email":email}, {"$set": USERS_DB[email]})
    return {"success": True}

@app.get("/health")
def health_check(): return {"status": "online", "message": "Backend Ready!"}

@app.get("/")
def home(): return {"status": "online", "message": "Backend Ready!"}

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)
