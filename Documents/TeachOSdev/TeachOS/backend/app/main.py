# backend/app/main.py
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from dotenv import load_dotenv
import os

# Load environment variables
load_dotenv()

app = FastAPI(
    title="TeachOS API",
    description="AI-Powered Educational Operating System for 4th Grade Students",
    version="1.0.0",
    docs_url="/docs",
    redoc_url="/redoc"
)

# CORS middleware for frontend connection
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://localhost:3000", "http://localhost:3001"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/")
async def root():
    """Welcome endpoint"""
    return {
        "message": "Welcome to TeachOS API",
        "description": "AI-Powered Educational Operating System",
        "version": "1.0.0",
        "environment": os.getenv("ENVIRONMENT", "development"),
        "docs": "/docs"
    }

@app.get("/health")
async def health_check():
    """Health check endpoint"""
    return {
        "status": "healthy",
        "service": "TeachOS API",
        "openrouter_configured": bool(os.getenv("OPENROUTER_API_KEY")),
        "database_configured": bool(os.getenv("DATABASE_URL")),
        "redis_configured": bool(os.getenv("REDIS_URL"))
    }

@app.get("/test-ai")
async def test_ai_connection():
    """Test OpenRouter API connection"""
    api_key = os.getenv("OPENROUTER_API_KEY")
    if not api_key:
        return {"error": "OpenRouter API key not configured"}
    
    return {
        "message": "OpenRouter API key is configured",
        "key_preview": f"{api_key[:10]}..." if api_key else "Not set",
        "ready_for_ai": True
    }

# Student Module endpoints
@app.get("/student/hello")
async def student_hello():
    """Simple student greeting"""
    return {
        "message": "Hello! I'm your TeachOS learning assistant!",
        "ready_to_learn": True
    }

# Teacher Module endpoints  
@app.get("/teacher/dashboard")
async def teacher_dashboard():
    """Basic teacher dashboard info"""
    return {
        "message": "Welcome to TeachOS Teacher Dashboard",
        "students": 0,
        "classes": 0,
        "standards_tracked": "Arizona 4th Grade"
    }

# Developer Module endpoints
@app.get("/developer/status")
async def developer_status():
    """Developer module status"""
    return {
        "message": "TeachOS Developer Module",
        "database_ready": False,
        "ai_integration_ready": bool(os.getenv("OPENROUTER_API_KEY")),
        "standards_loaded": False
    }

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000, reload=True)