"""
main.py — FastAPI backend for Document Formatter (Rule-Based)
Runs with: uvicorn main:app --reload --port 8000
"""

from fastapi import FastAPI, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import Response
from pydantic import BaseModel
from typing import Any, Dict, Optional
import traceback

from document_generator import generate_document

app = FastAPI(title="Document Formatter API", version="1.0.0")

# Allow all origins during development (tighten in production)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


class GenerateRequest(BaseModel):
    pageSetup: Dict[str, Any] = {}
    formatting: Dict[str, Any] = {}
    chapterStyle: Dict[str, Any] = {}
    headingStyle: Dict[str, Any] = {}
    tablesFigures: Dict[str, Any] = {}
    headerFooter: Dict[str, Any] = {}
    pageNumbering: Dict[str, Any] = {}
    structure: Dict[str, Any] = {}
    content: Dict[str, Any] = {}


@app.get("/")
def root():
    return {"status": "ok", "message": "Document Formatter API is running"}


@app.post("/generate")
def generate(request: GenerateRequest):
    try:
        docx_bytes = generate_document(request.dict())
        return Response(
            content=docx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            headers={
                "Content-Disposition": "attachment; filename=formatted_document.docx",
                "Access-Control-Expose-Headers": "Content-Disposition",
            },
        )
    except Exception as e:
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(e))
