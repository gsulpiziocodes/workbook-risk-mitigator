"""Workbook Risk Mitigator - FastAPI Backend."""

import io
import os
from fastapi import FastAPI, UploadFile, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from openpyxl import load_workbook

from .models import RiskReport
from .scanners import scan_workbook
from .scoring import calculate_overall_score, calculate_category_scores, get_risk_level


app = FastAPI(
    title="Workbook Risk Mitigator",
    description="Scan spreadsheets for supply chain and data integrity risks",
    version="1.0.0",
)

# CORS configuration - allow Lovable frontend and common dev origins
ALLOWED_ORIGINS = [
    "https://*.lovable.app",
    "https://*.lovableproject.com", 
    "http://localhost:3000",
    "http://localhost:5173",
    "http://127.0.0.1:3000",
    "http://127.0.0.1:5173",
]

# Also check for custom origins via environment variable
CUSTOM_ORIGINS = os.getenv("CORS_ORIGINS", "").split(",")
CUSTOM_ORIGINS = [o.strip() for o in CUSTOM_ORIGINS if o.strip()]

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # Allow all for MVP; tighten in production
    allow_credentials=True,
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["*"],
    expose_headers=["Content-Length", "Content-Type"],
)


ALLOWED_EXTENSIONS = {".xlsx", ".xls", ".csv"}
MAX_FILE_SIZE = 10 * 1024 * 1024  # 10MB limit for Railway


@app.get("/")
async def root():
    """Health check endpoint."""
    return {"status": "ok", "service": "Workbook Risk Mitigator"}


@app.get("/health")
async def health():
    """Health check for Railway and load balancers."""
    return {
        "status": "healthy",
        "service": "workbook-risk-mitigator",
        "version": "1.0.0"
    }


@app.post("/scan", response_model=RiskReport)
async def scan_workbook_endpoint(file: UploadFile):
    """
    Scan an uploaded spreadsheet for risks.
    
    Accepts .xlsx, .xls, and .csv files (MVP: .xlsx only).
    Returns a structured risk report with findings and scores.
    
    **File limits:**
    - Maximum size: 10MB
    - Supported formats: .xlsx (full support), .xls/.csv (coming soon)
    """
    content = None
    wb = None
    
    try:
        # Validate filename exists
        if not file.filename:
            raise HTTPException(
                status_code=400,
                detail={
                    "error": "no_filename",
                    "message": "No filename provided. Please upload a valid spreadsheet file."
                }
            )
        
        # Validate file extension
        file_ext = ""
        if "." in file.filename:
            file_ext = "." + file.filename.rsplit(".", 1)[-1].lower()
        
        if file_ext not in ALLOWED_EXTENSIONS:
            raise HTTPException(
                status_code=400,
                detail={
                    "error": "invalid_file_type",
                    "message": f"Invalid file type '{file_ext}'. Allowed types: .xlsx, .xls, .csv",
                    "allowed_types": list(ALLOWED_EXTENSIONS)
                }
            )
        
        # Read file content
        try:
            content = await file.read()
        except Exception as e:
            raise HTTPException(
                status_code=400,
                detail={
                    "error": "read_failed",
                    "message": f"Failed to read uploaded file: {str(e)}"
                }
            )
        
        # Validate file size
        if len(content) > MAX_FILE_SIZE:
            raise HTTPException(
                status_code=413,
                detail={
                    "error": "file_too_large",
                    "message": f"File too large ({len(content) // (1024*1024)}MB). Maximum size is {MAX_FILE_SIZE // (1024*1024)}MB.",
                    "max_size_mb": MAX_FILE_SIZE // (1024*1024),
                    "file_size_mb": len(content) // (1024*1024)
                }
            )
        
        # Validate file not empty
        if len(content) == 0:
            raise HTTPException(
                status_code=400,
                detail={
                    "error": "empty_file",
                    "message": "The uploaded file is empty. Please upload a valid spreadsheet."
                }
            )
        
        # Process based on file type
        if file_ext == ".xlsx":
            try:
                wb = load_workbook(io.BytesIO(content), data_only=False)
            except Exception as e:
                raise HTTPException(
                    status_code=400,
                    detail={
                        "error": "parse_failed",
                        "message": f"Failed to parse Excel file. Ensure it's a valid .xlsx workbook.",
                        "details": str(e)
                    }
                )
            
            # Run scanners
            try:
                findings = scan_workbook(wb)
            except Exception as e:
                raise HTTPException(
                    status_code=500,
                    detail={
                        "error": "scan_failed",
                        "message": f"Error during workbook scan: {str(e)}"
                    }
                )
            
        elif file_ext == ".xls":
            raise HTTPException(
                status_code=501,
                detail={
                    "error": "format_not_supported",
                    "message": "Legacy .xls format not yet supported. Please save as .xlsx and try again.",
                    "workaround": "Open in Excel and Save As .xlsx format"
                }
            )
            
        elif file_ext == ".csv":
            raise HTTPException(
                status_code=501,
                detail={
                    "error": "format_not_supported", 
                    "message": "CSV format not yet supported. Please convert to .xlsx and try again.",
                    "workaround": "Open in Excel and Save As .xlsx format"
                }
            )
        
        else:
            raise HTTPException(
                status_code=400,
                detail={
                    "error": "unsupported_format",
                    "message": "Unsupported file format."
                }
            )
        
        # Calculate scores
        overall_score = calculate_overall_score(findings)
        risk_level = get_risk_level(overall_score)
        category_scores = calculate_category_scores(findings)
        
        return RiskReport(
            overall_score=overall_score,
            risk_level=risk_level,
            category_scores=category_scores,
            findings=findings,
        )
    
    finally:
        # Cleanup: clear references to free memory
        if wb is not None:
            try:
                wb.close()
            except:
                pass
        content = None
        wb = None
