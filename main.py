from fastapi import FastAPI, File, UploadFile, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel, EmailStr
from typing import Optional
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
import os
from dotenv import load_dotenv
from fastapi import Depends
from fastapi.security import OAuth2PasswordRequestForm
from datetime import timedelta
from jose import jwt
from openpyxl import Workbook, load_workbook
from pathlib import Path
import uuid
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials

load_dotenv()

app = FastAPI()

# CORS Configuration
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # Add your frontend URLs
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Email Configuration
SMTP_SERVER = os.getenv("SMTP_SERVER", "smtp.gmail.com")
SMTP_PORT = int(os.getenv("SMTP_PORT", "587"))
SENDER_EMAIL = os.getenv("SENDER_EMAIL")
SENDER_PASSWORD = os.getenv("SENDER_PASSWORD")
RECEIVER_EMAIL = os.getenv("RECEIVER_EMAIL", "hr@inspiritengineering.com")
EXCEL_FILE = Path("jobs.xlsx")
SHEET_NAME = "Jobs"
SECRET_KEY = "CHANGE_ME"
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 60


def init_excel():
    if not EXCEL_FILE.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = SHEET_NAME
        ws.append([
            "id",
            "title",
            "role",
            "experience",
            "location",
            "jobCode",
            "description",
            "image",
        ])
        wb.save(EXCEL_FILE)

init_excel()

# Models
class ContactForm(BaseModel):
    name: str
    email: EmailStr
    service: Optional[str] = None
    phone: str
    message: Optional[str] = None

def send_email(subject: str, body: str, attachment=None, attachment_name=None):
    """Send email with optional attachment"""
    try:
        msg = MIMEMultipart()
        msg['From'] = SENDER_EMAIL
        msg['To'] = RECEIVER_EMAIL
        msg['Subject'] = subject
        
        msg.attach(MIMEText(body, 'html'))
        
        # Attach file if provided
        if attachment and attachment_name:
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(attachment)
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename={attachment_name}')
            msg.attach(part)
        
        # Send email
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.send_message(msg)
        server.quit()
        
        return True
    except Exception as e:
        print(f"Error sending email: {str(e)}")
        raise HTTPException(status_code=500, detail=f"Failed to send email: {str(e)}")

# Contact Form Endpoint
@app.post("/api/contact")
async def submit_contact_form(
    name: str = Form(...),
    email: str = Form(...),
    service: str = Form(None),
    phone: str = Form(...),
    message: str = Form(None)
):
    """Handle contact form submission"""
    
    subject = f"New Contact Form Submission from {name}"
    
    body = f"""
    <html>
        <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #333;">
            <h2 style="color: #ff6600;">New Contact Form Submission</h2>
            <table style="border-collapse: collapse; width: 100%; max-width: 600px;">
                <tr style="background-color: #f4f4f4;">
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Name:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{name}</td>
                </tr>
                <tr>
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Email:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{email}</td>
                </tr>
                <tr style="background-color: #f4f4f4;">
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Phone:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{phone}</td>
                </tr>
                <tr>
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Service Interested:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{service or 'N/A'}</td>
                </tr>
                <tr style="background-color: #f4f4f4;">
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Message:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{message or 'N/A'}</td>
                </tr>
            </table>
            <br>
            <p style="color: #666; font-size: 12px;">This email was sent from Inspirit Engineering Solutions contact form.</p>
        </body>
    </html>
    """
    
    send_email(subject, body)
    
    return {"message": "Contact form submitted successfully", "status": "success"}

# Career Application Endpoint
@app.post("/api/careers/apply")
async def submit_career_application(
    name: str = Form(...),
    email: str = Form(...),
    phone: str = Form(...),
    job_code: str = Form(...),
    message: str = Form(None),
    resume: UploadFile = File(...)
):
    """Handle career application submission with resume"""
    
    # Validate file type
    if not resume.filename.endswith('.pdf'):
        raise HTTPException(status_code=400, detail="Only PDF files are allowed")
    
    # Read resume file
    resume_content = await resume.read()
    
    subject = f"New Job Application - {job_code} from {name}"
    
    body = f"""
    <html>
        <body style="font-family: Arial, sans-serif; line-height: 1.6; color: #333;">
            <h2 style="color: #ff6600;">New Career Application</h2>
            <table style="border-collapse: collapse; width: 100%; max-width: 600px;">
                <tr style="background-color: #f4f4f4;">
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Full Name:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{name}</td>
                </tr>
                <tr>
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Email:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{email}</td>
                </tr>
                <tr style="background-color: #f4f4f4;">
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Phone:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{phone}</td>
                </tr>
                <tr>
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Job Code:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{job_code}</td>
                </tr>
                <tr style="background-color: #f4f4f4;">
                    <td style="padding: 10px; border: 1px solid #ddd;"><strong>Message:</strong></td>
                    <td style="padding: 10px; border: 1px solid #ddd;">{message or 'N/A'}</td>
                </tr>
            </table>
            <br>
            <p><strong>Resume attached: {resume.filename}</strong></p>
            <br>
            <p style="color: #666; font-size: 12px;">This email was sent from Inspirit Engineering Solutions careers page.</p>
        </body>
    </html>
    """
    
    send_email(subject, body, resume_content, resume.filename)
    
    return {"message": "Application submitted successfully", "status": "success"}

@app.get("/")
async def root():
    return {"message": "Inspirit Engineering Solutions API", "status": "active"}



@app.post("/api/auth/login")
async def login(form_data: OAuth2PasswordRequestForm = Depends()):
    if form_data.username != "admin" or form_data.password != "admin123":
        raise HTTPException(status_code=401, detail="Invalid credentials")

    token = jwt.encode(
        {"sub": form_data.username},
        SECRET_KEY,
        algorithm=ALGORITHM
    )

    return {"access_token": token, "token_type": "bearer"}


security = HTTPBearer()

def get_current_user(
    credentials: HTTPAuthorizationCredentials = Depends(security)
):
    try:
        payload = jwt.decode(
            credentials.credentials,
            SECRET_KEY,
            algorithms=[ALGORITHM]
        )
        return payload["sub"]
    except:
        raise HTTPException(status_code=401, detail="Invalid token")

@app.get("/api/jobs")
async def get_jobs():
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    jobs = []
    rows = list(ws.iter_rows(values_only=True))

    headers = rows[0]

    for row in rows[1:]:
        job = dict(zip(headers, row))
        jobs.append(job)

    return jobs




@app.post("/api/jobs")
async def create_job(
    job: dict,
    user: str = Depends(get_current_user)
):
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    job_id = str(uuid.uuid4())

    ws.append([
        job_id,
        job.get("title"),
        job.get("role"),
        job.get("experience"),
        job.get("location"),
        job.get("jobCode"),
        job.get("description"),
        job.get("image"),
    ])

    wb.save(EXCEL_FILE)

    job["id"] = job_id
    return job


@app.delete("/api/jobs/{job_id}")
async def delete_job(
    job_id: str,
    user: str = Depends(get_current_user)
):
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    for row in ws.iter_rows(min_row=2):
        if row[0].value == job_id:
            ws.delete_rows(row[0].row, 1)
            break

    wb.save(EXCEL_FILE)
    return {"status": "deleted"}


if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)