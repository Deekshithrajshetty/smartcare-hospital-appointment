from flask import Flask, render_template, request, redirect, url_for, session, jsonify, flash, make_response
import sqlite3
import os
import uuid
import hashlib
import secrets
import smtplib
import csv
import io
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from datetime import datetime, date, timedelta
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
from reportlab.lib.units import cm
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

try:
    from dotenv import load_dotenv
    load_dotenv()   # reads the local .env file if it exists (never uploaded to GitHub)
except ImportError:
    pass

app = Flask(__name__)
# Secret values now come from environment variables / the .env file, not from the code
app.secret_key = os.environ.get('SECRET_KEY') or secrets.token_hex(32)
DB_PATH = os.path.join(os.path.dirname(__file__), 'hospital.db')

# ─── EMAIL CONFIGURATION ────────────────────────────────────────────────────
# HOW TO ENABLE EMAIL NOTIFICATIONS:
#
# Step 1: Set EMAIL_ENABLED = True (at the bottom of this block)
# Step 2: Replace SMTP_USER with your Gmail address
# Step 3: Generate a Gmail App Password:
#           → Go to myaccount.google.com
#           → Security → 2-Step Verification → App Passwords
#           → Create a new App Password (16 characters, no spaces)
#           → Paste it into SMTP_PASSWORD below
#
# Emails sent automatically:
#   ✅ When patient books an appointment   → Booking Confirmation email
#   ✅ When admin approves appointment     → Approval email
#   ✅ When admin cancels appointment      → Cancellation email (with reason)
#   ✅ When patient self-cancels           → Cancellation confirmation email
# ────────────────────────────────────────────────────────────────────────────
SMTP_HOST = 'smtp.gmail.com'
SMTP_PORT = 587
SMTP_USER = os.environ.get('SMTP_USER', '')                 # set in .env
SMTP_PASSWORD = os.environ.get('SMTP_PASSWORD', '')         # set in .env (Gmail App Password)
EMAIL_ENABLED = os.environ.get('EMAIL_ENABLED', 'false').lower() == 'true'   # set in .env
# ────────────────────────────────────────────────────────────────────────────
RAZORPAY_KEY_ID = os.environ.get('RAZORPAY_KEY_ID', '')
RAZORPAY_KEY_SECRET = os.environ.get('RAZORPAY_KEY_SECRET', '')
RAZORPAY_ENABLED = bool(RAZORPAY_KEY_ID)
BOOKING_FEE=20

def hash_password(p): return hashlib.sha256(p.encode()).hexdigest()
def generate_reset_token(): return secrets.token_urlsafe(32)

def send_email(to_email, subject, html_body):
    if not EMAIL_ENABLED: print(f"[EMAIL DISABLED] To:{to_email} Sub:{subject}"); return False
    try:
        msg=MIMEMultipart('alternative'); msg['Subject']=subject; msg['From']=SMTP_USER; msg['To']=to_email
        msg.attach(MIMEText(html_body,'html'))
        with smtplib.SMTP(SMTP_HOST,SMTP_PORT) as s: s.starttls(); s.login(SMTP_USER,SMTP_PASSWORD); s.sendmail(SMTP_USER,to_email,msg.as_string())
        return True
    except Exception as e: print(f"[EMAIL ERROR] {e}"); return False

def send_booking_confirmation_email(patient, doctor, appt):
    remaining_fee = int(doctor['fee']) - BOOKING_FEE
    html = f"""<div style="font-family:sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:2rem;">
      <div style="background:linear-gradient(135deg,#0a1628,#1a3a5c);padding:2rem;border-radius:12px;text-align:center;">
        <h1 style="color:white;margin:0;">SmartCare Hospital</h1>
        <p style="color:#14b8a6;">Appointment Booked ✅</p>
      </div>
      <div style="background:white;border-radius:12px;padding:2rem;margin-top:1rem;border-left:4px solid #14b8a6;">
        <h2 style="color:#0a1628;">Hi {patient['name']},</h2>
        <p style="color:#444;">Your appointment has been successfully <b style="color:#14b8a6;">booked</b>. Here are your details:</p>
        <table style="width:100%;border-collapse:collapse;margin-top:1rem;">
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Booking ID</td><td style="padding:8px;color:#0a1628;">{appt['appointment_id']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Doctor</td><td style="padding:8px;color:#0a1628;">{doctor['name']} ({doctor['specialization']})</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Date</td><td style="padding:8px;color:#0a1628;">{appt['appointment_date']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Time Slot</td><td style="padding:8px;color:#0a1628;">{appt['time_slot']}</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Payment Method</td><td style="padding:8px;color:#0a1628;">{appt['payment_method'] if appt['payment_method'] else 'N/A'}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Booking Fee Paid</td><td style="padding:8px;color:#0a1628;">&#8377;{BOOKING_FEE}</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Remaining at Counter</td><td style="padding:8px;color:#c05621;">&#8377;{remaining_fee}</td></tr>
        </table>
        <p style="margin-top:1.5rem;color:#444;">Please arrive 10 minutes before your scheduled time. Carry any relevant medical records.</p>
        <p style="color:#888;font-size:0.85rem;margin-top:1rem;">If you have any questions, please contact the hospital reception.</p>
      </div>
      <p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:1rem;">This is an automated message. Please do not reply to this email.</p>
    </div>"""
    send_email(patient['email'], f"Appointment Booked - {appt['appointment_id']}", html)

def send_patient_self_cancellation_email(patient, doctor, appt):
    """Sent when the patient cancels their own appointment."""
    html = f"""<div style="font-family:sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:2rem;">
      <div style="background:linear-gradient(135deg,#78350f,#d97706);padding:2rem;border-radius:12px;text-align:center;">
        <h1 style="color:white;margin:0;">SmartCare Hospital</h1>
        <p style="color:#fde68a;">Appointment Cancelled</p>
      </div>
      <div style="background:white;border-radius:12px;padding:2rem;margin-top:1rem;border-left:4px solid #d97706;">
        <h2 style="color:#0a1628;">Hi {patient['name']},</h2>
        <p style="color:#444;">Your appointment has been <b style="color:#d97706;">cancelled</b> as per your request. Here are the details:</p>
        <table style="width:100%;border-collapse:collapse;margin-top:1rem;">
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Booking ID</td><td style="padding:8px;color:#0a1628;">{appt['appointment_id']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Doctor</td><td style="padding:8px;color:#0a1628;">{doctor['name']} ({doctor['specialization']})</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Date</td><td style="padding:8px;color:#0a1628;">{appt['appointment_date']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Time Slot</td><td style="padding:8px;color:#0a1628;">{appt['time_slot']}</td></tr>
        </table>
        <p style="margin-top:1.5rem;color:#444;">You can book a new appointment at any time. We hope to see you soon!</p>
        <p style="color:#888;font-size:0.85rem;margin-top:1rem;">For refund queries, please contact the hospital reception.</p>
      </div>
      <p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:1rem;">This is an automated message. Please do not reply to this email.</p>
    </div>"""
    send_email(patient['email'], f"Appointment Cancelled - {appt['appointment_id']}", html)

def send_approval_email(patient, doctor, appt):
    html = f"""<div style="font-family:sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:2rem;">
      <div style="background:linear-gradient(135deg,#0a1628,#1a3a5c);padding:2rem;border-radius:12px;text-align:center;">
        <h1 style="color:white;margin:0;">SmartCare Hospital</h1>
        <p style="color:#14b8a6;">Appointment Approved ✅</p>
      </div>
      <div style="background:white;border-radius:12px;padding:2rem;margin-top:1rem;border-left:4px solid #14b8a6;">
        <h2 style="color:#0a1628;">Hi {patient['name']},</h2>
        <p style="color:#444;">Great news! Your appointment has been <b style="color:#14b8a6;">approved</b> by the admin.</p>
        <table style="width:100%;border-collapse:collapse;margin-top:1rem;">
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Booking ID</td><td style="padding:8px;color:#0a1628;">{appt['appointment_id']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Doctor</td><td style="padding:8px;color:#0a1628;">{doctor['name']} ({doctor['specialization']})</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Date</td><td style="padding:8px;color:#0a1628;">{appt['appointment_date']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Time Slot</td><td style="padding:8px;color:#0a1628;">{appt['time_slot']}</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Payment Method</td><td style="padding:8px;color:#0a1628;">{appt['payment_method'] if appt['payment_method'] else 'N/A'}</td></tr>
        </table>
        <p style="margin-top:1.5rem;color:#444;">Please arrive 10 minutes before your scheduled time. Carry any relevant medical records.</p>
        <p style="color:#888;font-size:0.85rem;margin-top:1rem;">If you have any questions, please contact the hospital reception.</p>
      </div>
      <p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:1rem;">This is an automated message. Please do not reply to this email.</p>
    </div>"""
    send_email(patient['email'], f"Appointment Approved ✅ - {appt['appointment_id']}", html)

def send_cancellation_email(patient, doctor, appt):
    reason = appt['cancel_reason'] if 'cancel_reason' in appt.keys() and appt['cancel_reason'] else ''
    reason_row = f"<tr style='background:#fff3f3;'><td style='padding:8px;color:#666;font-weight:bold;'>Reason</td><td style='padding:8px;color:#c00;'>{reason}</td></tr>" if reason else ""
    html = f"""<div style="font-family:sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:2rem;">
      <div style="background:linear-gradient(135deg,#7f1d1d,#b91c1c);padding:2rem;border-radius:12px;text-align:center;">
        <h1 style="color:white;margin:0;">SmartCare Hospital</h1>
        <p style="color:#fca5a5;">Appointment Cancelled ❌</p>
      </div>
      <div style="background:white;border-radius:12px;padding:2rem;margin-top:1rem;border-left:4px solid #ef4444;">
        <h2 style="color:#0a1628;">Hi {patient['name']},</h2>
        <p style="color:#444;">We regret to inform you that your appointment has been <b style="color:#ef4444;">cancelled</b> by the admin.</p>
        <table style="width:100%;border-collapse:collapse;margin-top:1rem;">
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Booking ID</td><td style="padding:8px;color:#0a1628;">{appt['appointment_id']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Doctor</td><td style="padding:8px;color:#0a1628;">{doctor['name']} ({doctor['specialization']})</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Date</td><td style="padding:8px;color:#0a1628;">{appt['appointment_date']}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Time Slot</td><td style="padding:8px;color:#0a1628;">{appt['time_slot']}</td></tr>
          {reason_row}
        </table>
        <p style="margin-top:1.5rem;color:#444;">You can book a new appointment at your convenience. We apologize for any inconvenience caused.</p>
        <p style="color:#888;font-size:0.85rem;margin-top:1rem;">For refund queries or to rebook, please contact the hospital reception.</p>
      </div>
      <p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:1rem;">This is an automated message. Please do not reply to this email.</p>
    </div>"""
    send_email(patient['email'], f"Appointment Cancelled - {appt['appointment_id']}", html)


def send_welcome_email(patient_name, patient_email):
    """Sent when a new patient registers."""
    html = f"""<div style="font-family:sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:2rem;">
      <div style="background:linear-gradient(135deg,#0a1628,#1a3a5c);padding:2rem;border-radius:12px;text-align:center;">
        <h1 style="color:white;margin:0;">SmartCare Hospital</h1>
        <p style="color:#14b8a6;">Welcome! 🎉</p>
      </div>
      <div style="background:white;border-radius:12px;padding:2rem;margin-top:1rem;border-left:4px solid #14b8a6;">
        <h2 style="color:#0a1628;">Hi {patient_name},</h2>
        <p style="color:#444;">Welcome to the <b>SmartCare Hospital</b>! Your account has been successfully created.</p>
        <p style="color:#444;">You can now:</p>
        <ul style="color:#444;line-height:2;">
          <li>Browse and book appointments with our doctors</li>
          <li>View your appointment history and prescriptions</li>
          <li>Manage your medical records</li>
        </ul>
        <p style="margin-top:1.5rem;color:#444;">Login at any time to get started. We look forward to serving you!</p>
        <p style="color:#888;font-size:0.85rem;margin-top:1rem;">If you did not create this account, please contact the hospital reception immediately.</p>
      </div>
      <p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:1rem;">This is an automated message. Please do not reply to this email.</p>
    </div>"""
    send_email(patient_email, "Welcome to SmartCare Hospital 🎉", html)


def send_password_reset_email(patient_name, patient_email, otp_code):
    """Sends a styled password reset OTP email."""
    html = f"""<div style="font-family:sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:2rem;">
      <div style="background:linear-gradient(135deg,#1e3a5f,#2563eb);padding:2rem;border-radius:12px;text-align:center;">
        <h1 style="color:white;margin:0;">SmartCare Hospital</h1>
        <p style="color:#bfdbfe;">Password Reset Request 🔐</p>
      </div>
      <div style="background:white;border-radius:12px;padding:2rem;margin-top:1rem;border-left:4px solid #2563eb;">
        <h2 style="color:#0a1628;">Hi {patient_name},</h2>
        <p style="color:#444;">We received a request to reset your password. Use the verification code below:</p>
        <div style="text-align:center;margin:2rem 0;">
          <div style="display:inline-block;background:#f0f9ff;border:2px solid #2563eb;border-radius:12px;padding:1rem 2.5rem;">
            <p style="margin:0;font-size:0.85rem;color:#64748b;letter-spacing:1px;">YOUR VERIFICATION CODE</p>
            <p style="margin:0.5rem 0 0;font-size:2.5rem;font-weight:bold;color:#1e3a5f;letter-spacing:8px;">{otp_code}</p>
          </div>
        </div>
        <p style="color:#444;">This code will expire in <b>15 minutes</b>. Enter it on the verification page to reset your password.</p>
        <p style="color:#888;font-size:0.85rem;margin-top:1rem;">If you did not request a password reset, you can safely ignore this email. Your password will not be changed.</p>
      </div>
      <p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:1rem;">This is an automated message. Please do not reply to this email.</p>
    </div>"""
    send_email(patient_email, "Password Reset Code - SmartCare Hospital 🔐", html)

def send_reschedule_email(patient, doctor_name, appt_id, old_date, old_slot, new_date, new_slot):
    """Sent when a patient reschedules their appointment."""
    html = f"""<div style="font-family:sans-serif;max-width:600px;margin:0 auto;background:#f8fafc;padding:2rem;">
      <div style="background:linear-gradient(135deg,#1e3a5f,#0891b2);padding:2rem;border-radius:12px;text-align:center;">
        <h1 style="color:white;margin:0;">SmartCare Hospital</h1>
        <p style="color:#bae6fd;">Appointment Rescheduled 🔄</p>
      </div>
      <div style="background:white;border-radius:12px;padding:2rem;margin-top:1rem;border-left:4px solid #0891b2;">
        <h2 style="color:#0a1628;">Hi {patient['name']},</h2>
        <p style="color:#444;">Your appointment has been successfully <b style="color:#0891b2;">rescheduled</b>. Here are the updated details:</p>
        <table style="width:100%;border-collapse:collapse;margin-top:1rem;">
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Booking ID</td><td style="padding:8px;color:#0a1628;">{appt_id}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Doctor</td><td style="padding:8px;color:#0a1628;">{doctor_name}</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">Previous Date</td><td style="padding:8px;color:#ef4444;text-decoration:line-through;">{old_date}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">Previous Time</td><td style="padding:8px;color:#ef4444;text-decoration:line-through;">{old_slot}</td></tr>
          <tr><td style="padding:8px;color:#666;font-weight:bold;">New Date</td><td style="padding:8px;color:#16a34a;font-weight:bold;">{new_date}</td></tr>
          <tr style="background:#f8fafc;"><td style="padding:8px;color:#666;font-weight:bold;">New Time Slot</td><td style="padding:8px;color:#16a34a;font-weight:bold;">{new_slot}</td></tr>
        </table>
        <p style="margin-top:1.5rem;color:#444;">Please arrive 10 minutes before your scheduled time. Carry any relevant medical records.</p>
        <p style="color:#888;font-size:0.85rem;margin-top:1rem;">If you did not make this change, please contact the hospital reception immediately.</p>
      </div>
      <p style="text-align:center;color:#aaa;font-size:0.8rem;margin-top:1rem;">This is an automated message. Please do not reply to this email.</p>
    </div>"""
    send_email(patient['email'], f"Appointment Rescheduled 🔄 - {appt_id}", html)


def get_db():
    conn=sqlite3.connect(DB_PATH); conn.row_factory=sqlite3.Row; return conn

def add_notification(patient_id, message, link=None):
    try:
        conn=get_db()
        conn.execute("INSERT INTO notifications (patient_id,message,link) VALUES (?,?,?)",(patient_id,message,link))
        conn.commit(); conn.close()
    except Exception as e: print(f"[NOTIF ERROR] {e}")

def init_db():
    conn=get_db(); c=conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS doctors (id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT NOT NULL,
        specialization TEXT NOT NULL,qualification TEXT NOT NULL,experience INTEGER NOT NULL,fee REAL NOT NULL,
        available_days TEXT NOT NULL,slots TEXT NOT NULL,image_url TEXT)''')
    c.execute('''CREATE TABLE IF NOT EXISTS patients (id INTEGER PRIMARY KEY AUTOINCREMENT,name TEXT NOT NULL,
        email TEXT UNIQUE NOT NULL,phone TEXT NOT NULL,dob TEXT,gender TEXT,address TEXT,
        password TEXT NOT NULL,created_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
    c.execute('''CREATE TABLE IF NOT EXISTS appointments (id INTEGER PRIMARY KEY AUTOINCREMENT,
        appointment_id TEXT UNIQUE NOT NULL,patient_id INTEGER NOT NULL,doctor_id INTEGER NOT NULL,
        appointment_date TEXT NOT NULL,time_slot TEXT NOT NULL,symptoms TEXT,status TEXT DEFAULT "Pending",
        payment_method TEXT,payment_status TEXT DEFAULT "Pending",payment_ref TEXT,
        amount_paid REAL DEFAULT 0,booking_fee REAL DEFAULT 0,
        prescription_symptoms TEXT,prescription_medicines TEXT,prescription_notes TEXT,prescription_follow_up TEXT,
        prescription TEXT,queue_status TEXT DEFAULT "Waiting",created_at TEXT DEFAULT CURRENT_TIMESTAMP,
        FOREIGN KEY(patient_id) REFERENCES patients(id),FOREIGN KEY(doctor_id) REFERENCES doctors(id))''')
    # Migration: add cancel_reason column if not exists (for existing databases)
    try:
        c.execute("ALTER TABLE appointments ADD COLUMN cancel_reason TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass  # Column already exists
    c.execute('''CREATE TABLE IF NOT EXISTS password_reset_tokens (id INTEGER PRIMARY KEY AUTOINCREMENT,
        email TEXT NOT NULL,token TEXT UNIQUE NOT NULL,expires_at TEXT NOT NULL,used INTEGER DEFAULT 0,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP)''')
    c.execute('''CREATE TABLE IF NOT EXISTS doctor_ratings (id INTEGER PRIMARY KEY AUTOINCREMENT,
        doctor_id INTEGER NOT NULL,patient_id INTEGER NOT NULL,appointment_id INTEGER NOT NULL,
        rating INTEGER NOT NULL CHECK(rating BETWEEN 1 AND 5),review TEXT,created_at TEXT DEFAULT CURRENT_TIMESTAMP,
        UNIQUE(appointment_id),FOREIGN KEY(doctor_id) REFERENCES doctors(id),FOREIGN KEY(patient_id) REFERENCES patients(id))''')
    c.execute('''CREATE TABLE IF NOT EXISTS doctor_leaves (id INTEGER PRIMARY KEY AUTOINCREMENT,
        doctor_id INTEGER NOT NULL,leave_date TEXT NOT NULL,reason TEXT,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP,FOREIGN KEY(doctor_id) REFERENCES doctors(id))''')
    c.execute('''CREATE TABLE IF NOT EXISTS notifications (id INTEGER PRIMARY KEY AUTOINCREMENT,
        patient_id INTEGER NOT NULL,message TEXT NOT NULL,link TEXT,is_read INTEGER DEFAULT 0,
        created_at TEXT DEFAULT CURRENT_TIMESTAMP,FOREIGN KEY(patient_id) REFERENCES patients(id))''')
    c.execute("SELECT COUNT(*) FROM doctors")
    if c.fetchone()[0]==0:
        doctors=[
            ("Dr. Arjun Sharma","Cardiologist","MBBS, MD (Cardiology)",15,800.0,"Mon,Tue,Wed,Thu,Fri","09:00 AM,10:00 AM,11:00 AM,02:00 PM,03:00 PM,04:00 PM",""),
            ("Dr. Priya Nair","Dermatologist","MBBS, MD (Dermatology)",10,600.0,"Mon,Wed,Fri,Sat","10:00 AM,11:00 AM,12:00 PM,03:00 PM,04:00 PM,05:00 PM",""),
            ("Dr. Ravi Kumar","Orthopedic","MBBS, MS (Ortho)",12,700.0,"Tue,Thu,Fri,Sat","09:00 AM,10:00 AM,11:00 AM,02:00 PM,03:00 PM",""),
            ("Dr. Meena Iyer","Gynecologist","MBBS, MD (OBG)",8,650.0,"Mon,Tue,Thu,Fri","10:00 AM,11:00 AM,12:00 PM,02:00 PM,04:00 PM",""),
            ("Dr. Suresh Rao","Neurologist","MBBS, DM (Neurology)",18,900.0,"Mon,Wed,Thu,Sat","09:00 AM,10:00 AM,11:00 AM,03:00 PM,04:00 PM",""),
            ("Dr. Kavya Reddy","Pediatrician","MBBS, MD (Pediatrics)",7,550.0,"Mon,Tue,Wed,Thu,Fri,Sat","09:00 AM,10:00 AM,11:00 AM,02:00 PM,03:00 PM,04:00 PM",""),
            ("Dr. Anand Pillai","General Physician","MBBS, MD (General Medicine)",20,400.0,"Mon,Tue,Wed,Thu,Fri,Sat","08:00 AM,09:00 AM,10:00 AM,11:00 AM,02:00 PM,03:00 PM,04:00 PM,05:00 PM",""),
            ("Dr. Lakshmi Venkat","Ophthalmologist","MBBS, MS (Ophthalmology)",11,600.0,"Tue,Wed,Thu,Fri,Sat","10:00 AM,11:00 AM,12:00 PM,03:00 PM,04:00 PM",""),
        ]
        c.executemany('INSERT INTO doctors (name,specialization,qualification,experience,fee,available_days,slots,image_url) VALUES (?,?,?,?,?,?,?,?)',doctors)
    for col_def in [
        "ALTER TABLE appointments ADD COLUMN amount_paid REAL DEFAULT 0",
        "ALTER TABLE appointments ADD COLUMN prescription TEXT",
        "ALTER TABLE appointments ADD COLUMN booking_fee REAL DEFAULT 0",
        "ALTER TABLE appointments ADD COLUMN prescription_symptoms TEXT",
        "ALTER TABLE appointments ADD COLUMN prescription_medicines TEXT",
        "ALTER TABLE appointments ADD COLUMN prescription_notes TEXT",
        "ALTER TABLE appointments ADD COLUMN prescription_follow_up TEXT",
        "ALTER TABLE appointments ADD COLUMN queue_status TEXT DEFAULT 'Waiting'",
    ]:
        try: c.execute(col_def)
        except: pass
    conn.commit(); conn.close()

@app.route('/')
def index():
    conn=get_db()
    doctors=conn.execute("SELECT d.*,COALESCE(AVG(r.rating),0) as avg_rating,COUNT(r.id) as rating_count FROM doctors d LEFT JOIN doctor_ratings r ON d.id=r.doctor_id GROUP BY d.id").fetchall()
    conn.close(); return render_template('index.html',doctors=doctors)

@app.route('/register',methods=['GET','POST'])
def register():
    if request.method=='POST':
        name=request.form['name'];email=request.form['email'];phone=request.form['phone']
        dob=request.form['dob'];gender=request.form['gender'];address=request.form['address']
        password=hash_password(request.form['password'])
        conn=get_db()
        try:
            conn.execute('INSERT INTO patients (name,email,phone,dob,gender,address,password) VALUES (?,?,?,?,?,?,?)',(name,email,phone,dob,gender,address,password))
            conn.commit()
            send_welcome_email(name, email)
            flash('Registration successful! Please login.','success');return redirect(url_for('login'))
        except sqlite3.IntegrityError: flash('Email already registered.','error')
        finally: conn.close()
    return render_template('register.html')

@app.route('/login',methods=['GET','POST'])
def login():
    if request.method=='POST':
        email=request.form['email'];password=hash_password(request.form['password'])
        conn=get_db();patient=conn.execute("SELECT * FROM patients WHERE email=? AND password=?",(email,password)).fetchone();conn.close()
        if patient:
            session['patient_id']=patient['id'];session['patient_name']=patient['name']
            flash('Welcome back, '+patient['name']+'!','success');return redirect(url_for('dashboard'))
        else: flash('Invalid email or password.','error')
    return render_template('login.html')

@app.route('/logout')
def logout(): session.clear();return redirect(url_for('index'))

@app.route('/forgot-password',methods=['GET','POST'])
def forgot_password():
    if request.method=='POST':
        email=request.form['email'].strip();conn=get_db()
        patient=conn.execute("SELECT * FROM patients WHERE email=?",(email,)).fetchone()
        if patient:
            otp=''.join([str(secrets.randbelow(10)) for _ in range(6)])
            conn.execute("UPDATE password_reset_tokens SET used=1 WHERE email=? AND used=0",(email,))
            conn.execute("INSERT INTO password_reset_tokens (email,token,expires_at) VALUES (?,?,datetime('now','+15 minutes'))",(email,otp))
            conn.commit()
            send_password_reset_email(patient['name'], email, otp)
            if not EMAIL_ENABLED: flash(f'[DEMO MODE] Your OTP code is: {otp}','info')
            else: flash('A 6-digit verification code has been sent to your email address.','success')
        else: flash('If this email is registered, a verification code will be sent.','success')
        conn.close();return redirect(url_for('verify_otp'))
    return render_template('forgot_password.html')

@app.route('/verify-otp',methods=['GET','POST'])
def verify_otp():
    if request.method=='POST':
        email=request.form['email'].strip();otp=request.form['otp'].strip()
        conn=get_db()
        row=conn.execute("SELECT * FROM password_reset_tokens WHERE email=? AND token=? AND used=0 AND expires_at>datetime('now')",(email,otp)).fetchone()
        if not row: conn.close();flash('Invalid or expired code. Please try again.','error');return render_template('verify_otp.html',email=email)
        session['otp_verified_email']=email
        session['otp_token']=otp
        conn.close();return redirect(url_for('reset_password'))
    return render_template('verify_otp.html',email=request.args.get('email',''))

@app.route('/reset-password',methods=['GET','POST'])
def reset_password():
    if 'otp_verified_email' not in session: flash('Please verify your code first.','error');return redirect(url_for('forgot_password'))
    email=session['otp_verified_email']
    if request.method=='POST':
        np=request.form['new_password'];cp=request.form['confirm_password']
        if np!=cp: flash('Passwords do not match.','error');return render_template('reset_password.html',email=email)
        if len(np)<6: flash('Password must be at least 6 characters.','error');return render_template('reset_password.html',email=email)
        conn=get_db()
        conn.execute("UPDATE patients SET password=? WHERE email=?",(hash_password(np),email))
        conn.execute("UPDATE password_reset_tokens SET used=1 WHERE email=? AND token=?",(email,session.get('otp_token','')))
        conn.commit();conn.close()
        session.pop('otp_verified_email',None);session.pop('otp_token',None)
        flash('Password updated successfully! Please login.','success');return redirect(url_for('login'))
    return render_template('reset_password.html',email=email)

@app.route('/dashboard')
def dashboard():
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db()
    appointments=conn.execute('''SELECT a.*,d.name as doctor_name,d.specialization,d.fee,
        r.rating as my_rating,r.review as my_review FROM appointments a
        JOIN doctors d ON a.doctor_id=d.id LEFT JOIN doctor_ratings r ON r.appointment_id=a.id
        WHERE a.patient_id=? ORDER BY a.created_at DESC''',(session['patient_id'],)).fetchall()
    conn.close();return render_template('dashboard.html',appointments=appointments)

@app.route('/medical-history')
def medical_history():
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db()
    patient=conn.execute("SELECT * FROM patients WHERE id=?",(session['patient_id'],)).fetchone()
    history=conn.execute('''SELECT a.*,d.name as doctor_name,d.specialization,d.qualification
        FROM appointments a JOIN doctors d ON a.doctor_id=d.id
        WHERE a.patient_id=? AND a.status="Confirmed" ORDER BY a.appointment_date DESC''',(session['patient_id'],)).fetchall()
    conn.close();return render_template('medical_history.html',history=history,patient=patient)

@app.route('/doctors')
def doctors():
    spec=request.args.get('spec','');conn=get_db()
    base="SELECT d.*,COALESCE(AVG(r.rating),0) as avg_rating,COUNT(r.id) as rating_count FROM doctors d LEFT JOIN doctor_ratings r ON d.id=r.doctor_id"
    docs=conn.execute(base+(" WHERE d.specialization LIKE ? GROUP BY d.id"%() if spec else " GROUP BY d.id"),(['%'+spec+'%'] if spec else [])).fetchall() if False else (conn.execute(base+" WHERE d.specialization LIKE ? GROUP BY d.id",('%'+spec+'%',)).fetchall() if spec else conn.execute(base+" GROUP BY d.id").fetchall())
    specializations=conn.execute("SELECT DISTINCT specialization FROM doctors").fetchall()
    conn.close();return render_template('doctors.html',doctors=docs,specializations=specializations,selected=spec)

@app.route('/book/<int:doctor_id>',methods=['GET','POST'])
def book(doctor_id):
    if 'patient_id' not in session: flash('Please login to book.','error');return redirect(url_for('login'))
    conn=get_db()
    doctor=conn.execute("SELECT * FROM doctors WHERE id=?",(doctor_id,)).fetchone()
    ratings=conn.execute("SELECT r.*,p.name as patient_name FROM doctor_ratings r JOIN patients p ON r.patient_id=p.id WHERE r.doctor_id=? ORDER BY r.created_at DESC LIMIT 10",(doctor_id,)).fetchall()
    avg=conn.execute("SELECT COALESCE(AVG(rating),0) as avg,COUNT(*) as cnt FROM doctor_ratings WHERE doctor_id=?",(doctor_id,)).fetchone()
    leaves=conn.execute("SELECT leave_date FROM doctor_leaves WHERE doctor_id=?",(doctor_id,)).fetchall()
    leave_dates=[l['leave_date'] for l in leaves];conn.close()
    if not doctor: flash('Doctor not found.','error');return redirect(url_for('doctors'))
    return render_template('book.html',doctor=doctor,ratings=ratings,avg=avg,booking_fee=BOOKING_FEE,leave_dates=leave_dates)

@app.route('/payment/<int:doctor_id>',methods=['POST'])
def payment(doctor_id):
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db();doctor=conn.execute("SELECT * FROM doctors WHERE id=?",(doctor_id,)).fetchone()
    appt_date=request.form['appointment_date']
    leave=conn.execute("SELECT id FROM doctor_leaves WHERE doctor_id=? AND leave_date=?",(doctor_id,appt_date)).fetchone();conn.close()
    if leave: flash('Doctor is on leave on this date. Please select another date.','error');return redirect(url_for('book',doctor_id=doctor_id))
    time_slot=request.form['time_slot'];symptoms=request.form.get('symptoms','')
    # Check if patient already has an appointment at this time slot on this date
    conn2=get_db()
    conflict=conn2.execute("""SELECT a.appointment_id, d.name as doctor_name FROM appointments a 
        JOIN doctors d ON a.doctor_id=d.id 
        WHERE a.patient_id=? AND a.appointment_date=? AND a.time_slot=? AND a.status NOT IN ('Cancelled')""",
        (session['patient_id'], appt_date, time_slot)).fetchone()
    conn2.close()
    if conflict:
        flash(f"⚠️ You already have an appointment with Dr. {conflict['doctor_name']} at {time_slot} on {appt_date}. Please choose a different time slot.", 'error')
        return redirect(url_for('book', doctor_id=doctor_id))
    session['pending_appointment']={'doctor_id':doctor_id,'appointment_date':appt_date,'time_slot':time_slot,'symptoms':symptoms}
    remaining_fee=int(doctor['fee'])-BOOKING_FEE
    return render_template('payment.html',doctor=doctor,appt_date=appt_date,time_slot=time_slot,
        razorpay_key=RAZORPAY_KEY_ID,razorpay_enabled=RAZORPAY_ENABLED,booking_fee=BOOKING_FEE,remaining_fee=remaining_fee)

@app.route('/razorpay/order',methods=['POST'])
def razorpay_order():
    if 'patient_id' not in session or 'pending_appointment' not in session: return jsonify({'error':'Session expired'}),400
    return jsonify({'order_id':'order_demo_'+str(uuid.uuid4())[:8],'amount':int(BOOKING_FEE*100),'currency':'INR'})

@app.route('/confirm_payment',methods=['POST'])
def confirm_payment():
    if 'patient_id' not in session or 'pending_appointment' not in session: return redirect(url_for('index'))
    payment_method=request.form['payment_method'];razorpay_payment_id=request.form.get('razorpay_payment_id','')
    upi_id=request.form.get('upi_id','');appt=session['pending_appointment']
    appt_id='HOSP'+str(uuid.uuid4()).replace('-','').upper()[:8]
    if razorpay_payment_id: payment_ref=razorpay_payment_id;payment_status='Booking Fee Paid'
    elif payment_method=='UPI': payment_ref=upi_id or 'UPI-'+appt_id;payment_status='Booking Fee Paid'
    elif payment_method=='Cash': payment_ref='CASH-'+appt_id;payment_status='Pay at Counter'
    else: payment_ref='CARD-'+appt_id;payment_status='Booking Fee Paid'
    conn=get_db()
    doctor=conn.execute("SELECT * FROM doctors WHERE id=?",(appt['doctor_id'],)).fetchone()
    patient=conn.execute("SELECT * FROM patients WHERE id=?",(session['patient_id'],)).fetchone()
    conn.execute('''INSERT INTO appointments (appointment_id,patient_id,doctor_id,appointment_date,time_slot,symptoms,status,payment_method,payment_status,payment_ref,amount_paid,booking_fee)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?)''',(appt_id,session['patient_id'],appt['doctor_id'],appt['appointment_date'],appt['time_slot'],appt['symptoms'],'Confirmed',payment_method,payment_status,payment_ref,BOOKING_FEE,BOOKING_FEE))
    conn.commit();new_appt=conn.execute("SELECT * FROM appointments WHERE appointment_id=?",(appt_id,)).fetchone();conn.close()
    session.pop('pending_appointment',None)
    if patient and doctor and new_appt:
        send_booking_confirmation_email(patient,doctor,new_appt)
    if doctor: add_notification(session['patient_id'],f"✅ Appointment confirmed with {doctor['name']} on {appt['appointment_date']} at {appt['time_slot']}.","   /dashboard")
    remaining_fee=int(doctor['fee'])-BOOKING_FEE if doctor else 0
    return render_template('confirmation.html',appt_id=appt_id,doctor=doctor,patient=patient,appt=new_appt,
        payment_method=payment_method,payment_ref=payment_ref,booking_fee=BOOKING_FEE,remaining_fee=remaining_fee)

@app.route('/cancel/<int:appt_id>',methods=['POST'])
def cancel_appointment(appt_id):
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db()
    appt=conn.execute("SELECT * FROM appointments WHERE id=? AND patient_id=?",(appt_id,session['patient_id'])).fetchone()
    if appt:
        conn.execute("UPDATE appointments SET status='Cancelled' WHERE id=? AND patient_id=?",(appt_id,session['patient_id']))
        conn.commit()
        add_notification(session['patient_id'],f"❌ Appointment (ID: {appt['appointment_id']}) cancelled.","/dashboard")
        # Send cancellation confirmation email to patient
        patient=conn.execute("SELECT * FROM patients WHERE id=?",(session['patient_id'],)).fetchone()
        doctor=conn.execute("SELECT * FROM doctors WHERE id=?",(appt['doctor_id'],)).fetchone()
        if patient and doctor:
            send_patient_self_cancellation_email(patient, doctor, appt)
    conn.close();flash('Appointment cancelled.','success');return redirect(url_for('dashboard'))

@app.route('/reschedule/<int:appt_id>',methods=['GET','POST'])
def reschedule_appointment(appt_id):
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db()
    appt=conn.execute('''SELECT a.*,d.name as doctor_name,d.specialization,d.available_days,d.slots
        FROM appointments a JOIN doctors d ON a.doctor_id=d.id
        WHERE a.id=? AND a.patient_id=? AND a.status="Confirmed"''',(appt_id,session['patient_id'])).fetchone()
    if not appt: conn.close();flash('Appointment not found or cannot be rescheduled.','error');return redirect(url_for('dashboard'))
    appt_date=datetime.strptime(appt['appointment_date'],'%Y-%m-%d').date()
    if appt_date<=date.today(): conn.close();flash('You can only reschedule future appointments.','error');return redirect(url_for('dashboard'))
    leaves=conn.execute("SELECT leave_date FROM doctor_leaves WHERE doctor_id=?",(appt['doctor_id'],)).fetchall()
    leave_dates=[l['leave_date'] for l in leaves]
    if request.method=='POST':
        new_date=request.form['new_date'];new_slot=request.form['new_slot']
        conflict=conn.execute("SELECT id FROM appointments WHERE doctor_id=? AND appointment_date=? AND time_slot=? AND status='Confirmed' AND id!=?",(appt['doctor_id'],new_date,new_slot,appt_id)).fetchone()
        if conflict: flash('That slot is already booked. Please choose a different time.','error')
        elif new_date in leave_dates: flash('Doctor is on leave that day.','error')
        else:
            old_date = appt['appointment_date']
            old_slot = appt['time_slot']
            conn.execute("UPDATE appointments SET appointment_date=?,time_slot=? WHERE id=? AND patient_id=?",(new_date,new_slot,appt_id,session['patient_id']))
            conn.commit()
            add_notification(session['patient_id'],f"🔄 Appointment rescheduled to {new_date} at {new_slot} with {appt['doctor_name']}.","/dashboard")
            # Send reschedule confirmation email
            patient=conn.execute("SELECT * FROM patients WHERE id=?",(session['patient_id'],)).fetchone()
            send_reschedule_email(patient, appt['doctor_name'], appt['appointment_id'], old_date, old_slot, new_date, new_slot)
            flash('Appointment rescheduled successfully!','success');conn.close();return redirect(url_for('dashboard'))
    conn.close();return render_template('reschedule.html',appt=appt,leave_dates=leave_dates,booking_fee=BOOKING_FEE)

@app.route('/rate/<int:appt_id>',methods=['POST'])
def rate_doctor(appt_id):
    if 'patient_id' not in session: return redirect(url_for('login'))
    rating=int(request.form['rating']);review=request.form.get('review','').strip()
    conn=get_db();appt=conn.execute("SELECT * FROM appointments WHERE id=? AND patient_id=? AND status='Confirmed'",(appt_id,session['patient_id'])).fetchone()
    if appt and 1<=rating<=5:
        try:
            conn.execute("INSERT INTO doctor_ratings (doctor_id,patient_id,appointment_id,rating,review) VALUES (?,?,?,?,?)",(appt['doctor_id'],session['patient_id'],appt_id,rating,review))
            flash('Thank you for your rating!','success')
        except sqlite3.IntegrityError:
            conn.execute("UPDATE doctor_ratings SET rating=?,review=? WHERE appointment_id=?",(rating,review,appt_id));flash('Rating updated!','success')
        conn.commit()
    conn.close();return redirect(url_for('dashboard'))

@app.route('/prescription/<int:appt_id>')
def prescription_pdf(appt_id):
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db()
    appt=conn.execute('''SELECT a.*,d.name as doctor_name,d.specialization,d.qualification,d.fee,
        p.name as patient_name,p.email,p.phone,p.dob,p.gender,p.address
        FROM appointments a JOIN doctors d ON a.doctor_id=d.id JOIN patients p ON a.patient_id=p.id
        WHERE a.id=? AND a.patient_id=?''',(appt_id,session['patient_id'])).fetchone()
    conn.close()
    if not appt: flash('Prescription not found.','error');return redirect(url_for('dashboard'))
    return render_template('prescription.html',appt=appt,booking_fee=BOOKING_FEE)

@app.route('/prescription/download/<int:appt_id>')
def prescription_download(appt_id):
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db()
    appt=conn.execute('''SELECT a.*,d.name as doctor_name,d.specialization,d.qualification,d.fee,
        p.name as patient_name,p.email,p.phone,p.dob,p.gender,p.address
        FROM appointments a JOIN doctors d ON a.doctor_id=d.id JOIN patients p ON a.patient_id=p.id
        WHERE a.id=? AND a.patient_id=?''',(appt_id,session['patient_id'])).fetchone()
    conn.close()
    if not appt: flash('Prescription not found.','error');return redirect(url_for('dashboard'))
    buffer=io.BytesIO()
    doc=SimpleDocTemplate(buffer,pagesize=A4,rightMargin=2*cm,leftMargin=2*cm,topMargin=2*cm,bottomMargin=2*cm)
    styles=getSampleStyleSheet()
    teal=colors.HexColor('#0d9488');navy=colors.HexColor('#0a1628')
    title_style=ParagraphStyle('t',parent=styles['Heading1'],textColor=colors.white,fontSize=16)
    sub_style=ParagraphStyle('s',parent=styles['Normal'],textColor=colors.HexColor('#14b8a6'),fontSize=9)
    label_style=ParagraphStyle('l',parent=styles['Normal'],textColor=colors.HexColor('#64748b'),fontSize=9,fontName='Helvetica-Bold')
    value_style=ParagraphStyle('v',parent=styles['Normal'],textColor=navy,fontSize=10)
    section_style=ParagraphStyle('sec',parent=styles['Heading2'],textColor=teal,fontSize=11,spaceBefore=10,spaceAfter=4)
    story=[]
    header_data=[[Paragraph('<b>SmartCare Hospital</b>',title_style),Paragraph('PRESCRIPTION / MEDICAL REPORT',sub_style)]]
    ht=Table(header_data,colWidths=[12*cm,5*cm])
    ht.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,-1),navy),('PADDING',(0,0),(-1,-1),14),('VALIGN',(0,0),(-1,-1),'MIDDLE'),('ALIGN',(1,0),(1,0),'RIGHT')]))
    story.append(ht);story.append(Spacer(1,0.4*cm))
    info_data=[
        [Paragraph('PATIENT INFORMATION',label_style),Paragraph('DOCTOR INFORMATION',label_style)],
        [Paragraph(f"<b>{appt['patient_name']}</b>",value_style),Paragraph(f"<b>{appt['doctor_name']}</b>",value_style)],
        [Paragraph(f"Gender: {appt['gender'] or 'N/A'}",styles['Normal']),Paragraph(f"{appt['specialization']}",styles['Normal'])],
        [Paragraph(f"Phone: {appt['phone']}",styles['Normal']),Paragraph(f"Qual: {appt['qualification']}",styles['Normal'])],
        [Paragraph(f"DOB: {appt['dob'] or 'N/A'}",styles['Normal']),Paragraph(f"ID: {appt['appointment_id']}",styles['Normal'])],
        [Paragraph(f"Date: {appt['appointment_date']} | Time: {appt['time_slot']}",styles['Normal']),Paragraph('',styles['Normal'])],
    ]
    it=Table(info_data,colWidths=[8.5*cm,8.5*cm])
    it.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#f1f5f9')),('BOX',(0,0),(-1,-1),0.5,colors.HexColor('#e2e8f0')),('INNERGRID',(0,0),(-1,-1),0.5,colors.HexColor('#e2e8f0')),('PADDING',(0,0),(-1,-1),7)]))
    story.append(it);story.append(Spacer(1,0.4*cm))
    def section_box(title,content):
        story.append(Paragraph(title,section_style));story.append(HRFlowable(width="100%",thickness=1,color=teal));story.append(Spacer(1,0.2*cm))
        if content and content.strip():
            for line in content.strip().split('\n'):
                if line.strip(): story.append(Paragraph(f"• {line.strip()}",styles['Normal']))
        else: story.append(Paragraph('<i>Not provided</i>',styles['Italic']))
        story.append(Spacer(1,0.3*cm))
    section_box('Symptoms / Chief Complaints',appt['prescription_symptoms'])
    section_box('Prescribed Medicines',appt['prescription_medicines'])
    section_box("Doctor's Notes / Advice",appt['prescription_notes'])
    section_box('Follow-up Instructions',appt['prescription_follow_up'])
    story.append(Spacer(1,0.5*cm));story.append(HRFlowable(width="100%",thickness=0.5,color=colors.HexColor('#e2e8f0')))
    story.append(Paragraph('<font color="#94a3b8" size="8">This prescription is generated electronically. Emergency: 108 | Ambulance: 102</font>',styles['Normal']))
    doc.build(story);buffer.seek(0)
    response=make_response(buffer.read())
    response.headers['Content-Type']='application/pdf'
    response.headers['Content-Disposition']=f'attachment; filename=Prescription_{appt["appointment_id"]}.pdf'
    return response

@app.route('/api/notifications')
def api_notifications():
    if 'patient_id' not in session: return jsonify([])
    conn=get_db()
    notifs=conn.execute("SELECT * FROM notifications WHERE patient_id=? ORDER BY created_at DESC LIMIT 20",(session['patient_id'],)).fetchall()
    conn.close();return jsonify([dict(n) for n in notifs])

@app.route('/notifications/mark-read',methods=['POST'])
def mark_notifications_read():
    if 'patient_id' not in session: return jsonify({'ok':False})
    conn=get_db();conn.execute("UPDATE notifications SET is_read=1 WHERE patient_id=?",(session['patient_id'],));conn.commit();conn.close()
    return jsonify({'ok':True})

@app.route('/my-queue/<int:appt_id>')
def my_queue(appt_id):
    if 'patient_id' not in session: return redirect(url_for('login'))
    conn=get_db()
    appt=conn.execute('''SELECT a.*,d.name as doctor_name,d.specialization FROM appointments a
        JOIN doctors d ON a.doctor_id=d.id WHERE a.id=? AND a.patient_id=? AND a.status="Confirmed"''',(appt_id,session['patient_id'])).fetchone()
    if not appt: conn.close();flash('Appointment not found.','error');return redirect(url_for('dashboard'))
    if appt['appointment_date']!=date.today().isoformat(): conn.close();flash('Queue is only available on appointment day.','error');return redirect(url_for('dashboard'))
    ahead=conn.execute('''SELECT COUNT(*) FROM appointments WHERE doctor_id=? AND appointment_date=? AND status="Confirmed" AND queue_status="Waiting" AND time_slot<=? AND id<?''',(appt['doctor_id'],appt['appointment_date'],appt['time_slot'],appt_id)).fetchone()[0]
    conn.close();return render_template('my_queue.html',appt=appt,ahead=ahead)

@app.route('/api/slots/<int:doctor_id>')
def get_slots(doctor_id):
    conn=get_db();doctor=conn.execute("SELECT * FROM doctors WHERE id=?",(doctor_id,)).fetchone();conn.close()
    if doctor: return jsonify({'slots':doctor['slots'].split(','),'days':doctor['available_days'].split(',')})
    return jsonify({'slots':[],'days':[]})

ADMIN_USERNAME = os.environ.get('ADMIN_USERNAME', 'admin')
ADMIN_PASSWORD = hash_password(os.environ.get('ADMIN_PASSWORD', 'admin123'))   # change in .env for real use
def admin_required(): return session.get('admin_logged_in')

@app.route('/admin/login',methods=['GET','POST'])
def admin_login():
    if request.method=='POST':
        if request.form['username']==ADMIN_USERNAME and hash_password(request.form['password'])==ADMIN_PASSWORD:
            session['admin_logged_in']=True;return redirect(url_for('admin_dashboard'))
        flash('Invalid admin credentials.','error')
    return render_template('admin_login.html')

@app.route('/admin/logout')
def admin_logout(): session.pop('admin_logged_in',None);return redirect(url_for('admin_login'))


@app.route('/admin')
def admin_dashboard():
    if not admin_required(): return redirect(url_for('admin_login'))
    conn=get_db()
    total_appts=conn.execute("SELECT COUNT(*) FROM appointments").fetchone()[0]
    confirmed=conn.execute("SELECT COUNT(*) FROM appointments WHERE status='Confirmed'").fetchone()[0]
    cancelled=conn.execute("SELECT COUNT(*) FROM appointments WHERE status='Cancelled'").fetchone()[0]
    pending=conn.execute("SELECT COUNT(*) FROM appointments WHERE status='Pending'").fetchone()[0]
    total_patients=conn.execute("SELECT COUNT(*) FROM patients").fetchone()[0]
    total_doctors=conn.execute("SELECT COUNT(*) FROM doctors").fetchone()[0]
    paid_count=conn.execute("SELECT COUNT(*) FROM appointments WHERE payment_status LIKE '%Paid%'").fetchone()[0]
    cash_count=conn.execute("SELECT COUNT(*) FROM appointments WHERE payment_status='Pay at Counter'").fetchone()[0]
    total_revenue=conn.execute("SELECT COALESCE(SUM(booking_fee),0) FROM appointments WHERE payment_status='Booking Fee Paid'").fetchone()[0]
    pay_methods=conn.execute("SELECT payment_method,COUNT(*) as cnt FROM appointments WHERE payment_method IS NOT NULL GROUP BY payment_method").fetchall()
    doc_stats=conn.execute("""SELECT d.name,d.specialization,COUNT(a.id) as total,
        SUM(CASE WHEN a.status='Confirmed' THEN 1 ELSE 0 END) as confirmed,
        SUM(CASE WHEN a.status='Cancelled' THEN 1 ELSE 0 END) as cancelled,
        COALESCE(SUM(CASE WHEN a.payment_status='Booking Fee Paid' THEN a.booking_fee ELSE 0 END),0) as revenue,
        COALESCE(AVG(r.rating),0) as avg_rating,COUNT(DISTINCT r.id) as rating_count
        FROM doctors d LEFT JOIN appointments a ON d.id=a.doctor_id LEFT JOIN doctor_ratings r ON d.id=r.doctor_id GROUP BY d.id ORDER BY total DESC""").fetchall()
    recent=conn.execute("""SELECT a.*,p.name as patient_name,p.phone,d.name as doctor_name,d.specialization,d.fee
        FROM appointments a JOIN patients p ON a.patient_id=p.id JOIN doctors d ON a.doctor_id=d.id ORDER BY a.created_at DESC LIMIT 15""").fetchall()
    today_appts=conn.execute("""SELECT a.*,p.name as patient_name,p.phone,d.name as doctor_name,d.specialization
        FROM appointments a JOIN patients p ON a.patient_id=p.id JOIN doctors d ON a.doctor_id=d.id
        WHERE a.appointment_date=? AND a.status='Confirmed' ORDER BY a.time_slot""",(date.today().isoformat(),)).fetchall()
    conn.close()
    return render_template('admin_dashboard.html',total_appts=total_appts,confirmed=confirmed,cancelled=cancelled,pending=pending,
        total_patients=total_patients,total_doctors=total_doctors,paid_count=paid_count,cash_count=cash_count,
        total_revenue=total_revenue,pay_methods=pay_methods,doc_stats=doc_stats,recent=recent,today_appts=today_appts,booking_fee=BOOKING_FEE)

@app.route('/admin/appointments')
def admin_appointments():
    if not admin_required(): return redirect(url_for('admin_login'))
    status_filter=request.args.get('status','');pay_filter=request.args.get('payment','');search=request.args.get('search','')
    conn=get_db()
    query="SELECT a.*,p.name as patient_name,p.email,p.phone,d.name as doctor_name,d.specialization,d.fee FROM appointments a JOIN patients p ON a.patient_id=p.id JOIN doctors d ON a.doctor_id=d.id WHERE 1=1"
    params=[]
    if status_filter: query+=" AND a.status=?";params.append(status_filter)
    if pay_filter: query+=" AND a.payment_method=?";params.append(pay_filter)
    if search: query+=" AND (p.name LIKE ? OR a.appointment_id LIKE ? OR d.name LIKE ?)";params+=['%'+search+'%','%'+search+'%','%'+search+'%']
    query+=" ORDER BY a.created_at DESC"
    appointments=conn.execute(query,params).fetchall();conn.close()
    return render_template('admin_appointments.html',appointments=appointments,status_filter=status_filter,pay_filter=pay_filter,search=search,booking_fee=BOOKING_FEE)

@app.route('/admin/cancel/<int:appt_id>',methods=['POST'])
def admin_cancel(appt_id):
    if not admin_required(): return redirect(url_for('admin_login'))
    cancel_reason = request.form.get('cancel_reason', '')
    conn=get_db()
    appt=conn.execute("SELECT * FROM appointments WHERE id=?",(appt_id,)).fetchone()
    patient=conn.execute("SELECT * FROM patients WHERE id=?",(appt['patient_id'],)).fetchone()
    doctor=conn.execute("SELECT * FROM doctors WHERE id=?",(appt['doctor_id'],)).fetchone()
    conn.execute("UPDATE appointments SET status='Cancelled', cancel_reason=? WHERE id=?",(cancel_reason, appt_id))
    conn.commit()
    # Re-fetch appt so cancel_reason is included
    appt=conn.execute("SELECT * FROM appointments WHERE id=?",(appt_id,)).fetchone()
    conn.close()
    send_cancellation_email(patient,doctor,appt)
    add_notification(appt['patient_id'],f"❌ Your appointment (ID: {appt['appointment_id']}) was cancelled by admin.","/dashboard")
    flash('Appointment cancelled. Patient notified.','success');return redirect(request.referrer or url_for('admin_appointments'))

@app.route('/admin/update_status/<int:appt_id>',methods=['POST'])
def admin_update_status(appt_id):
    if not admin_required(): return redirect(url_for('admin_login'))
    new_status = request.form.get('status')
    conn = get_db()
    appt = conn.execute("SELECT * FROM appointments WHERE id=?", (appt_id,)).fetchone()
    conn.execute("UPDATE appointments SET status=? WHERE id=?", (new_status, appt_id))
    conn.commit()
    if appt and new_status in ('Confirmed', 'Approved'):
        patient = conn.execute("SELECT * FROM patients WHERE id=?", (appt['patient_id'],)).fetchone()
        doctor = conn.execute("SELECT * FROM doctors WHERE id=?", (appt['doctor_id'],)).fetchone()
        if patient and doctor:
            send_approval_email(patient, doctor, appt)
            add_notification(appt['patient_id'], f"✅ Your appointment (ID: {appt['appointment_id']}) has been approved by admin.", "/dashboard")
    conn.close()
    flash('Status updated. Patient notified by email.' if new_status in ('Confirmed','Approved') else 'Status updated.', 'success')
    return redirect(request.referrer or url_for('admin_appointments'))

@app.route('/admin/update_payment/<int:appt_id>',methods=['POST'])
def admin_update_payment(appt_id):
    if not admin_required(): return redirect(url_for('admin_login'))
    conn=get_db();conn.execute("UPDATE appointments SET payment_status=? WHERE id=?",(request.form.get('payment_status'),appt_id));conn.commit();conn.close()
    flash('Payment updated.','success');return redirect(request.referrer or url_for('admin_appointments'))

@app.route('/admin/prescription/<int:appt_id>',methods=['POST'])
def admin_add_prescription(appt_id):
    if not admin_required(): return redirect(url_for('admin_login'))
    symptoms=request.form.get('prescription_symptoms','').strip()
    medicines=request.form.get('prescription_medicines','').strip()
    notes=request.form.get('prescription_notes','').strip()
    follow_up=request.form.get('prescription_follow_up','').strip()
    legacy=f"Symptoms: {symptoms}\n\nMedicines:\n{medicines}\n\nNotes: {notes}\n\nFollow-up: {follow_up}"
    conn=get_db();appt=conn.execute("SELECT * FROM appointments WHERE id=?",(appt_id,)).fetchone()
    conn.execute("UPDATE appointments SET prescription_symptoms=?,prescription_medicines=?,prescription_notes=?,prescription_follow_up=?,prescription=? WHERE id=?",(symptoms,medicines,notes,follow_up,legacy,appt_id))
    conn.commit()
    if appt: add_notification(appt['patient_id'],f"📄 Your prescription is ready for appointment ID: {appt['appointment_id']}. Download it from your dashboard.","/dashboard")
    conn.close();flash('Prescription saved successfully.','success');return redirect(request.referrer or url_for('admin_appointments'))

@app.route('/admin/prescription/view/<int:appt_id>')
def admin_view_prescription(appt_id):
    if not admin_required(): return redirect(url_for('admin_login'))
    conn=get_db()
    appt=conn.execute('''SELECT a.*,d.name as doctor_name,d.specialization,d.qualification,d.fee,
        p.name as patient_name,p.email,p.phone,p.dob,p.gender,p.address
        FROM appointments a JOIN doctors d ON a.doctor_id=d.id JOIN patients p ON a.patient_id=p.id WHERE a.id=?''',(appt_id,)).fetchone()
    conn.close()
    if not appt: flash('Not found.','error');return redirect(url_for('admin_appointments'))
    return render_template('prescription.html',appt=appt,booking_fee=BOOKING_FEE,is_admin=True)

@app.route('/admin/patients')
def admin_patients():
    if not admin_required(): return redirect(url_for('admin_login'))
    search=request.args.get('search','');conn=get_db()
    patients=conn.execute("SELECT * FROM patients WHERE name LIKE ? OR email LIKE ? OR phone LIKE ?",('%'+search+'%','%'+search+'%','%'+search+'%')).fetchall() if search else conn.execute("SELECT * FROM patients ORDER BY created_at DESC").fetchall()
    appt_counts={p['id']:conn.execute("SELECT COUNT(*) FROM appointments WHERE patient_id=?",(p['id'],)).fetchone()[0] for p in patients}
    conn.close();return render_template('admin_patients.html',patients=patients,appt_counts=appt_counts,search=search)

@app.route('/admin/doctor-leaves')
def admin_doctor_leaves():
    if not admin_required(): return redirect(url_for('admin_login'))
    conn=get_db()
    doctors=conn.execute("SELECT * FROM doctors ORDER BY name").fetchall()
    leaves=conn.execute('''SELECT dl.*,d.name as doctor_name,d.specialization FROM doctor_leaves dl
        JOIN doctors d ON dl.doctor_id=d.id ORDER BY dl.leave_date DESC''').fetchall()
    conn.close();return render_template('admin_doctor_leaves.html',doctors=doctors,leaves=leaves)

@app.route('/admin/doctor-leaves/add',methods=['POST'])
def admin_add_leave():
    if not admin_required(): return redirect(url_for('admin_login'))
    doctor_id=request.form['doctor_id'];leave_date=request.form['leave_date'];reason=request.form.get('reason','').strip()
    conn=get_db()
    existing=conn.execute("SELECT id FROM doctor_leaves WHERE doctor_id=? AND leave_date=?",(doctor_id,leave_date)).fetchone()
    if existing: flash('Leave already marked for this doctor on this date.','error')
    else:
        conn.execute("INSERT INTO doctor_leaves (doctor_id,leave_date,reason) VALUES (?,?,?)",(doctor_id,leave_date,reason));conn.commit()
        flash('Doctor leave added successfully.','success')
    conn.close();return redirect(url_for('admin_doctor_leaves'))

@app.route('/admin/doctor-leaves/delete/<int:leave_id>',methods=['POST'])
def admin_delete_leave(leave_id):
    if not admin_required(): return redirect(url_for('admin_login'))
    conn=get_db();conn.execute("DELETE FROM doctor_leaves WHERE id=?",(leave_id,));conn.commit();conn.close()
    flash('Leave removed.','success');return redirect(url_for('admin_doctor_leaves'))

@app.route('/admin/export/appointments')
def admin_export_appointments():
    if not admin_required(): return redirect(url_for('admin_login'))
    fmt=request.args.get('format','csv');conn=get_db()
    rows=conn.execute('''SELECT a.appointment_id,p.name,p.email,p.phone,d.name,d.specialization,
        a.appointment_date,a.time_slot,a.status,a.payment_method,a.payment_status,a.booking_fee,a.symptoms,a.created_at
        FROM appointments a JOIN patients p ON a.patient_id=p.id JOIN doctors d ON a.doctor_id=d.id ORDER BY a.created_at DESC''').fetchall()
    conn.close()
    headers=['Appointment ID','Patient Name','Email','Phone','Doctor','Specialization','Date','Time Slot','Status','Payment Method','Payment Status','Booking Fee','Symptoms','Booked At']
    if fmt=='excel':
        wb=Workbook();ws=wb.active;ws.title="Appointments"
        hf=PatternFill(start_color="0A1628",end_color="0A1628",fill_type="solid")
        for ci,h in enumerate(headers,1):
            cell=ws.cell(row=1,column=ci,value=h);cell.fill=hf;cell.font=Font(color="FFFFFF",bold=True);cell.alignment=Alignment(horizontal='center')
        for ri,row in enumerate(rows,2):
            for ci,val in enumerate(row,1): ws.cell(row=ri,column=ci,value=val)
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width=min(max((len(str(c.value)) if c.value else 0) for c in col)+4,40)
        output=io.BytesIO();wb.save(output);output.seek(0)
        r=make_response(output.read());r.headers['Content-Type']='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        r.headers['Content-Disposition']=f'attachment; filename=appointments_{date.today()}.xlsx';return r
    output=io.StringIO();writer=csv.writer(output);writer.writerow(headers)
    for row in rows: writer.writerow(list(row))
    r=make_response(output.getvalue());r.headers['Content-Type']='text/csv';r.headers['Content-Disposition']=f'attachment; filename=appointments_{date.today()}.csv';return r

@app.route('/admin/export/patients')
def admin_export_patients():
    if not admin_required(): return redirect(url_for('admin_login'))
    fmt=request.args.get('format','csv');conn=get_db()
    rows=conn.execute('''SELECT p.name,p.email,p.phone,p.dob,p.gender,p.address,COUNT(a.id),p.created_at
        FROM patients p LEFT JOIN appointments a ON p.id=a.patient_id GROUP BY p.id ORDER BY p.created_at DESC''').fetchall()
    conn.close()
    headers=['Name','Email','Phone','Date of Birth','Gender','Address','Total Appointments','Registered At']
    if fmt=='excel':
        wb=Workbook();ws=wb.active;ws.title="Patients"
        hf=PatternFill(start_color="0A1628",end_color="0A1628",fill_type="solid")
        for ci,h in enumerate(headers,1):
            cell=ws.cell(row=1,column=ci,value=h);cell.fill=hf;cell.font=Font(color="FFFFFF",bold=True)
        for ri,row in enumerate(rows,2):
            for ci,val in enumerate(row,1): ws.cell(row=ri,column=ci,value=val)
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width=min(max((len(str(c.value)) if c.value else 0) for c in col)+4,40)
        output=io.BytesIO();wb.save(output);output.seek(0)
        r=make_response(output.read());r.headers['Content-Type']='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        r.headers['Content-Disposition']=f'attachment; filename=patients_{date.today()}.xlsx';return r
    output=io.StringIO();writer=csv.writer(output);writer.writerow(headers)
    for row in rows: writer.writerow(list(row))
    r=make_response(output.getvalue());r.headers['Content-Type']='text/csv';r.headers['Content-Disposition']=f'attachment; filename=patients_{date.today()}.csv';return r

@app.route('/admin/queue')
def admin_queue():
    if not admin_required(): return redirect(url_for('admin_login'))
    queue_date=request.args.get('date',date.today().isoformat());doctor_id=request.args.get('doctor_id','')
    conn=get_db();doctors=conn.execute("SELECT * FROM doctors ORDER BY name").fetchall()
    query='''SELECT a.*,p.name as patient_name,p.phone,d.name as doctor_name,d.specialization
        FROM appointments a JOIN patients p ON a.patient_id=p.id JOIN doctors d ON a.doctor_id=d.id
        WHERE a.appointment_date=? AND a.status="Confirmed"'''
    params=[queue_date]
    if doctor_id: query+=' AND a.doctor_id=?';params.append(doctor_id)
    query+=' ORDER BY d.name,a.time_slot'
    queue=conn.execute(query,params).fetchall();conn.close()
    return render_template('admin_queue.html',queue=queue,queue_date=queue_date,doctors=doctors,selected_doctor=doctor_id)

@app.route('/admin/queue/update/<int:appt_id>',methods=['POST'])
def admin_queue_update(appt_id):
    if not admin_required(): return redirect(url_for('admin_login'))
    new_status=request.form.get('queue_status');conn=get_db()
    appt=conn.execute("SELECT * FROM appointments WHERE id=?",(appt_id,)).fetchone()
    conn.execute("UPDATE appointments SET queue_status=? WHERE id=?",(new_status,appt_id));conn.commit()
    if appt and new_status=='Called In': add_notification(appt['patient_id'],"🔔 You have been called in! Please proceed to the doctor's room.","/dashboard")
    conn.close();return redirect(request.referrer or url_for('admin_queue'))

@app.context_processor
def inject_globals(): return {'now':date.today().isoformat(),'booking_fee':BOOKING_FEE}

if __name__=='__main__':
    init_db()
    app.run(debug=os.environ.get('FLASK_DEBUG', '0') == '1', port=5000)
