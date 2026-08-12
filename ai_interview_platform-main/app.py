import os
import random
import PyPDF2
import google.generativeai as genai
from flask import *
from reportlab.pdfgen import canvas
from reportlab.lib.colors import gold, darkblue
from reportlab.lib.pagesizes import letter
from flask import send_file
from flask_mail import Mail, Message
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import smtplib
import datetime
import subprocess
import pymysql
from werkzeug.utils import secure_filename
from flask import Flask, render_template, request, redirect, flash, session
from werkzeug.security import generate_password_hash, check_password_hash
from dotenv import load_dotenv
try:
    import openpyxl
except ImportError:
    import subprocess as _sp, sys as _sys
    _sp.check_call([_sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl

# Load environment variables from .env file (for local development)
load_dotenv()

app = Flask(__name__)

# ─── Gemini AI ────────────────────────────────────────────────
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
if GEMINI_API_KEY:
    genai.configure(api_key=GEMINI_API_KEY)

# ─── Secret Key ───────────────────────────────────────────────
app.secret_key = os.getenv("SECRET_KEY", "change-me-in-production")

# ─── Upload Folder ────────────────────────────────────────────
UPLOAD_FOLDER = 'static/uploads'
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs('static/resumes', exist_ok=True)

# ─── MySQL Config ─────────────────────────────────────────────
# --- MySQL Config (pure pymysql - Vercel compatible) ---
DB_CONFIG = {
    'host':     os.getenv('MYSQL_HOST',     'localhost'),
    'user':     os.getenv('MYSQL_USER',     'root'),
    'password': os.getenv('MYSQL_PASSWORD', '1234'),
    'db':       os.getenv('MYSQL_DB',       'ai_interview_platform'),
    'port':     int(os.getenv('MYSQL_PORT', 3306)),
    'charset':  'utf8mb4',
    'autocommit': True,
}

def get_db():
    return pymysql.connect(**DB_CONFIG)

# ─── Mail Config ──────────────────────────────────────────────
app.config['MAIL_SERVER']   = 'smtp.gmail.com'
app.config['MAIL_PORT']     = 587
app.config['MAIL_USE_TLS']  = True
app.config['MAIL_USERNAME'] = os.getenv("MAIL_USERNAME", "")
app.config['MAIL_PASSWORD'] = os.getenv("MAIL_PASSWORD", "")
mail = Mail(app)


# ─────────────────────────────────────────────────────────────
# EXCEL QUESTION LOADERS  (random each visit)
# ─────────────────────────────────────────────────────────────
QUIZ_EXCEL_PATH = os.path.join("data", "quiz_questions.xlsx")
HR_EXCEL_PATH   = os.path.join("data", "hr_questions.xlsx")


def load_quiz_questions(n=5):
    """Return n random quiz questions from the Excel file."""
    questions = []
    try:
        wb = openpyxl.load_workbook(QUIZ_EXCEL_PATH, read_only=True, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] and row[5]:
                questions.append({
                    "question": str(row[0]),
                    "options":  [str(o) for o in row[1:5] if o],
                    "answer":   str(row[5])
                })
        wb.close()
    except Exception:
        # Fallback
        questions = [
            {"question": "Python is a?",    "options": ["Programming Language","Database","Browser","OS"], "answer": "Programming Language"},
            {"question": "HTML stands for?","options": ["HyperText Markup Language","HighText Machine Language","Home Tool","Hyperlinks Text"], "answer": "HyperText Markup Language"},
            {"question": "CSS is used for?","options": ["Styling","Database","Backend","Server"], "answer": "Styling"},
        ]
    return random.sample(questions, min(n, len(questions)))


def load_hr_questions(n=8):
    """Return n random HR questions from the Excel file."""
    questions = []
    try:
        wb = openpyxl.load_workbook(HR_EXCEL_PATH, read_only=True, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0]:
                questions.append({
                    "question": str(row[0]),
                    "tips":     str(row[1]) if row[1] else ""
                })
        wb.close()
    except Exception:
        questions = [
            {"question": "Tell me about yourself.", "tips": "Briefly describe your background, skills, and goals."},
            {"question": "What are your strengths?", "tips": "Pick 2-3 job-relevant strengths with examples."},
        ]
    return random.sample(questions, min(n, len(questions)))


# ─────────────────────────────────────────────────────────────
# HOME
# ─────────────────────────────────────────────────────────────
@app.route('/')
def home():
    return render_template('index.html')


# ─────────────────────────────────────────────────────────────
# REGISTER
# ─────────────────────────────────────────────────────────────
@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        name     = request.form['name']
        email    = request.form['email']
        password = request.form['password']

        hashed_password = generate_password_hash(password)

        conn = get_db()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO users(name,email,password) VALUES(%s,%s,%s)",
            (name, email, hashed_password)
        )
        conn.commit()
        cur.close()
        conn.close()

        flash("Registration Successful! Please log in.", "success")
        return redirect('/login')

    return render_template('register.html')


# ─────────────────────────────────────────────────────────────
# LOGIN
# ─────────────────────────────────────────────────────────────
@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email    = request.form['email']
        password = request.form['password']

        conn = get_db()
        cur = conn.cursor()
        cursor.execute("SELECT * FROM users WHERE email=%s", (email,))
        user = cursor.fetchone()
        cursor.close()

        if user and check_password_hash(user[3], password):
            session['user']    = user[1]   # name
            session['user_id'] = user[0]   # id
            flash("Login successful! Welcome back.", "success")
            return redirect('/dashboard')
        else:
            flash("Invalid email or password.", "danger")

    return render_template('login.html')


# ─────────────────────────────────────────────────────────────
# FORGOT PASSWORD
# ─────────────────────────────────────────────────────────────
@app.route('/forgot_password', methods=['GET', 'POST'])
def forgot_password():
    if request.method == 'POST':
        email = request.form['email']

        conn = get_db()
        cur = conn.cursor()
        cur.execute("SELECT * FROM users WHERE email=%s", (email,))
        user = cur.fetchone()
        cur.close()
        conn.close()

        if user:
            otp = str(random.randint(100000, 999999))
            session['reset_email'] = email
            session['reset_otp']   = otp

            sender_email    = os.getenv("MAIL_USERNAME", "")
            sender_password = os.getenv("MAIL_PASSWORD", "")

            msg = MIMEText(f"Your OTP Code is: {otp}\n\nThis OTP is valid for 10 minutes.")
            msg['Subject'] = "Password Reset OTP — AI Interview Platform"
            msg['From']    = sender_email
            msg['To']      = email

            try:
                server = smtplib.SMTP('smtp.gmail.com', 587)
                server.starttls()
                server.login(sender_email, sender_password)
                server.sendmail(sender_email, email, msg.as_string())
                server.quit()
                flash("OTP sent to your email!", "success")
            except Exception as e:
                flash(f"Email error: {str(e)}", "danger")

            return redirect('/verify_otp')
        else:
            flash("Email not found in our system.", "danger")

    return render_template('forgot_password.html')


@app.route('/verify_otp', methods=['GET', 'POST'])
def verify_otp():
    if request.method == 'POST':
        entered_otp = request.form['otp']
        if entered_otp == session.get('reset_otp'):
            return redirect('/reset_password')
        else:
            flash("Invalid OTP. Please try again.", "danger")

    return render_template('verify_otp.html')


@app.route('/reset_password', methods=['GET', 'POST'])
def reset_password():
    if 'reset_email' not in session:
        return redirect('/forgot_password')

    if request.method == 'POST':
        new_password     = request.form['password']
        confirm_password = request.form['confirm_password']

        if new_password != confirm_password:
            flash("Passwords do not match.", "danger")
            return render_template('reset_password.html')

        hashed = generate_password_hash(new_password)
        email  = session['reset_email']

        conn = get_db()
        cur = conn.cursor()
        cur.execute("UPDATE users SET password=%s WHERE email=%s", (hashed, email))
        conn.commit()
        cur.close()
        conn.close()

        session.pop('reset_email', None)
        session.pop('reset_otp', None)
        flash("Password reset successful! Please log in.", "success")
        return redirect('/login')

    return render_template('reset_password.html')


# ─────────────────────────────────────────────────────────────
# PROFILE PICTURE UPLOAD
# ─────────────────────────────────────────────────────────────
@app.route('/upload_profile', methods=['POST'])
def upload_profile():
    if 'user' not in session:
        return redirect('/login')

    file = request.files.get('profile_pic')
    if file and file.filename:
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        conn = get_db()
        cur = conn.cursor()
        cur.execute(
            "UPDATE users SET profile_pic=%s WHERE name=%s",
            (filename, session['user'])
        )
        conn.commit()
        cur.close()
        conn.close()
        flash("Profile picture updated!", "success")

    return redirect('/dashboard')


# ─────────────────────────────────────────────────────────────
# DASHBOARD
# ─────────────────────────────────────────────────────────────
@app.route('/dashboard')
def dashboard():
    if 'user' not in session:
        return redirect('/login')

    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        "SELECT name, email, ats_score, profile_pic FROM users WHERE name=%s",
        (session['user'],)
    )
    user = cur.fetchone()
    cur.close()
    conn.close()

    if not user:
        return redirect('/login')

    return render_template(
        'dashboard.html',
        username=user[0],
        email=user[1],
        ats_score=user[2] or 0,
        profile_pic=user[3] or ''
    )


# ─────────────────────────────────────────────────────────────
# CERTIFICATE (DOWNLOAD)
# ─────────────────────────────────────────────────────────────
@app.route('/certificate')
def certificate():
    if 'user' not in session:
        return redirect('/login')

    username = session['user']
    pdf_name = f"{username}_certificate.pdf"

    c = canvas.Canvas(pdf_name, pagesize=letter)
    width, height = letter

    c.setStrokeColor(gold);  c.setLineWidth(8)
    c.rect(30, 30, width - 60, height - 60)

    c.setFillColor(darkblue); c.setFont("Helvetica-Bold", 30)
    c.drawCentredString(width / 2, 700, "Certificate of Completion")

    c.setFont("Helvetica", 18)
    c.drawCentredString(width / 2, 640, "This certificate is proudly awarded to")

    c.setFillColor(gold); c.setFont("Helvetica-Bold", 28)
    c.drawCentredString(width / 2, 580, username)

    c.setFillColor(darkblue); c.setFont("Helvetica", 18)
    c.drawCentredString(width / 2, 520, "For successfully completing")

    c.setFont("Helvetica-Bold", 24)
    c.drawCentredString(width / 2, 470, "AI Interview Platform")

    today = datetime.date.today()
    c.setFont("Helvetica", 14)
    c.drawString(80, 120, f"Date: {today}")

    c.setFont("Helvetica-Bold", 16)
    c.drawString(420, 120, "Director")
    c.line(400, 140, 520, 140)
    c.save()

    return send_file(pdf_name, as_attachment=True)


# ─────────────────────────────────────────────────────────────
# CERTIFICATE (EMAIL)
# ─────────────────────────────────────────────────────────────
@app.route('/send_certificate')
def send_certificate():
    if 'user' not in session:
        return redirect('/login')

    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT email FROM users WHERE name=%s", (session['user'],))
    user_data = cur.fetchone()
    cur.close()
    conn.close()

    if not user_data:
        flash("User email not found.", "danger")
        return redirect('/dashboard')

    user_email = user_data[0]
    pdf_name   = "AI_Interview_Certificate.pdf"

    c = canvas.Canvas(pdf_name, pagesize=letter)
    width, height = letter

    c.setStrokeColor(gold);  c.setLineWidth(10)
    c.rect(30, 30, width - 60, height - 60)
    c.setStrokeColor(darkblue); c.setLineWidth(3)
    c.rect(50, 50, width - 100, height - 100)

    c.setFillColor(gold); c.setFont("Helvetica-Bold", 34)
    c.drawCentredString(width / 2, 700, "CERTIFICATE")
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(width / 2, 660, "OF ACHIEVEMENT")

    c.setFillColor(darkblue); c.setFont("Helvetica", 18)
    c.drawCentredString(width / 2, 590, "THIS CERTIFICATE IS PROUDLY PRESENTED TO")

    c.setFillColor(gold); c.setFont("Helvetica-Bold", 30)
    c.drawCentredString(width / 2, 530, session['user'])

    c.setFillColor(darkblue); c.setFont("Helvetica", 18)
    c.drawCentredString(width / 2, 470, "For Successfully Completing")
    c.setFont("Helvetica-Bold", 24)
    c.drawCentredString(width / 2, 430, "AI Interview Platform")

    c.setFont("Helvetica-Oblique", 16)
    c.drawCentredString(width / 2, 360, "Keep Learning • Keep Growing • Keep Achieving")

    today = datetime.date.today()
    c.setFont("Helvetica", 14)
    c.drawString(80, 140, f"Date: {today}")
    c.line(420, 160, 540, 160)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(445, 140, "Director")
    c.save()

    try:
        sender_email = os.getenv("MAIL_USERNAME", "")
        msg = Message(
            'AI Interview Platform Certificate',
            sender=sender_email,
            recipients=[user_email]
        )
        msg.body = f'''Hello {session['user']},

Congratulations!

You successfully completed the AI Interview Platform.

Keep learning and growing.

AI Interview Platform'''

        with open(pdf_name, "rb") as f:
            msg.attach(pdf_name, "application/pdf", f.read())

        mail.send(msg)
        flash("Certificate sent to your email successfully!", "success")
    except Exception as e:
        flash(f"Certificate generated but email failed: {str(e)}", "danger")

    return redirect('/dashboard')


# ─────────────────────────────────────────────────────────────
# RESUME UPLOAD + ATS SCORE
# ─────────────────────────────────────────────────────────────
@app.route('/upload_resume', methods=['GET', 'POST'])
def upload_resume():
    if 'user' not in session:
        return redirect('/login')

    if request.method == 'POST':
        file = request.files.get('resume')
        if file and file.filename:
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(filepath)

            text = ""
            if filename.endswith('.pdf'):
                with open(filepath, 'rb') as pdf:
                    reader = PyPDF2.PdfReader(pdf)
                    for page in reader.pages:
                        text += page.extract_text() or ""

            keywords = ['python', 'java', 'sql', 'html', 'css', 'flask', 'ai', 'machine learning']
            text_lower = text.lower()
            score = min(sum(10 for w in keywords if w in text_lower), 100)

            conn = get_db()
            cur = conn.cursor()
            cur.execute(
                "UPDATE users SET resume=%s, ats_score=%s WHERE name=%s",
                (filename, score, session['user'])
            )
            conn.commit()
            cur.close()
            conn.close()

            flash(f"Resume uploaded! Your ATS Score: {score}/100", "success")
            return redirect('/dashboard')

    return render_template('upload_resume.html')


# ─────────────────────────────────────────────────────────────
# QUIZ  (5 random questions from Excel each visit)
# ─────────────────────────────────────────────────────────────
@app.route('/quiz', methods=['GET', 'POST'])
def quiz():
    if 'user' not in session:
        return redirect('/login')

    if request.method == 'POST':
        # Recover answers using hidden fields embedded in the form
        num_q = int(request.form.get('num_questions', 5))
        score = 0
        for i in range(num_q):
            correct_ans = request.form.get(f'answer_{i}', '')
            selected    = request.form.get(f'selected_{i}', '')
            if selected.strip() == correct_ans.strip():
                score += 1

        conn = get_db()
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO scores(username, score) VALUES(%s,%s)",
            (session['user'], score)
        )
        conn.commit()

        cur.execute("SELECT email FROM users WHERE name=%s", (session['user'],))
        email_data = cur.fetchone()
        cur.close()
        conn.close()

        if email_data:
            try:
                sender_email = os.getenv("MAIL_USERNAME", "")
                msg = Message(
                    'Quiz Result — AI Interview Platform',
                    sender=sender_email,
                    recipients=[email_data[0]]
                )
                msg.body = f'''Hello {session['user']},

Your quiz is complete!

Your Score: {score} / {num_q}

Keep practicing!
AI Interview Platform'''
                mail.send(msg)
            except Exception:
                pass

        return render_template('quiz_result.html', score=score, total=num_q)

    # GET — fresh random questions each visit
    questions = load_quiz_questions(n=5)
    return render_template('quiz.html', questions=questions)




# ─────────────────────────────────────────────────────────────
# ONLINE COMPILER
# ─────────────────────────────────────────────────────────────
@app.route('/compiler')
def compiler():
    return render_template('compiler.html')


@app.route('/run_code', methods=['POST'])
def run_code():
    code     = request.form.get('code', '')
    language = request.form.get('language', 'python')
    output   = ""

    try:
        if language == "python":
            with open("temp.py", "w") as f:
                f.write(code)
            result = subprocess.run(["python", "temp.py"], capture_output=True, text=True, timeout=10)
            output = result.stdout or result.stderr

        elif language == "cpp":
            with open("temp.cpp", "w") as f:
                f.write(code)
            compile_result = subprocess.run(["g++", "temp.cpp", "-o", "temp"], capture_output=True, text=True, timeout=15)
            if compile_result.stderr:
                output = compile_result.stderr
            else:
                run_result = subprocess.run(["./temp"], capture_output=True, text=True, timeout=10)
                output = run_result.stdout

        elif language == "java":
            with open("Main.java", "w") as f:
                f.write(code)
            compile_java = subprocess.run(["javac", "Main.java"], capture_output=True, text=True, timeout=15)
            if compile_java.stderr:
                output = compile_java.stderr
            else:
                run_java = subprocess.run(["java", "Main"], capture_output=True, text=True, timeout=10)
                output = run_java.stdout

    except subprocess.TimeoutExpired:
        output = "Error: Code execution timed out (10s limit)."
    except Exception as e:
        output = str(e)

    return output or "No output."


# ─────────────────────────────────────────────────────────────
# SCORE HISTORY
# ─────────────────────────────────────────────────────────────
@app.route('/score_history')
def score_history():
    if 'user' not in session:
        return redirect('/login')

    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        "SELECT score, created_at FROM interview_results WHERE username=%s ORDER BY created_at DESC",
        (session['user'],)
    )
    interview_history = cur.fetchall()

    cur.execute(
        "SELECT score, created_at FROM quiz_results WHERE username=%s ORDER BY created_at DESC",
        (session['user'],)
    )
    quiz_history = cur.fetchall()
    cur.close()
    conn.close()

    return render_template(
        'score_history.html',
        interview_history=interview_history,
        quiz_history=quiz_history
    )


# ─────────────────────────────────────────────────────────────
# INTERVIEW
# ─────────────────────────────────────────────────────────────
@app.route('/interview', methods=['GET', 'POST'])
def interview():
    if 'user' not in session:
        return redirect('/login')

    questions = [
        {"question": "Tell me about yourself"},
        {"question": "What is Python and what are its key features?"},
        {"question": "Explain OOP concepts (Inheritance, Polymorphism, Encapsulation)"},
    ]

    if request.method == 'POST':
        score = sum(
            10 for i in range(len(questions))
            if request.form.get(f'answer{i}') and len(request.form.get(f'answer{i}')) > 3
        )

        conn = get_db()
        cur = conn.cursor()
        cur.execute("SELECT email FROM users WHERE name=%s", (session['user'],))
        email_data = cur.fetchone()

        cur.execute(
            "INSERT INTO scores(username, score) VALUES(%s,%s)",
            (session['user'], score)
        )
        conn.commit()

        if email_data:
            try:
                sender_email = os.getenv("MAIL_USERNAME", "")
                msg = Message(
                    'Interview Participation — AI Interview Platform',
                    sender=sender_email,
                    recipients=[email_data[0]]
                )
                msg.body = f'''Hello {session['user']},

Thank you for participating in the AI Mock Interview!

Your Score: {score}/30

Keep practicing to improve your skills.

AI Interview Platform'''
                mail.send(msg)
            except Exception:
                pass

        cur.close()
        conn.close()
        return render_template('result.html', score=score)

    return render_template('interview.html', questions=questions)


# ─────────────────────────────────────────────────────────────
# AI QUESTION GENERATOR (Bug Fixed: genai.GenerativeModel)
# ─────────────────────────────────────────────────────────────
@app.route('/ai_questions', methods=['GET', 'POST'])
def ai_questions():
    questions = []

    if request.method == 'POST':
        skill = request.form.get('skill', '')
        try:
            model    = genai.GenerativeModel('gemini-2.0-flash')
            response = model.generate_content(
                f"Generate 5 concise interview questions for a candidate skilled in {skill}. Number them 1-5."
            )
            questions = [q.strip() for q in response.text.split('\n') if q.strip()]
        except Exception as e:
            questions = [f"Error generating questions: {str(e)}"]

    return render_template('ai_questions.html', questions=questions)


# ─────────────────────────────────────────────────────────────
# HISTORY
# ─────────────────────────────────────────────────────────────
@app.route('/history')
def history():
    if 'user' not in session:
        return redirect('/login')

    conn = get_db()
    cur = conn.cursor()
    cur.execute(
        "SELECT score, created_at FROM interview_results WHERE username=%s ORDER BY created_at DESC",
        (session['user'],)
    )
    results = cur.fetchall()
    cur.close()
    conn.close()

    return render_template('history.html', results=results)


# ─────────────────────────────────────────────────────────────
# LEADERBOARD
# ─────────────────────────────────────────────────────────────
@app.route('/leaderboard')
def leaderboard():
    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT username, score FROM quiz_results ORDER BY score DESC LIMIT 10")
    quiz_leaders = cur.fetchall()

    cur.execute("SELECT username, score FROM interview_results ORDER BY score DESC LIMIT 10")
    interview_leaders = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        'leaderboard.html',
        quiz_leaders=quiz_leaders,
        interview_leaders=interview_leaders
    )


# ─────────────────────────────────────────────────────────────
# RESUME ANALYZER
# ─────────────────────────────────────────────────────────────
@app.route('/resume_analyzer', methods=['GET', 'POST'])
def resume_analyzer():
    if 'user' not in session:
        return redirect('/login')

    result = ""

    if request.method == 'POST':
        file = request.files.get('resume')
        if file and file.filename:
            filepath = os.path.join('static/resumes', secure_filename(file.filename))
            file.save(filepath)

            text = ""
            with open(filepath, 'rb') as pdf_file:
                reader = PyPDF2.PdfReader(pdf_file)
                for page in reader.pages:
                    text += page.extract_text() or ""

            skills = ["python", "java", "sql", "html", "css", "flask", "machine learning"]
            found_skills   = [s for s in skills if s.lower() in text.lower()]
            missing_skills = [s for s in skills if s not in found_skills]
            score = len(found_skills) * 10

            result = (
                f"ATS Score: {score}/70\n\n"
                f"Found Skills:\n{', '.join(found_skills) or 'None detected'}\n\n"
                f"Missing Skills:\n{', '.join(missing_skills) or 'None'}\n\n"
                f"Tips:\nAdd more technical skills and projects to improve your ATS score."
            )

    return render_template('resume_analyzer.html', result=result)


# ─────────────────────────────────────────────────────────────
# HR INTERVIEW  (8 random questions from Excel each visit)
# ─────────────────────────────────────────────────────────────
@app.route('/hr_interview')
def hr_interview():
    if 'user' not in session:
        return redirect('/login')
    questions = load_hr_questions(n=8)
    return render_template('hr_interview.html', questions=questions)


# ─────────────────────────────────────────────────────────────
# AI CHATBOT
# ─────────────────────────────────────────────────────────────
@app.route('/chatbot', methods=['GET', 'POST'])
def chatbot():
    answer   = ""
    question = ""

    if request.method == 'POST':
        question = request.form.get('question', '')
        try:
            model    = genai.GenerativeModel('gemini-2.0-flash')
            response = model.generate_content(question)
            answer   = response.text
        except Exception as e:
            answer = f"Error: {str(e)}"

    return render_template('chatbot.html', answer=answer, question=question)


# ─────────────────────────────────────────────────────────────
# LOGOUT
# ─────────────────────────────────────────────────────────────
@app.route('/logout')
def logout():
    session.pop('user', None)
    session.pop('user_id', None)
    flash("Logged out successfully. See you again!", "success")
    return redirect('/login')


# ─────────────────────────────────────────────────────────────
# WEBCAM (Browser-based — no cv2 dependency)
# ─────────────────────────────────────────────────────────────
@app.route('/webcam')
def webcam():
    if 'user' not in session:
        return redirect('/login')
    return render_template('webcam.html')


# ─────────────────────────────────────────────────────────────
# VOICE INTERVIEW
# ─────────────────────────────────────────────────────────────
@app.route('/voice_interview')
def voice_interview():
    if 'user' not in session:
        return redirect('/login')
    return render_template('voice_interview.html')


# ─────────────────────────────────────────────────────────────
# ADMIN LOGIN
# ─────────────────────────────────────────────────────────────
@app.route('/admin', methods=['GET', 'POST'])
def admin():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')

        admin_user = os.getenv("ADMIN_USERNAME", "admin")
        admin_pass = os.getenv("ADMIN_PASSWORD", "admin123")

        if username == admin_user and password == admin_pass:
            session['admin'] = True
            flash("Admin login successful!", "success")
            return redirect('/admin_dashboard')
        else:
            flash("Invalid admin credentials.", "danger")

    return render_template('admin_login.html')


# ─────────────────────────────────────────────────────────────
# ADMIN DASHBOARD
# ─────────────────────────────────────────────────────────────
@app.route('/admin_dashboard')
def admin_dashboard():
    if 'admin' not in session:
        return redirect('/admin')

    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT id, name, email FROM users")
    users = cur.fetchall()

    cur.execute("SELECT username, score, created_at FROM interview_results ORDER BY created_at DESC")
    interview_results = cur.fetchall()

    cur.execute("SELECT username, score, created_at FROM quiz_results ORDER BY created_at DESC")
    quiz_results = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        'admin_dashboard.html',
        users=users,
        interview_results=interview_results,
        quiz_results=quiz_results
    )


# ─────────────────────────────────────────────────────────────
# DELETE USER (Admin)
# ─────────────────────────────────────────────────────────────
@app.route('/delete_user/<int:id>')
def delete_user(id):
    if 'admin' not in session:
        return redirect('/admin')

    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM users WHERE id=%s", (id,))
    conn.commit()
    cur.close()
    conn.close()

    flash("User deleted successfully.", "success")
    return redirect('/admin_dashboard')


# ─────────────────────────────────────────────────────────────
# ADMIN LOGOUT
# ─────────────────────────────────────────────────────────────
@app.route('/admin_logout')
def admin_logout():
    session.pop('admin', None)
    flash("Admin logged out.", "success")
    return redirect('/admin')


# ─────────────────────────────────────────────────────────────
# RUN
# ─────────────────────────────────────────────────────────────
if __name__ == '__main__':
    port = int(os.getenv('PORT', 5000))
    debug = os.getenv('FLASK_DEBUG', 'false').lower() == 'true'
    app.run(host='0.0.0.0', port=port, debug=debug)
