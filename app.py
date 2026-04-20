from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for, session, flash
from flask_login import LoginManager, login_user, logout_user, login_required, current_user
from flask_wtf import FlaskForm
from wtforms import StringField, PasswordField, SubmitField
from wtforms.validators import DataRequired
from auth import HRUser, get_user_by_id, get_user_by_username
import os, re, sqlite3, json, io, csv, traceback, hashlib, zipfile
from datetime import datetime
from collections import Counter
import fitz
from fpdf import FPDF
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)
app.secret_key = "super_secret_advanced_key"
app.config['MAX_CONTENT_LENGTH'] = 32 * 1024 * 1024

UPLOAD_FOLDER = "resumes"
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ------------------- Database -------------------
def get_db():
    conn = sqlite3.connect("candidates.db")
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS candidates (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT, filename TEXT, score REAL, match REAL, role TEXT,
        skills TEXT, missing TEXT, email TEXT, phone TEXT,
        experience_years INTEGER, education TEXT, jd_snapshot TEXT,
        shortlisted INTEGER DEFAULT 0,
        notes TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )''')
    c.execute("PRAGMA table_info(candidates)")
    cols = [col[1] for col in c.fetchall()]
    if 'shortlisted' not in cols:
        c.execute("ALTER TABLE candidates ADD COLUMN shortlisted INTEGER DEFAULT 0")
    if 'notes' not in cols:
        c.execute("ALTER TABLE candidates ADD COLUMN notes TEXT")
    c.execute('''CREATE TABLE IF NOT EXISTS screening_sessions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        session_id TEXT, jd_text TEXT, created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )''')
    c.execute("CREATE INDEX IF NOT EXISTS idx_score ON candidates(score DESC)")
    c.execute("CREATE INDEX IF NOT EXISTS idx_role ON candidates(role)")
    conn.commit()
    conn.close()

init_db()

# ------------------- Login Manager -------------------
login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = "login"

@login_manager.user_loader
def load_user(user_id):
    return get_user_by_id(int(user_id))

class LoginForm(FlaskForm):
    username = StringField("Username", validators=[DataRequired()])
    password = PasswordField("Password", validators=[DataRequired()])
    submit = SubmitField("Login")

# ------------------- Resume Parsing (Advanced) -------------------
def extract_text(path):
    try:
        doc = fitz.open(path)
        text = " ".join(page.get_text().lower() for page in doc)
        doc.close()
        return text.strip()
    except:
        return ""

def extract_email(text):
    m = re.findall(r'\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Z|a-z]{2,}\b', text)
    return m[0] if m else "Not Found"

def extract_phone(text):
    patterns = [r'\d{10}', r'\+\d{1,3}[-.\s]?\d{10}', r'\d{3}[-.\s]\d{3}[-.\s]\d{4}']
    for p in patterns:
        m = re.findall(p, text)
        if m:
            return re.sub(r'[^\d+]', '', m[0])[:15]
    return "Not Found"

def extract_experience(text):
    patterns = [r'(\d+(?:\.\d+)?)\s*(?:years?|yrs?)\s+of\s+experience', r'(\d+(?:\.\d+)?)\+?\s*(?:years?|yrs?)']
    for p in patterns:
        m = re.findall(p, text, re.I)
        if m:
            return min(int(float(m[0])), 20)
    return 0 if "fresher" in text else 1

def extract_education(text):
    edu = {'phd':'PhD','master':"Master's",'bachelor':"Bachelor's",'b.tech':"Bachelor's",'diploma':'Diploma'}
    for k,v in edu.items():
        if k in text:
            return v
    return "Bachelor's"

# Expanded skills database
skills_db = {
    "python":15, "machine learning":20, "ml":18, "deep learning":18, "nlp":17,
    "tensorflow":16, "pytorch":16, "sql":12, "flask":14, "django":14, "react":15,
    "angular":14, "aws":15, "docker":14, "kubernetes":15, "java":12, "javascript":12,
    "html":8, "css":8, "git":8, "data science":18, "pandas":12, "numpy":12,
}

job_roles_keywords = {
    "ML Engineer": ["machine learning","deep learning","nlp","tensorflow","pytorch","ml"],
    "Data Scientist": ["data science","statistics","pandas","numpy","visualization"],
    "Frontend Developer": ["react","angular","html","css","javascript"],
    "Backend Developer": ["flask","django","node","java","sql","api"],
    "DevOps Engineer": ["aws","docker","kubernetes","jenkins","ci/cd"],
    "Full Stack Developer": ["react","node","django","mongodb","express"],
}

# Pre‑defined JD templates for auto‑suggest
JD_TEMPLATES = {
    "ML Engineer": "We are looking for an ML Engineer with strong experience in Python, Machine Learning, Deep Learning, TensorFlow or PyTorch. NLP knowledge is a plus. 3+ years experience required.",
    "Data Scientist": "Data Scientist role: expertise in Python, SQL, statistics, data visualization (Tableau/Power BI). Experience with Pandas, NumPy, and ML models. 2+ years.",
    "Frontend Developer": "Frontend Developer: React/Angular, HTML5, CSS3, JavaScript. Responsive design and cross-browser compatibility. 2+ years.",
    "Backend Developer": "Backend Developer: Flask/Django/Node.js, REST APIs, SQL/NoSQL databases. Experience with authentication and deployment. 3+ years.",
    "DevOps Engineer": "DevOps Engineer: AWS/GCP/Azure, Docker, Kubernetes, CI/CD pipelines (Jenkins/GitHub Actions). Infrastructure as Code (Terraform). 3+ years.",
    "Full Stack Developer": "Full Stack Developer: React + Node.js/Django, MongoDB/PostgreSQL, REST APIs. Experience with both frontend and backend. 3+ years."
}

def extract_skills(text, jd_text):
    resume = []
    jd = []
    for skill in skills_db:
        if skill in jd_text.lower():
            jd.append(skill.title())
        if skill in text.lower():
            resume.append(skill.title())
    return list(dict.fromkeys(resume)), list(dict.fromkeys(jd))

def calculate_match_score(resume_skills, jd_skills, text, jd_text, exp):
    score = 0
    if jd_skills:
        common = set(s.lower() for s in resume_skills) & set(s.lower() for s in jd_skills)
        score += (len(common)/len(jd_skills))*60
    resume_words = Counter(re.findall(r'\b\w{4,}\b', text))
    jd_words = Counter(re.findall(r'\b\w{4,}\b', jd_text))
    total = sum(jd_words.values())
    if total:
        overlap_score = 0
        for word, count in resume_words.items():
            if word in jd_words:
                overlap_score += (count / (resume_words[word]+1)) * (jd_words[word]/total)
        score += min(overlap_score * 15, 20)
    score += min((exp/5)*15, 15)
    edu = extract_education(text)
    if 'phd' in edu.lower(): score += 5
    elif 'master' in edu.lower(): score += 3
    elif 'bachelor' in edu.lower(): score += 1
    return round(min(max(score,0),100),1)

def skill_gap(resume, jd):
    if not jd: return []
    resume_lower = [s.lower() for s in resume]
    return [s for s in jd if s.lower() not in resume_lower][:5]

def predict_role(text):
    scores = {role: sum(text.lower().count(kw) for kw in keywords) for role, keywords in job_roles_keywords.items()}
    return max(scores, key=scores.get) if scores else "Generalist"

# ------------------- Advanced API Routes -------------------
@app.route("/api/suggest_jd", methods=["GET"])
@login_required
def suggest_jd():
    """Return JD template for a given role (auto-suggest)"""
    role = request.args.get("role", "").strip()
    if role in JD_TEMPLATES:
        return jsonify({"success": True, "jd": JD_TEMPLATES[role]})
    return jsonify({"success": False, "message": "Role not found"}), 404

@app.route("/api/resume_preview/<int:candidate_id>")
@login_required
def resume_preview(candidate_id):
    """Return first 1000 chars of resume text for preview"""
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT filename FROM candidates WHERE id = ?", (candidate_id,))
    row = c.fetchone()
    conn.close()
    if not row:
        return jsonify({"error": "Candidate not found"}), 404
    path = os.path.join(UPLOAD_FOLDER, row['filename'])
    if not os.path.exists(path):
        return jsonify({"error": "Resume file missing"}), 404
    text = extract_text(path)
    return jsonify({"text": text[:1000], "full_length": len(text)})

@app.route("/api/dashboard_stats")
@login_required
def dashboard_stats():
    """Quick stats for dashboard widgets"""
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT COUNT(*) as total FROM candidates")
    total = c.fetchone()['total']
    c.execute("SELECT AVG(score) as avg FROM candidates")
    avg = c.fetchone()['avg'] or 0
    c.execute("SELECT COUNT(*) as shortlisted FROM candidates WHERE shortlisted=1")
    shortlisted = c.fetchone()['shortlisted']
    conn.close()
    return jsonify({
        "total_candidates": total,
        "average_score": round(avg, 1),
        "shortlisted": shortlisted
    })

@app.route("/api/insights")
@login_required
def insights():
    """Role distribution and top skills"""
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT role, COUNT(*) as count FROM candidates GROUP BY role")
    roles = [{"role": r['role'], "count": r['count']} for r in c.fetchall()]
    all_skills = []
    c.execute("SELECT skills FROM candidates WHERE skills IS NOT NULL")
    for row in c.fetchall():
        skills = json.loads(row['skills'])
        all_skills.extend(skills)
    top_skills = [{"skill": k, "count": v} for k, v in Counter(all_skills).most_common(10)]
    conn.close()
    return jsonify({"role_distribution": roles, "top_skills": top_skills})

# ------------------- Main Routes (existing, enhanced) -------------------
@app.route("/login", methods=["GET","POST"])
def login():
    form = LoginForm()
    if form.validate_on_submit():
        username = form.username.data
        password = form.password.data
        if username and password:
            user = get_user_by_username(username)
            login_user(user)
            flash(f"Welcome {username}!", "success")
            return redirect(url_for("index"))
        flash("Please enter both fields", "error")
    return render_template("login.html", form=form)

@app.route("/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("login"))

@app.route("/")
@login_required
def index():
    return render_template("index.html")

@app.route("/analyze", methods=["POST"])
@login_required
def analyze():
    try:
        jd = request.form.get("job_desc", "").strip()
        if not jd:
            return jsonify({"error": "Job description required"}), 400
        files = request.files.getlist("resumes")
        if not files:
            return jsonify({"error": "No files uploaded"}), 400
        
        total = len([f for f in files if f.filename.lower().endswith('.pdf')])
        if total == 0:
            return jsonify({"error": "No valid PDF files"}), 400
        
        conn = get_db()
        cursor = conn.cursor()
        session_id = hashlib.md5(f"{datetime.now()}{current_user.id}".encode()).hexdigest()
        cursor.execute("INSERT INTO screening_sessions (session_id, jd_text) VALUES (?,?)", (session_id, jd[:1000]))
        conn.commit()
        
        results = []
        for idx, file in enumerate(files):
            if not file.filename.lower().endswith('.pdf'):
                continue
            filename = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{file.filename}"
            path = os.path.join(UPLOAD_FOLDER, filename)
            file.save(path)
            text = extract_text(path)
            if len(text) < 50:
                continue
            resume_skills, jd_skills = extract_skills(text, jd)
            exp = extract_experience(text)
            match = calculate_match_score(resume_skills, jd_skills, text, jd, exp)
            missing = skill_gap(resume_skills, jd_skills)
            role = predict_role(text)
            email = extract_email(text)
            phone = extract_phone(text)
            edu = extract_education(text)
            cursor.execute('''INSERT INTO candidates 
                (name, filename, score, match, role, skills, missing, email, phone, experience_years, education, jd_snapshot)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)''',
                (file.filename[:-4], filename, match, match, role,
                 json.dumps(resume_skills), json.dumps(missing),
                 email, phone, exp, edu, jd[:500]))
            conn.commit()
            results.append({
                "id": cursor.lastrowid, "name": file.filename[:-4], "score": match,
                "role": role, "skills": resume_skills[:5], "missing": missing[:3],
                "email": email, "phone": phone, "experience": exp, "education": edu
            })
        conn.close()
        results.sort(key=lambda x: x['score'], reverse=True)
        return jsonify({"success": True, "total": len(results), "results": results})
    except Exception as e:
        traceback.print_exc()
        return jsonify({"error": str(e)}), 500

# ------------------- All existing routes (history, shortlist, candidate, compare, analytics, downloads, delete) -------------------
# (They are unchanged from your original – I include them for completeness)
@app.route("/history")
@login_required
def history():
    page = request.args.get('page', 1, int)
    per_page = 20
    offset = (page-1)*per_page
    role_filter = request.args.get('role', '')
    min_score = request.args.get('min_score', 0, int)
    shortlisted_only = request.args.get('shortlisted', '')
    
    conn = get_db()
    c = conn.cursor()
    query = "SELECT * FROM candidates WHERE 1=1"
    params = []
    if role_filter:
        query += " AND role = ?"
        params.append(role_filter)
    if min_score > 0:
        query += " AND score >= ?"
        params.append(min_score)
    if shortlisted_only == '1':
        query += " AND shortlisted = 1"
    c.execute(f"{query} ORDER BY created_at DESC LIMIT ? OFFSET ?", params + [per_page, offset])
    candidates = c.fetchall()
    c.execute(f"SELECT COUNT(*) as total FROM candidates WHERE 1=1 {(' AND role = ?' if role_filter else '')} {(' AND score >= ?' if min_score else '')} {(' AND shortlisted = 1' if shortlisted_only else '')}", params)
    total = c.fetchone()['total']
    c.execute("SELECT DISTINCT role FROM candidates")
    roles = [r['role'] for r in c.fetchall()]
    conn.close()
    total_pages = (total + per_page - 1)//per_page
    return render_template("history.html", candidates=candidates, page=page, total_pages=total_pages, total=total,
                           role_filter=role_filter, min_score=min_score, shortlisted_only=shortlisted_only, roles=roles)

@app.route("/shortlist/<int:candidate_id>")
@login_required
def shortlist(candidate_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("UPDATE candidates SET shortlisted = 1 - shortlisted WHERE id = ?", (candidate_id,))
    conn.commit()
    conn.close()
    return redirect(url_for("history"))

@app.route("/candidate/<int:candidate_id>")
@login_required
def candidate_detail(candidate_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM candidates WHERE id = ?", (candidate_id,))
    candidate = c.fetchone()
    conn.close()
    if not candidate:
        flash("Not found", "error")
        return redirect(url_for("history"))
    skills = json.loads(candidate['skills']) if candidate['skills'] else []
    missing = json.loads(candidate['missing']) if candidate['missing'] else []
    return render_template("candidate.html", candidate=candidate, skills=skills, missing=missing)

@app.route("/resume_text/<int:candidate_id>")
@login_required
def resume_text(candidate_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT filename FROM candidates WHERE id = ?", (candidate_id,))
    row = c.fetchone()
    conn.close()
    if not row:
        return "Not found", 404
    path = os.path.join(UPLOAD_FOLDER, row['filename'])
    if not os.path.exists(path):
        return "File missing", 404
    text = extract_text(path)
    return jsonify({"text": text[:2000]})

@app.route("/compare")
@login_required
def compare():
    ids = request.args.getlist('ids')
    if len(ids) != 2:
        flash("Select exactly two candidates to compare", "error")
        return redirect(url_for("history"))
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT * FROM candidates WHERE id IN (?,?)", (ids[0], ids[1]))
    candidates = c.fetchall()
    conn.close()
    if len(candidates) != 2:
        flash("Invalid selection", "error")
        return redirect(url_for("history"))
    return render_template("compare.html", cand1=candidates[0], cand2=candidates[1])

@app.route("/analytics")
@login_required
def analytics():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT role, COUNT(*) as count, AVG(score) as avg_score FROM candidates GROUP BY role")
    role_stats = c.fetchall()
    all_skills = []
    c.execute("SELECT skills FROM candidates WHERE skills IS NOT NULL")
    for row in c.fetchall():
        skills = json.loads(row['skills'])
        all_skills.extend(skills)
    top_skills = Counter(all_skills).most_common(10)
    c.execute("SELECT DATE(created_at) as date, AVG(score) as avg_score FROM candidates GROUP BY DATE(created_at) ORDER BY date DESC LIMIT 7")
    trend = c.fetchall()
    conn.close()
    return render_template("analytics.html", role_stats=role_stats, top_skills=top_skills, trend=trend)

@app.route("/download/excel_report")
@login_required
def excel_report():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT id, name, score, role, email, phone, experience_years, education, shortlisted, created_at FROM candidates ORDER BY score DESC")
    rows = c.fetchall()
    conn.close()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Candidates"
    headers = ['ID','Name','Score','Role','Email','Phone','Experience','Education','Shortlisted','Date']
    ws.append(headers)
    for row in rows:
        ws.append([row['id'], row['name'], row['score'], row['role'], row['email'], row['phone'], row['experience_years'], row['education'], "Yes" if row['shortlisted'] else "No", row['created_at'][:10]])
    for col in ws.columns:
        max_len = max(len(str(cell.value)) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max_len+2
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', as_attachment=True, download_name='candidates_report.xlsx')

@app.route("/download/zip_resumes")
@login_required
def zip_resumes():
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT filename FROM candidates")
    files = [row['filename'] for row in c.fetchall()]
    conn.close()
    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w') as zf:
        for fname in files:
            path = os.path.join(UPLOAD_FOLDER, fname)
            if os.path.exists(path):
                zf.write(path, fname)
    zip_buffer.seek(0)
    return send_file(zip_buffer, mimetype='application/zip', as_attachment=True, download_name='all_resumes.zip')

@app.route("/delete/<int:candidate_id>")
@login_required
def delete_candidate(candidate_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("DELETE FROM candidates WHERE id = ?", (candidate_id,))
    conn.commit()
    conn.close()
    flash("Candidate deleted", "success")
    return redirect(url_for("history"))

@app.route("/bulk_delete")
@login_required
def bulk_delete():
    ids = request.args.getlist('ids')
    if not ids:
        flash("No candidates selected", "error")
        return redirect(url_for("history"))
    conn = get_db()
    c = conn.cursor()
    c.executemany("DELETE FROM candidates WHERE id = ?", [(i,) for i in ids])
    conn.commit()
    conn.close()
    flash(f"Deleted {len(ids)} candidates", "success")
    return redirect(url_for("history"))

@app.route("/send_email/<int:candidate_id>")
@login_required
def send_email_mock(candidate_id):
    conn = get_db()
    c = conn.cursor()
    c.execute("SELECT name, email FROM candidates WHERE id = ?", (candidate_id,))
    row = c.fetchone()
    conn.close()
    if row:
        flash(f"📧 Mock email sent to {row['email']} for candidate {row['name']}", "success")
    else:
        flash("Candidate not found", "error")
    return redirect(url_for("history"))

if __name__ == "__main__":
    print("🚀 Advanced Resume Screening running on http://localhost:5000")
    print("✅ Any username/password works")
    print("✨ New endpoints: /api/suggest_jd, /api/resume_preview, /api/dashboard_stats, /api/insights")
    app.run(debug=True, host="0.0.0.0", port=5000)