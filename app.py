from datetime import datetime, timedelta, date
from flask import Flask, render_template, redirect, url_for, request, flash, send_file
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, UserMixin, login_user, login_required, logout_user, current_user
from flask_bcrypt import Bcrypt

from config import Config
import io
from openpyxl import Workbook

app = Flask(__name__)
app.config.from_object(Config)

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"
bcrypt = Bcrypt(app)

# -------------------- ROLE CONSTANTS --------------------

ROLE_ADMIN = "admin"
ROLE_PRINCIPAL = "principal"
ROLE_HOD = "hod"
ROLE_TEACHER = "teacher"
ROLE_STUDENT = "student"

ATTENDANCE_MODES = {
    "A": "Manual tick (Present/Absent per student)",
    "B": "Select all present, mark absentees",
    "C": "Upload CSV of present roll numbers (not fully implemented yet)",
    "D": "QR (placeholder – treated like A for now)",
}

# -------------------- MODELS ----------------------------

class User(db.Model, UserMixin):
    id = db.Column(db.Integer, primary_key=True)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(200), nullable=False)
    role = db.Column(db.String(20), nullable=False)
    name = db.Column(db.String(100), nullable=False)
    approved = db.Column(db.Boolean, default=False)

    student = db.relationship("Student", backref="user", uselist=False)
    teacher = db.relationship("Teacher", backref="user", uselist=False)

    def set_password(self, raw):
        self.password_hash = bcrypt.generate_password_hash(raw).decode("utf-8")

    def check_password(self, raw):
        return bcrypt.check_password_hash(self.password_hash, raw)


class Branch(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    code = db.Column(db.String(10), unique=True, nullable=False)
    name = db.Column(db.String(100), nullable=False)


class Regulation(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    code = db.Column(db.String(10), unique=True, nullable=False)


class Semester(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(20), nullable=False)   # "1-1", "1-2", ...
    year = db.Column(db.Integer, nullable=False)      # 1..4
    number = db.Column(db.Integer, nullable=False)    # 1..8
    start_date = db.Column(db.Date, nullable=True)
    end_date = db.Column(db.Date, nullable=True)
    is_locked = db.Column(db.Boolean, default=False)  # No more attendance allowed when locked


class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    roll_no = db.Column(db.String(20), unique=True, nullable=False)
    gender = db.Column(db.String(10), nullable=False)
    branch_id = db.Column(db.Integer, db.ForeignKey("branch.id"), nullable=False)
    regulation_id = db.Column(db.Integer, db.ForeignKey("regulation.id"), nullable=False)
    current_year = db.Column(db.Integer, nullable=False)
    current_semester_id = db.Column(db.Integer, db.ForeignKey("semester.id"), nullable=False)
    status = db.Column(db.String(20), default="active")  # active, detained, passed_out

    branch = db.relationship("Branch", backref="students")
    regulation = db.relationship("Regulation", backref="students")
    semester = db.relationship("Semester", backref="students")


class Teacher(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    branch_id = db.Column(db.Integer, db.ForeignKey("branch.id"), nullable=False)

    branch = db.relationship("Branch", backref="teachers")


class Subject(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    code = db.Column(db.String(20), nullable=False)
    name = db.Column(db.String(100), nullable=False)
    branch_id = db.Column(db.Integer, db.ForeignKey("branch.id"), nullable=False)
    regulation_id = db.Column(db.Integer, db.ForeignKey("regulation.id"), nullable=False)
    year = db.Column(db.Integer, nullable=False)
    semester_id = db.Column(db.Integer, db.ForeignKey("semester.id"), nullable=False)
    active = db.Column(db.Boolean, default=True)

    branch = db.relationship("Branch", backref="subjects")
    regulation = db.relationship("Regulation", backref="subjects")
    semester = db.relationship("Semester", backref="subjects")


class SubjectAssignment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(db.Integer, db.ForeignKey("teacher.id"), nullable=False)
    subject_id = db.Column(db.Integer, db.ForeignKey("subject.id"), nullable=False)

    teacher = db.relationship("Teacher", backref="assignments")
    subject = db.relationship("Subject", backref="assignments")


class AttendanceSession(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    subject_id = db.Column(db.Integer, db.ForeignKey("subject.id"), nullable=False)
    teacher_id = db.Column(db.Integer, db.ForeignKey("teacher.id"), nullable=False)
    date = db.Column(db.Date, nullable=False)
    mode = db.Column(db.String(1), nullable=False)
    topics_covered = db.Column(db.Text, nullable=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    subject = db.relationship("Subject", backref="sessions")
    teacher = db.relationship("Teacher", backref="sessions")


class AttendanceRecord(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    session_id = db.Column(db.Integer, db.ForeignKey("attendance_session.id"), nullable=False)
    student_id = db.Column(db.Integer, db.ForeignKey("student.id"), nullable=False)
    status = db.Column(db.String(1), nullable=False)  # P / A

    session = db.relationship("AttendanceSession", backref="records")
    student = db.relationship("Student", backref="attendance_records")


class SemesterResult(db.Model):
    """
    Stores per-student, per-semester attendance percentage and status.
    status: promoted, condonation, detained, insufficient
    """
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey("student.id"), nullable=False)
    semester_id = db.Column(db.Integer, db.ForeignKey("semester.id"), nullable=False)
    percentage = db.Column(db.Float, nullable=False)
    status = db.Column(db.String(20), nullable=False)
    approved = db.Column(db.Boolean, default=False)  # For condonation
    applied = db.Column(db.Boolean, default=False)   # Whether promotion has been applied
    evaluated_at = db.Column(db.DateTime, default=datetime.utcnow)

    student = db.relationship("Student", backref="semester_results")
    semester = db.relationship("Semester", backref="results")

# -------------------- LOGIN MANAGER ----------------------

@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

# -------------------- HELPERS ----------------------------

def require_role(*roles):
    if current_user.role not in roles:
        flash("Not authorized for this page.", "danger")
        return False
    if not current_user.approved:
        flash("Admin approval pending.", "warning")
        return False
    return True


def is_session_editable(session: AttendanceSession) -> bool:
    # 72 hour edit limit
    return datetime.utcnow() <= session.created_at + timedelta(hours=72)

# -------------------- AUTH ROUTES ------------------------

@app.route("/")
def index():
    if current_user.is_authenticated:
        if not current_user.approved:
            return render_template("pending.html")
        if current_user.role == ROLE_ADMIN:
            return redirect(url_for("admin_dashboard"))
        if current_user.role == ROLE_PRINCIPAL:
            return redirect(url_for("principal_dashboard"))
        if current_user.role == ROLE_HOD:
            return redirect(url_for("hod_dashboard"))
        if current_user.role == ROLE_TEACHER:
            return redirect(url_for("teacher_dashboard"))
        if current_user.role == ROLE_STUDENT:
            return redirect(url_for("student_dashboard"))
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        user = User.query.filter_by(email=email).first()
        if user and user.check_password(password):
            login_user(user)
            if not user.approved:
                flash("Account pending admin approval.", "warning")
            return redirect(url_for("index"))
        flash("Invalid email or password.", "danger")
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    flash("Logged out.", "info")
    return redirect(url_for("login"))

# -------------------- ADMIN ROUTES -----------------------

@app.route("/admin/dashboard")
@login_required
def admin_dashboard():
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    pending_users = User.query.filter_by(approved=False).all()
    total_students = Student.query.count()
    total_teachers = Teacher.query.count()
    total_subjects = Subject.query.count()
    return render_template(
        "admin_dashboard.html",
        pending_users=pending_users,
        total_students=total_students,
        total_teachers=total_teachers,
        total_subjects=total_subjects,
    )


@app.route("/admin/approve_user/<int:user_id>")
@login_required
def admin_approve_user(user_id):
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    user = User.query.get_or_404(user_id)
    user.approved = True
    db.session.commit()
    flash("User approved.", "success")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/create_user", methods=["GET", "POST"])
@login_required
def admin_create_user():
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    branches = Branch.query.all()
    if request.method == "POST":
        name = request.form.get("name")
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password")
        role = request.form.get("role")
        branch_id = request.form.get("branch_id")

        if User.query.filter_by(email=email).first():
            flash("Email already exists.", "danger")
            return redirect(url_for("admin_create_user"))

        user = User(name=name, email=email, role=role, approved=True)
        user.set_password(password)
        db.session.add(user)
        db.session.commit()

        if role == ROLE_TEACHER and branch_id:
            teacher = Teacher(user_id=user.id, branch_id=int(branch_id))
            db.session.add(teacher)
            db.session.commit()

        flash("User created.", "success")
        return redirect(url_for("admin_dashboard"))
    return render_template("admin_create_user.html", branches=branches)


@app.route("/admin/create_student", methods=["GET", "POST"])
@login_required
def admin_create_student():
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    branches = Branch.query.all()
    regs = Regulation.query.all()
    sems = Semester.query.order_by(Semester.number).all()
    if request.method == "POST":
        roll_no = request.form.get("roll_no")
        name = request.form.get("name")
        gender = request.form.get("gender")
        branch_id = int(request.form.get("branch_id"))
        regulation_id = int(request.form.get("regulation_id"))
        semester_id = int(request.form.get("semester_id"))
        current_year = int(request.form.get("current_year"))
        email = f"{roll_no}@jntua.ac.in"

        if User.query.filter_by(email=email).first():
            flash("Student user already exists.", "danger")
            return redirect(url_for("admin_create_student"))

        user = User(name=name, email=email, role=ROLE_STUDENT, approved=True)
        user.set_password(roll_no)  # default password = roll number
        db.session.add(user)
        db.session.commit()

        student = Student(
            user_id=user.id,
            roll_no=roll_no,
            gender=gender,
            branch_id=branch_id,
            regulation_id=regulation_id,
            current_year=current_year,
            current_semester_id=semester_id,
            status="active",
        )
        db.session.add(student)
        db.session.commit()
        flash("Student created.", "success")
        return redirect(url_for("admin_dashboard"))
    return render_template(
        "admin_create_student.html", branches=branches, regs=regs, sems=sems
    )


@app.route("/admin/create_subject", methods=["GET", "POST"])
@login_required
def admin_create_subject():
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    branches = Branch.query.all()
    regs = Regulation.query.all()
    sems = Semester.query.order_by(Semester.number).all()
    if request.method == "POST":
        code = request.form.get("code")
        name = request.form.get("name")
        branch_id = int(request.form.get("branch_id"))
        regulation_id = int(request.form.get("regulation_id"))
        semester_id = int(request.form.get("semester_id"))
        year = int(request.form.get("year"))

        subject = Subject(
            code=code,
            name=name,
            branch_id=branch_id,
            regulation_id=regulation_id,
            year=year,
            semester_id=semester_id,
        )
        db.session.add(subject)
        db.session.commit()
        flash("Subject created.", "success")
        return redirect(url_for("admin_dashboard"))
    return render_template(
        "admin_create_subject.html", branches=branches, regs=regs, sems=sems
    )


@app.route("/admin/assign_subject", methods=["GET", "POST"])
@login_required
def admin_assign_subject():
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    teachers = Teacher.query.all()
    subjects = Subject.query.filter_by(active=True).all()
    assignments = SubjectAssignment.query.all()
    if request.method == "POST":
        teacher_id = int(request.form.get("teacher_id"))
        subject_id = int(request.form.get("subject_id"))
        existing = SubjectAssignment.query.filter_by(
            teacher_id=teacher_id, subject_id=subject_id
        ).first()
        if existing:
            flash("This subject is already assigned to this teacher.", "warning")
        else:
            sa = SubjectAssignment(teacher_id=teacher_id, subject_id=subject_id)
            db.session.add(sa)
            db.session.commit()
            flash("Subject assigned to teacher.", "success")
        return redirect(url_for("admin_assign_subject"))
    return render_template(
        "admin_assign_subject.html",
        teachers=teachers,
        subjects=subjects,
        assignments=assignments,
    )


@app.route("/admin/semesters", methods=["GET", "POST"])
@login_required
def admin_semesters():
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    if request.method == "POST":
        sem_id = int(request.form.get("semester_id"))
        start_date_str = request.form.get("start_date")
        end_date_str = request.form.get("end_date")
        sem = Semester.query.get_or_404(sem_id)
        sem.start_date = (
            datetime.strptime(start_date_str, "%Y-%m-%d").date()
            if start_date_str
            else None
        )
        sem.end_date = (
            datetime.strptime(end_date_str, "%Y-%m-%d").date() if end_date_str else None
        )
        db.session.commit()
        flash("Semester dates updated.", "success")
        return redirect(url_for("admin_semesters"))
    sems = Semester.query.order_by(Semester.number).all()
    return render_template("admin_semesters.html", sems=sems)


@app.route("/admin/semester_lock/<int:semester_id>")
@login_required
def admin_semester_lock(semester_id):
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    sem = Semester.query.get_or_404(semester_id)
    sem.is_locked = not sem.is_locked
    db.session.commit()
    flash(f"Semester {sem.name} locked={sem.is_locked}.", "success")
    return redirect(url_for("admin_semesters"))


@app.route("/admin/evaluate_semester/<int:semester_id>")
@login_required
def admin_evaluate_semester(semester_id):
    """
    Calculate attendance % for each active student in this semester.
    >= 75  -> promoted (approved = True)
    60–74  -> condonation (approved = False, admin must approve)
    < 60   -> detained (approved = True)
    """
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    sem = Semester.query.get_or_404(semester_id)

    students = Student.query.filter_by(
        current_semester_id=sem.id, status="active"
    ).all()

    for stu in students:
        subjects = Subject.query.filter_by(
            branch_id=stu.branch_id,
            regulation_id=stu.regulation_id,
            year=stu.current_year,
            semester_id=sem.id,
            active=True,
        ).all()

        total_sessions = 0
        total_present = 0

        for subj in subjects:
            sessions = AttendanceSession.query.filter_by(subject_id=subj.id).all()
            for sess in sessions:
                rec = AttendanceRecord.query.filter_by(
                    session_id=sess.id, student_id=stu.id
                ).first()
                if rec:
                    total_sessions += 1
                    if rec.status == "P":
                        total_present += 1

        if total_sessions == 0:
            pct = 0.0
            status = "insufficient"
            approved = False
        else:
            pct = round((total_present / total_sessions) * 100, 2)
            if pct >= 75:
                status = "promoted"
                approved = True
            elif pct >= 60:
                status = "condonation"
                approved = False
            else:
                status = "detained"
                approved = True

        existing = SemesterResult.query.filter_by(
            student_id=stu.id, semester_id=sem.id
        ).first()

        if existing:
            existing.percentage = pct
            existing.status = status
            existing.approved = approved
            existing.evaluated_at = datetime.utcnow()
        else:
            res = SemesterResult(
                student_id=stu.id,
                semester_id=sem.id,
                percentage=pct,
                status=status,
                approved=approved,
            )
            db.session.add(res)

    db.session.commit()
    flash("Semester evaluation completed.", "success")
    return redirect(url_for("admin_view_semester_results", semester_id=sem.id))


@app.route("/admin/semester_results/<int:semester_id>")
@login_required
def admin_view_semester_results(semester_id):
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    sem = Semester.query.get_or_404(semester_id)
    results = SemesterResult.query.filter_by(semester_id=sem.id).all()
    return render_template("admin_semester_results.html", sem=sem, results=results)


@app.route("/admin/condonation/approve/<int:result_id>")
@login_required
def admin_approve_condonation(result_id):
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    res = SemesterResult.query.get_or_404(result_id)
    res.status = "promoted"
    res.approved = True
    db.session.commit()
    flash("Condonation approved.", "success")
    return redirect(
        url_for("admin_view_semester_results", semester_id=res.semester_id)
    )


@app.route("/admin/apply_promotion/<int:semester_id>")
@login_required
def admin_apply_promotion(semester_id):
    """
    Move students to next semester for results where:
    - status = promoted
    - approved = True
    - applied = False
    And student is still in this semester.
    """
    if not require_role(ROLE_ADMIN):
        return redirect(url_for("index"))
    sem = Semester.query.get_or_404(semester_id)
    next_sem = Semester.query.filter_by(number=sem.number + 1).first()
    if not next_sem:
        flash("No next semester defined.", "warning")
        return redirect(url_for("admin_view_semester_results", semester_id=sem.id))

    results = SemesterResult.query.filter_by(
        semester_id=sem.id, status="promoted", approved=True, applied=False
    ).all()
    count = 0
    for res in results:
        stu = res.student
        if stu.current_semester_id == sem.id:
            stu.current_semester_id = next_sem.id
            stu.current_year = next_sem.year
            res.applied = True
            count += 1
    db.session.commit()
    flash(f"Applied promotion for {count} students.", "success")
    return redirect(url_for("admin_view_semester_results", semester_id=sem.id))

# -------------------- PRINCIPAL & HOD ---------------------

@app.route("/principal/dashboard")
@login_required
def principal_dashboard():
    if not require_role(ROLE_PRINCIPAL):
        return redirect(url_for("index"))

    total_sessions = AttendanceSession.query.count()
    total_records = AttendanceRecord.query.count()
    total_students = Student.query.count()
    present_count = AttendanceRecord.query.filter_by(status="P").count()
    percentage = round((present_count / total_records) * 100, 2) if total_records else 0

    branches = Branch.query.all()
    branch_labels = []
    branch_percents = []

    for b in branches:
        stu_ids = [s.id for s in b.students]
        if not stu_ids:
            continue
        recs = AttendanceRecord.query.join(AttendanceSession).join(Subject).filter(
            AttendanceRecord.student_id.in_(stu_ids)
        )
        total_b = recs.count()
        if total_b == 0:
            continue
        present_b = recs.filter(AttendanceRecord.status == "P").count()
        perc_b = round((present_b / total_b) * 100, 2)
        branch_labels.append(b.code)
        branch_percents.append(perc_b)

    return render_template(
        "principal_dashboard.html",
        total_sessions=total_sessions,
        total_records=total_records,
        total_students=total_students,
        percentage=percentage,
        branch_labels=branch_labels,
        branch_percents=branch_percents,
    )


@app.route("/hod/dashboard")
@login_required
def hod_dashboard():
    if not require_role(ROLE_HOD):
        return redirect(url_for("index"))
    branches = Branch.query.all()
    return render_template("hod_dashboard.html", branches=branches)

# -------------------- TEACHER ROUTES ----------------------

@app.route("/teacher/dashboard")
@login_required
def teacher_dashboard():
    if not require_role(ROLE_TEACHER):
        return redirect(url_for("index"))
    teacher = Teacher.query.filter_by(user_id=current_user.id).first()
    assignments = SubjectAssignment.query.filter_by(teacher_id=teacher.id).all()

    labels = []
    percents = []

    for a in assignments:
        subj = a.subject
        students = Student.query.filter_by(
            branch_id=subj.branch_id,
            regulation_id=subj.regulation_id,
            current_year=subj.year,
            current_semester_id=subj.semester_id,
            status="active",
        ).all()
        if not students:
            continue
        stu_ids = [s.id for s in students]
        sessions = AttendanceSession.query.filter_by(subject_id=subj.id).all()
        total = 0
        present = 0
        for sess in sessions:
            recs = AttendanceRecord.query.filter(
                AttendanceRecord.session_id == sess.id,
                AttendanceRecord.student_id.in_(stu_ids),
            ).all()
            for r in recs:
                total += 1
                if r.status == "P":
                    present += 1
        pct = round((present / total) * 100, 2) if total else 0
        labels.append(subj.code)
        percents.append(pct)

    return render_template(
        "teacher_dashboard.html",
        teacher=teacher,
        assignments=assignments,
        modes=ATTENDANCE_MODES,
        labels=labels,
        percents=percents,
    )


@app.route("/teacher/mark_attendance/<int:subject_id>", methods=["GET", "POST"])
@login_required
def teacher_mark_attendance(subject_id):
    if not require_role(ROLE_TEACHER):
        return redirect(url_for("index"))
    teacher = Teacher.query.filter_by(user_id=current_user.id).first()
    subject = Subject.query.get_or_404(subject_id)

    # prevent marking after semester locked
    if subject.semester.is_locked:
        flash("Semester is locked. No more attendance can be marked.", "warning")
        return redirect(url_for("teacher_dashboard"))

    students = Student.query.filter_by(
        branch_id=subject.branch_id,
        regulation_id=subject.regulation_id,
        current_year=subject.year,
        current_semester_id=subject.semester_id,
        status="active",
    ).order_by(Student.roll_no).all()

    if request.method == "POST":
        date_str = request.form.get("date")
        mode = request.form.get("mode")
        topics = request.form.get("topics_covered")

        if not date_str:
            flash("Date is required.", "danger")
            return redirect(request.url)

        session_date = datetime.strptime(date_str, "%Y-%m-%d").date()

        sess = AttendanceSession(
            subject_id=subject.id,
            teacher_id=teacher.id,
            date=session_date,
            mode=mode,
            topics_covered=topics,
        )
        db.session.add(sess)
        db.session.commit()

        present_ids = set()
        for s in students:
            if request.form.get(f"present_{s.id}") == "on":
                present_ids.add(s.id)

        for s in students:
            status = "P" if s.id in present_ids else "A"
            rec = AttendanceRecord(session_id=sess.id, student_id=s.id, status=status)
            db.session.add(rec)

        db.session.commit()
        flash("Attendance saved.", "success")
        return redirect(url_for("teacher_dashboard"))

    return render_template(
        "teacher_mark_attendance.html",
        subject=subject,
        students=students,
        modes=ATTENDANCE_MODES,
    )


@app.route("/teacher/export_subject/<int:subject_id>")
@login_required
def teacher_export_subject(subject_id):
    if not require_role(ROLE_TEACHER, ROLE_HOD, ROLE_PRINCIPAL, ROLE_ADMIN):
        return redirect(url_for("index"))
    subject = Subject.query.get_or_404(subject_id)
    students = Student.query.filter_by(
        branch_id=subject.branch_id,
        regulation_id=subject.regulation_id,
        current_year=subject.year,
        current_semester_id=subject.semester_id,
        status="active",
    ).order_by(Student.roll_no).all()
    sessions = AttendanceSession.query.filter_by(subject_id=subject.id).order_by(
        AttendanceSession.date
    ).all()

    wb = Workbook()
    ws = wb.active
    ws.title = subject.code

    ws.cell(row=1, column=1, value="Roll No")
    ws.cell(row=1, column=2, value="Name")
    col = 3
    for sess in sessions:
        ws.cell(row=1, column=col, value=sess.date.strftime("%Y-%m-%d"))
        col += 1

    row = 2
    for stu in students:
        ws.cell(row=row, column=1, value=stu.roll_no)
        ws.cell(row=row, column=2, value=stu.user.name)
        col = 3
        for sess in sessions:
            rec = AttendanceRecord.query.filter_by(
                session_id=sess.id, student_id=stu.id
            ).first()
            ws.cell(row=row, column=col, value=rec.status if rec else "-")
            col += 1
        row += 1

    stream = io.BytesIO()
    wb.save(stream)
    stream.seek(0)
    return send_file(
        stream,
        as_attachment=True,
        download_name=f"{subject.code}_attendance.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# -------------------- STUDENT ROUTES ---------------------

@app.route("/student/dashboard")
@login_required
def student_dashboard():
    if not require_role(ROLE_STUDENT):
        return redirect(url_for("index"))
    student = Student.query.filter_by(user_id=current_user.id).first()
    subjects = Subject.query.filter_by(
        branch_id=student.branch_id,
        regulation_id=student.regulation_id,
        year=student.current_year,
        semester_id=student.current_semester_id,
        active=True,
    ).all()
    stats = []
    labels = []
    percents = []
    for subj in subjects:
        sessions = AttendanceSession.query.filter_by(subject_id=subj.id).all()
        total = 0
        present = 0
        for sess in sessions:
            rec = AttendanceRecord.query.filter_by(
                session_id=sess.id, student_id=student.id
            ).first()
            if rec:
                total += 1
                if rec.status == "P":
                    present += 1
        pct = round((present / total) * 100, 2) if total else 0
        stats.append(
            {
                "subject": subj,
                "total": total,
                "present": present,
                "percent": pct,
            }
        )
        labels.append(subj.code)
        percents.append(pct)
    return render_template(
        "student_dashboard.html",
        student=student,
        stats=stats,
        labels=labels,
        percents=percents,
    )


@app.route("/student/subject/<int:subject_id>")
@login_required
def student_subject_detail(subject_id):
    if not require_role(ROLE_STUDENT):
        return redirect(url_for("index"))
    student = Student.query.filter_by(user_id=current_user.id).first()
    subject = Subject.query.get_or_404(subject_id)
    sessions = AttendanceSession.query.filter_by(subject_id=subject.id).order_by(
        AttendanceSession.date
    ).all()
    details = []
    for sess in sessions:
        rec = AttendanceRecord.query.filter_by(
            session_id=sess.id, student_id=student.id
        ).first()
        status = rec.status if rec else "-"
        details.append(
            {
                "date": sess.date,
                "status": status,
                "topics": sess.topics_covered,
            }
        )
    return render_template(
        "student_attendance_detail.html", subject=subject, details=details
    )


@app.route("/student/change_password", methods=["GET", "POST"])
@login_required
def student_change_password():
    if current_user.role != ROLE_STUDENT:
        flash("Not authorized.", "danger")
        return redirect(url_for("index"))
    if request.method == "POST":
        old_password = request.form.get("old_password")
        new_password = request.form.get("new_password")
        confirm_password = request.form.get("confirm_password")
        if not current_user.check_password(old_password):
            flash("Old password is incorrect.", "danger")
            return redirect(url_for("student_change_password"))
        if new_password != confirm_password:
            flash("New passwords do not match.", "danger")
            return redirect(url_for("student_change_password"))
        if new_password == old_password:
            flash("New password cannot be same as old password.", "warning")
            return redirect(url_for("student_change_password"))
        current_user.set_password(new_password)
        db.session.commit()
        flash("Password updated successfully.", "success")
        return redirect(url_for("student_dashboard"))
    return render_template("student_change_password.html")

# -------------------- INIT DB COMMAND --------------------

@app.cli.command("init-db")
def init_db():
    """
    Run:
      flask --app app.py init-db
    """
    db.drop_all()
    db.create_all()

    branches = [
        ("CIVIL", "Civil Engineering"),
        ("EEE", "Electrical and Electronics Engineering"),
        ("MECH", "Mechanical Engineering"),
        ("ECE", "Electronics and Communication Engineering"),
        ("CSE", "Computer Science and Engineering"),
    ]
    for code, name in branches:
        db.session.add(Branch(code=code, name=name))

    for code in ["R20", "R23"]:
        db.session.add(Regulation(code=code))

    sem_map = [
        (1, "1-1"),
        (1, "1-2"),
        (2, "2-1"),
        (2, "2-2"),
        (3, "3-1"),
        (3, "3-2"),
        (4, "4-1"),
        (4, "4-2"),
    ]
    num = 1
    for year, name in sem_map:
        db.session.add(Semester(name=name, year=year, number=num))
        num += 1

    admin = User(
        name="System Admin",
        email="admin@jntua.ac.in",
        role=ROLE_ADMIN,
        approved=True,
    )
    admin.set_password("admin123")
    db.session.add(admin)

    db.session.commit()
    print("Database initialized.")

# -------------------- MAIN -------------------------------

if __name__ == "__main__":
    app.run(debug=True)
