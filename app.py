import io
import os
from datetime import date, timedelta
from functools import wraps
from pathlib import Path
from uuid import uuid4

import mysql.connector
import requests
from dotenv import load_dotenv
from flask import Flask, flash, jsonify, redirect, render_template, request, send_file, session, url_for
from msal import PublicClientApplication, SerializableTokenCache
from mysql.connector import Error
from openpyxl import Workbook
from openpyxl.styles import Font
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from werkzeug.security import check_password_hash, generate_password_hash
from werkzeug.utils import secure_filename


load_dotenv()

app = Flask(__name__)

EXCUSE_UPLOAD_FOLDER = Path(__file__).parent / "uploads" / "excuses"

EXCUSE_UPLOAD_FOLDER.mkdir(
    parents=True,
    exist_ok=True
)

app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024

ALLOWED_EXCUSE_EXTENSIONS = {
    "pdf",
    "png",
    "jpg",
    "jpeg",
}

app.secret_key = os.getenv(
    "FLASK_SECRET_KEY",
    "change-this-key-in-env"
)

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=(
        os.getenv(
            "COOKIE_SECURE",
            "false"
        ).lower() == "true"
    ),
    PERMANENT_SESSION_LIFETIME=timedelta(
        minutes=30
    ),
)

_schema_checked = False

OUTLOOK_CACHE_FILE = Path(
    __file__
).with_name(
    ".outlook_token_cache.bin"
)


def get_db():
  from urllib.parse import urlparse, unquote

  database_url = os.getenv("DATABASE_URL")
  if database_url:
      url = urlparse(database_url)
      return mysql.connector.connect(
          host=url.hostname,
          port=url.port or 3306,
          user=unquote(url.username or ""),
          password=unquote(url.password or ""),
          database=unquote(url.path.lstrip("/"))
      )
   return mysql.connector.connect(
        host=os.getenv(
            "DB_HOST",
            "localhost"
        ),
        port=int(
            os.getenv(
                "DB_PORT",
                "3306"
            )
        ),
        user=os.getenv(
            "DB_USER",
            "root"
        ),
        password=os.getenv(
            "DB_PASSWORD",
            ""
        ),
        database=os.getenv(
            "DB_NAME",
            "sarms"
        ),
    )


def ensure_schema_compatibility():

    global _schema_checked

    if _schema_checked:
        return

    try:

        conn = get_db()
        cur = conn.cursor()

        cur.execute(
            "SHOW COLUMNS FROM notifications LIKE 'is_read'"
        )

        if cur.fetchone() is None:

            cur.execute(
                """
                ALTER TABLE notifications
                ADD COLUMN is_read
                TINYINT(1)
                NOT NULL
                DEFAULT 0
                """
            )

        cur.execute(
            "SHOW COLUMNS FROM students LIKE 'notification_email'"
        )

        if cur.fetchone() is None:

            cur.execute(
                """
                ALTER TABLE students
                ADD COLUMN notification_email
                VARCHAR(150)
                """
            )

        cur.execute(
            "SHOW COLUMNS FROM attendance LIKE 'lecture_hours'"
        )

        if cur.fetchone() is None:

            cur.execute(
                """
                ALTER TABLE attendance
                ADD COLUMN lecture_hours
                TINYINT
                NOT NULL
                DEFAULT 1
                """
            )

        cur.execute(
            "SHOW COLUMNS FROM attendance LIKE 'absence_value'"
        )

        if cur.fetchone() is None:

            cur.execute(
                """
                ALTER TABLE attendance
                ADD COLUMN absence_value
                DECIMAL(5,2)
                NOT NULL
                DEFAULT 3
                """
            )

        cur.execute(
            "SHOW COLUMNS FROM attendance LIKE 'is_excused'"
        )

        if cur.fetchone() is None:

            cur.execute(
                """
                ALTER TABLE attendance
                ADD COLUMN is_excused
                TINYINT(1)
                NOT NULL
                DEFAULT 0
                """
            )

        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS course_schedule (
                schedule_id INT AUTO_INCREMENT PRIMARY KEY,
                course_id INT NOT NULL,
                weekday TINYINT NOT NULL,
                lecture_hours TINYINT NOT NULL,
                absence_value DECIMAL(5,2) NOT NULL,

                UNIQUE KEY unique_course_day (
                    course_id,
                    weekday
                ),

                FOREIGN KEY (course_id)
                    REFERENCES courses(course_id)
                    ON DELETE CASCADE
            )
            """
        )

        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS excuse_requests (
                excuse_id INT AUTO_INCREMENT PRIMARY KEY,
                student_id INT NOT NULL,
                course_id INT NOT NULL,
                attendance_id INT NOT NULL,
                reason VARCHAR(500),
                file_path VARCHAR(255),

                status ENUM(
                    'Pending',
                    'Approved',
                    'Rejected'
                )
                NOT NULL DEFAULT 'Pending',

                submitted_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                reviewed_at DATETIME NULL,
                reviewed_by INT NULL,

                FOREIGN KEY (student_id)
                    REFERENCES students(student_id)
                    ON DELETE CASCADE,

                FOREIGN KEY (course_id)
                    REFERENCES courses(course_id)
                    ON DELETE CASCADE,

                FOREIGN KEY (attendance_id)
                    REFERENCES attendance(attendance_id)
                    ON DELETE CASCADE
            )
            """
        )

        cur.execute(
            "SHOW COLUMNS FROM users LIKE 'password'"
        )

        password_column = cur.fetchone()

        if password_column:

            column_type = str(
                password_column[1]
            ).lower()

            if column_type.startswith(
                "varchar("
            ):

                try:

                    current_size = int(
                        column_type.split("(")[1].split(")")[0]
                    )

                except (
                    ValueError,
                    IndexError,
                ):

                    current_size = 255

                if current_size < 255:

                    cur.execute(
                        """
                        ALTER TABLE users
                        MODIFY COLUMN password
                        VARCHAR(255)
                        NOT NULL
                        """
                    )

        conn.commit()

        cur.close()
        conn.close()

        _schema_checked = True

    except Error:

        pass


@app.before_request
def _before_request():

    ensure_schema_compatibility()


@app.after_request
def add_security_headers(
    response
):

    response.headers[
        "X-Content-Type-Options"
    ] = "nosniff"

    response.headers[
        "X-Frame-Options"
    ] = "SAMEORIGIN"

    response.headers[
        "Referrer-Policy"
    ] = "strict-origin-when-cross-origin"

    return response


def login_required(
    role=None
):

    def decorator(
        func
    ):

        @wraps(func)
        def wrapper(
            *args,
            **kwargs
        ):

            if "user_id" not in session:

                flash(
                    "Please login first.",
                    "warning"
                )

                return redirect(
                    url_for(
                        "login"
                    )
                )

            if (
                role
                and session.get(
                    "role"
                )
                != role
            ):

                flash(
                    "You do not have permission to open this page.",
                    "danger"
                )

                return redirect(
                    url_for(
                        "home"
                    )
                )

            return func(
                *args,
                **kwargs
            )

        return wrapper

    return decorator


def risk_level(
    rate
):

    if rate >= 25:
        return "Debarred"

    if rate >= 15:
        return "Warning"

    return "Normal"


def calculate_risk(
    cur,
    student_id,
    course_id
):

    cur.execute(
        """
        UPDATE attendance a

        LEFT JOIN (
            SELECT
                er.attendance_id,
                er.status

            FROM excuse_requests er

            JOIN (
                SELECT
                    attendance_id,
                    MAX(excuse_id) AS latest_excuse_id

                FROM excuse_requests

                GROUP BY attendance_id
            ) latest

              ON latest.latest_excuse_id =
                 er.excuse_id

        ) latest_request

          ON latest_request.attendance_id =
             a.attendance_id

        SET a.is_excused =
            CASE
                WHEN latest_request.status = 'Approved'
                THEN 1
                ELSE 0
            END

        WHERE
            a.student_id = %s
            AND a.course_id = %s
            AND a.status = 'Absent'
        """,
        (
            student_id,
            course_id,
        ),
    )

    cur.execute(
        """
        SELECT
            status,
            absence_value,
            date

        FROM attendance

        WHERE
            student_id = %s
            AND course_id = %s
            AND COALESCE(
                is_excused,
                0
            ) = 0

        ORDER BY
            date,
            attendance_id
        """,
        (
            student_id,
            course_id,
        ),
    )

    records = cur.fetchall()

    absence_rate = 0.0
    late_count = 0
    late_values = []

    for record in records:

        if isinstance(
            record,
            dict
        ):

            status = record[
                "status"
            ]

            absence_value = float(
                record[
                    "absence_value"
                ]
                or 0
            )

        else:

            status = record[0]

            absence_value = float(
                record[1]
                or 0
            )

        if status == "Absent":

            absence_rate += absence_value

        elif status == "Late":

            late_count += 1

            late_values.append(
                absence_value
            )

            if late_count == 3:

                if late_values:

                    absence_rate += (
                        late_values[-1]
                    )

                late_count = 0
                late_values = []

    absence_rate = round(
        min(
            absence_rate,
            100
        ),
        2
    )

    level = risk_level(
        absence_rate
    )

    cur.execute(
        """
        INSERT INTO risk_status(
            student_id,
            course_id,
            absence_rate,
            status_level,
            updated_at
        )
        VALUES(
            %s,
            %s,
            %s,
            %s,
            NOW()
        )

        ON DUPLICATE KEY UPDATE
            absence_rate =
                VALUES(
                    absence_rate
                ),

            status_level =
                VALUES(
                    status_level
                ),

            updated_at = NOW()
        """,
        (
            student_id,
            course_id,
            absence_rate,
            level,
        ),
    )

    return (
        absence_rate,
        level
    )


def refresh_student_risks(
    cur,
    student_id
):

    cur.execute(
        """
        SELECT course_id
        FROM enrollments
        WHERE student_id = %s
        """,
        (
            student_id,
        ),
    )

    courses = cur.fetchall()

    for course in courses:

        course_id = (
            course["course_id"]
            if isinstance(
                course,
                dict
            )
            else course[0]
        )

        calculate_risk(
            cur,
            student_id,
            course_id,
        )


def refresh_teacher_risks(
    cur,
    teacher_id
):

    cur.execute(
        """
        SELECT
            e.student_id,
            e.course_id

        FROM enrollments e

        JOIN courses c
          ON c.course_id =
             e.course_id

        WHERE c.teacher_id = %s
        """,
        (
            teacher_id,
        ),
    )

    pairs = cur.fetchall()

    for pair in pairs:

        if isinstance(
            pair,
            dict
        ):

            student_id = pair[
                "student_id"
            ]

            course_id = pair[
                "course_id"
            ]

        else:

            student_id = pair[0]
            course_id = pair[1]

        calculate_risk(
            cur,
            student_id,
            course_id,
        )


def refresh_all_risks(
    cur
):

    cur.execute(
        """
        SELECT
            student_id,
            course_id

        FROM enrollments
        """
    )

    pairs = cur.fetchall()

    for pair in pairs:

        if isinstance(
            pair,
            dict
        ):

            student_id = pair[
                "student_id"
            ]

            course_id = pair[
                "course_id"
            ]

        else:

            student_id = pair[0]
            course_id = pair[1]

        calculate_risk(
            cur,
            student_id,
            course_id,
        )


def get_schedule_for_date(
    cur,
    course_id,
    selected_date
):

    try:

        selected = date.fromisoformat(
            selected_date
        )

    except ValueError:

        return None

    weekday = selected.weekday()

    cur.execute(
        """
        SELECT
            weekday,
            lecture_hours,
            absence_value

        FROM course_schedule

        WHERE
            course_id = %s
            AND weekday = %s

        LIMIT 1
        """,
        (
            course_id,
            weekday,
        ),
    )

    return cur.fetchone()


def get_outlook_access_token():

    client_id = os.getenv(
        "MS_CLIENT_ID"
    )

    tenant_id = os.getenv(
        "MS_TENANT_ID"
    )

    if (
        not client_id
        or not tenant_id
    ):

        return (
            None,
            "Microsoft settings are missing."
        )

    if not OUTLOOK_CACHE_FILE.exists():

        return (
            None,
            "Outlook is not connected."
        )

    cache = SerializableTokenCache()

    try:

        cache.deserialize(
            OUTLOOK_CACHE_FILE.read_text(
                encoding="utf-8"
            )
        )

    except Exception as exc:

        return (
            None,
            str(exc)
        )

    authority = (
        "https://login.microsoftonline.com/"
        f"{tenant_id}"
    )

    ms_app = PublicClientApplication(
        client_id,
        authority=authority,
        token_cache=cache,
    )

    accounts = ms_app.get_accounts()

    if not accounts:

        return (
            None,
            "Microsoft account not found."
        )

    result = (
        ms_app.acquire_token_silent(
            [
                "Mail.Send",
                "User.Read",
            ],
            account=accounts[0],
        )
    )

    if cache.has_state_changed:

        OUTLOOK_CACHE_FILE.write_text(
            cache.serialize(),
            encoding="utf-8",
        )

    if (
        not result
        or "access_token"
        not in result
    ):

        return (
            None,
            "Microsoft authentication failed."
        )

    return (
        result[
            "access_token"
        ],
        None
    )


def send_outlook_email(
    to_email,
    subject,
    body
):

    if not to_email:

        return (
            False,
            "Notification email is missing."
        )

    access_token, error = (
        get_outlook_access_token()
    )

    if not access_token:

        return (
            False,
            error
        )

    payload = {
        "message": {
            "subject":
                subject,

            "body": {
                "contentType":
                    "Text",

                "content":
                    body,
            },

            "toRecipients": [
                {
                    "emailAddress": {
                        "address":
                            to_email
                    }
                }
            ],
        },

        "saveToSentItems":
            True,
    }

    try:

        response = requests.post(
            "https://graph.microsoft.com/v1.0/me/sendMail",
            headers={
                "Authorization":
                    f"Bearer {access_token}",

                "Content-Type":
                    "application/json",
            },
            json=payload,
            timeout=20,
        )

    except requests.RequestException as exc:

        return (
            False,
            str(exc)
        )

    if response.status_code == 202:

        return (
            True,
            "Email sent."
        )

    return (
        False,
        f"Microsoft Graph error: {response.status_code}"
    )


def get_student_contact(
    cur,
    student_id,
    course_id
):

    cur.execute(
        """
        SELECT
            s.student_id,
            s.name AS student_name,
            s.university_id,
            s.notification_email,
            c.course_name,
            c.course_code

        FROM students s

        JOIN enrollments e
          ON e.student_id =
             s.student_id

        JOIN courses c
          ON c.course_id =
             e.course_id

        WHERE
            s.student_id = %s
            AND c.course_id = %s

        LIMIT 1
        """,
        (
            student_id,
            course_id,
        ),
    )

    return cur.fetchone()


def get_teacher_report_rows(
    teacher_id
):

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    refresh_teacher_risks(
        cur,
        teacher_id,
    )

    conn.commit()

    cur.execute(
        """
        SELECT
            s.name,
            s.university_id,
            c.course_name,
            c.course_code,
            r.absence_rate,
            r.status_level

        FROM risk_status r

        JOIN students s
          ON s.student_id =
             r.student_id

        JOIN courses c
          ON c.course_id =
             r.course_id

        WHERE
            c.teacher_id = %s

        ORDER BY
            r.absence_rate DESC,
            s.name
        """,
        (
            teacher_id,
        ),
    )

    rows = cur.fetchall()

    cur.close()
    conn.close()

    return rows


@app.route("/")
def home():

    if "user_id" not in session:

        return redirect(
            url_for(
                "login"
            )
        )

    role = session.get(
        "role"
    )

    if role == "teacher":

        return redirect(
            url_for(
                "teacher_dashboard"
            )
        )

    if role == "student":

        return redirect(
            url_for(
                "student_dashboard"
            )
        )

    if role == "admin":

        return redirect(
            url_for(
                "admin_dashboard"
            )
        )

    session.clear()

    return redirect(
        url_for(
            "login"
        )
    )


@app.route(
    "/login",
    methods=[
        "GET",
        "POST"
    ]
)
def login():

    if request.method == "POST":

        identifier = (
            request.form.get(
                "identifier"
            )
            or ""
        ).strip()

        password = (
            request.form.get(
                "password"
            )
            or ""
        ).strip()

        if (
            not identifier
            or not password
        ):

            flash(
                "Please enter your University ID/email and password.",
                "danger"
            )

            return render_template(
                "login.html"
            )

        try:

            conn = get_db()

            cur = conn.cursor(
                dictionary=True
            )

            cur.execute(
                """
                SELECT
                    user_id,
                    name,
                    email,
                    university_id,
                    role,
                    password

                FROM users

                WHERE
                    LOWER(email) = LOWER(%s)
                    OR university_id = %s

                LIMIT 1
                """,
                (
                    identifier,
                    identifier,
                ),
            )

            user = cur.fetchone()

            if not user:

                cur.close()
                conn.close()

                flash(
                    "Invalid University ID / email or password.",
                    "danger"
                )

                return render_template(
                    "login.html"
                )

            stored_password = (
                user.get(
                    "password"
                )
                or ""
            )

            if stored_password.startswith(
                (
                    "scrypt:",
                    "pbkdf2:",
                )
            ):

                valid_password = (
                    check_password_hash(
                        stored_password,
                        password,
                    )
                )

            else:

                valid_password = (
                    stored_password
                    == password
                )

                if valid_password:

                    new_hash = (
                        generate_password_hash(
                            password
                        )
                    )

                    cur.execute(
                        """
                        UPDATE users
                        SET password = %s
                        WHERE user_id = %s
                        """,
                        (
                            new_hash,
                            user[
                                "user_id"
                            ],
                        ),
                    )

                    conn.commit()

            cur.close()
            conn.close()

        except Error as exc:

            flash(
                f"Database connection error: {exc}",
                "danger"
            )

            return render_template(
                "login.html"
            )

        if not valid_password:

            flash(
                "Invalid University ID / email or password.",
                "danger"
            )

            return render_template(
                "login.html"
            )

        session.clear()
        session.permanent = True

        session["user_id"] = user[
            "user_id"
        ]

        session["name"] = user[
            "name"
        ]

        session["role"] = user[
            "role"
        ]

        session["university_id"] = user[
            "university_id"
        ]

        return redirect(
            url_for(
                "home"
            )
        )

    return render_template(
        "login.html"
    )


@app.route(
    "/logout"
)
def logout():

    session.clear()

    return redirect(
        url_for(
            "login"
        )
    )


@app.route(
    "/teacher"
)
@login_required(
    "teacher"
)
def teacher_dashboard():

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    refresh_teacher_risks(
        cur,
        session[
            "user_id"
        ],
    )

    conn.commit()

    cur.execute(
        """
        SELECT
            c.*,

            (
                SELECT COUNT(*)
                FROM enrollments e
                WHERE e.course_id =
                      c.course_id
            ) AS student_count

        FROM courses c

        WHERE
            c.teacher_id = %s

        ORDER BY
            c.class_time,
            c.course_name
        """,
        (
            session[
                "user_id"
            ],
        ),
    )

    courses = cur.fetchall()

    cur.execute(
        """
        SELECT
            COUNT(*) AS risk_count

        FROM risk_status r

        JOIN courses c
          ON c.course_id =
             r.course_id

        WHERE
            c.teacher_id = %s
            AND r.status_level
            IN (
                'Warning',
                'Debarred'
            )
        """,
        (
            session[
                "user_id"
            ],
        ),
    )

    risk_count = (
        cur.fetchone()[
            "risk_count"
        ]
    )

    cur.close()
    conn.close()

    return render_template(
        "teacher_dashboard.html",
        courses=courses,
        risk_count=risk_count,
    )


@app.route(
    "/teacher/course/<int:course_id>"
)
@login_required(
    "teacher"
)
def attendance(
    course_id
):

    selected_date = (
        request.args.get(
            "date"
        )
        or date.today().isoformat()
    )

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    cur.execute(
        """
        SELECT *
        FROM courses
        WHERE
            course_id = %s
            AND teacher_id = %s
        """,
        (
            course_id,
            session[
                "user_id"
            ],
        ),
    )

    course = cur.fetchone()

    if not course:

        cur.close()
        conn.close()

        flash(
            "Course not found.",
            "danger"
        )

        return redirect(
            url_for(
                "teacher_dashboard"
            )
        )

    schedule = get_schedule_for_date(
        cur,
        course_id,
        selected_date,
    )

    try:

        selected_day = (
            date.fromisoformat(
                selected_date
            )
        )

        weekday_name = (
            selected_day.strftime(
                "%A"
            )
        )

    except ValueError:

        weekday_name = ""

    cur.execute(
        """
        SELECT
            s.student_id,
            s.name,
            s.name_ar,
            s.university_id,
            a.status,

            COALESCE(
                r.absence_rate,
                0
            ) AS absence_rate,

            COALESCE(
                r.status_level,
                'Normal'
            ) AS status_level

        FROM enrollments e

        JOIN students s
          ON s.student_id =
             e.student_id

        LEFT JOIN attendance a
          ON a.student_id =
             s.student_id
         AND a.course_id =
             e.course_id
         AND a.date = %s

        LEFT JOIN risk_status r
          ON r.student_id =
             s.student_id
         AND r.course_id =
             e.course_id

        WHERE
            e.course_id = %s

        ORDER BY
            s.name
        """,
        (
            selected_date,
            course_id,
        ),
    )

    students = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "attendance.html",
        course=course,
        students=students,
        selected_date=selected_date,
        schedule=schedule,
        weekday_name=weekday_name,
    )


@app.route(
    "/teacher/course/<int:course_id>/save",
    methods=["POST"]
)
@login_required(
    "teacher"
)
def save_attendance(
    course_id
):

    data = (
        request.get_json(
            silent=True
        )
        or {}
    )

    records = data.get(
        "records",
        []
    )

    selected_date = (
        data.get(
            "date"
        )
        or date.today().isoformat()
    )

    mode = (
        data.get(
            "mode"
        )
        or "Manual"
    )

    if not records:

        return jsonify(
            {
                "ok": False,
                "message":
                    "No attendance selected.",
            }
        ), 400

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    cur.execute(
        """
        SELECT course_id
        FROM courses
        WHERE
            course_id = %s
            AND teacher_id = %s
        """,
        (
            course_id,
            session[
                "user_id"
            ],
        ),
    )

    if not cur.fetchone():

        cur.close()
        conn.close()

        return jsonify(
            {
                "ok": False,

                "message":
                    "You do not have permission to edit this course.",
            }
        ), 403

    schedule = (
        get_schedule_for_date(
            cur,
            course_id,
            selected_date,
        )
    )

    if not schedule:

        cur.close()
        conn.close()

        return jsonify(
            {
                "ok": False,

                "message":
                    "No lecture is scheduled for this date.",
            }
        ), 400

    lecture_hours = int(
        schedule[
            "lecture_hours"
        ]
    )

    absence_value = float(
        schedule[
            "absence_value"
        ]
    )

    changed = 0

    pending_emails = []

    for record in records:

        try:

            student_id = int(
                record[
                    "student_id"
                ]
            )

        except (
            KeyError,
            TypeError,
            ValueError,
        ):

            continue

        status = record.get(
            "status"
        )

        if status not in {
            "Present",
            "Absent",
            "Late",
        }:

            continue

        cur.execute(
            """
            SELECT 1
            FROM enrollments
            WHERE
                student_id = %s
                AND course_id = %s
            LIMIT 1
            """,
            (
                student_id,
                course_id,
            ),
        )

        if not cur.fetchone():
            continue

        cur.execute(
            """
            SELECT status
            FROM attendance
            WHERE
                student_id = %s
                AND course_id = %s
                AND date = %s
            LIMIT 1
            """,
            (
                student_id,
                course_id,
                selected_date,
            ),
        )

        previous = cur.fetchone()

        previous_status = (
            previous[
                "status"
            ]
            if previous
            else None
        )

        cur.execute(
            """
            SELECT status_level
            FROM risk_status
            WHERE
                student_id = %s
                AND course_id = %s
            LIMIT 1
            """,
            (
                student_id,
                course_id,
            ),
        )

        previous_risk = (
            cur.fetchone()
        )

        previous_risk_level = (
            previous_risk[
                "status_level"
            ]
            if previous_risk
            else "Normal"
        )

        cur.execute(
            """
            INSERT INTO attendance(
                student_id,
                course_id,
                teacher_id,
                date,
                status,
                attendance_mode,
                lecture_hours,
                absence_value,
                is_excused,
                recorded_at
            )
            VALUES(
                %s,
                %s,
                %s,
                %s,
                %s,
                %s,
                %s,
                %s,
                0,
                NOW()
            )

            ON DUPLICATE KEY UPDATE
                status =
                    VALUES(
                        status
                    ),

                attendance_mode =
                    VALUES(
                        attendance_mode
                    ),

                lecture_hours =
                    VALUES(
                        lecture_hours
                    ),

                absence_value =
                    VALUES(
                        absence_value
                    ),

                is_excused =
                    CASE
                        WHEN
                            VALUES(status) =
                            'Absent'
                        THEN
                            is_excused
                        ELSE
                            0
                    END,

                recorded_at =
                    NOW()
            """,
            (
                student_id,
                course_id,
                session[
                    "user_id"
                ],
                selected_date,
                status,
                mode,
                lecture_hours,
                absence_value,
            ),
        )

        rate, level = calculate_risk(
            cur,
            student_id,
            course_id,
        )

        if previous_status != status:

            changed += 1

        if (
            previous_status
            != status
            and status
            in {
                "Absent",
                "Late",
            }
        ):

            if status == "Absent":

                notification_message = (
                    f"You were marked Absent "
                    f"on {selected_date}. "
                    f"Current absence rate: "
                    f"{rate}%. "
                    f"Current status: "
                    f"{level}."
                )

            else:

                notification_message = (
                    f"You were marked Late "
                    f"on {selected_date}. "
                    f"Current absence rate: "
                    f"{rate}%. "
                    f"Current status: "
                    f"{level}."
                )

            cur.execute(
                """
                INSERT INTO notifications(
                    student_id,
                    course_id,
                    message,
                    type,
                    sent_at,
                    is_read
                )
                VALUES(
                    %s,
                    %s,
                    %s,
                    %s,
                    NOW(),
                    0
                )
                """,
                (
                    student_id,
                    course_id,
                    notification_message,
                    status,
                ),
            )

            contact = get_student_contact(
                cur,
                student_id,
                course_id,
            )

            if (
                contact
                and contact.get(
                    "notification_email"
                )
            ):

                if status == "Absent":

                    subject = (
                        "SARMS Attendance Notification - "
                        f"{contact['course_code']}"
                    )

                    attendance_text = (
                        "ABSENT"
                    )

                else:

                    subject = (
                        "SARMS Late Attendance Notification - "
                        f"{contact['course_code']}"
                    )

                    attendance_text = (
                        "LATE"
                    )

                body = (
                    f"Dear {contact['student_name']},"
                    "\n\n"
                    "You have been marked "
                    f"{attendance_text} in "
                    f"{contact['course_name']} "
                    f"({contact['course_code']}) "
                    f"on {selected_date}."
                    "\n\n"
                    f"Current absence rate: {rate}%\n"
                    f"Current status: {level}\n\n"
                    "Please review your attendance "
                    "record in SARMS."
                    "\n\n"
                    "SARMS - Smart Academic "
                    "Attendance and Absence "
                    "Management System"
                )

                pending_emails.append(
                    {
                        "to":
                            contact[
                                "notification_email"
                            ],

                        "subject":
                            subject,

                        "body":
                            body,
                    }
                )

        risk_changed = (
            status
            in {
                "Absent",
                "Late",
            }
            and level
            != previous_risk_level
            and level
            in {
                "Warning",
                "Debarred",
            }
        )

        if risk_changed:

            if level == "Warning":

                risk_message = (
                    "Warning: your "
                    "absence rate reached "
                    f"{rate}%."
                )

                risk_type = "Warning"

            else:

                risk_message = (
                    "Debarment notice: "
                    "your absence rate "
                    f"reached {rate}%."
                )

                risk_type = "Debarment"

            cur.execute(
                """
                INSERT INTO notifications(
                    student_id,
                    course_id,
                    message,
                    type,
                    sent_at,
                    is_read
                )
                VALUES(
                    %s,
                    %s,
                    %s,
                    %s,
                    NOW(),
                    0
                )
                """,
                (
                    student_id,
                    course_id,
                    risk_message,
                    risk_type,
                ),
            )

    conn.commit()

    cur.close()
    conn.close()

    email_sent = 0
    email_failed = 0

    for email_data in pending_emails:

        success, email_message = (
            send_outlook_email(
                email_data[
                    "to"
                ],
                email_data[
                    "subject"
                ],
                email_data[
                    "body"
                ],
            )
        )

        if success:

            email_sent += 1

        else:

            email_failed += 1

            print(
                "Email error:",
                email_message
            )

    message = (
        "Attendance saved successfully. "
        f"{changed} record(s) updated."
    )

    if pending_emails:

        if email_sent:

            message += (
                f" {email_sent} "
                "email notification(s) sent."
            )

        if email_failed:

            message += (
                f" {email_failed} "
                "email notification(s) "
                "could not be sent."
            )

    return jsonify(
        {
            "ok":
                True,

            "message":
                message,

            "email_sent":
                email_sent,

            "email_failed":
                email_failed,
        }
    )


@app.route(
    "/teacher/reports"
)
@login_required(
    "teacher"
)
def teacher_reports():

    rows = (
        get_teacher_report_rows(
            session[
                "user_id"
            ]
        )
    )

    return render_template(
        "reports.html",
        rows=rows,
    )


@app.route(
    "/teacher/reports/export/excel"
)
@login_required(
    "teacher"
)
def export_reports_excel():

    rows = (
        get_teacher_report_rows(
            session[
                "user_id"
            ]
        )
    )

    workbook = Workbook()

    worksheet = workbook.active

    worksheet.title = (
        "SARMS Attendance Report"
    )

    headers = [
        "Student Name",
        "University ID",
        "Course Code",
        "Course Name",
        "Absence Rate (%)",
        "Risk Status",
    ]

    worksheet.append(
        headers
    )

    for cell in worksheet[1]:

        cell.font = Font(
            bold=True
        )

    for row in rows:

        worksheet.append(
            [
                row[
                    "name"
                ],

                row[
                    "university_id"
                ],

                row[
                    "course_code"
                ],

                row[
                    "course_name"
                ],

                float(
                    row[
                        "absence_rate"
                    ]
                    or 0
                ),

                row[
                    "status_level"
                ],
            ]
        )

    widths = {
        "A": 24,
        "B": 18,
        "C": 16,
        "D": 28,
        "E": 20,
        "F": 16,
    }

    for (
        column,
        width
    ) in widths.items():

        worksheet.column_dimensions[
            column
        ].width = width

    output = io.BytesIO()

    workbook.save(
        output
    )

    output.seek(0)

    filename = (
        "SARMS_Attendance_Report_"
        f"{date.today().isoformat()}"
        ".xlsx"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=(
            "application/vnd."
            "openxmlformats-"
            "officedocument."
            "spreadsheetml.sheet"
        ),
    )


@app.route(
    "/teacher/reports/export/pdf"
)
@login_required(
    "teacher"
)
def export_reports_pdf():

    rows = (
        get_teacher_report_rows(
            session[
                "user_id"
            ]
        )
    )

    output = io.BytesIO()

    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=12 * mm,
        leftMargin=12 * mm,
        topMargin=12 * mm,
        bottomMargin=12 * mm,
    )

    styles = getSampleStyleSheet()

    story = []

    story.append(
        Paragraph(
            "SARMS - Attendance and Risk Report",
            styles[
                "Title"
            ],
        )
    )

    story.append(
        Paragraph(
            "Generated on: "
            f"{date.today().isoformat()}",
            styles[
                "Normal"
            ],
        )
    )

    story.append(
        Spacer(
            1,
            8 * mm
        )
    )

    table_data = [
        [
            "Student Name",
            "University ID",
            "Course",
            "Absence %",
            "Status",
        ]
    ]

    for row in rows:

        table_data.append(
            [
                str(
                    row[
                        "name"
                    ]
                ),

                str(
                    row[
                        "university_id"
                    ]
                ),

                (
                    f"{row['course_code']} - "
                    f"{row['course_name']}"
                ),

                (
                    f"{float(row['absence_rate'] or 0):.2f}%"
                ),

                str(
                    row[
                        "status_level"
                    ]
                ),
            ]
        )

    table = Table(
        table_data,
        repeatRows=1,
        colWidths=[
            55 * mm,
            35 * mm,
            85 * mm,
            30 * mm,
            35 * mm,
        ],
    )

    table.setStyle(
        TableStyle(
            [
                (
                    "BACKGROUND",
                    (0, 0),
                    (-1, 0),
                    colors.HexColor(
                        "#D9EAF7"
                    ),
                ),

                (
                    "TEXTCOLOR",
                    (0, 0),
                    (-1, 0),
                    colors.black,
                ),

                (
                    "FONTNAME",
                    (0, 0),
                    (-1, 0),
                    "Helvetica-Bold",
                ),

                (
                    "FONTNAME",
                    (0, 1),
                    (-1, -1),
                    "Helvetica",
                ),

                (
                    "FONTSIZE",
                    (0, 0),
                    (-1, -1),
                    9,
                ),

                (
                    "GRID",
                    (0, 0),
                    (-1, -1),
                    0.5,
                    colors.grey,
                ),

                (
                    "VALIGN",
                    (0, 0),
                    (-1, -1),
                    "MIDDLE",
                ),

                (
                    "ALIGN",
                    (3, 1),
                    (4, -1),
                    "CENTER",
                ),

                (
                    "ROWBACKGROUNDS",
                    (0, 1),
                    (-1, -1),
                    [
                        colors.white,
                        colors.whitesmoke,
                    ],
                ),

                (
                    "TOPPADDING",
                    (0, 0),
                    (-1, -1),
                    6,
                ),

                (
                    "BOTTOMPADDING",
                    (0, 0),
                    (-1, -1),
                    6,
                ),
            ]
        )
    )

    story.append(
        table
    )

    document.build(
        story
    )

    output.seek(0)

    filename = (
        "SARMS_Attendance_Report_"
        f"{date.today().isoformat()}"
        ".pdf"
    )

    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype=
            "application/pdf",
    )


@app.route(
    "/student"
)
@login_required(
    "student"
)
def student_dashboard():

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    cur.execute(
        """
        SELECT *
        FROM students
        WHERE
            user_id = %s
        LIMIT 1
        """,
        (
            session[
                "user_id"
            ],
        ),
    )

    student = cur.fetchone()

    if not student:

        cur.close()
        conn.close()

        session.clear()

        flash(
            "Student profile not found.",
            "danger"
        )

        return redirect(
            url_for(
                "login"
            )
        )

    refresh_student_risks(
        cur,
        student[
            "student_id"
        ],
    )

    conn.commit()

    cur.execute(
        """
        SELECT
            c.course_id,
            c.course_name,
            c.course_code,
            c.teacher_name,
            c.credits,

            COALESCE(
                r.absence_rate,
                0
            ) AS absence_rate,

            COALESCE(
                r.status_level,
                'Normal'
            ) AS status_level

        FROM enrollments e

        JOIN courses c
          ON c.course_id =
             e.course_id

        LEFT JOIN risk_status r
          ON r.student_id =
             e.student_id
         AND r.course_id =
             e.course_id

        WHERE
            e.student_id = %s

        ORDER BY
            c.course_name
        """,
        (
            student[
                "student_id"
            ],
        ),
    )

    courses = cur.fetchall()

    cur.execute(
        """
        SELECT
            n.notification_id,
            n.message,
            n.type,
            n.sent_at,
            n.is_read,
            c.course_name,
            c.course_code

        FROM notifications n

        JOIN courses c
          ON c.course_id =
             n.course_id

        WHERE
            n.student_id = %s

        ORDER BY
            n.sent_at DESC

        LIMIT 3
        """,
        (
            student[
                "student_id"
            ],
        ),
    )

    latest_notifications = (
        cur.fetchall()
    )

    cur.close()
    conn.close()

    return render_template(
        "student_dashboard.html",
        student=student,
        courses=courses,
        latest_notifications=
            latest_notifications,
    )


def allowed_excuse_file(
    filename
):

    if not filename:

        return False

    extension = (
        Path(filename)
        .suffix
        .lower()
        .lstrip(".")
    )

    return (
        extension
        in ALLOWED_EXCUSE_EXTENSIONS
    )


@app.route(
    "/student/excuses"
)
@login_required(
    "student"
)
def student_excuses():

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    cur.execute(
        """
        SELECT student_id
        FROM students
        WHERE
            user_id = %s
        LIMIT 1
        """,
        (
            session[
                "user_id"
            ],
        ),
    )

    student = cur.fetchone()

    if not student:

        cur.close()
        conn.close()

        return redirect(
            url_for(
                "student_dashboard"
            )
        )

    refresh_student_risks(
        cur,
        student[
            "student_id"
        ],
    )

    conn.commit()

    cur.execute(
        """
        SELECT
            a.attendance_id,
            a.date,
            a.status,
            a.absence_value,
            a.is_excused,

            c.course_id,
            c.course_code,
            c.course_name,

            COALESCE(
                r.absence_rate,
                0
            ) AS course_absence_rate,

            COALESCE(
                r.status_level,
                'Normal'
            ) AS course_status_level,

            er.excuse_id,
            er.status AS excuse_status,
            er.reason,
            er.submitted_at,
            er.reviewed_at

        FROM attendance a

        JOIN courses c
          ON c.course_id =
             a.course_id

        LEFT JOIN risk_status r
          ON r.student_id =
             a.student_id
         AND r.course_id =
             a.course_id

        LEFT JOIN excuse_requests er
          ON er.excuse_id = (

                SELECT
                    er2.excuse_id

                FROM excuse_requests er2

                WHERE
                    er2.attendance_id =
                        a.attendance_id

                    AND er2.student_id =
                        a.student_id

                ORDER BY
                    er2.excuse_id DESC

                LIMIT 1
             )

        WHERE
            a.student_id = %s
            AND a.status = 'Absent'

        ORDER BY
            a.date DESC,
            a.attendance_id DESC
        """,
        (
            student[
                "student_id"
            ],
        ),
    )

    absences = cur.fetchall()

    cur.close()
    conn.close()

    return render_template(
        "student_excuses.html",
        absences=absences,
    )


@app.route(
    "/student/excuses/<int:attendance_id>/submit",
    methods=["POST"]
)
@login_required(
    "student"
)
def submit_excuse(
    attendance_id
):

    reason = (
        request.form.get(
            "reason"
        )
        or ""
    ).strip()

    uploaded_file = (
        request.files.get(
            "excuse_file"
        )
    )

    if not reason:

        flash(
            "Please enter the excuse reason.",
            "danger"
        )

        return redirect(
            url_for(
                "student_excuses"
            )
        )

    if (
        not uploaded_file
        or not uploaded_file.filename
    ):

        flash(
            "Please attach an excuse document.",
            "danger"
        )

        return redirect(
            url_for(
                "student_excuses"
            )
        )

    if not allowed_excuse_file(
        uploaded_file.filename
    ):

        flash(
            "Only PDF, PNG, JPG and JPEG files are allowed.",
            "danger"
        )

        return redirect(
            url_for(
                "student_excuses"
            )
        )

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    cur.execute(
        """
        SELECT
            s.student_id,
            a.course_id,
            a.status,
            a.is_excused

        FROM students s

        JOIN attendance a
          ON a.student_id =
             s.student_id

        WHERE
            s.user_id = %s
            AND a.attendance_id = %s

        LIMIT 1
        """,
        (
            session[
                "user_id"
            ],
            attendance_id,
        ),
    )

    attendance_record = (
        cur.fetchone()
    )

    if (
        not attendance_record
        or attendance_record[
            "status"
        ] != "Absent"
    ):

        cur.close()
        conn.close()

        flash(
            "This absence record was not found.",
            "danger"
        )

        return redirect(
            url_for(
                "student_excuses"
            )
        )

    if attendance_record[
        "is_excused"
    ]:

        cur.close()
        conn.close()

        flash(
            "This absence is already excused.",
            "warning"
        )

        return redirect(
            url_for(
                "student_excuses"
            )
        )

    cur.execute(
        """
        SELECT
            excuse_id

        FROM excuse_requests

        WHERE
            attendance_id = %s
            AND status IN(
                'Pending',
                'Approved'
            )

        LIMIT 1
        """,
        (
            attendance_id,
        ),
    )

    if cur.fetchone():

        cur.close()
        conn.close()

        flash(
            "An excuse request already exists for this absence.",
            "warning"
        )

        return redirect(
            url_for(
                "student_excuses"
            )
        )

    original_filename = (
        uploaded_file.filename
        or ""
    )

    extension = (
        Path(
            original_filename
        )
        .suffix
        .lower()
        .lstrip(".")
    )

    if (
        not extension
        or extension
        not in ALLOWED_EXCUSE_EXTENSIONS
    ):

        cur.close()
        conn.close()

        flash(
            "Only PDF, PNG, JPG and JPEG files are allowed.",
            "danger"
        )

        return redirect(
            url_for(
                "student_excuses"
            )
        )

    safe_name = (
        secure_filename(
            Path(
                original_filename
            ).stem
        )
        or "excuse"
    )

    stored_name = (
        f"{safe_name}_"
        f"{uuid4().hex}."
        f"{extension}"
    )

    file_path = (
        EXCUSE_UPLOAD_FOLDER
        / stored_name
    )

    uploaded_file.save(
        file_path
    )

    cur.execute(
        """
        INSERT INTO excuse_requests(
            student_id,
            course_id,
            attendance_id,
            reason,
            file_path,
            status,
            submitted_at
        )
        VALUES(
            %s,
            %s,
            %s,
            %s,
            %s,
            'Pending',
            NOW()
        )
        """,
        (
            attendance_record[
                "student_id"
            ],

            attendance_record[
                "course_id"
            ],

            attendance_id,

            reason,

            stored_name,
        ),
    )

    conn.commit()

    cur.close()
    conn.close()

    flash(
        "Your excuse was sent to Student Affairs successfully.",
        "success"
    )

    return redirect(
        url_for(
            "student_excuses"
        )
    )


@app.route(
    "/student/notifications"
)
@login_required(
    "student"
)
def student_notifications():

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    cur.execute(
        """
        SELECT student_id
        FROM students
        WHERE user_id = %s
        """,
        (
            session[
                "user_id"
            ],
        ),
    )

    student = cur.fetchone()

    if not student:

        cur.close()
        conn.close()

        return redirect(
            url_for(
                "student_dashboard"
            )
        )

    cur.execute(
        """
        SELECT
            n.notification_id,
            n.message,
            n.type,
            n.sent_at,
            n.is_read,
            c.course_name,
            c.course_code

        FROM notifications n

        JOIN courses c
          ON c.course_id =
             n.course_id

        WHERE
            n.student_id = %s

        ORDER BY
            n.sent_at DESC
        """,
        (
            student[
                "student_id"
            ],
        ),
    )

    notifications = (
        cur.fetchall()
    )

    cur.execute(
        """
        UPDATE notifications
        SET is_read = 1
        WHERE student_id = %s
        """,
        (
            student[
                "student_id"
            ],
        ),
    )

    conn.commit()

    cur.close()
    conn.close()

    return render_template(
        "student_notifications.html",
        notifications=
            notifications,
    )


@app.route(
    "/admin"
)
@login_required(
    "admin"
)
def admin_dashboard():

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    refresh_all_risks(
        cur
    )

    conn.commit()

    stats = {}

    queries = {

        "students":
            """
            SELECT COUNT(*) c
            FROM students
            """,

        "courses":
            """
            SELECT COUNT(*) c
            FROM courses
            """,

        "warning":
            """
            SELECT COUNT(*) c
            FROM risk_status
            WHERE status_level = 'Warning'
            """,

        "debarred":
            """
            SELECT COUNT(*) c
            FROM risk_status
            WHERE status_level = 'Debarred'
            """,
    }

    for (
        key,
        query
    ) in queries.items():

        cur.execute(
            query
        )

        stats[
            key
        ] = (
            cur.fetchone()[
                "c"
            ]
        )

    cur.execute(
        """
        SELECT
            s.name,
            s.university_id,
            c.course_name,
            c.course_code,
            r.absence_rate,
            r.status_level

        FROM risk_status r

        JOIN students s
          ON s.student_id =
             r.student_id

        JOIN courses c
          ON c.course_id =
             r.course_id

        WHERE
            r.status_level
            IN (
                'Warning',
                'Debarred'
            )

        ORDER BY
            r.absence_rate DESC,
            s.name

        LIMIT 20
        """
    )

    risks = cur.fetchall()

    cur.execute(
        """
        SELECT
            er.excuse_id,
            er.student_id,
            er.course_id,
            er.attendance_id,
            er.reason,
            er.file_path,
            er.status,
            er.submitted_at,
            er.reviewed_at,
            er.reviewed_by,

            s.name AS student_name,
            s.university_id,

            c.course_code,
            c.course_name,

            a.date AS attendance_date,
            a.absence_value,
            a.is_excused

        FROM excuse_requests er

        JOIN students s
          ON s.student_id =
             er.student_id

        JOIN courses c
          ON c.course_id =
             er.course_id

        JOIN attendance a
          ON a.attendance_id =
             er.attendance_id

        ORDER BY
            CASE
                WHEN er.status = 'Pending'
                THEN 0
                ELSE 1
            END,

            er.submitted_at DESC,
            er.excuse_id DESC
        """
    )

    excuse_requests = (
        cur.fetchall()
    )

    cur.close()
    conn.close()

    return render_template(
        "admin_dashboard.html",
        stats=stats,
        risks=risks,
        excuse_requests=
            excuse_requests,
    )


@app.route(
    "/admin/excuses/<int:excuse_id>/file"
)
@login_required(
    "admin"
)
def view_excuse_file(
    excuse_id
):

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    cur.execute(
        """
        SELECT
            file_path

        FROM excuse_requests

        WHERE
            excuse_id = %s

        LIMIT 1
        """,
        (
            excuse_id,
        ),
    )

    excuse = cur.fetchone()

    cur.close()
    conn.close()

    if (
        not excuse
        or not excuse.get(
            "file_path"
        )
    ):

        flash(
            "Excuse attachment was not found.",
            "danger"
        )

        return redirect(
            url_for(
                "admin_dashboard"
            )
        )

    stored_name = (
        Path(
            excuse[
                "file_path"
            ]
        ).name
    )

    file_path = (
        EXCUSE_UPLOAD_FOLDER
        / stored_name
    )

    if (
        not file_path.exists()
        or not file_path.is_file()
    ):

        flash(
            "Excuse attachment was not found on the server.",
            "danger"
        )

        return redirect(
            url_for(
                "admin_dashboard"
            )
        )

    return send_file(
        file_path,
        as_attachment=False
    )


@app.route(
    "/admin/excuses/<int:excuse_id>/approve",
    methods=["POST"]
)
@login_required(
    "admin"
)
def approve_excuse(
    excuse_id
):

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    try:

        cur.execute(
            """
            SELECT
                er.excuse_id,
                er.student_id,
                er.course_id,
                er.attendance_id,
                er.status,

                s.name AS student_name,
                s.notification_email,

                c.course_name,
                c.course_code,

                a.date AS attendance_date,
                a.status AS attendance_status,
                a.is_excused

            FROM excuse_requests er

            JOIN students s
              ON s.student_id =
                 er.student_id

            JOIN courses c
              ON c.course_id =
                 er.course_id

            JOIN attendance a
              ON a.attendance_id =
                 er.attendance_id

            WHERE
                er.excuse_id = %s

            LIMIT 1
            """,
            (
                excuse_id,
            ),
        )

        excuse = cur.fetchone()

        if not excuse:

            flash(
                "Excuse request was not found.",
                "danger"
            )

            return redirect(
                url_for(
                    "admin_dashboard"
                )
            )

        if excuse[
            "status"
        ] != "Pending":

            flash(
                "This excuse request has already been reviewed.",
                "warning"
            )

            return redirect(
                url_for(
                    "admin_dashboard"
                )
            )

        if excuse[
            "attendance_status"
        ] != "Absent":

            flash(
                "This attendance record is no longer marked Absent.",
                "danger"
            )

            return redirect(
                url_for(
                    "admin_dashboard"
                )
            )

        cur.execute(
            """
            UPDATE excuse_requests

            SET
                status = 'Approved',
                reviewed_at = NOW(),
                reviewed_by = %s

            WHERE
                excuse_id = %s
                AND status = 'Pending'
            """,
            (
                session[
                    "user_id"
                ],
                excuse_id,
            ),
        )

        cur.execute(
            """
            UPDATE attendance

            SET
                is_excused = 1

            WHERE
                attendance_id = %s
            """,
            (
                excuse[
                    "attendance_id"
                ],
            ),
        )

        rate, level = (
            calculate_risk(
                cur,
                excuse[
                    "student_id"
                ],
                excuse[
                    "course_id"
                ],
            )
        )

        notification_message = (
            f"Your excuse for "
            f"{excuse['course_name']} "
            f"({excuse['course_code']}) "
            f"on {excuse['attendance_date']} "
            f"has been approved. "
            f"The absence is now excused "
            f"and your current absence rate "
            f"is {rate}%. "
            f"Current status: {level}."
        )

        cur.execute(
            """
            INSERT INTO notifications(
                student_id,
                course_id,
                message,
                type,
                sent_at,
                is_read
            )
            VALUES(
                %s,
                %s,
                %s,
                %s,
                NOW(),
                0
            )
            """,
            (
                excuse[
                    "student_id"
                ],

                excuse[
                    "course_id"
                ],

                notification_message,

                "Excuse",
            ),
        )

        conn.commit()

    except Error as exc:

        conn.rollback()

        flash(
            f"Unable to approve excuse: {exc}",
            "danger"
        )

        cur.close()
        conn.close()

        return redirect(
            url_for(
                "admin_dashboard"
            )
        )

    cur.close()
    conn.close()

    if excuse.get(
        "notification_email"
    ):

        subject = (
            "SARMS Excuse Approved - "
            f"{excuse['course_code']}"
        )

        body = (
            f"Dear {excuse['student_name']},"
            "\n\n"
            "Your excuse request for "
            f"{excuse['course_name']} "
            f"({excuse['course_code']}) "
            f"on {excuse['attendance_date']} "
            "has been approved by Student Affairs."
            "\n\n"
            "The absence is now excused and "
            "is no longer counted in your "
            "absence percentage."
            "\n\n"
            f"Current absence rate: {rate}%\n"
            f"Current status: {level}"
            "\n\n"
            "SARMS - Smart Academic Attendance "
            "and Absence Management System"
        )

        success, email_error = (
            send_outlook_email(
                excuse[
                    "notification_email"
                ],
                subject,
                body,
            )
        )

        if not success:

            print(
                "Excuse approval email error:",
                email_error
            )

    flash(
        "Excuse approved successfully. "
        "The student's absence percentage "
        "has been recalculated.",
        "success"
    )

    return redirect(
        url_for(
            "admin_dashboard"
        )
    )


@app.route(
    "/admin/excuses/<int:excuse_id>/reject",
    methods=["POST"]
)
@login_required(
    "admin"
)
def reject_excuse(
    excuse_id
):

    conn = get_db()

    cur = conn.cursor(
        dictionary=True
    )

    try:

        cur.execute(
            """
            SELECT
                er.excuse_id,
                er.student_id,
                er.course_id,
                er.attendance_id,
                er.status,

                s.name AS student_name,
                s.notification_email,

                c.course_name,
                c.course_code,

                a.date AS attendance_date

            FROM excuse_requests er

            JOIN students s
              ON s.student_id =
                 er.student_id

            JOIN courses c
              ON c.course_id =
                 er.course_id

            JOIN attendance a
              ON a.attendance_id =
                 er.attendance_id

            WHERE
                er.excuse_id = %s

            LIMIT 1
            """,
            (
                excuse_id,
            ),
        )

        excuse = cur.fetchone()

        if not excuse:

            flash(
                "Excuse request was not found.",
                "danger"
            )

            return redirect(
                url_for(
                    "admin_dashboard"
                )
            )

        if excuse[
            "status"
        ] != "Pending":

            flash(
                "This excuse request has already been reviewed.",
                "warning"
            )

            return redirect(
                url_for(
                    "admin_dashboard"
                )
            )

        cur.execute(
            """
            UPDATE excuse_requests

            SET
                status = 'Rejected',
                reviewed_at = NOW(),
                reviewed_by = %s

            WHERE
                excuse_id = %s
                AND status = 'Pending'
            """,
            (
                session[
                    "user_id"
                ],
                excuse_id,
            ),
        )

        cur.execute(
            """
            UPDATE attendance

            SET
                is_excused = 0

            WHERE
                attendance_id = %s
            """,
            (
                excuse[
                    "attendance_id"
                ],
            ),
        )

        rate, level = (
            calculate_risk(
                cur,
                excuse[
                    "student_id"
                ],
                excuse[
                    "course_id"
                ],
            )
        )

        notification_message = (
            f"Your excuse for "
            f"{excuse['course_name']} "
            f"({excuse['course_code']}) "
            f"on {excuse['attendance_date']} "
            f"has been rejected. "
            f"The absence remains counted. "
            f"Current absence rate: {rate}%. "
            f"Current status: {level}."
        )

        cur.execute(
            """
            INSERT INTO notifications(
                student_id,
                course_id,
                message,
                type,
                sent_at,
                is_read
            )
            VALUES(
                %s,
                %s,
                %s,
                %s,
                NOW(),
                0
            )
            """,
            (
                excuse[
                    "student_id"
                ],

                excuse[
                    "course_id"
                ],

                notification_message,

                "Excuse",
            ),
        )

        conn.commit()

    except Error as exc:

        conn.rollback()

        flash(
            f"Unable to reject excuse: {exc}",
            "danger"
        )

        cur.close()
        conn.close()

        return redirect(
            url_for(
                "admin_dashboard"
            )
        )

    cur.close()
    conn.close()

    if excuse.get(
        "notification_email"
    ):

        subject = (
            "SARMS Excuse Rejected - "
            f"{excuse['course_code']}"
        )

        body = (
            f"Dear {excuse['student_name']},"
            "\n\n"
            "Your excuse request for "
            f"{excuse['course_name']} "
            f"({excuse['course_code']}) "
            f"on {excuse['attendance_date']} "
            "has been rejected by Student Affairs."
            "\n\n"
            "The absence remains counted "
            "in your absence percentage."
            "\n\n"
            f"Current absence rate: {rate}%\n"
            f"Current status: {level}"
            "\n\n"
            "SARMS - Smart Academic Attendance "
            "and Absence Management System"
        )

        success, email_error = (
            send_outlook_email(
                excuse[
                    "notification_email"
                ],
                subject,
                body,
            )
        )

        if not success:

            print(
                "Excuse rejection email error:",
                email_error
            )

    flash(
        "Excuse rejected successfully.",
        "success"
    )

    return redirect(
        url_for(
            "admin_dashboard"
        )
    )


@app.context_processor
def inject_notification_count():

    if (
        session.get(
            "role"
        )
        != "student"
        or not session.get(
            "user_id"
        )
    ):

        return {
            "notification_count":
                0
        }

    try:

        conn = get_db()

        cur = conn.cursor(
            dictionary=True
        )

        cur.execute(
            """
            SELECT
                COUNT(*) AS total

            FROM notifications n

            JOIN students s
              ON s.student_id =
                 n.student_id

            WHERE
                s.user_id = %s
                AND n.is_read = 0
            """,
            (
                session[
                    "user_id"
                ],
            ),
        )

        result = cur.fetchone()

        cur.close()
        conn.close()

        return {
            "notification_count":
                (
                    result[
                        "total"
                    ]
                    if result
                    else 0
                )
        }

    except Error:

        return {
            "notification_count":
                0
        }


if __name__ == "__main__":

    app.run(
        debug=True
    )
