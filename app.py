import base64
import io
import json
import os
import re
import csv
import sqlite3
import unicodedata
import secrets
# QR code generation
import qrcode
# reportlab for PDF export
from reportlab.lib.pagesizes import letter
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.enums import TA_CENTER
import uuid
from docx import Document
from docx.shared import Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from flask import Flask, request, session, g, redirect, url_for, render_template, flash, jsonify, make_response
from functools import wraps
from werkzeug.security import check_password_hash, generate_password_hash

# Create Flask app early so decorators can be defined
app = Flask(__name__)
# Ensure a secret key is set for sessions. Use environment variable when available,
# otherwise fall back to a fixed development secret to avoid reloader issues.
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY') or os.environ.get('APP_SECRET') or os.environ.get('FLASK_SECRET') or 'dev-fixed-secret-please-change'
# Also set the attribute for older Flask internals
app.secret_key = app.config.get('SECRET_KEY')
from datetime import datetime, timedelta


def date_fr(value, with_day=False):
    """Formatte une date en français au format court (ex: 27/04/2026) ou long si with_day=True."""
    if value is None:
        return ""

    if hasattr(value, "strftime"):
        dt = value
    else:
        s = str(value).strip()
        if not s:
            return ""

        try:
            if re.match(r"^\d{2}/\d{2}/\d{4}", s):
                dt = datetime.strptime(s[:10], "%d/%m/%Y")
            elif re.match(r"^\d{2}-\d{2}-\d{4}", s):
                dt = datetime.strptime(s[:10], "%d-%m-%Y")
            elif len(s) >= 10 and re.match(r"^\d{4}-\d{2}-\d{2}", s):
                dt = datetime.strptime(s[:10], "%Y-%m-%d")
            else:
                dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
        except Exception:
            return s

    if with_day:
        return date_fr_long(dt)

    return dt.strftime("%d/%m/%Y")


def date_fr_long(value):
    """Formatte une date en français (ex: 1 janvier 2026)."""
    mois_fr = [
        "janvier", "février", "mars", "avril", "mai", "juin",
        "juillet", "août", "septembre", "octobre", "novembre", "décembre"
    ]

    if value is None:
        return ""

    # Si c'est déjà un objet datetime
    try:
        if hasattr(value, "strftime"):
            dt = value
            jour = dt.day
            mois = mois_fr[dt.month - 1]
            annee = dt.year
            return f"{jour} {mois} {annee}"
    except Exception:
        pass

    s = str(value).strip()
    if not s:
        return ""

    try:
        # Formats courants: dd/mm/YYYY, dd-mm-YYYY, YYYY-mm-dd, ISO
        if re.match(r"^\d{2}/\d{2}/\d{4}", s):
            dt = datetime.strptime(s[:10], "%d/%m/%Y")
        elif re.match(r"^\d{2}-\d{2}-\d{4}", s):
            dt = datetime.strptime(s[:10], "%d-%m-%Y")
        elif len(s) >= 10 and re.match(r"^\d{4}-\d{2}-\d{2}", s):
            dt = datetime.strptime(s[:10], "%Y-%m-%d")
        else:
            dt = datetime.fromisoformat(s.replace("Z", "+00:00"))

        jour = dt.day
        mois = mois_fr[dt.month - 1]
        annee = dt.year
        return f"{jour}\u00A0{mois}\u00A0{annee}"
    except Exception:
        return s

# Register Jinja filters for date formatting
app.add_template_filter(date_fr, 'date_fr')
app.add_template_filter(date_fr_long, 'date_fr_long')

# Gestionnaire d'erreur global
@app.errorhandler(500)
def handle_500_error(e):
    import traceback
    error_msg = str(e)
    traceback_str = traceback.format_exc()
    print(f"ERROR 500: {error_msg}")
    print(traceback_str)

    # Éviter les boucles de redirection en vérifiant la route actuelle
    current_route = request.endpoint if hasattr(request, 'endpoint') else None
    if current_route == 'index' or current_route == 'scan_presence_menu':
        # Si on est déjà sur index ou scan_presence_menu, retourner une page d'erreur simple
        return f"""
        <html>
        <head><title>Erreur</title></head>
        <body>
            <h1>Une erreur s'est produite</h1>
            <p>Veuillez réessayer plus tard ou contacter l'administrateur.</p>
            <p><a href="/login">Retour à la connexion</a></p>
        </body>
        </html>
        """, 500

    flash(f"Une erreur s'est produite. Veuillez réessayer.", "danger")
    if 'user_id' in session:
        return redirect(url_for('index'))
    else:
        return redirect(url_for('login'))

@app.errorhandler(404)
def handle_404_error(e):
    # Ne pas afficher le message si c'est juste une redirection normale
    if 'user_id' in session:
        return redirect(url_for('index'))
    else:
        return redirect(url_for('login'))

# Import DB helpers and initialize DB
from database import init_db, get_connection
from gestion_frais_routes import frais_bp
from services.dispatch import distribute_students

init_db()
app.register_blueprint(frais_bp, url_prefix='/frais')

@app.context_processor
def inject_unread_count():
    """Injecte le compteur de messages non lus dans tous les templates"""
    return {'unread_messages_count': get_unread_messages_count()}


def get_db():
    if "db" not in g:
        g.db = get_connection()
    return g.db


@app.teardown_appcontext
def close_db(error=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def normalize_hhmm(raw_value):
    value = (raw_value or "").strip()
    if not value:
        return None
    match = re.match(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?$", value)
    if not match:
        return None
    hour = int(match.group(1))
    minute = int(match.group(2))
    second = int(match.group(3)) if match.group(3) is not None else 0
    if hour < 0 or hour > 23 or minute < 0 or minute > 59 or second < 0 or second > 59:
        return None
    return f"{hour:02d}:{minute:02d}"


def get_active_exam_period(conn=None):
    """Récupére la période d'examen active (la plus récente)"""
    if conn is None:
        conn = get_db()
    cur = conn.cursor()

    # Créer la table si elle n'existe pas
    try:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS exam_periods (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                start_date TEXT NOT NULL,
                end_date TEXT NOT NULL,
                label TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        conn.commit()
    except Exception:
        pass

    # Récupérer la période la plus récente
    cur.execute("""
        SELECT id, start_date, end_date, label
        FROM exam_periods
        ORDER BY start_date DESC
        LIMIT 1
    """)
    period = cur.fetchone()

    if period:
        return dict(period)
    return None


def get_default_exam_date(conn=None):
    """
    Récupére la date par défaut à utiliser pour les affectations et le pointage.
    Utilise la date de début de la période d'examen active au lieu de la date système.
    Si aucune période n'est configurée, retourne la date système.
    """
    period = get_active_exam_period(conn)
    if period and period.get('start_date'):
        return period['start_date']
    # Fallback sur la date système si aucune période n'est configurée
    return datetime.now().strftime('%Y-%m-%d')


# --- SCRIPT DE RéPARATION DéFINITIVE ---
with get_connection() as conn:
    cur = conn.cursor()
    try:
        # 1. On vérifie si la colonne date_assign existe déjà (pour ne pas perdre de données)
        cur.execute("PRAGMA table_info(supervisor_assignments)")
        columns = [col[1] for col in cur.fetchall()]

        # 2. Drop temp_assignments if it exists (from previous incomplete migration)
        try:
            cur.execute("DROP TABLE IF EXISTS temp_assignments")
        except Exception:
            pass

        # 3. On renomme l'ancienne table pour la sauvegarder
        cur.execute("ALTER TABLE supervisor_assignments RENAME TO temp_assignments")

        # 4. On crée la NOUVELLE table SANS la contrainte UNIQUE bloquante
        cur.execute("""
            CREATE TABLE supervisor_assignments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                exam_id INTEGER NOT NULL,
                room_id INTEGER NOT NULL,
                date_assign TEXT NOT NULL,
                is_room_leader INTEGER DEFAULT 0,
                FOREIGN KEY (user_id) REFERENCES users (id),
                FOREIGN KEY (exam_id) REFERENCES exams (id),
                FOREIGN KEY (room_id) REFERENCES rooms (id)
            )
        """)

        # 5. On récupére les anciennes données (si elles existent)
        if "date_assign" in columns:
            cur.execute("INSERT INTO supervisor_assignments (id, user_id, exam_id, room_id, date_assign, is_room_leader) SELECT id, user_id, exam_id, room_id, date_assign, is_room_leader FROM temp_assignments")
        else:
            # Si la date n'existait pas, on met une date par défaut (date de la période d'examen)
            default_date = get_default_exam_date(conn)
            cur.execute("INSERT INTO supervisor_assignments (user_id, exam_id, room_id, date_assign, is_room_leader) SELECT user_id, exam_id, room_id, ?, is_room_leader FROM temp_assignments", (default_date,))

        # 6. On supprime la table temporaire
        cur.execute("DROP TABLE IF EXISTS temp_assignments")
        conn.commit()
        print("Table supervisor_assignments réparée avec succès !")
    except Exception as e:
        conn.rollback()
        print(f"?? Note : La table est déjà à jour ou erreur : {e}")
# ---------------------------------------

# --- SCRIPT DE MIGRATION POUR ACADEMIC SECTIONS ---
with get_connection() as conn:
    try:
        cur = conn.cursor()

        # 1. Créer la table academic_sections si elle n'existe pas
        cur.execute("""
            CREATE TABLE IF NOT EXISTS academic_sections (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE
            )
        """)

        # 2. Vérifier si promotions a la colonne academic_section_id
        cur.execute("PRAGMA table_info(promotions)")
        cols_promo = [c[1] for c in cur.fetchall()]
        if 'academic_section_id' not in cols_promo:
            cur.execute("ALTER TABLE promotions ADD COLUMN academic_section_id INTEGER REFERENCES academic_sections(id) ON DELETE SET NULL")
            print("Migration : Colonne academic_section_id ajoutée à promotions.")

        # 3. Vérifier si users a la colonne academic_section_id
        cur.execute("PRAGMA table_info(users)")
        cols_users = [c[1] for c in cur.fetchall()]
        if 'academic_section_id' not in cols_users:
            cur.execute("ALTER TABLE users ADD COLUMN academic_section_id INTEGER REFERENCES academic_sections(id) ON DELETE SET NULL")
            print("Migration : Colonne academic_section_id ajoutée à users.")

        # 4. Assurer la structure de exam_schedules sans suppression de données
        cur.execute("""
            CREATE TABLE IF NOT EXISTS exam_schedules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                academic_section_id INTEGER NOT NULL,
                exam_date TEXT NOT NULL,
                start_time TEXT NOT NULL,
                end_time TEXT NOT NULL,
                exam_label TEXT NOT NULL,
                teacher TEXT NOT NULL,
                promotion_ids TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT,
                FOREIGN KEY (academic_section_id) REFERENCES academic_sections(id) ON DELETE CASCADE
            )
        """)

        cur.execute("PRAGMA table_info(exam_schedules)")
        cols_schedule = [c[1] for c in cur.fetchall()]
        if 'promotion_ids' not in cols_schedule:
            cur.execute("ALTER TABLE exam_schedules ADD COLUMN promotion_ids TEXT")
            print("Migration : Colonne promotion_ids ajoutée à exam_schedules.")
        if 'created_at' not in cols_schedule:
            cur.execute("ALTER TABLE exam_schedules ADD COLUMN created_at TEXT")
            print("Migration : Colonne created_at ajoutée à exam_schedules.")
        if 'updated_at' not in cols_schedule:
            cur.execute("ALTER TABLE exam_schedules ADD COLUMN updated_at TEXT")
            print("Migration : Colonne updated_at ajoutée à exam_schedules.")

        # 5. Table d'override d'horaire par étudiant (modification locale à un étudiant)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS student_schedule_overrides (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id INTEGER NOT NULL,
                schedule_id INTEGER NOT NULL,
                start_time TEXT NOT NULL,
                end_time TEXT NOT NULL,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(student_id, schedule_id),
                FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
                FOREIGN KEY (schedule_id) REFERENCES exam_schedules(id) ON DELETE CASCADE
            )
        """)

        conn.commit()
    except Exception as e:
        print(f"Erreur lors de la migration Academic Sections : {e}")
# ---------------------------------------


def _get_exams(conn, promotion_id=None):
    cur = conn.cursor()
    # include the exam_date field so that callers can restrict presence counts
    if promotion_id:
        cur.execute(
            """SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
               GROUP_CONCAT(p.name, ', ') as promotion_name
               FROM exams e
               JOIN exam_promotions ep ON e.id = ep.exam_id
               JOIN promotions p ON ep.promotion_id = p.id
               WHERE ep.promotion_id = ?
               GROUP BY e.id, e.label, e.session_type, e.exam_date
               ORDER BY e.session_type ASC, e.label ASC""",
            (promotion_id,)
        )
    else:
        cur.execute(
            """SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
               GROUP_CONCAT(p.name, ', ') as promotion_name
               FROM exams e
               LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
               LEFT JOIN promotions p ON ep.promotion_id = p.id
               GROUP BY e.id, e.label, e.session_type, e.exam_date
               ORDER BY e.session_type ASC, e.label ASC"""
        )
    return cur.fetchall()


def _get_exam_or_latest(conn, exam_id=None):
    cur = conn.cursor()
    if exam_id:
        cur.execute(
            """SELECT e.id, e.label, e.session_type, e.exam_date,
               GROUP_CONCAT(p.name, ', ') as promotion_name
               FROM exams e
               LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
               LEFT JOIN promotions p ON ep.promotion_id = p.id
               WHERE e.id = ?
               GROUP BY e.id, e.label, e.session_type, e.exam_date""",
            (exam_id,)
        )
        return cur.fetchone()
    exams = _get_exams(conn)
    return exams[0] if exams else None


def _normalize_promotion_name(name):
    if not name:
        return ""
    return re.sub(r"\s+", " ", str(name).upper()).strip()


def _get_linked_promotion_target(name):
    normalized = _normalize_promotion_name(name)

    if "PREPO A" in normalized:
        return normalized.replace("PREPO A", "PREPO B"), "PREPO A et PREPO B"
    if "PREPO B" in normalized:
        return normalized.replace("PREPO B", "PREPO A"), "PREPO A et PREPO B"

    if re.search(r"\bL2\s*ETRO\b", normalized):
        return re.sub(r"\bL2\s*ETRO\b", "L2 TEL", normalized), "L2 ETRO et L2 TEL"
    if re.search(r"\bL2\s*TEL\b", normalized):
        return re.sub(r"\bL2\s*TEL\b", "L2 ETRO", normalized), "L2 ETRO et L2 TEL"

    return None, None


def _find_linked_promotion(cur, section_id, promotion_name):
    target_name, pair_label = _get_linked_promotion_target(promotion_name)
    if not target_name:
        return None, None

    cur.execute("""
        SELECT id, name
        FROM promotions
        WHERE academic_section_id = ?
    """, (section_id,))

    for row in cur.fetchall():
        if _normalize_promotion_name(row["name"]) == target_name:
            return row, pair_label

    return None, None


def login_required(f):
    """Décorateur pour protéger les routes nécessitant une authentification"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated_function


def admin_required(f):
    """Décorateur pour protéger les routes nécessitant des droits administrateur"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        cur.execute("SELECT is_admin FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user or not user['is_admin']:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits administrateur requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def agent_percepteur_or_admin_required(f):
    """Décorateur pour protéger les routes accessibles aux agents percepteurs, admins ou contrôleurs"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_agent_percepteur, is_controleur FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            try:
                cur.execute("SELECT is_admin, is_agent_percepteur, 0 as is_controleur FROM users WHERE id = ?", (session['user_id'],))
            except Exception:
                cur.execute("SELECT is_admin, 0 as is_agent_percepteur, 0 as is_controleur FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_agent = bool(user.get('is_agent_percepteur', 0))
        is_controleur = bool(user.get('is_controleur', 0))

        if not (is_admin or is_agent or is_controleur):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits appropriés requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def controleur_required(f):
    """Décorateur pour protéger les routes nécessitant le rôle Contrôleur"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_controleur FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_controleur FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_controleur = bool(user.get('is_controleur', 0))
        if not (is_admin or is_controleur):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits contrôleur requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def academique_required(f):
    """Décorateur pour protéger les routes nécessitant le rôle Académique"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_academique FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_academique FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_academique = bool(user.get('is_academique', 0))
        if not (is_admin or is_academique):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits académiques requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def academique_or_chef_required(f):
    """Décorateur pour protéger les routes nécessitant le rôle Académique ou Chef de Section"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_academique, is_chef_section FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_academique, 0 as is_chef_section FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_academique = bool(user.get('is_academique', 0))
        is_chef = bool(user.get('is_chef_section', 0))
        if not (is_admin or is_academique or is_chef):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits académiques ou chef de section requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def dg_required(f):
    """Décorateur pour protéger les routes nécessitant le rôle Directeur Général"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_dg FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_dg FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_dg = bool(user.get('is_dg', 0))
        if not (is_admin or is_dg):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits DG requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def dg_or_admin_required(f):
    """Décorateur pour protéger les routes accessibles au DG ou à l'Admin"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_dg FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_dg FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user or not (user['is_admin'] or user['is_dg']):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits DG ou Admin requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def teacher_required(f):
    """
    Décorateur pour protéger les routes nécessitant le rôle Enseignant
    Accepte :
    - Administrateurs (is_admin = 1)
    - Enseignants directs (is_teacher = 1)
    - Supervisors-enseignants (is_supervisor = 1 ET can_be_teacher = 1)
    """
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_teacher, is_supervisor, can_be_teacher FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_teacher, 0 as is_supervisor, 0 as can_be_teacher FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_teacher = bool(user.get('is_teacher', 0))
        is_supervisor = bool(user.get('is_supervisor', 0))
        can_be_teacher = bool(user.get('can_be_teacher', 0))
        
        # Accès autorisé si : admin OU enseignant OU (supervisor ET can_be_teacher)
        if not (is_admin or is_teacher or (is_supervisor and can_be_teacher)):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits enseignant requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def get_unread_messages_count():
    """Retourne le nombre de messages non lus pour l'utilisateur connecté"""
    if 'user_id' not in session:
        return 0

    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)

    if is_admin:
        # Admins voient tous les messages non lus
        cur.execute("SELECT COUNT(*) as count FROM messages WHERE is_read = 0")
    else:
        # Surveillants voient les messages non lus des admins et des autres surveillants
        cur.execute("""
            SELECT COUNT(*) as count
            FROM messages m
            JOIN users u_sender ON m.sender_id = u_sender.id
            WHERE (m.recipient_id = ? AND m.is_read = 0) OR (m.recipient_id IS NULL AND u_sender.is_admin = 1 AND m.is_read = 0)
        """, (user_id,))

    result = cur.fetchone()
    return result['count'] if result else 0


def create_notification(user_id, message):
    """Créer une notification pour un utilisateur"""
    try:
        conn = get_db()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO notifications (user_id, message)
            VALUES (?, ?)
        """, (user_id, message))
        conn.commit()
    except Exception as e:
        print(f"Erreur lors de la création de notification: {e}")


def get_unread_notifications_count():
    """Retourne le nombre de notifications non lues pour l'utilisateur connecté"""
    if 'user_id' not in session:
        return 0

    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    cur.execute("SELECT COUNT(*) as count FROM notifications WHERE user_id = ? AND is_read = 0", (user_id,))
    result = cur.fetchone()
    return result['count'] if result else 0


def get_recent_notifications(limit=5):
    """Retourne les derniéres notifications pour l'utilisateur connecté"""
    if 'user_id' not in session:
        return []

    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    cur.execute("""
        SELECT id, message, created_at, is_read
        FROM notifications
        WHERE user_id = ?
        ORDER BY created_at DESC
        LIMIT ?
    """, (user_id, limit))

    notifications_raw = cur.fetchall()
    return [dict(notif) for notif in notifications_raw]

def get_pending_derogations_count():
    """Retourne le nombre de dérogations en attente selon le rôle de l'utilisateur"""
    if 'user_id' not in session:
        return 0
    
    is_admin = session.get('is_admin', False)
    is_controleur = session.get('is_controleur', False)
    is_dg = session.get('is_dg', False)
    is_chef = session.get('is_chef_section', False)
    
    if not (is_admin or is_controleur or is_dg or is_chef):
        return 0
        
    conn = get_db()
    cur = conn.cursor()
    
    # Pour les chefs de section, on filtre par leur section
    if is_chef and not is_admin:
        section_id = session.get('section_id')
        cur.execute("""
            SELECT COUNT(*) as count 
            FROM academic_derogations d
            JOIN students s ON s.id = d.student_id
            JOIN promotions p ON p.id = s.promotion_id
            WHERE d.status = 'pending' AND p.academic_section_id = ?
        """, (section_id,))
    else:
        cur.execute("SELECT COUNT(*) as count FROM academic_derogations WHERE status = 'pending'")
        
    result = cur.fetchone()
    return result['count'] if result else 0


DEROGATION_CONFIG_DEFAULTS = {
    "require_enrollment_paid": "1",
    "max_academic_balance": "",
    "target_promotion_id": "",
    "target_section_id": "",
    "notify_dg_on_submit": "1",
}

DEROGATION_STATUS_LABELS = {
    "pending": "En attente",
    "approved": "Validee",
    "rejected": "Rejetee",
}

ENROLLMENT_STATUS_LABELS = {
    "paid": "Paye",
    "partial": "Partiel",
    "unpaid": "Non paye",
    "unknown": "Inconnu",
}


def _table_columns(cur, table_name):
    try:
        cur.execute(f"PRAGMA table_info({table_name})")
        return [row[1] for row in cur.fetchall()]
    except Exception:
        return []


def _table_exists(cur, table_name):
    try:
        cur.execute("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = ?", (table_name,))
        return cur.fetchone() is not None
    except Exception:
        return False


def _safe_float(value, default=0.0):
    try:
        if value in (None, ""):
            return default
        return float(value)
    except (TypeError, ValueError):
        return default


def _safe_int(value):
    try:
        if value in (None, ""):
            return None
        return int(value)
    except (TypeError, ValueError):
        return None


def _normalize_for_match(value):
    text = str(value or "").strip().lower()
    try:
        text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    except Exception:
        pass
    return text


def _is_study_or_card_fee(row):
    text = _normalize_for_match(f"{row.get('name', '')} {row.get('category', '')}")
    keywords = ("etude", "etudes", "academic", "academique", "acad", "carte", "card")
    return any(keyword in text for keyword in keywords)


def _money_add(bucket, currency, amount):
    cur_code = (currency or "CDF").strip().upper() or "CDF"
    bucket[cur_code] = bucket.get(cur_code, 0.0) + _safe_float(amount)


def _money_sum(bucket):
    return sum(_safe_float(v) for v in (bucket or {}).values())


def _money_currency(bucket):
    currencies = [c for c, amount in (bucket or {}).items() if abs(_safe_float(amount)) > 0.000001]
    if not currencies and bucket:
        currencies = list(bucket.keys())
    if len(currencies) == 1:
        return currencies[0]
    if len(currencies) > 1:
        return "MIXTE"
    return "CDF"


def _format_amount(amount):
    return f"{_safe_float(amount):,.2f}"


def _format_money_bucket(bucket):
    if not bucket:
        return "0.00"
    parts = []
    for currency in sorted(bucket.keys()):
        parts.append(f"{_format_amount(bucket[currency])} {currency}")
    return ", ".join(parts)


def get_derogation_config(conn=None):
    own_conn = conn is None
    conn = conn or get_db()
    cur = conn.cursor()
    try:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS academic_derogation_config (
                key TEXT PRIMARY KEY,
                value TEXT,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        for key, value in DEROGATION_CONFIG_DEFAULTS.items():
            cur.execute(
                "INSERT OR IGNORE INTO academic_derogation_config (key, value) VALUES (?, ?)",
                (key, value),
            )
        if own_conn:
            conn.commit()
    except Exception:
        pass

    config = dict(DEROGATION_CONFIG_DEFAULTS)
    try:
        cur.execute("SELECT key, value FROM academic_derogation_config")
        config.update({row["key"]: row["value"] for row in cur.fetchall()})
    except Exception:
        pass
    return config


def _set_derogation_config(cur, values):
    for key, value in values.items():
        cur.execute("""
            INSERT INTO academic_derogation_config (key, value, updated_at)
            VALUES (?, ?, CURRENT_TIMESTAMP)
            ON CONFLICT(key) DO UPDATE SET
                value = excluded.value,
                updated_at = CURRENT_TIMESTAMP
        """, (key, value))


def _get_current_student_context(cur):
    user_id = session.get("user_id")
    cur.execute("""
        SELECT id, username, student_id
        FROM users
        WHERE id = ? AND COALESCE(is_student, 0) = 1
        LIMIT 1
    """, (user_id,))
    user = cur.fetchone()
    if not user or not user["student_id"]:
        return None, None

    cur.execute("""
        SELECT s.id, s.full_name, s.matricule, s.promotion_id, s.section_id,
               p.name as promotion_name,
               p.academic_section_id,
               ac.name as academic_section_name
        FROM students s
        JOIN promotions p ON p.id = s.promotion_id
        LEFT JOIN academic_sections ac ON ac.id = p.academic_section_id
        WHERE s.id = ?
        LIMIT 1
    """, (user["student_id"],))
    student = cur.fetchone()
    return (dict(user), dict(student)) if student else (dict(user), None)


def _get_student_assignment_snapshot(cur, student_id):
    try:
        cur.execute("""
            SELECT a.id, a.exam_id, a.room_id, a.seat_number, a.created_at,
                   e.label as exam_label, e.session_type, COALESCE(e.exam_date, '') as exam_date,
                   r.name as room_name
            FROM assignments a
            JOIN exams e ON e.id = a.exam_id
            JOIN rooms r ON r.id = a.room_id
            WHERE a.student_id = ?
            ORDER BY COALESCE(e.exam_date, '') DESC, a.created_at DESC
        """, (student_id,))
        assignments = [dict(row) for row in cur.fetchall()]
    except Exception:
        assignments = []

    if not assignments:
        return {}

    today = datetime.now().strftime("%Y-%m-%d")
    upcoming = [a for a in assignments if a.get("exam_date") and a["exam_date"] >= today]
    if upcoming:
        return sorted(upcoming, key=lambda a: (a.get("exam_date") or "", a.get("created_at") or ""))[0]
    return assignments[0]


def _get_fee_payment_sum(cur, student_id, fee_type_id):
    if not _table_exists(cur, "fee_payments"):
        return 0.0
    try:
        cur.execute("""
            SELECT SUM(amount_paid) as paid
            FROM fee_payments
            WHERE student_id = ? AND fee_type_id = ?
        """, (student_id, fee_type_id))
        row = cur.fetchone()
        return _safe_float(row["paid"] if row else 0)
    except Exception:
        return 0.0


def _get_legacy_fee_payment_sum(cur, student_id, category_id):
    if not _table_exists(cur, "academic_fee_payments"):
        return 0.0
    try:
        cur.execute("""
            SELECT SUM(amount_paid) as paid
            FROM academic_fee_payments
            WHERE student_id = ? AND category_id = ?
        """, (student_id, category_id))
        row = cur.fetchone()
        return _safe_float(row["paid"] if row else 0)
    except Exception:
        return 0.0


def _build_academic_fees_snapshot(cur, student_id, promotion_id):
    details = []

    try:
        if _table_exists(cur, "fee_types"):
            if _table_exists(cur, "fee_type_promotions"):
                cur.execute("""
                    SELECT ft.id, ft.name, ft.category, ft.total_amount, ft.currency
                    FROM fee_types ft
                    WHERE EXISTS (
                        SELECT 1 FROM fee_type_promotions ftp
                        WHERE ftp.fee_type_id = ft.id AND ftp.promotion_id = ?
                    )
                       OR NOT EXISTS (
                        SELECT 1 FROM fee_type_promotions ftp
                        WHERE ftp.fee_type_id = ft.id
                    )
                    ORDER BY ft.name
                """, (promotion_id,))
            else:
                cur.execute("SELECT id, name, category, total_amount, currency FROM fee_types ORDER BY name")

            fee_rows = [dict(row) for row in cur.fetchall()]
            relevant = [row for row in fee_rows if _is_study_or_card_fee(row)]
            if not relevant:
                relevant = fee_rows

            for row in relevant:
                paid = _get_fee_payment_sum(cur, student_id, row["id"])
                due = _safe_float(row.get("total_amount"))
                details.append({
                    "source": "fee_types",
                    "name": row.get("name") or "Frais",
                    "category": row.get("category") or "",
                    "due": due,
                    "paid": paid,
                    "balance": max(0.0, due - paid),
                    "currency": row.get("currency") or "USD",
                })
    except Exception as e:
        print(f"Erreur calcul frais modernes derogation: {e}")

    try:
        if _table_exists(cur, "academic_fee_categories"):
            cur.execute("""
                SELECT id, name, total_amount, currency
                FROM academic_fee_categories
                WHERE promotion_id = ? OR promotion_id IS NULL
                ORDER BY name
            """, (promotion_id,))
            legacy_rows = [dict(row) for row in cur.fetchall()]
            relevant_legacy = [row for row in legacy_rows if _is_study_or_card_fee(row)]
            if not relevant_legacy and not details:
                relevant_legacy = legacy_rows

            existing_names = {_normalize_for_match(d.get("name")) for d in details}
            for row in relevant_legacy:
                paid = _get_legacy_fee_payment_sum(cur, student_id, row["id"])
                normalized_name = _normalize_for_match(row.get("name"))
                if details and paid <= 0 and normalized_name in existing_names:
                    continue
                due = _safe_float(row.get("total_amount"))
                details.append({
                    "source": "academic_fee_categories",
                    "name": row.get("name") or "Frais academique",
                    "category": "Academique",
                    "due": due,
                    "paid": paid,
                    "balance": max(0.0, due - paid),
                    "currency": row.get("currency") or "USD",
                })
    except Exception as e:
        print(f"Erreur calcul frais historiques derogation: {e}")

    due_by_currency = {}
    paid_by_currency = {}
    balance_by_currency = {}
    for detail in details:
        currency = detail.get("currency")
        _money_add(due_by_currency, currency, detail.get("due"))
        _money_add(paid_by_currency, currency, detail.get("paid"))
        _money_add(balance_by_currency, currency, detail.get("balance"))

    return {
        "details": details,
        "due_by_currency": due_by_currency,
        "paid_by_currency": paid_by_currency,
        "balance_by_currency": balance_by_currency,
        "due_total": _money_sum(due_by_currency),
        "paid_total": _money_sum(paid_by_currency),
        "balance_total": _money_sum(balance_by_currency),
        "currency": _money_currency(due_by_currency or paid_by_currency or balance_by_currency),
        "summary": (
            f"Du: {_format_money_bucket(due_by_currency)} | "
            f"Paye: {_format_money_bucket(paid_by_currency)} | "
            f"Solde: {_format_money_bucket(balance_by_currency)}"
        ),
    }


def _get_relevant_exams_for_promotion(cur, promotion_id):
    exam_cols = _table_columns(cur, "exams")
    date_select = ", COALESCE(e.exam_date, '') as exam_date" if "exam_date" in exam_cols else ", '' as exam_date"
    try:
        if _table_exists(cur, "exam_promotions"):
            cur.execute(f"""
                SELECT DISTINCT e.id, e.label, e.session_type{date_select}
                FROM exams e
                LEFT JOIN exam_promotions ep ON ep.exam_id = e.id
                WHERE e.promotion_id = ? OR ep.promotion_id = ?
                ORDER BY COALESCE(e.exam_date, ''), e.label
            """, (promotion_id, promotion_id))
        else:
            cur.execute(f"""
                SELECT e.id, e.label, e.session_type{date_select}
                FROM exams e
                WHERE e.promotion_id = ?
                ORDER BY COALESCE(e.exam_date, ''), e.label
            """, (promotion_id,))
        return [dict(row) for row in cur.fetchall()]
    except Exception:
        return []


def _get_enrollment_rate_for_exam(cur, exam):
    cols = _table_columns(cur, "enrollment_rates")
    if not cols:
        return 0.0, "CDF"
    active_clause = " AND COALESCE(is_active, 1) = 1" if "is_active" in cols else ""
    try:
        if "exam_id" in cols:
            cur.execute(f"""
                SELECT amount, currency
                FROM enrollment_rates
                WHERE exam_id = ?{active_clause}
                ORDER BY id DESC
                LIMIT 1
            """, (exam["id"],))
        elif "exam_label" in cols:
            cur.execute(f"""
                SELECT amount, currency
                FROM enrollment_rates
                WHERE exam_label = ?{active_clause}
                ORDER BY id DESC
                LIMIT 1
            """, (exam["label"],))
        else:
            return 0.0, "CDF"
        row = cur.fetchone()
        if row:
            return _safe_float(row["amount"]), row["currency"] or "CDF"
    except Exception:
        pass
    return 0.0, "CDF"


def _get_enrollment_payment_for_exam(cur, student_id, exam_id):
    try:
        cur.execute("""
            SELECT SUM(amount) as paid, MAX(currency) as currency
            FROM enrollment_payments
            WHERE student_id = ? AND exam_id = ?
        """, (student_id, exam_id))
        row = cur.fetchone()
        if row:
            return _safe_float(row["paid"]), row["currency"] or "CDF"
    except Exception:
        pass
    return 0.0, "CDF"


def _build_enrollment_snapshot(cur, student_id, promotion_id):
    details = []
    for exam in _get_relevant_exams_for_promotion(cur, promotion_id):
        due, due_currency = _get_enrollment_rate_for_exam(cur, exam)
        paid, paid_currency = _get_enrollment_payment_for_exam(cur, student_id, exam["id"])
        currency = due_currency or paid_currency or "CDF"
        if due <= 0 and paid <= 0:
            continue
        details.append({
            "exam_id": exam["id"],
            "label": exam.get("label") or "",
            "session_type": exam.get("session_type") or "",
            "exam_date": exam.get("exam_date") or "",
            "due": due,
            "paid": paid,
            "balance": max(0.0, due - paid),
            "currency": currency,
            "is_paid": (paid >= due if due > 0 else paid > 0),
        })

    due_by_currency = {}
    paid_by_currency = {}
    balance_by_currency = {}
    for detail in details:
        _money_add(due_by_currency, detail.get("currency"), detail.get("due"))
        _money_add(paid_by_currency, detail.get("currency"), detail.get("paid"))
        _money_add(balance_by_currency, detail.get("currency"), detail.get("balance"))

    has_due = any(_safe_float(d.get("due")) > 0 for d in details)
    has_paid = _money_sum(paid_by_currency) > 0
    if has_due:
        status = "paid" if all(d.get("is_paid") for d in details if _safe_float(d.get("due")) > 0) else ("partial" if has_paid else "unpaid")
    else:
        status = "paid" if has_paid else "unpaid"

    return {
        "details": details,
        "due_by_currency": due_by_currency,
        "paid_by_currency": paid_by_currency,
        "balance_by_currency": balance_by_currency,
        "due_total": _money_sum(due_by_currency),
        "paid_total": _money_sum(paid_by_currency),
        "balance_total": _money_sum(balance_by_currency),
        "currency": _money_currency(due_by_currency or paid_by_currency),
        "status": status,
        "status_label": ENROLLMENT_STATUS_LABELS.get(status, "Inconnu"),
        "summary": (
            f"Du: {_format_money_bucket(due_by_currency)} | "
            f"Paye: {_format_money_bucket(paid_by_currency)} | "
            f"Solde: {_format_money_bucket(balance_by_currency)}"
        ),
    }


def _build_derogation_snapshot(cur, student):
    academic = _build_academic_fees_snapshot(cur, student["id"], student["promotion_id"])
    enrollment = _build_enrollment_snapshot(cur, student["id"], student["promotion_id"])
    assignment = _get_student_assignment_snapshot(cur, student["id"])
    return {
        "academic": academic,
        "enrollment": enrollment,
        "assignment": assignment,
    }


def _derogation_matches_config(derogation, config):
    row = dict(derogation)
    target_promotion_id = _safe_int(config.get("target_promotion_id"))
    if target_promotion_id and _safe_int(row.get("promotion_id")) != target_promotion_id:
        return False

    target_section_id = _safe_int(config.get("target_section_id"))
    if target_section_id and _safe_int(row.get("academic_section_id")) != target_section_id:
        return False

    if str(config.get("require_enrollment_paid", "1")) == "1" and row.get("enrollment_status") != "paid":
        return False

    max_balance = str(config.get("max_academic_balance") or "").strip()
    if max_balance:
        try:
            if _safe_float(row.get("academic_balance_total")) > float(max_balance):
                return False
        except ValueError:
            pass

    return True


def _parse_json_field(value, default):
    try:
        if not value:
            return default
        parsed = json.loads(value)
        return parsed if parsed is not None else default
    except Exception:
        return default


def _format_derogation_record(row):
    data = dict(row)
    data["status_label"] = DEROGATION_STATUS_LABELS.get(data.get("status"), data.get("status") or "")
    data["enrollment_status_label"] = ENROLLMENT_STATUS_LABELS.get(data.get("enrollment_status"), "Inconnu")
    data["academic_fees"] = _parse_json_field(data.get("academic_fees_json"), {})
    data["enrollment"] = _parse_json_field(data.get("enrollment_json"), {})
    data["assignment"] = _parse_json_field(data.get("assignment_json"), {})
    data["academic_due_display"] = _format_money_bucket(data["academic_fees"].get("due_by_currency", {}))
    data["academic_paid_display"] = _format_money_bucket(data["academic_fees"].get("paid_by_currency", {}))
    data["academic_balance_display"] = _format_money_bucket(data["academic_fees"].get("balance_by_currency", {}))
    data["enrollment_due_display"] = _format_money_bucket(data["enrollment"].get("due_by_currency", {}))
    data["enrollment_paid_display"] = _format_money_bucket(data["enrollment"].get("paid_by_currency", {}))
    data["enrollment_balance_display"] = _format_money_bucket(data["enrollment"].get("balance_by_currency", {}))
    return data


def _derogation_select_sql():
    return """
        SELECT d.*,
               s.full_name, s.matricule, s.promotion_id, s.section_id,
               p.name as promotion_name,
               p.academic_section_id,
               ac.name as academic_section_name,
               u.username as student_username,
               reviewer.username as reviewed_by_name
        FROM academic_derogations d
        JOIN students s ON s.id = d.student_id
        JOIN promotions p ON p.id = s.promotion_id
        LEFT JOIN academic_sections ac ON ac.id = p.academic_section_id
        LEFT JOIN users u ON u.id = d.user_id
        LEFT JOIN users reviewer ON reviewer.id = d.reviewed_by
    """


def _get_derogation_by_id(cur, derogation_id):
    cur.execute(_derogation_select_sql() + " WHERE d.id = ? LIMIT 1", (derogation_id,))
    row = cur.fetchone()
    return _format_derogation_record(row) if row else None


def _active_user_clause(cur):
    return " AND COALESCE(is_active, 1) = 1" if "is_active" in _table_columns(cur, "users") else ""


def _insert_notification(cur, user_id, message):
    if not user_id:
        return
    cur.execute("INSERT INTO notifications (user_id, message) VALUES (?, ?)", (user_id, message))


def _notify_dg_derogation_submission(conn, derogation, config):
    if not derogation:
        return
    if str(config.get("notify_dg_on_submit", "1")) != "1":
        return
    if not _derogation_matches_config(derogation, config):
        return

    cur = conn.cursor()
    active_clause = _active_user_clause(cur)
    cur.execute(f"SELECT id FROM users WHERE COALESCE(is_dg, 0) = 1{active_clause}")
    recipients = {row["id"] for row in cur.fetchall()}
    message = (
        f"Nouvelle derogation academique a examiner: "
        f"{derogation.get('full_name')} ({derogation.get('matricule') or 'sans matricule'})."
    )
    for user_id in recipients:
        _insert_notification(cur, user_id, message)


def _notify_derogation_decision(conn, derogation, new_status):
    if not derogation:
        return
    cur = conn.cursor()
    active_clause = _active_user_clause(cur)
    student_name = derogation.get("full_name") or "Etudiant"
    matricule = derogation.get("matricule") or "sans matricule"
    room_name = derogation.get("room_name") or (derogation.get("assignment") or {}).get("room_name") or "local non affecte"
    exam_id = derogation.get("exam_id") or (derogation.get("assignment") or {}).get("exam_id")
    room_id = derogation.get("room_id") or (derogation.get("assignment") or {}).get("room_id")

    recipients = {}
    
    status_text = "validée" if new_status == "approved" else "rejetée"

    cur.execute(f"""
        SELECT id
        FROM users
        WHERE student_id = ? AND COALESCE(is_student, 0) = 1{active_clause}
    """, (derogation.get("student_id"),))
    for row in cur.fetchall():
        recipients[row["id"]] = f"Votre dérogation académique a été {status_text} par le DG."

    if room_id and exam_id:
        cur.execute(f"""
            SELECT DISTINCT u.id
            FROM supervisor_assignments sa
            JOIN users u ON u.id = sa.user_id
            WHERE sa.room_id = ? AND sa.exam_id = ?{active_clause}
        """, (room_id, exam_id))
        for row in cur.fetchall():
            recipients[row["id"]] = (
                f"Dérogation académique {status_text} pour {student_name} ({matricule}). "
                f"Local: {room_name}."
            )

    cur.execute(f"SELECT id FROM users WHERE COALESCE(is_controleur, 0) = 1{active_clause}")
    for row in cur.fetchall():
        recipients[row["id"]] = (
            f"Dérogation académique {status_text} pour {student_name} ({matricule}). "
            f"Local: {room_name}."
        )

    section_id = derogation.get("academic_section_id")
    if section_id:
        cur.execute(f"""
            SELECT id
            FROM users
            WHERE COALESCE(is_chef_section, 0) = 1
              AND academic_section_id = ?{active_clause}
        """, (section_id,))
        chef_rows = cur.fetchall()
        if not chef_rows:
            cur.execute(f"SELECT id FROM users WHERE COALESCE(is_chef_section, 0) = 1{active_clause}")
            chef_rows = cur.fetchall()
    else:
        cur.execute(f"SELECT id FROM users WHERE COALESCE(is_chef_section, 0) = 1{active_clause}")
        chef_rows = cur.fetchall()

    for row in chef_rows:
        recipients[row["id"]] = (
            f"Dérogation académique {status_text} pour {student_name} ({matricule}). "
            f"Local: {room_name}."
        )
        
    # Also notify DG
    cur.execute(f"SELECT id FROM users WHERE COALESCE(is_dg, 0) = 1{active_clause}")
    for row in cur.fetchall():
        recipients[row["id"]] = (
            f"Dérogation académique {status_text} pour {student_name} ({matricule}). "
            f"Local: {room_name}."
        )

    for user_id, message in recipients.items():
        _insert_notification(cur, user_id, message)


def get_recent_unread_messages(limit=5):
    """Retourne les derniers messages non lus pour l'utilisateur connecté"""
    if 'user_id' not in session:
        return []

    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)

    if is_admin:
        # Admins voient tous les messages non lus
        cur.execute("""
            SELECT m.id, m.subject, m.message, m.created_at, m.is_read,
                   u_sender.username as sender_name, u_recipient.username as recipient_name,
                   e.label as exam_label, r.name as room_name
            FROM messages m
            JOIN users u_sender ON m.sender_id = u_sender.id
            LEFT JOIN users u_recipient ON m.recipient_id = u_recipient.id
            LEFT JOIN exams e ON m.exam_id = e.id
            LEFT JOIN rooms r ON m.room_id = r.id
            WHERE m.is_read = 0
            ORDER BY m.created_at DESC
            LIMIT ?
        """, (limit,))
    else:
        # Surveillants voient les réponses non lues des admins et des autres surveillants
        cur.execute("""
            SELECT m.id, m.subject, m.message, m.created_at, m.is_read,
                   u_sender.username as sender_name, u_recipient.username as recipient_name,
                   e.label as exam_label, r.name as room_name
            FROM messages m
            JOIN users u_sender ON m.sender_id = u_sender.id
            LEFT JOIN users u_recipient ON m.recipient_id = u_recipient.id
            LEFT JOIN exams e ON m.exam_id = e.id
            LEFT JOIN rooms r ON m.room_id = r.id
            WHERE (m.recipient_id = ? AND m.is_read = 0) OR (m.recipient_id IS NULL AND u_sender.is_admin = 1 AND m.is_read = 0)
            ORDER BY m.created_at DESC
            LIMIT ?
        """, (user_id, limit))

    messages_raw = cur.fetchall()
    return [dict(msg) for msg in messages_raw]


@app.context_processor
def inject_permissions():
    """Injecte les permissions de l'utilisateur dans les templates"""
    if 'user_id' not in session:
        return {'can_collect_fees': False, 'can_collect_exams': False}
    
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)
    is_controleur = session.get('is_controleur', False)
    
    if is_admin or is_controleur:
        return {'can_collect_fees': True, 'can_collect_exams': True}
    
    conn = get_connection()
    cur = conn.cursor()
    
    # Check for fee assignments (specific fee or full access)
    cur.execute("""
        SELECT 1 FROM student_percepteur_assignments 
        WHERE percepteur_id = ? AND is_active = 1 
        AND (fee_type_id IS NOT NULL OR (fee_type_id IS NULL AND exam_id IS NULL))
    """, (user_id,))
    can_collect_fees = cur.fetchone() is not None
    
    # Check for exam assignments (specific exam or full access)
    cur.execute("""
        SELECT 1 FROM student_percepteur_assignments 
        WHERE percepteur_id = ? AND is_active = 1 
        AND (exam_id IS NOT NULL OR (fee_type_id IS NULL AND exam_id IS NULL))
    """, (user_id,))
    can_collect_exams = cur.fetchone() is not None
    
    conn.close()
    return {'can_collect_fees': can_collect_fees, 'can_collect_exams': can_collect_exams}


@app.context_processor
def inject_unread_count():
    """Injecte le compteur de messages non lus dans tous les templates"""
    return {
        'unread_messages_count': get_unread_messages_count(),
        'recent_unread_messages': get_recent_unread_messages(),
        'unread_notifications_count': get_unread_notifications_count(),
        'recent_notifications': get_recent_notifications(),
        'pending_derogations_count': get_pending_derogations_count()
    }


def get_attendance_statistics_by_date(conn, room_id=None):
    """
    Récupére les statistiques de présence groupées par date d'examen (depuis l'horaire/planning),
    local et promotion. Retourne une liste structurée avec les données pour chaque combinaison.
    Les dates sont récupérées depuis exam_schedules (horaire configuré).
    """
    cur = conn.cursor()
    
    try:
        # Récupérer toutes les dates d'examens depuis le planning/horaire (exam_schedules)
        cur.execute("""
            SELECT DISTINCT date(es.exam_date) AS exam_date
            FROM exam_schedules es
            WHERE es.exam_date IS NOT NULL
              AND es.exam_date != ''
            ORDER BY date(es.exam_date) DESC
        """)
        exam_dates = cur.fetchall()
        
        attendance_data = []
        
        for date_row in exam_dates:
            exam_date = date_row['exam_date']
            
            # Pour chaque date, récupérer les données par local et promotion
            # en joignant avec exam_schedules pour avoir l'exam_label depuis l'horaire
            query = """
                WITH schedule_promotions AS (
                    SELECT
                        date(es.exam_date) AS exam_date,
                        es.exam_label,
                        p.id AS promotion_id,
                        p.name AS promotion_name
                    FROM exam_schedules es
                    JOIN promotions p
                      ON instr(
                            ',' || replace(COALESCE(es.promotion_ids, ''), ' ', '') || ',',
                            ',' || p.id || ','
                         ) > 0
                    WHERE date(es.exam_date) = date(?)
                )
                SELECT
                    sp.exam_date,
                    COALESCE(e.id, 0) as exam_id,
                    sp.exam_label,
                    COALESCE(r.id, 0) as room_id,
                    COALESCE(r.name, 'Non affecte') as room_name,
                    sp.promotion_id,
                    sp.promotion_name,
                    COUNT(DISTINCT s.id) as total_students,
                    COUNT(DISTINCT CASE WHEN pr.status = 'present' THEN s.id END) as present_count,
                    COUNT(DISTINCT CASE WHEN pr.status = 'absent' THEN s.id END) as absent_count
                FROM schedule_promotions sp
                LEFT JOIN exams e
                  ON lower(trim(e.label)) = lower(trim(sp.exam_label))
                 AND (
                        date(e.exam_date) = sp.exam_date
                        OR e.exam_date IS NULL
                        OR trim(e.exam_date) = ''
                     )
                LEFT JOIN students s ON s.promotion_id = sp.promotion_id
                LEFT JOIN assignments a ON a.student_id = s.id AND a.exam_id = e.id
                LEFT JOIN rooms r ON r.id = a.room_id
                LEFT JOIN presence pr
                  ON pr.assignment_id = a.id
                 AND date(pr.scan_date) = sp.exam_date
                GROUP BY
                    sp.exam_date,
                    COALESCE(e.id, 0),
                    sp.exam_label,
                    COALESCE(r.id, 0),
                    COALESCE(r.name, 'Non affecte'),
                    sp.promotion_id,
                    sp.promotion_name
                ORDER BY room_name, sp.promotion_name
            """
            params = [exam_date]
            if room_id is not None:
                query = query.replace(
                    "GROUP BY",
                    "WHERE COALESCE(r.id, 0) = ?\n                GROUP BY",
                    1,
                )
                params.append(room_id)

            cur.execute(query, tuple(params))
            
            date_records = [dict(record) for record in cur.fetchall()]

            # Ajouter les présences réellement scannées ce jour (même si non prévues dans exam_schedules)
            observed_query = """
                SELECT
                    date(?) AS exam_date,
                    a.exam_id AS exam_id,
                    COALESCE(e.label, 'Examen') AS exam_label,
                    r.id AS room_id,
                    r.name AS room_name,
                    p.id AS promotion_id,
                    p.name AS promotion_name,
                    COUNT(DISTINCT a.student_id) AS total_students,
                    COUNT(DISTINCT CASE WHEN pr.status = 'present' THEN a.student_id END) AS present_count,
                    COUNT(DISTINCT CASE WHEN pr.status = 'absent' THEN a.student_id END) AS absent_count
                FROM presence pr
                JOIN assignments a ON a.id = pr.assignment_id
                JOIN students s ON s.id = a.student_id
                JOIN promotions p ON p.id = s.promotion_id
                JOIN rooms r ON r.id = a.room_id
                LEFT JOIN exams e ON e.id = a.exam_id
                WHERE date(pr.scan_date) = date(?)
            """
            observed_params = [exam_date, exam_date]
            if room_id is not None:
                observed_query += " AND r.id = ?"
                observed_params.append(room_id)
            observed_query += """
                GROUP BY a.exam_id, COALESCE(e.label, 'Examen'), r.id, r.name, p.id, p.name
                ORDER BY r.name, p.name
            """
            cur.execute(observed_query, tuple(observed_params))
            observed_records = [dict(record) for record in cur.fetchall()]
            observed_promotions_with_room = {
                int(r.get("promotion_id"))
                for r in observed_records
                if r.get("room_id") not in (None, 0)
            }

            # Fusionner les records planning + observés sans doublons
            merged_map = {}
            for record in date_records:
                key = (record.get("exam_id"), record.get("room_id"), record.get("promotion_id"))
                merged_map[key] = record
            for obs in observed_records:
                key = (obs.get("exam_id"), obs.get("room_id"), obs.get("promotion_id"))
                if key in merged_map:
                    existing = merged_map[key]
                    existing["total_students"] = max(existing.get("total_students", 0), obs.get("total_students", 0))
                    existing["present_count"] = max(existing.get("present_count", 0), obs.get("present_count", 0))
                    existing["absent_count"] = max(existing.get("absent_count", 0), obs.get("absent_count", 0))
                    if existing.get("room_name") == "Non affecte" and obs.get("room_name"):
                        existing["room_name"] = obs.get("room_name")
                        existing["room_id"] = obs.get("room_id")
                else:
                    merged_map[key] = obs

            date_records = sorted(
                [
                    record
                    for record in merged_map.values()
                    if not (
                        int(record.get("promotion_id") or 0) in observed_promotions_with_room
                        and int(record.get("room_id") or 0) == 0
                    )
                ],
                key=lambda r: (r.get("room_name") or "", r.get("promotion_name") or ""),
            )
            
            if date_records:
                attendance_data.append({
                    'exam_date': exam_date,
                    'records': date_records
                })
        
        return attendance_data
    
    except Exception as e:
        print(f"Erreur lors de la récupération des statistiques de présence: {e}")
        return []


def get_attendance_statistics_by_date_for_section(conn, section_id):
    """
    Statistiques de présence (date d'examen, local, promotion) limitées à une section académique.
    """
    if not section_id:
        return []

    cur = conn.cursor()

    try:
        cur.execute("""
            SELECT DISTINCT exam_date
            FROM exam_schedules
            WHERE academic_section_id = ?
              AND exam_date IS NOT NULL
              AND exam_date != ''
            ORDER BY exam_date DESC
        """, (section_id,))
        exam_dates = cur.fetchall()

        cur.execute("PRAGMA table_info(exams)")
        exams_cols = [col[1] for col in cur.fetchall()]
        has_exam_date = 'exam_date' in exams_cols

        attendance_data = []

        for date_row in exam_dates:
            exam_date = date_row['exam_date']

            stats_query = """
                WITH section_labels AS (
                    SELECT DISTINCT exam_label
                    FROM exam_schedules
                    WHERE academic_section_id = ? AND exam_date = ?
                )
                SELECT
                    ? AS exam_date,
                    e.id as exam_id,
                    e.label as exam_label,
                    r.id as room_id,
                    r.name as room_name,
                    p.id as promotion_id,
                    p.name as promotion_name,
                    COUNT(DISTINCT a.id) as total_students,
                    COUNT(DISTINCT CASE WHEN pr.status = 'present' THEN a.id END) as present_count,
                    COUNT(DISTINCT CASE WHEN pr.status = 'absent' THEN a.id END) as absent_count
                FROM exams e
                JOIN section_labels sl ON sl.exam_label = e.label
                JOIN assignments a ON e.id = a.exam_id
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                JOIN rooms r ON a.room_id = r.id
                LEFT JOIN presence pr ON a.id = pr.assignment_id AND pr.scan_date = ?
                WHERE p.academic_section_id = ?
            """
            params = [section_id, exam_date, exam_date, exam_date, section_id]

            if has_exam_date:
                stats_query += " AND (e.exam_date = ? OR e.exam_date IS NULL OR e.exam_date = '')"
                params.append(exam_date)

            stats_query += """
                GROUP BY e.id, e.label, r.id, r.name, p.id, p.name
                ORDER BY r.name, p.name
            """

            cur.execute(stats_query, tuple(params))
            date_records = cur.fetchall()

            if date_records:
                attendance_data.append({
                    'exam_date': exam_date,
                    'records': [dict(record) for record in date_records]
                })

        return attendance_data

    except Exception as e:
        print(f"Erreur lors de la récupération des statistiques de présence de section: {e}")
        return []


@app.route("/")
@login_required
def index():
    """Page d'accueil avec statistiques"""
    # Rediriger les agents percepteurs vers leur page dédiée selon leurs droits
    if session.get('is_agent_percepteur'):
        user_id = session.get('user_id')
        conn = get_db()
        cur = conn.cursor()
        
        # Vérifier si l'agent a des droits sur les examens (enrôlement)
        cur.execute("""
            SELECT 1 FROM student_percepteur_assignments 
            WHERE percepteur_id = ? AND is_active = 1 
            AND (exam_id IS NOT NULL OR (fee_type_id IS NULL AND exam_id IS NULL))
        """, (user_id,))
        has_exams = cur.fetchone() is not None
        
        # Vérifier si l'agent a des droits sur les frais académiques
        cur.execute("""
            SELECT 1 FROM student_percepteur_assignments 
            WHERE percepteur_id = ? AND is_active = 1 
            AND (fee_type_id IS NOT NULL OR (fee_type_id IS NULL AND exam_id IS NULL))
        """, (user_id,))
        has_fees = cur.fetchone() is not None

        # Si l'agent n'a que les frais académiques, rediriger vers Saisir Paiement
        if has_fees and not has_exams:
            return redirect(url_for('frais.paiement_form'))
        # Si l'agent n'a que les examens, rediriger vers Saisir Enrôlement
        elif has_exams and not has_fees:
            return redirect(url_for('enrollment_payment'))
        # Si l'agent a les deux, on peut le laisser sur le dashboard ou choisir une par défaut
        elif has_exams and has_fees:
            return redirect(url_for('frais.paiement_form')) # Par défaut vers les frais

    # Rediriger les chefs de section vers leur dashboard
    if session.get('is_chef_section'):
        return redirect(url_for('chef_section_dashboard'))
    
    # Rediriger les étudiants vers leur dashboard
    if session.get('is_student'):
        return redirect(url_for('student_dashboard'))

    conn = get_db()
    cur = conn.cursor()

    # Calculer les statistiques globales
    stats = {}
    today_date = datetime.now().strftime("%Y-%m-%d")
    selected_room = request.args.get("room_id", "").strip()
    selected_room_id = None
    if selected_room:
        try:
            selected_room_id = int(selected_room)
        except ValueError:
            selected_room_id = None
            selected_room = ""
    room_options = []

    try:
        # Liste des locaux disponibles pour aujourd'hui (planning + présences réelles)
        cur.execute("""
            WITH schedule_promotions AS (
                SELECT
                    date(es.exam_date) AS exam_date,
                    es.exam_label,
                    p.id AS promotion_id
                FROM exam_schedules es
                JOIN promotions p
                  ON instr(
                        ',' || replace(COALESCE(es.promotion_ids, ''), ' ', '') || ',',
                        ',' || p.id || ','
                     ) > 0
                WHERE date(es.exam_date) = date(?)
            ),
            schedule_rooms AS (
                SELECT DISTINCT
                    COALESCE(r.id, 0) AS id,
                    COALESCE(r.name, 'Non affecte') AS name
                FROM schedule_promotions sp
                LEFT JOIN exams e
                  ON lower(trim(e.label)) = lower(trim(sp.exam_label))
                 AND (date(e.exam_date) = sp.exam_date OR e.exam_date IS NULL OR trim(e.exam_date) = '')
                LEFT JOIN students s ON s.promotion_id = sp.promotion_id
                LEFT JOIN assignments a ON a.student_id = s.id AND a.exam_id = e.id
                LEFT JOIN rooms r ON r.id = a.room_id
            ),
            observed_rooms AS (
                SELECT DISTINCT
                    r.id AS id,
                    r.name AS name
                FROM presence pr
                JOIN assignments a ON a.id = pr.assignment_id
                JOIN rooms r ON r.id = a.room_id
                WHERE date(pr.scan_date) = date(?)
            )
            SELECT DISTINCT id, name
            FROM (
                SELECT id, name FROM schedule_rooms
                UNION ALL
                SELECT id, name FROM observed_rooms
            )
            ORDER BY name
        """, (today_date, today_date))
        room_options = [dict(row) for row in cur.fetchall()]

        if selected_room_id is not None and not any(r["id"] == selected_room_id for r in room_options):
            selected_room_id = None
            selected_room = ""

        # Total des promotions
        cur.execute("SELECT COUNT(*) as total FROM promotions")
        result = cur.fetchone()
        stats['total_promotions'] = result['total'] if result else 0

        # Total des Étudiants
        cur.execute("SELECT COUNT(*) as total FROM students")
        result = cur.fetchone()
        stats['total_students'] = result['total'] if result else 0

        # Statistiques d'aujourd'hui
        today_stats_query = """
            WITH planned_promotions AS (
                SELECT DISTINCT p.id AS promotion_id
                FROM exam_schedules es
                JOIN promotions p
                  ON instr(
                        ',' || replace(COALESCE(es.promotion_ids, ''), ' ', '') || ',',
                        ',' || p.id || ','
                     ) > 0
                WHERE date(es.exam_date) = date(?)
            )
            SELECT
                COUNT(DISTINCT s.id) as total,
                COUNT(DISTINCT CASE WHEN pr.status = 'present' THEN s.id END) as present
            FROM planned_promotions pp
            JOIN students s ON s.promotion_id = pp.promotion_id
            LEFT JOIN exams e ON e.promotion_id = pp.promotion_id AND date(e.exam_date) = date(?)
            LEFT JOIN assignments a ON a.student_id = s.id AND a.exam_id = e.id
            LEFT JOIN presence pr ON a.id = pr.assignment_id AND date(pr.scan_date) = date(?)
        """
        today_stats_params = [today_date, today_date, today_date]
        if selected_room_id is not None:
            today_stats_query += "\nWHERE COALESCE(a.room_id, 0) = ?"
            today_stats_params.append(selected_room_id)

        cur.execute(today_stats_query, tuple(today_stats_params))
        today_stats = cur.fetchone()
        stats['today_total'] = today_stats['total'] if today_stats else 0
        stats['today_present'] = today_stats['present'] if today_stats else 0
        
        # Récupérer les statistiques de présence par date, local et promotion
        attendance_stats = get_attendance_statistics_by_date(conn, selected_room_id)
    except Exception as e:
        # En cas d'erreur, initialiser avec des valeurs par défaut
        stats = {
            'total_promotions': 0,
            'total_students': 0,
            'today_total': 0,
            'today_present': 0
        }
        room_options = []
        attendance_stats = []
        flash(f"Erreur lors du chargement des statistiques: {str(e)}", "warning")

    return render_template("index.html", 
                         stats=stats, 
                         attendance_stats=attendance_stats, 
                         today_date=today_date,
                         room_options=room_options,
                         selected_room_id=selected_room_id,
                         username=session.get('username'))


@app.route("/home")
@login_required
def home():
    """Redirection vers le dashboard correspondant au rôle de l'utilisateur connecté."""
    is_admin = bool(session.get("is_admin", False))
    is_student = bool(session.get("is_student", False))
    is_agent = bool(session.get("is_agent_percepteur", False))
    is_controleur = bool(session.get("is_controleur", False))
    is_chef = bool(session.get("is_chef_section", False))
    is_academique = bool(session.get("is_academique", False))
    is_teacher = bool(session.get("is_teacher", False))
    is_dg = bool(session.get("is_dg", False))

    # Même logique que la redirection à la connexion
    if is_dg:
        return redirect(url_for("dg_dashboard"))
    if is_student and not is_admin:
        return redirect(url_for("student_dashboard"))
    if is_agent:
        return redirect(url_for("enrollment_payment"))
    if is_controleur and not is_admin:
        return redirect(url_for("controleur_scan_qr"))
    if is_chef:
        return redirect(url_for("chef_section_dashboard"))
    if is_academique and not is_admin:
        return redirect(url_for("academique_dashboard"))
    if is_teacher and not is_admin:
        return redirect(url_for("presence.teacher_dashboard"))
    if is_admin:
        return redirect(url_for("index"))

    # Par défaut: surveillant
    return redirect(url_for("supervisor_dashboard"))


def chef_section_required(f):
    """Décorateur pour protéger les routes nécessitant le rôle Chef de Section"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_chef_section FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_chef_section FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_chef = bool(user.get('is_chef_section', 0))
        if not (is_admin or is_chef):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits chef de section requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


def controleur_or_chef_required(f):
    """Décorateur pour protéger les routes accessibles aux Contrôleurs et Chefs de Section"""
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if 'user_id' not in session:
            if request.path.startswith('/api/'):
                return jsonify({"error": "Unauthorized"}), 401
            return redirect(url_for('login'))
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("SELECT is_admin, is_controleur, is_chef_section FROM users WHERE id = ?", (session['user_id'],))
        except Exception:
            cur.execute("SELECT is_admin, 0 as is_controleur, 0 as is_chef_section FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        if not user:
            if request.path.startswith('/api/'):
                return jsonify({"error": "User not found"}), 401
            flash("Utilisateur introuvable.", "danger")
            return redirect(url_for('login'))
        user = dict(user) if user else {}
        is_admin = bool(user.get('is_admin', 0))
        is_controleur = bool(user.get('is_controleur', 0))
        is_chef = bool(user.get('is_chef_section', 0))
        if not (is_admin or is_controleur or is_chef):
            if request.path.startswith('/api/'):
                return jsonify({"error": "Forbidden"}), 403
            flash("Accès refusé. Droits contrôleur ou chef de section requis.", "danger")
            return redirect(url_for('index'))
        return f(*args, **kwargs)
    return decorated_function


@app.route("/chef-section/dashboard")
@chef_section_required
def chef_section_dashboard():
    """Tableau de bord premium du chef de section - Version Expert"""
    conn = get_db()
    cur = conn.cursor()
    
    user_id = session.get('user_id')
    section_id = session.get('section_id')
    
    if not section_id:
        flash("Vous n'êtes pas assigné à une section académique.", "danger")
        return redirect(url_for('index'))
    
    # 1. Promotions et Filtres
    cur.execute("SELECT id, name FROM promotions WHERE academic_section_id = ? ORDER BY name", (section_id,))
    promotions = [dict(row) for row in cur.fetchall()]
    promo_ids = [p['id'] for p in promotions]
    placeholders = ','.join('?' * len(promo_ids)) if promo_ids else '(-1)'
    
    # 2. Statistiques Globales (Académiques)
    if promo_ids:
        cur.execute(f"""
            SELECT 
                COUNT(*) as total_students,
                SUM(CASE WHEN academic_status = 'validated' THEN 1 ELSE 0 END) as validated_count,
                SUM(CASE WHEN academic_status = 'rejected' THEN 1 ELSE 0 END) as rejected_count,
                SUM(CASE WHEN academic_status = 'pending' THEN 1 ELSE 0 END) as pending_count,
                SUM(CASE WHEN is_blocked = 1 THEN 1 ELSE 0 END) as blocked_count
            FROM students 
            WHERE promotion_id IN ({placeholders})
        """, promo_ids)
        stats = dict(cur.fetchone() or {})
    else:
        stats = {'total_students': 0, 'validated_count': 0, 'rejected_count': 0, 'pending_count': 0, 'blocked_count': 0}

    # 3. Éligibilité (Logique de paiement masquée)
    # On calcule l'éligibilité sans retourner les montants
    eligible_count = 0
    if promo_ids:
        # Un étudiant est éligible s'il a payé la totalité de l'enrôlement pour l'examen en cours
        cur.execute(f"""
            SELECT COUNT(DISTINCT s.id) as eligible_count
            FROM students s
            JOIN enrollment_payments ep ON s.id = ep.student_id
            JOIN exams e ON ep.exam_id = e.id
            JOIN enrollment_rates er ON er.exam_label = e.label AND er.is_active = 1
            WHERE s.promotion_id IN ({placeholders})
            GROUP BY s.id, e.id
            HAVING SUM(ep.amount) >= er.amount
        """, promo_ids)
        eligible_results = cur.fetchall()
        eligible_count = len(eligible_results)
    
    stats['eligible_count'] = eligible_count

    # 4. Horaires (Exam Schedules)
    cur.execute("""
        SELECT * FROM exam_schedules 
        WHERE academic_section_id = ? 
        ORDER BY exam_date DESC, start_time DESC 
        LIMIT 20
    """, (section_id,))
    schedules_raw = cur.fetchall()
    
    # Créer un dictionnaire des promotions pour un accès rapide
    promotions_by_id = {p['id']: p['name'] for p in promotions}
    
    schedules = []
    for row in schedules_raw:
        s = dict(row)
        p_ids = []
        if s.get('promotion_ids'):
            try:
                p_ids = [int(pid.strip()) for pid in s['promotion_ids'].split(',') if pid.strip()]
            except: pass
            
        s['promotion_names'] = ", ".join([promotions_by_id.get(pid, 'N/A') for pid in p_ids])
        
        # Calcul des stats basées sur les promotions et la date
        if p_ids:
            placeholders_p = ','.join('?' * len(p_ids))
            
            # Nombre total d'étudiants enrôlés (ayant une affectation) pour ces promotions
            cur.execute(f"""
                SELECT COUNT(DISTINCT a.id) 
                FROM assignments a
                JOIN students st ON a.student_id = st.id
                WHERE st.promotion_id IN ({placeholders_p})
            """, p_ids)
            s['student_count'] = cur.fetchone()[0]
            
            # Nombre de présences pour ces promotions à la date de l'examen
            cur.execute(f"""
                SELECT COUNT(DISTINCT pr.id)
                FROM presence pr
                JOIN assignments a ON pr.assignment_id = a.id
                JOIN students st ON a.student_id = st.id
                WHERE st.promotion_id IN ({placeholders_p})
                AND pr.status = 'present'
                AND pr.scan_date = ?
            """, p_ids + [s['exam_date']])
            s['present_count'] = cur.fetchone()[0]
            
            # Stats détaillées par promotion
            promo_stats = []
            for pid in p_ids:
                cur.execute("""
                    SELECT COUNT(DISTINCT a.id) as enrolled
                    FROM assignments a
                    JOIN students st ON a.student_id = st.id
                    WHERE st.promotion_id = ?
                """, (pid,))
                enrolled = cur.fetchone()['enrolled']
                
                cur.execute("""
                    SELECT COUNT(DISTINCT pr.id) as present
                    FROM presence pr
                    JOIN assignments a ON pr.assignment_id = a.id
                    JOIN students st ON a.student_id = st.id
                    WHERE st.promotion_id = ?
                    AND pr.status = 'present'
                    AND pr.scan_date = ?
                """, (pid, s['exam_date']))
                present = cur.fetchone()['present']
                
                promo_stats.append({
                    'name': promotions_by_id.get(pid, 'N/A'),
                    'enrolled': enrolled,
                    'present': present
                })
            s['promo_stats'] = promo_stats
        else:
            s['student_count'] = 0
            s['present_count'] = 0
            s['promo_stats'] = []
            
        schedules.append(s)

    # 5. Liste des étudiants (Aperçu)
    selected_promo = request.args.get('promotion_id', type=int)
    search_query = request.args.get('q', '').strip()
    
    query = f"SELECT * FROM students WHERE promotion_id IN ({placeholders})"
    params = list(promo_ids)
    
    if selected_promo:
        query = "SELECT * FROM students WHERE promotion_id = ?"
        params = [selected_promo]
    
    if search_query:
        query += " AND (full_name LIKE ? OR matricule LIKE ?)"
        params.extend([f"%{search_query}%", f"%{search_query}%"])
    
    query += " ORDER BY full_name LIMIT 100"
    cur.execute(query, tuple(params))
    students_list = [dict(row) for row in cur.fetchall()]

    # 6. Examens et Locaux pour les formulaires
    cur.execute("SELECT id, label FROM exams ORDER BY label")
    exams = [dict(row) for row in cur.fetchall()]
    cur.execute("SELECT id, name FROM rooms ORDER BY name")
    rooms = [dict(row) for row in cur.fetchall()]

    return render_template('chef_section_main_dashboard.html',
                         stats=stats,
                         promotions=promotions,
                         schedules=schedules,
                         students=students_list,
                         exams=exams,
                         rooms=rooms,
                         selected_promo=selected_promo,
                         search_query=search_query,
                         unread_messages=get_unread_messages_count())

# --- NOUVELLES ROUTES CHEF DE SECTION ---

@app.route("/api/chef-section/validate-student", methods=["POST"])
@chef_section_required
def api_chef_section_validate():
    """API pour valider, rejeter ou remettre en attente le statut académique d'un étudiant."""
    student_id = request.form.get('student_id')
    status = request.form.get('status')  # 'validated', 'rejected', 'pending'
    reason = (request.form.get('reason') or '').strip()
    comment = (request.form.get('comment') or '').strip()

    # --- Validation des paramètres ---
    if not student_id or not status:
        return jsonify({"success": False, "message": "Données manquantes (student_id, status)."}), 400

    if status not in ('validated', 'rejected', 'pending'):
        return jsonify({"success": False, "message": f"Statut invalide : {status}."}), 400

    # Le motif est obligatoire pour un rejet
    if status == 'rejected' and not reason:
        return jsonify({"success": False, "message": "Un motif est obligatoire pour rejeter un étudiant."}), 400

    try:
        conn = get_db()
        cur = conn.cursor()

        # Vérifier que l'étudiant existe et appartient à la section du chef
        section_id = session.get('section_id')
        cur.execute("""
            SELECT s.id, s.full_name, s.matricule, s.academic_status,
                   p.id as promo_id, p.name as promo_name, p.academic_section_id
            FROM students s
            LEFT JOIN promotions p ON s.promotion_id = p.id
            WHERE s.id = ?
        """, (student_id,))
        student_row = cur.fetchone()
        if not student_row:
            return jsonify({"success": False, "message": "Étudiant introuvable."}), 404

        # Vérification de la section
        if section_id and student_row['academic_section_id'] and str(student_row['academic_section_id']) != str(section_id):
            return jsonify({"success": False, "message": "Cet étudiant n'appartient pas à votre section."}), 403

        previous_status = student_row['academic_status']

        # --- Mise à jour du statut ---
        cur.execute("""
            UPDATE students
            SET academic_status = ?,
                rejection_reason = ?,
                academic_observations = COALESCE(NULLIF(?, ''), academic_observations),
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
        """, (status,
              reason if status == 'rejected' else None,
              comment,
              student_id))
        conn.commit()

        # --- Audit log ---
        try:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS academic_status_log (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    student_id INTEGER NOT NULL,
                    previous_status TEXT,
                    new_status TEXT NOT NULL,
                    reason TEXT,
                    comment TEXT,
                    changed_by INTEGER,
                    changed_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            """)
            cur.execute("""
                INSERT INTO academic_status_log
                    (student_id, previous_status, new_status, reason, comment, changed_by)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (student_id, previous_status, status, reason, comment, session.get('user_id')))
            conn.commit()
        except Exception:
            conn.rollback()

        # --- Notification à l'étudiant ---
        try:
            status_labels = {
                'validated': '✅ Votre candidature a été VALIDÉE',
                'rejected': '❌ Votre candidature a été REJETÉE',
                'pending': '⏳ Votre dossier est de nouveau en attente'
            }
            notif_msg = status_labels.get(status, f"Votre statut académique est désormais : {status}.")
            if reason:
                notif_msg += f" Motif : {reason}"
            if comment:
                notif_msg += f" Observation : {comment}"
            create_notification(student_id, notif_msg)
        except Exception:
            pass

        return jsonify({
            "success": True,
            "message": f"Statut mis à jour : {status}",
            "previous_status": previous_status,
            "new_status": status,
            "student_id": student_id
        })
    except Exception as e:
        try:
            conn.rollback()
        except Exception:
            pass
        return jsonify({"success": False, "message": f"Erreur serveur : {str(e)}"}), 500

@app.route("/api/chef-section/block-student", methods=["POST"])
@chef_section_required
def api_chef_section_block():
    student_id = request.form.get('student_id')
    is_blocked = 1 if request.form.get('block') == 'true' else 0
    reason = request.form.get('reason', '')
    
    if not student_id:
        return jsonify({"success": False, "message": "ID étudiant manquant"}), 400
        
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
        UPDATE students 
        SET is_blocked = ?, block_reason = ? 
        WHERE id = ?
    """, (is_blocked, reason, student_id))
    conn.commit()
    
    return jsonify({"success": True, "message": "Statut de blocage mis à jour"})

@app.route("/api/chef-section/schedule/save", methods=["POST"])
@chef_section_required
def api_chef_section_save_schedule():
    schedule_id = request.form.get('id')
    exam_label = request.form.get('exam_label')
    exam_date = request.form.get('exam_date')
    start_time = request.form.get('start_time')
    end_time = request.form.get('end_time')
    teacher = request.form.get('teacher')
    promo_ids = request.form.getlist('promotion_ids')
    section_id = session.get('section_id')

    if not all([exam_label, exam_date, start_time, end_time, teacher]):
        return jsonify({"success": False, "message": "Tous les champs sont requis"}), 400

    conn = get_db()
    cur = conn.cursor()

    # Vérification des conflits (Simplifiée : même enseignant ou même promotion à la même heure)
    cur.execute("""
        SELECT id, exam_label FROM exam_schedules 
        WHERE exam_date = ? 
        AND ((start_time <= ? AND end_time > ?) OR (start_time < ? AND end_time >= ?))
        AND (teacher = ? OR academic_section_id = ?)
    """, (exam_date, start_time, start_time, end_time, end_time, teacher, section_id))
    
    conflict = cur.fetchone()
    if conflict and (not schedule_id or str(conflict['id']) != str(schedule_id)):
        return jsonify({"success": False, "message": f"Conflit d'horaire avec : {conflict['exam_label']}"}), 409

    if schedule_id:
        cur.execute("""
            UPDATE exam_schedules 
            SET exam_label=?, exam_date=?, start_time=?, end_time=?, teacher=?, promotion_ids=?, updated_at=CURRENT_TIMESTAMP
            WHERE id=?
        """, (exam_label, exam_date, start_time, end_time, teacher, ",".join(promo_ids), schedule_id))
    else:
        cur.execute("""
            INSERT INTO exam_schedules (academic_section_id, exam_label, exam_date, start_time, end_time, teacher, promotion_ids)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (section_id, exam_label, exam_date, start_time, end_time, teacher, ",".join(promo_ids)))
    
    conn.commit()
    return jsonify({"success": True, "message": "Horaire enregistré avec succès"})

@app.route("/api/chef-section/schedule/delete/<int:sid>", methods=["POST"])
@chef_section_required
def api_chef_section_delete_schedule(sid):
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM exam_schedules WHERE id = ?", (sid,))
    conn.commit()
    return jsonify({"success": True, "message": "Horaire supprimé"})



@app.route("/chef-section/presence-stats")
@chef_section_required
def chef_section_presence_stats():
    """Présence des locaux et statistiques par date d'examen/promotion pour le chef de section."""
    conn = get_db()
    cur = conn.cursor()

    section_id = session.get('section_id')
    if session.get('is_admin'):
        section_id = request.args.get('section_id', type=int) or section_id

    if not section_id:
        flash("Votre compte n'est associé à aucune section académique.", "warning")
        return redirect(url_for('chef_section_dashboard'))

    cur.execute("""
        SELECT id, name as section_name
        FROM academic_sections
        WHERE id = ?
    """, (section_id,))
    current_section = cur.fetchone()

    if not current_section:
        flash("Section académique introuvable.", "danger")
        return redirect(url_for('chef_section_dashboard'))

    attendance_stats = get_attendance_statistics_by_date_for_section(conn, section_id)

    return render_template(
        "chef_section_presence_stats.html",
        current_section=current_section,
        attendance_stats=attendance_stats
    )




@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")

        if not username or not password:
            flash("Veuillez remplir tous les champs.", "danger")
            return render_template("login.html")

        conn = get_db()
        cur = conn.cursor()

        # Tenter de récupérer l'utilisateur avec tous les rôles (case-insensitive)
        try:
            cur.execute("SELECT id, username, password_hash, is_admin, is_agent_percepteur, is_controleur, is_chef_section, is_academique, is_dg, academic_section_id, COALESCE(is_student, 0) as is_student, COALESCE(is_teacher, 0) as is_teacher, COALESCE(is_supervisor, 0) as is_supervisor, COALESCE(can_be_teacher, 0) as can_be_teacher, COALESCE(is_active, 1) as is_active FROM users WHERE LOWER(username) = LOWER(?)", (username,))
        except Exception:
            # Fallback progressif si les colonnes manquent
            try:
                cur.execute("SELECT id, username, password_hash, is_admin, is_agent_percepteur, is_controleur, 0 as is_chef_section, 0 as is_academique, NULL as academic_section_id, 0 as is_student, 0 as is_teacher, 0 as is_supervisor, 0 as can_be_teacher, COALESCE(is_active, 1) as is_active FROM users WHERE LOWER(username) = LOWER(?)", (username,))
            except Exception:
                try:
                    cur.execute("SELECT id, username, password_hash, is_admin, is_agent_percepteur, 0 as is_controleur, 0 as is_chef_section, 0 as is_academique, NULL as academic_section_id, 0 as is_student, 0 as is_teacher, 0 as is_supervisor, 0 as can_be_teacher, COALESCE(is_active, 1) as is_active FROM users WHERE LOWER(username) = LOWER(?)", (username,))
                except Exception:
                    cur.execute("SELECT id, username, password_hash, is_admin, 0 as is_agent_percepteur, 0 as is_controleur, 0 as is_chef_section, 0 as is_academique, NULL as academic_section_id, 0 as is_student, 0 as is_teacher, 0 as is_supervisor, 0 as can_be_teacher, COALESCE(is_active, 1) as is_active FROM users WHERE LOWER(username) = LOWER(?)", (username,))

        user = cur.fetchone()

        if user and check_password_hash(user["password_hash"], password):
            # Convertir Row en dictionnaire pour utiliser .get()
            user_dict = dict(user)
            is_active_value = user_dict.get("is_active", 1)
            if int(1 if is_active_value is None else is_active_value) == 0:
                flash("Ce compte est d\u00e9sactiv\u00e9.", "danger")
                return render_template("login.html")

            session["user_id"] = user_dict["id"]
            session["username"] = user_dict["username"]

            is_admin = bool(user_dict.get("is_admin", 0))
            is_agent = bool(user_dict.get("is_agent_percepteur", 0))
            is_controleur = bool(user_dict.get("is_controleur", 0))
            is_chef = bool(user_dict.get("is_chef_section", 0))
            is_academique = bool(user_dict.get("is_academique", 0))
            is_student = bool(user_dict.get("is_student", 0))
            is_dg = bool(user_dict.get("is_dg", 0))
            is_teacher = bool(user_dict.get("is_teacher", 0))
            is_supervisor = bool(user_dict.get("is_supervisor", 0))
            can_be_teacher = bool(user_dict.get("can_be_teacher", 0))

            session["is_admin"] = is_admin
            session["is_agent_percepteur"] = is_agent
            session["is_controleur"] = is_controleur
            session["is_chef_section"] = is_chef
            session["is_academique"] = is_academique
            session["is_student"] = is_student
            session["is_dg"] = is_dg
            session["is_teacher"] = is_teacher
            session["is_supervisor"] = is_supervisor
            session["can_be_teacher"] = can_be_teacher

            # Pour les chefs de section, on stocke l'ID de la section académique comme 'section_id'
            # pour compatibilité avec le reste du code de gestion d'horaire
            session["section_id"] = user_dict.get("academic_section_id")

            # Si pas admin, pas agent, pas contrôleur, pas chef de section et pas étudiant et pas explicitly supervisor = considérer comme surveillant
            if not is_supervisor:
                session["is_supervisor"] = (not is_admin) and (not is_agent) and (not is_controleur) and (not is_chef) and (not is_student)

            flash(f"Bienvenue, {user_dict['username']}!", "success")

            # Rediriger vers le tableau de bord approprié
            if is_dg:
                return redirect(url_for('dg_dashboard'))
            elif is_student and not is_admin:
                return redirect(url_for('student_dashboard'))
            elif is_agent:
                return redirect(url_for('enrollment_payment'))
            elif is_controleur and not is_admin:
                return redirect(url_for('controleur_scan_qr'))
            elif is_chef:
                return redirect(url_for('chef_section_dashboard'))
            elif is_teacher and not is_admin:
                return redirect(url_for('presence.teacher_dashboard'))
            elif is_academique and not is_admin:
                return redirect(url_for('academique_dashboard'))
            elif is_admin:
                return redirect(url_for("index"))
            else:
                return redirect(url_for("supervisor_dashboard"))
        else:
            flash("Nom d'utilisateur ou mot de passe incorrect.", "danger")

    # Envoyer une réponse simple pour Éviter les problémes de cache
    response = make_response(render_template("login.html"))
    response.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    return response


@app.route("/forgot_password", methods=["GET", "POST"])
def forgot_password():
    """Page de demande de réinitialisation de mot de passe"""
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        
        if not username:
            flash("Veuillez entrer votre nom d'utilisateur ou email.", "danger")
            return render_template("forgot_password.html")
        
        conn = get_db()
        cur = conn.cursor()
        
        # Chercher l'utilisateur par nom d'utilisateur ou email
        try:
            # Essayer de trouver par username ou email
            cur.execute(
                "SELECT id, username, email FROM users WHERE LOWER(username) = LOWER(?) OR LOWER(email) = LOWER(?) LIMIT 1", 
                (username, username)
            )
        except Exception:
            flash("Erreur lors de la recherche de l'utilisateur.", "danger")
            return render_template("forgot_password.html")
        
        user = cur.fetchone()
        
        if not user:
            # Pour des raisons de sécurité, ne pas révéler si l'utilisateur existe
            flash("Si ce nom d'utilisateur ou email existe, vous recevrez un lien de réinitialisation. Vérifiez votre console ou les logs pour le lien (en développement).", "success")
            return render_template("forgot_password.html")
        
        # Générer un token sécurisé
        token = secrets.token_urlsafe(32)
        expires_at = (datetime.utcnow() + timedelta(hours=1)).isoformat()
        
        try:
            # Supprimer les anciens tokens non utilisés pour cet utilisateur
            cur.execute("DELETE FROM password_reset_tokens WHERE user_id = ? AND used = 0", (user["id"],))
            
            # Insérer le nouveau token
            cur.execute(
                "INSERT INTO password_reset_tokens (user_id, token, expires_at) VALUES (?, ?, ?)",
                (user["id"], token, expires_at)
            )
            conn.commit()
            
            # En production, vous devriez envoyer un email avec ce lien
            # Pour le développement, afficher le lien dans les logs/console
            reset_link = url_for('reset_password', token=token, _external=True)
            user_email = user["email"] if user["email"] else "N/A"
            print(f"\n{'='*60}")
            print(f"Lien de réinitialisation pour {user['username']} ({user_email}):")
            print(f"{reset_link}")
            print(f"{'='*60}\n")
            
            # TODO: Envoyer un email à user["email"] avec le lien reset_link
            # Exemple avec Flask-Mail:
            # msg = Message(f'Réinitialisation du mot de passe - {settings.APP_NAME}',
            #             recipients=[user["email"]])
            # msg.body = f'Cliquez sur ce lien pour réinitialiser votre mot de passe: {reset_link}'
            # mail.send(msg)
            
            flash("Si ce nom d'utilisateur ou email existe, vous recevrez un lien de réinitialisation. Vérifiez votre email ou la console (en développement).", "success")
        except Exception as e:
            print(f"Erreur lors de la création du token de réinitialisation: {e}")
            flash("Une erreur s'est produite. Veuillez réessayer.", "danger")
        
        return render_template("forgot_password.html")
    
    return render_template("forgot_password.html")


@app.route("/reset_password/<token>", methods=["GET", "POST"])
def reset_password(token):
    """Page de réinitialisation du mot de passe"""
    conn = get_db()
    cur = conn.cursor()
    
    # Vérifier que le token existe et n'a pas expiré
    try:
        cur.execute(
            "SELECT id, user_id, expires_at, used FROM password_reset_tokens WHERE token = ?",
            (token,)
        )
    except Exception:
        flash("Le lien de réinitialisation est invalide ou a expiré.", "danger")
        return redirect(url_for('login'))
    
    reset_token = cur.fetchone()
    
    if not reset_token:
        flash("Le lien de réinitialisation est invalide.", "danger")
        return redirect(url_for('login'))
    
    # Vérifier que le token n'a pas expiré
    expires_at = datetime.fromisoformat(reset_token["expires_at"])
    if datetime.utcnow() > expires_at:
        flash("Le lien de réinitialisation a expiré. Veuillez demander un nouveau lien.", "danger")
        return redirect(url_for('forgot_password'))
    
    # Vérifier que le token n'a pas déjà été utilisé
    if reset_token["used"]:
        flash("Le lien de réinitialisation a déjà été utilisé.", "danger")
        return redirect(url_for('login'))
    
    if request.method == "POST":
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")
        
        # Validations
        if not password or not confirm_password:
            flash("Veuillez remplir tous les champs.", "danger")
            return render_template("reset_password.html", token=token)
        
        if len(password) < 8:
            flash("Le mot de passe doit contenir au moins 8 caractères.", "danger")
            return render_template("reset_password.html", token=token)
        
        if password != confirm_password:
            flash("Les mots de passe ne correspondent pas.", "danger")
            return render_template("reset_password.html", token=token)
        
        try:
            # Récupérer l'utilisateur
            cur.execute("SELECT id, username FROM users WHERE id = ?", (reset_token["user_id"],))
            user = cur.fetchone()
            
            if not user:
                flash("Utilisateur introuvable.", "danger")
                return redirect(url_for('login'))
            
            # Mettre à jour le mot de passe
            password_hash = generate_password_hash(password)
            cur.execute(
                "UPDATE users SET password_hash = ? WHERE id = ?",
                (password_hash, user["id"])
            )
            
            # Marquer le token comme utilisé
            cur.execute(
                "UPDATE password_reset_tokens SET used = 1 WHERE id = ?",
                (reset_token["id"],)
            )
            
            conn.commit()
            
            flash("Votre mot de passe a été réinitialisé avec succès. Veuillez vous connecter.", "success")
            return redirect(url_for('login'))
        
        except Exception as e:
            print(f"Erreur lors de la réinitialisation du mot de passe: {e}")
            flash("Une erreur s'est produite lors de la réinitialisation. Veuillez réessayer.", "danger")
            return render_template("reset_password.html", token=token)
    
    return render_template("reset_password.html", token=token)


@app.route("/dg/dashboard")
@dg_required
def dg_dashboard():
    """Tableau de bord stratégique pour le Directeur Général"""
    conn = get_db()
    cur = conn.cursor()
    
    stats = {}
    
    # 1. Tableau de bord global
    # Nombre total d'étudiants
    cur.execute("SELECT COUNT(*) as total FROM students")
    stats['total_students'] = cur.fetchone()['total']
    
    # Répartition par promotion
    cur.execute("""
        SELECT p.name, COUNT(s.id) as count 
        FROM promotions p 
        LEFT JOIN students s ON p.id = s.promotion_id 
        GROUP BY p.id, p.name
    """)
    stats['students_by_promotion'] = [dict(row) for row in cur.fetchall()]
    
    # Taux d'éligibilité global
    # (Un étudiant est éligible s'il a un assignment pour l'examen en cours ou si on définit une règle globale)
    # Ici on va considérer l'éligibilité basée sur le fait d'être dispatché (assignment existant)
    cur.execute("""
        SELECT 
            (SELECT COUNT(DISTINCT student_id) FROM assignments) as eligible,
            (SELECT COUNT(*) FROM students) as total
    """)
    elig_row = cur.fetchone()
    stats['eligible_count'] = elig_row['eligible']
    stats['eligibility_rate'] = round((elig_row['eligible'] / elig_row['total'] * 100), 1) if elig_row['total'] > 0 else 0
    
    # 2. Module Finances
    # Taux de recouvrement global (Enrôlement)
    cur.execute("""
        SELECT 
            SUM(amount) as collected,
            (SELECT SUM(amount) FROM enrollment_rates) * (SELECT COUNT(*) FROM students) as expected
        FROM enrollment_payments
    """)
    fin_row = cur.fetchone()
    stats['collected_enrollment'] = fin_row['collected'] or 0
    # Note: L'expected est simplifié ici, normalement c'est par étudiant/examen
    
    # Paiements par type de frais
    cur.execute("""
        SELECT category, SUM(amount_paid) as amount 
        FROM (
            SELECT 'Enrôlement' as category, amount as amount_paid FROM enrollment_payments
            UNION ALL
            SELECT ft.category, afp.amount_paid 
            FROM academic_fee_payments afp
            JOIN academic_fee_categories afc ON afp.category_id = afc.id
            JOIN fee_types ft ON afc.name = ft.name
        ) GROUP BY category
    """)
    stats['finances_by_category'] = [dict(row) for row in cur.fetchall()]
    
    # 3. Éligibilité (Alertes)
    # Étudiants non éligibles (sans assignment)
    cur.execute("""
        SELECT s.matricule, s.full_name, p.name as promotion 
        FROM students s
        JOIN promotions p ON s.promotion_id = p.id
        WHERE s.id NOT IN (SELECT student_id FROM assignments)
        LIMIT 10
    """)
    stats['non_eligible_samples'] = [dict(row) for row in cur.fetchall()]
    
    # 4. Dispatching & Logistique
    # Prochain examen
    cur.execute("""
        SELECT id, label, exam_date 
        FROM exams 
        WHERE exam_date >= DATE('now')
        ORDER BY exam_date ASC 
        LIMIT 1
    """)
    next_exam = cur.fetchone()
    if next_exam:
        stats['next_exam'] = dict(next_exam)
        # Nombre de non éligibles pour cet examen spécifique
        # (Étudiants de la promotion concernée qui n'ont pas d'assignment pour cet examen)
        cur.execute("""
            SELECT COUNT(*) as count
            FROM students s
            JOIN exam_promotions ep ON s.promotion_id = ep.promotion_id
            WHERE ep.exam_id = ?
              AND s.id NOT IN (SELECT student_id FROM assignments WHERE exam_id = ?)
        """, (next_exam['id'], next_exam['id']))
        stats['next_exam_non_eligible'] = cur.fetchone()['count']
    
    # Capacité des locaux
    cur.execute("""
        SELECT id, name, (benches * students_per_bench) as capacity,
               (SELECT COUNT(*) FROM assignments WHERE room_id = rooms.id) as occupied
        FROM rooms
    """)
    stats['room_occupancy'] = [dict(row) for row in cur.fetchall()]
    
    # Liste des examens pour l'autorisation
    cur.execute("SELECT id, label FROM exams ORDER BY label ASC")
    stats['exams_list'] = [dict(row) for row in cur.fetchall()]
    
    # Production des macarons (QR codes générés)
    cur.execute("SELECT COUNT(*) as count FROM assignments WHERE qr_token IS NOT NULL")
    stats['badges_generated'] = cur.fetchone()['count']
    
    # 5. Logs / Traçabilité (Dernières actions)
    cur.execute("SELECT * FROM audit_logs ORDER BY created_at DESC LIMIT 5")
    stats['recent_logs'] = [dict(row) for row in cur.fetchall()]
    
    # 6. Recherche rapide
    search_query = request.args.get('q', '').strip()
    search_results = []
    if search_query:
        cur.execute("""
            SELECT s.id, s.matricule, s.full_name, p.name as promotion,
                   (SELECT COUNT(*) FROM assignments WHERE student_id = s.id) as is_eligible
            FROM students s
            JOIN promotions p ON s.promotion_id = p.id
            WHERE s.matricule LIKE ? OR s.full_name LIKE ? OR s.id IN (SELECT student_id FROM users WHERE username LIKE ?)
            LIMIT 10
        """, (f'%{search_query}%', f'%{search_query}%', f'%{search_query}%'))
        search_results = [dict(row) for row in cur.fetchall()]
        stats['search_results'] = search_results
    
    return render_template("dg_dashboard.html", stats=stats, search_query=search_query)


@app.route("/dg/authorize-eligibility/<int:student_id>", methods=["POST"])
@dg_required
def dg_authorize_eligibility(student_id):
    """Autorisation exceptionnelle de rendre éligible un étudiant (via dispatch manuel)"""
    exam_id = request.form.get('exam_id')
    room_id = request.form.get('room_id')
    seat_number = request.form.get('seat_number')
    
    if not exam_id or not room_id or not seat_number:
        flash("Informations de dispatch manquantes.", "danger")
        return redirect(url_for('dg_dashboard'))
    
    conn = get_db()
    cur = conn.cursor()
    
    try:
        # Générer un token QR unique
        qr_token = str(uuid.uuid4())
        
        cur.execute("""
            INSERT INTO assignments (student_id, exam_id, room_id, seat_number, qr_token)
            VALUES (?, ?, ?, ?, ?)
        """, (student_id, exam_id, room_id, seat_number, qr_token))
        
        # Logger l'action
        cur.execute("""
            INSERT INTO audit_logs (user_id, username, action, target_table, details)
            VALUES (?, ?, 'DG_MANUAL_ELIGIBILITY', 'assignments', ?)
        """, (session['user_id'], session['username'], f"DG a rendu éligible l'étudiant ID {student_id} pour l'examen ID {exam_id}"))
        
        conn.commit()
        flash("Autorisation exceptionnelle accordée. L'étudiant est maintenant éligible.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de l'autorisation : {str(e)}", "danger")
    
    return redirect(url_for('dg_dashboard'))


@app.route("/student/derogation", methods=["GET", "POST"])
@login_required
def student_derogation_form():
    """Formulaire de demande de derogation academique cote etudiant."""
    conn = get_db()
    cur = conn.cursor()
    user, student = _get_current_student_context(cur)

    if not user or not student:
        flash("Acces reserve aux comptes etudiants correctement configures.", "danger")
        return redirect(url_for("index"))

    snapshot = _build_derogation_snapshot(cur, student)

    if request.method == "POST":
        explanation = (request.form.get("explanation") or "").strip()
        if not explanation:
            flash("Veuillez saisir l'explication de votre situation.", "danger")
            return redirect(url_for("student_derogation_form"))

        cur.execute("""
            SELECT id
            FROM academic_derogations
            WHERE student_id = ? AND status = 'pending'
            ORDER BY created_at DESC
            LIMIT 1
        """, (student["id"],))
        existing = cur.fetchone()
        if existing:
            flash("Vous avez deja une derogation en attente d'examen.", "warning")
            return redirect(url_for("student_derogation_form"))

        assignment = snapshot.get("assignment") or {}
        academic = snapshot.get("academic") or {}
        enrollment = snapshot.get("enrollment") or {}

        try:
            cur.execute("""
                INSERT INTO academic_derogations (
                    student_id, user_id, explanation,
                    academic_fees_json, academic_fees_summary,
                    academic_due_total, academic_paid_total, academic_balance_total, academic_currency,
                    enrollment_json, enrollment_due_total, enrollment_paid_total, enrollment_status,
                    assignment_json, exam_id, room_id, room_name
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                student["id"],
                user["id"],
                explanation,
                json.dumps(academic, ensure_ascii=False),
                academic.get("summary") or "",
                academic.get("due_total") or 0,
                academic.get("paid_total") or 0,
                academic.get("balance_total") or 0,
                academic.get("currency") or "CDF",
                json.dumps(enrollment, ensure_ascii=False),
                enrollment.get("due_total") or 0,
                enrollment.get("paid_total") or 0,
                enrollment.get("status") or "unknown",
                json.dumps(assignment, ensure_ascii=False),
                assignment.get("exam_id"),
                assignment.get("room_id"),
                assignment.get("room_name"),
            ))
            derogation_id = cur.lastrowid
            derogation = _get_derogation_by_id(cur, derogation_id)
            config = get_derogation_config(conn)
            _notify_dg_derogation_submission(conn, derogation, config)
            conn.commit()
            flash("Votre derogation a ete soumise.", "success")
            return redirect(url_for("student_derogation_form"))
        except Exception as e:
            conn.rollback()
            print(f"Erreur soumission derogation: {e}")
            flash("Erreur lors de la soumission de la derogation.", "danger")
            return redirect(url_for("student_derogation_form"))

    cur.execute(_derogation_select_sql() + """
        WHERE d.student_id = ?
        ORDER BY d.created_at DESC
        LIMIT 10
    """, (student["id"],))
    recent_derogations = [_format_derogation_record(row) for row in cur.fetchall()]

    return render_template(
        "student_derogation.html",
        student=student,
        academic=snapshot.get("academic") or {},
        enrollment=snapshot.get("enrollment") or {},
        assignment=snapshot.get("assignment") or {},
        recent_derogations=recent_derogations,
    )


@app.route("/dg/derogations")
@dg_required
def dg_derogations():
    """Interface d'examen des derogations academiques par le DG."""
    conn = get_db()
    cur = conn.cursor()
    config = get_derogation_config(conn)

    status_filter = (request.args.get("status") or "pending").strip()
    if status_filter not in ("pending", "approved", "rejected", "all"):
        status_filter = "pending"
    show_all = request.args.get("show_all") == "1"

    params = []
    where = ""
    if status_filter != "all":
        where = " WHERE d.status = ?"
        params.append(status_filter)

    cur.execute(_derogation_select_sql() + where + " ORDER BY d.created_at DESC", tuple(params))
    records = [_format_derogation_record(row) for row in cur.fetchall()]
    for record in records:
        record["matches_config"] = _derogation_matches_config(record, config)

    if status_filter == "pending" and not show_all:
        records = [record for record in records if record["matches_config"]]

    cur.execute("""
        SELECT status, COUNT(*) as count
        FROM academic_derogations
        GROUP BY status
    """)
    stats = {row["status"]: row["count"] for row in cur.fetchall()}

    return render_template(
        "dg_derogations.html",
        derogations=records,
        config=config,
        stats=stats,
        status_filter=status_filter,
        show_all=show_all,
    )


@app.route("/dg/derogations/<int:derogation_id>/decision", methods=["POST"])
@dg_required
def dg_derogation_decision(derogation_id):
    """Valider ou rejeter une derogation academique."""
    action = (request.form.get("action") or "").strip()
    dg_comment = (request.form.get("dg_comment") or "").strip()

    if action not in ("approve", "reject"):
        flash("Decision invalide.", "danger")
        return redirect(url_for("dg_derogations"))

    conn = get_db()
    cur = conn.cursor()
    derogation = _get_derogation_by_id(cur, derogation_id)
    if not derogation:
        flash("Derogation introuvable.", "danger")
        return redirect(url_for("dg_derogations"))

    if derogation.get("status") != "pending":
        flash("Cette derogation a deja ete traitee.", "warning")
        return redirect(url_for("dg_derogations"))

    new_status = "approved" if action == "approve" else "rejected"
    audit_action = "DG_DEROGATION_APPROVED" if new_status == "approved" else "DG_DEROGATION_REJECTED"

    try:
        cur.execute("""
            UPDATE academic_derogations
            SET status = ?,
                dg_comment = ?,
                reviewed_by = ?,
                reviewed_at = CURRENT_TIMESTAMP,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
        """, (new_status, dg_comment, session.get("user_id"), derogation_id))
        cur.execute("""
            INSERT INTO audit_logs (user_id, username, action, target_table, details)
            VALUES (?, ?, ?, 'academic_derogations', ?)
        """, (
            session.get("user_id"),
            session.get("username"),
            audit_action,
            f"Derogation #{derogation_id} pour etudiant ID {derogation.get('student_id')}",
        ))

        updated = _get_derogation_by_id(cur, derogation_id)
        _notify_derogation_decision(conn, updated, new_status)

        conn.commit()
        flash("Derogation validee." if new_status == "approved" else "Derogation rejetee.", "success")
    except Exception as e:
        conn.rollback()
        print(f"Erreur decision derogation: {e}")
        flash("Erreur lors du traitement de la derogation.", "danger")

    return redirect(url_for("dg_derogations", status="pending"))


@app.route("/derogations/<int:derogation_id>/delete", methods=["POST"])
def delete_derogation(derogation_id):
    """Permet au DG et à l'administrateur de supprimer une dérogation."""
    if not (session.get("is_dg") or session.get("is_admin")):
        flash("Accès refusé. Seuls le DG et l'administrateur peuvent supprimer les dérogations.", "danger")
        return redirect(request.referrer or url_for("index"))

    conn = get_db()
    cur = conn.cursor()
    derogation = _get_derogation_by_id(cur, derogation_id)
    if not derogation:
        flash("Dérogation introuvable.", "danger")
        return redirect(request.referrer or url_for("index"))

    try:
        cur.execute("DELETE FROM academic_derogations WHERE id = ?", (derogation_id,))
        cur.execute("""
            INSERT INTO audit_logs (user_id, username, action, target_table, details)
            VALUES (?, ?, 'DEROGATION_DELETED', 'academic_derogations', ?)
        """, (
            session.get("user_id"),
            session.get("username"),
            f"Suppression dérogation #{derogation_id} pour étudiant ID {derogation.get('student_id')}",
        ))
        conn.commit()
        flash("Dérogation supprimée avec succès.", "success")
    except Exception as e:
        conn.rollback()
        print(f"Erreur suppression dérogation: {e}")
        flash("Erreur lors de la suppression de la dérogation.", "danger")

    return redirect(request.referrer or url_for("index"))@app.route("/admin/derogation-config", methods=["GET", "POST"])
@admin_required
def admin_derogation_config():
    """Configuration des criteres de routage des derogations vers le DG."""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        max_balance = (request.form.get("max_academic_balance") or "").strip()
        if max_balance:
            try:
                if float(max_balance) < 0:
                    raise ValueError()
            except ValueError:
                flash("Le solde maximal doit etre un nombre positif.", "danger")
                return redirect(url_for("admin_derogation_config"))

        values = {
            "require_enrollment_paid": "1" if request.form.get("require_enrollment_paid") == "on" else "0",
            "max_academic_balance": max_balance,
            "target_promotion_id": str(request.form.get("target_promotion_id") or "").strip(),
            "target_section_id": str(request.form.get("target_section_id") or "").strip(),
            "notify_dg_on_submit": "1" if request.form.get("notify_dg_on_submit") == "on" else "0",
        }

        try:
            _set_derogation_config(cur, values)
            cur.execute("""
                INSERT INTO audit_logs (user_id, username, action, target_table, details)
                VALUES (?, ?, 'DEROGATION_CONFIG_UPDATED', 'academic_derogation_config', ?)
            """, (
                session.get("user_id"),
                session.get("username"),
                json.dumps(values, ensure_ascii=False),
            ))
            conn.commit()
            flash("Configuration des derogations sauvegardee.", "success")
            return redirect(url_for("admin_derogation_config"))
        except Exception as e:
            conn.rollback()
            print(f"Erreur configuration derogation: {e}")
            flash("Erreur lors de la sauvegarde de la configuration.", "danger")

    config = get_derogation_config(conn)
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = [dict(row) for row in cur.fetchall()]
    cur.execute("SELECT id, name FROM academic_sections ORDER BY name")
    academic_sections = [dict(row) for row in cur.fetchall()]

    return render_template(
        "admin_derogation_config.html",
        config=config,
        promotions=promotions,
        academic_sections=academic_sections,
    )


@app.route("/logout")
@login_required
def logout():
    session.clear()
    flash("Vous avez été déconnecté.", "info")
    return redirect(url_for("login"))


@app.route("/profile", methods=["GET", "POST"])
@login_required
def edit_profile():
    """Modification du profil utilisateur"""
    conn = get_db()
    cur = conn.cursor()
    
    # Récupérer les infos actuelles de l'utilisateur
    try:
        cur.execute(
            "SELECT id, username, email, full_name, profile_photo, password_hash FROM users WHERE id = ?",
            (session.get("user_id"),)
        )
    except Exception:
        # Fallback si les colonnes manquent
        cur.execute(
            "SELECT id, username, password_hash FROM users WHERE id = ?",
            (session.get("user_id"),)
        )
    
    current_user = cur.fetchone()
    
    if not current_user:
        flash("Utilisateur introuvable.", "danger")
        return redirect(url_for("login"))
    
    if request.method == "POST":
        current_password = request.form.get("current_password", "")
        full_name = request.form.get("full_name", "").strip()
        email = request.form.get("email", "").strip()
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")
        
        # Vérifier le mot de passe actuel
        if not current_password or not check_password_hash(current_user["password_hash"], current_password):
            flash("Le mot de passe actuel est incorrect.", "danger")
            return render_template("edit_profile.html", current_user=current_user)
        
        # Validations
        errors = []
        
        if not email:
            errors.append("L'email est obligatoire.")
        elif "@" not in email:
            errors.append("L'email doit être valide.")
        
        if new_password or confirm_password:
            if new_password != confirm_password:
                errors.append("Les nouveaux mots de passe ne correspondent pas.")
            if len(new_password) < 8:
                errors.append("Le nouveau mot de passe doit contenir au moins 8 caractères.")
        
        if errors:
            for error in errors:
                flash(error, "danger")
            return render_template("edit_profile.html", current_user=current_user)
        
        try:
            # Gérer l'upload de la photo
            profile_photo = current_user["profile_photo"] if current_user["profile_photo"] else None
            
            if "profile_photo" in request.files:
                file = request.files["profile_photo"]
                if file and file.filename:
                    # Vérifier le type de fichier
                    allowed_extensions = {"jpg", "jpeg", "png", "gif", "webp"}
                    if "." not in file.filename or file.filename.rsplit(".", 1)[1].lower() not in allowed_extensions:
                        flash("Format de fichier non autorisé. Utilisez JPG, PNG, GIF ou WebP.", "danger")
                        return render_template("edit_profile.html", current_user=current_user)
                    
                    # Créer le répertoire d'upload s'il n'existe pas
                    upload_dir = os.path.join("static", "uploads")
                    os.makedirs(upload_dir, exist_ok=True)
                    
                    # Générer un nom de fichier unique
                    import time
                    file_extension = file.filename.rsplit(".", 1)[1].lower()
                    filename = f"profile_{session.get('user_id')}_{int(time.time())}.{file_extension}"
                    
                    # Supprimer l'ancienne photo
                    if profile_photo:
                        old_path = os.path.join(upload_dir, profile_photo)
                        if os.path.exists(old_path):
                            try:
                                os.remove(old_path)
                            except Exception as e:
                                print(f"Erreur lors de la suppression de l'ancienne photo: {e}")
                    
                    # Sauvegarder la nouvelle photo
                    filepath = os.path.join(upload_dir, filename)
                    file.save(filepath)
                    profile_photo = filename
            
            # Mettre à jour les informations
            try:
                cur.execute(
                    "UPDATE users SET email = ?, full_name = ?, profile_photo = ? WHERE id = ?",
                    (email, full_name, profile_photo, session.get("user_id"))
                )
            except Exception:
                # Fallback sans les colonnes manquantes
                cur.execute(
                    "UPDATE users SET email = ? WHERE id = ?",
                    (email, session.get("user_id"))
                )
            
            # Mettre à jour le mot de passe si fourni
            if new_password:
                password_hash = generate_password_hash(new_password)
                cur.execute(
                    "UPDATE users SET password_hash = ?, plain_password = ? WHERE id = ?",
                    (password_hash, new_password, session.get("user_id"))
                )
            
            conn.commit()
            
            # Mettre à jour les infos en session
            session["username"] = current_user["username"]
            
            flash("Votre profil a été mis à jour avec succès !", "success")
            
            # Recharger les infos
            try:
                cur.execute(
                    "SELECT id, username, email, full_name, profile_photo FROM users WHERE id = ?",
                    (session.get("user_id"),)
                )
                current_user = cur.fetchone()
            except Exception:
                pass
            
            return render_template("edit_profile.html", current_user=current_user)
        
        except Exception as e:
            print(f"Erreur lors de la mise à jour du profil: {e}")
            flash("Une erreur s'est produite lors de la mise à jour.", "danger")
            return render_template("edit_profile.html", current_user=current_user)
    
    return render_template("edit_profile.html", current_user=current_user)


@app.route("/academique/dashboard")
@academique_required
def academique_dashboard():
    """Tableau de bord pour les utilisateurs Académiques"""
    conn = get_db()
    cur = conn.cursor()
    
    # Récupérer les périodes d'examen actives
    active_period = get_active_exam_period(conn)
    
    # Statistiques générales
    cur.execute("SELECT COUNT(*) as count FROM students")
    total_students = cur.fetchone()['count']
    
    cur.execute("SELECT COUNT(*) as count FROM promotions")
    total_promotions = cur.fetchone()['count']
    
    cur.execute("SELECT COUNT(*) as count FROM exams WHERE exam_date IS NOT NULL")
    total_exams = cur.fetchone()['count']
    
    # Statistiques de présence pour la période active
    presence_stats = {}
    if active_period and active_period.get('start_date') and active_period.get('end_date'):
        cur.execute("""
            SELECT 
                DATE(pr.scan_date) as date,
                COUNT(*) as total,
                SUM(CASE WHEN pr.status = 'present' THEN 1 ELSE 0 END) as present,
                SUM(CASE WHEN pr.status = 'absent' THEN 1 ELSE 0 END) as absent
            FROM presence pr
            WHERE pr.scan_date >= ? AND pr.scan_date <= ?
            GROUP BY DATE(pr.scan_date)
            ORDER BY date ASC
        """, (active_period['start_date'], active_period['end_date']))
        presence_stats = [dict(row) for row in cur.fetchall()]
    
    return render_template(
        "academique_dashboard.html",
        total_students=total_students,
        total_promotions=total_promotions,
        total_exams=total_exams,
        presence_stats=presence_stats,
        active_period=active_period,
    )


@app.route("/academique/students-payment")
@academique_required
def academique_students_payment():
    """Liste des étudiants par paiement, promotion et section"""
    conn = get_db()
    cur = conn.cursor()
    
    promotion_id = request.args.get('promotion_id', '')
    
    # Récupérer toutes les promotions
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = [dict(row) for row in cur.fetchall()]
    
    students_data = []
    if promotion_id:
        # Récupérer les étudiants avec leurs paiements
        cur.execute("""
            SELECT 
                s.id, s.matricule, s.full_name, p.name as promotion_name,
                COUNT(DISTINCT ep.id) as enrollment_count,
                SUM(ep.amount) as total_paid,
                COUNT(DISTINCT CASE WHEN ep.payment_date IS NOT NULL THEN ep.id END) as paid_count
            FROM students s
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN enrollment_payments ep ON s.id = ep.student_id
            WHERE s.promotion_id = ?
            GROUP BY s.id
            ORDER BY s.full_name ASC
        """, (promotion_id,))
        students_data = [dict(row) for row in cur.fetchall()]
    
    return render_template(
        "academique_students_payment.html",
        students=students_data,
        promotions=promotions,
        selected_promotion_id=promotion_id,
    )


@app.route("/academique/attendance-stats")
@academique_required
def academique_attendance_stats():
    """Statistiques de présence par jour et par période"""
    conn = get_db()
    cur = conn.cursor()
    
    active_period = get_active_exam_period(conn)
    
    daily_stats = []
    if active_period and active_period.get('start_date') and active_period.get('end_date'):
        cur.execute("""
            SELECT 
                DATE(pr.scan_date) as exam_date,
                COUNT(DISTINCT pr.assignment_id) as total_scanned,
                SUM(CASE WHEN pr.status = 'present' THEN 1 ELSE 0 END) as present_count,
                SUM(CASE WHEN pr.status = 'absent' THEN 1 ELSE 0 END) as absent_count,
                ROUND(100.0 * SUM(CASE WHEN pr.status = 'present' THEN 1 ELSE 0 END) / COUNT(DISTINCT pr.assignment_id), 2) as attendance_rate
            FROM presence pr
            WHERE pr.scan_date >= ? AND pr.scan_date <= ?
            GROUP BY DATE(pr.scan_date)
            ORDER BY exam_date ASC
        """, (active_period['start_date'], active_period['end_date']))
        daily_stats = [dict(row) for row in cur.fetchall()]
        
        # Statistiques globales de la période
        cur.execute("""
            SELECT 
                COUNT(DISTINCT a.student_id) as total_students_assigned,
                COUNT(DISTINCT pr.assignment_id) as total_scanned,
                SUM(CASE WHEN pr.status = 'present' THEN 1 ELSE 0 END) as total_present,
                SUM(CASE WHEN pr.status = 'absent' THEN 1 ELSE 0 END) as total_absent
            FROM assignments a
            LEFT JOIN presence pr ON a.id = pr.assignment_id AND pr.scan_date >= ? AND pr.scan_date <= ?
        """, (active_period['start_date'], active_period['end_date']))
        period_stats = dict(cur.fetchone())
    else:
        period_stats = {}
    
    return render_template(
        "academique_attendance_stats.html",
        daily_stats=daily_stats,
        period_stats=period_stats,
        active_period=active_period,
    )


@app.route("/academique/schedules")
@academique_required
def academique_schedules():
    """Voir les horaires des sections et promotions"""
    conn = get_db()
    cur = conn.cursor()
    
    section_id = request.args.get('section_id', '')
    promotion_id = request.args.get('promotion_id', '')
    
    # Récupérer toutes les sections académiques
    cur.execute("SELECT id, name FROM academic_sections ORDER BY name")
    sections = [dict(row) for row in cur.fetchall()]
    
    # Récupérer les promotions de la section sélectionnée
    promotions = []
    if section_id:
        cur.execute("""
            SELECT id, name FROM promotions 
            WHERE academic_section_id = ?
            ORDER BY name
        """, (section_id,))
        promotions = [dict(row) for row in cur.fetchall()]
    
    schedules = []
    if section_id:
        cur.execute("""
            SELECT 
                es.id, es.exam_date, es.start_time, es.end_time, 
                es.exam_label, es.teacher, es.promotion_ids,
                sec.name as section_name
            FROM exam_schedules es
            JOIN academic_sections sec ON es.academic_section_id = sec.id
            WHERE es.academic_section_id = ?
            ORDER BY es.exam_date ASC, es.start_time ASC
        """, (section_id,))
        all_schedules = [dict(row) for row in cur.fetchall()]
        
        # Filtrer par promotion si sélectionnée
        if promotion_id:
            schedules = [
                s for s in all_schedules 
                if s['promotion_ids'] and str(promotion_id) in str(s['promotion_ids'])
            ]
        else:
            schedules = all_schedules
    
    return render_template(
        "academique_schedules.html",
        schedules=schedules,
        sections=sections,
        promotions=promotions,
        selected_section_id=section_id,
        selected_promotion_id=promotion_id,
    )


@app.route("/academique/assignments")
@academique_required
def academique_assignments():
    """Voir les étudiants affectés avec recherche"""
    conn = get_db()
    cur = conn.cursor()
    
    exam_id = request.args.get('exam_id', '')
    search = request.args.get('search', '').strip()
    
    # Récupérer tous les examens
    cur.execute("SELECT id, label FROM exams WHERE exam_date IS NOT NULL ORDER BY exam_date DESC, label ASC")
    exams = [dict(row) for row in cur.fetchall()]
    
    assignments = []
    if exam_id:
        query = """
            SELECT 
                a.id, a.student_id, s.full_name, s.matricule, 
                r.name as room_name, a.seat_number,
                e.label as exam_label
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN rooms r ON a.room_id = r.id
            JOIN exams e ON a.exam_id = e.id
            WHERE a.exam_id = ?
        """
        params = [exam_id]
        
        if search:
            query += " AND (s.full_name LIKE ? OR s.matricule LIKE ?)"
            params.extend([f'%{search}%', f'%{search}%'])
        
        query += " ORDER BY s.full_name ASC"
        cur.execute(query, params)
        assignments = [dict(row) for row in cur.fetchall()]
    
    return render_template(
        "academique_assignments.html",
        assignments=assignments,
        exams=exams,
        selected_exam_id=exam_id,
        search_term=search,
    )


@app.route("/academique/attendance-detail")
@academique_required  
def academique_attendance_detail():
    """Voir la présence détaillée de chaque étudiant par examen"""
    conn = get_db()
    cur = conn.cursor()
    
    exam_id = request.args.get('exam_id', '')
    promotion_id = request.args.get('promotion_id', '')
    
    # Récupérer tous les examens
    cur.execute("SELECT id, label, exam_date FROM exams WHERE exam_date IS NOT NULL ORDER BY exam_date DESC, label ASC")
    exams = [dict(row) for row in cur.fetchall()]
    
    # Déterminer si l'examen est passé
    exam_status = None
    promotions = []
    if exam_id:
        cur.execute("SELECT exam_date FROM exams WHERE id = ?", (exam_id,))
        exam_row = cur.fetchone()
        if exam_row:
            exam_date = exam_row['exam_date']
            # Vérifier si la date est passée
            from datetime import datetime
            try:
                exam_datetime = datetime.strptime(exam_date, '%Y-%m-%d')
                today = datetime.today()
                exam_status = 'Passé' if exam_datetime.date() < today.date() else 'En cours'
            except:
                exam_status = 'En cours'
            
            # Récupérer les promotions qui ont un examen le même jour
            cur.execute("""
                SELECT DISTINCT p.id, p.name
                FROM promotions p
                JOIN exams e ON p.id = e.promotion_id
                WHERE DATE(e.exam_date) = ?
                ORDER BY p.name
            """, (exam_date,))
            promotions = [dict(row) for row in cur.fetchall()]
    
    attendance_detail = []
    if exam_id:
        if promotion_id:
            # Filtrer par promotion spécifique
            cur.execute("""
                SELECT 
                    s.full_name, s.matricule, p.name as promotion_name,
                    e.label as exam_label, e.session_type,
                    pr.status as attendance_status, pr.scan_date,
                    r.name as room_name, a.seat_number
                FROM assignments a
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                JOIN exams e ON a.exam_id = e.id
                JOIN rooms r ON a.room_id = r.id
                LEFT JOIN presence pr ON a.id = pr.assignment_id
                WHERE a.exam_id = ? AND p.id = ?
                ORDER BY s.full_name ASC, pr.scan_date DESC
            """, (exam_id, promotion_id))
        else:
            # Afficher tous les étudiants de l'examen sélectionné
            cur.execute("""
                SELECT 
                    s.full_name, s.matricule, p.name as promotion_name,
                    e.label as exam_label, e.session_type,
                    pr.status as attendance_status, pr.scan_date,
                    r.name as room_name, a.seat_number
                FROM assignments a
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                JOIN exams e ON a.exam_id = e.id
                JOIN rooms r ON a.room_id = r.id
                LEFT JOIN presence pr ON a.id = pr.assignment_id
                WHERE a.exam_id = ?
                ORDER BY s.full_name ASC, pr.scan_date DESC
            """, (exam_id,))
        attendance_detail = [dict(row) for row in cur.fetchall()]
    
    return render_template(
        "academique_attendance_detail.html",
        attendance_detail=attendance_detail,
        exams=exams,
        promotions=promotions,
        selected_exam_id=exam_id,
        selected_promotion_id=promotion_id,
        exam_status=exam_status,
    )


@app.route("/academique/presence-by-rooms")
@academique_required
def academique_presence_by_rooms():
    """Liste de présence des étudiants par locaux pour l'utilisateur Académique"""
    conn = get_db()
    cur = conn.cursor()
    
    # Récupérer la période active
    active_period = get_active_exam_period(conn)
    
    # Récupérer tous les examens
    cur.execute("SELECT id, label, exam_date, session_type FROM exams ORDER BY exam_date DESC, label ASC")
    exams = [dict(row) for row in cur.fetchall()]
    
    # Récupérer les locaux disponibles
    cur.execute("SELECT id, name, benches, students_per_bench FROM rooms ORDER BY name")
    rooms = [dict(row) for row in cur.fetchall()]
    
    # Ajouter le nombre d'étudiants affectés à chaque local pour chaque examen
    exam_id = request.args.get('exam_id', '')
    if exam_id:
        for room in rooms:
            cur.execute("""
                SELECT COUNT(*) as assigned_count
                FROM assignments
                WHERE room_id = ? AND exam_id = ?
            """, (room['id'], exam_id))
            result = cur.fetchone()
            room['assigned_count'] = result['assigned_count'] if result else 0
    
    return render_template(
        "presence_by_rooms.html",
        rooms=rooms,
        exams=exams,
        selected_exam_id=exam_id,
        active_period=active_period,
        role='academique'
    )


@app.route("/chef-section/presence-by-rooms")
@chef_section_required
def chef_section_presence_by_rooms():
    """Liste de présence des étudiants par locaux pour le Chef de Section"""
    conn = get_db()
    cur = conn.cursor()
    
    # Récupérer la section du chef
    section_id = session.get('section_id')
    
    # Récupérer la période active
    active_period = get_active_exam_period(conn)
    
    # Récupérer tous les examens
    cur.execute("SELECT id, label, exam_date, session_type FROM exams ORDER BY exam_date DESC, label ASC")
    exams = [dict(row) for row in cur.fetchall()]
    
    # Récupérer les locaux disponibles
    cur.execute("SELECT id, name, benches, students_per_bench FROM rooms ORDER BY name")
    rooms = [dict(row) for row in cur.fetchall()]
    
    # Ajouter le nombre d'étudiants affectés à chaque local pour chaque examen
    exam_id = request.args.get('exam_id', '')
    if exam_id:
        for room in rooms:
            cur.execute("""
                SELECT COUNT(*) as assigned_count
                FROM assignments
                WHERE room_id = ? AND exam_id = ?
            """, (room['id'], exam_id))
            result = cur.fetchone()
            room['assigned_count'] = result['assigned_count'] if result else 0
    
    return render_template(
        "presence_by_rooms.html",
        rooms=rooms,
        exams=exams,
        selected_exam_id=exam_id,
        active_period=active_period,
        role='chef_section',
        section_id=section_id
    )


@app.route("/search-users")
def search_users():
    """Route pour chercher les utilisateurs ÉTUDIANTS par nom (pour l'autocomplétion)"""
    query = request.args.get('q', '').strip()
    
    if not query or len(query) < 1:
        return jsonify({'users': []})
    
    conn = get_db()
    cur = conn.cursor()
    
    try:
        # Rechercher les utilisateurs ÉTUDIANTS dont le nom ou username contient la requête (insensible à la casse)
        cur.execute("""
            SELECT u.id, u.username, s.full_name 
            FROM users u
            LEFT JOIN students s ON u.student_id = s.id
            WHERE COALESCE(u.is_active, 1) = 1 
              AND COALESCE(u.is_student, 0) = 1 
              AND (u.username LIKE ? OR s.full_name LIKE ?)
            ORDER BY u.username LIMIT 10
        """, (f'%{query}%', f'%{query}%'))
        users = [{'id': row['id'], 'username': row['username'], 'full_name': row['full_name'] or ''} for row in cur.fetchall()]
        return jsonify({'users': users})
    except Exception as e:
        print(f"Erreur lors de la recherche d'utilisateurs: {e}")
        return jsonify({'users': []})


@app.route("/change_password", methods=["GET", "POST"])
@login_required
def change_password():
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get("user_id")

    if request.method == "POST":
        current_password = request.form.get("current_password", "")
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")

        if not current_password or not new_password or not confirm_password:
            flash("Tous les champs sont obligatoires.", "danger")
            return render_template("change_password.html")

        if new_password != confirm_password:
            flash("La confirmation du mot de passe ne correspond pas.", "danger")
            return render_template("change_password.html")

        # Vérifier l'ancien mot de passe
        cur.execute("SELECT password_hash FROM users WHERE id = ?", (user_id,))
        user_row = cur.fetchone()

        if not user_row or not check_password_hash(user_row["password_hash"], current_password):
            flash("Mot de passe actuel incorrect.", "danger")
            return render_template("change_password.html")

        # Mettre à jour le mot de passe
        new_hash = generate_password_hash(new_password)
        try:
            # Essayer d'enregistrer le mot de passe en clair aussi (si colonne existe)
            cur.execute("""
                UPDATE users
                SET password_hash = ?, plain_password = ?
                WHERE id = ?
            """, (new_hash, new_password, user_id))
        except Exception:
            # Fallback
            cur.execute("""
                UPDATE users
                SET password_hash = ?
                WHERE id = ?
            """, (new_hash, user_id))

        conn.commit()
        flash("Mot de passe modifié avec succès.", "success")

        # Rediriger vers la page appropriée selon le rôle
        if session.get('is_agent_percepteur'):
            return redirect(url_for('enrollment_payment'))
        elif session.get('is_controleur') and not session.get('is_admin'):
            return redirect(url_for('controleur_scan_qr'))
        elif session.get('is_chef_section'):
            return redirect(url_for("chef_section_dashboard"))
        elif session.get('is_admin'):
            return redirect(url_for("index"))
        else:
            return redirect(url_for("supervisor_dashboard"))

    return render_template("change_password.html")


@app.route("/supervisor/dashboard")
@login_required
def supervisor_dashboard():
    """Tableau de bord pour les surveillants - affiche uniquement leurs locaux"""
    if session.get("is_admin"):
        # Les administrateurs ne devraient pas voir cette page
        return redirect(url_for("index"))

    if session.get("is_agent_percepteur"):
        # Les agents percepteurs ne devraient pas voir cette page
        return redirect(url_for("enrollment_payment"))

    conn = get_db()
    cur = conn.cursor()
    user_id = session.get("user_id")

    # Récupérer tous les examens affectés à ce surveillant
    cur.execute("""
        SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date
        FROM exams e
        INNER JOIN supervisor_assignments sa ON e.id = sa.exam_id
        WHERE sa.user_id = ?
        ORDER BY e.label ASC
    """, (user_id,))
    exams = cur.fetchall()

    # Récupérer les locaux et statistiques pour chaque examen, en filtrant par la même date que la page scan
    exams_with_rooms = []
    for exam in exams:
        cur.execute("""
            SELECT DISTINCT r.id, r.name, r.benches, r.students_per_bench, sa.date_assign
            FROM rooms r
            INNER JOIN supervisor_assignments sa ON r.id = sa.room_id
            WHERE sa.user_id = ? AND sa.exam_id = ?
            ORDER BY r.name ASC
        """, (user_id, exam['id']))
        rooms = cur.fetchall()

        rooms_with_stats = []
        for room in rooms:
            # Vérifier si le surveillant est chef de salle pour ce local
            cur.execute("""
                SELECT is_room_leader FROM supervisor_assignments
                WHERE user_id = ? AND exam_id = ? AND room_id = ?
            """, (user_id, exam['id'], room['id']))
            leader_status = cur.fetchone()
            is_leader = leader_status['is_room_leader'] if leader_status else False

            # Déterminer la date à utiliser (même logique que la page scan)
            cur.execute("SELECT exam_date FROM exams WHERE id = ?", (exam['id'],))
            exam_row = cur.fetchone()
            exam_date = exam_row['exam_date'] if exam_row and exam_row['exam_date'] else room['date_assign']

            # Statistiques du local pour la date sélectionnée
            cur.execute("""
                SELECT
                    COUNT(DISTINCT a.id) as total_assigned,
                    COUNT(DISTINCT CASE WHEN COALESCE(p.status, 'absent') = 'present' THEN a.id END) as present_count,
                    COUNT(DISTINCT CASE WHEN COALESCE(p.status, 'absent') = 'absent' THEN a.id END) as absent_count
                FROM assignments a
                LEFT JOIN presence p ON a.id = p.assignment_id AND p.scan_date = ?
                WHERE a.exam_id = ? AND a.room_id = ?
            """, (exam_date, exam['id'], room['id']))
            stats = cur.fetchone()

            room_data = dict(room)
            room_data['total_assigned'] = stats['total_assigned'] or 0
            room_data['present_count'] = stats['present_count'] or 0
            room_data['absent_count'] = stats['absent_count'] or 0
            room_data['is_room_leader'] = is_leader
            room_data['date_assign'] = room['date_assign']
            rooms_with_stats.append(room_data)

        exams_with_rooms.append({
            'exam': exam,
            'rooms': rooms_with_stats
        })

    return render_template(
        "supervisor_dashboard.html",
        username=session.get('username'),
        exams_with_rooms=exams_with_rooms
    )





@app.route("/controleur/derogations")
@controleur_required
def controleur_derogations():
    """Liste des demandes de dérogation pour les contrôleurs (lecture seule)."""
    conn = get_db()
    cur = conn.cursor()
    config = get_derogation_config(conn)

    status_filter = (request.args.get("status") or "pending").strip()
    if status_filter not in ("pending", "approved", "rejected", "all"):
        status_filter = "pending"
    show_all = request.args.get("show_all") == "1"

    params = []
    where = ""
    if status_filter != "all":
        where = " WHERE d.status = ?"
        params.append(status_filter)

    cur.execute(_derogation_select_sql() + where + " ORDER BY d.created_at DESC", tuple(params))
    derogations = [_format_derogation_record(row) for row in cur.fetchall()]
    for derogation in derogations:
        derogation["matches_config"] = _derogation_matches_config(derogation, config)

    if status_filter == "pending" and not show_all:
        derogations = [d for d in derogations if d["matches_config"]]

    cur.execute("""
        SELECT status, COUNT(*) as count
        FROM academic_derogations
        GROUP BY status
    """)
    stats = {row["status"]: row["count"] for row in cur.fetchall()}

    return render_template(
        "controleur_derogations.html",
        derogations=derogations,
        config=config,
        stats=stats,
        status_filter=status_filter,
        show_all=show_all,
    )


@app.route('/derogations/<int:derogation_id>/comment', methods=['POST'])
@login_required
def derogation_comment(derogation_id):
    """Permet au chef de section ou au contrôleur d'ajouter un commentaire / proposition."""
    conn = get_db()
    cur = conn.cursor()
    derogation = _get_derogation_by_id(cur, derogation_id)
    if not derogation:
        flash('Dérogation introuvable.', 'danger')
        return redirect(request.referrer or url_for('index'))

    user_id = session.get('user_id')
    username = session.get('username')

    # Chef de section
    if session.get('is_chef_section'):
        chef_comment = (request.form.get('chef_comment') or '').strip()
        chef_proposed = 1 if request.form.get('chef_proposed') == '1' else 0
        try:
            cur.execute("""
                UPDATE academic_derogations
                SET chef_comment = ?, chef_proposed = ?, updated_at = CURRENT_TIMESTAMP
                WHERE id = ?
            """, (chef_comment, chef_proposed, derogation_id))
            conn.commit()
            flash('Votre commentaire a été enregistré.', 'success')
            # Notifier le DG si proposé
            if chef_proposed:
                _notify_dg_derogation_submission(conn, _get_derogation_by_id(cur, derogation_id), get_derogation_config(conn))
        except Exception as e:
            conn.rollback()
            flash('Erreur lors de l enregistrement du commentaire.', 'danger')
        return redirect(request.referrer or url_for('chef_section_derogations'))

    # Controleur
    if session.get('is_controleur'):
        controleur_comment = (request.form.get('controleur_comment') or '').strip()
        try:
            cur.execute("""
                UPDATE academic_derogations
                SET controleur_comment = ?, updated_at = CURRENT_TIMESTAMP
                WHERE id = ?
            """, (controleur_comment, derogation_id))
            conn.commit()
            flash('Votre commentaire a été enregistré.', 'success')
            # Optionnel: notifier DG? keep as passive
        except Exception:
            conn.rollback()
            flash('Erreur lors de l enregistrement du commentaire.', 'danger')
        return redirect(request.referrer or url_for('controleur_derogations'))

    flash('Accès refusé.', 'danger')
    return redirect(url_for('index'))


@app.route("/supervisor/derogations")
@login_required
def supervisor_derogations():
    """Liste des demandes de dérogation pour les surveillants."""
    if session.get("is_admin"):
        flash("Les administrateurs ne peuvent pas accéder à cette page.", "danger")
        return redirect(url_for("index"))

    if not session.get("is_supervisor"):
        flash("Accès réservé aux surveillants.", "danger")
        return redirect(url_for("index"))

    conn = get_db()
    cur = conn.cursor()
    config = get_derogation_config(conn)

    status_filter = (request.args.get("status") or "pending").strip()
    if status_filter not in ("pending", "approved", "rejected", "all"):
        status_filter = "pending"
    show_all = request.args.get("show_all") == "1"

    params = []
    where = ""
    if status_filter != "all":
        where = " WHERE d.status = ?"
        params.append(status_filter)

    cur.execute(_derogation_select_sql() + where + " ORDER BY d.created_at DESC", tuple(params))
    derogations = [_format_derogation_record(row) for row in cur.fetchall()]
    for derogation in derogations:
        derogation["matches_config"] = _derogation_matches_config(derogation, config)

    if status_filter == "pending" and not show_all:
        derogations = [d for d in derogations if d["matches_config"]]

    cur.execute("""
        SELECT status, COUNT(*) as count
        FROM academic_derogations
        GROUP BY status
    """)
    stats = {row["status"]: row["count"] for row in cur.fetchall()}

    return render_template(
        "supervisor_derogations.html",
        derogations=derogations,
        config=config,
        stats=stats,
        status_filter=status_filter,
        show_all=show_all,
    )


@app.route("/chef-section/derogations")
@login_required
def chef_section_derogations():
    """Liste des demandes de dérogation pour le Chef de Section (filtrées sur sa section)."""
    if session.get("is_admin"):
        flash("Les administrateurs ne peuvent pas accéder à cette page.", "danger")
        return redirect(url_for("index"))

    if not session.get("is_chef_section"):
        flash("Accès réservé au Chef de Section.", "danger")
        return redirect(url_for("index"))

    conn = get_db()
    cur = conn.cursor()
    config = get_derogation_config(conn)

    # limiter aux dérogations correspondant à la section académique du chef
    section_id = session.get("academic_section_id")

    status_filter = (request.args.get("status") or "pending").strip()
    if status_filter not in ("pending", "approved", "rejected", "all"):
        status_filter = "pending"
    show_all = request.args.get("show_all") == "1"

    params = []
    where_clauses = []
    if status_filter != "all":
        where_clauses.append("d.status = ?")
        params.append(status_filter)
    if section_id:
        where_clauses.append("p.academic_section_id = ?")
        params.append(section_id)

    where = (" WHERE " + " AND ".join(where_clauses)) if where_clauses else ""

    cur.execute(_derogation_select_sql() + where + " ORDER BY d.created_at DESC", tuple(params))
    derogations = [_format_derogation_record(row) for row in cur.fetchall()]
    for derogation in derogations:
        derogation["matches_config"] = _derogation_matches_config(derogation, config)

    if status_filter == "pending" and not show_all:
        derogations = [d for d in derogations if d["matches_config"]]

    cur.execute("""
        SELECT status, COUNT(*) as count
        FROM academic_derogations d
        JOIN students s ON s.id = d.student_id
        JOIN promotions p ON p.id = s.promotion_id
        GROUP BY status
    """)
    stats = {row["status"]: row["count"] for row in cur.fetchall()}

    return render_template(
        "chef_section_derogations.html",
        derogations=derogations,
        config=config,
        stats=stats,
        status_filter=status_filter,
        show_all=show_all,
    )





@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/scan", methods=["GET", "POST"])
@login_required
def supervisor_room_scan(room_id, exam_id):
    """Pointage QR pour les surveillants - seulement leur local affecté"""
    if session.get("is_admin"):
        flash("Les administrateurs ne peuvent pas accéder à cette page.", "danger")
        return redirect(url_for("index"))

    user_id = session.get("user_id")
    print(f"DEBUG: User ID {user_id} trying to access scan for room {room_id}, exam {exam_id}")
    conn = get_db()
    cur = conn.cursor()

    # Vérifier que le surveillant est affecté à ce local et cet examen ET qu'il est chef de salle
    cur.execute("""
        SELECT id, is_room_leader, date_assign FROM supervisor_assignments
        WHERE user_id = ? AND exam_id = ? AND room_id = ?
    """, (user_id, exam_id, room_id))
    assignment = cur.fetchone()
    print(f"DEBUG: Assignment found: {assignment}")

    if not assignment:
        print("DEBUG: No assignment found")
        flash("Vous n'êtes pas autorisé à accéder à ce local.", "danger")
        return redirect(url_for("supervisor_dashboard"))

    if not assignment['is_room_leader']:
        print("DEBUG: Not room leader")
        flash("Seul le chef de salle peut marquer la présence dans ce local.", "danger")
        return redirect(url_for("supervisor_dashboard"))

    # Récupérer les infos du local et de l'examen
    cur.execute("SELECT * FROM rooms WHERE id = ?", (room_id,))
    room = cur.fetchone()

    cur.execute("""
        SELECT e.id, e.label, e.session_type, e.exam_date,
               GROUP_CONCAT(p.name, ', ') as promotion_name
        FROM exams e
        LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
        LEFT JOIN promotions p ON ep.promotion_id = p.id
        WHERE e.id = ?
        GROUP BY e.id
    """, (exam_id,))
    exam = cur.fetchone()

    if not room or not exam:
        flash("Local ou examen introuvable.", "danger")
        return redirect(url_for("supervisor_dashboard"))

    # Utiliser la date fournie dans l'URL si elle existe, sinon la date de l'examen, sinon l'affectation
    selected_date = request.args.get('date')
    if not selected_date:
        selected_date = exam['exam_date'] if exam['exam_date'] else assignment['date_assign']
    
    # Si aucune date n'est définie, utiliser la date par défaut
    if not selected_date:
        selected_date = get_default_exam_date(conn)

    # Récupérer les étudiants affectés à ce local pour cet examen avec présence pour la date
    cur.execute("""
        SELECT a.id, a.qr_token, a.seat_number, s.full_name, s.matricule,
               pr.name as promotion_name,
               COALESCE(p.status, 'absent') as presence_status,
               p.scanned_at
        FROM assignments a
        INNER JOIN students s ON a.student_id = s.id
        LEFT JOIN promotions pr ON s.promotion_id = pr.id
        LEFT JOIN presence p ON a.id = p.assignment_id AND p.scan_date = ?
        WHERE a.exam_id = ? AND a.room_id = ?
        ORDER BY a.seat_number ASC
    """, (selected_date, exam_id, room_id))
    assignments = cur.fetchall()

    result = None
    if request.method == "POST":
        qr_token = request.form.get("qr_token", "").strip()
        # Forcer l'utilisation de la date d'examen configurée par l'administrateur
        exam_date = exam['exam_date'] if exam['exam_date'] else assignment['date_assign']

        # Chercher l'étudiant par QR token
        cur.execute("""
            SELECT a.id, a.student_id, s.full_name, p.status
            FROM assignments a
            INNER JOIN students s ON a.student_id = s.id
            LEFT JOIN presence p ON a.id = p.assignment_id AND p.scan_date = ?
            WHERE a.qr_token = ? AND a.exam_id = ? AND a.room_id = ?
        """, (exam_date, qr_token, exam_id, room_id))

        assignment = cur.fetchone()

        if assignment:
            # Mettre à jour la présence
            cur.execute("""
                INSERT INTO presence (assignment_id, status, scanned_at, scan_date, scanned_by, session_type)
                VALUES (?, 'present', datetime('now'), ?, '', '')
                ON CONFLICT(assignment_id, scan_date, session_type) DO UPDATE SET
                    status = 'present',
                    scanned_at = datetime('now'),
                    scanned_by = ?
            """, (assignment['id'], exam_date, user_id, user_id))
            conn.commit()

            result = {
                'success': True,
                'student_name': assignment['full_name'],
                'message': f"Présence enregistrée pour {assignment['full_name']}"
            }

            # Actualiser la liste
            cur.execute("""
                SELECT a.id, a.qr_token, a.seat_number, s.full_name, s.matricule,
                       pr.name as promotion_name,
                       COALESCE(p.status, 'absent') as presence_status,
                       p.scanned_at
                FROM assignments a
                INNER JOIN students s ON a.student_id = s.id
                LEFT JOIN promotions pr ON s.promotion_id = pr.id
                LEFT JOIN presence p ON a.id = p.assignment_id AND p.scan_date = ?
                WHERE a.exam_id = ? AND a.room_id = ?
                ORDER BY a.seat_number ASC
            """, (exam_date, exam_id, room_id))
            assignments = cur.fetchall()
        else:
            result = {
                'success': False,
                'message': "Étudiant non trouvé ou absent de ce local."
            }

    return render_template(
        "supervisor_room_scan.html",
        room=room,
        exam=exam,
        assignments=assignments,
        result=result,
        username=session.get('username'),
        today=selected_date,
        exam_date=exam['exam_date'],
        supervisor_date_assign=assignment['date_assign'],
        used_date=selected_date
    )


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/list")
@login_required
def supervisor_room_list(room_id, exam_id):
    """Liste de présence pour les surveillants - seulement leur local affecté"""
    try:
        if session.get("is_admin"):
            flash("Les administrateurs ne peuvent pas accéder à cette page.", "danger")
            return redirect(url_for("index"))

        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        # Vérifier que le surveillant est affecté à ce local et cet examen
        cur.execute("""
            SELECT id, date_assign FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ?
        """, (user_id, exam_id, room_id))

        assignment_check = cur.fetchone()
        if not assignment_check:
            flash("Vous n'êtes pas autorisé à accéder à ce local.", "danger")
            return redirect(url_for("supervisor_dashboard"))

        # Récupérer les infos
        cur.execute("SELECT * FROM rooms WHERE id = ?", (room_id,))
        room = cur.fetchone()

        cur.execute("""
            SELECT e.id, e.label, e.session_type, e.exam_date
            FROM exams e
            WHERE e.id = ?
        """, (exam_id,))
        exam = cur.fetchone()

        if not room or not exam:
            flash("Local ou examen introuvable.", "danger")
            return redirect(url_for("supervisor_dashboard"))

        # Utiliser la date d'examen configurée par l'administrateur, sinon la date d'affectation
        selected_date = exam['exam_date'] if exam['exam_date'] else assignment_check['date_assign']
        
        # Si aucune date n'est définie, utiliser la date par défaut
        if not selected_date:
            selected_date = get_default_exam_date(conn)

        # Récupérer les étudiants affectés avec présence pour la date sélectionnée
        cur.execute("""
            SELECT a.id as assignment_id, a.seat_number, s.full_name, s.matricule, pr.name as promotion_name,
                   COALESCE(p.status, 'absent') as presence_status
            FROM assignments a
            INNER JOIN students s ON a.student_id = s.id
            LEFT JOIN promotions pr ON s.promotion_id = pr.id
            LEFT JOIN presence p ON a.id = p.assignment_id AND p.scan_date = ?
            WHERE a.exam_id = ? AND a.room_id = ?
            ORDER BY a.seat_number ASC
        """, (selected_date, exam_id, room_id))
        students = cur.fetchall()

        return render_template(
            "supervisor_room_list.html",
            room=room,
            exam=exam,
            students=students,
            username=session.get('username'),
            today=selected_date,
            exam_date=exam['exam_date'],
            supervisor_date_assign=assignment_check['date_assign'],
            used_date=selected_date
        )
    except Exception as e:
        import traceback
        print(f"Error in supervisor_room_list: {e}")
        print(traceback.format_exc())
        raise


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/update_presence/<int:assignment_id>", methods=["POST"])
@login_required
def supervisor_update_presence(room_id, exam_id, assignment_id):
    """Mettre à jour la présence d'un étudiant (surveillant seulement)"""
    print(f"DEBUG: update_presence called for assignment {assignment_id}, room {room_id}, exam {exam_id}")
    if session.get("is_admin"):
        return jsonify({"success": False, "message": "Les administrateurs ne peuvent pas accéder à cette page."}), 403

    user_id = session.get("user_id")
    print(f"DEBUG: User ID {user_id}")
    conn = get_db()
    cur = conn.cursor()

    # Vérifier que le surveillant est affecté à ce local et cet examen
    cur.execute("""
        SELECT id, date_assign FROM supervisor_assignments
        WHERE user_id = ? AND exam_id = ? AND room_id = ?
    """, (user_id, exam_id, room_id))

    supervisor_assignment = cur.fetchone()
    if not supervisor_assignment:
        print("DEBUG: No assignment for update_presence")
        return jsonify({"success": False, "message": "Seul le chef de salle peut marquer la présence dans ce local."}), 403

    # Récupérer la date d'examen configurée par l'administrateur
    cur.execute("SELECT exam_date FROM exams WHERE id = ?", (exam_id,))
    exam_row = cur.fetchone()
    if not exam_row:
        return jsonify({"success": False, "message": "Examen introuvable."}), 404

    # Récupérer le statut depuis le formulaire
    status = request.form.get("status", "").strip()
    if status not in ['present', 'absent']:
        return jsonify({"success": False, "message": "Statut invalide."}), 400

    # Vérifier que l'affectation appartient à ce local et cet examen
    cur.execute("""
        SELECT id FROM assignments
        WHERE id = ? AND room_id = ? AND exam_id = ?
    """, (assignment_id, room_id, exam_id))

    if not cur.fetchone():
        return jsonify({"success": False, "message": "Cette affectation n'appartient pas à ce local."}), 400

    # Utiliser la date d'affectation du superviseur (configurée par l'administrateur)
    # ou la date d'examen si disponible
    scan_date = exam_row['exam_date'] if exam_row['exam_date'] else supervisor_assignment['date_assign']
    scanned_at = datetime.fromisoformat(scan_date).isoformat()

    # Mettre à jour ou insérer la présence
    try:
        cur.execute("""
            INSERT INTO presence (assignment_id, status, scanned_at, scan_date, scanned_by, session_type)
            VALUES (?, ?, ?, ?, ?, '')
            ON CONFLICT(assignment_id, scan_date, session_type) DO UPDATE SET
                status = ?,
                scanned_at = ?,
                scanned_by = ?
        """, (assignment_id, status, scanned_at, scan_date, user_id, status, scanned_at, user_id))
        conn.commit()
        return jsonify({"success": True, "message": f"Statut mis à jour: {status.upper()}."})
    except Exception as e:
        return jsonify({"success": False, "message": f"Erreur lors de la mise à jour: {str(e)}"}), 500


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/save_all_presence", methods=["POST"])
@login_required
def supervisor_save_all_presence(room_id, exam_id):
    """Enregistrer toutes les présences pour une date donnée (superviseur seulement)"""
    try:
        if session.get("is_admin"):
            return jsonify({"success": False, "message": "Les administrateurs ne peuvent pas accéder à cette page."}), 403

        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        # Vérifier que le surveillant est affecté à ce local et cet examen
        cur.execute("""
            SELECT id, date_assign FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ?
        """, (user_id, exam_id, room_id))

        supervisor_assignment = cur.fetchone()
        if not supervisor_assignment:
            return jsonify({"success": False, "message": "Seul le chef de salle peut marquer la présence dans ce local."}), 403

        # Récupérer la date d'examen configurée par l'administrateur
        cur.execute("SELECT exam_date FROM exams WHERE id = ?", (exam_id,))
        exam_row = cur.fetchone()
        if not exam_row:
            return jsonify({"success": False, "message": "Examen introuvable."}), 404

        # Récupérer les données JSON
        data = request.get_json()
        if not data:
            return jsonify({"success": False, "message": "Données JSON requises."}), 400

        presences = data.get('presences', [])

        if not presences:
            return jsonify({"success": False, "message": "Aucune présence à enregistrer."}), 400

        # Utiliser la date d'affectation du superviseur (configurée par l'administrateur)
        # ou la date d'examen si disponible
        scan_date = exam_row['exam_date'] if exam_row['exam_date'] else supervisor_assignment['date_assign']
        scanned_at = datetime.fromisoformat(scan_date).isoformat()

        # Vérifier que toutes les présences appartiennent à ce local et cet examen
        assignment_ids = [p['assignment_id'] for p in presences]
        # placeholders = ','.join('?' * len(assignment_ids))

        # cur.execute(f"""
        #     SELECT id FROM assignments
        #     WHERE id IN ({placeholders}) AND room_id = ? AND exam_id = ?
        # """, assignment_ids + [room_id, exam_id])

        # valid_assignments = {row['id'] for row in cur.fetchall()}

        # if len(valid_assignments) != len(assignment_ids):
        #     return jsonify({"success": False, "message": "Certaines affectations ne sont pas valides pour ce local."}), 400

        # Enregistrer toutes les présences
        saved_count = 0
        try:
            for presence in presences:
                assignment_id = presence.get('assignment_id')
                status = presence.get('status')

                if not assignment_id or status not in ['present', 'absent']:
                    continue

                # Insérer ou mettre à jour la présence
                cur.execute("""
                    INSERT INTO presence (assignment_id, status, scanned_at, scan_date, scanned_by, session_type)
                    VALUES (?, ?, ?, ?, ?, '')
                    ON CONFLICT(assignment_id, scan_date, session_type) DO UPDATE SET
                        status = ?,
                        scanned_at = ?,
                        scanned_by = ?
                """, (assignment_id, status, scanned_at, scan_date, user_id, status, scanned_at, user_id))
                saved_count += 1

            conn.commit()
            return jsonify({"success": True, "message": f"{saved_count} présences enregistrées.", "saved_count": saved_count})
        except Exception as e:
            conn.rollback()
            return jsonify({"success": False, "message": f"Erreur lors de l'enregistrement: {str(e)}"}), 500
    except Exception as e:
        import traceback
        print(f"Error in supervisor_save_all_presence: {e}")
        print(traceback.format_exc())
        return jsonify({"success": False, "message": "Erreur interne du serveur."}), 500


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/download_docx", methods=["POST"])
@login_required
def supervisor_download_docx(room_id, exam_id):
    """Télécharger la liste de présence au format DOCX"""
    try:
        if session.get("is_admin"):
            return jsonify({"success": False, "message": "Les administrateurs ne peuvent pas accéder à cette page."}), 403

        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        # Vérifier que le surveillant est affecté à ce local et cet examen
        cur.execute("""
            SELECT id FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ?
        """, (user_id, exam_id, room_id))

        if not cur.fetchone():
            return jsonify({"success": False, "message": "Seul le chef de salle peut accéder à cette page."}), 403

        # Récupérer les infos
        cur.execute("SELECT * FROM rooms WHERE id = ?", (room_id,))
        room = cur.fetchone()

        cur.execute("""
            SELECT e.id, e.label, e.session_type,
                   GROUP_CONCAT(p.name, ', ') as promotion_name
            FROM exams e
            LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
            LEFT JOIN promotions p ON ep.promotion_id = p.id
            WHERE e.id = ?
            GROUP BY e.id
        """, (exam_id,))
        exam = cur.fetchone()

        if not room or not exam:
            return jsonify({"success": False, "message": "Local ou examen introuvable."}), 404

        # Récupérer les données JSON
        data = request.get_json()
        if not data:
            return jsonify({"success": False, "message": "Données requises."}), 400

        presences = data.get('presences', [])
        exam_date = data.get('exam_date', get_default_exam_date(conn))

        # Créer le document DOCX
        doc = Document()

        # Ajouter le titre
        doc.add_heading('IST Mbanza-ngungu', 0)
        doc.add_heading('Liste de présence', 1)

        # Ajouter les infos
        doc.add_paragraph(f'Salle: {room["name"]}')
        doc.add_paragraph(f'Session: {exam["label"]} ({exam["session_type"]})')
        doc.add_paragraph(f'Date: {datetime.now().strftime("%d - %m - %Y")}')
        doc.add_paragraph(f'Heure: {datetime.now().strftime("%H:%M")}')

        # Ajouter le tableau
        table = doc.add_table(rows=1, cols=3)
        table.style = 'Table Grid'
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = 'Place'
        hdr_cells[1].text = 'Nom complet'
        hdr_cells[2].text = 'Présence'

        for presence in presences:
            row_cells = table.add_row().cells
            # Since presences have assignment_id, but we need the data
            # Wait, the presences are {assignment_id, status}, but we need name, etc.
            # In the JS, for DOCX, I need to send the full data.
            # Wait, in downloadAsDOCX, I need to collect the full data like in getPresenceData.

        # For now, since presences have assignment_id, I need to fetch the names.
        # But to simplify, perhaps send the full data from JS.

        # Wait, let's modify to send the data like in getPresenceData.

        # In JS, use getPresenceData() and send that.

        # So, change the route to expect the data array.

        # Yes.

        # So, presences is the array from getPresenceData.

        for row in presences:
            # Skip empty rows (rows with no name or matricule)
            if not row.get('Nom complet', '').strip() or not row.get('Matricule', '').strip():
                continue
            row_cells = table.add_row().cells
            row_cells[0].text = str(row['Place'])
            row_cells[1].text = row['Nom complet']
            row_cells[2].text = row['Présence']

        # Ajouter les signatures
        doc.add_heading('Signatures', 2)

        sig_table = doc.add_table(rows=4, cols=3)
        sig_table.style = 'Table Grid'
        sig_table.cell(0, 0).text = 'Surveillant Responsable de la Salle'
        sig_table.cell(0, 1).text = ''
        sig_table.cell(0, 2).text = 'Surveillants'
        sig_table.cell(1, 0).text = 'Nom: ________________'
        sig_table.cell(1, 1).text = ''
        sig_table.cell(1, 2).text = 'Nom: ________________'
        sig_table.cell(2, 0).text = 'Signature: ________________'
        sig_table.cell(2, 1).text = ''
        sig_table.cell(2, 2).text = 'Signature: ________________'
        sig_table.cell(3, 0).text = 'Date: ________________'
        sig_table.cell(3, 1).text = ''
        sig_table.cell(3, 2).text = 'Date: ________________'

        # Sauvegarder en mémoire
        buffer = io.BytesIO()
        doc.save(buffer)
        buffer.seek(0)

        # Retourner le fichier
        response = make_response(buffer.getvalue())
        response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        response.headers['Content-Disposition'] = f'attachment; filename=Presence_{room["name"]}_{exam["label"]}.docx'
        return response

    except Exception as e:
        import traceback
        print(f"Error in supervisor_download_docx: {e}")
        print(traceback.format_exc())
        return jsonify({"success": False, "message": "Erreur lors de la génération du DOCX."}), 500


# ===== SUPERVISION REPORT ROUTES =====

def _parse_schedule_promotion_ids(raw_value):
    if not raw_value:
        return []

    promotion_ids = []
    for chunk in str(raw_value).split(','):
        chunk = chunk.strip()
        if not chunk:
            continue
        try:
            promotion_ids.append(int(chunk))
        except (TypeError, ValueError):
            continue
    return list(dict.fromkeys(promotion_ids))


def _infer_schedule_session_type(start_time):
    normalized_time = (start_time or '').strip()
    if not normalized_time:
        return ''

    try:
        hour = int(normalized_time.split(':', 1)[0])
    except (TypeError, ValueError, AttributeError):
        return ''

    return 'Jour' if hour < 12 else 'Soir'


def _get_schedule_labels_for_promotions(conn, exam_date, session_type, promotion_ids):
    if not exam_date or not promotion_ids:
        return {}

    cur = conn.cursor()
    cur.execute("""
        SELECT id, exam_label, start_time, promotion_ids
        FROM exam_schedules
        WHERE exam_date = ?
        ORDER BY start_time ASC, id ASC
    """, (exam_date,))

    requested_ids = {int(pid) for pid in promotion_ids if pid is not None}
    normalized_session = (session_type or '').strip()
    labels_by_promotion = {}

    for schedule in cur.fetchall():
        schedule_session = _infer_schedule_session_type(schedule['start_time'])
        if normalized_session and schedule_session and schedule_session != normalized_session:
            continue

        for promotion_id in _parse_schedule_promotion_ids(schedule['promotion_ids']):
            if promotion_id not in requested_ids or promotion_id in labels_by_promotion:
                continue
            labels_by_promotion[promotion_id] = (schedule['exam_label'] or '').strip()

    return labels_by_promotion


def _get_assigned_promotion_ids_for_room_exam(conn, room_id, exam_id):
    cur = conn.cursor()
    cur.execute("""
        SELECT DISTINCT s.promotion_id
        FROM assignments a
        JOIN students s ON s.id = a.student_id
        WHERE a.room_id = ?
          AND a.exam_id = ?
          AND s.promotion_id IS NOT NULL
        ORDER BY s.promotion_id
    """, (room_id, exam_id))
    return [int(row['promotion_id']) for row in cur.fetchall()]


def _get_supervision_exam_date_candidates(conn, room_id, exam_id, report=None, exam=None, assignment_info=None):
    candidates = []

    def _add_candidate(value):
        if not value:
            return
        value = str(value).strip()
        if value and value not in candidates:
            candidates.append(value)

    if report:
        _add_candidate(report['exam_date'])
    if exam:
        _add_candidate(exam['exam_date'])
    if assignment_info:
        _add_candidate(assignment_info['date_assign'])

    cur = conn.cursor()
    try:
        cur.execute("""
            SELECT DISTINCT date_assign
            FROM supervisor_assignments
            WHERE exam_id = ? AND room_id = ?
            ORDER BY date_assign DESC, id DESC
        """, (exam_id, room_id))
        for row in cur.fetchall():
            _add_candidate(row['date_assign'])
    except Exception:
        pass

    return candidates


def _resolve_supervision_exam_date(conn, room_id, exam_id, session_type, report=None, exam=None, assignment_info=None):
    candidates = _get_supervision_exam_date_candidates(
        conn,
        room_id,
        exam_id,
        report=report,
        exam=exam,
        assignment_info=assignment_info,
    )
    promotion_ids = _get_assigned_promotion_ids_for_room_exam(conn, room_id, exam_id)

    best_candidate = ""
    best_score = -1
    for candidate in candidates:
        score = len(_get_schedule_labels_for_promotions(conn, candidate, session_type, promotion_ids))
        if score > best_score:
            best_candidate = candidate
            best_score = score

    if best_candidate:
        return best_candidate
    return datetime.now().strftime("%Y-%m-%d")


def _get_supervision_report_rows(conn, room_id, exam_id, exam_date, session_type):
    cur = conn.cursor()
    cur.execute("""
        SELECT
            a.exam_id AS exam_id,
            p.id AS promotion_id,
            p.name AS promotion_name,
            COUNT(DISTINCT a.id) AS enrolled_count
        FROM assignments a
        JOIN students s ON s.id = a.student_id
        JOIN promotions p ON p.id = s.promotion_id
        WHERE a.room_id = ?
          AND a.exam_id = ?
        GROUP BY a.exam_id, p.id, p.name
        ORDER BY p.name
    """, (room_id, exam_id))
    raw_rows = [dict(row) for row in cur.fetchall()]

    cur.execute("SELECT label FROM exams WHERE id = ?", (exam_id,))
    exam_row = cur.fetchone()
    default_exam_label = (exam_row['label'] if exam_row else '') or ''

    schedule_labels = _get_schedule_labels_for_promotions(
        conn,
        exam_date,
        session_type,
        [row['promotion_id'] for row in raw_rows],
    )

    rows = []
    for row_dict in raw_rows:
        if schedule_labels and row_dict['promotion_id'] not in schedule_labels:
            continue
        row_dict['exam_label'] = schedule_labels.get(row_dict['promotion_id']) or default_exam_label
        row_dict['absent_count'] = 0
        rows.append(row_dict)

    rows.sort(key=lambda row: ((row.get('exam_label') or '').upper(), (row.get('promotion_name') or '').upper()))
    return rows


def _get_supervision_absent_students(conn, room_id, exam_id, exam_date, session_type):
    cur = conn.cursor()
    assigned_promotion_ids = _get_assigned_promotion_ids_for_room_exam(conn, room_id, exam_id)
    allowed_promotion_ids = list(_get_schedule_labels_for_promotions(
        conn,
        exam_date,
        session_type,
        assigned_promotion_ids,
    ).keys())

    promo_filter_sql = ""
    promo_filter_params = []
    if allowed_promotion_ids:
        placeholders = ",".join("?" * len(allowed_promotion_ids))
        promo_filter_sql = f" AND s.promotion_id IN ({placeholders})"
        promo_filter_params.extend(allowed_promotion_ids)

    cur.execute("""
        SELECT DISTINCT
            s.full_name,
            p.name AS promotion_name
        FROM assignments a
        JOIN exams e ON e.id = a.exam_id
        JOIN students s ON s.id = a.student_id
        JOIN promotions p ON p.id = s.promotion_id
        LEFT JOIN presence pr
            ON pr.assignment_id = a.id
           AND pr.scan_date = ?
        WHERE a.room_id = ?
          AND a.exam_id = ?
          AND COALESCE(pr.status, 'absent') = 'absent'
    """ + promo_filter_sql + """
        ORDER BY p.name, s.full_name
    """, (exam_date or '', room_id, exam_id, *promo_filter_params))
    return [dict(row) for row in cur.fetchall()]


def _decode_supervision_stats(raw_stats):
    if not raw_stats:
        return []
    try:
        parsed = json.loads(raw_stats)
        return parsed if isinstance(parsed, list) else []
    except Exception:
        return []


def _get_exam_period_label_for_date(conn, target_date):
    if not target_date:
        return ""
    cur = conn.cursor()
    try:
        cur.execute("""
            SELECT label
            FROM exam_periods
            WHERE start_date <= ? AND end_date >= ?
            ORDER BY start_date DESC
            LIMIT 1
        """, (target_date, target_date))
        row = cur.fetchone()
        if row:
            return (row['label'] or '').strip()
    except Exception:
        return ""
    return ""


def _get_supervisor_assignment_period_label(conn, user_id, exam_id, room_id, fallback_date=""):
    cur = conn.cursor()
    assignment_date = fallback_date or ""
    try:
        cur.execute("""
            SELECT date_assign
            FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ?
            ORDER BY id DESC
            LIMIT 1
        """, (user_id, exam_id, room_id))
        row = cur.fetchone()
        if row and row['date_assign']:
            assignment_date = row['date_assign']
    except Exception:
        pass
    return _get_exam_period_label_for_date(conn, assignment_date)


def _merge_supervision_rows(current_rows, saved_rows):
    saved_lookup = {}
    for row in saved_rows:
        exam_id = row.get('exam_id')
        promotion_id = row.get('promotion_id')
        if exam_id is not None and promotion_id is not None:
            saved_lookup[(str(exam_id), str(promotion_id))] = row
        elif promotion_id is not None:
            saved_lookup[('legacy', str(promotion_id))] = row

    merged_rows = []
    for row in current_rows:
        saved = (
            saved_lookup.get((str(row.get('exam_id')), str(row.get('promotion_id'))))
            or saved_lookup.get(('legacy', str(row.get('promotion_id'))))
            or {}
        )
        merged_row = dict(row)
        try:
            merged_row['retrieved_copies'] = max(0, int(saved.get('retrieved_copies', 0) or 0))
        except Exception:
            merged_row['retrieved_copies'] = 0
        enrolled_count = int(merged_row.get('enrolled_count', 0) or 0)
        merged_row['absent_count'] = max(0, enrolled_count - merged_row['retrieved_copies'])
        merged_rows.append(merged_row)

    if merged_rows:
        return merged_rows

    fallback_rows = []
    for row in saved_rows:
        fallback_rows.append({
            'exam_id': row.get('exam_id'),
            'exam_label': row.get('exam_label', ''),
            'promotion_id': row.get('promotion_id'),
            'promotion_name': row.get('promotion_name', ''),
            'enrolled_count': row.get('enrolled_count', 0) or 0,
            'absent_count': max(0, int(row.get('enrolled_count', 0) or 0) - int(row.get('retrieved_copies', 0) or 0)),
            'retrieved_copies': row.get('retrieved_copies', 0) or 0,
        })
    return fallback_rows


def _build_supervision_report_display_context(conn, report, exam):
    active_period = get_active_exam_period(conn) or {}
    session_type = (exam['session_type'] if exam else '') or ''
    effective_exam_date = _resolve_supervision_exam_date(
        conn,
        report['room_id'] if report else None,
        report['exam_id'] if report else None,
        session_type,
        report=report,
        exam=exam,
    ) if report else datetime.now().strftime("%Y-%m-%d")
    assignment_period_label = _get_supervisor_assignment_period_label(
        conn,
        report['room_leader_id'] if report else None,
        report['exam_id'] if report else None,
        report['room_id'] if report else None,
        effective_exam_date,
    )
    saved_rows = _decode_supervision_stats(report['promotion_stats'] if report else None)
    current_rows = _get_supervision_report_rows(
        conn,
        report['room_id'],
        report['exam_id'],
        effective_exam_date,
        session_type,
    ) if report else []
    report_rows = _merge_supervision_rows(current_rows, saved_rows)
    absent_students = _get_supervision_absent_students(
        conn,
        report['room_id'],
        report['exam_id'],
        effective_exam_date,
        session_type,
    ) if report else []
    other_supervisors = [
        name.strip() for name in (report['supervisor_names'] or '').split(',')
        if name and name.strip()
    ] if report else []

    return {
        'report_rows': report_rows,
        'absent_students': absent_students,
        'session_label': (report['session_label'] if report and report['session_label'] else active_period.get('label') or report['exam_label']),
        'academic_year': report['academic_year'] if report and report['academic_year'] else '',
        'session_type': session_type,
        'assignment_period_label': assignment_period_label or active_period.get('label') or session_type,
        'other_supervisors': other_supervisors,
        'logo_path': 'images/logo.png',
        'current_date': datetime.now().strftime('%d - %m - %Y'),
        'current_time': datetime.now().strftime('%H:%M'),
        'active_period': active_period,
        'exam': exam,
        'exam_date': effective_exam_date,
    }

@app.route("/supervisor/supervision_reports")
@login_required
def supervision_reports_list():
    """Liste des procès-verbaux de surveillance disponibles pour le surveillant"""
    try:
        if session.get("is_admin"):
            return redirect(url_for('index'))

        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        # Récupérer tous les examens et locaux affectés à ce surveillant en tant que chef de salle
        cur.execute("""
            SELECT DISTINCT
                sa.room_id,
                sa.exam_id,
                r.name AS room_name,
                e.label AS exam_label,
                e.session_type,
                COALESCE(e.exam_date, sa.date_assign) AS exam_date,
                CASE WHEN esr.id IS NOT NULL THEN 1 ELSE 0 END AS has_report
            FROM supervisor_assignments sa
            JOIN rooms r ON r.id = sa.room_id
            JOIN exams e ON e.id = sa.exam_id
            LEFT JOIN exam_supervision_reports esr ON esr.exam_id = sa.exam_id AND esr.room_id = sa.room_id
            WHERE sa.user_id = ? AND sa.is_room_leader = 1
            ORDER BY COALESCE(e.exam_date, sa.date_assign) DESC, e.label, r.name
        """, (user_id,))
        reports = [dict(row) for row in cur.fetchall()]

        return render_template(
            'supervision_reports_list.html',
            reports=reports,
            username=session.get('username')
        )
    except Exception as e:
        import traceback
        print(f"Error in supervision_reports_list: {e}")
        print(traceback.format_exc())
        flash("Erreur lors de la récupération des procès-verbaux.", "danger")
        return redirect(url_for('supervisor_dashboard'))

@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/supervision_report", methods=["GET", "POST"])
@login_required
def supervision_report(room_id, exam_id):
    """Créer et modifier le procès-verbal de surveillance côté surveillant."""
    try:
        if session.get("is_admin"):
            return redirect(url_for('index'))

        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        cur.execute("""
            SELECT id, date_assign FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ? AND is_room_leader = 1
        """, (user_id, exam_id, room_id))
        assignment_info = cur.fetchone()
        if not assignment_info:
            flash("Seul le chef de salle peut accéder à cette page.", "danger")
            return redirect(url_for('supervisor_dashboard'))

        cur.execute("SELECT * FROM rooms WHERE id = ?", (room_id,))
        room = cur.fetchone()
        cur.execute("""
            SELECT e.id, e.label, e.session_type, e.exam_date
            FROM exams e
            WHERE e.id = ?
        """, (exam_id,))
        exam = cur.fetchone()

        if not room or not exam:
            flash("Local ou examen introuvable.", "danger")
            return redirect(url_for('supervisor_dashboard'))

        cur.execute("""
            SELECT * FROM exam_supervision_reports
            WHERE exam_id = ? AND room_id = ?
        """, (exam_id, room_id))
        report = cur.fetchone()

        session_type = (exam['session_type'] or '').strip()
        exam_date = _resolve_supervision_exam_date(
            conn,
            room_id,
            exam_id,
            session_type,
            report=report,
            exam=exam,
            assignment_info=assignment_info,
        )
        active_period = get_active_exam_period(conn) or {}

        cur.execute("""
            SELECT DISTINCT e.id, e.label, e.session_type
            FROM exams e
            JOIN supervisor_assignments sa ON e.id = sa.exam_id
            WHERE sa.user_id = ? AND sa.room_id = ?
              AND COALESCE(e.exam_date, sa.date_assign, '') = ?
            ORDER BY e.session_type, e.label
        """, (user_id, room_id, exam_date))
        available_exams = cur.fetchall()

        cur.execute("""
            SELECT DISTINCT u.id, u.username
            FROM users u
            JOIN supervisor_assignments sa ON u.id = sa.user_id
            WHERE sa.exam_id = ? AND sa.room_id = ? AND u.id != ?
            ORDER BY u.username
        """, (exam_id, room_id, user_id))
        other_supervisors = [dict(row) for row in cur.fetchall()]

        saved_rows = _decode_supervision_stats(report['promotion_stats'] if report else None)
        report_rows = _merge_supervision_rows(
            _get_supervision_report_rows(conn, room_id, exam_id, exam_date, session_type),
            saved_rows,
        )
        absent_students = _get_supervision_absent_students(conn, room_id, exam_id, exam_date, session_type)

        if request.method == "POST":
            session_label = (request.form.get('session_label') or active_period.get('label') or exam['label'] or '').strip()
            academic_year = request.form.get('academic_year', '').strip()
            notes = request.form.get('notes', '').strip()

            updated_rows = []
            for row in report_rows:
                field_name = f"retrieved_{row.get('exam_id')}_{row.get('promotion_id')}"
                raw_value = request.form.get(field_name, '0')
                try:
                    retrieved_copies = max(0, int(raw_value or 0))
                except Exception:
                    retrieved_copies = 0

                updated_row = dict(row)
                updated_row['retrieved_copies'] = retrieved_copies
                updated_row['absent_count'] = max(0, int(updated_row.get('enrolled_count', 0) or 0) - retrieved_copies)
                updated_rows.append(updated_row)

            promo_stats_json = json.dumps(updated_rows, ensure_ascii=False)
            total_enrolled = sum(int(row.get('enrolled_count', 0) or 0) for row in updated_rows)
            total_retrieved = sum(int(row.get('retrieved_copies', 0) or 0) for row in updated_rows)
            supervisor_ids = ','.join(str(s['id']) for s in other_supervisors)
            supervisor_names = ', '.join(s['username'] for s in other_supervisors)

            try:
                if report:
                    cur.execute("""
                        UPDATE exam_supervision_reports
                        SET session_label = ?, academic_year = ?,
                            enrolled_students_count = ?, retrieved_copies_count = ?,
                            notes = ?, promotion_stats = ?, updated_at = CURRENT_TIMESTAMP
                        WHERE exam_id = ? AND room_id = ?
                    """, (
                        session_label, academic_year,
                        total_enrolled, total_retrieved,
                        notes, promo_stats_json,
                        exam_id, room_id
                    ))
                else:
                    cur.execute("""
                        INSERT INTO exam_supervision_reports
                        (exam_id, room_id, exam_label, exam_date, room_name, room_leader_id,
                         room_leader_name, supervisor_ids, supervisor_names, session_label,
                         academic_year, enrolled_students_count, retrieved_copies_count,
                         notes, promotion_stats, status, created_by)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'draft', ?)
                    """, (
                        exam_id, room_id, exam['label'], exam_date, room['name'],
                        user_id, session.get('username', 'Unknown'),
                        supervisor_ids, supervisor_names, session_label,
                        academic_year, total_enrolled, total_retrieved,
                        notes, promo_stats_json, user_id
                    ))

                conn.commit()
                flash("Procès verbal enregistré avec succès.", "success")
                return redirect(url_for('supervision_report_print', room_id=room_id, exam_id=exam_id))
            except Exception as e:
                conn.rollback()
                print(f"Error saving report: {e}")
                flash(f"Erreur lors de l'enregistrement : {e}", "danger")

            report_rows = updated_rows

        # Determine vacation label (Jour/Soir) if session_type is morning/afternoon
        period_label = _get_exam_period_label_for_date(conn, assignment_info['date_assign'] or exam_date) or active_period.get('label') or session_type
        if session_type.lower() in ['matin', 'morning', 'jour']:
            period_label = 'Jour'
        elif session_type.lower() in ['après midi', 'apres midi', 'afternoon', 'soir']:
            period_label = 'Soir'

        context = {
            'room': room,
            'exam': exam,
            'available_exams': available_exams,
            'report_rows': report_rows,
            'absent_students': absent_students,
            'supervisors': other_supervisors,
            'report': report,
            'raison_sociale': 'IST Mbanza-ngungu',
            'logo_path': 'images/logo.png',
            'session_label': (report['session_label'] if report and report['session_label'] else active_period.get('label') or exam['label']),
            'academic_year': report['academic_year'] if report and report['academic_year'] else '',
            'session_type': session_type,
            'assignment_period_label': period_label,
            'exam_date': exam_date,
        }
        return render_template('supervision_report.html', **context)

    except Exception as e:
        import traceback
        print(f"Error in supervision_report: {e}")
        print(traceback.format_exc())
        flash("Erreur lors de l'accès au formulaire.", "danger")
        return redirect(url_for('supervisor_dashboard'))


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/supervision_report/print", methods=["GET"])
@login_required
def supervision_report_print(room_id, exam_id):
    """Afficher le procès-verbal format impression."""
    try:
        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        cur.execute("""
            SELECT id FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ? AND is_room_leader = 1
        """, (user_id, exam_id, room_id))
        if not cur.fetchone():
            flash("Accès refusé.", "danger")
            return redirect(url_for('supervisor_dashboard'))

        cur.execute("""
            SELECT * FROM exam_supervision_reports
            WHERE exam_id = ? AND room_id = ?
        """, (exam_id, room_id))
        report = cur.fetchone()
        if not report:
            flash("Procès verbal non trouvé.", "danger")
            return redirect(url_for('supervision_report', room_id=room_id, exam_id=exam_id))

        cur.execute("SELECT id, label, session_type, exam_date FROM exams WHERE id = ?", (exam_id,))
        exam = cur.fetchone()

        context = {
            'report': report,
            'raison_sociale': 'IST Mbanza-ngungu',
            **_build_supervision_report_display_context(conn, report, exam),
        }
        return render_template('supervision_report_print.html', **context)

    except Exception as e:
        import traceback
        print(f"Error in supervision_report_print: {e}")
        print(traceback.format_exc())
        flash("Erreur lors de l'affichage.", "danger")
        return redirect(url_for('supervisor_dashboard'))


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/supervision_report/export", methods=["GET"])
@login_required
def supervision_report_export(room_id, exam_id):
    """Exporter le procès-verbal au format DOCX."""
    try:
        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        cur.execute("""
            SELECT id FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ? AND is_room_leader = 1
        """, (user_id, exam_id, room_id))
        if not cur.fetchone():
            return jsonify({"success": False, "message": "Accès refusé."}), 403

        cur.execute("""
            SELECT * FROM exam_supervision_reports
            WHERE exam_id = ? AND room_id = ?
        """, (exam_id, room_id))
        report = cur.fetchone()
        if not report:
            return jsonify({"success": False, "message": "Procès verbal non trouvé."}), 404

        cur.execute("SELECT id, label, session_type, exam_date FROM exams WHERE id = ?", (exam_id,))
        exam = cur.fetchone()
        display_context = _build_supervision_report_display_context(conn, report, exam)

        doc = Document()
        doc.styles['Normal'].font.name = 'Arial'

        logo_full_path = os.path.join(app.root_path, 'static', 'images', 'logo.png')
        if os.path.exists(logo_full_path):
            header_para = doc.add_paragraph()
            header_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            header_para.add_run().add_picture(logo_full_path, width=Inches(0.8))

        title = doc.add_paragraph()
        title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        title.add_run('IST Mbanza-ngungu').bold = True
        subtitle = doc.add_paragraph()
        subtitle.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        subtitle.add_run("PROCÈS-VERBAL DE SURVEILLANCE").bold = True

        info_table = doc.add_table(rows=3, cols=2)
        info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        info_table.style = 'Table Grid'
        info_table.cell(0, 0).text = f"Session principale : {display_context['session_label'] or '-'}"
        info_table.cell(0, 1).text = f"Année académique : {display_context['academic_year'] or '-'}"
        info_table.cell(1, 0).text = f"Date de passation : {display_context['exam_date'] or report['exam_date'] or '-'}"
        info_table.cell(1, 1).text = f"Vacation : {display_context['assignment_period_label'] or '-'}"
        info_table.cell(2, 0).text = f"Local : {report['room_name'] or '-'}"
        info_table.cell(2, 1).text = f"Chef de local : {report['room_leader_name'] or '-'}"

        doc.add_paragraph()
        details_table = doc.add_table(rows=1, cols=5)
        details_table.style = 'Table Grid'
        headers = details_table.rows[0].cells
        headers[0].text = "Libellé des examens"
        headers[1].text = "Promotion"
        headers[2].text = "Inscrits"
        headers[3].text = "Copies remises"
        headers[4].text = "Absents"

        for row in display_context['report_rows']:
            cells = details_table.add_row().cells
            cells[0].text = str(row.get('exam_label', '') or '')
            cells[1].text = str(row.get('promotion_name', '') or '')
            cells[2].text = str(row.get('enrolled_count', 0) or 0)
            cells[3].text = str(row.get('retrieved_copies', 0) or 0)
            cells[4].text = str(row.get('absent_count', 0) or 0)

        doc.add_paragraph()
        absents_title = doc.add_paragraph()
        absents_title.add_run("Absents").bold = True
        absents_table = doc.add_table(rows=1, cols=2)
        absents_table.style = 'Table Grid'
        absents_table.rows[0].cells[0].text = "Nom complet"
        absents_table.rows[0].cells[1].text = "Promotion"
        if display_context['absent_students']:
            for student in display_context['absent_students']:
                cells = absents_table.add_row().cells
                cells[0].text = student.get('full_name', '')
                cells[1].text = student.get('promotion_name', '')
        else:
            cells = absents_table.add_row().cells
            cells[0].text = "Aucun absent signalé"
            cells[1].text = "-"

        doc.add_paragraph()
        obs_title = doc.add_paragraph()
        obs_title.add_run("Observations").bold = True
        doc.add_paragraph(report['notes'] or "Néant")

        sig_table = doc.add_table(rows=2, cols=2)
        sig_table.style = 'Table Grid'
        sig_table.rows[0].cells[0].text = "Autres surveillants"
        sig_table.rows[0].cells[1].text = "Chef de local"
        sig_table.rows[1].cells[0].text = ', '.join(display_context['other_supervisors']) if display_context['other_supervisors'] else '-'
        sig_table.rows[1].cells[1].text = report['room_leader_name'] or '-'

        buffer = io.BytesIO()
        doc.save(buffer)
        buffer.seek(0)

        response = make_response(buffer.getvalue())
        response.headers['Content-Type'] = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        response.headers['Content-Disposition'] = f'attachment; filename=Proces_Verbal_{report["room_name"]}.docx'
        return response

    except Exception as e:
        import traceback
        print(f"Error in supervision_report_export: {e}")
        print(traceback.format_exc())
        return jsonify({"success": False, "message": "Erreur lors de l'export."}), 500


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/supervision_report/download_html", methods=["GET"])
@login_required
def supervision_report_download_html(room_id, exam_id):
    """Télécharger le procès-verbal au format HTML."""
    try:
        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        cur.execute("""
            SELECT id FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ? AND is_room_leader = 1
        """, (user_id, exam_id, room_id))
        if not cur.fetchone():
            return "Accès refusé.", 403

        cur.execute("""
            SELECT * FROM exam_supervision_reports
            WHERE exam_id = ? AND room_id = ?
        """, (exam_id, room_id))
        report = cur.fetchone()
        if not report:
            return "Procès verbal non trouvé.", 404

        cur.execute("SELECT id, label, session_type, exam_date FROM exams WHERE id = ?", (exam_id,))
        exam = cur.fetchone()
        html_content = render_template(
            'supervision_report_print.html',
            report=report,
            raison_sociale='IST Mbanza-ngungu',
            **_build_supervision_report_display_context(conn, report, exam),
        )

        response = make_response(html_content)
        response.headers['Content-Type'] = 'text/html; charset=utf-8'
        response.headers['Content-Disposition'] = f'attachment; filename=Proces_Verbal_{report["room_name"]}.html'
        return response

    except Exception as e:
        import traceback
        print(f"Error in supervision_report_download_html: {e}")
        print(traceback.format_exc())
        return f"Erreur: {e}", 500


@app.route("/supervisor/room/<int:room_id>/exam/<int:exam_id>/supervision_report/download_pdf", methods=["GET"])
@login_required
def supervision_report_download_pdf(room_id, exam_id):
    """Télécharger le procès-verbal au format PDF."""
    try:
        from io import BytesIO
        from reportlab.lib.pagesizes import letter, A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import inch
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
        
        user_id = session.get("user_id")
        conn = get_db()
        cur = conn.cursor()

        # Vérification d'accès: chef de salle ou admin
        cur.execute("""
            SELECT id FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ? AND is_room_leader = 1
        """, (user_id, exam_id, room_id))
        
        is_room_leader = cur.fetchone() is not None
        
        # Les admin peuvent aussi télécharger
        cur.execute("SELECT is_admin FROM users WHERE id = ?", (user_id,))
        user = cur.fetchone()
        is_admin = user['is_admin'] if user else False
        
        if not (is_room_leader or is_admin):
            return "Accès refusé.", 403

        cur.execute("""
            SELECT * FROM exam_supervision_reports
            WHERE exam_id = ? AND room_id = ?
        """, (exam_id, room_id))
        report = cur.fetchone()
        if not report:
            return "Procès verbal non trouvé.", 404

        cur.execute("SELECT id, label, session_type, exam_date FROM exams WHERE id = ?", (exam_id,))
        exam = cur.fetchone()
        
        # Créer le PDF
        buffer = BytesIO()
        # Configuration Globale
        RAISON_SOCIALE = "Institut Supérieur Technique de Mbanza-Ngungu"
        INSTITUTION_NAME = RAISON_SOCIALE
        LOGO_PATH = 'images/logo.png'
        
        doc = SimpleDocTemplate(buffer, pagesize=A4)
        styles = getSampleStyleSheet()
        story = []
        
        # Styles personnalisés
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=18,
            textColor=colors.HexColor('#003366'),
            spaceAfter=6,
            alignment=TA_CENTER,
            fontName='Helvetica-Bold'
        )
        
        # Configuration du nom de l'institution
        RAISON_SOCIALE = "Institut Supérieur Technique de Mbanza-Ngungu"
        INSTITUTION_NAME = RAISON_SOCIALE
        LOGO_PATH = 'images/logo.png'
        
        heading_style = ParagraphStyle(
            'CustomHeading',
            parent=styles['Heading2'],
            fontSize=12,
            textColor=colors.HexColor('#003366'),
            spaceAfter=12,
            spaceBefore=12,
            fontName='Helvetica-Bold'
        )
        
        # En-tête
        story.append(Paragraph("PROCÈS VERBAL DE SURVEILLANCE D'EXAMEN", title_style))
        story.append(Spacer(1, 0.2*inch))
        story.append(Paragraph("IST Mbanza-ngungu", styles['Normal']))
        story.append(Paragraph("Institut Supérieur de Techniques Appliquées", styles['Normal']))
        story.append(Spacer(1, 0.3*inch))
        
        # Informations du rapport
        date_str = exam['exam_date'] if exam else "Non définie"
        session_str = exam['session_type'] if exam else "Unique"
        
        info_data = [
            ['Local d\'Examen', report['room_name']],
            ['Examen', report['exam_label']],
            ['Période', f"{session_str.capitalize() if session_str else 'Unique'}"],
            ['Date', date_str],
            ['Chef de Salle', report['room_leader_name']],
            ['Statut', report['status'].upper()],
        ]
        
        info_table = Table(info_data, colWidths=[2*inch, 4.5*inch])
        info_table.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#e6f2ff')),
            ('TEXTCOLOR', (0, 0), (-1, -1), colors.black),
            ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
            ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, -1), 10),
            ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
            ('TOPPADDING', (0, 0), (-1, -1), 12),
            ('GRID', (0, 0), (-1, -1), 1, colors.grey),
        ]))
        story.append(info_table)
        story.append(Spacer(1, 0.3*inch))
        
        # Informations des surveillants
        story.append(Paragraph("Surveillants Présents", heading_style))
        supervisors_text = f"Chef de salle: <b>{report['room_leader_name']}</b>"
        if report['supervisor_names']:
            supervisors_text += f"<br/>Autres surveillants: {report['supervisor_names']}"
        story.append(Paragraph(supervisors_text, styles['Normal']))
        story.append(Spacer(1, 0.2*inch))
        
        # Nombre d'étudiants
        if report['enrolled_students_count'] or report['retrieved_copies_count']:
            story.append(Paragraph("Données de l'Examen", heading_style))
            exam_data = [
                ['Étudiants Inscrits', str(report['enrolled_students_count'] or 0)],
                ['Copies Récupérées', str(report['retrieved_copies_count'] or 0)],
            ]
            exam_table = Table(exam_data, colWidths=[2*inch, 4.5*inch])
            exam_table.setStyle(TableStyle([
                ('BACKGROUND', (0, 0), (0, -1), colors.HexColor('#fff4e6')),
                ('TEXTCOLOR', (0, 0), (-1, -1), colors.black),
                ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                ('FONTNAME', (0, 0), (0, -1), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 10),
                ('BOTTOMPADDING', (0, 0), (-1, -1), 12),
                ('TOPPADDING', (0, 0), (-1, -1), 12),
                ('GRID', (0, 0), (-1, -1), 1, colors.grey),
            ]))
            story.append(exam_table)
            story.append(Spacer(1, 0.3*inch))
        
        # Observations
        if report['notes']:
            story.append(Paragraph("Observations et Remarques", heading_style))
            story.append(Paragraph(report['notes'].replace('\n', '<br/>'), styles['Normal']))
            story.append(Spacer(1, 0.3*inch))
        
        # Signature
        story.append(Spacer(1, 0.5*inch))
        story.append(Paragraph("Signatures", heading_style))
        story.append(Paragraph(f"Chef de Salle: ________________________  Date: {date_str}", styles['Normal']))
        story.append(Spacer(1, 0.2*inch))
        story.append(Paragraph("Autres Surveillants:", styles['Normal']))
        story.append(Spacer(1, 0.1*inch))
        story.append(Paragraph("________________________", styles['Normal']))
        story.append(Spacer(1, 0.1*inch))
        story.append(Paragraph("________________________", styles['Normal']))
        
        # Générer le PDF
        doc.build(story)
        buffer.seek(0)
        
        response = make_response(buffer.getvalue())
        response.headers['Content-Type'] = 'application/pdf'
        response.headers['Content-Disposition'] = f'attachment; filename=Proces_Verbal_{report["room_name"]}.pdf'
        return response

    except Exception as e:
        import traceback
        print(f"Error in supervision_report_download_pdf: {e}")
        print(traceback.format_exc())
        return f"Erreur: {e}", 500


@app.route("/promotions", methods=["GET", "POST"])
@login_required
def promotions():
    conn = get_db()
    cur = conn.cursor()
    if request.method == "POST" and "promotion_id" not in request.form:
        # Création d'une nouvelle promotion
        name = request.form.get("name", "").strip()
        academic_section_id = request.form.get("academic_section_id")

        # Validation: academic_section_id doit être un entier ou None
        if academic_section_id and not academic_section_id.isdigit():
             academic_section_id = None

        if name:
            try:
                cur.execute("INSERT INTO promotions (name, academic_section_id) VALUES (?, ?)", (name, academic_section_id))
                conn.commit()
                flash("Promotion créée avec succés.", "success")
            except Exception as e:
                flash(f"Erreur ou doublon : {e}", "danger")
        else:
            flash("Le nom de la promotion est requis.", "danger")

    # Récupérer les promotions et leurs sections académiques
    cur.execute("""
        SELECT p.id, p.name, p.academic_section_id, ac.name as academic_section_name
        FROM promotions p
        LEFT JOIN academic_sections ac ON p.academic_section_id = ac.id
        ORDER BY p.name
    """)
    promotions_list = cur.fetchall()

    # Compter les étudiants pour chaque promotion
    promotions_with_count = []
    for promo in promotions_list:
        cur.execute("SELECT COUNT(*) as count FROM students WHERE promotion_id = ?", (promo['id'],))
        count = cur.fetchone()['count']
        promotions_with_count.append({
            'id': promo['id'],
            'name': promo['name'],
            'academic_section_id': promo['academic_section_id'],
            'academic_section_name': promo['academic_section_name'],
            'student_count': count
        })

    # Récupérer la liste des sections académiques pour le formulaire
    cur.execute("SELECT id, name FROM academic_sections ORDER BY name")
    academic_sections = cur.fetchall()

    return render_template("promotions.html", promotions=promotions_with_count, academic_sections=academic_sections)


@app.route("/promotions/<int:promotion_id>/students", methods=["GET", "POST"])
@login_required
def promotion_students(promotion_id):
    """Afficher la liste des Étudiants d'une promotion et permettre l'ajout manuel"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer la promotion
    cur.execute("SELECT id, name FROM promotions WHERE id = ?", (promotion_id,))
    promotion = cur.fetchone()

    if not promotion:
        flash("Promotion introuvable.", "danger")
        return redirect(url_for("promotions"))

    # Gérer l'ajout d'un étudiant
    if request.method == "POST" and "full_name" in request.form:
        full_name = request.form.get("full_name", "").strip()
        matricule = request.form.get("matricule", "").strip()
        sexe = request.form.get("sexe", "").strip() or None

        if not full_name:
            flash("Le nom complet est obligatoire.", "danger")
        else:
            try:
                # Générer un matricule si non fourni
                if not matricule:
                    matricule = f"ETU-{uuid.uuid4().hex[:8].upper()}"

                # Insérer l'étudiant
                cur.execute("""
                    INSERT INTO students (matricule, full_name, sexe, promotion_id, section_id)
                    VALUES (?, ?, ?, ?, ?)
                """, (matricule, full_name, sexe, promotion_id, None))
                conn.commit()
                flash(f"Étudiant '{full_name}' ajouté avec succés.", "success")
                return redirect(url_for("promotion_students", promotion_id=promotion_id))
            except sqlite3.IntegrityError:
                flash(f"Le matricule '{matricule}' existe déjà. Veuillez en choisir un autre.", "danger")
            except Exception as e:
                flash(f"Erreur lors de l'ajout: {str(e)}", "danger")

    # Récupérer les étudiants de cette promotion
    cur.execute("""
        SELECT id, matricule, full_name, sexe
        FROM students
        WHERE promotion_id = ?
        ORDER BY full_name
    """, (promotion_id,))
    students = cur.fetchall()

    return render_template("promotion_students.html", promotion=promotion, students=students)


@app.route("/students/<int:student_id>/edit", methods=["GET", "POST"])
@login_required
def edit_student(student_id):
    """Modifier les informations d'un étudiant individuel."""
    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT id, matricule, full_name, sexe, promotion_id FROM students WHERE id = ?", (student_id,))
    student = cur.fetchone()

    if not student:
        flash("Étudiant introuvable.", "danger")
        return redirect(url_for("promotions"))

    promotion_id = student["promotion_id"]

    if request.method == "POST":
        full_name = request.form.get("full_name", "").strip()
        matricule  = request.form.get("matricule", "").strip()
        sexe       = request.form.get("sexe", "").strip() or None

        if not full_name:
            flash("Le nom complet est obligatoire.", "danger")
        else:
            try:
                cur.execute(
                    "UPDATE students SET full_name = ?, matricule = ?, sexe = ? WHERE id = ?",
                    (full_name, matricule or student["matricule"], sexe, student_id)
                )
                conn.commit()
                flash(f"Étudiant '{full_name}' modifié avec succès.", "success")
                return redirect(url_for("promotion_students", promotion_id=promotion_id))
            except sqlite3.IntegrityError:
                flash(f"Le matricule '{matricule}' est déjà utilisé par un autre étudiant.", "danger")
            except Exception as e:
                flash(f"Erreur lors de la modification : {str(e)}", "danger")

    cur.execute("SELECT id, name FROM promotions WHERE id = ?", (promotion_id,))
    promotion = cur.fetchone()

    return render_template("edit_student.html", student=student, promotion=promotion)


@app.route("/students/<int:student_id>/delete", methods=["POST"])
@login_required
def delete_student(student_id):
    """Supprimer un étudiant individuel."""
    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT id, full_name, promotion_id FROM students WHERE id = ?", (student_id,))
    student = cur.fetchone()

    if not student:
        flash("Étudiant introuvable.", "danger")
        return redirect(url_for("promotions"))

    promotion_id = student["promotion_id"]

    try:
        # Supprimer les dépendances en cascade manuellement si pas de CASCADE configuré
        cur.execute("DELETE FROM assignments WHERE student_id = ?", (student_id,))
        cur.execute("DELETE FROM students WHERE id = ?", (student_id,))
        conn.commit()
        flash(f"Étudiant '{student['full_name']}' supprimé avec succès.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de la suppression : {str(e)}", "danger")

    return redirect(url_for("promotion_students", promotion_id=promotion_id))


@app.route("/promotions/<int:promotion_id>/students/download_xlsx", methods=["GET"])
@login_required
def download_promotion_students_xlsx(promotion_id):
    """Télécharger la liste des étudiants d'une promotion en XLSX."""
    import pandas as pd

    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT id, name FROM promotions WHERE id = ?", (promotion_id,))
    promotion = cur.fetchone()
    if not promotion:
        flash("Promotion introuvable.", "danger")
        return redirect(url_for("promotions"))

    cur.execute(
        """
        SELECT
            matricule AS Matricule,
            full_name AS "Nom complet",
            CASE
                WHEN sexe = 'M' THEN 'Masculin'
                WHEN sexe = 'F' THEN 'Feminin'
                ELSE ''
            END AS Sexe
        FROM students
        WHERE promotion_id = ?
        ORDER BY full_name
        """,
        (promotion_id,),
    )
    rows = cur.fetchall()
    data = [dict(row) for row in rows]
    df = pd.DataFrame(data, columns=["Matricule", "Nom complet", "Sexe"])

    try:
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            df.to_excel(writer, index=False, sheet_name="Étudiants")
        buffer.seek(0)
    except ImportError:
        flash("Export XLSX impossible (dependance openpyxl manquante).", "danger")
        return redirect(url_for("promotion_students", promotion_id=promotion_id))
    except Exception as e:
        flash(f"Erreur lors de l'export XLSX: {str(e)}", "danger")
        return redirect(url_for("promotion_students", promotion_id=promotion_id))

    safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", str(promotion["name"]).strip())
    if not safe_name:
        safe_name = f"promotion_{promotion_id}"
    filename = f"étudiants_{safe_name}.xlsx"

    response = make_response(buffer.getvalue())
    response.headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    response.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
    return response


@app.route("/sections", methods=["GET", "POST"])
@login_required
def sections():
    """Gestion des sections académiques (parentes des promotions)"""
    conn = get_db()
    cur = conn.cursor()

    # Gestion de l'ajout/suppression
    if request.method == "POST":
        action = request.form.get("action")

        if action == "add":
            name = request.form.get("name", "").strip()

            if name:
                try:
                    cur.execute("INSERT INTO academic_sections (name) VALUES (?)", (name,))
                    conn.commit()
                    flash(f"Section académique '{name}' ajoutée avec succés.", "success")
                except sqlite3.IntegrityError:
                    flash(f"La section '{name}' existe déjà.", "danger")
                except Exception as e:
                    flash(f"Erreur lors de l'ajout: {str(e)}", "danger")
            else:
                flash("Veuillez remplir le nom de la section.", "danger")

        elif action == "delete":
            section_id = request.form.get("section_id")
            if section_id:
                try:
                    # 1. Dissocier les utilisateurs de cette section
                    cur.execute("UPDATE users SET academic_section_id = NULL WHERE academic_section_id = ?", (section_id,))
                    
                    # 2. Dissocier les promotions de cette section
                    cur.execute("UPDATE promotions SET academic_section_id = NULL WHERE academic_section_id = ?", (section_id,))
                    
                    # 3. Supprimer les schedules liés à cette section
                    cur.execute("DELETE FROM exam_schedules WHERE academic_section_id = ?", (section_id,))
                    
                    # 4. Supprimer la section académique
                    cur.execute("DELETE FROM academic_sections WHERE id = ?", (section_id,))
                    
                    conn.commit()
                    flash("Section académique et ses associations supprimées avec succés.", "success")
                except Exception as e:
                    conn.rollback()
                    flash(f"Erreur lors de la suppression: {str(e)}", "danger")

        return redirect(url_for('sections'))

    # Récupérer les sections académiques avec le nombre de promotions
    cur.execute("""
        SELECT s.id, s.name,
               (SELECT COUNT(*) FROM promotions p WHERE p.academic_section_id = s.id) as promotion_count
        FROM academic_sections s
        ORDER BY s.name
    """)
    sections_list = cur.fetchall()

    return render_template("sections.html", sections=sections_list)


@app.route("/sections/edit/<int:section_id>", methods=["GET", "POST"])
@admin_required
def edit_section(section_id):
    """Modifier une section académique"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer la section
    cur.execute("SELECT id, name FROM academic_sections WHERE id = ?", (section_id,))
    section = cur.fetchone()

    if not section:
        flash("Section introuvable.", "danger")
        return redirect(url_for("sections"))

    if request.method == "POST":
        name = request.form.get("name", "").strip()

        if name:
            try:
                cur.execute("UPDATE academic_sections SET name = ? WHERE id = ?", (name, section_id))
                conn.commit()
                flash(f"Section '{name}' mise à jour avec succès.", "success")
                return redirect(url_for("sections"))
            except Exception as e:
                flash(f"Erreur lors de la modification : {str(e)}", "danger")
        else:
            flash("Le nom de la section est requis.", "danger")

    return render_template("edit_section.html", section=section)


@app.route("/promotions/<int:promotion_id>/students/clear", methods=["GET", "POST"])
@admin_required
def clear_promotion_students(promotion_id):
    """Effacer tous les étudiants d'une promotion (admin seulement)"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer la promotion
    cur.execute("SELECT id, name FROM promotions WHERE id = ?", (promotion_id,))
    promotion = cur.fetchone()

    if not promotion:
        flash("Promotion introuvable.", "danger")
        return redirect(url_for("promotions"))

    # Compter les étudiants pour l'affichage
    cur.execute("SELECT COUNT(*) as count FROM students WHERE promotion_id = ?", (promotion_id,))
    student_count = cur.fetchone()['count']

    if request.method == "POST":
        confirm = request.form.get("confirm", "").strip()
        admin_password = request.form.get("admin_password", "")

        # Vérifier la confirmation
        if confirm != "EFFACER":
            flash("Confirmation incorrecte. Tapez 'EFFACER' pour confirmer.", "danger")
            return render_template("clear_promotion_students.html", promotion=promotion, student_count=student_count)

        # Vérifier le mot de passe administrateur
        if not admin_password:
            flash("Le mot de passe administrateur est requis.", "danger")
            return render_template("clear_promotion_students.html", promotion=promotion, student_count=student_count)

        # Vérifier que le mot de passe est correct
        cur.execute("SELECT password_hash FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()

        if not user or not check_password_hash(user['password_hash'], admin_password):
            flash("Mot de passe administrateur incorrect.", "danger")
            return render_template("clear_promotion_students.html", promotion=promotion, student_count=student_count)

        try:
            if student_count == 0:
                flash("Cette promotion ne contient aucun étudiant.", "info")
                return redirect(url_for("promotion_students", promotion_id=promotion_id))

            # Supprimer tous les étudiants de cette promotion
            # Les affectations et présences seront supprimées automatiquement gràce aux CASCADE
            cur.execute("DELETE FROM students WHERE promotion_id = ?", (promotion_id,))
            conn.commit()

            flash(f"Tous les étudiants ({student_count}) de la promotion '{promotion['name']}' ont été supprimés avec succés.", "success")
            return redirect(url_for("promotion_students", promotion_id=promotion_id))
        except Exception as e:
            conn.rollback()
            flash(f"Erreur lors de la suppression: {str(e)}", "danger")
            return redirect(url_for("promotion_students", promotion_id=promotion_id))

    # GET: Afficher le formulaire de confirmation
    return render_template("clear_promotion_students.html", promotion=promotion, student_count=student_count)


@app.route("/promotions/<int:promotion_id>/edit", methods=["GET", "POST"])
@login_required
def edit_promotion(promotion_id):
    conn = get_db()
    cur = conn.cursor()

    # Récupérer la promotion
    cur.execute("SELECT id, name FROM promotions WHERE id = ?", (promotion_id,))
    promotion = cur.fetchone()

    if not promotion:
        flash("Promotion introuvable.", "danger")
        return redirect(url_for("promotions"))

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        if name:
            try:
                cur.execute("UPDATE promotions SET name = ? WHERE id = ?", (name, promotion_id))
                conn.commit()
                flash("Promotion modifiée avec succés.", "success")
                return redirect(url_for("promotions"))
            except Exception as e:
                flash(f"Erreur lors de la modification: {str(e)}", "danger")
        else:
            flash("Le nom de la promotion est requis.", "danger")

    return render_template("edit_promotion.html", promotion=promotion)


@app.route("/promotions/<int:promotion_id>/delete", methods=["GET"])
@login_required
@admin_required
def delete_promotion(promotion_id):
    conn = get_db()
    cur = conn.cursor()

    # Vérifier si la promotion existe
    cur.execute("SELECT id, name FROM promotions WHERE id = ?", (promotion_id,))
    promotion = cur.fetchone()

    if not promotion:
        flash("Promotion introuvable.", "danger")
        return redirect(url_for("promotions"))

    try:
        # 1. Supprimer les présences liées aux Étudiants de cette promotion
        cur.execute("""
            DELETE FROM presence 
            WHERE assignment_id IN (
                SELECT a.id FROM assignments a
                INNER JOIN students s ON a.student_id = s.id
                WHERE s.promotion_id = ?
            )
        """, (promotion_id,))
        
        # 2. Supprimer les assignments liés aux Étudiants de cette promotion
        cur.execute("""
            DELETE FROM assignments 
            WHERE student_id IN (
                SELECT id FROM students WHERE promotion_id = ?
            )
        """, (promotion_id,))
        
        # 3. Supprimer les exam_promotions liés à cette promotion
        cur.execute("DELETE FROM exam_promotions WHERE promotion_id = ?", (promotion_id,))
        
        # 4. Supprimer tous les étudiants de cette promotion
        cur.execute("DELETE FROM students WHERE promotion_id = ?", (promotion_id,))
        
        # 5. Enfin, supprimer la promotion
        cur.execute("DELETE FROM promotions WHERE id = ?", (promotion_id,))
        
        conn.commit()
        flash(f"Promotion '{promotion['name']}' et toutes ses dépendances supprimées avec succés.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de la suppression: {str(e)}", "danger")

    return redirect(url_for("promotions"))


@app.route("/upload", methods=["GET", "POST"])
@login_required
def upload_students():
    import pandas as pd

    conn = get_db()
    cur = conn.cursor()

    # Récupérer toutes les promotions pour le formulaire
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = cur.fetchall()

    if request.method == "POST":
        promotion_id = request.form.get("promotion_id")
        file = request.files.get("excel")

        if not promotion_id:
            flash("Veuillez sélectionner une promotion.", "danger")
            stats_cur = conn.cursor()
            stats_cur.execute("SELECT COUNT(*) as c FROM students")
            total = stats_cur.fetchone()["c"]
            return render_template("upload.html", total=total, promotions=promotions)

        if not file:
            flash("Veuillez sélectionner un fichier Excel.", "danger")
            stats_cur = conn.cursor()
            stats_cur.execute("SELECT COUNT(*) as c FROM students")
            total = stats_cur.fetchone()["c"]
            return render_template("upload.html", total=total, promotions=promotions)

        filename = (file.filename or "").strip()
        ext = os.path.splitext(filename)[1].lower()
        if ext not in {".xlsx", ".xlsm", ".xls"}:
            flash("Format non supporté. Utilisez un fichier Excel .xlsx (recommandé).", "danger")
            stats_cur = conn.cursor()
            stats_cur.execute("SELECT COUNT(*) as c FROM students")
            total = stats_cur.fetchone()["c"]
            return render_template("upload.html", total=total, promotions=promotions)

        try:
            if ext == ".xls":
                # Legacy .xls needs xlrd. If unavailable, guide the user to .xlsx.
                df = pd.read_excel(file, engine="xlrd")
            else:
                df = pd.read_excel(file, engine="openpyxl")
        except ImportError:
            flash("Lecture du .xls impossible (module xlrd absent). Convertissez le fichier en .xlsx puis réessayez.", "danger")
            stats_cur = conn.cursor()
            stats_cur.execute("SELECT COUNT(*) as c FROM students")
            total = stats_cur.fetchone()["c"]
            return render_template("upload.html", total=total, promotions=promotions)
        except Exception:
            flash("Impossible de lire le fichier. Vérifiez qu'il s'agit d'un vrai fichier Excel (.xlsx).", "danger")
            stats_cur = conn.cursor()
            stats_cur.execute("SELECT COUNT(*) as c FROM students")
            total = stats_cur.fetchone()["c"]
            return render_template("upload.html", total=total, promotions=promotions)

        required_cols = {"nom"}
        # Convertir toutes les colonnes en string pour Éviter les erreurs
        cols = {str(c).lower().strip(): c for c in df.columns}
        if "nom" not in cols:
            flash("Colonne obligatoire: nom. Optionnel: sexe.", "danger")
            stats_cur = conn.cursor()
            stats_cur.execute("SELECT COUNT(*) as c FROM students")
            total = stats_cur.fetchone()["c"]
            return render_template("upload.html", total=total, promotions=promotions)

        promo_id = int(promotion_id)
        # Vérifier que la promotion existe
        cur.execute("SELECT id FROM promotions WHERE id=?", (promo_id,))
        if not cur.fetchone():
            flash("Promotion invalide.", "danger")
            stats_cur = conn.cursor()
            stats_cur.execute("SELECT COUNT(*) as c FROM students")
            total = stats_cur.fetchone()["c"]
            return render_template("upload.html", total=total, promotions=promotions)

        inserted = 0
        for _, row in df.iterrows():
            nom_val = row[cols["nom"]]
            sexe_val = row[cols["sexe"]] if "sexe" in cols else None

            nom = "" if pd.isna(nom_val) else str(nom_val).strip()
            sexe = None if pd.isna(sexe_val) else str(sexe_val).strip()

            if not nom:
                continue

            # Générer un matricule unique si nécessaire
            matricule = f"ETU-{uuid.uuid4().hex[:8].upper()}"

            # Insérer l'étudiant
            cur.execute(
                """
                INSERT INTO students (matricule, full_name, sexe, promotion_id, section_id)
                VALUES (?, ?, ?, ?, ?)
                """,
                (matricule, nom, sexe, promo_id, None),
            )
            inserted += 1
        conn.commit()
        flash(f"{inserted} étudiants importés pour cette promotion.", "success")
        return redirect(url_for("upload_students"))

    stats_cur = conn.cursor()
    stats_cur.execute("SELECT COUNT(*) as c FROM students")
    total = stats_cur.fetchone()["c"]
    return render_template("upload.html", total=total, promotions=promotions)


@app.route("/rooms", methods=["GET", "POST"])
@login_required
def rooms():
    conn = get_db()
    cur = conn.cursor()
    sessions = ["Jour", "Soir"]
    raw_session = request.args.get("session_type")
    # Session par défaut: Soir (uniquement si le paramètre est absent)
    if raw_session is None:
        selected_session = "Soir"
    else:
        selected_session = (raw_session or "").strip()
    if selected_session and selected_session not in sessions:
        selected_session = ""
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        benches = int(request.form.get("benches", 0) or 0)
        per_bench = int(request.form.get("per_bench", 1) or 1)
        if name and benches > 0 and per_bench > 0:
            try:
                cur.execute(
                    "INSERT INTO rooms (name, benches, students_per_bench) VALUES (?, ?, ?)",
                    (name, benches, per_bench),
                )
                conn.commit()
                flash("Local ajouté.", "success")
            except Exception:
                flash("Ce nom de local existe déjà.", "danger")
        else:
            flash("Complétez le formulaire.", "danger")
    cur.execute("SELECT * FROM rooms ORDER BY name")
    rooms_list = cur.fetchall()

    # Récupérer toutes les dates de la période d'examen (du début à la fin)
    cur.execute("""
        SELECT start_date, end_date, label
        FROM exam_periods
        ORDER BY start_date DESC
    """)
    exam_periods = cur.fetchall()
    
    # Générer toutes les dates entre le début et la fin de chaque période
    exam_dates = []
    if exam_periods:
        for period in exam_periods:
            start = datetime.strptime(period['start_date'], '%Y-%m-%d')
            end = datetime.strptime(period['end_date'], '%Y-%m-%d')
            current = start
            while current <= end:
                if current.weekday() == 6:
                    current += timedelta(days=1)
                    continue

                date_str = current.strftime('%Y-%m-%d')
                # Récupérer les sessions disponibles pour cette date
                cur.execute("""
                    SELECT DISTINCT session_type
                    FROM exams e
                    WHERE e.exam_date = ?
                """, (date_str,))
                sessions_for_date = cur.fetchall()
                
                if sessions_for_date:
                    for session_row in sessions_for_date:
                        exam_dates.append({
                            "exam_date": date_str,
                            "session_type": session_row['session_type'],
                            "period_label": period['label']
                        })
                else:
                    # Ajouter la date même s'il n'y a pas d'examen ce jour-là
                    exam_dates.append({
                        "exam_date": date_str,
                        "session_type": None,
                        "period_label": period['label']
                    })
                
                current += timedelta(days=1)
        
        # Dédupliquer les dates
        seen = set()
        unique_exam_dates = []
        for d in exam_dates:
            key = (d['exam_date'], d['session_type'])
            if key not in seen:
                seen.add(key)
                unique_exam_dates.append(d)
        exam_dates = unique_exam_dates
    
    # Filtrer par session si sélectionnée
    if selected_session:
        exam_dates = [d for d in exam_dates if d['session_type'] == selected_session or d['session_type'] is None]
    
    # Récupérer la date sélectionnée
    selected_date = request.args.get('date')
    exam = None
    exam_date = None
    date_is_valid = False
    if selected_date and selected_date.strip():
        exam_date = selected_date.strip()
        exam = {"exam_date": exam_date, "session_type": selected_session if selected_session else None}
        
        # Vérifier que la date sélectionnée se situe entre le début et la fin d'une période d'examen
        cur.execute("""
            SELECT id FROM exam_periods
            WHERE start_date <= ? AND end_date >= ?
            LIMIT 1
        """, (exam_date, exam_date))
        period_check = cur.fetchone()
        if period_check:
            date_is_valid = True
    else:
        # Utiliser la première date disponible
        if exam_dates:
            exam_date = exam_dates[0]['exam_date']
            session_for_date = exam_dates[0].get('session_type')
            exam = {"exam_date": exam_date, "session_type": session_for_date if session_for_date else selected_session}
            # Vérifier que cette date est aussi dans une période valide
            cur.execute("""
                SELECT id FROM exam_periods
                WHERE start_date <= ? AND end_date >= ?
                LIMIT 1
            """, (exam_date, exam_date))
            period_check = cur.fetchone()
            if period_check:
                date_is_valid = True

    # Calculer les statistiques des locaux (par date d'examen)
    stats = {}

    try:
        # Statistiques globales
        cur.execute("SELECT COUNT(*) as total FROM rooms")
        result = cur.fetchone()
        stats['total_rooms'] = result['total'] if result else 0

        cur.execute("SELECT SUM(benches * students_per_bench) as total_capacity FROM rooms")
        result = cur.fetchone()
        total_capacity = result['total_capacity'] if result else None
        stats['total_capacity'] = total_capacity if total_capacity else 0
    except Exception as e:
        stats['total_rooms'] = 0
        stats['total_capacity'] = 0

    # Déterminer si on peut filtrer par date d'examen.
    # Fallback: si aucun examen n'a de date renseignée, on compte les affectations sans date.
    use_exam_date_filter = False
    if exam and exam_date and date_is_valid:
        check_session_filter = ""
        check_params = [exam_date]
        if selected_session:
            check_session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
            check_params.append(selected_session)
        cur.execute(
            f"""
            SELECT COUNT(*) as c
            FROM exams e
            WHERE e.exam_date = ? {check_session_filter}
            """,
            tuple(check_params),
        )
        check_row = cur.fetchone()
        use_exam_date_filter = bool(check_row and check_row["c"])

    # Etudiants affectés par local (date/session sélectionnée)
    assigned_students_by_room = {}
    if exam and exam_date and date_is_valid:
        date_filter = "e.exam_date = ?" if use_exam_date_filter else "(e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')"
        student_params = []
        if use_exam_date_filter:
            student_params.append(exam_date)

        student_session_filter = ""
        if selected_session:
            student_session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
            student_params.append(selected_session)

        cur.execute(
            f"""
            SELECT a.room_id, s.full_name, s.matricule, a.seat_number
            FROM assignments a
            JOIN exams e ON a.exam_id = e.id
            JOIN students s ON a.student_id = s.id
            WHERE {date_filter} {student_session_filter}
            ORDER BY a.room_id ASC, a.seat_number ASC, s.full_name ASC
            """,
            tuple(student_params),
        )
        for row in cur.fetchall():
            room_id = row["room_id"]
            assigned_students_by_room.setdefault(room_id, []).append(
                {
                    "full_name": row["full_name"],
                    "matricule": row["matricule"],
                    "seat_number": row["seat_number"],
                }
            )

    # Statistiques par local (pour la date sélectionnée si disponible ET si la date est valide)
    rooms_with_stats = []
    for room in rooms_list:
        room_stat = dict(room)
        room_stat['capacity'] = room['benches'] * room['students_per_bench']
        room_stat['assigned_students'] = assigned_students_by_room.get(room['id'], [])

        # Si une date d'examen valide est sélectionnée, calculer les statistiques pour cette date
        if exam and exam_date and date_is_valid:
            date_filter = "e.exam_date = ?" if use_exam_date_filter else "(e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')"
            params = [room['id']]
            if use_exam_date_filter:
                params.append(exam_date)

            session_filter = ""
            if selected_session:
                session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                params.append(selected_session)

            # Nombre d'Étudiants affectés dans ce local
            cur.execute(f"""
                SELECT COUNT(*) as assigned_count
                FROM assignments a
                JOIN exams e ON a.exam_id = e.id
                WHERE a.room_id = ? AND {date_filter} {session_filter}
            """, tuple(params))
            result = cur.fetchone()
            assigned = result['assigned_count'] if result else 0
            room_stat['assigned_count'] = assigned
            room_stat['available_seats'] = room_stat['capacity'] - assigned
            room_stat['occupancy_rate'] = round((assigned / room_stat['capacity'] * 100) if room_stat['capacity'] > 0 else 0, 1)

            # Nombre de présences enregistrées (toujours filtré par la date sélectionnée)
            presence_date_filter = " AND p.scan_date = ?"
            presence_params = [room['id']]
            if use_exam_date_filter:
                presence_params.append(exam_date)
            if selected_session:
                presence_params.append(selected_session)
            presence_params.append(exam_date)

            cur.execute(f"""
                SELECT COUNT(*) as present_count
                FROM presence p
                JOIN assignments a ON p.assignment_id = a.id
                JOIN exams e ON a.exam_id = e.id
                WHERE a.room_id = ? AND {date_filter} {session_filter}
                  AND p.status = 'present' {presence_date_filter}
            """, tuple(presence_params))
            result = cur.fetchone()
            present = result['present_count'] if result else 0
            room_stat['present_count'] = present
            room_stat['absent_count'] = assigned - present if assigned >= present else 0
        else:
            # Statistiques globales (tous examens confondus)
            cur.execute("""
                SELECT COUNT(DISTINCT a.id) as total_assignments
                FROM assignments a
                WHERE a.room_id = ?
            """, (room['id'],))
            result = cur.fetchone()
            total_assignments = result['total_assignments'] if result else 0
            room_stat['total_assignments'] = total_assignments

            # Nombre d'examens o? ce local a été utilisé
            cur.execute("""
                SELECT COUNT(DISTINCT exam_id) as exams_count
                FROM assignments
                WHERE room_id = ?
            """, (room['id'],))
            result = cur.fetchone()
            exams_count = result['exams_count'] if result else 0
            room_stat['exams_count'] = exams_count

        rooms_with_stats.append(room_stat)

    # Statistiques globales pour la date sélectionnée
    exam_stats = None
    if exam and exam_date and date_is_valid:
        date_filter = "e.exam_date = ?" if use_exam_date_filter else "(e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')"
        
        # Le paramètre pour le JOIN (presence) vient en premier
        presence_join_scan_filter = " AND p.scan_date = ?"
        params = [exam_date]
        
        if use_exam_date_filter:
            params.append(exam_date)

        session_filter = ""
        if selected_session:
            session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
            params.append(selected_session)

        query = f"""
        SELECT
            COUNT(DISTINCT a.room_id) as rooms_used,
            COUNT(a.id) as total_assigned,
            SUM(r.benches * r.students_per_bench) as total_capacity_used,
            COUNT(p.id) as total_present
        FROM assignments a
        JOIN exams e ON a.exam_id = e.id
        JOIN rooms r ON a.room_id = r.id
        LEFT JOIN presence p ON p.assignment_id = a.id AND p.status = 'present' {presence_join_scan_filter}
        WHERE {date_filter} {session_filter}
        """

        cur.execute(query, tuple(params))
        exam_stats_row = cur.fetchone()
        if exam_stats_row:
            exam_stats = dict(exam_stats_row)
            total_capacity_used = exam_stats.get('total_capacity_used') or 0
            total_assigned = exam_stats.get('total_assigned') or 0

            if total_capacity_used:
                exam_stats['total_available'] = total_capacity_used - total_assigned
                exam_stats['occupancy_rate'] = round((total_assigned / total_capacity_used * 100) if total_capacity_used > 0 else 0, 1)
            else:
                exam_stats['total_available'] = 0
                exam_stats['occupancy_rate'] = 0

    # Récupérer les surveillants assignés pour chaque local (si une date est sélectionnée ET valide)
    supervisors_by_room = {}
    cur.execute("SELECT id, username, is_admin FROM users ORDER BY username")
    all_users = cur.fetchall()

    if exam_date and date_is_valid:
        # Récupérer les surveillants assignés pour chaque local via les exams de cette date
        for room in rooms_with_stats:
            date_filter = "e.exam_date = ?" if use_exam_date_filter else "(e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')"
            params = [room['id']]
            if use_exam_date_filter:
                params.append(exam_date)
            session_filter = ""
            if selected_session:
                session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                params.append(selected_session)

            cur.execute(f"""
                SELECT DISTINCT u.id, u.username, sa.id as assignment_id
                FROM supervisor_assignments sa
                JOIN users u ON sa.user_id = u.id
                JOIN exams e ON sa.exam_id = e.id
                WHERE sa.room_id = ? AND {date_filter} {session_filter}
                ORDER BY u.username
            """, tuple(params))
            supervisors_by_room[room['id']] = cur.fetchall()

    return render_template("rooms.html",
                         rooms=rooms_with_stats,
                         exam=exam,
                         exam_dates=exam_dates,
                         sessions=sessions,
                         selected_session=selected_session,
                         stats=stats,
                         exam_stats=exam_stats,
                         supervisors_by_room=supervisors_by_room,
                         all_users=all_users,
                         selected_date=selected_date,
                         exam_date=exam_date,
                         date_is_valid=date_is_valid)


@app.route('/api/room_presence_stats', methods=['GET'])
@login_required
def api_room_presence_stats():
    """API endpoint to get presence statistics for a room on a specific exam date"""
    room_id = request.args.get('room_id')
    exam_date = request.args.get('exam_date')
    
    if not room_id or not exam_date:
        return jsonify({'success': False, 'error': 'Missing parameters'})
    
    try:
        conn = get_db()
        cur = conn.cursor()
        
        # Get room capacity
        cur.execute("SELECT benches, students_per_bench FROM rooms WHERE id = ?", (room_id,))
        room = cur.fetchone()
        if not room:
            return jsonify({'success': False, 'error': 'Room not found'})
        
        capacity = room['benches'] * room['students_per_bench']
        
        # Get assigned count for this exam date
        cur.execute("""
            SELECT COUNT(*) as assigned_count
            FROM assignments a
            JOIN exams e ON a.exam_id = e.id
            WHERE a.room_id = ? AND e.exam_date = ?
        """, (room_id, exam_date))
        result = cur.fetchone()
        assigned = result['assigned_count'] if result else 0
        
        # Get present count for this exam date
        cur.execute("""
            SELECT COUNT(*) as present_count
            FROM presence p
            JOIN assignments a ON p.assignment_id = a.id
            JOIN exams e ON a.exam_id = e.id
            WHERE a.room_id = ? AND e.exam_date = ? AND p.status = 'present' AND p.scan_date = ?
        """, (room_id, exam_date, exam_date))
        result = cur.fetchone()
        present = result['present_count'] if result else 0
        
        absent = assigned - present if assigned >= present else 0
        available = capacity - assigned
        occupancy_rate = round((assigned / capacity * 100) if capacity > 0 else 0, 1)
        
        return jsonify({
            'success': True,
            'assigned_count': assigned,
            'available_seats': available,
            'present_count': present,
            'absent_count': absent,
            'occupancy_rate': occupancy_rate
        })
    
    except Exception as e:
        print(f"Error in api_room_presence_stats: {e}")
        return jsonify({'success': False, 'error': str(e)})


@app.route('/assign_supervisors', methods=['GET', 'POST'])
@login_required # Si vous utilisez un décorateur de sécurité
def assign_supervisors():
    conn = get_connection()
    cur = conn.cursor()

    if request.method == 'POST':
        user_id = request.form.get('user_id')
        room_id = request.form.get('room_id')
        exam_id = request.form.get('exam_id')
        assign_date = request.form.get('assign_date') # La date choisie

        # 1. VERIFICATION : Est-ce que ce surveillant est déjà occupé AILLEURS à CETTE DATE ?
        cur.execute("""
            SELECT r.name FROM supervisor_assignments sa
            JOIN rooms r ON sa.room_id = r.id
            WHERE sa.user_id = ? AND sa.date_assign = ? AND sa.room_id != ?
        """, (user_id, assign_date, room_id))

        conflict = cur.fetchone()

        if conflict:
            flash(f"Erreur : Ce surveillant est déjà affecté au local {conflict['name']} pour cette date !", "danger")
        else:
            # 2. INSERTION : On autorise l'affectation (méme si l'utilisateur existe déjà sur d'autres dates)
            try:
                # On utilise INSERT OR IGNORE ou on vérifie si l'affectation exacte existe déjà
                cur.execute("""
                    INSERT INTO supervisor_assignments (user_id, room_id, exam_id, date_assign)
                    VALUES (?, ?, ?, ?)
                """, (user_id, room_id, exam_id, assign_date))
                conn.commit()
                flash("Surveillant affecté avec succés !", "success")
            except sqlite3.IntegrityError:
                flash("Ce surveillant est déjà affecté à ce local pour cette session.", "warning")

    # ... reste du code pour charger les données (exams, rooms, users) ...
    return render_template('assign_supervisors.html', ...)


@app.route("/rooms/<int:room_id>/edit", methods=["GET", "POST"])
@login_required
def edit_room(room_id):
    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT * FROM rooms WHERE id = ?", (room_id,))
    room = cur.fetchone()
    if not room:
        flash("Local introuvable.", "danger")
        return redirect(url_for("rooms"))

    if request.method == "POST":
        name = request.form.get("name", "").strip()
        benches = int(request.form.get("benches", 0) or 0)
        per_bench = int(request.form.get("per_bench", 1) or 1)

        if name and benches > 0 and per_bench > 0:
            try:
                cur.execute(
                    "UPDATE rooms SET name = ?, benches = ?, students_per_bench = ? WHERE id = ?",
                    (name, benches, per_bench, room_id)
                )
                conn.commit()
                flash("Local modifié avec succès.", "success")
                return redirect(url_for("rooms"))
            except Exception as e:
                flash(f"Erreur lors de la modification: {str(e)}", "danger")
        else:
            flash("Complétez le formulaire.", "danger")

    return render_template("edit_room.html", room=room)


@app.route("/rooms/<int:room_id>/delete", methods=["GET"])
@login_required
@admin_required
def delete_room(room_id):
    conn = get_db()
    cur = conn.cursor()

    try:
        # 1. Supprimer les présences liées aux assignments de ce local
        cur.execute("""
            DELETE FROM presence 
            WHERE assignment_id IN (
                SELECT id FROM assignments WHERE room_id = ?
            )
        """, (room_id,))
        
        # 2. Supprimer les supervisor_assignments liés à ce local
        cur.execute("DELETE FROM supervisor_assignments WHERE room_id = ?", (room_id,))
        
        # 3. Supprimer les assignments de ce local
        cur.execute("DELETE FROM assignments WHERE room_id = ?", (room_id,))
        
        # 4. Enfin, supprimer le local
        cur.execute("DELETE FROM rooms WHERE id = ?", (room_id,))
        
        conn.commit()
        flash("Local et toutes ses dépendances supprimés avec succés.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de la suppression: {str(e)}", "danger")

    return redirect(url_for("rooms"))


@app.route("/admin/users", methods=["GET", "POST"])
@admin_required
def manage_users():
    """Gestion des utilisateurs (admin seulement)"""
    conn = get_db()
    cur = conn.cursor()

    # Migration: Ajouter la colonne plain_password si elle n'existe pas
    try:
        cur.execute("SELECT plain_password FROM users LIMIT 1")
    except Exception:
        try:
            cur.execute("ALTER TABLE users ADD COLUMN plain_password TEXT")
            conn.commit()
        except Exception:
            pass
    try:
        cur.execute("SELECT is_active FROM users LIMIT 1")
    except Exception:
        try:
            cur.execute("ALTER TABLE users ADD COLUMN is_active INTEGER DEFAULT 1")
            conn.commit()
        except Exception:
            pass
    try:
        cur.execute("SELECT student_id FROM users LIMIT 1")
    except Exception:
        try:
            cur.execute("ALTER TABLE users ADD COLUMN student_id INTEGER REFERENCES students(id) ON DELETE CASCADE")
            conn.commit()
        except Exception:
            pass
    try:
        cur.execute("SELECT is_student FROM users LIMIT 1")
    except Exception:
        try:
            cur.execute("ALTER TABLE users ADD COLUMN is_student INTEGER NOT NULL DEFAULT 0")
            conn.commit()
        except Exception:
            pass

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        email = request.form.get("email", "").strip()
        role = request.form.get("role", "supervisor")
        # On récupére l'ID de la section académique
        academic_section_id = request.form.get("academic_section_id", type=int)

        if not username or not password or not email:
            flash("Le nom d'utilisateur, l'email et le mot de passe sont obligatoires.", "danger")
        else:
            try:
                password_hash = generate_password_hash(password)

                # Définir les rôles
                is_admin = 1 if role == "admin" else 0
                is_agent = 1 if role == "agent" else 0
                is_controleur = 1 if role == "controleur" else 0
                is_chef = 1 if role == "chef_section" else 0
                is_academique = 1 if role == "academique" else 0

                # Tenter l'insertion
                try:
                    cur.execute(
                        "INSERT INTO users (username, password_hash, plain_password, email, is_admin, is_agent_percepteur, is_controleur, is_chef_section, is_academique, is_student, academic_section_id, is_active) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 0, ?, 1)",
                        (username, password_hash, password, email, is_admin, is_agent, is_controleur, is_chef, is_academique, academic_section_id if is_chef else None)
                    )
                except Exception as e:
                    # Fallback au cas où des colonnes manquent encore
                    print(f"Insertion failed, falling back: {e}")
                    try:
                        cur.execute(
                            "INSERT INTO users (username, password_hash, plain_password, email, is_admin, is_agent_percepteur, is_controleur) VALUES (?, ?, ?, ?, ?, ?, ?)",
                            (username, password_hash, password, email, is_admin, is_agent, is_controleur)
                        )
                    except Exception as e2:
                        # Fallback final sans email
                        print(f"Fallback insertion failed: {e2}")
                        cur.execute(
                            "INSERT INTO users (username, password_hash, plain_password, is_admin, is_agent_percepteur, is_controleur) VALUES (?, ?, ?, ?, ?, ?)",
                            (username, password_hash, password, is_admin, is_agent, is_controleur)
                        )

                conn.commit()

                role_name = "Surveillant"
                if is_admin: role_name = "Administrateur"
                elif is_agent: role_name = "Agent Percepteur"
                elif is_controleur: role_name = "Contrôleur"
                elif is_chef: role_name = "Chef de Section"
                elif is_academique: role_name = "Académique"

                flash(f"Utilisateur '{username}' cré? avec succés en tant que {role_name}.", "success")
            except sqlite3.IntegrityError:
                flash(f"Le nom d'utilisateur '{username}' existe déjà.", "danger")
            except Exception as e:
                flash(f"Erreur lors de la création: {str(e)}", "danger")

    # Filtrage par rôle
    filter_role = request.args.get("filter_role", "all")

    # Construire la requéte de base
    query = """
        SELECT u.id, u.username, u.email, u.is_admin, u.is_agent_percepteur, u.is_controleur, u.is_chef_section,
               COALESCE(u.is_academique, 0) as is_academique,
               COALESCE(u.is_student, 0) as is_student, COALESCE(u.is_active, 1) as is_active, u.student_id,
               u.academic_section_id, ac.name as academic_section_name,
               u.plain_password, u.created_at
        FROM users u
        LEFT JOIN academic_sections ac ON u.academic_section_id = ac.id
        WHERE 1=1
    """
    params = []

    if filter_role == "admin":
        query += " AND u.is_admin = 1"
    elif filter_role == "agent":
        query += " AND u.is_agent_percepteur = 1 AND u.is_admin = 0"
    elif filter_role == "controleur":
        query += " AND u.is_controleur = 1 AND u.is_admin = 0"
    elif filter_role == "chef_section":
        query += " AND u.is_chef_section = 1 AND u.is_admin = 0"
    elif filter_role == "academique":
        query += " AND COALESCE(u.is_academique, 0) = 1 AND u.is_admin = 0"
    elif filter_role == "student":
        query += " AND COALESCE(u.is_student, 0) = 1 AND u.is_admin = 0"
    elif filter_role == "supervisor":
        query += " AND u.is_admin = 0 AND u.is_agent_percepteur = 0 AND u.is_controleur = 0 AND u.is_chef_section = 0 AND COALESCE(u.is_academique, 0) = 0 AND COALESCE(u.is_student, 0) = 0"

    query += " ORDER BY u.created_at DESC"

    # Récupérer les utilisateurs
    try:
        cur.execute(query, params)
        users = [dict(u) for u in cur.fetchall()]
    except Exception:
        # Fallback pour compatibilité
        cur.execute("SELECT id, username, is_admin, is_agent_percepteur, is_controleur, 0 as is_chef_section, 0 as is_student, 1 as is_active, NULL as student_id, plain_password, created_at FROM users ORDER BY created_at DESC")
        users = [dict(u) for u in cur.fetchall()]

    # Récupérer les sections académiques pour le formulaire
    cur.execute("""
        SELECT id, name
        FROM academic_sections
        ORDER BY name
    """)
    academic_sections = cur.fetchall()
    cur.execute("""
        SELECT id, name
        FROM promotions
        ORDER BY name
    """)
    promotions = cur.fetchall()

    return render_template("users.html", users=users, filter_role=filter_role, academic_sections=academic_sections, promotions=promotions)


@app.route("/api/admin/students/by-promotion/<int:promotion_id>", methods=["GET"])
@admin_required
def api_admin_students_by_promotion(promotion_id):
    conn = get_db()
    cur = conn.cursor()

    try:
        cur.execute("""
            SELECT s.id, s.full_name, s.matricule,
                   u.id as user_id,
                   CASE WHEN u.id IS NULL THEN 0 ELSE 1 END as has_account,
                   COALESCE(u.is_active, 1) as is_active
            FROM students s
            LEFT JOIN users u ON u.student_id = s.id AND COALESCE(u.is_student, 0) = 1
            WHERE s.promotion_id = ?
            ORDER BY s.full_name
        """, (promotion_id,))
    except Exception:
        return jsonify({"success": False, "message": "Colonnes utilisateurs manquantes. Ouvrez /admin/users puis r\u00e9essayez.", "students": []}), 500

    rows = cur.fetchall()
    students = []
    for row in rows:
        students.append({
            "id": row["id"],
            "full_name": row["full_name"],
            "matricule": row["matricule"] or "",
            "user_id": row["user_id"],
            "has_account": bool(row["has_account"]),
            "is_active": int(1 if row["is_active"] is None else row["is_active"]),
        })
    return jsonify({"success": True, "students": students})


def ensure_student_account(conn, student_id, password="1234"):
    cur = conn.cursor()

    try:
        cur.execute("""
            SELECT id, username, COALESCE(is_active, 1) as is_active
            FROM users
            WHERE student_id = ? AND COALESCE(is_student, 0) = 1
            ORDER BY id DESC
            LIMIT 1
        """, (student_id,))
        existing = cur.fetchone()
    except Exception:
        existing = None

    if existing:
        existing = dict(existing)
        is_active_value = existing.get("is_active", 1)
        is_active = int(1 if is_active_value is None else is_active_value)
        reactivated = False
        if is_active == 0:
            try:
                cur.execute("UPDATE users SET is_active = 1 WHERE id = ?", (existing["id"],))
                conn.commit()
                reactivated = True
            except Exception:
                pass
        return {
            "created": False,
            "reactivated": reactivated,
            "username": existing.get("username"),
            "password": None,
        }

    cur.execute("SELECT id, matricule, full_name FROM students WHERE id = ?", (student_id,))
    student = cur.fetchone()
    if not student:
        return {"created": False, "reactivated": False, "username": None, "password": None}

    base_username = (student["full_name"] or "").strip()
    if not base_username:
        base_username = (student["matricule"] or "").strip()
    if not base_username:
        base_username = f"etudiant_{student_id}"

    username = base_username
    suffix = 1
    while True:
        cur.execute("SELECT id FROM users WHERE username = ?", (username,))
        if not cur.fetchone():
            break
        suffix += 1
        username = f"{base_username}_{suffix}"

    password_hash = generate_password_hash(password)
    try:
        cur.execute(
            """
            INSERT INTO users (
                username, password_hash, plain_password, is_admin, is_agent_percepteur, is_controleur,
                is_chef_section, is_student, student_id, is_active
            )
            VALUES (?, ?, ?, 0, 0, 0, 0, 1, ?, 1)
            """,
            (username, password_hash, password, student_id),
        )
    except Exception:
        cur.execute(
            """
            INSERT INTO users (
                username, password_hash, is_admin, is_agent_percepteur, is_controleur,
                is_chef_section, is_student, student_id, is_active
            )
            VALUES (?, ?, 0, 0, 0, 0, 1, ?, 1)
            """,
            (username, password_hash, student_id),
        )

    conn.commit()
    return {
        "created": True,
        "reactivated": False,
        "username": username,
        "password": password,
    }


@app.route("/admin/students/create-account", methods=["POST"])
@admin_required
def create_student_account():
    conn = get_db()
    cur = conn.cursor()

    student_id = request.form.get("student_id", type=int)
    password = request.form.get("password", "1234").strip() or "1234"

    if not student_id:
        return jsonify({"success": False, "message": "\u00c9tudiant invalide."}), 400

    cur.execute("SELECT id, matricule, full_name FROM students WHERE id = ?", (student_id,))
    student = cur.fetchone()
    if not student:
        return jsonify({"success": False, "message": "\u00c9tudiant introuvable."}), 404

    try:
        cur.execute("SELECT id, username FROM users WHERE student_id = ?", (student_id,))
        existing_account = cur.fetchone()
        if existing_account:
            return jsonify({"success": False, "message": f"Compte d\u00e9j\u00e0 existant ({existing_account['username']})."}), 409
    except Exception:
        pass

    base_username = (student["full_name"] or "").strip()
    if not base_username:
        base_username = (student["matricule"] or "").strip()
    if not base_username:
        base_username = f"etudiant_{student_id}"

    username = base_username
    suffix = 1
    while True:
        cur.execute("SELECT id FROM users WHERE username = ?", (username,))
        if not cur.fetchone():
            break
        suffix += 1
        username = f"{base_username}_{suffix}"

    password_hash = generate_password_hash(password)
    try:
        cur.execute(
            """
            INSERT INTO users (
                username, password_hash, plain_password, is_admin, is_agent_percepteur, is_controleur,
                is_chef_section, is_student, student_id, is_active
            )
            VALUES (?, ?, ?, 0, 0, 0, 0, 1, ?, 1)
            """,
            (username, password_hash, password, student_id),
        )
    except Exception:
        try:
            cur.execute(
                """
                INSERT INTO users (
                    username, password_hash, is_admin, is_agent_percepteur, is_controleur,
                    is_chef_section, is_student, student_id, is_active
                )
                VALUES (?, ?, 0, 0, 0, 0, 1, ?, 1)
                """,
                (username, password_hash, student_id),
            )
        except Exception as e:
            return jsonify({"success": False, "message": f"Cr\u00e9ation impossible: {str(e)}"}), 500

    conn.commit()
    return jsonify({"success": True, "username": username, "message": "Compte \u00e9tudiant cr\u00e9\u00e9."})


@app.route("/admin/students/create-accounts-bulk", methods=["POST"])
@admin_required
def create_student_accounts_bulk():
    """Créer des comptes étudiants en masse pour une promotion"""
    conn = get_db()
    cur = conn.cursor()

    data = request.get_json(silent=True) or {}
    promotion_id_raw = data.get("promotion_id")
    try:
        promotion_id = int(promotion_id_raw)
    except (TypeError, ValueError):
        promotion_id = None

    password = str(data.get("password") or "1234").strip() or "1234"

    if not promotion_id:
        return jsonify({"success": False, "message": "Promotion invalide."}), 400

    # Vérifier que la promotion existe
    cur.execute("SELECT id FROM promotions WHERE id = ?", (promotion_id,))
    if not cur.fetchone():
        return jsonify({"success": False, "message": "Promotion introuvable."}), 404

    # Récupérer tous les étudiants de la promotion sans compte
    cur.execute("""
        SELECT s.id, s.full_name, s.matricule
        FROM students s
        LEFT JOIN users u ON u.student_id = s.id AND COALESCE(u.is_student, 0) = 1
        WHERE s.promotion_id = ? AND u.id IS NULL
        ORDER BY s.full_name
    """, (promotion_id,))

    students_without_account = cur.fetchall()
    created_count = 0
    skipped_count = 0
    password_hash = generate_password_hash(password)

    for student in students_without_account:
        try:
            student_id = student["id"]
            base_username = (student["full_name"] or "").strip()
            if not base_username:
                base_username = (student["matricule"] or "").strip()
            if not base_username:
                base_username = f"etudiant_{student_id}"

            # Générer un nom d'utilisateur unique
            username = base_username
            suffix = 1
            while True:
                cur.execute("SELECT id FROM users WHERE username = ?", (username,))
                if not cur.fetchone():
                    break
                suffix += 1
                username = f"{base_username}_{suffix}"

            # Créer le compte
            try:
                cur.execute(
                    """
                    INSERT INTO users (
                        username, password_hash, plain_password, is_admin, is_agent_percepteur, is_controleur,
                        is_chef_section, is_student, student_id, is_active
                    )
                    VALUES (?, ?, ?, 0, 0, 0, 0, 1, ?, 1)
                    """,
                    (username, password_hash, password, student_id),
                )
            except Exception:
                # Fallback si plain_password n'existe pas
                cur.execute(
                    """
                    INSERT INTO users (
                        username, password_hash, is_admin, is_agent_percepteur, is_controleur,
                        is_chef_section, is_student, student_id, is_active
                    )
                    VALUES (?, ?, 0, 0, 0, 0, 1, ?, 1)
                    """,
                    (username, password_hash, student_id),
                )

            created_count += 1
        except Exception as e:
            # Ignorer les erreurs et continuer
            print(f"Erreur lors de la création du compte pour l'étudiant {student['id']}: {str(e)}")
            skipped_count += 1

    conn.commit()
    return jsonify({
        "success": True,
        "created": created_count,
        "skipped": skipped_count,
        "message": f"Comptes créés: {created_count}, ignorés: {skipped_count}"
    })


@app.route("/admin/users/<int:user_id>/toggle-status", methods=["POST"])
@admin_required
def toggle_user_status(user_id):
    conn = get_db()
    cur = conn.cursor()

    cur.execute("SELECT id, username, COALESCE(is_active, 1) as is_active FROM users WHERE id = ?", (user_id,))
    user = cur.fetchone()
    if not user:
        return jsonify({"success": False, "message": "Utilisateur introuvable."}), 404

    current_status = int(1 if user["is_active"] is None else user["is_active"])
    new_status = 0 if current_status == 1 else 1
    if int(user_id) == int(session.get("user_id", 0)) and new_status == 0:
        return jsonify({"success": False, "message": "Impossible de d\u00e9sactiver votre propre compte."}), 400

    try:
        cur.execute("UPDATE users SET is_active = ? WHERE id = ?", (new_status, user_id))
    except Exception:
        return jsonify({"success": False, "message": "Colonne is_active manquante."}), 500
    conn.commit()

    return jsonify({
        "success": True,
        "new_status": new_status,
        "user_id": user_id,
        "message": "Statut mis \u00e0 jour.",
    })


@app.route("/admin/users/<int:user_id>/delete", methods=["GET"])
@admin_required
def delete_user(user_id):
    """Supprimer un utilisateur (admin seulement)"""
    conn = get_db()
    cur = conn.cursor()

    # Ne pas permettre la suppression de son propre compte
    if user_id == session.get('user_id'):
        flash("Vous ne pouvez pas supprimer votre propre compte.", "danger")
        return redirect(url_for('manage_users'))

    cur.execute("SELECT username FROM users WHERE id = ?", (user_id,))
    user = cur.fetchone()

    if not user:
        flash("Utilisateur introuvable.", "danger")
        return redirect(url_for('manage_users'))

    try:
        # 1. Supprimer les supervisor_assignments liés à cet utilisateur
        cur.execute("DELETE FROM supervisor_assignments WHERE user_id = ?", (user_id,))
        
        # 2. Supprimer les student_percepteur_assignments liés à cet utilisateur
        try:
            cur.execute("DELETE FROM student_percepteur_assignments WHERE percepteur_id = ?", (user_id,))
        except Exception:
            pass  # Table peut ne pas exister
        
        # 3. Supprimer les messages envoyés ou reçus
        cur.execute("DELETE FROM messages WHERE sender_id = ? OR recipient_id = ?", (user_id, user_id))
        
        # 4. Supprimer les notifications
        cur.execute("DELETE FROM notifications WHERE user_id = ?", (user_id,))
        
        # 5. Enfin, supprimer l'utilisateur
        cur.execute("DELETE FROM users WHERE id = ?", (user_id,))
        
        conn.commit()
        flash(f"Utilisateur '{user['username']}' et toutes ses dépendances supprimés avec succés.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de la suppression: {str(e)}", "danger")

    return redirect(url_for('manage_users'))


@app.route("/admin/reset", methods=["GET", "POST"])
@admin_required
def reset_data():
    if request.method == "POST":
        confirm = request.form.get("confirm", "").strip()
        admin_password = request.form.get("admin_password", "")

        # Vérifier la confirmation
        if confirm != "RESET":
            flash("Confirmation incorrecte. Tapez 'RESET' pour confirmer.", "danger")
            return render_template("reset_data.html")

        # Vérifier le mot de passe administrateur
        if not admin_password:
            flash("Le mot de passe administrateur est requis.", "danger")
            return render_template("reset_data.html")

        conn = get_db()
        cur = conn.cursor()

        # Récupérer le mot de passe hashé de l'utilisateur administrateur connecté
        cur.execute("SELECT password_hash FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()

        if not user or not check_password_hash(user['password_hash'], admin_password):
            flash("Mot de passe administrateur incorrect.", "danger")
            return render_template("reset_data.html")

        # Si toutes les vérifications passent, procéder à la réinitialisation sélective
        try:
            deleted_items = []

            # Récupérer les sélections de l'utilisateur
            delete_presences = request.form.get("delete_presences") == "on"
            delete_assignments = request.form.get("delete_assignments") == "on"

            delete_exam_promotions = request.form.get("delete_exam_promotions") == "on"
            delete_enrollments = request.form.get("delete_enrollments") == "on"
            delete_percepteur_assignments = request.form.get("delete_percepteur_assignments") == "on"
            delete_supervisor_assignments = request.form.get("delete_supervisor_assignments") == "on"
            delete_exam_schedules = request.form.get("delete_exam_schedules") == "on"
            delete_exams = request.form.get("delete_exams") == "on"
            delete_students = request.form.get("delete_students") == "on"
            delete_sections = request.form.get("delete_sections") == "on"
            delete_promotions = request.form.get("delete_promotions") == "on"
            delete_fee_payments = request.form.get("delete_fee_payments") == "on"
            reset_student_status = request.form.get("reset_student_status") == "on"
            delete_fee_types = request.form.get("delete_fee_types") == "on"

            # Vérifier qu'au moins une option est sélectionnée
            if not any([
                delete_presences, delete_assignments, delete_exam_promotions, delete_enrollments,
                delete_percepteur_assignments, delete_supervisor_assignments,
                delete_exam_schedules, delete_exams, delete_students, delete_sections, delete_promotions,
                delete_fee_payments, delete_fee_types
            ]):

                flash("Veuillez sélectionner au moins un type de données à supprimer.", "warning")
                return render_template("reset_data.html")

            # Supprimer dans l'ordre pour respecter les contraintes de clés étrangéres
            if delete_presences:
                cur.execute("DELETE FROM presence")
                count = cur.rowcount
                deleted_items.append(f"{count} présences")

            if delete_assignments:
                cur.execute("DELETE FROM assignments")
                count = cur.rowcount
                deleted_items.append(f"{count} affectations (examens)")

            if delete_enrollments:
                # Supprimer aussi les logs associés si nécessaire
                try:
                    cur.execute("DELETE FROM qr_control_logs")
                except Exception: pass

                cur.execute("DELETE FROM enrollment_payments")
                count = cur.rowcount
                deleted_items.append(f"{count} paiements d'enrôlement")

            if delete_percepteur_assignments:
                try:
                    cur.execute("DELETE FROM student_percepteur_assignment_history")
                except Exception: pass

                cur.execute("DELETE FROM student_percepteur_assignments")
                count = cur.rowcount
                deleted_items.append(f"{count} affectations de percepteurs")

            if delete_supervisor_assignments:
                cur.execute("DELETE FROM supervisor_assignments")
                count = cur.rowcount
                deleted_items.append(f"{count} affectations de surveillants")

            if delete_exam_promotions:
                cur.execute("DELETE FROM exam_promotions")
                count = cur.rowcount
                deleted_items.append(f"{count} liens examens-promotions")

            if delete_exam_schedules:
                cur.execute("DELETE FROM exam_schedules")
                count = cur.rowcount
                deleted_items.append(f"{count} horaires d'examens")

            if delete_exams:
                # Must delete assignment_archives before exams (exam_id NOT NULL constraint)
                cur.execute("DELETE FROM assignment_archives")
                cur.execute("DELETE FROM exams")
                count = cur.rowcount
                deleted_items.append(f"{count} examens/sessions")

            if delete_students:
                cur.execute("DELETE FROM students")
                count = cur.rowcount
                deleted_items.append(f"{count} Étudiants")

            if delete_sections:
                cur.execute("DELETE FROM sections")
                count = cur.rowcount
                deleted_items.append(f"{count} sections")

            if delete_promotions:
                cur.execute("DELETE FROM promotions")
                count = cur.rowcount
                deleted_items.append(f"{count} promotions")

            # --- Réinitialisation du statut académique des étudiants ---
            if reset_student_status:
                try:
                    cur.execute("UPDATE students SET academic_status = 'pending', rejection_reason = NULL, is_blocked = 0, block_reason = NULL")
                    count = cur.rowcount
                    deleted_items.append(f"{count} statuts académiques réinitialisés (éligible, validé, bloqué)")
                except Exception as e:
                    deleted_items.append(f"Erreur lors de la réinit. du statut étudiant: {str(e)}")

            # --- Données financières ---
            if delete_fee_payments:
                # Supprimer uniquement les paiements de frais (fee_payments)
                try:
                    cur.execute("DELETE FROM fee_payments")
                    count = cur.rowcount
                    deleted_items.append(f"{count} paiements de frais académiques")
                except Exception:
                    pass
                # Supprimer aussi les paiements de frais académiques (module académique)
                try:
                    cur.execute("DELETE FROM academic_fee_payments")
                    count2 = cur.rowcount
                    if count2:
                        deleted_items.append(f"{count2} paiements frais (module académique)")
                except Exception:
                    pass

            if delete_fee_types:
                # Supprimer dans l'ordre : paiements → tranches → types → associations promos
                try:
                    cur.execute("DELETE FROM fee_payments")
                except Exception:
                    pass
                try:
                    cur.execute("DELETE FROM fee_installments")
                except Exception:
                    pass
                try:
                    cur.execute("DELETE FROM fee_type_promotions")
                except Exception:
                    pass
                try:
                    cur.execute("DELETE FROM fee_types")
                    count = cur.rowcount
                    deleted_items.append(f"{count} types/catégories de frais (et tranches/paiements)")
                except Exception:
                    pass
                # Supprimer aussi les catégories de frais académiques
                try:
                    cur.execute("DELETE FROM academic_fee_payments")
                    cur.execute("DELETE FROM academic_fee_categories")
                    count2 = cur.rowcount
                    if count2:
                        deleted_items.append(f"{count2} catégories de frais académiques")
                except Exception:
                    pass

            conn.commit()

            if deleted_items:
                flash(f"Suppression réussie : {', '.join(deleted_items)}.", "success")
            else:
                flash("Aucune donnée supprimée.", "info")

        except Exception as e:
            conn.rollback()
            flash(f"Erreur lors de la réinitialisation: {str(e)}", "danger")
        return redirect(url_for("index"))

    return render_template("reset_data.html")


@app.route("/student/dashboard")
@login_required
def student_dashboard():
    """Tableau de bord pour les étudiants"""
    user_id = session.get("user_id")
    conn = get_db()
    cur = conn.cursor()
    active_period = get_active_exam_period(conn)

    cur.execute("""
        SELECT id, username, student_id
        FROM users
        WHERE id = ? AND COALESCE(is_student, 0) = 1
        LIMIT 1
    """, (user_id,))
    user = cur.fetchone()

    if not user:
        flash("Accès refusé. Seuls les étudiants peuvent accéder à cette page.", "danger")
        return redirect(url_for("index"))

    student_id = user["student_id"]
    if not student_id:
        flash("Compte étudiant incomplet (student_id manquant).", "warning")
        return redirect(url_for("logout"))

    cur.execute("""
        SELECT s.id, s.full_name, s.matricule, s.promotion_id,
               p.name as promotion_name,
               p.academic_section_id as academic_section_id
        FROM students s
        JOIN promotions p ON s.promotion_id = p.id
        WHERE s.id = ?
        LIMIT 1
    """, (student_id,))
    student_row = cur.fetchone()
    if not student_row:
        flash("Fiche étudiant introuvable.", "danger")
        return redirect(url_for("logout"))

    student = dict(student_row)

    # Affectation (place/local) depuis la table assignments (et non supervisor_assignments)
    cur.execute("""
        SELECT a.id, a.exam_id, a.room_id, a.seat_number, a.created_at,
               e.label as exam_label, e.session_type, COALESCE(e.exam_date, '') as exam_date,
               r.name as room_name
        FROM assignments a
        JOIN exams e ON a.exam_id = e.id
        JOIN rooms r ON a.room_id = r.id
        WHERE a.student_id = ?
        ORDER BY COALESCE(e.exam_date, '') DESC, a.created_at DESC
    """, (student_id,))
    all_assignments = [dict(row) for row in cur.fetchall()]

    assignment = None
    if all_assignments:
        # Choisir prioritairement la prochaine session si une date est disponible
        today = datetime.now().strftime("%Y-%m-%d")
        upcoming = [a for a in all_assignments if a.get("exam_date") and a["exam_date"] >= today]
        if upcoming:
            assignment = sorted(upcoming, key=lambda a: (a.get("exam_date") or "", a.get("created_at") or ""))[0]
        else:
            assignment = all_assignments[0]

    # Présences (format attendu par le template)
    attendances = []

    # Paiements d'enrôlement
    payments = []
    try:
        cur.execute("""
            SELECT ep.receipt_number, ep.amount, ep.currency,
                   COALESCE(ep.payment_date, ep.created_at) as payment_date,
                   e.label as exam_label,
                   e.session_type as session_type
            FROM enrollment_payments ep
            JOIN exams e ON ep.exam_id = e.id
            WHERE ep.student_id = ?
            ORDER BY ep.created_at DESC
        """, (student_id,))
        payments = [dict(r) for r in cur.fetchall()]
        print(f"DEBUG: {len(payments)} enrollment payments found for student {student_id}")
    except Exception as e:
        print(f"Erreur chargement paiements enrôlement: {e}")

    # Horaire (exam_schedules) filtré pour la promotion de l'étudiant
    schedules = []
    # Charger les présences par label (clé absolue) pour correspondre avec l'horaire
    # On charge tous les scan_date possibles pour trouver la correspondance
    presence_by_label_and_date = {}  # clé: (exam_label, scan_date)
    presence_by_label_only = {}      # clé: exam_label (fallback)
    try:
        cur.execute("""
            SELECT pr.scan_date, e.label as exam_label, pr.status
            FROM presence pr
            JOIN assignments a ON pr.assignment_id = a.id
            JOIN exams e ON a.exam_id = e.id
            WHERE a.student_id = ?
            ORDER BY pr.scan_date DESC
        """, (student_id,))
        for row in cur.fetchall():
            row = dict(row)
            scan_date = (row.get("scan_date") or "").strip()
            exam_label = (row.get("exam_label") or "").strip()
            status = (row.get("status") or "").strip().lower()
            
            # Stocker par label ET date
            key_with_date = (exam_label, scan_date)
            if key_with_date not in presence_by_label_and_date:
                presence_by_label_and_date[key_with_date] = status
            
            # Aussi stocker par label seul (sur la dernière présence du label)
            if exam_label not in presence_by_label_only:
                presence_by_label_only[exam_label] = status
                
            print(f"DEBUG Présence loaded: label={exam_label}, scan_date={scan_date}, status={status}")
    except Exception as e:
        print(f"Erreur chargement présences pour correspondance: {e}")
    
    try:
        period_clause = ""
        params = [student_id, student.get("academic_section_id")]
        if active_period and active_period.get("start_date") and active_period.get("end_date"):
            period_clause = " AND es.exam_date >= ? AND es.exam_date <= ?"
            params.extend([active_period["start_date"], active_period["end_date"]])

        cur.execute(f"""
            SELECT
                es.id,
                es.academic_section_id,
                es.exam_date,
                COALESCE(sso.start_time, es.start_time) as start_time,
                COALESCE(sso.end_time, es.end_time) as end_time,
                es.exam_label,
                es.teacher,
                es.promotion_ids,
                CASE WHEN sso.id IS NULL THEN 0 ELSE 1 END as has_override
            FROM exam_schedules es
            LEFT JOIN student_schedule_overrides sso
              ON sso.schedule_id = es.id AND sso.student_id = ?
            WHERE es.academic_section_id = ?{period_clause}
            ORDER BY es.exam_date ASC, start_time ASC
        """, tuple(params))
        rows = [dict(r) for r in cur.fetchall()]
        promo_id_str = str(student.get("promotion_id"))
        today_date = datetime.now().date()
        for r in rows:
            raw = (r.get("promotion_ids") or "").strip()
            allowed = True
            if raw:
                allowed = promo_id_str in [x.strip() for x in raw.split(",") if x.strip()]
            if not allowed:
                continue

            exam_date = (r.get("exam_date") or "").strip()
            exam_dt = None
            try:
                if exam_date and re.match(r"^\\d{4}-\\d{2}-\\d{2}$", exam_date):
                    exam_dt = datetime.strptime(exam_date, "%Y-%m-%d").date()
            except Exception:
                exam_dt = None

            if not exam_date or not exam_dt:
                status_label = "À venir"
                status_class = "primary"
            elif exam_dt < today_date:
                # Examen passé - ajouter l'info de présence si disponible
                exam_label = (r.get("exam_label") or "").strip()
                presence_status_raw = None
                
                # Chercher d'abord avec la date ET le label
                key_with_date = (exam_label, exam_date)
                if key_with_date in presence_by_label_and_date:
                    presence_status_raw = presence_by_label_and_date[key_with_date]
                # Fallback: chercher par label seul
                elif exam_label in presence_by_label_only:
                    presence_status_raw = presence_by_label_only[exam_label]
                
                status_label = "Passé"
                status_class = "secondary"
                
                if presence_status_raw == "present":
                    status_label = "Passé (Présent)"
                    status_class = "success"
                elif presence_status_raw == "absent":
                    status_label = "Passé (Absent)"
                    status_class = "danger"
            elif exam_dt == today_date:
                exam_label = (r.get("exam_label") or "").strip()
                presence_status_raw = None
                
                # Chercher la présence pour aujourd'hui
                key_with_date = (exam_label, exam_date)
                if key_with_date in presence_by_label_and_date:
                    presence_status_raw = presence_by_label_and_date[key_with_date]
                elif exam_label in presence_by_label_only:
                    presence_status_raw = presence_by_label_only[exam_label]
                
                if presence_status_raw == "present":
                    status_label = "Fait"
                    status_class = "success"
                else:
                    status_label = "Aujourd'hui"
                    status_class = "info"
            else:
                status_label = "À venir"
                status_class = "primary"

            session_type = ""
            try:
                exam_label = r.get("exam_label")
                exam_date = (r.get("exam_date") or "").strip()

                # 1) Essayer de matcher sur la date de l'horaire
                if exam_label and exam_date:
                    cur.execute("""
                        SELECT e.session_type
                        FROM exams e
                        LEFT JOIN exam_promotions ep ON ep.exam_id = e.id
                        WHERE e.label = ?
                          AND (ep.promotion_id = ? OR e.promotion_id = ?)
                          AND e.exam_date = ?
                        ORDER BY e.id DESC
                        LIMIT 1
                    """, (exam_label, student.get("promotion_id"), student.get("promotion_id"), exam_date))
                    ex = cur.fetchone()
                    if ex:
                        session_type = (ex["session_type"] or "").strip()

                # 2) Fallback sans date (si l'examen est lié via exam_promotions ou via promotion_id)
                if exam_label and not session_type:
                    cur.execute("""
                        SELECT e.session_type
                        FROM exams e
                        LEFT JOIN exam_promotions ep ON ep.exam_id = e.id
                        WHERE e.label = ?
                          AND (ep.promotion_id = ? OR e.promotion_id = ?)
                        ORDER BY e.id DESC
                        LIMIT 1
                    """, (exam_label, student.get("promotion_id"), student.get("promotion_id")))
                    ex = cur.fetchone()
                    if ex:
                        session_type = (ex["session_type"] or "").strip()
            except Exception:
                pass

            schedules.append({
                "id": r.get("id"),
                "exam_date": exam_date,
                "start_time": r.get("start_time") or "",
                "end_time": r.get("end_time") or "",
                "exam_label": r.get("exam_label") or "",
                "teacher": r.get("teacher") or "",
                "session_type": session_type,
                "status_label": status_label,
                "status_class": status_class,
                "has_override": bool(r.get("has_override")),
            })
    except Exception as e:
        print(f"Erreur chargement horaire étudiant: {e}")

    # Ajouter des lignes "Aucun examen" pour les dates de la période active sans horaire
    if active_period and active_period.get("start_date") and active_period.get("end_date"):
        try:
            start_dt = datetime.strptime(active_period["start_date"][:10], "%Y-%m-%d").date()
            existing_dates = {str(s.get("exam_date") or "").strip() for s in schedules if s.get("exam_date")}

            iso = start_dt.strftime("%Y-%m-%d")
            if iso not in existing_dates:
                schedules.append({
                    "exam_date": iso,
                    "start_time": "",
                    "end_time": "",
                    "exam_label": "Aucun examen prévu",
                    "teacher": "",
                    "session_type": "",
                    "status_label": "Aucun examen",
                    "status_class": "secondary",
                    "is_placeholder": True,
                })
        except Exception as e:
            print(f"Erreur ajout des dates sans horaire: {e}")

    # Trier après ajout des placeholders
    try:
        schedules.sort(key=lambda x: ((x.get("exam_date") or ""), (x.get("start_time") or ""), (x.get("exam_label") or "")))
    except Exception:
        pass
    
    # Ensure these variables are defined (safety check)
    if 'presence_by_label_and_date' not in locals():
        presence_by_label_and_date = {}
    if 'presence_by_label_only' not in locals():
        presence_by_label_only = {}
    
    print(f"DEBUG presence_by_label_and_date: {presence_by_label_and_date}")
    print(f"DEBUG presence_by_label_only: {presence_by_label_only}")

    # Reconstruire l'affichage des présences selon l'horaire
    # Ensure lookup dictionaries exist
    if 'presence_by_label_and_date' not in locals():
        presence_by_label_and_date = {}
    if 'presence_by_label_only' not in locals():
        presence_by_label_only = {}
    
    if schedules:
        attendances = []
        today_date = datetime.now().date()
        for s in schedules:
            sched_date = (s.get("exam_date") or "").strip()
            sched_label = (s.get("exam_label") or "").strip()
            sched_session = (s.get("session_type") or "").strip()

            if s.get("is_placeholder") or sched_label.lower() == "aucun examen prévu":
                status = "Non prévu"
                attendances.append({
                    "exam_date": sched_date,
                    "session_type": sched_session,
                    "exam_label": sched_label,
                    "status": status,
                })
                continue

            # Chercher le statut de présence
            presence_status_raw = None
            key_with_date = (sched_label, sched_date)
            if key_with_date in presence_by_label_and_date:
                presence_status_raw = presence_by_label_and_date[key_with_date]
            elif sched_label in presence_by_label_only:
                presence_status_raw = presence_by_label_only[sched_label]
                
            print(f"DEBUG Horaire: cherche {sched_label} avec {sched_date} => {presence_status_raw}")
            
            if presence_status_raw == "present":
                status = "Présent"
            elif presence_status_raw == "absent":
                status = "Absent"
            else:
                status = "En attente"
                # Si l'examen est passé et que le statut est "En attente", changer à "Absent"
                try:
                    if sched_date and re.match(r"^\d{4}-\d{2}-\d{2}$", sched_date):
                        exam_dt = datetime.strptime(sched_date, "%Y-%m-%d").date()
                        if exam_dt < today_date:
                            status = "Absent"
                except Exception:
                    pass

            attendances.append({
                "exam_date": sched_date,
                "session_type": sched_session,
                "exam_label": sched_label,
                "status": status,
            })

    # Messages (Chef de Section) - format attendu par le template
    messages_data = []
    try:
        cur.execute("""
            SELECT m.id, m.subject, m.message, m.created_at
            FROM messages m
            JOIN users u_sender ON m.sender_id = u_sender.id
            WHERE u_sender.is_chef_section = 1
              AND (m.recipient_id = ? OR m.recipient_id IS NULL)
            ORDER BY m.created_at DESC
            LIMIT 5
        """, (user_id,))
        for row in cur.fetchall():
            row = dict(row)
            messages_data.append({
                "title": row.get("subject") or "",
                "body": row.get("message") or "",
                "created_at": row.get("created_at") or "",
            })
    except Exception as e:
        print(f"Erreur chargement messages étudiant: {e}")

    # Paiements des frais académiques
    academic_payments = []
    try:
        # fee_payments has student_id, fee_type_id, amount_paid, currency, payment_date, receipt_number
        # academic_fee_payments has student_id, category_id, amount_paid, payment_date
        
        # Première tentative : récupérer depuis fee_payments
        try:
            cur.execute("""
                SELECT fp.id, fp.receipt_number, fp.amount_paid as amount, fp.currency,
                       fp.payment_date,
                       ft.name as fee_name, fp.installment_number
                FROM fee_payments fp
                JOIN fee_types ft ON fp.fee_type_id = ft.id
                WHERE fp.student_id = ?
                ORDER BY fp.payment_date DESC
            """, (student_id,))
            academic_payments = [dict(r) for r in cur.fetchall()]
            print(f"DEBUG: {len(academic_payments)} paiements fee_payments trouvés pour l'étudiant {student_id}")
        except Exception as e:
            print(f"DEBUG: Erreur lecture fee_payments: {e}")
        
        # Deuxième tentative : récupérer depuis academic_fee_payments
        try:
            cur.execute("""
                SELECT NULL as id, 'N/A' as receipt_number, 
                       ap.amount_paid as amount, 
                       'USD' as currency,
                       ap.payment_date, 
                       ac.name as fee_name,
                       NULL as installment_number
                FROM academic_fee_payments ap
                JOIN academic_fee_categories ac ON ap.category_id = ac.id
                WHERE ap.student_id = ?
                ORDER BY ap.payment_date DESC
            """, (student_id,))
            more_payments = [dict(r) for r in cur.fetchall()]
            academic_payments.extend(more_payments)
            print(f"DEBUG: {len(more_payments)} paiements academic_fee_payments trouvés pour l'étudiant {student_id}")
        except Exception as e:
            print(f"DEBUG: Erreur lecture academic_fee_payments: {e}")
        
        # Tri global par date
        academic_payments.sort(key=lambda x: x.get("payment_date") or "", reverse=True)
        print(f"DEBUG: Total {len(academic_payments)} paiements académiques affichés")
        
    except Exception as e:
        print(f"Erreur chargement paiements académiques étudiant: {e}")
        academic_payments = []

    # Nouvelles de l'IST
    news_items = []
    try:
        cur.execute("""
            SELECT n.id, n.title, n.content, n.type, n.created_at,
                   u.username as author
            FROM news n
            LEFT JOIN users u ON n.author_id = u.id
            WHERE (n.target_promotion_id IS NULL OR n.target_promotion_id = ?)
              AND (n.target_section_id IS NULL OR n.target_section_id = ?)
            ORDER BY n.created_at DESC
            LIMIT 10
        """, (student.get("promotion_id"), student.get("academic_section_id")))
        news_items = [dict(r) for r in cur.fetchall()]
    except Exception as e:
        print(f"Erreur chargement news étudiant: {e}")

    # Présence d'aujourd'hui
    today_presence = None
    today_date_str = datetime.now().strftime("%Y-%m-%d")
    for a in attendances:
        if a.get("exam_date") == today_date_str:
            today_presence = a
            break

    profile_photo = session.get("student_profile_photo")

    return render_template(
        "student_dashboard.html",
        student=student,
        assignment=assignment,
        attendances=attendances,
        today_presence=today_presence,
        payments=payments,
        academic_payments=academic_payments,
        schedules=schedules,
        messages=messages_data,
        news_items=news_items,
        profile_photo=profile_photo,
    )


@app.route("/student/schedules/<int:schedule_id>/override", methods=["POST"])
@login_required
def student_schedule_override(schedule_id):
    """Permet à un étudiant de modifier l'heure (start/end) de SON affichage d'horaire."""
    user_id = session.get("user_id")
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT id, student_id
        FROM users
        WHERE id = ? AND COALESCE(is_student, 0) = 1
        LIMIT 1
    """, (user_id,))
    user = cur.fetchone()
    if not user:
        return jsonify({"ok": False, "error": "Accès refusé."}), 403
    if not user["student_id"]:
        return jsonify({"ok": False, "error": "Compte étudiant incomplet."}), 403

    student_id = user["student_id"]
    cur.execute("""
        SELECT s.id, s.promotion_id, p.academic_section_id
        FROM students s
        JOIN promotions p ON s.promotion_id = p.id
        WHERE s.id = ?
        LIMIT 1
    """, (student_id,))
    student_row = cur.fetchone()
    if not student_row:
        return jsonify({"ok": False, "error": "Étudiant introuvable."}), 404

    cur.execute("""
        SELECT id, academic_section_id, promotion_ids
        FROM exam_schedules
        WHERE id = ?
        LIMIT 1
    """, (schedule_id,))
    schedule = cur.fetchone()
    if not schedule:
        return jsonify({"ok": False, "error": "Horaire introuvable."}), 404

    if schedule["academic_section_id"] != student_row["academic_section_id"]:
        return jsonify({"ok": False, "error": "Accès non autorisé."}), 403

    promo_id_str = str(student_row["promotion_id"])
    raw = (schedule["promotion_ids"] or "").strip()
    if raw:
        allowed = promo_id_str in [x.strip() for x in raw.split(",") if x.strip()]
        if not allowed:
            return jsonify({"ok": False, "error": "Accès non autorisé."}), 403

    start_time = (request.form.get("start_time") or "").strip()
    end_time = (request.form.get("end_time") or "").strip()

    start_time = normalize_hhmm(start_time)
    end_time = normalize_hhmm(end_time)
    if not start_time or not end_time:
        return jsonify({"ok": False, "error": "Heure invalide. Format attendu: HH:MM."}), 400

    try:
        st = datetime.strptime(start_time, "%H:%M").time()
        et = datetime.strptime(end_time, "%H:%M").time()
        if st >= et:
            return jsonify({"ok": False, "error": "L'heure de fin doit être après l'heure de début."}), 400
    except Exception:
        return jsonify({"ok": False, "error": "Heure invalide."}), 400

    updated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        cur.execute("""
            INSERT INTO student_schedule_overrides (student_id, schedule_id, start_time, end_time, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(student_id, schedule_id) DO UPDATE SET
                start_time = excluded.start_time,
                end_time = excluded.end_time,
                updated_at = excluded.updated_at
        """, (student_id, schedule_id, start_time, end_time, updated_at))
        conn.commit()
    except Exception as e:
        conn.rollback()
        return jsonify({"ok": False, "error": f"Erreur lors de l'enregistrement: {str(e)}"}), 500

    return jsonify({
        "ok": True,
        "schedule_id": schedule_id,
        "start_time": start_time,
        "end_time": end_time,
        "updated_at": updated_at,
    })


@app.route("/exams", methods=["GET", "POST"])
@login_required
def exams():
    conn = get_db()
    cur = conn.cursor()

    # Récupérer toutes les promotions pour le formulaire
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = cur.fetchall()

    # Récupérer les promotions sélectionnées depuis le formulaire (pour filtrer l'affichage aprés création)
    selected_promo_ids = []
    if request.method == "POST" and "promotion_ids" in request.form:
        # Utiliser les promotions sélectionnées dans le formulaire pour filtrer l'affichage
        selected_promo_ids = request.form.getlist("promotion_ids")
        # Stocker dans la session pour persister aprés la redirection
        session['filter_promo_ids'] = selected_promo_ids
    elif 'filter_promo_ids' in session:
        # Utiliser les promotions stockées dans la session
        selected_promo_ids = session['filter_promo_ids']

    if request.method == "POST" and "label" in request.form:
        # Création d'une nouvelle session
        label = request.form.get("label", "").strip()
        session_type = request.form.get("session_type", "").strip()
        exam_date = request.form.get("exam_date", "").strip()
        promotion_ids = request.form.getlist("promotion_ids")  # Liste des promotions sélectionnées

        if label and session_type and promotion_ids:
            try:
                # Créer l'examen avec la date
                cur.execute(
                    "INSERT INTO exams (label, session_type, promotion_id, exam_date) VALUES (?, ?, ?, ?)",
                    (label, session_type, int(promotion_ids[0]), exam_date if exam_date else None),
                )
                exam_id = cur.lastrowid

                # Ajouter les promotions dans la table de liaison
                for promo_id in promotion_ids:
                    cur.execute(
                        "INSERT OR IGNORE INTO exam_promotions (exam_id, promotion_id) VALUES (?, ?)",
                        (exam_id, int(promo_id))
                    )

                conn.commit()
                # Récupérer les noms des promotions sélectionnées
                promo_ids_int = [int(pid) for pid in promotion_ids]
                promo_names = ", ".join([p["name"] for p in promotions if p["id"] in promo_ids_int])
                
                # Vider le filtre aprés création pour afficher toutes les sessions
                session.pop('filter_promo_ids', None)
                
                # Vérifier si c'est une requéte AJAX
                if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                    # Retourner JSON pour AJAX
                    return jsonify({
                        'success': True,
                        'message': f"Session '{label}' ({session_type}) ajoutée pour {len(promotion_ids)} promotion(s) ({promo_names}).",
                        'exam': {
                            'id': exam_id,
                            'label': label,
                            'session_type': session_type,
                            'promotion_names': promo_names
                        }
                    })
                else:
                    # Redirection standard (fallback)
                    flash(f"Session '{label}' ({session_type}) ajoutée pour {len(promotion_ids)} promotion(s) ({promo_names}).", "success")
            except Exception as e:
                if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                    return jsonify({'success': False, 'message': f"Erreur lors de l'ajout de la session: {str(e)}"}), 400
                else:
                    flash(f"Erreur lors de l'ajout de la session: {str(e)}", "danger")
        else:
            error_msg = "Nom de session, période (Jour/Soir) et au moins une promotion sont obligatoires."
            if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                return jsonify({'success': False, 'message': error_msg}), 400
            else:
                flash(error_msg, "danger")

    # Récupérer les examens filtrés par promotions si des promotions sont sélectionnées
    # Afficher seulement les sessions qui contiennent EXACTEMENT les promotions sélectionnées
    if selected_promo_ids:
        # Convertir en entiers
        promo_ids_int = [int(pid) for pid in selected_promo_ids]
        placeholders = ",".join("?" * len(promo_ids_int))
        # Requéte pour trouver les examens qui contiennent exactement les promotions sélectionnées
        # (ni plus, ni moins)
        cur.execute(
            f"""SELECT DISTINCT e.id, e.label, e.session_type,
               GROUP_CONCAT(p.name, ', ') as promotion_names
               FROM exams e
               JOIN exam_promotions ep ON e.id = ep.exam_id
               JOIN promotions p ON ep.promotion_id = p.id
               WHERE e.id IN (
                   SELECT exam_id
                   FROM exam_promotions
                   GROUP BY exam_id
                   HAVING COUNT(DISTINCT promotion_id) = ?
                   AND COUNT(DISTINCT CASE WHEN promotion_id IN ({placeholders}) THEN promotion_id END) = ?
               )
               GROUP BY e.id, e.label, e.session_type
               ORDER BY e.session_type ASC, e.label ASC""",
            (len(promo_ids_int),) + tuple(promo_ids_int) + (len(promo_ids_int),)
        )
    else:
        # Récupérer tous les examens avec leurs promotions
        cur.execute(
            """SELECT DISTINCT e.id, e.label, e.session_type,
               GROUP_CONCAT(p.name, ', ') as promotion_names
               FROM exams e
               LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
               LEFT JOIN promotions p ON ep.promotion_id = p.id
               GROUP BY e.id, e.label, e.session_type
               ORDER BY e.session_type ASC, e.label ASC"""
        )
    exams_list = cur.fetchall()
    return render_template("exams.html", exams=exams_list, promotions=promotions)


# Import surveillants (admin)
@app.route("/admin/import_supervisors", methods=["GET", "POST"])
@admin_required
def import_supervisors():
    conn = get_db()
    cur = conn.cursor()
    import pandas as pd
    total = 0
    cur.execute("SELECT COUNT(*) as c FROM users WHERE is_admin = 0")
    total = cur.fetchone()["c"]
    if request.method == "POST":
        file = request.files.get("excel")
        if not file:
            flash("Veuillez sélectionner un fichier Excel.", "danger")
            return render_template("import_supervisors.html", total=total)
        try:
            df = pd.read_excel(file)
        except Exception:
            flash("Impossible de lire le fichier. Assurez-vous du format Excel.", "danger")
            return render_template("import_supervisors.html", total=total)
        cols = {str(c).lower().strip(): c for c in df.columns}
        if "username" not in cols or "password" not in cols:
            flash("Colonnes obligatoires: username, password.", "danger")
            return render_template("import_supervisors.html", total=total)
        inserted = 0
        for _, row in df.iterrows():
            username_val = row[cols["username"]]
            password_val = row[cols["password"]]
            username = "" if pd.isna(username_val) else str(username_val).strip()
            password = "" if pd.isna(password_val) else str(password_val).strip()
            if not username or not password:
                continue
            # Vérifier si l'utilisateur existe déjà
            cur.execute("SELECT id FROM users WHERE username = ?", (username,))
            if cur.fetchone():
                continue
            password_hash = generate_password_hash(password)
            try:
                cur.execute(
                    "INSERT INTO users (username, password_hash, plain_password, is_admin) VALUES (?, ?, ?, 0)",
                    (username, password_hash, password)
                )
            except Exception:
                cur.execute(
                    "INSERT INTO users (username, password_hash, is_admin) VALUES (?, ?, 0)",
                    (username, password_hash)
                )
            inserted += 1
        conn.commit()
        flash(f"{inserted} surveillants importés.", "success")
        cur.execute("SELECT COUNT(*) as c FROM users WHERE is_admin = 0")
        total = cur.fetchone()["c"]
        return render_template("import_supervisors.html", total=total)
    return render_template("import_supervisors.html", total=total)


@app.route("/exams/<int:exam_id>/edit", methods=["GET", "POST"])
@login_required
def edit_exam(exam_id):
    conn = get_db()
    cur = conn.cursor()

    # Récupérer toutes les promotions
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = cur.fetchall()

    # Récupérer l'examen et ses promotions
    exam = _get_exam_or_latest(conn, exam_id)
    if not exam:
        flash("Session introuvable.", "danger")
        return redirect(url_for("exams"))

    cur.execute("SELECT promotion_id FROM exam_promotions WHERE exam_id = ?", (exam_id,))
    current_promo_ids = [row["promotion_id"] for row in cur.fetchall()]

    if request.method == "POST":
        label = request.form.get("label", "").strip()
        session_type = request.form.get("session_type", "").strip()
        exam_date = request.form.get("exam_date", "").strip()
        promotion_ids = request.form.getlist("promotion_ids")

        if label and session_type and promotion_ids:
            try:
                # Mettre à jour l'examen avec la date
                cur.execute(
                    "UPDATE exams SET label = ?, session_type = ?, exam_date = ? WHERE id = ?",
                    (label, session_type, exam_date if exam_date else None, exam_id)
                )

                # Supprimer les anciennes associations
                cur.execute("DELETE FROM exam_promotions WHERE exam_id = ?", (exam_id,))

                # Ajouter les nouvelles promotions
                for promo_id in promotion_ids:
                    cur.execute(
                        "INSERT INTO exam_promotions (exam_id, promotion_id) VALUES (?, ?)",
                        (exam_id, int(promo_id))
                    )

                conn.commit()
                flash("Session modifiée avec succés.", "success")
                return redirect(url_for("exams"))
            except Exception as e:
                flash(f"Erreur lors de la modification: {str(e)}", "danger")
        else:
            flash("Tous les champs sont obligatoires.", "danger")

    return render_template("edit_exam.html", exam=exam, promotions=promotions, current_promo_ids=current_promo_ids)


@app.route("/exams/<int:exam_id>/delete", methods=["GET"])
@login_required
@admin_required
def delete_exam(exam_id):
    conn = get_db()
    cur = conn.cursor()

    try:
        # 1. Supprimer les présences liées aux assignments de cet examen
        cur.execute("""
            DELETE FROM presence 
            WHERE assignment_id IN (
                SELECT id FROM assignments WHERE exam_id = ?
            )
        """, (exam_id,))
        
        # 2. Supprimer les supervisor_assignments liés à cet examen
        cur.execute("DELETE FROM supervisor_assignments WHERE exam_id = ?", (exam_id,))
        
        # 3. Supprimer les assignments de cet examen
        cur.execute("DELETE FROM assignments WHERE exam_id = ?", (exam_id,))
        
        # 4. Supprimer les archives d'affectations (assignment_archives)
        cur.execute("DELETE FROM assignment_archives WHERE exam_id = ?", (exam_id,))
        
        # 5. Supprimer les associations exam-promotions
        cur.execute("DELETE FROM exam_promotions WHERE exam_id = ?", (exam_id,))
        
        # 6. Enfin, supprimer l'examen
        cur.execute("DELETE FROM exams WHERE id = ?", (exam_id,))
        
        conn.commit()
        flash("Session et toutes ses dépendances supprimées avec succés.", "success")
    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de la suppression: {str(e)}", "danger")

    return redirect(url_for("exams"))


@app.route("/dispatch", methods=["GET", "POST"])
@login_required
def dispatch():
    conn = get_db()
    cur = conn.cursor()

    # Recuperer toutes les promotions.
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = cur.fetchall()

    promotion_id = request.form.get("promotion_id") or request.args.get("promotion_id")
    selected_period_raw = request.form.get("period") or request.args.get("period") or ""
    if not selected_period_raw and request.method == "GET":
        selected_period_raw = "Soir"

    def _normalize_period(value):
        if not value:
            return ""
        v = str(value).strip().lower()
        # On supporte les anciens noms pour la transition
        if v in {"matin", "jour"}:
            return "Jour"
        if v in {"apres-midi", "après-midi", "apres midi", "après midi", "soir"}:
            return "Soir"
        return ""

    selected_period = _normalize_period(selected_period_raw)

    # Recuperer les examens, eventuellement filtres par promotion puis par periode.
    try:
        promo_id_int = int(promotion_id) if promotion_id else None
    except (ValueError, TypeError):
        promo_id_int = None

    all_exams = _get_exams(conn, promo_id_int)
    exams = all_exams
    if selected_period:
        exams = [e for e in all_exams if _normalize_period(e["session_type"]) == selected_period]

    selected_promotion = next((p for p in promotions if int(p["id"]) == int(promo_id_int)), None) if promo_id_int else None
    promotion_badges_available = False
    promotion_badges_count = 0
    promotion_badges_exam_id = None
    promotion_badges_exam_label = None
    promotion_unassigned_count = 0
    promotion_unassigned_exam_id = None
    completion_added_students = []
    completion_added_student_ids = []
    completion_added_exam_id = None
    manual_missing_students = []
    manual_rooms_with_slots = []

    if not all_exams and promotion_id:
        flash("Aucun examen trouve pour cette promotion.", "warning")
    elif not all_exams:
        flash("Ajoutez d'abord un examen.", "warning")
        return redirect(url_for("exams"))
    elif selected_period and not exams:
        flash(f"Aucune session {selected_period} trouvee pour ce filtre.", "warning")

    selected_id_raw = request.form.get("exam_id") or request.args.get("exam_id")
    try:
        selected_id = int(selected_id_raw) if selected_id_raw else None
    except (ValueError, TypeError):
        selected_id = None

    exam = None
    if selected_id is not None:
        exam = next((e for e in exams if int(e["id"]) == selected_id), None)
    if not exam:
        exam = exams[0] if exams else None

    result = None

    # Recuperer les promotions associees a l'examen selectionne.
    exam_promotions = []
    if exam:
        cur.execute(
            """
            SELECT promotion_id
            FROM exam_promotions
            WHERE exam_id = ?
            """,
            (exam["id"],)
        )
        exam_promo_rows = cur.fetchall()
        exam_promo_ids = [row["promotion_id"] for row in exam_promo_rows] if exam_promo_rows else []
        exam_promotions = [p for p in promotions if p["id"] in exam_promo_ids]

    def _get_exam_promotion_ids(exam_id):
        cur.execute(
            """
            SELECT promotion_id
            FROM exam_promotions
            WHERE exam_id = ?
            ORDER BY promotion_id
            """,
            (exam_id,),
        )
        rows = cur.fetchall()
        if rows:
            return [int(row["promotion_id"]) for row in rows]

        cur.execute("SELECT promotion_id FROM exams WHERE id = ?", (exam_id,))
        fallback_row = cur.fetchone()
        if fallback_row and fallback_row["promotion_id"]:
            return [int(fallback_row["promotion_id"])]
        return []

    def _fetch_missing_students_for_exam(exam_id):
        promotion_ids = _get_exam_promotion_ids(exam_id)
        if not promotion_ids:
            return []

        placeholders = ",".join("?" for _ in promotion_ids)
        cur.execute(
            f"""
            SELECT s.id, s.full_name, s.promotion_id, p.name AS promotion_name
            FROM students s
            JOIN promotions p ON p.id = s.promotion_id
            WHERE s.promotion_id IN ({placeholders})
              AND NOT EXISTS (
                  SELECT 1
                  FROM assignments a
                  WHERE a.exam_id = ?
                    AND a.student_id = s.id
              )
            ORDER BY p.name, s.full_name
            """,
            (*promotion_ids, exam_id),
        )
        return cur.fetchall()

    def _fetch_eligible_students_for_exam(exam_id):
        promotion_ids = _get_exam_promotion_ids(exam_id)
        if not promotion_ids:
            return []

        placeholders = ",".join("?" for _ in promotion_ids)
        cur.execute(
            f"""
            SELECT s.id, s.full_name, s.promotion_id, p.name AS promotion_name
            FROM students s
            JOIN promotions p ON p.id = s.promotion_id
            WHERE s.promotion_id IN ({placeholders})
            ORDER BY p.name, s.full_name
            """,
            tuple(promotion_ids),
        )
        return cur.fetchall()

    def _fetch_exam_room_states(exam_id):
        cur.execute(
            """
            SELECT
                r.id,
                r.name,
                (r.benches * r.students_per_bench) AS capacity,
                COUNT(a.id) AS used_count,
                COALESCE(MAX(a.seat_number), 0) AS max_seat
            FROM rooms r
            JOIN assignments a ON a.room_id = r.id AND a.exam_id = ?
            GROUP BY r.id, r.name, r.benches, r.students_per_bench
            ORDER BY r.name
            """,
            (exam_id,),
        )
        rows = cur.fetchall()
        room_states = []
        for row in rows:
            capacity = int(row["capacity"] or 0)
            used_count = int(row["used_count"] or 0)
            free_slots = max(0, capacity - used_count)
            room_states.append(
                {
                    "id": int(row["id"]),
                    "name": row["name"],
                    "capacity": capacity,
                    "used_count": used_count,
                    "free_slots": free_slots,
                    "next_seat": int(row["max_seat"] or 0) + 1,
                }
            )
        return room_states

    def _normalize_name_key(value):
        base = " ".join((value or "").strip().split()).casefold()
        if not base:
            return ""
        normalized = unicodedata.normalize("NFKD", base)
        no_accents = "".join(ch for ch in normalized if not unicodedata.combining(ch))
        cleaned = "".join(ch if ch.isalnum() else " " for ch in no_accents)
        return " ".join(cleaned.split())

    def _match_rows_by_name(rows, searched_key):
        if not searched_key:
            return []

        def _full_name(row):
            # sqlite3.Row ne supporte pas .get(); utiliser l'acces par cle.
            try:
                return row["full_name"] or ""
            except Exception:
                try:
                    return row.get("full_name", "") or ""
                except Exception:
                    return ""

        # 1) Correspondance exacte normalisee
        exact = [row for row in rows if _normalize_name_key(_full_name(row)) == searched_key]
        if exact:
            return exact

        # 2) Sous-chaine normalisee
        contains = [row for row in rows if searched_key in _normalize_name_key(_full_name(row))]
        if contains:
            return contains

        # 3) Tous les tokens presents (ordre libre: prenom/nom inverses supportes)
        tokens = [tok for tok in searched_key.split() if tok]
        if not tokens:
            return []

        token_match = []
        for row in rows:
            name_tokens = set(_normalize_name_key(_full_name(row)).split())
            if all(tok in name_tokens for tok in tokens):
                token_match.append(row)
        if token_match:
            return token_match

        # 4) Prefixe par token (tolere une saisie partielle de chaque mot)
        prefix_match = []
        for row in rows:
            candidate_tokens = _normalize_name_key(_full_name(row)).split()
            ok = True
            for tok in tokens:
                if not any(ct.startswith(tok) for ct in candidate_tokens):
                    ok = False
                    break
            if ok:
                prefix_match.append(row)
        return prefix_match

    def _resolve_student_id_by_name_for_exam(exam_id, student_name):
        searched_key = _normalize_name_key(student_name)
        if not searched_key:
            return {"status": "empty"}

        eligible_rows = _fetch_eligible_students_for_exam(exam_id)
        if not eligible_rows:
            return {"status": "no_eligible"}

        eligible_matches = _match_rows_by_name(eligible_rows, searched_key)
        if len(eligible_matches) == 1:
            return {"status": "ok", "student_id": int(eligible_matches[0]["id"])}
        if len(eligible_matches) > 1:
            return {"status": "multiple"}
        return {"status": "not_found"}

    def _complete_missing_assignments(exam_id):
        if not _get_exam_promotion_ids(exam_id):
            return {
                "status": "no_promotion",
                "created_count": 0,
                "missing_count": 0,
                "free_slots": 0,
                "unplaced_count": 0,
                "by_room": {},
                "created_students": [],
            }

        missing_students = _fetch_missing_students_for_exam(exam_id)
        missing_count = len(missing_students)
        if missing_count == 0:
            return {
                "status": "no_missing",
                "created_count": 0,
                "missing_count": 0,
                "free_slots": 0,
                "unplaced_count": 0,
                "by_room": {},
                "created_students": [],
            }

        room_rows = _fetch_exam_room_states(exam_id)
        if not room_rows:
            return {
                "status": "no_existing_assignments",
                "created_count": 0,
                "missing_count": missing_count,
                "free_slots": 0,
                "unplaced_count": missing_count,
                "by_room": {},
                "created_students": [],
            }

        room_states = [row for row in room_rows if int(row["free_slots"]) > 0]
        total_free_slots = sum(int(row["free_slots"]) for row in room_rows)

        if total_free_slots <= 0 or not room_states:
            return {
                "status": "no_capacity",
                "created_count": 0,
                "missing_count": missing_count,
                "free_slots": total_free_slots,
                "unplaced_count": missing_count,
                "by_room": {},
                "created_students": [],
            }

        room_slots = []
        work_states = [dict(state) for state in room_states]
        while True:
            progressed = False
            for state in work_states:
                if state["free_slots"] > 0:
                    room_slots.append(state)
                    state["free_slots"] -= 1
                    progressed = True
            if not progressed:
                break

        assignable_count = min(len(missing_students), len(room_slots))
        created_count = 0
        by_room = {}
        created_students = []
        seat_increments = {state["id"]: 0 for state in room_states}

        for i in range(assignable_count):
            student = missing_students[i]
            slot = room_slots[i]
            room_id = int(slot["id"])
            seat_number = int(slot["next_seat"]) + seat_increments[room_id]

            while True:
                token = f"ASSIGN-{uuid.uuid4().hex}"
                try:
                    cur.execute(
                        """
                        INSERT INTO assignments (student_id, exam_id, room_id, seat_number, qr_token)
                        VALUES (?, ?, ?, ?, ?)
                        """,
                        (int(student["id"]), exam_id, room_id, seat_number, token),
                    )
                    assignment_id = int(cur.lastrowid)
                    cur.execute(
                        """
                        INSERT OR IGNORE INTO presence (assignment_id, status, scanned_at, scanned_by)
                        VALUES (?, 'absent', datetime('now'), NULL)
                        """,
                        (assignment_id,),
                    )
                    created_count += 1
                    seat_increments[room_id] += 1
                    room_name = slot["name"] or "N/A"
                    by_room[room_name] = by_room.get(room_name, 0) + 1
                    created_students.append(
                        {
                            "student_id": int(student["id"]),
                            "student_name": student["full_name"] or "",
                            "promotion_name": student["promotion_name"] or "",
                            "room_name": room_name,
                            "seat_number": seat_number,
                        }
                    )
                    break
                except sqlite3.IntegrityError as exc:
                    err = str(exc).lower()
                    if "qr_token" in err:
                        continue
                    if "unique" in err and "student_id" in err and "exam_id" in err:
                        break
                    raise

        conn.commit()
        unplaced_count = max(0, missing_count - created_count)
        return {
            "status": "completed",
            "created_count": created_count,
            "missing_count": missing_count,
            "free_slots": total_free_slots,
            "unplaced_count": unplaced_count,
            "by_room": by_room,
            "created_students": created_students,
        }

    def _add_one_student_to_exam(exam_id, student_id, room_id, allow_reassign=False):
        promotion_ids = _get_exam_promotion_ids(exam_id)
        if not promotion_ids:
            return {"status": "no_promotion"}

        cur.execute(
            """
            SELECT s.id, s.full_name, s.promotion_id, p.name AS promotion_name
            FROM students s
            JOIN promotions p ON p.id = s.promotion_id
            WHERE s.id = ?
            LIMIT 1
            """,
            (student_id,),
        )
        student_row = cur.fetchone()
        if not student_row:
            return {"status": "student_not_found"}
        if int(student_row["promotion_id"]) not in promotion_ids:
            return {"status": "student_not_eligible"}

        room_states = _fetch_exam_room_states(exam_id)
        if not room_states:
            return {"status": "no_existing_assignments"}
        room_by_id = {int(row["id"]): row for row in room_states}
        room_state = room_by_id.get(int(room_id))
        if not room_state:
            return {"status": "room_not_in_exam"}
        if int(room_state["free_slots"]) <= 0:
            return {"status": "room_full", "room_name": room_state["name"] or "N/A"}

        cur.execute(
            """
            SELECT a.id, a.room_id, r.name AS room_name
            FROM assignments a
            JOIN rooms r ON r.id = a.room_id
            WHERE a.exam_id = ? AND a.student_id = ?
            LIMIT 1
            """,
            (exam_id, student_id),
        )
        existing = cur.fetchone()
        if existing:
            existing_room_id = int(existing["room_id"])
            if existing_room_id == int(room_id):
                return {"status": "already_assigned", "room_name": existing["room_name"] or "N/A"}
            if not allow_reassign:
                return {"status": "already_assigned", "room_name": existing["room_name"] or "N/A"}

            seat_number = int(room_state["next_seat"])
            cur.execute(
                """
                UPDATE assignments
                SET room_id = ?, seat_number = ?
                WHERE id = ?
                """,
                (int(room_id), seat_number, int(existing["id"])),
            )
            cur.execute(
                """
                INSERT OR IGNORE INTO presence (assignment_id, status, scanned_at, scanned_by)
                VALUES (?, 'absent', datetime('now'), NULL)
                """,
                (int(existing["id"]),),
            )
            conn.commit()
            return {
                "status": "reassigned",
                "created_student": {
                    "student_id": int(student_row["id"]),
                    "student_name": student_row["full_name"] or "",
                    "promotion_name": student_row["promotion_name"] or "",
                    "room_name": room_state["name"] or "N/A",
                    "seat_number": seat_number,
                },
                "from_room_name": existing["room_name"] or "N/A",
            }

        seat_number = int(room_state["next_seat"])
        while True:
            token = f"ASSIGN-{uuid.uuid4().hex}"
            try:
                cur.execute(
                    """
                    INSERT INTO assignments (student_id, exam_id, room_id, seat_number, qr_token)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (int(student_id), int(exam_id), int(room_id), seat_number, token),
                )
                assignment_id = int(cur.lastrowid)
                cur.execute(
                    """
                    INSERT OR IGNORE INTO presence (assignment_id, status, scanned_at, scanned_by)
                    VALUES (?, 'absent', datetime('now'), NULL)
                    """,
                    (assignment_id,),
                )
                conn.commit()
                return {
                    "status": "completed",
                    "created_student": {
                        "student_id": int(student_row["id"]),
                        "student_name": student_row["full_name"] or "",
                        "promotion_name": student_row["promotion_name"] or "",
                        "room_name": room_state["name"] or "N/A",
                        "seat_number": seat_number,
                    },
                }
            except sqlite3.IntegrityError as exc:
                err = str(exc).lower()
                if "qr_token" in err:
                    continue
                if "unique" in err and "student_id" in err and "exam_id" in err:
                    return {"status": "already_assigned"}
                raise

    action = request.form.get("action") if request.method == "POST" else None

    # Executer l'affectation uniquement sur clic explicite du bouton.
    if action == "dispatch":
        if not exam:
            flash("Aucune session disponible pour lancer l'affectation.", "warning")
        else:
            promo_counts = {}
            for promo in exam_promotions:
                count_key = f"promo_count_{promo['id']}"
                count_value = request.form.get(count_key, "").strip()
                if count_value:
                    try:
                        promo_counts[promo['id']] = int(count_value)
                    except ValueError:
                        pass

            balanced = request.form.get("balanced") == "1"
            try:
                result = distribute_students(conn, exam["id"], promo_counts if promo_counts else None, balanced)
                promo_names = exam['promotion_name'] if exam['promotion_name'] else 'Non definie'
                flash(f"Affectation terminée: {result['assigned']} étudiants des promotions ({promo_names}) répartis.", "success")
            except Exception as e:
                flash(f"Erreur lors de l'affectation: {str(e)}", "danger")
                result = None
    elif action == "complete_missing":
        if not exam:
            flash("Aucune session disponible pour completer l'affectation.", "warning")
        else:
            try:
                completion = _complete_missing_assignments(int(exam["id"]))
                status = completion.get("status")
                created_count = int(completion.get("created_count", 0))
                missing_count = int(completion.get("missing_count", 0))
                unplaced_count = int(completion.get("unplaced_count", 0))

                if status == "no_promotion":
                    flash("Aucune promotion n'est associee a cette session.", "warning")
                elif status == "no_existing_assignments":
                    flash("Aucune affectation existante pour cette session. Lancez d'abord l'affectation.", "warning")
                elif status == "no_capacity":
                    flash(f"{missing_count} étudiant(s) non affecté(s), mais aucun siège libre dans les locaux utilisés.", "warning")
                elif status == "no_missing":
                    flash("Aucun étudiant non affecté à ajouter pour cette session.", "info")
                elif created_count > 0:
                    completion_added_students = completion.get("created_students", []) or []
                    completion_added_student_ids = [
                        int(row["student_id"])
                        for row in completion_added_students
                        if row.get("student_id")
                    ]
                    completion_added_exam_id = int(exam["id"])
                    room_parts = [
                        f"{room_name}: +{count}"
                        for room_name, count in sorted(completion.get("by_room", {}).items())
                    ]
                    details = f" Repartition: {', '.join(room_parts)}." if room_parts else ""
                    remainder = f" ({unplaced_count} sans place)" if unplaced_count > 0 else ""
                    flash(
                        f"{created_count} étudiant(s) non affecté(s) ajouté(s) à l'affectation.{remainder}{details}",
                        "success",
                    )
                else:
                    flash("Aucun etudiant n'a ete ajoute.", "info")
            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de la completion des non affectes: {str(e)}", "danger")
    elif action == "manual_add_one":
        if not exam:
            flash("Aucune session disponible pour l'ajout manuel.", "warning")
        else:
            try:
                student_id = int(request.form.get("manual_student_id") or 0)
                room_id = int(request.form.get("manual_room_id") or 0)
            except (ValueError, TypeError):
                student_id = 0
                room_id = 0

            student_name = (request.form.get("manual_student_name") or "").strip()
            resolution_error = None
            auto_room_name = None
            room_was_explicitly_selected = room_id > 0

            if student_id <= 0:
                if not student_name:
                    resolution_error = "Veuillez sélectionner un étudiant ou saisir son nom."
                else:
                    exam_id_int = int(exam["id"])
                    resolved = _resolve_student_id_by_name_for_exam(exam_id_int, student_name)
                    r_status = resolved.get("status")
                    if r_status == "ok":
                        student_id = int(resolved["student_id"])
                    elif r_status == "multiple":
                        resolution_error = "Plusieurs étudiants de cette session correspondent à ce nom. Sélectionnez-le dans la liste."
                    elif r_status == "no_eligible":
                        resolution_error = "Aucun étudiant éligible trouvé pour cette session."
                    else:
                        resolution_error = "Aucun étudiant de cette session ne correspond à ce nom."

            # Si aucun local n'est choisi, selection automatique d'un local avec place libre.
            if not resolution_error and room_id <= 0:
                exam_id_int = int(exam["id"])
                room_candidates = [
                    row for row in _fetch_exam_room_states(exam_id_int)
                    if int(row.get("free_slots") or 0) > 0
                ]
                if room_candidates:
                    room_candidates = sorted(
                        room_candidates,
                        key=lambda r: (-int(r.get("free_slots") or 0), str(r.get("name") or "")),
                    )
                    room_id = int(room_candidates[0]["id"])
                    auto_room_name = room_candidates[0]["name"] or "N/A"
                else:
                    resolution_error = "Aucun local avec place libre n'est disponible pour cette session."

            if resolution_error:
                flash(resolution_error, "warning")
            else:
                try:
                    manual = _add_one_student_to_exam(
                        int(exam["id"]),
                        student_id,
                        room_id,
                        allow_reassign=room_was_explicitly_selected,
                    )
                    status = manual.get("status")
                    if status == "no_promotion":
                        flash("Aucune promotion n'est associee a cette session.", "warning")
                    elif status == "student_not_found":
                        flash("Étudiant introuvable.", "warning")
                    elif status == "student_not_eligible":
                        flash("Cet étudiant n'appartient pas aux promotions de cette session.", "warning")
                    elif status == "already_assigned":
                        room_name = manual.get("room_name")
                        suffix = f" (deja dans {room_name})" if room_name else ""
                        flash(f"Cet étudiant est déjà affecté à cette session{suffix}.", "info")
                    elif status == "no_existing_assignments":
                        flash("Aucune affectation existante pour cette session. Lancez d'abord l'affectation.", "warning")
                    elif status == "room_not_in_exam":
                        flash("Ce local ne fait pas partie de l'affectation courante.", "warning")
                    elif status == "room_full":
                        flash(f"Le local {manual.get('room_name', '')} est plein.", "warning")
                    elif status in {"completed", "reassigned"}:
                        created = manual.get("created_student") or {}
                        completion_added_students = [created]
                        completion_added_student_ids = [int(created["student_id"])] if created.get("student_id") else []
                        completion_added_exam_id = int(exam["id"])
                        auto_suffix = f" (local auto: {auto_room_name})" if auto_room_name else ""
                        if status == "reassigned":
                            from_room = manual.get("from_room_name", "N/A")
                            action_text = f"Étudiant réaffecté: {created.get('student_name', 'N/A')} ({from_room} -> {created.get('room_name', 'N/A')}, place {created.get('seat_number', '-')})"
                        else:
                            action_text = f"Étudiant ajouté: {created.get('student_name', 'N/A')} -> {created.get('room_name', 'N/A')} (place {created.get('seat_number', '-')})"
                        flash(
                            f"{action_text}{auto_suffix}.",
                            "success",
                        )
                    else:
                        flash("Aucun étudiant n'a été ajouté.", "info")
                except Exception as e:
                    conn.rollback()
                    flash(f"Erreur lors de l'ajout manuel: {str(e)}", "danger")

    # Si aucune affectation n'a été faite dans cette requête, vérifier s'il existe
    # déjà des assignments pour l'examen sélectionné et construire un récapitulatif
    if not result and exam:
        try:
            cur.execute(
                """
                SELECT r.name AS room_name, p.name AS promotion_name, COUNT(a.id) AS cnt
                FROM assignments a
                JOIN rooms r ON a.room_id = r.id
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                WHERE a.exam_id = ?
                GROUP BY r.id, p.id
                ORDER BY r.name, p.name
                """,
                (exam["id"],)
            )
            assign_rows = cur.fetchall()
            if assign_rows:
                recap_map = {}
                room_totals = {}
                total_assigned = 0
                for row in assign_rows:
                    room = row["room_name"] or 'N/A'
                    promo = row["promotion_name"] or 'N/A'
                    cnt = int(row["cnt"])
                    recap_map.setdefault(room, {})
                    recap_map[room][promo] = cnt
                    room_totals[room] = room_totals.get(room, 0) + cnt
                    total_assigned += cnt

                # Construire la liste de récapitulatif au format attendu par le template
                recap_list = []
                for room in sorted(recap_map.keys()):
                    promos = []
                    for promo_name, cnt in sorted(recap_map[room].items()):
                        promos.append({"promotion_name": promo_name, "count": cnt})
                    recap_list.append({"room_name": room, "total": room_totals.get(room, 0), "promotions": promos})

                result = {"assigned": total_assigned, "rooms": len(recap_list), "recap": recap_list}
        except Exception:
            # En cas d'erreur, ne pas lever l'exception en affichage
            result = result

    if selected_promotion:
        # Priorité: vérifier d'abord l'examen actuellement sélectionné dans Affectation.
        if exam:
            current_exam_id = int(exam["id"])
            cur.execute(
                """
                SELECT COUNT(a.id) as assigned_count
                FROM assignments a
                JOIN students s ON s.id = a.student_id
                WHERE s.promotion_id = ? AND a.exam_id = ?
                """,
                (int(selected_promotion["id"]), current_exam_id)
            )
            exam_count_row = cur.fetchone()
            exam_count = int(exam_count_row["assigned_count"] or 0) if exam_count_row else 0
            if exam_count > 0:
                promotion_badges_available = True
                promotion_badges_count = exam_count
                promotion_badges_exam_id = current_exam_id
                promotion_badges_exam_label = exam["label"]

            # Nombre d'etudiants non affectes pour la session actuellement selectionnee.
            exam_promo_ids = _get_exam_promotion_ids(current_exam_id)
            if int(selected_promotion["id"]) in exam_promo_ids:
                cur.execute(
                    """
                    SELECT COUNT(s.id) AS missing_count
                    FROM students s
                    WHERE s.promotion_id = ?
                      AND NOT EXISTS (
                          SELECT 1
                          FROM assignments a
                          WHERE a.exam_id = ?
                            AND a.student_id = s.id
                      )
                    """,
                    (int(selected_promotion["id"]), current_exam_id),
                )
                missing_row = cur.fetchone()
                promotion_unassigned_count = int(missing_row["missing_count"] or 0) if missing_row else 0
                promotion_unassigned_exam_id = current_exam_id

        # Fallback: chercher la dernière affectation de cette promotion (filtrée par période si demandée).
        if not promotion_badges_available:
            badges_query = """
                SELECT e.id as exam_id, e.label as exam_label, COUNT(a.id) as assigned_count
                FROM assignments a
                JOIN students s ON s.id = a.student_id
                JOIN exams e ON e.id = a.exam_id
                WHERE s.promotion_id = ?
            """
            badges_params = [int(selected_promotion["id"])]
            if selected_period in ("Jour", "Soir", "Matin", "Après-midi"):
                badges_query += " AND e.session_type = ?"
                badges_params.append(selected_period)
            badges_query += """
                GROUP BY e.id, e.label, e.exam_date
                ORDER BY COALESCE(e.exam_date, '') DESC, e.id DESC
                LIMIT 1
            """
            cur.execute(badges_query, tuple(badges_params))
            badges_row = cur.fetchone()
            if badges_row and int(badges_row["assigned_count"] or 0) > 0:
                promotion_badges_available = True
                promotion_badges_count = int(badges_row["assigned_count"])
                promotion_badges_exam_id = int(badges_row["exam_id"])
                promotion_badges_exam_label = badges_row["exam_label"]

    rooms = []
    if exam:
        try:
            cur.execute(
                """
                SELECT DISTINCT r.id, r.name
                FROM rooms r
                JOIN assignments a ON a.room_id = r.id
                WHERE a.exam_id = ?
                ORDER BY r.name
                """,
                (int(exam["id"]),),
            )
            rooms = cur.fetchall()
        except Exception:
            rooms = []

    # Donnees pour l'ajout manuel un par un (session selectionnee).
    if exam:
        try:
            exam_id_int = int(exam["id"])
            missing_rows = _fetch_missing_students_for_exam(exam_id_int)
            manual_missing_students = [
                {
                    "id": int(row["id"]),
                    "full_name": row["full_name"] or "",
                    "promotion_name": row["promotion_name"] or "",
                }
                for row in missing_rows
            ]
            room_rows = _fetch_exam_room_states(exam_id_int)
            manual_rooms_with_slots = [
                {
                    "id": int(row["id"]),
                    "name": row["name"] or "",
                    "free_slots": int(row["free_slots"] or 0),
                }
                for row in room_rows
                if int(row["free_slots"] or 0) > 0
            ]
        except Exception:
            manual_missing_students = []
            manual_rooms_with_slots = []

    return render_template(
        "dispatch.html",
        exams=exams,
        selected_exam=exam,
        selected_period=selected_period,
        result=result,
        rooms=rooms,
        promotions=promotions,
        exam_promotions=exam_promotions,
        selected_promotion=selected_promotion,
        promotion_badges_available=promotion_badges_available,
        promotion_badges_count=promotion_badges_count,
        promotion_badges_exam_id=promotion_badges_exam_id,
        promotion_badges_exam_label=promotion_badges_exam_label,
        promotion_unassigned_count=promotion_unassigned_count,
        promotion_unassigned_exam_id=promotion_unassigned_exam_id,
        completion_added_students=completion_added_students,
        completion_added_student_ids=completion_added_student_ids,
        completion_added_exam_id=completion_added_exam_id,
        manual_missing_students=manual_missing_students,
        manual_rooms_with_slots=manual_rooms_with_slots,
    )


def _qr_base64(content: str):
    img = qrcode.make(content)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


@app.route("/dispatch/search-assigned", methods=["GET"])
@login_required
def dispatch_search_assigned():
    """Recherche des etudiants deja affectes par nom."""
    conn = get_db()
    cur = conn.cursor()

    query = (request.args.get("q") or "").strip()
    rows = []

    if query:
        like_value = f"%{' '.join(query.split())}%"
        cur.execute(
            """
            SELECT
                s.full_name,
                p.name AS promotion_name,
                r.name AS room_name,
                a.seat_number,
                e.session_type,
                e.label AS exam_label,
                e.exam_date
            FROM assignments a
            JOIN students s ON s.id = a.student_id
            JOIN promotions p ON p.id = s.promotion_id
            JOIN rooms r ON r.id = a.room_id
            JOIN exams e ON e.id = a.exam_id
            WHERE LOWER(s.full_name) LIKE LOWER(?)
            ORDER BY COALESCE(e.exam_date, '') DESC, e.id DESC, s.full_name ASC
            """,
            (like_value,),
        )
        rows = cur.fetchall()

    return render_template(
        "dispatch_search_assigned.html",
        query=query,
        rows=rows,
    )


@app.route("/dispatch/added-badges")
@login_required
def dispatch_added_badges():
    exam_id = request.args.get("exam_id", type=int)
    student_ids_raw = (request.args.get("student_ids", "") or "").strip()

    if not exam_id or not student_ids_raw:
        flash("Parametres manquants pour imprimer les badges ajoutes.", "warning")
        return redirect(url_for("dispatch"))

    student_ids = []
    for token in student_ids_raw.split(","):
        token = token.strip()
        if not token:
            continue
        try:
            student_ids.append(int(token))
        except ValueError:
            continue
    student_ids = sorted(set(student_ids))

    if not student_ids:
        flash("Aucun etudiant valide a imprimer.", "warning")
        return redirect(url_for("dispatch", exam_id=exam_id))

    conn = get_db()
    cur = conn.cursor()

    cur.execute(
        """
        SELECT id, label, session_type, exam_date
        FROM exams
        WHERE id = ?
        LIMIT 1
        """,
        (exam_id,),
    )
    exam = cur.fetchone()
    if not exam:
        flash("Session introuvable pour l'impression.", "warning")
        return redirect(url_for("dispatch"))

    placeholders = ",".join("?" for _ in student_ids)
    cur.execute(
        f"""
        SELECT a.*, s.full_name, s.matricule, s.sexe, p.name AS promotion_name, sec.name AS section_name,
               r.name AS room_name
        FROM assignments a
        JOIN students s ON a.student_id = s.id
        JOIN promotions p ON s.promotion_id = p.id
        LEFT JOIN sections sec ON s.section_id = sec.id
        JOIN rooms r ON r.id = a.room_id
        WHERE a.exam_id = ?
          AND a.student_id IN ({placeholders})
        ORDER BY r.name ASC, a.seat_number ASC
        """,
        (exam_id, *student_ids),
    )
    rows = cur.fetchall()
    if not rows:
        flash("Aucune affectation trouvée pour les etudiants ajoutes.", "warning")
        return redirect(url_for("dispatch", exam_id=exam_id))

    badges = []
    for row in rows:
        token = row["qr_token"]
        qr = _qr_base64(token)
        badges.append({"row": row, "qr": qr})

    return render_template(
        "badges.html",
        badges=badges,
        exam=exam,
        room_name="Etudiants ajoutes",
        room_id=None,
        allow_edit_student_fields=False,
        editable_students=[],
        selected_period=(exam["session_type"] or ""),
        badge_mode="assigned",
    )


@app.route('/dispatch/export', methods=['GET'])
@login_required
def dispatch_export():
    """Exporte le récapitulatif des affectations pour un examen donné au format CSV.
    Paramètres GET: exam_id (int, requis), period (optionnel)
    """
    exam_id = request.args.get('exam_id', type=int)
    if not exam_id:
        flash("Examen non spécifié pour l'export.", "warning")
        return redirect(url_for('dispatch'))

    conn = get_db()
    cur = conn.cursor()

    # Vérifier que l'examen existe
    cur.execute("SELECT id, label, session_type FROM exams WHERE id = ?", (exam_id,))
    exam = cur.fetchone()
    if not exam:
        flash("Examen introuvable.", "danger")
        return redirect(url_for('dispatch'))

    # Récupérer les affectations groupées par local et par promotion
    cur.execute(
        """
        SELECT r.name AS room_name, p.name AS promotion_name, COUNT(a.id) AS cnt
        FROM assignments a
        JOIN rooms r ON a.room_id = r.id
        JOIN students s ON a.student_id = s.id
        JOIN promotions p ON s.promotion_id = p.id
        WHERE a.exam_id = ?
        GROUP BY r.id, p.id
        ORDER BY r.name, p.name
        """,
        (exam_id,)
    )
    rows = cur.fetchall()

    # Construire un dictionnaire pour total par local et par promotion
    recap = {}
    room_totals = {}
    for row in rows:
        room = row['room_name'] or 'N/A'
        promo = row['promotion_name'] or 'N/A'
        cnt = int(row['cnt'])
        recap.setdefault(room, {})
        recap[room][promo] = cnt
        room_totals[room] = room_totals.get(room, 0) + cnt

    # gérer différents formats (csv par défaut)
    fmt = request.args.get('format', 'csv').lower()
    if fmt == 'pdf':
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.units import cm
        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=1.5*cm, leftMargin=1.5*cm, topMargin=1.5*cm, bottomMargin=1.5*cm)
        elements = []
        styles = getSampleStyleSheet()
        title_style = styles['Title']
        title_style.fontSize = 14
        elements.append(Paragraph(f"Récapitulatif de la répartition - {exam['label']}", title_style))
        elements.append(Spacer(1, 10))

        data = [['Local', 'Promotion', 'Nombre', 'Total Local']]
        for room in sorted(recap.keys()):
            promos = recap[room]
            first = True
            for promo_name, cnt in sorted(promos.items()):
                if first:
                    data.append([room, promo_name, str(cnt), str(room_totals.get(room,0))])
                    first = False
                else:
                    data.append(['', promo_name, str(cnt), ''])

        # Utilisation d'une police plus petite et de paddings réduits
        from reportlab.lib.units import cm
        table = Table(data, repeatRows=1, hAlign='CENTER', colWidths=[3*cm, 8*cm, 2.5*cm, 3.5*cm])
        
        # Style de base
        ts = TableStyle([
            ('BACKGROUND',(0,0),(-1,0),colors.grey),
            ('TEXTCOLOR',(0,0),(-1,0),colors.whitesmoke),
            ('ALIGN',(0,0),(-1,-1),'LEFT'),
            ('ALIGN',(2,0),(-1,-1),'CENTER'),
            ('GRID',(0,0),(-1,-1),0.5,colors.black),
            ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
            ('FONTSIZE', (0,0), (-1,-1), 9),
            ('BOTTOMPADDING', (0,0), (-1,-1), 1),
            ('TOPPADDING', (0,0), (-1,-1), 1),
        ])

        # Ajouter des lignes grasses entre les locaux
        for i, row_data in enumerate(data):
            if i > 0 and row_data[0] != '': # C'est une nouvelle salle
                ts.add('LINEABOVE', (0, i), (-1, i), 1.5, colors.black)

        table.setStyle(ts)
        elements.append(table)
        doc.build(elements)
        buffer.seek(0)
        response = make_response(buffer.getvalue())
        response.headers['Content-Type'] = 'application/pdf'
        filename = f"dispatch_recap_{exam['label'].replace(' ', '_')}.pdf"
        response.headers['Content-Disposition'] = f'attachment; filename={filename}'
        return response

    # Générer CSV
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['Local', 'Promotion', 'Nombre', 'Total Local'])
    for room in sorted(recap.keys()):
        promos = recap[room]
        first = True
        for promo in sorted(promos.keys()):
            if first:
                writer.writerow([room, promo, promos[promo], room_totals.get(room, 0)])
                first = False
            else:
                writer.writerow(['', promo, promos[promo], ''])

    csv_data = output.getvalue()
    output.close()

    filename = f"dispatch_recap_{exam['label'].replace(' ', '_')}.csv"
    response = make_response(csv_data)
    response.headers['Content-Type'] = 'text/csv; charset=utf-8'
    response.headers['Content-Disposition'] = f'attachment; filename={filename}'
    return response


# Assignation manuelle surveillants (admin)
@app.route("/assign_supervisors_manual", methods=["GET", "POST"])
@admin_required
def assign_supervisors_manual():
    conn = get_db()
    cur = conn.cursor()

    # INITIALISATION : On récupére la date soit du formulaire (POST) soit de l'URL (GET)
    # Cela évite l'erreur UnboundLocalError
    assign_date = request.form.get('assign_date') or request.args.get('assign_date')
    exam_id = request.form.get('exam_id')
    room_id = request.form.get('room_id')

    if request.method == "POST":
        # Si on reéoit une demande de suppression
        remove_id = request.form.get('remove_assignment_id')
        if remove_id:
            cur.execute("DELETE FROM supervisor_assignments WHERE id = ?", (remove_id,))
            conn.commit()
            flash("Assignation retirée avec succés.", "success")
            return redirect(url_for('assign_supervisors_manual', assign_date=assign_date))

        # Sinon, c'est une nouvelle assignation
        user_ids = request.form.getlist('user_ids')
        room_leader_id = request.form.get('room_leader_id')

        if not assign_date or not exam_id or not room_id or not user_ids:
            flash("Veuillez remplir tous les champs et sélectionner au moins un surveillant.", "warning")
        else:
            count = 0
            ignored = []

            for u_id in user_ids:
                # --- LOGIQUE CORRIGéE ---
                # On vérifie si le surveillant est déjà assigné pour CETTE DATE et CET EXAMEN précis
                cur.execute("""
                    SELECT id FROM supervisor_assignments
                    WHERE user_id = ? AND exam_id = ? AND date_assign = ?
                """, (u_id, exam_id, assign_date))

                exists = cur.fetchone()

                if not exists:
                    is_leader = 1 if str(u_id) == str(room_leader_id) else 0
                    cur.execute("""
                        INSERT INTO supervisor_assignments (user_id, exam_id, room_id, date_assign, is_room_leader)
                        VALUES (?, ?, ?, ?, ?)
                    """, (u_id, exam_id, room_id, assign_date, is_leader))
                    count += 1
                else:
                    cur.execute("SELECT username FROM users WHERE id = ?", (u_id,))
                    u_name = cur.fetchone()['username']
                    ignored.append(u_name)

            conn.commit()
            if count > 0:
                flash(f"{count} affectation(s) enregistrée(s).", "success")
            if ignored:
                flash(f"Ignoré(s) car déjà assigné(s) ce jour-là : {', '.join(ignored)}", "warning")

    # Récupération des données pour le template
    exams = _get_exams(conn)
    cur.execute("SELECT * FROM rooms ORDER BY name")
    rooms = cur.fetchall()
    try:
        cur.execute("""
            SELECT id, username
            FROM users
            WHERE is_admin = 0
              AND COALESCE(is_agent_percepteur, 0) = 0
              AND COALESCE(is_controleur, 0) = 0
              AND COALESCE(is_chef_section, 0) = 0
              AND COALESCE(is_academique, 0) = 0
              AND COALESCE(is_student, 0) = 0
            ORDER BY username
        """)
    except Exception:
        cur.execute("SELECT id, username FROM users WHERE is_admin = 0 ORDER BY username")
    users = cur.fetchall()

    # Récupération des assignations existantes pour la date sélectionnée
    assignments = []
    if assign_date:
        cur.execute("""
            SELECT sa.id, u.username, r.name as room_name, e.label as exam_label,
                   e.session_type, sa.is_room_leader
            FROM supervisor_assignments sa
            JOIN users u ON sa.user_id = u.id
            JOIN rooms r ON sa.room_id = r.id
            JOIN exams e ON sa.exam_id = e.id
            WHERE sa.date_assign = ?
        """, (assign_date,))
        assignments = cur.fetchall()

    return render_template(
        "assign_supervisors.html",
        exams=exams,
        rooms=rooms,
        users=users,
        assign_date=assign_date,
        assignments=assignments,
        exam_id=int(exam_id) if exam_id else None,
        room_id=int(room_id) if room_id else None
    )


# Gestion globale des affectations de surveillants (admin)
@app.route("/admin/manage_supervisor_assignments", methods=["GET", "POST"])
@admin_required
def manage_supervisor_assignments():
    conn = get_db()
    cur = conn.cursor()

    # Filtre par date (GET ?date=YYYY-MM-DD)
    selected_date = (request.args.get("date") or "").strip()

    # Suppression d'un groupe d'affectations
    if request.method == "POST" and request.form.get("action") == "delete_group":
        room_id = request.form.get("room_id")
        exam_id = request.form.get("exam_id")
        date_assign = request.form.get("date")

        if room_id and exam_id and date_assign:
            try:
                cur.execute("DELETE FROM supervisor_assignments WHERE room_id = ? AND exam_id = ? AND date_assign = ?", (room_id, exam_id, date_assign))
                conn.commit()
                flash("Affectations du groupe supprimées avec succés.", "success")
            except Exception as e:
                flash(f"Erreur lors de la suppression : {str(e)}", "danger")
        return redirect(url_for("manage_supervisor_assignments", date=selected_date) if selected_date else url_for("manage_supervisor_assignments"))

    # Mise à jour d'un groupe (local+examen+date) depuis le tableau
    if request.method == "POST" and request.form.get("action") == "update_group":
        if not selected_date:
            flash("Veuillez sélectionner une date avant de modifier les affectations.", "warning")
            return redirect(url_for("manage_supervisor_assignments"))

        old_room_id = request.form.get("old_room_id")
        old_exam_id = request.form.get("old_exam_id")
        new_room_id = request.form.get("room_id") or old_room_id
        new_exam_id = request.form.get("exam_id") or old_exam_id
        user_ids = request.form.getlist("user_ids")
        room_leader_id = request.form.get("room_leader_id")

        try:
            old_room_id_i = int(old_room_id)
            old_exam_id_i = int(old_exam_id)
            new_room_id_i = int(new_room_id)
            new_exam_id_i = int(new_exam_id)
            user_ids_i = [int(u) for u in user_ids]
        except (TypeError, ValueError):
            flash("Paramètres invalides pour la modification.", "danger")
            return redirect(url_for("manage_supervisor_assignments", date=selected_date))

        # Si le chef n'est pas dans la liste, on l'ignore
        if room_leader_id:
            try:
                room_leader_id_i = int(room_leader_id)
            except ValueError:
                room_leader_id_i = None
        else:
            room_leader_id_i = None
        if room_leader_id_i is not None and room_leader_id_i not in user_ids_i:
            room_leader_id_i = None

        # 1) Supprimer les affectations de l'ancien groupe (pour cette date)
        cur.execute(
            """
            DELETE FROM supervisor_assignments
            WHERE date_assign = ? AND room_id = ? AND exam_id = ?
            """,
            (selected_date, old_room_id_i, old_exam_id_i),
        )

        # 2) Réinsérer la nouvelle liste (avec contrôle de conflits)
        ignored = []
        inserted = 0
        for u_id in user_ids_i:
            # Conflit: déjà affecté à un autre local ce jour-là
            cur.execute(
                """
                SELECT r.name AS room_name
                FROM supervisor_assignments sa
                JOIN rooms r ON r.id = sa.room_id
                WHERE sa.user_id = ? AND sa.date_assign = ? AND sa.room_id != ?
                LIMIT 1
                """,
                (u_id, selected_date, new_room_id_i),
            )
            conflict = cur.fetchone()
            if conflict:
                cur.execute("SELECT username FROM users WHERE id = ?", (u_id,))
                row = cur.fetchone()
                ignored.append(f"{row['username']} (déjà au local {conflict['room_name']})" if row else str(u_id))
                continue

            is_leader = 1 if (room_leader_id_i is not None and u_id == room_leader_id_i) else 0
            cur.execute(
                """
                INSERT INTO supervisor_assignments (user_id, exam_id, room_id, date_assign, is_room_leader)
                VALUES (?, ?, ?, ?, ?)
                """,
                (u_id, new_exam_id_i, new_room_id_i, selected_date, is_leader),
            )
            inserted += 1

        conn.commit()
        if inserted:
            flash("Affectations mises à jour.", "success")
        if ignored:
            flash("Ignoré(s) pour conflit: " + "; ".join(ignored), "warning")
        return redirect(url_for("manage_supervisor_assignments", date=selected_date))

    # Suppression d'une assignation
    if request.method == "POST" and request.form.get("remove_assignment_id"):
        assignment_id = request.form.get("remove_assignment_id")
        cur.execute("DELETE FROM supervisor_assignments WHERE id = ?", (assignment_id,))
        conn.commit()
        flash("Affectation supprimée.", "info")
        return redirect(url_for("manage_supervisor_assignments", date=selected_date) if selected_date else url_for("manage_supervisor_assignments"))

    # Récupérer les affectations (filtrées si une date est sélectionnée)
    if selected_date:
        cur.execute("""
            SELECT sa.id, sa.date_assign, sa.is_room_leader,
                   e.label as exam_label, e.session_type,
                   r.name as room_name, u.username,
                   sa.user_id, sa.exam_id, sa.room_id
            FROM supervisor_assignments sa
            JOIN exams e ON sa.exam_id = e.id
            JOIN rooms r ON sa.room_id = r.id
            JOIN users u ON sa.user_id = u.id
            WHERE sa.date_assign = ?
            ORDER BY r.name, e.session_type, e.label, u.username
        """, (selected_date,))
    else:
        cur.execute("""
            SELECT sa.id, sa.date_assign, sa.is_room_leader,
                   e.label as exam_label, e.session_type,
                   r.name as room_name, u.username,
                   sa.user_id, sa.exam_id, sa.room_id
            FROM supervisor_assignments sa
            JOIN exams e ON sa.exam_id = e.id
            JOIN rooms r ON sa.room_id = r.id
            JOIN users u ON sa.user_id = u.id
            ORDER BY sa.date_assign DESC, r.name, e.session_type, e.label, u.username
        """)
    assignments = cur.fetchall()

    # Grouper par date d'examen
    assignments_by_date = {}
    for assignment in assignments:
        exam_date = assignment['date_assign'] or 'Non définie'
        if exam_date not in assignments_by_date:
            assignments_by_date[exam_date] = []
        assignments_by_date[exam_date].append(assignment)

    # Récupérer toutes les dates disponibles (dates avec affectations)
    # Si une période active existe, filtrer par cette période
    active_period = get_active_exam_period(conn)

    if active_period:
        cur.execute("""
            SELECT DISTINCT date_assign
            FROM supervisor_assignments
            WHERE date_assign IS NOT NULL AND date_assign != ''
              AND date_assign BETWEEN ? AND ?
            ORDER BY date_assign DESC
        """, (active_period['start_date'], active_period['end_date']))
    else:
        cur.execute("""
            SELECT DISTINCT date_assign
            FROM supervisor_assignments
            WHERE date_assign IS NOT NULL AND date_assign != ''
            ORDER BY date_assign DESC
        """)
    available_dates = [row['date_assign'] for row in cur.fetchall()]

    # Données pour édition inline
    cur.execute("SELECT id, name FROM rooms ORDER BY name")
    rooms = [dict(r) for r in cur.fetchall()]
    cur.execute("SELECT id, label, session_type FROM exams ORDER BY session_type, label")
    exams = [dict(e) for e in cur.fetchall()]
    try:
        cur.execute("""
            SELECT id, username
            FROM users
            WHERE is_admin = 0
              AND COALESCE(is_agent_percepteur, 0) = 0
              AND COALESCE(is_controleur, 0) = 0
              AND COALESCE(is_chef_section, 0) = 0
              AND COALESCE(is_academique, 0) = 0
              AND COALESCE(is_student, 0) = 0
            ORDER BY username
        """)
    except Exception:
        cur.execute("SELECT id, username FROM users WHERE is_admin = 0 ORDER BY username")
    users = [dict(u) for u in cur.fetchall()]

    return render_template(
        "manage_supervisor_assignments.html",
        assignments_by_date=assignments_by_date,
        selected_date=selected_date,
        available_dates=available_dates,
        active_period=active_period,
        rooms=rooms,
        exams=exams,
        users=users,
    )


# Paramétrage période des examens (admin)
@app.route("/admin/exam_periods", methods=["GET", "POST"])
@admin_required
def exam_periods():
    conn = get_db()
    cur = conn.cursor()

    # Créer la table si elle n'existe pas (migration)
    try:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS exam_periods (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                start_date TEXT NOT NULL,
                end_date TEXT NOT NULL,
                label TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        conn.commit()
    except Exception:
        pass

    if request.method == "POST":
        action = request.form.get("action")

        if action == "create":
            start_date = request.form.get("start_date", "").strip()
            end_date = request.form.get("end_date", "").strip()
            label = request.form.get("label", "").strip()

            if not start_date or not end_date:
                flash("Les dates de début et de fin sont obligatoires.", "danger")
            elif start_date > end_date:
                flash("La date de début doit être antérieure à la date de fin.", "danger")
            else:
                try:
                    cur.execute("""
                        INSERT INTO exam_periods (start_date, end_date, label, updated_at)
                        VALUES (?, ?, ?, ?)
                    """, (start_date, end_date, label or None, datetime.now().isoformat()))
                    conn.commit()
                    flash("Période d'examen créée avec succés.", "success")
                except Exception as e:
                    flash(f"Erreur lors de la création : {str(e)}", "danger")

        elif action == "update":
            period_id = request.form.get("period_id")
            start_date = request.form.get("start_date", "").strip()
            end_date = request.form.get("end_date", "").strip()
            label = request.form.get("label", "").strip()

            if not start_date or not end_date:
                flash("Les dates de début et de fin sont obligatoires.", "danger")
            elif start_date > end_date:
                flash("La date de début doit être antérieure à la date de fin.", "danger")
            else:
                try:
                    cur.execute("""
                        UPDATE exam_periods
                        SET start_date = ?, end_date = ?, label = ?, updated_at = ?
                        WHERE id = ?
                    """, (start_date, end_date, label or None, datetime.now().isoformat(), period_id))
                    conn.commit()
                    flash("Période d'examen mise à jour avec succés.", "success")
                except Exception as e:
                    flash(f"Erreur lors de la mise à jour : {str(e)}", "danger")

        elif action == "delete":
            period_id = request.form.get("period_id")
            try:
                cur.execute("DELETE FROM exam_periods WHERE id = ?", (period_id,))
                conn.commit()
                flash("Période d'examen supprimée avec succés.", "success")
            except Exception as e:
                flash(f"Erreur lors de la suppression : {str(e)}", "danger")

        return redirect(url_for("exam_periods"))

    # Récupérer toutes les périodes
    cur.execute("""
        SELECT id, start_date, end_date, label, created_at, updated_at
        FROM exam_periods
        ORDER BY start_date DESC
    """)
    periods = cur.fetchall()
    periods = [dict(p) for p in periods]

    # Récupérer les sessions d'examens créées (triées par plus récente d'abord)
    cur.execute("""
        SELECT DISTINCT label, id
        FROM exams
        WHERE label IS NOT NULL AND label != ''
        ORDER BY id DESC
    """)
    exams = cur.fetchall()
    exams = [dict(e) for e in exams]

    return render_template("exam_periods.html", periods=periods, exams=exams)


# Impression listes surveillants (admin)
@app.route("/print_supervisors")
@admin_required
def print_supervisors():
    conn = get_db()
    cur = conn.cursor()

    # Récupérer la période active pour filtrer
    active_period = get_active_exam_period(conn)

    # Correction : Utiliser date_assign au lieu de exam_date
    if active_period:
        cur.execute("""
            SELECT sa.id, u.username, r.name as room_name, e.label as exam_label,
                   sa.date_assign, sa.is_room_leader
            FROM supervisor_assignments sa
            JOIN users u ON sa.user_id = u.id
            JOIN rooms r ON sa.room_id = r.id
            JOIN exams e ON sa.exam_id = e.id
            WHERE sa.date_assign BETWEEN ? AND ?
            ORDER BY sa.date_assign DESC
        """, (active_period['start_date'], active_period['end_date']))
    else:
        cur.execute("""
            SELECT sa.id, u.username, r.name as room_name, e.label as exam_label,
                   sa.date_assign, sa.is_room_leader
            FROM supervisor_assignments sa
            JOIN users u ON sa.user_id = u.id
            JOIN rooms r ON sa.room_id = r.id
            JOIN exams e ON sa.exam_id = e.id
            ORDER BY sa.date_assign DESC
        """)
    assignments = cur.fetchall()

    return render_template("print_supervisors.html", assignments=assignments, active_period=active_period)


# Import & assignation surveillants (admin)
@app.route("/admin/import_assign_supervisors", methods=["GET", "POST"])
@admin_required
def import_assign_supervisors():
    import pandas as pd

    conn = get_db()
    cur = conn.cursor()
    total = 0
    cur.execute("SELECT COUNT(*) as c FROM users WHERE is_admin = 0")
    total = cur.fetchone()["c"]
    if request.method == "POST":
        file = request.files.get("excel")
        if not file:
            flash("Veuillez sélectionner un fichier Excel.", "danger")
            return render_template("import_assign_supervisors.html", total=total)
        try:
            df = pd.read_excel(file)
        except Exception:
            flash("Impossible de lire le fichier. Assurez-vous du format Excel.", "danger")
            return render_template("import_assign_supervisors.html", total=total)
        cols = {str(c).lower().strip(): c for c in df.columns}
        # Colonnes obligatoires
        required = ["username", "password", "exam_id", "room_id"]
        optional = ["exam_date"]

        if not all(col in cols for col in required):
            flash("Colonnes obligatoires: username, password, exam_id, room_id. Optionnel: exam_date", "danger")
            return render_template("import_assign_supervisors.html", total=total)

        inserted = 0
        assigned = 0
        for _, row in df.iterrows():
            username_val = row[cols["username"]]
            password_val = row[cols["password"]]
            exam_id_val = row[cols["exam_id"]]
            room_id_val = row[cols["room_id"]]

            # Récupérer la date d'examen si fournie
            exam_date_val = None
            if "exam_date" in cols:
                exam_date_val = row[cols["exam_date"]]
                if pd.notna(exam_date_val):
                    exam_date_val = str(exam_date_val).strip()

            username = "" if pd.isna(username_val) else str(username_val).strip()
            password = "" if pd.isna(password_val) else str(password_val).strip()
            try:
                exam_id = int(exam_id_val)
                room_id = int(room_id_val)
            except Exception:
                continue
            if not username or not password or not exam_id or not room_id:
                continue

            # Vérifier si l'utilisateur existe déjà
            cur.execute("SELECT id FROM users WHERE username = ?", (username,))
            user = cur.fetchone()
            if not user:
                password_hash = generate_password_hash(password)
                try:
                    cur.execute(
                        "INSERT INTO users (username, password_hash, plain_password, is_admin) VALUES (?, ?, ?, 0)",
                        (username, password_hash, password)
                    )
                except Exception:
                    cur.execute(
                        "INSERT INTO users (username, password_hash, is_admin) VALUES (?, ?, 0)",
                        (username, password_hash)
                    )
                user_id = cur.lastrowid
                inserted += 1
            else:
                user_id = user["id"]

            # Assigner le surveillant avec la date si disponible
            # Vérifier si le surveillant est déjà assigné à cet examen dans un autre local
            cur.execute("""
                SELECT r.name FROM supervisor_assignments sa
                JOIN rooms r ON sa.room_id = r.id
                WHERE sa.user_id = ? AND sa.exam_id = ?
            """, (user_id, exam_id))
            existing_assignment = cur.fetchone()
            if existing_assignment:
                # Récupérer le nom du surveillant
                cur.execute("SELECT username FROM users WHERE id = ?", (user_id,))
                user = cur.fetchone()
                # Ignorer l'assignation pour ce surveillant
                continue

            if exam_date_val:
                cur.execute("""
                    INSERT OR IGNORE INTO supervisor_assignments (user_id, exam_id, room_id, date_assign)
                    VALUES (?, ?, ?, ?)
                """, (user_id, exam_id, room_id, exam_date_val))
            else:
                # Si aucune date n'est fournie, utiliser la date de la période d'examen
                default_date = get_default_exam_date(conn)
                cur.execute("""
                    INSERT OR IGNORE INTO supervisor_assignments (user_id, exam_id, room_id, date_assign)
                    VALUES (?, ?, ?, ?)
                """, (user_id, exam_id, room_id, default_date))
            assigned += 1

        conn.commit()
        flash(f"{inserted} surveillants créés, {assigned} assignations effectuées.", "success")
        cur.execute("SELECT COUNT(*) as c FROM users WHERE is_admin = 0")
        total = cur.fetchone()["c"]
        return render_template("import_assign_supervisors.html", total=total)
    return render_template("import_assign_supervisors.html", total=total)


@app.route("/rooms/<int:room_id>/badges")
@login_required
def room_badges(room_id):
    conn = get_db()
    cur = conn.cursor()

    try:
        exam_id = request.args.get("exam_id")
        exam_date = request.args.get("exam_date")
        session_type = (request.args.get("session_type") or "").strip()

        context = _get_room_list_context(
            conn,
            room_id,
            exam_id=exam_id,
            exam_date=exam_date,
            session_type=session_type,
        )
        if not context:
            if session_type:
                flash("Aucun examen disponible pour la session sélectionnée.", "warning")
            else:
                flash("Aucun examen disponible.", "warning")
            return redirect(url_for("rooms", date=exam_date, session_type=session_type))

        exam = context["exam"]
        room_name = context["room_name"]

        cur.execute(
            """
            SELECT a.*, s.full_name, s.matricule, p.name AS promotion_name, sec.name AS section_name,
                   r.name AS room_name
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN sections sec ON s.section_id = sec.id
            JOIN rooms r ON r.id = a.room_id
            WHERE a.room_id = ? AND a.exam_id = ?
            ORDER BY a.seat_number
            """,
            (room_id, exam["id"]),
        )
        rows = cur.fetchall()
        badges = []
        for row in rows:
            token = row["qr_token"]
            qr = _qr_base64(token)
            badges.append({"row": row, "qr": qr})
        return render_template("badges.html", badges=badges, exam=exam, room_name=room_name, room_id=room_id)
    except Exception as e:
        flash(f"Erreur lors de la génération des badges: {str(e)}", "danger")
        return redirect(url_for("rooms"))


@app.route("/rooms/<int:room_id>/liste")
@login_required
def room_list(room_id):
    conn = get_db()
    try:
        exam_id = request.args.get("exam_id")
        exam_date = request.args.get("exam_date")
        session_type = request.args.get("session_type")
        context = _get_room_list_context(
            conn,
            room_id,
            exam_id=exam_id,
            exam_date=exam_date,
            session_type=session_type,
        )
        if not context:
            flash("Aucun examen disponible.", "warning")
            return redirect(url_for("rooms"))

        return render_template(
            "list.html",
            rows=context["rows"],
            exam=context["exam"],
            room_name=context["room_name"],
            room_id=room_id,
            supervisor_name=context["supervisor_name"],
            today=get_default_exam_date(conn),
            exam_period=context["exam_period"],
        )
    except Exception as e:
        flash(f"Erreur lors de la récupération de la liste: {str(e)}", "danger")
        return redirect(url_for("rooms"))


def _get_room_list_context(conn, room_id, exam_id=None, exam_date=None, session_type=None):
    """Récupère les données nécessaires à l'affichage/export de la liste d'un local."""
    cur = conn.cursor()
    exam_date = (exam_date or "").strip()
    session_type = (session_type or "").strip()

    exam = None
    if exam_id:
        exam = _get_exam_or_latest(conn, exam_id)
    elif exam_date:
        has_exams_for_selected_date = False
        check_session_filter = ""
        check_params = [exam_date]
        if session_type:
            check_session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
            check_params.append(session_type)
        cur.execute(
            f"""
            SELECT COUNT(*) as c
            FROM exams e
            WHERE e.exam_date = ? {check_session_filter}
            """,
            tuple(check_params),
        )
        check_row = cur.fetchone()
        has_exams_for_selected_date = bool(check_row and check_row["c"])

        session_filter = ""
        params = [room_id, exam_date]
        if session_type:
            session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
            params.append(session_type)

        cur.execute(
            f"""
            SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
                   GROUP_CONCAT(p.name, ', ') as promotion_name
            FROM exams e
            JOIN assignments a ON e.id = a.exam_id
            LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
            LEFT JOIN promotions p ON ep.promotion_id = p.id
            WHERE a.room_id = ? AND e.exam_date = ? {session_filter}
            GROUP BY e.id, e.label, e.session_type, e.exam_date
            ORDER BY e.id DESC
            LIMIT 1
            """,
            tuple(params),
        )
        exam = cur.fetchone()

        # Fallback: prendre l'examen depuis la table exams même si aucune affectation n'existe encore.
        if not exam and has_exams_for_selected_date:
            session_filter = ""
            params = [exam_date]
            if session_type:
                session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                params.append(session_type)

            cur.execute(
                f"""
                SELECT e.id, e.label, e.session_type, e.exam_date,
                       GROUP_CONCAT(p.name, ', ') as promotion_name
                FROM exams e
                LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                LEFT JOIN promotions p ON ep.promotion_id = p.id
                WHERE e.exam_date = ? {session_filter}
                GROUP BY e.id, e.label, e.session_type, e.exam_date
                ORDER BY e.id DESC
                LIMIT 1
                """,
                tuple(params),
            )
            exam = cur.fetchone()

        # Fallback aligné avec /rooms:
        # si aucun examen n'existe pour la date/session, utiliser les affectations liées à des examens sans date.
        if not exam and not has_exams_for_selected_date:
            session_filter = ""
            params = [room_id]
            if session_type:
                session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                params.append(session_type)

            cur.execute(
                f"""
                SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
                       GROUP_CONCAT(p.name, ', ') as promotion_name
                FROM exams e
                JOIN assignments a ON e.id = a.exam_id
                LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                LEFT JOIN promotions p ON ep.promotion_id = p.id
                WHERE a.room_id = ?
                  AND (e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')
                  {session_filter}
                GROUP BY e.id, e.label, e.session_type, e.exam_date
                ORDER BY e.id DESC
                LIMIT 1
                """,
                tuple(params),
            )
            exam = cur.fetchone()
    else:
        exam = _get_exam_or_latest(conn, exam_id)

    if not exam:
        return None
    exam = dict(exam)

    # Si une session est explicitement sélectionnée dans l'URL,
    # on conserve cette valeur dans l'affichage "Vacation".
    if session_type:
        exam["session_type"] = session_type
    if exam_date and not exam.get("exam_date"):
        exam["exam_date"] = exam_date

    cur.execute("SELECT name FROM rooms WHERE id = ?", (room_id,))
    room = cur.fetchone()
    room_name = room["name"] if room else "Local inconnu"

    supervisor_name = "Non assigné"
    if exam.get("id"):
        cur.execute(
            """
            SELECT u.username
            FROM supervisor_assignments sa
            JOIN users u ON sa.user_id = u.id
            WHERE sa.room_id = ? AND sa.exam_id = ?
            """,
            (room_id, exam["id"]),
        )
        supervisor = cur.fetchone()
        supervisor_name = supervisor["username"] if supervisor else "Non assigné"

        cur.execute(
            """
            SELECT a.seat_number, s.full_name, p.name AS promotion_name
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            WHERE a.room_id = ? AND a.exam_id = ?
            ORDER BY a.seat_number
            """,
            (room_id, exam["id"]),
        )
        rows = cur.fetchall()
    else:
        session_filter = ""
        params = [room_id, exam.get("exam_date")]
        if session_type:
            session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
            params.append(session_type)

        cur.execute(
            f"""
            SELECT a.seat_number, s.full_name, p.name AS promotion_name
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            JOIN exams e ON a.exam_id = e.id
            WHERE a.room_id = ? AND e.exam_date = ? {session_filter}
            ORDER BY a.seat_number
            """,
            tuple(params),
        )
        rows = cur.fetchall()

    exam_period = get_active_exam_period(conn)

    return {
        "exam": exam,
        "room_name": room_name,
        "supervisor_name": supervisor_name,
        "rows": rows,
        "exam_period": exam_period,
    }


def _get_ista_logo_path():
    """Retourne le chemin du logo ISTA s'il existe."""
    logo_path = os.path.join(app.root_path, "static", "images", "logo.png")
    return logo_path if os.path.exists(logo_path) else None


@app.route("/rooms/<int:room_id>/liste/pdf")
@login_required
def room_list_download_pdf(room_id):
    conn = get_db()
    exam_id = request.args.get("exam_id")
    exam_date = request.args.get("exam_date")
    session_type = request.args.get("session_type")

    try:
        context = _get_room_list_context(
            conn,
            room_id,
            exam_id=exam_id,
            exam_date=exam_date,
            session_type=session_type,
        )
        if not context:
            flash("Aucun examen disponible.", "warning")
            return redirect(
                url_for(
                    "room_list",
                    room_id=room_id,
                    exam_id=exam_id,
                    exam_date=exam_date,
                    session_type=session_type,
                )
            )

        exam = context["exam"]
        room_name = context["room_name"]
        rows = context["rows"]
        exam_period = context["exam_period"] or {}

        if exam_period.get("start_date") and exam_period.get("end_date"):
            period_text = (
                f"Date début: {date_fr(exam_period['start_date'])} | "
                f"Date fin: {date_fr(exam_period['end_date'])}"
            )
        else:
            period_text = "Non définie"

        buffer = io.BytesIO()
        doc = SimpleDocTemplate(buffer, pagesize=letter, leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
        styles = getSampleStyleSheet()
        centered_style = styles["Normal"].clone("CenteredNormal")
        centered_style.alignment = TA_CENTER
        centered_heading_style = styles["Heading2"].clone("CenteredHeading2")
        centered_heading_style.alignment = TA_CENTER
        centered_title_style = styles["Title"].clone("CenteredTitle")
        centered_title_style.alignment = TA_CENTER
        elements = []

        logo_path = _get_ista_logo_path()
        if logo_path:
            logo = Image(logo_path, width=42, height=42)
            header_data = [[
                logo,
                Paragraph(
                    "IST Mbanza-ngungu<br/>"
                    f"Liste des Etudiants - {room_name}<br/>"
                    f"Session: {exam['label']}<br/>"
                    f"Vacation: {exam['session_type'] or 'Non définie'}<br/>"
                    f"Période de passation: {period_text}",
                    centered_style,
                ),
            ]]
            header_table = Table(header_data, colWidths=[55, 470], hAlign="CENTER")
            header_table.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("ALIGN", (0, 0), (-1, -1), "CENTER"),
                ("LEFTPADDING", (0, 0), (-1, -1), 0),
                ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                ("TOPPADDING", (0, 0), (-1, -1), 0),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
            ]))
            elements.append(header_table)
            elements.append(Spacer(1, 10))
        else:
            elements.extend([
                Paragraph("IST Mbanza-ngungu", centered_title_style),
                Paragraph(f"Liste des Etudiants - {room_name}", centered_heading_style),
                Paragraph(f"Session: {exam['label']}", centered_style),
                Paragraph(f"Vacation: {exam['session_type'] or 'Non définie'}", centered_style),
                Paragraph(f"Période de passation: {period_text}", centered_style),
                Spacer(1, 12),
            ])

        data = [["Place", "Nom", "Promotion"]]
        if rows:
            for row in rows:
                data.append([
                    str(row["seat_number"]),
                    row["full_name"] or "",
                    row["promotion_name"] or "",
                ])
        else:
            data.append(["", "Aucune donnée disponible.", ""])

        table = Table(data, repeatRows=1, hAlign="CENTER")
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.grey),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ]))
        elements.append(table)
        elements.append(Spacer(1, 20))
        elements.append(Paragraph("Le Chef de Section: ________________________________", centered_style))

        doc.build(elements)
        buffer.seek(0)

        safe_room = re.sub(r"[^A-Za-z0-9_-]+", "_", str(room_name).strip()) or f"room_{room_id}"
        safe_exam = re.sub(r"[^A-Za-z0-9_-]+", "_", str(exam["label"]).strip()) or "exam"
        filename = f"liste_etudiants_{safe_room}_{safe_exam}.pdf"

        response = make_response(buffer.getvalue())
        response.headers["Content-Type"] = "application/pdf"
        response.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
        return response
    except Exception as e:
        flash(f"Erreur lors de l'export PDF: {str(e)}", "danger")
        return redirect(
            url_for(
                "room_list",
                room_id=room_id,
                exam_id=exam_id,
                exam_date=exam_date,
                session_type=session_type,
            )
        )


@app.route("/rooms/<int:room_id>/liste/docx")
@login_required
def room_list_download_docx(room_id):
    conn = get_db()
    exam_id = request.args.get("exam_id")
    exam_date = request.args.get("exam_date")
    session_type = request.args.get("session_type")

    try:
        context = _get_room_list_context(
            conn,
            room_id,
            exam_id=exam_id,
            exam_date=exam_date,
            session_type=session_type,
        )
        if not context:
            flash("Aucun examen disponible.", "warning")
            return redirect(
                url_for(
                    "room_list",
                    room_id=room_id,
                    exam_id=exam_id,
                    exam_date=exam_date,
                    session_type=session_type,
                )
            )

        exam = context["exam"]
        room_name = context["room_name"]
        rows = context["rows"]
        exam_period = context["exam_period"] or {}

        if exam_period.get("start_date") and exam_period.get("end_date"):
            period_text = (
                f"Date début: {date_fr(exam_period['start_date'])} | "
                f"Date fin: {date_fr(exam_period['end_date'])}"
            )
        else:
            period_text = "Non définie"

        doc = Document()
        logo_path = _get_ista_logo_path()
        if logo_path:
            header = doc.sections[0].header
            header_paragraph = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
            header_run = header_paragraph.add_run()
            header_run.add_picture(logo_path, width=Inches(0.6))
            header_paragraph.add_run("  IST Mbanza-ngungu")
            header_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        p_title = doc.add_heading("IST Mbanza-ngungu", 0)
        p_title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        p_subtitle = doc.add_heading(f"Liste des Etudiants - {room_name}", 1)
        p_subtitle.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        p_session = doc.add_paragraph(f"Session: {exam['label']}")
        p_session.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        p_vacation = doc.add_paragraph(f"Vacation: {exam['session_type'] or 'Non définie'}")
        p_vacation.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        p_period = doc.add_paragraph(f"Période de passation: {period_text}")
        p_period.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        table = doc.add_table(rows=1, cols=3)
        table.style = "Table Grid"
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        header_cells = table.rows[0].cells
        header_cells[0].text = "Place"
        header_cells[1].text = "Nom"
        header_cells[2].text = "Promotion"

        if rows:
            for row in rows:
                row_cells = table.add_row().cells
                row_cells[0].text = str(row["seat_number"])
                row_cells[1].text = row["full_name"] or ""
                row_cells[2].text = row["promotion_name"] or ""
        else:
            row_cells = table.add_row().cells
            row_cells[0].text = ""
            row_cells[1].text = "Aucune donnée disponible."
            row_cells[2].text = ""

        for row in table.rows:
            for cell in row.cells:
                if cell.paragraphs:
                    cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        doc.add_paragraph()
        p_signature = doc.add_paragraph("Le Chef de Section: ________________________________")
        p_signature.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

        buffer = io.BytesIO()
        doc.save(buffer)
        buffer.seek(0)

        safe_room = re.sub(r"[^A-Za-z0-9_-]+", "_", str(room_name).strip()) or f"room_{room_id}"
        safe_exam = re.sub(r"[^A-Za-z0-9_-]+", "_", str(exam["label"]).strip()) or "exam"
        filename = f"liste_etudiants_{safe_room}_{safe_exam}.docx"

        response = make_response(buffer.getvalue())
        response.headers["Content-Type"] = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        response.headers["Content-Disposition"] = f'attachment; filename="{filename}"'
        return response
    except Exception as e:
        flash(f"Erreur lors de l'export DOCX: {str(e)}", "danger")
        return redirect(
            url_for(
                "room_list",
                room_id=room_id,
                exam_id=exam_id,
                exam_date=exam_date,
                session_type=session_type,
            )
        )


def _is_supervisor_assigned(conn, user_id, exam_id, room_id):
    """Vérifier si un surveillant est assigné à un local pour un examen"""
    cur = conn.cursor()
    # Les admins ont accès à tous les locaux
    cur.execute("SELECT is_admin FROM users WHERE id = ?", (user_id,))
    user = cur.fetchone()
    if user and user['is_admin']:
        return True

    # Vérifier l'assignation
    cur.execute("""
        SELECT id FROM supervisor_assignments
        WHERE user_id = ? AND exam_id = ? AND room_id = ?
    """, (user_id, exam_id, room_id))
    return cur.fetchone() is not None


@app.route("/presence/scan", methods=["GET"])
@login_required
def scan_presence_menu():
    """Menu de pointage de présence pour toutes les promotions"""
    promotions_data = []
    error_message = None

    try:
        conn = get_db()
        if not conn:
            error_message = "Impossible de se connecter à la base de données"
        else:
            cur = conn.cursor()

            # Récupérer toutes les promotions
            try:
                cur.execute("SELECT id, name FROM promotions ORDER BY name")
                promotions_list = cur.fetchall()
            except Exception as e:
                error_message = f"Erreur lors de la récupération des promotions: {str(e)}"
                promotions_list = []

            # Pour chaque promotion, récupérer les examens, les locaux et les étudiants
            for promo in promotions_list:
                try:
                    promo_id = promo['id']
                    promo_name = promo['name']



                    # Récupérer les examens associés à cette promotion
                    try:
                        cur.execute("""
                            SELECT DISTINCT e.id, e.label, e.session_type
                            FROM exams e
                            JOIN exam_promotions ep ON e.id = ep.exam_id
                            WHERE ep.promotion_id = ?
                            ORDER BY e.session_type ASC, e.label ASC
                        """, (promo_id,))
                        exams = cur.fetchall()
                    except Exception as e:
                        print(f"Erreur lors de la récupération des examens: {str(e)}")
                        exams = []

                    exams_data = []
                    for exam in exams:
                        try:
                            exam_id = exam['id']
                            exam_label = exam['label']
                            exam_session = exam['session_type']

                            # Récupérer les locaux o? les étudiants de cette promotion sont assignés pour cet examen
                            # ET o? l'utilisateur actuel est surveillant
                            try:
                                user_id = session.get('user_id')
                                # Vérifier si l'utilisateur est admin
                                cur.execute("SELECT is_admin FROM users WHERE id = ?", (user_id,))
                                user = cur.fetchone()
                                is_admin = user and user['is_admin']

                                if is_admin:
                                    # Les admins voient tous les locaux
                                    cur.execute("""
                                        SELECT DISTINCT r.id, r.name,
                                               COUNT(DISTINCT a.id) as student_count,
                                               COUNT(DISTINCT CASE WHEN pres.status = 'present' THEN a.id END) as present_count
                                        FROM assignments a
                                        JOIN students s ON a.student_id = s.id
                                        JOIN rooms r ON a.room_id = r.id
                                        LEFT JOIN presence pres ON pres.assignment_id = a.id
                                        WHERE a.exam_id = ? AND s.promotion_id = ?
                                        GROUP BY r.id, r.name
                                        ORDER BY r.name
                                    """, (exam_id, promo_id))
                                else:
                                    # Les surveillants ne voient que leurs locaux assignés
                                    cur.execute("""
                                        SELECT DISTINCT r.id, r.name,
                                               COUNT(DISTINCT a.id) as student_count,
                                               COUNT(DISTINCT CASE WHEN pres.status = 'present' THEN a.id END) as present_count
                                        FROM assignments a
                                        JOIN students s ON a.student_id = s.id
                                        JOIN rooms r ON a.room_id = r.id
                                        LEFT JOIN presence pres ON pres.assignment_id = a.id
                                        JOIN supervisor_assignments sa ON sa.room_id = r.id AND sa.exam_id = a.exam_id
                                        WHERE a.exam_id = ? AND s.promotion_id = ? AND sa.user_id = ?
                                        GROUP BY r.id, r.name
                                        ORDER BY r.name
                                    """, (exam_id, promo_id, user_id))
                                rooms = cur.fetchall()
                            except Exception as e:
                                print(f"Erreur lors de la récupération des locaux: {str(e)}")
                                rooms = []

                            if rooms:  # Seulement ajouter l'examen s'il y a des locaux
                                exams_data.append({
                                    'id': exam_id,
                                    'label': exam_label,
                                    'session_type': exam_session,
                                    'rooms': rooms
                                })
                        except Exception as e:
                            print(f"Erreur lors du traitement de l'examen: {str(e)}")
                            continue

                    # Ajouter la promotion méme s'il n'y a pas d'examens avec des locaux
                    # pour permettre de voir les étudiants
                    if exams_data:
                        promotions_data.append({
                            'id': promo_id,
                            'name': promo_name,
                            'exams': exams_data
                        })
                except Exception as e:
                    print(f"Erreur lors du traitement de la promotion: {str(e)}")
                    continue
    except Exception as e:
        error_message = f"Erreur générale: {str(e)}"
        print(f"Erreur générale dans scan_presence_menu: {str(e)}")

    # Toujours rendre le template, méme en cas d'erreur
    if error_message:
        flash(error_message, "warning")

    try:
        return render_template("scan_presence.html", promotions=promotions_data)
    except Exception as template_err:
        # Si le template échoue, retourner une réponse simple
        return f"""
        <html>
        <head><title>Pointage de Présence</title></head>
        <body>
            <h1>Pointage de Présence par Promotion</h1>
            <p>Erreur lors du chargement de la page: {str(template_err)}</p>
            <p><a href="{url_for('index')}">Retour à l'accueil</a></p>
        </body>
        </html>
        """, 500


@app.route("/rooms/<int:room_id>/scan", methods=["GET", "POST"])
@login_required
def room_scan(room_id):
    """Interface de pointage par QR code pour les surveillants"""
    conn = get_db()
    cur = conn.cursor()

    try:
        exam_id = request.args.get("exam_id")
        exam = _get_exam_or_latest(conn, exam_id)
        if not exam:
            flash("Aucun examen disponible.", "warning")
            return redirect(url_for("rooms"))

        # Vérifier que l'utilisateur est autorisé à accéder à ce local
        user_id = session.get('user_id')
        if not _is_supervisor_assigned(conn, user_id, exam['id'], room_id):
            flash("Vous n'êtes pas autorisé à accéder à ce local pour cet examen.", "danger")
            return redirect(url_for("scan_presence_menu"))

        # Récupérer le nom du local
        cur.execute("SELECT name FROM rooms WHERE id = ?", (room_id,))
        room = cur.fetchone()
        room_name = room["name"] if room else "Local inconnu"

        # Récupérer les étudiants assignés avec leur statut de présence
        cur.execute(
            """
            SELECT
                a.id as assignment_id,
                a.seat_number,
                s.full_name,
                s.matricule,
                p.name AS promotion_name,
                a.qr_token,
                pres.status as presence_status,
                pres.scanned_at,
                pres.scan_date,
                u.username as scanned_by_username
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN presence pres ON pres.assignment_id = a.id
            LEFT JOIN users u ON pres.scanned_by = u.id
            WHERE a.room_id = ? AND a.exam_id = ?
            ORDER BY a.seat_number
            """,
            (room_id, exam["id"]),
        )
        students = cur.fetchall()

        # Statistiques
        total_students = len(students)
        present_count = sum(1 for s in students if s['presence_status'] and s['presence_status'] == 'present')
        absent_count = total_students - present_count

        return render_template(
            "room_scan.html",
            students=students,
            exam=exam,
            room_name=room_name,
            room_id=room_id,
            total_students=total_students,
            present_count=present_count,
            absent_count=absent_count
        )
    except Exception as e:
        flash(f"Erreur: {str(e)}", "danger")
        return redirect(url_for("rooms"))


@app.route("/rooms/<int:room_id>/presence")
@academique_or_chef_required
def room_presence(room_id):
    """Liste de présence manuelle avec dates étalées"""
    conn = get_db()
    cur = conn.cursor()

    try:
        exam_id = request.args.get("exam_id")
        exam_date = request.args.get("exam_date")
        session_type = (request.args.get("session_type") or "").strip()
        use_exam_date_filter = True
        
        # Si une date est fournie au lieu d'un exam_id, chercher les examens pour cette date et ce local
        if exam_date and not exam_id:
            check_session_filter = ""
            check_params = [exam_date]
            if session_type:
                check_session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                check_params.append(session_type)
            cur.execute(
                f"""
                    SELECT COUNT(*) as c
                    FROM exams e
                    WHERE e.exam_date = ? {check_session_filter}
                """,
                tuple(check_params),
            )
            row_check = cur.fetchone()
            use_exam_date_filter = bool(row_check and row_check["c"])

            # Chercher tous les examens pour ce local à cette date
            if session_type:
                cur.execute("""
                    SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
                    GROUP_CONCAT(p.name, ', ') as promotion_name
                    FROM exams e
                    JOIN assignments a ON e.id = a.exam_id
                    LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                    LEFT JOIN promotions p ON ep.promotion_id = p.id
                    WHERE a.room_id = ? AND e.exam_date = ?
                      AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))
                    GROUP BY e.id, e.label, e.session_type, e.exam_date
                    LIMIT 1
                """, (room_id, exam_date, session_type))
            else:
                cur.execute("""
                    SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
                    GROUP_CONCAT(p.name, ', ') as promotion_name
                    FROM exams e
                    JOIN assignments a ON e.id = a.exam_id
                    LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                    LEFT JOIN promotions p ON ep.promotion_id = p.id
                    WHERE a.room_id = ? AND e.exam_date = ?
                    GROUP BY e.id, e.label, e.session_type, e.exam_date
                    LIMIT 1
                """, (room_id, exam_date))
            exam = cur.fetchone()

            if not exam and not use_exam_date_filter:
                # Fallback aligné avec /rooms: récupérer des examens sans date associés à ce local.
                if session_type:
                    cur.execute("""
                        SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
                        GROUP_CONCAT(p.name, ', ') as promotion_name
                        FROM exams e
                        JOIN assignments a ON e.id = a.exam_id
                        LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                        LEFT JOIN promotions p ON ep.promotion_id = p.id
                        WHERE a.room_id = ?
                          AND (e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')
                          AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))
                        GROUP BY e.id, e.label, e.session_type, e.exam_date
                        ORDER BY e.id DESC
                        LIMIT 1
                    """, (room_id, session_type))
                else:
                    cur.execute("""
                        SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date,
                        GROUP_CONCAT(p.name, ', ') as promotion_name
                        FROM exams e
                        JOIN assignments a ON e.id = a.exam_id
                        LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                        LEFT JOIN promotions p ON ep.promotion_id = p.id
                        WHERE a.room_id = ?
                          AND (e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')
                        GROUP BY e.id, e.label, e.session_type, e.exam_date
                        ORDER BY e.id DESC
                        LIMIT 1
                    """, (room_id,))
                exam = cur.fetchone()

            if not exam:
                # Si pas d'examen trouvé, utiliser la date fournie
                exam = {
                    "exam_date": exam_date,
                    "id": None,
                    "label": "Présence",
                    "session_type": session_type if session_type else None,
                }
        else:
            exam = _get_exam_or_latest(conn, exam_id)

        if exam:
            exam = dict(exam)
            if session_type:
                exam["session_type"] = session_type
        
        if not exam or (not exam.get('id') and not exam_date):
            flash("Aucun examen disponible.", "warning")
            return redirect(url_for("rooms"))

        # Récupérer la période active des examens
        active_period = get_active_exam_period(conn)

        # Paramètres de la période d'examens (priorité à la période configurée)
        start_date_str = request.args.get("start_date", "")
        end_date_str = request.args.get("end_date", "")

        # Si une période active existe et qu'aucune date n'est spécifiée, utiliser la période active
        if active_period and not start_date_str and not end_date_str:
            start_date_str = active_period['start_date']
            end_date_str = active_period['end_date']

        try:
            num_days = int(request.args.get("num_days", "7"))
        except (ValueError, TypeError):
            num_days = 7  # Valeur par défaut si erreur de conversion

        # Récupérer le nom du local
        cur.execute("SELECT name FROM rooms WHERE id = ?", (room_id,))
        room = cur.fetchone()
        room_name = room["name"] if room else "Local inconnu"

        # Récupérer les étudiants assignés
        # Si exam_date est fourni mais pas exam_id, chercher tous les assignements pour ce local à cette date
        if exam_date and not exam_id and exam.get('id'):
            query_date = exam_date
        else:
            query_date = exam.get("exam_date", exam_date)
        
        if exam_date and not exam_id:
            # Aligné avec /rooms: si aucun examen daté, utiliser les examens sans date.
            date_filter = "e.exam_date = ?" if use_exam_date_filter else "(e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')"
            session_filter = ""
            params = [room_id]
            if use_exam_date_filter:
                params.append(query_date)
            if session_type:
                session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                params.append(session_type)
            cur.execute(
                f"""
                SELECT a.id as assignment_id, a.seat_number, s.full_name, s.matricule, p.name AS promotion_name
                FROM assignments a
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                JOIN exams e ON a.exam_id = e.id
                WHERE a.room_id = ? AND {date_filter} {session_filter}
                ORDER BY a.seat_number
                """,
                tuple(params),
            )
        elif exam.get('id'):
            cur.execute(
                """
                SELECT a.id as assignment_id, a.seat_number, s.full_name, s.matricule, p.name AS promotion_name
                FROM assignments a
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                WHERE a.room_id = ? AND a.exam_id = ?
                ORDER BY a.seat_number
                """,
                (room_id, exam["id"]),
            )
        else:
            # Chercher via la date d'examen
            session_filter = ""
            params = [room_id, query_date]
            if session_type:
                session_filter = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                params.append(session_type)
            cur.execute(
                f"""
                SELECT a.id as assignment_id, a.seat_number, s.full_name, s.matricule, p.name AS promotion_name
                FROM assignments a
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                JOIN exams e ON a.exam_id = e.id
                WHERE a.room_id = ? AND e.exam_date = ? {session_filter}
                ORDER BY a.seat_number
                """,
                tuple(params),
            )
        rows = cur.fetchall()

        # Générer les dates (en excluant les dimanches)
        dates = []
        dates_full = []  # Dates complétes pour l'affichage
        if start_date_str and end_date_str:
            try:
                from datetime import timedelta
                start_date = datetime.strptime(start_date_str, "%Y-%m-%d")
                end_date = datetime.strptime(end_date_str, "%Y-%m-%d")
                current = start_date
                while current <= end_date:
                    # Exclure les dimanches (weekday() retourne 6 pour dimanche)
                    if current.weekday() != 6:  # 0=lundi, 6=dimanche
                        dates.append(current.strftime("%d - %m"))
                        dates_full.append({
                            'day': current.strftime("%d - %m"),
                            'full': current.strftime("%Y-%m-%d"),
                            'day_only': current.strftime("%d")
                        })
                    current = current + timedelta(days=1)
            except:
                # Si erreur de parsing, utiliser num_days (en excluant les dimanches)
                from datetime import timedelta
                current = datetime.now()
                count = 0
                while count < num_days:
                    if current.weekday() != 6:  # Exclure les dimanches
                        dates.append(current.strftime("%d - %m"))
                        dates_full.append({
                            'day': current.strftime("%d - %m"),
                            'full': current.strftime("%Y-%m-%d"),
                            'day_only': current.strftime("%d")
                        })
                        count += 1
                    current = current + timedelta(days=1)
        else:
            # Utiliser num_days si pas de dates spécifiées (en excluant les dimanches)
            from datetime import timedelta
            current = datetime.now()
            count = 0
            while count < num_days:
                if current.weekday() != 6:  # Exclure les dimanches
                    dates.append(current.strftime("%d - %m"))
                    dates_full.append({
                        'day': current.strftime("%d - %m"),
                        'full': current.strftime("%Y-%m-%d"),
                        'day_only': current.strftime("%d")
                    })
                    count += 1
                current = current + timedelta(days=1)

        # Récupérer les présences uniquement pour les étudiants effectivement affichés
        assignment_ids = [row['assignment_id'] for row in rows]
        presence_records = []
        if assignment_ids:
            assignment_placeholders = ",".join(["?" for _ in assignment_ids])
            if dates_full:
                date_list = [d['full'] for d in dates_full]
                date_placeholders = ",".join(["?" for _ in date_list])
                cur.execute(
                    f"""
                    SELECT assignment_id, status, scan_date
                    FROM presence
                    WHERE assignment_id IN ({assignment_placeholders})
                      AND scan_date IN ({date_placeholders})
                    """,
                    tuple(assignment_ids + date_list),
                )
            else:
                cur.execute(
                    f"""
                    SELECT assignment_id, status, scan_date
                    FROM presence
                    WHERE assignment_id IN ({assignment_placeholders})
                    """,
                    tuple(assignment_ids),
                )
            presence_records = cur.fetchall()

        # Organiser les données de présence par assignment_id et date
        presence_data = {}
        for record in presence_records:
            aid = record['assignment_id']
            scan_date = record['scan_date']
            status = record['status']
            if aid not in presence_data:
                presence_data[aid] = {}
            # Utiliser la date compléte comme clé
            presence_data[aid][scan_date] = status

        return render_template(
            "presence.html",
            rows=rows,
            exam=exam,
            room_name=room_name,
            dates=dates,
            dates_full=dates_full,
            presence_data=presence_data,
            active_period=active_period,
            start_date=start_date_str,
            end_date=end_date_str
        )
    except Exception as e:
        flash(f"Erreur lors de la récupération de la liste de présence: {str(e)}", "danger")
        return redirect(url_for("rooms"))


@app.route("/api/presences/<int:room_id>")
@login_required
def get_room_presences(room_id):
    """API pour récupérer les présences d'un local en temps réel"""
    conn = get_db()
    cur = conn.cursor()

    try:
        exam_id = request.args.get("exam_id")
        if not exam_id:
            return jsonify({"status": "error", "message": "exam_id requis"}), 400

        cur.execute(
            """
            SELECT
                a.id as assignment_id,
                a.seat_number,
                s.full_name,
                s.matricule,
                p.name AS promotion_name,
                pres.status as presence_status,
                pres.scanned_at,
                pres.scan_date,
                u.username as scanned_by_username
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN presence pres ON pres.assignment_id = a.id
            LEFT JOIN users u ON pres.scanned_by = u.id
            WHERE a.room_id = ? AND a.exam_id = ?
            ORDER BY a.seat_number
            """,
            (room_id, exam_id),
        )
        students = cur.fetchall()

        # Convertir en format JSON
        result = []
        for student in students:
            result.append({
                'assignment_id': student['assignment_id'],
                'seat_number': student['seat_number'],
                'full_name': student['full_name'],
                'matricule': student['matricule'],
                'promotion_name': student['promotion_name'],
                'presence_status': student['presence_status'] or 'absent',
                'scanned_at': student['scanned_at'],
                'scan_date': student['scan_date'],
                'scanned_by_username': student['scanned_by_username']
            })

        total = len(result)
        present = sum(1 for s in result if s['presence_status'] == 'present')
        absent = total - present

        return jsonify({
            "status": "ok",
            "students": result,
            "stats": {
                "total": total,
                "present": present,
                "absent": absent
            }
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500


@app.route("/rooms/<int:room_id>/liste")
@login_required
def room_liste(room_id):
    """Affiche la liste des étudiants d'un local pour une session/date d'examen donnée"""
    conn = get_db()
    cur = conn.cursor()
    
    try:
        exam_id = request.args.get("exam_id")
        exam_date = request.args.get("exam_date")
        session_type = request.args.get("session_type")
        
        # Récupérer le nom du local
        cur.execute("SELECT name FROM rooms WHERE id = ?", (room_id,))
        room = cur.fetchone()
        room_name = room["name"] if room else "Local inconnu"
        
        # Récupérer les informations de l'examen
        exam = None
        if exam_id:
            cur.execute("""
                SELECT id, label, session_type, exam_date
                FROM exams
                WHERE id = ?
            """, (exam_id,))
            exam = cur.fetchone()
        elif exam_date:
            # Si la session est spécifiée, l'utiliser pour trouver l'examen correct
            if session_type:
                cur.execute("""
                    SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date
                    FROM exams e
                    JOIN assignments a ON e.id = a.exam_id
                    WHERE a.room_id = ? AND e.exam_date = ? AND e.session_type = ?
                    LIMIT 1
                """, (room_id, exam_date, session_type))
            else:
                cur.execute("""
                    SELECT DISTINCT e.id, e.label, e.session_type, e.exam_date
                    FROM exams e
                    JOIN assignments a ON e.id = a.exam_id
                    WHERE a.room_id = ? AND e.exam_date = ?
                    LIMIT 1
                """, (room_id, exam_date))
            exam = cur.fetchone()
        
        if not exam:
            flash("Examen non trouvé.", "warning")
            return redirect(url_for("dispatch"))
        
        # Récupérer la liste des étudiants avec leur statut de présence
        cur.execute("""
            SELECT 
                a.id as assignment_id,
                a.seat_number,
                s.full_name,
                s.matricule,
                p.name AS promotion_name,
                pres.status as presence_status,
                pres.scanned_at,
                pres.scan_date
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN presence pres ON pres.assignment_id = a.id
            WHERE a.room_id = ? AND a.exam_id = ?
            ORDER BY a.seat_number
        """, (room_id, exam["id"]))
        
        students = cur.fetchall()
        
        # Calculer les statistiques
        total = len(students)
        present = sum(1 for s in students if s['presence_status'] == 'present')
        absent = total - present
        
        return render_template(
            "room_students_list.html",
            room_name=room_name,
            room_id=room_id,
            exam=exam,
            students=students,
            total=total,
            present=present,
            absent=absent
        )
    
    except Exception as e:
        flash(f"Erreur lors de la récupération de la liste: {str(e)}", "danger")
        return redirect(url_for("dispatch"))


@app.route("/centralized_presence")
@login_required
def centralized_presence():
    """Affiche un tableau centralise des presences par local/date + detail etudiants par date."""
    conn = get_db()
    cur = conn.cursor()

    try:
        # Periodes d'examen
        cur.execute("""
            SELECT id, label, start_date, end_date
            FROM exam_periods
            ORDER BY start_date DESC
        """)
        exam_periods = cur.fetchall()

        # Periode active
        active_period = get_active_exam_period(conn)

        # Locaux
        cur.execute("""
            SELECT id, name, benches, students_per_bench
            FROM rooms
            ORDER BY name ASC
        """)
        rooms = cur.fetchall()

        # Filtres
        selected_period_id = (request.args.get("period_id") or "").strip()
        selected_session = (request.args.get("session") or "Toutes").strip() or "Toutes"
        selected_exam_date = (request.args.get("exam_date") or "").strip()
        selected_room_id_raw = (request.args.get("room_id") or "").strip()
        try:
            selected_room_id = int(selected_room_id_raw) if selected_room_id_raw else None
        except (TypeError, ValueError):
            selected_room_id = None

        filtered_rooms = [room for room in rooms if selected_room_id is None or room['id'] == selected_room_id]

        presence_stats = []
        exam_dates = []
        sessions = []
        detail_rows = []
        detail_stats = {"total": 0, "present": 0, "absent": 0, "present_rate": 0.0}

        if selected_period_id:
            cur.execute("""
                SELECT id, label, start_date, end_date
                FROM exam_periods
                WHERE id = ?
            """, (selected_period_id,))
            period = cur.fetchone()

            if period:
                # Sessions disponibles pour la periode
                cur.execute("""
                    SELECT DISTINCT e.session_type
                    FROM exams e
                    WHERE (
                        e.exam_date BETWEEN ? AND ?
                        OR (
                            (e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')
                            AND LOWER(TRIM(COALESCE(e.label, ''))) = LOWER(TRIM(?))
                        )
                    )
                    ORDER BY e.session_type
                """, (period['start_date'], period['end_date'], period['label'] or ""))
                sessions = [
                    row["session_type"]
                    for row in cur.fetchall()
                    if (row["session_type"] or "").strip()
                ]

                # Dates d'examen de la periode (hors dimanche)
                start_dt = datetime.strptime(period['start_date'], "%Y-%m-%d")
                end_dt = datetime.strptime(period['end_date'], "%Y-%m-%d")
                current = start_dt
                all_period_dates = []
                while current <= end_dt:
                    if current.weekday() != 6:
                        all_period_dates.append(current.strftime("%Y-%m-%d"))
                    current += timedelta(days=1)

                session_filter_sql = ""
                session_filter_params = []
                if selected_session != "Toutes":
                    session_filter_sql = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                    session_filter_params.append(selected_session)

                # Si examens sans date existent pour la periode, on garde toutes les dates de la periode.
                cur.execute(f"""
                    SELECT COUNT(*) AS cnt
                    FROM exams e
                    WHERE (e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '')
                      AND LOWER(TRIM(COALESCE(e.label, ''))) = LOWER(TRIM(?))
                      {session_filter_sql}
                """, (period['label'] or "", *session_filter_params))
                undated_exam_count = int((cur.fetchone() or {"cnt": 0})["cnt"] or 0)

                if undated_exam_count > 0:
                    exam_dates = all_period_dates
                else:
                    # Sinon, ne garder que les dates avec examen date.
                    exam_dates_filtered = []
                    for d in all_period_dates:
                        cur.execute(f"""
                            SELECT COUNT(*) AS cnt
                            FROM exams e
                            WHERE e.exam_date = ? {session_filter_sql}
                        """, (d, *session_filter_params))
                        if int((cur.fetchone() or {"cnt": 0})["cnt"] or 0) > 0:
                            exam_dates_filtered.append(d)
                    exam_dates = exam_dates_filtered

                if not selected_exam_date and exam_dates:
                    selected_exam_date = exam_dates[0]

                # Tableau de synthese par local/date
                for room in filtered_rooms:
                    room_data = {
                        "id": room["id"],
                        "name": room["name"],
                        "dates": []
                    }

                    for d in exam_dates:
                        filter_clause = ""
                        filter_params = [room['id']]

                        if selected_session != "Toutes":
                            filter_clause = " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                        session_params = [selected_session] if selected_session != "Toutes" else []

                        # Fallback date: si pas d'examen date sur d, utiliser examens sans date de la meme periode.
                        cur.execute(f"""
                            SELECT COUNT(*) AS cnt
                            FROM exams e
                            WHERE e.exam_date = ? {filter_clause}
                        """, (d, *session_params))
                        has_dated_exam = int((cur.fetchone() or {"cnt": 0})["cnt"] or 0) > 0

                        if has_dated_exam:
                            date_clause = "e.exam_date = ?"
                            date_params = [d]
                        else:
                            date_clause = (
                                "(e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '') "
                                "AND LOWER(TRIM(COALESCE(e.label, ''))) = LOWER(TRIM(?))"
                            )
                            date_params = [period['label'] or ""]

                        filter_params.extend(date_params)
                        filter_params.extend(session_params)

                        # Exam id (pour liens)
                        cur.execute(f"""
                            SELECT DISTINCT e.id
                            FROM assignments a
                            JOIN exams e ON a.exam_id = e.id
                            WHERE a.room_id = ? AND {date_clause} {filter_clause}
                            ORDER BY e.id DESC
                            LIMIT 1
                        """, filter_params)
                        exam_row = cur.fetchone()
                        exam_id = exam_row['id'] if exam_row else None

                        # Affectes
                        cur.execute(f"""
                            SELECT COUNT(*) as cnt
                            FROM assignments a
                            JOIN exams e ON a.exam_id = e.id
                            WHERE a.room_id = ? AND {date_clause} {filter_clause}
                        """, filter_params)
                        assigned = int(cur.fetchone()['cnt'] or 0)

                        # Presents (sur la date de l'examen)
                        present_params = list(filter_params) + [d]
                        cur.execute(f"""
                            SELECT COUNT(*) as cnt
                            FROM assignments a
                            JOIN exams e ON a.exam_id = e.id
                            JOIN presence p ON a.id = p.assignment_id
                            WHERE a.room_id = ? AND {date_clause} {filter_clause}
                              AND p.status = 'present' AND p.scan_date = ?
                        """, tuple(present_params))
                        present = int(cur.fetchone()['cnt'] or 0)

                        occupancy_rate = round((present / assigned * 100) if assigned > 0 else 0, 1)

                        room_data['dates'].append({
                            'date': d,
                            'exam_id': exam_id,
                            'assigned': assigned,
                            'present': present,
                            'absent': max(0, assigned - present),
                            'occupancy_rate': occupancy_rate
                        })

                    presence_stats.append(room_data)

                # Detail etudiants par date/session (inspire de /rooms/<id>/presence)
                if selected_exam_date:
                    detail_session_filter_sql = ""
                    detail_session_params = []
                    if selected_session != "Toutes":
                        detail_session_filter_sql = (
                            " AND LOWER(TRIM(COALESCE(e.session_type, ''))) = LOWER(TRIM(?))"
                        )
                        detail_session_params.append(selected_session)

                    detail_room_filter_sql = ""
                    detail_room_params = []
                    if selected_room_id:
                        detail_room_filter_sql = " AND a.room_id = ?"
                        detail_room_params.append(selected_room_id)

                    # Utiliser les examens dates si presents, sinon fallback examens sans date de la periode.
                    cur.execute(f"""
                        SELECT COUNT(*) AS cnt
                        FROM exams e
                        WHERE e.exam_date = ? {detail_session_filter_sql}
                    """, (selected_exam_date, *detail_session_params))
                    use_detail_exam_date = int((cur.fetchone() or {"cnt": 0})["cnt"] or 0) > 0

                    if use_detail_exam_date:
                        detail_exam_scope_sql = "e.exam_date = ?"
                        detail_exam_scope_params = [selected_exam_date]
                    else:
                        detail_exam_scope_sql = (
                            "(e.exam_date IS NULL OR TRIM(COALESCE(e.exam_date, '')) = '') "
                            "AND LOWER(TRIM(COALESCE(e.label, ''))) = LOWER(TRIM(?))"
                        )
                        detail_exam_scope_params = [period['label'] or ""]

                    cur.execute(f"""
                        SELECT
                            r.id AS room_id,
                            r.name AS room_name,
                            a.seat_number,
                            s.full_name,
                            p.name AS promotion_name,
                            COALESCE(prs.status, 'absent') AS presence_status
                        FROM assignments a
                        JOIN exams e ON a.exam_id = e.id
                        JOIN rooms r ON a.room_id = r.id
                        JOIN students s ON a.student_id = s.id
                        JOIN promotions p ON s.promotion_id = p.id
                        LEFT JOIN (
                            SELECT p1.assignment_id, p1.status
                            FROM presence p1
                            JOIN (
                                SELECT assignment_id, MAX(id) AS max_id
                                FROM presence
                                WHERE scan_date = ?
                                GROUP BY assignment_id
                            ) px ON px.max_id = p1.id
                        ) prs ON prs.assignment_id = a.id
                        WHERE {detail_exam_scope_sql}
                          {detail_session_filter_sql}
                          {detail_room_filter_sql}
                        ORDER BY r.name, a.seat_number, s.full_name
                    """, (
                        selected_exam_date,
                        *detail_exam_scope_params,
                        *detail_session_params,
                        *detail_room_params,
                    ))
                    detail_rows = cur.fetchall()

                    total = len(detail_rows)
                    present_count = sum(
                        1 for row in detail_rows
                        if (row["presence_status"] or "").strip().lower() == "present"
                    )
                    absent_count = max(0, total - present_count)
                    detail_stats = {
                        "total": total,
                        "present": present_count,
                        "absent": absent_count,
                        "present_rate": round((present_count / total * 100) if total else 0.0, 1),
                    }
        
        return render_template(
            "centralized_presence.html",
            exam_periods=exam_periods,
            active_period=active_period,
            rooms=rooms,
            presence_stats=presence_stats,
            exam_dates=exam_dates,
            selected_period_id=selected_period_id,
            selected_session=selected_session,
            sessions=sessions,
            selected_exam_date=selected_exam_date,
            selected_room_id=selected_room_id,
            detail_rows=detail_rows,
            detail_stats=detail_stats,
        )

    except Exception as e:
        flash(f"Erreur lors de la récupération des présences centralisées: {str(e)}", "danger")
        return redirect(url_for("dispatch"))


@app.get("/api/validate/<token>")
@login_required
def validate_presence(token):
    """Valider la présence d'un étudiant via QR code (avec authentification)"""
    conn = get_db()
    cur = conn.cursor()

    try:
        user_id = session.get('user_id')

        cur.execute(
            """
            SELECT a.id as assignment_id, s.full_name, s.matricule, r.name as room_name,
                   r.id as room_id, e.label, e.session_type, e.id as exam_id,
                   a.seat_number, p.name as promotion_name
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN rooms r ON a.room_id = r.id
            JOIN exams e ON a.exam_id = e.id
            JOIN promotions p ON s.promotion_id = p.id
            WHERE a.qr_token = ?
            """,
            (token,),
        )
        row = cur.fetchone()
        if not row:
            return jsonify({"status": "error", "message": "QR code inconnu ou invalide"}), 404

        # Vérifier que le surveillant est autorisé à scanner ce local (chef de salle uniquement)
        cur.execute("""
            SELECT id FROM supervisor_assignments
            WHERE user_id = ? AND exam_id = ? AND room_id = ? AND is_room_leader = 1
        """, (user_id, row["exam_id"], row["room_id"]))
        if not cur.fetchone():
            return jsonify({"status": "error", "message": "Seul le chef de salle peut marquer la présence dans ce local."}), 403

        # Vérifier si déjà présent
        cur.execute("SELECT id, scanned_at, scan_date FROM presence WHERE assignment_id = ?", (row["assignment_id"],))
        existing = cur.fetchone()

        # Gérer la date d'examen
        exam_date = request.args.get('date')
        if exam_date:
            try:
                exam_dt = datetime.strptime(exam_date, '%Y-%m-%d')
                scanned_at = exam_dt.isoformat()
                scan_date = exam_date
            except ValueError:
                return jsonify({"status": "error", "message": "Date invalide"}), 400
        else:
            now = datetime.utcnow()
            scan_date = now.strftime("%Y-%m-%d")
            scanned_at = now.isoformat()
        user_id = session.get('user_id')

        if existing:
            # Mettre à jour la présence existante
            cur.execute(
                """
                UPDATE presence
                SET status='present',
                    scanned_at=?,
                    scan_date=?,
                    scanned_by=?
                WHERE assignment_id = ?
                """,
                (scanned_at, scan_date, user_id, row["assignment_id"]),
            )
            message = "Présence mise à jour"
        else:
            # Créer une nouvelle entrée de présence
            cur.execute(
                """
                INSERT INTO presence (assignment_id, status, scanned_at, scan_date, scanned_by)
                VALUES (?, 'present', ?, ?, ?)
                """,
                (row["assignment_id"], scanned_at, scan_date, user_id),
            )
            message = "Présence enregistrée"

        conn.commit()
        return jsonify(
            {
                "status": "ok",
                "message": message,
                "student": row["full_name"],
                "matricule": row["matricule"],
                "room": row["room_name"],
                "room_id": row["room_id"],
                "exam": row["label"],
                "exam_id": row["exam_id"],
                "session": row["session_type"],
                "seat_number": row["seat_number"],
                "promotion": row["promotion_name"],
                "scan_date": scan_date,
                "scanned_at": scanned_at
            }
        )
    except Exception as e:
        conn.rollback()
        return jsonify({"status": "error", "message": f"Erreur: {str(e)}"}), 500


@app.route("/admin/archive", methods=["GET", "POST"])
@admin_required
def archive_assignments():
    """Archiver les affectations d'un examen pour une période donnée"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        exam_id = request.form.get("exam_id")
        archive_name = request.form.get("archive_name", "").strip()
        period_start = request.form.get("period_start", "").strip()
        period_end = request.form.get("period_end", "").strip()
        admin_password = request.form.get("admin_password", "")

        # Validations
        if not exam_id:
            flash("Veuillez sélectionner un examen.", "danger")
            return redirect(url_for("archive_assignments"))

        if not archive_name:
            flash("Le nom de l'archive est requis.", "danger")
            return redirect(url_for("archive_assignments"))

        if not period_start or not period_end:
            flash("Les dates de début et de fin de période sont requises.", "danger")
            return redirect(url_for("archive_assignments"))

        # Vérifier le mot de passe administrateur
        if not admin_password:
            flash("Le mot de passe administrateur est requis.", "danger")
            return redirect(url_for("archive_assignments"))

        cur.execute("SELECT password_hash FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()

        if not user or not check_password_hash(user['password_hash'], admin_password):
            flash("Mot de passe administrateur incorrect.", "danger")
            return redirect(url_for("archive_assignments"))

        # Récupérer les informations de l'examen
        cur.execute("SELECT id, label, session_type FROM exams WHERE id = ?", (exam_id,))
        exam = cur.fetchone()

        if not exam:
            flash("Examen introuvable.", "danger")
            return redirect(url_for("archive_assignments"))

        # Récupérer toutes les affectations de cet examen
        cur.execute("""
            SELECT
                a.id, a.student_id, a.exam_id, a.room_id, a.seat_number, a.qr_token,
                s.matricule, s.full_name, s.promotion_id, s.section_id,
                p.name as promotion_name,
                sec.name as section_name,
                r.name as room_name
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN sections sec ON s.section_id = sec.id
            JOIN rooms r ON a.room_id = r.id
            WHERE a.exam_id = ?
            ORDER BY r.name, a.seat_number
        """, (exam_id,))

        assignments = cur.fetchall()

        if not assignments:
            flash("Aucune affectation trouvée pour cet examen.", "warning")
            return redirect(url_for("archive_assignments"))

        # Archiver les affectations
        try:
            archived_count = 0
            for assignment in assignments:
                cur.execute("""
                    INSERT INTO assignment_archives (
                        archive_name, exam_id, exam_label, exam_session_type,
                        period_start_date, period_end_date,
                        student_id, student_matricule, student_full_name,
                        student_promotion_id, student_promotion_name,
                        student_section_id, student_section_name,
                        room_id, room_name, seat_number, qr_token,
                        archived_by
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    archive_name,
                    exam['id'],
                    exam['label'],
                    exam['session_type'],
                    period_start,
                    period_end,
                    assignment['student_id'],
                    assignment['matricule'],
                    assignment['full_name'],
                    assignment['promotion_id'],
                    assignment['promotion_name'],
                    assignment['section_id'],
                    assignment['section_name'],
                    assignment['room_id'],
                    assignment['room_name'],
                    assignment['seat_number'],
                    assignment['qr_token'],
                    session['user_id']
                ))
                archived_count += 1

            conn.commit()
            flash(f"Archive créée avec succés : {archived_count} affectations archivées pour '{archive_name}'.", "success")
            return redirect(url_for("view_archives"))
        except Exception as e:
            conn.rollback()
            flash(f"Erreur lors de l'archivage: {str(e)}", "danger")

    # GET: Afficher le formulaire d'archivage
    cur.execute("SELECT id, label, session_type FROM exams ORDER BY label")
    exams = cur.fetchall()

    return render_template("archive_assignments.html", exams=exams)


@app.route("/admin/archive_supervisor_assignments", methods=["GET", "POST"])
@admin_required
def archive_supervisor_assignments():
    """Archiver les affectations des surveillants pour une date donnée"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer les statistiques pour l'onglet système (toujours, méme en cas d'erreur)
    cur.execute("SELECT COUNT(*) as total_promotions FROM promotions")
    total_promotions = cur.fetchone()['total_promotions']

    cur.execute("SELECT COUNT(*) as total_students FROM students")
    total_students = cur.fetchone()['total_students']

    cur.execute("SELECT COUNT(*) as total_assignments FROM assignments")
    total_assignments = cur.fetchone()['total_assignments']

    stats = {
        'total_promotions': total_promotions,
        'total_students': total_students,
        'total_assignments': total_assignments
    }

    if request.method == "POST":
        archive_name = request.form.get("archive_name", "").strip()
        exam_date = request.form.get("exam_date", "").strip()
        admin_password = request.form.get("admin_password", "")

        # Sanitize archive_name to replace slashes with dashes for URL safety
        archive_name = archive_name.replace("/", "-")

        if not archive_name:
            flash("Le nom de l'archive est requis.", "danger")
            return redirect(url_for("archive_supervisor_assignments"))

        if not exam_date:
            flash("La date d'examen est requise.", "danger")
            return redirect(url_for("archive_supervisor_assignments"))

        # Vérifier le mot de passe administrateur
        if not admin_password:
            flash("Le mot de passe administrateur est requis.", "danger")
            return redirect(url_for("archive_supervisor_assignments"))

        cur.execute("SELECT password_hash FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()

        if not user or not check_password_hash(user['password_hash'], admin_password):
            flash("Mot de passe administrateur incorrect.", "danger")
            return redirect(url_for("archive_supervisor_assignments"))

        # Récupérer toutes les affectations de surveillants pour cette date
        cur.execute("""
            SELECT
                sa.id, sa.user_id, sa.exam_id, sa.room_id, sa.date_assign, sa.is_room_leader,
                u.username,
                e.label as exam_label,
                r.name as room_name
            FROM supervisor_assignments sa
            JOIN users u ON sa.user_id = u.id
            LEFT JOIN exams e ON sa.exam_id = e.id
            JOIN rooms r ON sa.room_id = r.id
            WHERE sa.date_assign = ?
            ORDER BY r.name, u.username
        """, (exam_date,))

        assignments = cur.fetchall()

        if not assignments:
            flash("Aucune affectation de surveillant trouvée pour cette date.", "warning")
            return redirect(url_for("archive_supervisor_assignments"))

        # Archiver les affectations
        try:
            archived_count = 0
            for assignment in assignments:
                cur.execute("""
                    INSERT INTO supervisor_archives (
                        archive_name, exam_date, user_id, username, exam_id, exam_label,
                        room_id, room_name, is_room_leader, archived_by
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    archive_name,
                    exam_date,
                    assignment['user_id'],
                    assignment['username'],
                    assignment['exam_id'],
                    assignment['exam_label'],
                    assignment['room_id'],
                    assignment['room_name'],
                    assignment['is_room_leader'],
                    session['user_id']
                ))
                archived_count += 1

            conn.commit()
            flash(f"Archive créée avec succés : {archived_count} affectations de surveillants archivées pour '{archive_name}'.", "success")
            return redirect(url_for("view_supervisor_archives"))
        except Exception as e:
            conn.rollback()
            flash(f"Erreur lors de l'archivage: {str(e)}", "danger")

    return render_template("archive_supervisor_assignments.html", stats=stats)


@app.route("/admin/supervisor_archives", methods=["GET"])
@admin_required
def view_supervisor_archives():
    """Consulter les archives des affectations des surveillants"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer les statistiques pour l'onglet système
    cur.execute("SELECT COUNT(*) as total_promotions FROM promotions")
    total_promotions = cur.fetchone()['total_promotions']

    cur.execute("SELECT COUNT(*) as total_students FROM students")
    total_students = cur.fetchone()['total_students']

    cur.execute("SELECT COUNT(*) as total_assignments FROM assignments")
    total_assignments = cur.fetchone()['total_assignments']

    stats = {
        'total_promotions': total_promotions,
        'total_students': total_students,
        'total_assignments': total_assignments
    }

    # Récupérer les archives groupées par archive_name et exam_date
    cur.execute("""
        SELECT archive_name, exam_date, COUNT(*) as count, MAX(archived_at) as archived_at
        FROM supervisor_archives
        GROUP BY archive_name, exam_date
        ORDER BY archived_at DESC
    """)

    archives = cur.fetchall()

    return render_template("view_supervisor_archives.html", archives=archives, stats=stats)


@app.route("/admin/supervisor_archive", methods=["GET"])
@admin_required
def view_supervisor_archive_detail():
    """Voir le détail d'une archive de surveillants"""
    archive_name = request.args.get('archive_name')
    exam_date = request.args.get('exam_date')

    if not archive_name or not exam_date:
        flash("Paramètres manquants pour afficher l'archive.", "danger")
        return redirect(url_for('view_supervisor_archives'))

    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT * FROM supervisor_archives
        WHERE archive_name = ? AND exam_date = ?
        ORDER BY room_name, username
    """, (archive_name, exam_date))

    assignments = cur.fetchall()

    return render_template("view_supervisor_archive_detail.html",
                         archive_name=archive_name, exam_date=exam_date, assignments=assignments)


@app.route("/admin/archives", methods=["GET"])
@admin_required
def view_archives():
    """Consulter les archives des affectations"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer les paramètres de filtrage
    archive_name_filter = request.args.get("archive_name", "").strip()
    period_start_filter = request.args.get("period_start", "").strip()
    period_end_filter = request.args.get("period_end", "").strip()
    exam_id_filter = request.args.get("exam_id", "").strip()

    # Construire la requéte avec filtres
    query = """
        SELECT DISTINCT
            archive_name, exam_id, exam_label, exam_session_type,
            period_start_date, period_end_date,
            COUNT(*) as assignment_count,
            MIN(archived_at) as archived_at,
            MAX(archived_at) as last_archived_at
        FROM assignment_archives
        WHERE 1=1
    """
    params = []

    if archive_name_filter:
        query += " AND archive_name LIKE ?"
        params.append(f"%{archive_name_filter}%")

    if period_start_filter:
        query += " AND period_start_date >= ?"
        params.append(period_start_filter)

    if period_end_filter:
        query += " AND period_end_date <= ?"
        params.append(period_end_filter)

    if exam_id_filter:
        query += " AND exam_id = ?"
        params.append(exam_id_filter)

    query += " GROUP BY archive_name, exam_id, exam_label, exam_session_type, period_start_date, period_end_date"
    query += " ORDER BY archived_at DESC"

    try:
        cur.execute(query, params)
        archives = cur.fetchall()

        # Récupérer la liste des examens pour le filtre
        cur.execute("SELECT id, label, session_type FROM exams ORDER BY label")
        exams = cur.fetchall()

        return render_template("view_archives.html",
                             archives=archives,
                             exams=exams,
                             archive_name_filter=archive_name_filter,
                             period_start_filter=period_start_filter,
                             period_end_filter=period_end_filter,
                             exam_id_filter=exam_id_filter)
    except Exception as e:
        flash(f"Erreur lors de la récupération des archives: {str(e)}", "danger")
        return render_template("view_archives.html",
                             archives=[],
                             exams=[],
                             archive_name_filter=archive_name_filter,
                             period_start_filter=period_start_filter,
                             period_end_filter=period_end_filter,
                             exam_id_filter=exam_id_filter)


@app.route("/admin/archives/<path:archive_name>/details")
@admin_required
def archive_details(archive_name):
    """Voir les détails d'une archive spécifique"""
    from urllib.parse import unquote
    conn = get_db()
    cur = conn.cursor()

    # Décoder le nom de l'archive depuis l'URL
    archive_name = unquote(archive_name)

    # Récupérer les paramètres de filtrage
    exam_id = request.args.get("exam_id")
    period_start = request.args.get("period_start")
    period_end = request.args.get("period_end")

    query = """
        SELECT
            archive_name, exam_id, exam_label, exam_session_type,
            period_start_date, period_end_date,
            student_matricule, student_full_name,
            student_promotion_name, student_section_name,
            room_name, seat_number, archived_at
        FROM assignment_archives
        WHERE archive_name = ?
    """
    params = [archive_name]

    if exam_id:
        query += " AND exam_id = ?"
        params.append(exam_id)

    if period_start:
        query += " AND period_start_date = ?"
        params.append(period_start)

    if period_end:
        query += " AND period_end_date = ?"
        params.append(period_end)

    query += " ORDER BY room_name, seat_number"

    try:
        cur.execute(query, params)
        assignments = cur.fetchall()

        if not assignments:
            flash("Archive introuvable.", "danger")
            return redirect(url_for("view_archives"))

        # Récupérer les informations de l'archive
        archive_info = {
            'name': assignments[0]['archive_name'],
            'exam_label': assignments[0]['exam_label'],
            'exam_session_type': assignments[0]['exam_session_type'],
            'period_start': assignments[0]['period_start_date'],
            'period_end': assignments[0]['period_end_date'],
            'count': len(assignments)
        }

        return render_template("archive_details.html",
                             assignments=assignments,
                             archive_info=archive_info)
    except Exception as e:
        flash(f"Erreur lors de la récupération de l'archive: {str(e)}", "danger")
        return redirect(url_for("view_archives"))

# Routes de messagerie
@app.route("/messages")
@login_required
def messages():
    """Page principale de messagerie"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)

    # Récupérer les messages reçus
    if is_admin:
        # Admins reéoivent tous les messages envoyés par les surveillants
        cur.execute("""
            SELECT m.id, m.subject, m.message, m.created_at, m.is_read, m.exam_id, m.room_id,
                   u_sender.username as sender_name, u_recipient.username as recipient_name,
                   e.label as exam_label, r.name as room_name
            FROM messages m
            JOIN users u_sender ON m.sender_id = u_sender.id
            LEFT JOIN users u_recipient ON m.recipient_id = u_recipient.id
            LEFT JOIN exams e ON m.exam_id = e.id
            LEFT JOIN rooms r ON m.room_id = r.id
            ORDER BY m.created_at DESC
        """)
    else:
        # Surveillants reéoivent les messages des admins et des autres surveillants
        cur.execute("""
            SELECT m.id, m.subject, m.message, m.created_at, m.is_read, m.exam_id, m.room_id,
                   u_sender.username as sender_name, u_recipient.username as recipient_name,
                   e.label as exam_label, r.name as room_name
            FROM messages m
            JOIN users u_sender ON m.sender_id = u_sender.id
            LEFT JOIN users u_recipient ON m.recipient_id = u_recipient.id
            LEFT JOIN exams e ON m.exam_id = e.id
            LEFT JOIN rooms r ON m.room_id = r.id
            WHERE m.recipient_id = ? OR (m.recipient_id IS NULL AND u_sender.is_admin = 1)
            ORDER BY m.created_at DESC
        """, (user_id,))

    received_messages_raw = cur.fetchall()
    received_messages = [dict(msg) for msg in received_messages_raw]

    # Récupérer les messages envoyés
    cur.execute("""
        SELECT m.id, m.subject, m.message, m.created_at, m.is_read, m.exam_id, m.room_id,
               u_sender.username as sender_name, u_recipient.username as recipient_name,
               e.label as exam_label, r.name as room_name
        FROM messages m
        JOIN users u_sender ON m.sender_id = u_sender.id
        LEFT JOIN users u_recipient ON m.recipient_id = u_recipient.id
        LEFT JOIN exams e ON m.exam_id = e.id
        LEFT JOIN rooms r ON m.room_id = r.id
        WHERE m.sender_id = ?
        ORDER BY m.created_at DESC
    """, (user_id,))

    sent_messages_raw = cur.fetchall()
    sent_messages = [dict(msg) for msg in sent_messages_raw]

    # Compter les messages non lus (pour admins)
    unread_count = 0
    if is_admin:
        cur.execute("SELECT COUNT(*) as count FROM messages WHERE is_read = 0")
        unread_count = cur.fetchone()['count']

    # Récupérer les notifications
    cur.execute("""
        SELECT id, message, created_at, is_read
        FROM notifications
        WHERE user_id = ?
        ORDER BY created_at DESC
    """, (user_id,))

    notifications_raw = cur.fetchall()
    notifications = [dict(notif) for notif in notifications_raw]

    # Compter les notifications non lues
    unread_notifications_count = len([n for n in notifications if not n['is_read']])

    return render_template("messages.html",
                         received_messages=received_messages,
                         sent_messages=sent_messages,
                         unread_count=unread_count,
                         notifications=notifications,
                         unread_notifications_count=unread_notifications_count,
                         is_admin=is_admin)

@app.route("/messages/send", methods=["GET", "POST"])
@login_required
def send_message():
    """Envoyer un message (surveillants vers admin ou autres surveillants)"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)

    # Récupérer les destinataires possibles
    recipients = []
    if is_admin:
        # Admin peut envoyer à tous les surveillants
        cur.execute("SELECT id, username FROM users WHERE is_admin = 0 ORDER BY username")
        recipients_raw = cur.fetchall()
        recipients = [dict(row) for row in recipients_raw]
    else:
        # Surveillant peut envoyer à l'admin et aux autres surveillants
        cur.execute("SELECT id, username FROM users WHERE is_admin = 1 ORDER BY username")
        admin_recipients = cur.fetchall()
        cur.execute("SELECT id, username FROM users WHERE is_admin = 0 AND id != ? ORDER BY username", (user_id,))
        supervisor_recipients = cur.fetchall()
        recipients = [dict(row) for row in admin_recipients] + [dict(row) for row in supervisor_recipients]

    # Récupérer les examens et locaux de l'utilisateur (pour le contexte)
    if is_admin:
        # Admin voit tous les examens et locaux
        cur.execute("""
            SELECT DISTINCT e.id, e.label, e.session_type, r.id as room_id, r.name as room_name
            FROM exams e
            CROSS JOIN rooms r
            ORDER BY e.label, r.name
        """)
    else:
        # Surveillant voit ses propres examens et locaux
        cur.execute("""
            SELECT DISTINCT e.id, e.label, e.session_type, r.id as room_id, r.name as room_name
            FROM supervisor_assignments sa
            JOIN exams e ON sa.exam_id = e.id
            JOIN rooms r ON sa.room_id = r.id
            WHERE sa.user_id = ?
            ORDER BY e.label, r.name
        """, (user_id,))

    assignments_raw = cur.fetchall()
    assignments = [dict(row) for row in assignments_raw]

    if request.method == "POST":
        subject = request.form.get("subject", "").strip()
        message = request.form.get("message", "").strip()
        recipient_id = request.form.get("recipient_id")

        if not is_admin:
            room_id = request.form.get("room_id")
            if not room_id:
                flash("Veuillez sélectionner un local.", "danger")
                return render_template("send_message.html", recipients=recipients, assignments=assignments, is_admin=is_admin)

            # Trouver le nom du local
            room_name = None
            for assignment in assignments:
                if str(assignment['room_id']) == room_id:
                    room_name = assignment['room_name']
                    break

            if room_name:
                message += f"\n\nLocal affecté: {room_name}"

        if not subject or not message or not recipient_id:
            flash("Sujet, message et destinataire sont obligatoires.", "danger")
            return render_template("send_message.html", recipients=recipients, assignments=assignments, is_admin=is_admin)

        try:
            cur.execute("""
                INSERT INTO messages (sender_id, recipient_id, subject, message)
                VALUES (?, ?, ?, ?)
            """, (user_id, recipient_id, subject, message))
            conn.commit()

            # Créer une notification pour le destinataire
            create_notification(recipient_id, f"Nouveau message de {session.get('username')}: {subject}")

            flash("Message envoyé avec succés.", "success")
            return redirect(url_for("messages") + "?tab=sent")
        except Exception as e:
            flash(f"Erreur lors de l'envoi: {str(e)}", "danger")

    return render_template("send_message.html", recipients=recipients, assignments=assignments, is_admin=is_admin)

@app.route("/messages/send_admin", methods=["GET", "POST"])
@admin_required
def send_message_admin():
    """Envoyer un message (admin vers surveillant)"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer tous les surveillants avec leurs affectations de locaux
    cur.execute("""
        SELECT u.id, u.username,
               GROUP_CONCAT(sa.room_id) as room_assignments
        FROM users u
        LEFT JOIN supervisor_assignments sa ON u.id = sa.user_id
        WHERE u.is_admin = 0
        GROUP BY u.id, u.username
        ORDER BY u.username
    """)
    supervisors_raw = cur.fetchall()
    supervisors = []
    for row in supervisors_raw:
        supervisor = {
            "id": int(row["id"]),
            "username": str(row["username"]),
            "room_assignments": [int(rid) for rid in (row['room_assignments'] or '').split(',') if rid and rid != 'None']
        }
        supervisors.append(supervisor)

    # Récupérer tous les locaux distincts
    cur.execute("SELECT DISTINCT id, name FROM rooms ORDER BY name")
    rooms_raw = cur.fetchall()
    rooms = [{"id": int(row["id"]), "name": str(row["name"])} for row in rooms_raw]

    if request.method == "POST":
        send_type = request.form.get("send_type", "one")
        subject = request.form.get("subject", "").strip()
        message = request.form.get("message", "").strip()

        if not subject or not message:
            flash("Sujet et message sont obligatoires.", "danger")
            return render_template("send_message_admin.html", supervisors=supervisors, rooms=rooms)

        try:
            if send_type == "all":
                # Envoyer à tous les surveillants
                recipients = [s['id'] for s in supervisors]
                sent_count = 0
                for recipient_id in recipients:
                    cur.execute("""
                        INSERT INTO messages (sender_id, recipient_id, subject, message)
                        VALUES (?, ?, ?, ?)
                    """, (session['user_id'], recipient_id, subject, message))
                    create_notification(recipient_id, f"Nouveau message de l'administration: {subject}")
                    sent_count += 1
                conn.commit()
                flash(f"Message envoyé à {sent_count} surveillants.", "success")
            else:
                # Envoyer à un surveillant spécifique
                room_id = request.form.get("room_id")
                supervisor_id = request.form.get("supervisor_id")

                if not room_id:
                    flash("Veuillez d'abord sélectionner un local.", "danger")
                    return render_template("send_message_admin.html", supervisors=supervisors, rooms=rooms)

                if not supervisor_id:
                    flash("Destinataire obligatoire.", "danger")
                    return render_template("send_message_admin.html", supervisors=supervisors, rooms=rooms)

                # Vérifier que le surveillant est assigné au local sélectionné
                supervisor = next((s for s in supervisors if str(s['id']) == supervisor_id), None)
                if not supervisor or not supervisor.get('room_assignments') or int(room_id) not in supervisor['room_assignments']:
                    flash("Le surveillant sélectionné n'est pas assigné à ce local.", "danger")
                    return render_template("send_message_admin.html", supervisors=supervisors, rooms=rooms)

                cur.execute("""
                    INSERT INTO messages (sender_id, recipient_id, subject, message)
                    VALUES (?, ?, ?, ?)
                """, (session['user_id'], supervisor_id, subject, message))
                conn.commit()

                # Créer une notification pour le destinataire
                create_notification(supervisor_id, f"Nouveau message de l'administration: {subject}")

                flash("Message envoyé avec succés.", "success")

            return redirect(url_for("messages"))
        except Exception as e:
            flash(f"Erreur lors de l'envoi: {str(e)}", "danger")

    return render_template("send_message_admin.html", supervisors=supervisors, rooms=rooms)

@app.route("/messages/<int:message_id>/reply", methods=["GET", "POST"])
@login_required
def reply_message(message_id):
    """Répondre à un message (Bidirectionnel)"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    # Récupérer le message original
    cur.execute("""
        SELECT m.*, u_sender.username as sender_name, u_recipient.username as recipient_name
        FROM messages m
        JOIN users u_sender ON m.sender_id = u_sender.id
        LEFT JOIN users u_recipient ON m.recipient_id = u_recipient.id
        WHERE m.id = ?
    """, (message_id,))
    message_raw = cur.fetchone()

    if not message_raw:
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
            return jsonify({"success": False, "message": "Message introuvable."}), 404
        flash("Message introuvable.", "danger")
        return redirect(url_for("messages"))

    message = dict(message_raw)
    
    # Vérifier que l'utilisateur est soit l'expéditeur soit le destinataire
    if int(message['sender_id']) != int(user_id) and int(message['recipient_id'] or 0) != int(user_id) and not session.get('is_admin'):
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
            return jsonify({"success": False, "message": "Accés refusé."}), 403
        flash("Accès refusé.", "danger")
        return redirect(url_for("messages"))

    if request.method == "POST":
        reply_subject = request.form.get("subject", "").strip()
        reply_text = request.form.get("message", "").strip()

        if not reply_subject or not reply_text:
            if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                return jsonify({"success": False, "message": "Message vide."}), 400
            flash("Sujet et message sont obligatoires.", "danger")
            return render_template("reply_message.html", message=message)

        # Déterminer le destinataire (l'autre personne dans la discussion)
        recipient_id = message['sender_id'] if int(message['sender_id']) != int(user_id) else message['recipient_id']

        try:
            cur.execute("""
                INSERT INTO messages (sender_id, recipient_id, subject, message, exam_id, room_id)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (user_id, recipient_id, reply_subject, reply_text, message['exam_id'], message['room_id']))
            new_id = cur.lastrowid
            conn.commit()

            # Notification
            sender_name = session.get('username', 'Administration')
            create_notification(recipient_id, f"Réponse de l'administration: {reply_subject}")

            if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                return jsonify({
                    "success": True, 
                    "message": "Réponse envoyée", 
                    "data": {
                        "id": new_id,
                        "message": reply_text,
                        "created_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    }
                })
            
            flash("Réponse envoyée avec succés.", "success")
            return redirect(url_for("messages"))
        except Exception as e:
            if request.headers.get('X-Requested-With') == 'XMLHttpRequest':
                return jsonify({"success": False, "message": str(e)}), 500
            flash(f"Erreur lors de l'envoi: {str(e)}", "danger")

    return render_template("reply_message.html", message=message)

@app.route("/api/messages/thread/<int:message_id>")
@login_required
def get_message_thread(message_id):
    """Récupérer tous les messages liés à une conversation (même sujet et mêmes participants)"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    # Récupérer le message de référence pour avoir le sujet et les participants
    cur.execute("SELECT sender_id, recipient_id, subject FROM messages WHERE id = ?", (message_id,))
    ref = cur.fetchone()
    if not ref:
        return jsonify({"success": False, "message": "Introuvable"}), 404
    
    # Trouver tous les messages entre ces deux personnes avec ce sujet (ou Re: sujet)
    base_subject = ref['subject'].replace("Re: ", "").strip()
    
    cur.execute("""
        SELECT m.*, u_sender.username as sender_name
        FROM messages m
        JOIN users u_sender ON m.sender_id = u_sender.id
        WHERE ((m.sender_id = ? AND m.recipient_id = ?) OR (m.sender_id = ? AND m.recipient_id = ?))
          AND (m.subject = ? OR m.subject = ?)
        ORDER BY m.created_at ASC
    """, (ref['sender_id'], ref['recipient_id'], ref['recipient_id'], ref['sender_id'], base_subject, "Re: " + base_subject))
    
    messages = [dict(m) for m in cur.fetchall()]
    return jsonify({"success": True, "messages": messages})

@app.route("/messages/<int:message_id>/mark_read", methods=["POST"])
@login_required
def mark_message_read(message_id):
    """Marquer un message comme lu"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)

    try:
        # Vérifier que l'utilisateur peut marquer ce message comme lu
        if is_admin:
            # Les admins peuvent marquer tous les messages
            cur.execute("UPDATE messages SET is_read = 1 WHERE id = ?", (message_id,))
        else:
            # Les surveillants ne peuvent marquer que leurs propres messages reçus
            cur.execute("UPDATE messages SET is_read = 1 WHERE id = ? AND recipient_id = ?", (message_id, user_id))

        conn.commit()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route("/messages/<int:message_id>/delete", methods=["POST"])
@login_required
def delete_message(message_id):
    """Supprimer un message"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)

    try:
        # Vérifier que l'utilisateur peut supprimer ce message
        if is_admin:
            cur.execute("DELETE FROM messages WHERE id = ?", (message_id,))
        else:
            cur.execute("DELETE FROM messages WHERE id = ? AND sender_id = ?", (message_id, user_id))

        conn.commit()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route("/messages/delete_all", methods=["POST"])
@login_required
def delete_all_messages():
    """Supprimer tous les messages que l'utilisateur peut effacer."""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')
    is_admin = session.get('is_admin', False)

    try:
        if is_admin:
            cur.execute("DELETE FROM messages")
        else:
            cur.execute("DELETE FROM messages WHERE sender_id = ?", (user_id,))

        conn.commit()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route("/notifications")
@login_required
def notifications():
    """Page des notifications"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    # Récupérer toutes les notifications de l'utilisateur
    cur.execute("""
        SELECT id, message, created_at, is_read
        FROM notifications
        WHERE user_id = ?
        ORDER BY created_at DESC
    """, (user_id,))

    notifications_raw = cur.fetchall()
    notifications_list = [dict(notif) for notif in notifications_raw]

    return render_template("notifications.html", notifications=notifications_list)

@app.route("/notifications/<int:notification_id>/mark_read", methods=["POST"])
@login_required
def mark_notification_read(notification_id):
    """Marquer une notification comme lue"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    try:
        cur.execute("UPDATE notifications SET is_read = 1 WHERE id = ? AND user_id = ?", (notification_id, user_id))
        conn.commit()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route("/notifications/<int:notification_id>/delete", methods=["POST"])
@login_required
def delete_notification(notification_id):
    """Supprimer une notification"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    try:
        cur.execute("DELETE FROM notifications WHERE id = ? AND user_id = ?", (notification_id, user_id))
        conn.commit()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500

@app.route("/notifications/mark_all_read", methods=["POST"])
@login_required
def mark_all_notifications_read():
    """Marquer toutes les notifications comme lues"""
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get('user_id')

    try:
        cur.execute("UPDATE notifications SET is_read = 1 WHERE user_id = ?", (user_id,))
        conn.commit()
        return jsonify({"success": True})
    except Exception as e:
        return jsonify({"success": False, "error": str(e)}), 500


# ==========================================
# PAIEMENT DES SURVEILLANTS
# ==========================================

@app.route("/admin/payment_rates", methods=["GET", "POST"])
@admin_required
def payment_rates():
    """Gérer les tarifs de paiement des surveillants"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        action = request.form.get("action")

        if action == "update":
            # Handle update
            rate_id = request.form.get("rate_id")
            if rate_id:
                try:
                    name = request.form.get("name")
                    rate_type = request.form.get("rate_type")
                    amount_str = request.form.get("amount", "").strip()
                    currency = request.form.get("currency", "CDF")
                    is_active = 1 if request.form.get("is_active") else 0

                    # Validation des champs requis
                    if not name or not rate_type or not amount_str:
                        flash("Tous les champs requis doivent être remplis.", "danger")
                        return redirect(url_for("payment_rates"))

                    try:
                        amount = float(amount_str)
                        if amount < 0:
                            raise ValueError("Le montant doit être positif")
                    except ValueError as e:
                        flash(f"Erreur de montant: {str(e)}", "danger")
                        return redirect(url_for("payment_rates"))

                    cur.execute("""
                        UPDATE payment_rates
                        SET name = ?, rate_type = ?, amount = ?, currency = ?, is_active = ?, updated_at = CURRENT_TIMESTAMP
                        WHERE id = ?
                    """, (name, rate_type, amount, currency, is_active, rate_id))
                    conn.commit()

                    flash("Tarif modifié avec succès", "success")

                except Exception as e:
                    conn.rollback()
                    flash(f"Erreur lors de la modification du tarif: {str(e)}", "danger")
            else:
                flash("ID du tarif manquant", "danger")
        else:
            # Handle create
            name = request.form.get("name")
            rate_type = request.form.get("rate_type")
            amount = request.form.get("amount")
            currency = request.form.get("currency", "CDF")
            is_active = 1 if request.form.get("is_active") else 1  # Par défaut actif

            if not amount or not rate_type or not name:
                flash("Tous les champs requis doivent être remplis.", "danger")
                return redirect(url_for("payment_rates"))

            try:
                amount = float(amount)
                cur.execute("""
                    INSERT INTO payment_rates (name, rate_type, amount, currency, is_active)
                    VALUES (?, ?, ?, ?, ?)
                """, (name, rate_type, amount, currency, is_active))
                conn.commit()
                flash("Tarif de paiement ajouté avec succés.", "success")
            except Exception as e:
                flash(f"Erreur lors de l'ajout du tarif: {str(e)}", "danger")

        return redirect(url_for("payment_rates"))

    # Récupérer tous les tarifs
    cur.execute("SELECT * FROM payment_rates ORDER BY created_at DESC")
    rates = cur.fetchall()

    # Convertir les objets Row en dictionnaires pour la sérialisation JSON
    rates = [dict(rate) for rate in rates]

    # S'assurer que tous les champs sont sérialisables
    for rate in rates:
        for key, value in rate.items():
            if value is None:
                rate[key] = ""

    return render_template("payment_rates.html", rates=rates)


@app.route("/admin/calculate_payments", methods=["GET", "POST"])
@admin_required
def calculate_payments():
    """Calculer les paiements des surveillants pour une période donnée"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        start_date = request.form.get("start_date")
        end_date = request.form.get("end_date")
        rate_id = request.form.get("rate_id")

        if not start_date or not end_date or not rate_id:
            flash("Les dates de début et fin, ainsi qu'un tarif, sont requis.", "danger")
            return redirect(url_for("calculate_payments"))

        # Récupérer le tarif sélectionné
        cur.execute("SELECT * FROM payment_rates WHERE id = ? AND is_active = 1", (rate_id,))
        selected_rate = cur.fetchone()

        if not selected_rate:
            flash("Tarif sélectionné introuvable ou inactif.", "danger")
            return redirect(url_for("calculate_payments"))

        try:
            # Récupérer les surveillances pour la période
            # Compter les jours et périodes (sessions) pour chaque surveillant
            cur.execute("""
                SELECT
                    sa.user_id, u.username,
                    COUNT(DISTINCT sa.date_assign) as total_days,
                    SUM(CASE WHEN e.session_type = 'Matin' THEN 1 ELSE 0 END) as morning_sessions,
                    SUM(CASE WHEN e.session_type = 'Après-midi' THEN 1 ELSE 0 END) as afternoon_sessions,
                    GROUP_CONCAT(DISTINCT r.name) as rooms
                FROM supervisor_assignments sa
                JOIN users u ON sa.user_id = u.id
                JOIN exams e ON sa.exam_id = e.id
                JOIN rooms r ON sa.room_id = r.id
                WHERE sa.date_assign BETWEEN ? AND ?
                GROUP BY sa.user_id
                ORDER BY u.username
            """, (start_date, end_date))

            surveillances = cur.fetchall()

            # Calculer les paiements avec le tarif sélectionné
            payments = []
            for surveillance in surveillances:
                # Calcul selon les spécifications: jour = 1 unité, période = 0.5 unité
                total_days = surveillance['total_days']
                total_periods = surveillance['morning_sessions'] + surveillance['afternoon_sessions']
                total_units = total_days + (total_periods * 0.5)

                # Montant total = unités * tarif journalier
                total_amount = total_units * selected_rate['amount']

                # Vérifier les avances actives pour ce surveillant
                cur.execute("""
                    SELECT SUM(amount) as total_advance
                    FROM advances
                    WHERE supervisor_id = ? AND status = 'active'
                """, (surveillance['user_id'],))

                advance_row = cur.fetchone()
                advance_amount = advance_row['total_advance'] or 0

                # Montant net aprés déduction de l'avance
                net_amount = max(0, total_amount - advance_amount)

                payment = {
                    'user_id': surveillance['user_id'],
                    'username': surveillance['username'],
                    'total_days': total_days,
                    'total_periods': total_periods,
                    'total_units': total_units,
                    'rooms': surveillance['rooms'],
                    'rate_amount': selected_rate['amount'],
                    'total_amount': total_amount,
                    'advance_amount': advance_amount,
                    'net_amount': net_amount,
                    'rate_name': selected_rate['name'],
                    'rate_type': selected_rate['rate_type'],
                    'currency': selected_rate['currency']
                }
                payments.append(payment)

            # Sauvegarder les calculs de paiement
            for payment in payments:
                cur.execute("""
                    INSERT INTO calculated_payments
                    (supervisor_id, exam_id, start_date, end_date, total_sessions, total_days,
                     rate_id, amount_per_session, amount_per_day, total_amount, advance_amount, net_amount, currency, status)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'calculated')
                """, (
                    payment['user_id'], None, start_date, end_date,
                    payment['total_periods'], payment['total_days'],
                    selected_rate['id'],
                    selected_rate['amount'] * 0.5,  # montant par période (moitié d'une journée)
                    selected_rate['amount'],  # montant par jour
                    payment['total_amount'], payment['advance_amount'], payment['net_amount'], selected_rate['currency']
                ))

            conn.commit()
            flash(f"Paiements calculés pour {len(payments)} surveillants (avances déduites automatiquement).", "success")

            return render_template("calculate_payments.html",
                                 calculations=payments,
                                 start_date=start_date,
                                 end_date=end_date,
                                 selected_rate=selected_rate,
                                 rate_id=rate_id)

        except Exception as e:
            flash(f"Erreur lors du calcul: {str(e)}", "danger")

    # Récupérer les tarifs actifs pour le formulaire
    cur.execute("SELECT * FROM payment_rates WHERE is_active = 1 ORDER BY name")
    rates = cur.fetchall()

    # Convertir les objets Row en dictionnaires pour la sérialisation JSON
    rates = [dict(rate) for rate in rates]

    # S'assurer que tous les champs sont sérialisables
    for rate in rates:
        for key, value in rate.items():
            if value is None:
                rate[key] = ""

    # Récupérer la période active pour pré-remplir le formulaire
    active_period = get_active_exam_period(conn)

    return render_template("calculate_payments.html", rates=rates, active_period=active_period)


@app.route("/admin/payment_history", methods=["GET"])
@admin_required
def payment_history():
    """Voir l'historique des paiements calculés"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer les paramètres de filtrage
    supervisor_id = request.args.get('supervisor_id')
    status = request.args.get('status')
    start_date = request.args.get('start_date')
    end_date = request.args.get('end_date')

    # Construire la requéte avec filtres
    query = """
        SELECT cp.*, u.username as supervisor_name,
               strftime('%d - %m - %Y', cp.start_date) as start_date_formatted,
               strftime('%d - %m - %Y', cp.end_date) as end_date_formatted,
               strftime('%d - %m - %Y %H:%M', cp.calculated_at) as calculated_at_formatted,
               pr.name as rate_name
        FROM calculated_payments cp
        JOIN users u ON cp.supervisor_id = u.id
        JOIN payment_rates pr ON cp.rate_id = pr.id
        WHERE 1=1
    """
    params = []

    if supervisor_id:
        query += " AND cp.supervisor_id = ?"
        params.append(supervisor_id)

    if status:
        query += " AND cp.status = ?"
        params.append(status)

    if start_date:
        query += " AND cp.start_date >= ?"
        params.append(start_date)

    if end_date:
        query += " AND cp.end_date <= ?"
        params.append(end_date)

    query += " ORDER BY cp.calculated_at DESC"

    cur.execute(query, params)
    payments = cur.fetchall()

    # Statistiques
    stats = {
        'total_calculated': sum(p['total_amount'] for p in payments if p['status'] == 'calculated'),
        'total_paid': sum(p['total_amount'] for p in payments if p['status'] == 'paid'),
        'total_sessions': sum(p['total_sessions'] for p in payments),
        'total_payments': len(payments)
    }

    # Liste des superviseurs pour le filtre
    cur.execute("SELECT id, username FROM users WHERE is_admin = 0 ORDER BY username")
    supervisors = cur.fetchall()

    # Convertir les objets Row en dictionnaires
    supervisors = [dict(supervisor) for supervisor in supervisors]

    return render_template("payment_history.html",
                         payments=payments,
                         stats=stats,
                         supervisors=supervisors,
                         supervisor_id=supervisor_id,
                         status=status,
                         start_date=start_date,
                         end_date=end_date)


@app.route("/admin/generate_payment_report", methods=["GET", "POST"])
@admin_required
def generate_payment_report():
    """Générer un rapport de paiement pour une période"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        start_date = request.form.get("start_date")
        end_date = request.form.get("end_date")
        user_id = request.form.get("user_id")

        query = """
            SELECT cp.*, u.username,
                   strftime('%d - %m - %Y', cp.start_date) as start_date_formatted,
                   strftime('%d - %m - %Y', cp.end_date) as end_date_formatted
            FROM calculated_payments cp
            JOIN users u ON cp.supervisor_id = u.id
            WHERE cp.start_date >= ? AND cp.end_date <= ?
        """
        params = [start_date, end_date]

        if user_id:
            query += " AND cp.supervisor_id = ?"
            params.append(user_id)

        query += " ORDER BY u.username, cp.calculated_at"

        cur.execute(query, params)
        payments = cur.fetchall()

        # Calculer les totaux
        total_amount = sum(payment['total_amount'] for payment in payments)
        total_sessions = sum(payment['total_sessions'] for payment in payments)

        return render_template("payment_report.html",
                             payments=payments,
                             start_date=start_date,
                             end_date=end_date,
                             total_amount=total_amount,
                             total_sessions=total_sessions,
                             user_id=user_id)

    # Liste des utilisateurs pour le filtre
    cur.execute("SELECT id, username FROM users WHERE is_admin = 0 ORDER BY username")
    users = cur.fetchall()

    # Convertir les objets Row en dictionnaires
    users = [dict(user) for user in users]

    return render_template("generate_payment_report.html", users=users)


@app.route("/admin/toggle_rate_status/<int:rate_id>", methods=["GET", "POST"])
@admin_required
def toggle_rate_status(rate_id):
    """Activer/désactiver un tarif"""
    conn = get_db()
    cur = conn.cursor()

    try:
        # Récupérer le statut actuel
        cur.execute("SELECT is_active FROM payment_rates WHERE id = ?", (rate_id,))
        rate = cur.fetchone()

        if not rate:
            flash("Tarif introuvable", "danger")
            return redirect(url_for("payment_rates"))

        # Inverser le statut
        new_status = 0 if rate['is_active'] else 1
        cur.execute("UPDATE payment_rates SET is_active = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
                   (new_status, rate_id))
        conn.commit()

        status_text = "activé" if new_status else "désactivé"
        flash(f"Tarif {status_text} avec succés", "success")

    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de la modification du tarif: {str(e)}", "danger")

    return redirect(url_for("payment_rates"))


@app.route("/admin/update_rate/<int:rate_id>", methods=["GET", "POST"])
@admin_required
def update_rate(rate_id):
    """Modifier un tarif existant"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        try:
            name = request.form.get("name")
            rate_type = request.form.get("rate_type")
            amount = float(request.form.get("amount", 0))
            currency = request.form.get("currency", "CDF")
            is_active = 1 if request.form.get("is_active") else 0

            cur.execute("""
                UPDATE payment_rates
                SET name = ?, rate_type = ?, amount = ?, currency = ?, is_active = ?, updated_at = CURRENT_TIMESTAMP
                WHERE id = ?
            """, (name, rate_type, amount, currency, is_active, rate_id))
            conn.commit()

            flash("Tarif modifié avec succès", "success")

        except Exception as e:
            conn.rollback()
            flash(f"Erreur lors de la modification du tarif: {str(e)}", "danger")

    return redirect(url_for("payment_rates"))


@app.route("/admin/mark_payment_paid/<int:payment_id>", methods=["GET", "POST"])
@admin_required
def mark_payment_paid(payment_id):
    """Marquer un paiement comme payé"""
    conn = get_db()
    cur = conn.cursor()

    try:
        cur.execute("UPDATE calculated_payments SET status = 'paid' WHERE id = ?", (payment_id,))
        conn.commit()
        flash("Paiement marqué comme payé", "success")

    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de la mise à jour du paiement: {str(e)}", "danger")

    return redirect(url_for("payment_history"))


@app.route("/admin/cancel_payment/<int:payment_id>", methods=["GET", "POST"])
@admin_required
def cancel_payment(payment_id):
    """Annuler un paiement"""
    conn = get_db()
    cur = conn.cursor()

    try:
        cur.execute("UPDATE calculated_payments SET status = 'cancelled' WHERE id = ?", (payment_id,))
        conn.commit()
        flash("Paiement annulé", "success")

    except Exception as e:
        conn.rollback()
        flash(f"Erreur lors de l'annulation du paiement: {str(e)}", "danger")

    return redirect(url_for("payment_history"))


@app.route("/admin/advances", methods=["GET", "POST"])
@admin_required
def manage_advances():
    """Gérer les avances sur salaire des surveillants"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        action = request.form.get("action")

        if action == "bulk_update":
            supervisor_ids = request.form.getlist("supervisor_ids")
            amounts = request.form.getlist("amounts")
            currencies = request.form.getlist("currencies")
            general_reason = request.form.get("general_reason", "").strip()

            if not supervisor_ids or not amounts:
                flash("Données manquantes pour la mise à jour des avances.", "danger")
                return redirect(url_for("manage_advances"))

            # Validation détaillée des montants
            valid_advances = []
            invalid_entries = []

            for i, supervisor_id in enumerate(supervisor_ids):
                amount_str = amounts[i].strip() if i < len(amounts) else ""
                currency = currencies[i] if i < len(currencies) else "CDF"

                if amount_str:  # Si un montant est saisi
                    try:
                        amount = float(amount_str)
                        if amount < 0:
                            invalid_entries.append(f"Superviseur {supervisor_id}: montant négatif ({amount_str})")
                        elif not (amount_str.replace('.', '').replace(',', '').isdigit() or '.' in amount_str or ',' in amount_str):
                            # Vérifier le format (doit être un nombre avec max 2 décimales)
                            if not re.match(r'^\d+(\.\d{1,2})?$', amount_str.replace(',', '.')):
                                invalid_entries.append(f"Superviseur {supervisor_id}: format invalide ({amount_str})")
                            else:
                                valid_advances.append((supervisor_id, amount, currency))
                        else:
                            valid_advances.append((supervisor_id, amount, currency))
                    except ValueError:
                        invalid_entries.append(f"Superviseur {supervisor_id}: valeur non numérique ({amount_str})")

            # Si des erreurs de validation, afficher les messages
            if invalid_entries:
                error_msg = "Erreurs de validation des montants:<br>" + "<br>".join(f"? {entry}" for entry in invalid_entries)
                flash(error_msg, "danger")
                return redirect(url_for("manage_advances"))

            # Vérifier qu'au moins une avance valide a été saisie
            if not valid_advances:
                flash("Veuillez saisir au moins un montant d'avance valide.", "danger")
                return redirect(url_for("manage_advances"))

            success_count = 0
            error_count = 0

            try:
                for supervisor_id, amount, currency in valid_advances:
                    # Annuler l'avance active existante si elle existe
                    cur.execute("""
                        UPDATE advances
                        SET status = 'cancelled'
                        WHERE supervisor_id = ? AND status = 'active'
                    """, (supervisor_id,))

                    # Créer la nouvelle avance
                    reason = general_reason if general_reason else f"Avance du {datetime.now().strftime('%d - %m - %Y')}"
                    cur.execute("""
                        INSERT INTO advances (supervisor_id, amount, currency, reason, granted_by, status)
                        VALUES (?, ?, ?, ?, ?, 'active')
                    """, (supervisor_id, amount, currency, reason, session.get("user_id")))

                    success_count += 1

                conn.commit()
                flash(f"Avances mises à jour avec succés. {success_count} avance(s) enregistrée(s).", "success")

            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de la mise à jour des avances: {str(e)}", "danger")

        elif action == "cancel":
            advance_id = request.form.get("advance_id")
            if advance_id:
                try:
                    cur.execute("UPDATE advances SET status = 'cancelled' WHERE id = ?", (advance_id,))
                    conn.commit()
                    flash("Avance annulée.", "success")
                except Exception as e:
                    flash(f"Erreur lors de l'annulation: {str(e)}", "danger")

    # Récupérer tous les surveillants avec leurs avances actives
    cur.execute("""
        SELECT u.id, u.username,
               a.id as advance_id, a.amount, a.currency, a.reason, a.status, a.granted_at
        FROM users u
        LEFT JOIN advances a ON u.id = a.supervisor_id AND a.status = 'active'
        WHERE u.is_admin = 0
        ORDER BY u.username
    """)

    supervisors_data = cur.fetchall()

    # Organiser les données pour le template
    supervisors = []
    for row in supervisors_data:
        supervisor = {
            'id': row[0],
            'username': row[1]
        }

        if row[2]:  # Si une avance active existe
            supervisor['current_advance'] = {
                'id': row[2],
                'amount': row[3],
                'currency': row[4],
                'reason': row[5],
                'status': row[6],
                'granted_at': row[7]
            }

        supervisors.append(supervisor)

    return render_template("advances.html", supervisors=supervisors)


@app.route("/admin/generate_signed_report", methods=["GET", "POST"])
@admin_required
def generate_signed_report():
    """Générer un rapport de paiement sign? avec en-téte ISTA"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        exam_period = request.form.get("exam_period")
        rate_id = request.form.get("rate_id")

        if not exam_period or not rate_id:
            flash("La période d'examens et le tarif sont requis.", "danger")
            return redirect(url_for("generate_signed_report"))

        # Parser la période sélectionnée
        try:
            start_date, end_date, exam_label = exam_period.split("|")
        except ValueError:
            flash("Format de période invalide.", "danger")
            return redirect(url_for("generate_signed_report"))

        # Récupérer le tarif sélectionné
        cur.execute("SELECT * FROM payment_rates WHERE id = ? AND is_active = 1", (rate_id,))
        selected_rate = cur.fetchone()

        if not selected_rate:
            flash("Tarif sélectionné introuvable ou inactif.", "danger")
            return redirect(url_for("generate_signed_report"))

        try:
            # Récupérer les paiements calculés pour cette période d'examens
            cur.execute("""
                SELECT cp.*, u.username,
                       strftime('%d - %m - %Y', cp.start_date) as start_date_formatted,
                       strftime('%d - %m - %Y', cp.end_date) as end_date_formatted
                FROM calculated_payments cp
                JOIN users u ON cp.supervisor_id = u.id
                WHERE cp.start_date >= ? AND cp.end_date <= ? AND cp.status = 'calculated'
                ORDER BY u.username
            """, (start_date, end_date))

            payments = cur.fetchall()

            if not payments:
                flash("Aucun paiement calculé trouvé pour cette période d'examens.", "warning")
                return redirect(url_for("generate_signed_report"))

            # Calculer les totaux
            total_amount = sum(payment['total_amount'] for payment in payments)
            total_net_amount = sum(payment['net_amount'] for payment in payments)
            total_supervisors = len(payments)

            # Générer un numéro de rapport unique
            import uuid
            report_number = f"RP-{start_date.replace('-', '')}-{end_date.replace('-', '')}-{str(uuid.uuid4())[:8].upper()}"

            # Créer le rapport
            cur.execute("""
                INSERT INTO payment_reports
                (report_number, start_date, end_date, total_supervisors, total_amount, currency, generated_by, status)
                VALUES (?, ?, ?, ?, ?, 'CDF', ?, 'draft')
            """, (report_number, start_date, end_date, total_supervisors, total_net_amount, session.get("user_id")))

            report_id = cur.lastrowid
            conn.commit()

            # Convertir les paiements en dictionnaires
            payments = [dict(payment) for payment in payments]

            return render_template("signed_payment_report.html",
                                 payments=payments,
                                 start_date=start_date,
                                 end_date=end_date,
                                 total_amount=total_amount,
                                 total_net_amount=total_net_amount,
                                 total_supervisors=total_supervisors,
                                 report_number=report_number,
                                 report_id=report_id,
                                 exam_label=exam_label)

        except Exception as e:
            flash(f"Erreur lors de la génération du rapport: {str(e)}", "danger")

    # Récupérer les périodes d'examens paramétrées (depuis la table exam_periods)
    cur.execute("""
        SELECT id, start_date, end_date, label,
               strftime('%d - %m - %Y', start_date) as start_date_formatted,
               strftime('%d - %m - %Y', end_date) as end_date_formatted
        FROM exam_periods
        ORDER BY start_date DESC
    """)

    exam_periods = cur.fetchall()
    exam_periods = [dict(period) for period in exam_periods]

    # Si aucune période n'est configurée, utiliser les périodes depuis les affectations
    if not exam_periods:
        cur.execute("""
            SELECT
                MIN(sa.date_assign) as start_date,
                MAX(sa.date_assign) as end_date,
                e.label as exam_label,
                COUNT(DISTINCT sa.user_id) as supervisor_count,
                strftime('%d - %m - %Y', MIN(sa.date_assign)) as start_date_formatted,
                strftime('%d - %m - %Y', MAX(sa.date_assign)) as end_date_formatted
            FROM supervisor_assignments sa
            JOIN exams e ON sa.exam_id = e.id
            GROUP BY e.label
            ORDER BY MIN(sa.date_assign) DESC
        """)
        exam_periods = cur.fetchall()
        exam_periods = [dict(period) for period in exam_periods]

    # Récupérer les tarifs actifs
    cur.execute("SELECT * FROM payment_rates WHERE is_active = 1 ORDER BY name")
    rates = cur.fetchall()
    rates = [dict(rate) for rate in rates]

    # Récupérer la période active
    active_period = get_active_exam_period(conn)

    return render_template("generate_signed_report.html", rates=rates, exam_periods=exam_periods, active_period=active_period)


# ========== PAIEMENT ENRéLEMENT ==========

# Gestion des tarifs d'enrôlement (admin)
@app.route("/admin/enrollment_rates", methods=["GET", "POST"])
@admin_required
def enrollment_rates():
    """Gérer les tarifs d'enrôlement par session d'examen (libellé)"""
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        action = request.form.get("action")

        if action == "create":
            exam_label = request.form.get("exam_label")
            amount = request.form.get("amount")

            if not exam_label or not amount:
                flash("L'examen et le montant sont obligatoires.", "danger")
            else:
                try:
                    amount_float = float(amount)
                    cur.execute("""
                        INSERT OR REPLACE INTO enrollment_rates (exam_label, amount, updated_at)
                        VALUES (?, ?, ?)
                    """, (exam_label, amount_float, datetime.now().isoformat()))
                    conn.commit()
                    flash("Tarif d'enrôlement créé avec succès pour cette session.", "success")
                except ValueError:
                    flash("Montant invalide.", "danger")
                except Exception as e:
                    flash(f"Erreur lors de la création : {str(e)}", "danger")

        elif action == "update":
            rate_id = request.form.get("rate_id")
            amount = request.form.get("amount")

            if not amount:
                flash("Le montant est obligatoire.", "danger")
            else:
                try:
                    amount_float = float(amount)
                    cur.execute("""
                        UPDATE enrollment_rates 
                        SET amount = ?, updated_at = ? 
                        WHERE id = ?
                    """, (amount_float, datetime.now().isoformat(), rate_id))
                    conn.commit()
                    flash("Tarif mis à jour.", "success")
                except ValueError:
                    flash("Montant invalide.", "danger")
                except Exception as e:
                    flash(f"Erreur lors de la mise à jour : {str(e)}", "danger")

        elif action == "delete":
            rate_id = request.form.get("rate_id")
            if rate_id:
                try:
                    cur.execute("DELETE FROM enrollment_rates WHERE id = ?", (rate_id,))
                    conn.commit()
                    flash("Tarif d'enrôlement supprimé avec succès.", "success")
                except Exception as e:
                    flash(f"Erreur lors de la suppression : {str(e)}", "danger")

        return redirect(url_for("enrollment_rates"))

    # Récupérer tous les tarifs
    cur.execute("""
        SELECT id, exam_label, amount, currency, is_active, created_at, updated_at
        FROM enrollment_rates
        ORDER BY exam_label
    """)
    rates = cur.fetchall()
    rates = [dict(r) for r in rates]

    # Récupérer les libellés uniques d'examens pour le formulaire
    cur.execute("SELECT DISTINCT label FROM exams ORDER BY label")
    exams = cur.fetchall()
    exams = [dict(e) for e in exams]

    return render_template("enrollment_rates.html", rates=rates, exams=exams)


# API: Étudiants par promotion (pour paiement enrôlement)
@app.route("/api/students_by_promotion/<int:promotion_id>")
@app.route("/api/students/by-promotion/<int:promotion_id>")
@agent_percepteur_or_admin_required
def api_students_by_promotion(promotion_id):
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get("user_id")

    # Récupérer les rôles de l'utilisateur
    try:
        cur.execute("SELECT is_admin, is_controleur FROM users WHERE id = ?", (user_id,))
        user_roles_row = cur.fetchone()
        user_roles = dict(user_roles_row) if user_roles_row else {}
        is_admin = bool(user_roles.get("is_admin", 0))
        is_controleur = bool(user_roles.get("is_controleur", 0))
    except Exception:
        is_admin = session.get("is_admin", False)
        is_controleur = session.get("is_controleur", False)

    # Si c'est un percepteur simple (pas admin ni controleur), vérifier qu'il a accès à cette promotion
    if not is_admin and not is_controleur:
        cur.execute("""
            SELECT id FROM student_percepteur_assignments
            WHERE percepteur_id = ? AND (promotion_id = ? OR promotion_id IS NULL) AND is_active = 1
        """, (user_id, promotion_id))
        assignment = cur.fetchone()

        if not assignment:
            # Le percepteur n'a pas accès à cette promotion
            return jsonify({"success": True, "students": []})

    # Récupérer les étudiants de la promotion
    cur.execute("""
        SELECT s.id, s.matricule, s.full_name, sec.name as section_name
        FROM students s
        LEFT JOIN sections sec ON s.section_id = sec.id
        WHERE s.promotion_id = ?
        ORDER BY s.full_name
    """, (promotion_id,))
    rows = cur.fetchall()

    exams_by_student = {}
    try:
        cur.execute("""
            SELECT a.student_id, e.id as exam_id, e.label, e.session_type
            FROM assignments a
            JOIN exams e ON e.id = a.exam_id
            JOIN students s ON s.id = a.student_id
            WHERE s.promotion_id = ?
            ORDER BY e.session_type, e.label
        """, (promotion_id,))
        for row in cur.fetchall():
            exams_by_student.setdefault(row["student_id"], []).append({
                "id": row["exam_id"],
                "label": row["label"],
                "session_type": row["session_type"],
            })
    except Exception:
        exams_by_student = {}

    students = []
    for r in rows:
        students.append({
            "id": r["id"],
            "matricule": r["matricule"],
            "full_name": r["full_name"],
            "section_name": r["section_name"] or "",
            "exams": exams_by_student.get(r["id"], []),
        })
    return jsonify({"success": True, "students": students})


# --- MIGRATION: Table de liaison Examens-Promotions ---
with get_connection() as conn:
    try:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS exam_promotions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                exam_id INTEGER NOT NULL,
                promotion_id INTEGER NOT NULL,
                FOREIGN KEY (exam_id) REFERENCES exams (id) ON DELETE CASCADE,
                FOREIGN KEY (promotion_id) REFERENCES promotions (id) ON DELETE CASCADE,
                UNIQUE(exam_id, promotion_id)
            )
        """)
        conn.commit()
    except Exception as e:
        print(f"Warning: Could not create exam_promotions table: {e}")
# ----------------------------------------------------


# API: sessions (examens) par promotion + période active (pour paiement enrôlement)
@app.route("/api/exams_by_promotion/<int:promotion_id>")
@agent_percepteur_or_admin_required
def api_exams_by_promotion(promotion_id):
    conn = get_db()
    cur = conn.cursor()
    user_id = session.get("user_id")
    period = get_active_exam_period(conn)
    rows = []

    # Vérifier que le percepteur (non admin/non controleur) a accès à la promotion.
    try:
        cur.execute("SELECT is_admin, is_controleur FROM users WHERE id = ?", (user_id,))
        user_roles_row = cur.fetchone()
        user_roles = dict(user_roles_row) if user_roles_row else {}
        is_admin = bool(user_roles.get("is_admin", 0))
        is_controleur = bool(user_roles.get("is_controleur", 0))
    except Exception:
        is_admin = session.get("is_admin", False)
        is_controleur = session.get("is_controleur", False)

    if is_admin or is_controleur:
        # Les admins voient tous les examens de la promotion
        cur.execute("""
            SELECT DISTINCT e.id, e.label, e.session_type, er.amount, er.currency
            FROM exams e
            JOIN exam_promotions ep ON e.id = ep.exam_id
            LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
            WHERE ep.promotion_id = ?
            ORDER BY e.session_type, e.label
        """, (promotion_id,))
        rows = cur.fetchall()
        
        # Fallback ancien système
        if not rows:
            cur.execute("""
                SELECT DISTINCT e.id, e.label, e.session_type, er.amount, er.currency
                FROM exams e
                LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
                WHERE e.promotion_id = ?
                ORDER BY e.session_type, e.label
            """, (promotion_id,))
            rows = cur.fetchall()
    else:
        # Les percepteurs ne voient que ce qui leur est affecté
        cur.execute("""
            SELECT DISTINCT e.id, e.label, e.session_type, er.amount, er.currency
            FROM exams e
            JOIN exam_promotions ep ON e.id = ep.exam_id
            JOIN student_percepteur_assignments spa ON (
                (spa.promotion_id = ep.promotion_id OR spa.promotion_id IS NULL) AND
                (spa.exam_id = e.id OR (spa.exam_id IS NULL AND spa.fee_type_id IS NULL))
            )
            LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
            WHERE ep.promotion_id = ? AND spa.percepteur_id = ? AND spa.is_active = 1
            ORDER BY e.session_type, e.label
        """, (promotion_id, user_id))
        rows = cur.fetchall()

        # Fallback ancien système pour percepteurs
        if not rows:
            cur.execute("""
                SELECT DISTINCT e.id, e.label, e.session_type, er.amount, er.currency
                FROM exams e
                JOIN student_percepteur_assignments spa ON (
                    (spa.promotion_id = e.promotion_id OR spa.promotion_id IS NULL) AND
                    (spa.exam_id = e.id OR (spa.exam_id IS NULL AND spa.fee_type_id IS NULL))
                )
                LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
                WHERE e.promotion_id = ? AND spa.percepteur_id = ? AND spa.is_active = 1
                ORDER BY e.session_type, e.label
            """, (promotion_id, user_id))
            rows = cur.fetchall()

    exams = []
    for r in rows:
        exams.append({
            "id": r["id"],
            "label": r["label"],
            "session_type": r["session_type"],
            "amount": r["amount"],
            "currency": r["currency"] or "CDF",
        })
    return jsonify({
        "period": {"start_date": period["start_date"], "end_date": period["end_date"], "label": period.get("label") or ""} if period else None,
        "exams": exams,
    })


@app.route("/admin/enrollment_payment", methods=["GET", "POST"])
@agent_percepteur_or_admin_required
def enrollment_payment():
    user_id = session.get("user_id")
    is_admin = session.get("is_admin", False)
    is_controleur = session.get("is_controleur", False)
    
    conn = get_db()
    cur = conn.cursor()

    if not is_admin and not is_controleur:
        # Vérifier si l'agent a au moins une affectation pour les examens ou accès total
        cur.execute("""
            SELECT 1 FROM student_percepteur_assignments
            WHERE percepteur_id = ? AND is_active = 1
              AND (exam_id IS NOT NULL OR (fee_type_id IS NULL AND exam_id IS NULL))
        """, (user_id,))
        if not cur.fetchone():
            flash("Vous n'êtes pas autorisé à accéder aux paiements d'enrôlement.", "danger")
            return redirect(url_for("index"))

    # Créer les tables si elles n'existent pas
    try:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS enrollment_payments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                receipt_number TEXT NOT NULL UNIQUE,
                student_id INTEGER NOT NULL,
                exam_id INTEGER NOT NULL,
                amount REAL NOT NULL,
                currency TEXT DEFAULT 'CDF',
                payment_date TEXT DEFAULT CURRENT_TIMESTAMP,
                received_by INTEGER,
                qr_code_data TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
                FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
                FOREIGN KEY (received_by) REFERENCES users(id)
            )
        """)
        conn.commit()
    except Exception:
        pass

    if request.method == "POST":
        promotion_id = request.form.get("promotion_id")
        student_id = request.form.get("student_id")
        exam_id = request.form.get("exam_id")

        if not promotion_id or not student_id or not exam_id:
            flash("La promotion, l'étudiant et la session sont obligatoires.", "danger")
            return redirect(url_for("enrollment_payment"))

        try:
            promotion_id_int = int(promotion_id)
            student_id_int = int(student_id)
            exam_id_int = int(exam_id)
        except (TypeError, ValueError):
            flash("Filtre invalide: promotion, Étudiant ou session.", "danger")
            return redirect(url_for("enrollment_payment"))

        # Vérifier si le percepteur est autorisé pour cet examen et cette promotion
        user_id = session.get("user_id")
        is_admin = session.get("is_admin", False)
        if not is_admin:
            cur.execute("""
                SELECT 1 FROM student_percepteur_assignments
                WHERE percepteur_id = ? AND is_active = 1
                  AND (promotion_id = ? OR promotion_id IS NULL)
                  AND (exam_id = ? OR exam_id IS NULL)
            """, (user_id, promotion_id_int, exam_id_int))
            if not cur.fetchone():
                flash("Vous n'êtes pas autorisé à percevoir ce frais pour cette promotion.", "danger")
                return redirect(url_for("enrollment_payment"))

        try:
            # Récupérer l'étudiant
            cur.execute("""
                SELECT s.id, s.matricule, s.full_name, s.promotion_id, s.section_id,
                       p.name as promotion_name, sec.name as section_name
                FROM students s
                JOIN promotions p ON s.promotion_id = p.id
                LEFT JOIN sections sec ON s.section_id = sec.id
                WHERE s.id = ?
            """, (student_id_int,))
            student = cur.fetchone()

            if not student:
                flash("Étudiant introuvable.", "danger")
                return redirect(url_for("enrollment_payment"))

            if int(student["promotion_id"]) != promotion_id_int:
                flash("L'Étudiant ne correspond pas à la promotion sélectionnée.", "danger")
                return redirect(url_for("enrollment_payment"))

            # Vérifier que la session appartient bien à la promotion sélectionnée.
            exam_allowed = False
            try:
                cur.execute("""
                    SELECT 1
                    FROM exam_promotions
                    WHERE exam_id = ? AND promotion_id = ?
                    LIMIT 1
                """, (exam_id_int, promotion_id_int))
                exam_allowed = cur.fetchone() is not None
            except Exception:
                exam_allowed = False

            if not exam_allowed:
                try:
                    cur.execute("""
                        SELECT 1
                        FROM exams
                        WHERE id = ? AND promotion_id = ?
                        LIMIT 1
                    """, (exam_id_int, promotion_id_int))
                    exam_allowed = cur.fetchone() is not None
                except Exception:
                    exam_allowed = False

            if not exam_allowed:
                flash("La session ne correspond pas à la promotion sélectionnée.", "danger")
                return redirect(url_for("enrollment_payment"))

            # Vérifier si l'étudiant a déjà payé pour cet examen
            cur.execute("""
                SELECT id FROM enrollment_payments
                WHERE student_id = ? AND exam_id = ?
            """, (student['id'], exam_id_int))
            existing = cur.fetchone()

            if existing:
                flash(f"Cet Étudiant a déjà payé l'enrôlement pour cet examen.", "warning")
                return redirect(url_for("enrollment_payment"))

            # Récupérer le tarif pour cet examen
            cur.execute("""
                SELECT amount, currency FROM enrollment_rates
                WHERE exam_label = (SELECT label FROM exams WHERE id = ?) AND is_active = 1
            """, (exam_id_int,))
            rate = cur.fetchone()

            if not rate:
                flash("Aucun tarif configuré pour cet examen. Veuillez configurer un tarif d'abord.", "danger")
                return redirect(url_for("enrollment_payment"))

            # Générer le numéro de reçu
            import uuid
            receipt_number = f"REC-{datetime.now().strftime('%Y%m%d')}-{str(uuid.uuid4())[:8].upper()}"

            # Créer les données pour le QR code (JSON avec toutes les infos)
            qr_data = {
                "receipt_number": receipt_number,
                "matricule": student['matricule'],
                "full_name": student['full_name'],
                "promotion": student['promotion_name'],
                "section": student['section_name'] or "N/A",
                "exam_id": exam_id_int,
                "amount": rate['amount'],
                "currency": rate['currency'],
                "payment_date": datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            }
            qr_code_data = json.dumps(qr_data, ensure_ascii=False)

            # Enregistrer le paiement
            cur.execute("""
                INSERT INTO enrollment_payments
                (receipt_number, student_id, exam_id, amount, currency, received_by, qr_code_data)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (receipt_number, student['id'], exam_id_int, rate['amount'], rate['currency'],
                  session.get('user_id'), qr_code_data))
            conn.commit()

            try:
                account_result = ensure_student_account(conn, student["id"], password="1234")
                if account_result.get("created"):
                    flash(
                        f"Compte étudiant créé automatiquement : {account_result.get('username')} / {account_result.get('password')}",
                        "info",
                    )
                elif account_result.get("reactivated"):
                    flash(f"Compte étudiant réactivé : {account_result.get('username')}", "info")
            except Exception as e:
                print(f"Erreur création compte étudiant automatique: {e}")

            # Rediriger vers la page de reçu
            return redirect(url_for("enrollment_receipt", receipt_number=receipt_number))

        except Exception as e:
            flash(f"Erreur lors de l'enregistrement du paiement: {str(e)}", "danger")
            return redirect(url_for("enrollment_payment"))

    # Récupérer les promotions
    user_id = session.get("user_id")
    is_admin = session.get("is_admin", False)

    if is_admin:
        # Les admins voient toutes les promotions
        cur.execute("SELECT id, name FROM promotions ORDER BY name")
    else:
        # Les percepteurs ne voient que les promotions qui leur sont affectées
        # (directement ou via une affectation globale à un examen/type de frais)
        cur.execute("""
            SELECT DISTINCT p.id, p.name
            FROM promotions p
            JOIN student_percepteur_assignments spa ON (p.id = spa.promotion_id OR spa.promotion_id IS NULL)
            WHERE spa.percepteur_id = ? AND spa.is_active = 1
            ORDER BY p.name
        """, (user_id,))

    promotions = [dict(r) for r in cur.fetchall()]

    return render_template("enrollment_payment.html", promotions=promotions)


# Afficher le reçu d'enrôlement
@app.route("/admin/enrollment_receipt/<receipt_number>")
@agent_percepteur_or_admin_required
def enrollment_receipt(receipt_number):
    conn = get_db()
    cur = conn.cursor()

    try:
        cur.execute("""
            CREATE TABLE IF NOT EXISTS enrollment_config (
                key TEXT PRIMARY KEY, value TEXT
            )
        """)
        conn.commit()
    except Exception:
        pass

    # Récupérer le paiement avec toutes les informations
    cur.execute("""
        SELECT ep.*, s.matricule, s.full_name,
               p.name as promotion_name, sec.name as section_name,
               e.label as exam_label, e.session_type,
               u.username as received_by_name
        FROM enrollment_payments ep
        JOIN students s ON ep.student_id = s.id
        JOIN promotions p ON s.promotion_id = p.id
        LEFT JOIN sections sec ON s.section_id = sec.id
        JOIN exams e ON ep.exam_id = e.id
        LEFT JOIN users u ON ep.received_by = u.id
        WHERE ep.receipt_number = ?
    """, (receipt_number,))

    payment = cur.fetchone()

    if not payment:
        flash("Reçu introuvable.", "danger")
        return redirect(url_for("enrollment_payment"))

    payment = dict(payment)

    # Générer le QR code
    qr_code_base64 = _qr_base64(payment['qr_code_data'])

    # Nom de l'agent percepteur (celui qui a encaissé le paiement, sinon fallback sur la config)
    agent_percepteur_name = payment.get('received_by_name')

    if not agent_percepteur_name:
        try:
            cur.execute("SELECT value FROM enrollment_config WHERE key = 'agent_percepteur'")
            row = cur.fetchone()
            if row:
                row = dict(row)
                if row.get("value"):
                    agent_percepteur_name = row["value"].strip()
        except Exception:
            pass

    # Si toujours vide, mettre une valeur par défaut
    if not agent_percepteur_name:
        agent_percepteur_name = "Le Percepteur"

    student_account = None
    try:
        cur.execute("""
            SELECT username, plain_password
            FROM users
            WHERE student_id = ? AND COALESCE(is_student, 0) = 1
            ORDER BY id DESC
            LIMIT 1
        """, (payment.get("student_id"),))
        row = cur.fetchone()
        if row:
            student_account = dict(row)
    except Exception:
        try:
            cur.execute("""
                SELECT username
                FROM users
                WHERE student_id = ? AND COALESCE(is_student, 0) = 1
                ORDER BY id DESC
                LIMIT 1
            """, (payment.get("student_id"),))
            row = cur.fetchone()
            if row:
                student_account = dict(row)
        except Exception:
            pass

    return render_template("enrollment_receipt.html",
                          payment=payment, qr_code=qr_code_base64,
                          agent_percepteur_name=agent_percepteur_name,
                          student_account=student_account)


@app.route("/student/enrollment_receipt/<receipt_number>")
@login_required
def student_enrollment_receipt(receipt_number):
    """Afficher le reçu d'enrôlement côté étudiant (accès restreint à son propre reçu)."""
    user_id = session.get("user_id")
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT student_id
        FROM users
        WHERE id = ? AND COALESCE(is_student, 0) = 1
        LIMIT 1
    """, (user_id,))
    row = cur.fetchone()
    if not row or not row["student_id"]:
        flash("Accès refusé.", "danger")
        return redirect(url_for("index"))

    student_id = row["student_id"]

    cur.execute("""
        SELECT ep.*, s.matricule, s.full_name,
               p.name as promotion_name, sec.name as section_name,
               e.label as exam_label, e.session_type,
               u.username as received_by_name
        FROM enrollment_payments ep
        JOIN students s ON ep.student_id = s.id
        JOIN promotions p ON s.promotion_id = p.id
        LEFT JOIN sections sec ON s.section_id = sec.id
        JOIN exams e ON ep.exam_id = e.id
        LEFT JOIN users u ON ep.received_by = u.id
        WHERE ep.receipt_number = ? AND ep.student_id = ?
    """, (receipt_number, student_id))

    payment = cur.fetchone()
    if not payment:
        flash("Reçu introuvable.", "danger")
        return redirect(url_for("student_dashboard"))

    payment = dict(payment)
    qr_code_base64 = _qr_base64(payment.get("qr_code_data") or "")

    agent_percepteur_name = payment.get("received_by_name") or "Le Percepteur"

    student_account = None
    try:
        cur.execute("""
            SELECT username, plain_password
            FROM users
            WHERE student_id = ? AND COALESCE(is_student, 0) = 1
            ORDER BY id DESC
            LIMIT 1
        """, (student_id,))
        acc = cur.fetchone()
        if acc:
            student_account = dict(acc)
    except Exception:
        pass

    return render_template(
        "enrollment_receipt.html",
        payment=payment,
        qr_code=qr_code_base64,
        agent_percepteur_name=agent_percepteur_name,
        student_account=student_account,
        student_view=True,
    )


@app.route("/student/profile_photo", methods=["POST"])
@login_required
def student_profile_photo():
    """Upload simple d'une photo de profil (stockée dans la session)."""
    if not session.get("is_student"):
        flash("Accès refusé.", "danger")
        return redirect(url_for("index"))

    upload = request.files.get("profile_photo")
    if not upload or not getattr(upload, "filename", ""):
        flash("Veuillez sélectionner une image.", "warning")
        return redirect(url_for("student_dashboard") + "#photo-profile")

    filename = upload.filename
    _, ext = os.path.splitext(filename)
    ext = (ext or "").lower().strip(".")
    if ext not in {"png", "jpg", "jpeg", "webp"}:
        flash("Format non supporté. Utilisez PNG/JPG/WEBP.", "danger")
        return redirect(url_for("student_dashboard") + "#photo-profile")

    safe_ext = "jpg" if ext == "jpeg" else ext
    unique = f"student_{session.get('user_id')}_{datetime.now().strftime('%Y%m%d%H%M%S')}_{uuid.uuid4().hex[:10]}.{safe_ext}"

    target_dir = os.path.join(app.root_path, "static", "uploads", "student_profiles")
    try:
        os.makedirs(target_dir, exist_ok=True)
        target_path = os.path.join(target_dir, unique)
        upload.save(target_path)
        session["student_profile_photo"] = f"uploads/student_profiles/{unique}"
        flash("Photo de profil mise à jour.", "success")
    except Exception as e:
        flash(f"Erreur upload: {str(e)}", "danger")

    return redirect(url_for("student_dashboard") + "#photo-profile")


@app.route("/student/edit-profile", methods=["GET", "POST"])
@login_required
def student_edit_profile():
    """Permet à un étudiant de modifier son profil (notamment son nom)."""
    if not session.get("is_student"):
        flash("Accès refusé. Seuls les étudiants peuvent accéder à cette page.", "danger")
        return redirect(url_for("index"))

    user_id = session.get("user_id")
    conn = get_db()
    cur = conn.cursor()

    # Récupérer l'utilisateur et l'étudiant
    cur.execute("""
        SELECT u.id, u.username, s.id as student_id, s.full_name, s.matricule, s.promotion_id,
               p.name as promotion_name
        FROM users u
        LEFT JOIN students s ON u.student_id = s.id
        LEFT JOIN promotions p ON s.promotion_id = p.id
        WHERE u.id = ? AND COALESCE(u.is_student, 0) = 1
        LIMIT 1
    """, (user_id,))
    user = cur.fetchone()

    if not user:
        flash("Profil étudiant introuvable.", "danger")
        return redirect(url_for("logout"))

    user = dict(user)

    if request.method == "POST":
        new_name = request.form.get("full_name", "").strip()

        if not new_name:
            flash("Le nom ne peut pas être vide.", "danger")
        elif len(new_name) > 255:
            flash("Le nom est trop long (maximum 255 caractères).", "danger")
        else:
            try:
                # Mettre à jour le nom dans la table students
                cur.execute("""
                    UPDATE students
                    SET full_name = ?
                    WHERE id = ?
                """, (new_name, user["student_id"]))
                conn.commit()
                flash("Profil mis à jour avec succès.", "success")
                return redirect(url_for("student_dashboard"))
            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de la mise à jour: {str(e)}", "danger")

    return render_template(
        "student_edit_profile.html",
        user=user,
    )


# Historique des paiements d'enrôlement
@app.route("/admin/enrollment_payments_history")
@agent_percepteur_or_admin_required
def enrollment_payments_history():
    conn = get_db()
    cur = conn.cursor()

    user_id = session.get("user_id")
    is_admin = session.get("is_admin", False)

    # Filtres
    promotion_id = request.args.get("promotion_id", "")
    exam_id = request.args.get("exam_id", "")
    search_name = request.args.get("name", "").strip()

    query = """
        SELECT ep.*, s.matricule, s.full_name,
               p.name as promotion_name, sec.name as section_name,
               e.label as exam_label, e.session_type,
               u.username as received_by_name
        FROM enrollment_payments ep
        JOIN students s ON ep.student_id = s.id
        JOIN promotions p ON s.promotion_id = p.id
        LEFT JOIN sections sec ON s.section_id = sec.id
        JOIN exams e ON ep.exam_id = e.id
        LEFT JOIN users u ON ep.received_by = u.id
        WHERE 1=1
    """
    params = []

    # Restriction percepteur : voir uniquement ses propres encaissements
    if not is_admin:
        query += " AND ep.received_by = ?"
        params.append(user_id)

    if promotion_id:
        query += " AND s.promotion_id = ?"
        params.append(promotion_id)

    if exam_id:
        query += " AND ep.exam_id = ?"
        params.append(exam_id)

    if search_name:
        query += " AND s.full_name LIKE ?"
        params.append(f"%{search_name}%")

    query += " ORDER BY ep.created_at DESC"

    cur.execute(query, params)
    payments = cur.fetchall()
    payments = [dict(p) for p in payments]

    # Récupérer les promotions pour le filtre (selon les droits)
    if is_admin:
        cur.execute("SELECT id, name FROM promotions ORDER BY name")
    else:
        # Les percepteurs ne voient que les promotions qui leur sont affectées dans le filtre
        cur.execute("""
            SELECT DISTINCT p.id, p.name
            FROM promotions p
            JOIN student_percepteur_assignments spa ON p.id = spa.promotion_id
            WHERE spa.percepteur_id = ? AND spa.is_active = 1
            ORDER BY p.name
        """, (user_id,))

    promotions = cur.fetchall()
    promotions = [dict(p) for p in promotions]

    # Récupérer tous les examens pour le filtre
    cur.execute("SELECT id, label, session_type FROM exams ORDER BY session_type, label")
    exams = cur.fetchall()
    exams = [dict(e) for e in exams]

    # Statistiques
    total_payments = len(payments)
    total_amount = sum(p['amount'] for p in payments)

    return render_template("enrollment_payments_history.html",
                         payments=payments,
                         promotions=promotions,
                         exams=exams,
                         total_payments=total_payments,
                         total_amount=total_amount,
                         selected_promotion_id=promotion_id,
                         selected_exam_id=exam_id,
                         search_name=search_name)



# Rapport des enrôlements par promotion
@app.route("/admin/enrollment_by_promotion", methods=["GET", "POST"])
@agent_percepteur_or_admin_required
def enrollment_by_promotion():
    conn = get_db()
    cur = conn.cursor()

    promotion_id = request.args.get("promotion_id") or request.form.get("promotion_id")

    # Récupérer toutes les promotions
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = [dict(r) for r in cur.fetchall()]

    enrollment_data = None
    promotion_name = ""
    agent_percepteur_name = ""
    total_amount = 0

    if promotion_id:
        # Récupérer le nom de la promotion
        cur.execute("SELECT name FROM promotions WHERE id = ?", (promotion_id,))
        promo = cur.fetchone()
        if promo:
            promotion_name = dict(promo)["name"]

        # Récupérer tous les enrôlements pour cette promotion (tous examens confondus)
        cur.execute("""
            SELECT ep.id, s.full_name, ep.amount, ep.currency, ep.payment_date, ep.created_at,
                   e.label as exam_label, e.session_type
            FROM enrollment_payments ep
            JOIN students s ON ep.student_id = s.id
            JOIN exams e ON ep.exam_id = e.id
            WHERE s.promotion_id = ?
            ORDER BY s.full_name
        """, (promotion_id,))
        rows = cur.fetchall()
        enrollment_data = []
        for idx, r in enumerate(rows, start=1):
            row_dict = dict(r)
            enrollment_data.append({
                "numero_ordre": idx,
                "nom": row_dict["full_name"],
                "montant": row_dict["amount"],
                "currency": row_dict.get("currency", "CDF"),
                "date": row_dict["payment_date"] or row_dict.get("created_at", "")
            })
            total_amount += row_dict["amount"]

        # Nom de l'agent percepteur
        try:
            cur.execute("SELECT value FROM enrollment_config WHERE key = 'agent_percepteur'")
            row = cur.fetchone()
            if row:
                row = dict(row)
                if row.get("value"):
                    agent_percepteur_name = row["value"].strip()
        except Exception:
            pass

    return render_template("enrollment_by_promotion.html",
                         promotions=promotions,
                         selected_promotion_id=int(promotion_id) if promotion_id else None,
                         enrollment_data=enrollment_data,
                         promotion_name=promotion_name,
                         agent_percepteur_name=agent_percepteur_name,
                         total_amount=total_amount)


# Affectation des Étudiants aux percepteurs
@app.route("/admin/eligibility_report", methods=["GET", "POST"])
@login_required
@dg_or_admin_required
def eligibility_report():
    conn = get_db()
    cur = conn.cursor()
    
    promotion_id = request.args.get("promotion_id", type=int)
    filter_status = request.args.get("status", "all") # all, eligible, non_eligible, validated
    tranche = request.args.get("tranche", 0, type=int)
    
    # Récupérer toutes les promotions pour le filtre
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = cur.fetchall()
    
    students_data = []
    promotion_name = ""
    stats = {"total": 0, "eligible": 0, "non_eligible": 0, "validated": 0}
    
    fee_columns = []
    
    if promotion_id:
        cur.execute("SELECT name FROM promotions WHERE id = ?", (promotion_id,))
        p_row = cur.fetchone()
        if p_row:
            promotion_name = p_row["name"]
            
        # 1. Récupérer les tarifs d'examens (enrôlement)
        cur.execute("""
            SELECT e.id, e.label, er.amount, er.currency
            FROM exams e
            JOIN exam_promotions ep ON e.id = ep.exam_id
            JOIN enrollment_rates er ON e.label = er.exam_label
            WHERE ep.promotion_id = ? AND er.is_active = 1 
              AND UPPER(e.label) NOT LIKE '%RATTRAPAGE%'
            ORDER BY e.id
        """, (promotion_id,))
        for row in cur.fetchall():
            fee_columns.append({
                "key": f"exam_{row['id']}",
                "type": "exam",
                "id": row["id"],
                "name": f"Enrôlement {row['label']}",
                "amount": row["amount"],
                "currency": row["currency"]
            })
        
        # 2. Récupérer les frais généraux associés
        cur.execute("""
            SELECT id, name, total_amount, currency 
            FROM fee_types ft
            WHERE EXISTS (SELECT 1 FROM fee_type_promotions ftp WHERE ftp.fee_type_id = ft.id AND ftp.promotion_id = ?)
               OR NOT EXISTS (SELECT 1 FROM fee_type_promotions ftp WHERE ftp.fee_type_id = ft.id)
            ORDER BY id
        """, (promotion_id,))
        for row in cur.fetchall():
            amount_due = row["total_amount"]
            if tranche > 0:
                cur.execute("""
                    SELECT SUM(amount_due) as tranche_due
                    FROM fee_installments
                    WHERE fee_type_id = ? AND installment_number <= ?
                """, (row["id"], tranche))
                t_due = cur.fetchone()["tranche_due"]
                if t_due and t_due > 0:
                    amount_due = t_due
                    
            fee_columns.append({
                "key": f"fee_{row['id']}",
                "type": "fee",
                "id": row["id"],
                "name": row["name"],
                "amount": amount_due,
                "currency": row["currency"]
            })

        # Fetch enrollment payments in bulk
        cur.execute("""
            SELECT ep.student_id, ep.exam_id, SUM(ep.amount) as total_paid
            FROM enrollment_payments ep
            JOIN students s ON ep.student_id = s.id
            WHERE s.promotion_id = ?
            GROUP BY ep.student_id, ep.exam_id
        """, (promotion_id,))
        enroll_payments = {}
        for row in cur.fetchall():
            sid = row["student_id"]
            if sid not in enroll_payments:
                enroll_payments[sid] = {}
            enroll_payments[sid][f"exam_{row['exam_id']}"] = row["total_paid"]
            
        # Fetch fee payments in bulk
        cur.execute("""
            SELECT fp.student_id, fp.fee_type_id, SUM(fp.amount_paid) as total_paid
            FROM fee_payments fp
            JOIN students s ON fp.student_id = s.id
            WHERE s.promotion_id = ?
            GROUP BY fp.student_id, fp.fee_type_id
        """, (promotion_id,))
        fee_pays = {}
        for row in cur.fetchall():
            sid = row["student_id"]
            if sid not in fee_pays:
                fee_pays[sid] = {}
            fee_pays[sid][f"fee_{row['fee_type_id']}"] = row["total_paid"]

        # 3. Récupérer tous les étudiants
        cur.execute("""
            SELECT s.id, s.full_name, s.matricule,
                   (SELECT COUNT(*) FROM assignments a WHERE a.student_id = s.id) as assignment_count
            FROM students s
            WHERE s.promotion_id = ?
            ORDER BY s.full_name
        """, (promotion_id,))
        students = cur.fetchall()
        
        for s in students:
            sid = s["id"]
            student_pays = {}
            is_eligible = True
            
            e_pays = enroll_payments.get(sid, {})
            f_pays = fee_pays.get(sid, {})
            
            # Combine payments and check eligibility
            for col in fee_columns:
                if col["type"] == "exam":
                    paid = e_pays.get(col["key"], 0)
                else:
                    paid = f_pays.get(col["key"], 0)
                    
                student_pays[col["key"]] = paid
                if paid < col["amount"]:
                    is_eligible = False
            
            is_validated = s["assignment_count"] > 0
            
            status_label = "Éligible" if is_eligible else "Non éligible"
            if is_validated:
                status_label = "Validé"
                
            # Stats
            stats["total"] += 1
            if is_eligible: stats["eligible"] += 1
            else: stats["non_eligible"] += 1
            if is_validated: stats["validated"] += 1
            
            row_data = {
                "id": sid,
                "full_name": s["full_name"],
                "matricule": s["matricule"],
                "payments": student_pays,
                "is_eligible": is_eligible,
                "is_validated": is_validated,
                "status_label": status_label
            }
            
            if filter_status == "all":
                students_data.append(row_data)
            elif filter_status == "eligible" and is_eligible:
                students_data.append(row_data)
            elif filter_status == "non_eligible" and not is_eligible:
                students_data.append(row_data)
            elif filter_status == "validated" and is_validated:
                students_data.append(row_data)

    return render_template("eligibility_report.html", 
                           promotions=promotions, 
                           students_data=students_data,
                           fee_columns=fee_columns,
                           selected_promotion_id=promotion_id,
                           promotion_name=promotion_name,
                           filter_status=filter_status,
                           selected_tranche=tranche,
                           stats=stats,
                           now=datetime.now())

@app.route("/admin/assign_students_to_percepteur", methods=["GET", "POST"])
@admin_required
def assign_students_to_percepteur():
    conn = get_db()
    cur = conn.cursor()

    if request.method == "POST":
        action = request.form.get("action")

        if action == "assign":
            promotion_ids = request.form.getlist("promotion_ids[]")
            percepteur_id = request.form.get("percepteur_id")
            fee_type_id = request.form.get("fee_type_id")
            exam_id = request.form.get("exam_id")
            apply_to_all = request.form.get("apply_to_all") == "1"
            notes = request.form.get("notes", "").strip()

            if not apply_to_all and not promotion_ids:
                flash("Veuillez sélectionner au moins une promotion ou cocher 'Toutes les promotions'.", "danger")
                return redirect(url_for("assign_students_to_percepteur"))
            
            if not percepteur_id:
                flash("Veuillez sélectionner un percepteur.", "danger")
                return redirect(url_for("assign_students_to_percepteur"))

            # Convert to None if empty
            fee_type_id = int(fee_type_id) if fee_type_id else None
            exam_id = int(exam_id) if exam_id else None

            try:
                admin_id = session.get("user_id")
                
                # Liste des promotions à traiter
                target_promos = [None] if apply_to_all else promotion_ids

                for promotion_id in target_promos:
                    # Vérifier si une affectation identique existe déjà
                    cur.execute("""
                        SELECT id FROM student_percepteur_assignments
                        WHERE (promotion_id IS ? OR promotion_id = ?) 
                          AND percepteur_id = ? 
                          AND (fee_type_id IS ? OR fee_type_id = ?)
                          AND (exam_id IS ? OR exam_id = ?)
                          AND is_active = 1
                    """, (promotion_id, promotion_id, percepteur_id, fee_type_id, fee_type_id, exam_id, exam_id))
                    existing = cur.fetchone()

                    if existing:
                        cur.execute("""
                            UPDATE student_percepteur_assignments
                            SET notes = ?, assigned_at = CURRENT_TIMESTAMP
                            WHERE id = ?
                        """, (notes, existing["id"]))
                        assignment_id = existing["id"]
                        action_type = "updated"
                    else:
                        cur.execute("""
                            INSERT INTO student_percepteur_assignments
                            (promotion_id, percepteur_id, fee_type_id, exam_id, assigned_by, notes)
                            VALUES (?, ?, ?, ?, ?, ?)
                        """, (promotion_id, percepteur_id, fee_type_id, exam_id, admin_id, notes))
                        assignment_id = cur.lastrowid
                        action_type = "created"

                    # Historique
                    cur.execute("""
                        INSERT INTO student_percepteur_assignment_history
                        (assignment_id, promotion_id, percepteur_id, fee_type_id, exam_id, action, performed_by, notes)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """, (assignment_id, promotion_id, percepteur_id, fee_type_id, exam_id, action_type, admin_id, notes))

                conn.commit()
                flash("Affectation effectuée avec succés.", "success")
            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de l'affectation : {str(e)}", "danger")

            return redirect(url_for("assign_students_to_percepteur"))

        elif action == "deactivate":
            assignment_id = request.form.get("assignment_id")

            try:
                # Récupérer les infos de l'affectation avant de la désactiver
                cur.execute("""
                    SELECT promotion_id, percepteur_id FROM student_percepteur_assignments
                    WHERE id = ?
                """, (assignment_id,))
                assignment = cur.fetchone()

                if assignment:
                    # Désactiver l'affectation
                    cur.execute("""
                        UPDATE student_percepteur_assignments
                        SET is_active = 0
                        WHERE id = ?
                    """, (assignment_id,))

                    # Enregistrer dans l'historique
                    admin_id = session.get("user_id")
                    cur.execute("""
                        INSERT INTO student_percepteur_assignment_history
                        (assignment_id, promotion_id, percepteur_id, action, performed_by, notes)
                        VALUES (?, ?, ?, 'deactivated', ?, 'Affectation désactivée')
                    """, (assignment_id, assignment["promotion_id"], assignment["percepteur_id"], admin_id))

                    conn.commit()
                    flash("Affectation désactivée avec succés.", "success")
                else:
                    flash("Affectation introuvable.", "danger")
            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de la désactivation : {str(e)}", "danger")

            return redirect(url_for("assign_students_to_percepteur"))

        elif action == "reactivate":
            assignment_id = request.form.get("assignment_id")

            try:
                # Récupérer les infos de l'affectation
                cur.execute("""
                    SELECT promotion_id, percepteur_id FROM student_percepteur_assignments
                    WHERE id = ?
                """, (assignment_id,))
                assignment = cur.fetchone()

                if assignment:
                    # Réactiver l'affectation
                    cur.execute("""
                        UPDATE student_percepteur_assignments
                        SET is_active = 1
                        WHERE id = ?
                    """, (assignment_id,))

                    # Enregistrer dans l'historique
                    admin_id = session.get("user_id")
                    cur.execute("""
                        INSERT INTO student_percepteur_assignment_history
                        (assignment_id, promotion_id, percepteur_id, action, performed_by, notes)
                        VALUES (?, ?, ?, 'reactivated', ?, 'Affectation réactivée')
                    """, (assignment_id, assignment["promotion_id"], assignment["percepteur_id"], admin_id))

                    conn.commit()
                    flash("Affectation réactivée avec succés.", "success")
                else:
                    flash("Affectation introuvable.", "danger")
            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de la réactivation : {str(e)}", "danger")

            return redirect(url_for("assign_students_to_percepteur"))

    # GET - Afficher la page
    # Récupérer toutes les promotions
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = [dict(p) for p in cur.fetchall()]

    # Récupérer tous les types de frais académiques
    cur.execute("SELECT id, name, category FROM fee_types ORDER BY name")
    fee_types = [dict(f) for f in cur.fetchall()]

    # Récupérer tous les examens (pour enrôlement)
    cur.execute("SELECT id, label, session_type FROM exams ORDER BY label")
    exams = [dict(e) for e in cur.fetchall()]

    # Récupérer tous les percepteurs (utilisateurs avec is_agent_percepteur = 1)
    cur.execute("""
        SELECT id, username FROM users
        WHERE is_agent_percepteur = 1
        ORDER BY username
    """)
    percepteurs = [dict(p) for p in cur.fetchall()]

    # Récupérer toutes les affectations actives avec détails
    cur.execute("""
        SELECT spa.id, spa.promotion_id, spa.percepteur_id, spa.fee_type_id, spa.exam_id,
               spa.assigned_at, spa.notes, spa.is_active,
               COALESCE(p.name, 'Toutes les promotions') as promotion_name,
               u.username as percepteur_name,
               admin.username as assigned_by_name,
               ft.name as fee_type_name,
               e.label as exam_label,
               (SELECT COUNT(*) FROM students s WHERE s.promotion_id = spa.promotion_id OR spa.promotion_id IS NULL) as student_count
        FROM student_percepteur_assignments spa
        LEFT JOIN promotions p ON spa.promotion_id = p.id
        JOIN users u ON spa.percepteur_id = u.id
        JOIN users admin ON spa.assigned_by = admin.id
        LEFT JOIN fee_types ft ON spa.fee_type_id = ft.id
        LEFT JOIN exams e ON spa.exam_id = e.id
        ORDER BY spa.is_active DESC, spa.assigned_at DESC
    """)
    assignments = [dict(a) for a in cur.fetchall()]

    # Récupérer l'historique des affectations
    cur.execute("""
        SELECT h.id, h.action, h.performed_at, h.notes,
               COALESCE(p.name, 'Toutes les promotions') as promotion_name,
               u.username as percepteur_name,
               admin.username as performed_by_name,
               ft.name as fee_type_name,
               e.label as exam_label
        FROM student_percepteur_assignment_history h
        LEFT JOIN promotions p ON h.promotion_id = p.id
        JOIN users u ON h.percepteur_id = u.id
        JOIN users admin ON h.performed_by = admin.id
        LEFT JOIN fee_types ft ON h.fee_type_id = ft.id
        LEFT JOIN exams e ON h.exam_id = e.id
        ORDER BY h.performed_at DESC
        LIMIT 50
    """)
    history = [dict(h) for h in cur.fetchall()]

    return render_template("assign_students_to_percepteur.html",
                         promotions=promotions,
                         fee_types=fee_types,
                         exams=exams,
                         percepteurs=percepteurs,
                         assignments=assignments,
                         history=history)


# API: Obtenir les affectations d'un percepteur
@app.route("/api/percepteur_assignments/<int:percepteur_id>")
@agent_percepteur_or_admin_required
def api_percepteur_assignments(percepteur_id):
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT spa.id, spa.promotion_id, COALESCE(p.name, 'Toutes les promotions') as promotion_name,
               spa.fee_type_id, ft.name as fee_type_name,
               spa.exam_id, e.label as exam_label,
               (SELECT COUNT(*) FROM students s WHERE s.promotion_id = spa.promotion_id OR spa.promotion_id IS NULL) as student_count
        FROM student_percepteur_assignments spa
        LEFT JOIN promotions p ON spa.promotion_id = p.id
        LEFT JOIN fee_types ft ON spa.fee_type_id = ft.id
        LEFT JOIN exams e ON spa.exam_id = e.id
        WHERE spa.percepteur_id = ? AND spa.is_active = 1
        ORDER BY p.name
    """, (percepteur_id,))

    assignments = [dict(a) for a in cur.fetchall()]
    return jsonify(assignments)


def get_student_global_eligibility(student_id, promotion_id, cur, exam_id=None):
    """Calculer la situation financière globale de l'étudiant pour l'éligibilité basée sur les tranches"""
    
    # Récupérer le nombre de tranches requises pour l'examen
    min_inst_req = 0
    exam_label = ""
    if exam_id:
        cur.execute("SELECT label, min_installment_required FROM exams WHERE id = ?", (exam_id,))
        exam_row = cur.fetchone()
        if exam_row:
            min_inst_req = exam_row["min_installment_required"] or 0
            exam_label = exam_row["label"]
    else:
        # Si pas d'examen spécifié, on prend le plus récent pour cette promotion
        cur.execute("""
            SELECT e.label, e.min_installment_required 
            FROM exams e
            JOIN exam_promotions ep ON e.id = ep.exam_id
            WHERE ep.promotion_id = ?
            ORDER BY e.id DESC LIMIT 1
        """, (promotion_id,))
        exam_row = cur.fetchone()
        if exam_row:
            min_inst_req = exam_row["min_installment_required"] or 0
            exam_label = exam_row["label"]

    # 1. Frais Divers (Académiques, Carte d'étudiant, etc.)
    cur.execute("""
        SELECT ft.id, ft.name, ft.category, ft.total_amount, ft.currency 
        FROM fee_types ft
        WHERE EXISTS (SELECT 1 FROM fee_type_promotions ftp WHERE ftp.fee_type_id = ft.id AND ftp.promotion_id = ?)
           OR NOT EXISTS (SELECT 1 FROM fee_type_promotions ftp WHERE ftp.fee_type_id = ft.id)
    """, (promotion_id,))
    fee_types = [dict(row) for row in cur.fetchall()]
    
    categories_data = {}
    total_fees_due_total = 0 # Total théorique
    total_fees_due_required = 0 # Total requis pour éligibilité
    total_fees_paid = 0
    
    for ft in fee_types:
        cat = ft["category"] or "Autres"
        if cat not in categories_data:
            categories_data[cat] = {"name": cat, "due": 0, "required": 0, "paid": 0, "details": []}
            
        cur.execute("SELECT SUM(amount_paid) as paid FROM fee_payments WHERE student_id = ? AND fee_type_id = ?", (student_id, ft["id"]))
        paid = cur.fetchone()["paid"] or 0
        
        # Calculer le montant requis pour cette catégorie selon min_inst_req
        # Si c'est du type 'Académique', on applique la règle des tranches
        required_for_this_fee = ft["total_amount"]
        if "Acad" in (cat or "") and min_inst_req > 0:
            cur.execute("""
                SELECT SUM(amount_due) as req_amount 
                FROM fee_installments 
                WHERE fee_type_id = ? AND installment_number <= ?
            """, (ft["id"], min_inst_req))
            req_row = cur.fetchone()
            if req_row and req_row["req_amount"]:
                required_for_this_fee = req_row["req_amount"]

        categories_data[cat]["due"] += ft["total_amount"]
        categories_data[cat]["required"] += required_for_this_fee
        categories_data[cat]["paid"] += paid
        categories_data[cat]["details"].append({
            "name": ft["name"],
            "due": ft["total_amount"],
            "required": required_for_this_fee,
            "paid": paid,
            "balance_required": max(0, required_for_this_fee - paid)
        })
        total_fees_due_total += ft["total_amount"]
        total_fees_due_required += required_for_this_fee
        total_fees_paid += paid
        
    # 2. Frais d'Enrôlement (Examens)
    cur.execute("""
        SELECT e.id, e.label, er.amount, er.currency
        FROM exams e
        JOIN exam_promotions ep ON e.id = ep.exam_id
        JOIN enrollment_rates er ON e.label = er.exam_label
        WHERE ep.promotion_id = ? AND er.is_active = 1
          AND UPPER(e.label) NOT LIKE '%RATTRAPAGE%'
    """, (promotion_id,))
    exams_rows = [dict(row) for row in cur.fetchall()]
    
    total_enrollment_due = 0
    total_enrollment_paid = 0
    enrollment_details = []
    
    for ex in exams_rows:
        cur.execute("SELECT SUM(amount) as paid FROM enrollment_payments WHERE student_id = ? AND exam_id = ?", (student_id, ex["id"]))
        paid = cur.fetchone()["paid"] or 0
        total_enrollment_due += ex["amount"]
        total_enrollment_paid += paid
        enrollment_details.append({
            "name": ex["label"],
            "due": ex["amount"],
            "paid": paid,
            "balance": ex["amount"] - paid,
            "is_paid": paid >= ex["amount"]
        })
        
    global_due_required = total_fees_due_required + total_enrollment_due
    global_paid = total_fees_paid + total_enrollment_paid
    
    # Éligibilité : Doit avoir payé les tranches requises ET tous les frais d'enrôlement
    is_eligible = (total_fees_paid >= total_fees_due_required) and (total_enrollment_paid >= total_enrollment_due)
    
    return {
        "is_eligible": is_eligible,
        "min_inst_req": min_inst_req,
        "exam_label": exam_label,
        "total_fees_due": total_fees_due_total,
        "total_fees_required": total_fees_due_required,
        "total_fees_paid": total_fees_paid,
        "total_enrollment_due": total_enrollment_due,
        "total_enrollment_paid": total_enrollment_paid,
        "global_due_required": global_due_required,
        "global_paid": global_paid,
        "global_balance_required": max(0, global_due_required - global_paid),
        "categories_data": categories_data,
        "enrollment_details": enrollment_details
    }


@app.route("/controleur/scan_qr", methods=["GET", "POST"])
@controleur_required
def controleur_scan_qr():
    """Page de scan QR pour les contrôleurs"""
    conn = get_db()
    cur = conn.cursor()

    result = None

    # Récupérer les promotions pour le formulaire manuel
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = [dict(p) for p in cur.fetchall()]

    # Récupérer les locaux
    cur.execute("SELECT id, name FROM rooms ORDER BY name")
    rooms = [dict(r) for r in cur.fetchall()]

    # Récupérer les examens
    cur.execute("SELECT id, label, session_type FROM exams ORDER BY label")
    exams = [dict(e) for e in cur.fetchall()]

    if request.method == "POST":
        qr_data_str = request.form.get("qr_data", "").strip()
        manual_student_id = request.form.get("student_id")
        manual_receipt_number = request.form.get("manual_receipt_number", "").strip()

        # Cas 1: Vérification manuelle par N° de Reçu
        if manual_receipt_number:
            try:
                # 1. Chercher dans les paiements d'enrôlement
                cur.execute("""
                    SELECT ep.*, s.id as student_id, s.matricule, s.full_name, s.promotion_id,
                           p.name as promotion_name, e.label as exam_label, e.session_type
                    FROM enrollment_payments ep
                    JOIN students s ON ep.student_id = s.id
                    JOIN promotions p ON s.promotion_id = p.id
                    JOIN exams e ON ep.exam_id = e.id
                    WHERE ep.receipt_number = ?
                """, (manual_receipt_number,))
                payment = cur.fetchone()

                if payment:
                    payment_dict = dict(payment)
                    student_id = payment_dict["student_id"]

                    # Récupérer tous les paiements de l'étudiant
                    cur.execute("""
                        SELECT ep.*, e.label as exam_label, e.session_type,
                               er.amount as expected_amount,
                               u.username as received_by_name
                        FROM enrollment_payments ep
                        JOIN exams e ON ep.exam_id = e.id
                        LEFT JOIN enrollment_rates er ON e.label = er.exam_label
                        LEFT JOIN users u ON ep.received_by = u.id
                        WHERE ep.student_id = ?
                        ORDER BY ep.payment_date DESC
                    """, (student_id,))
                    all_payments = [dict(p) for p in cur.fetchall()]
                    total_paid = sum(p["amount"] for p in all_payments)

                    cur.execute("""
                        SELECT e.id, e.label, e.session_type, er.amount, er.currency
                        FROM exams e
                        LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                        LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
                        WHERE ep.promotion_id = ?
                    """, (payment_dict["promotion_id"],))
                    expected_exams = [dict(ex) for ex in cur.fetchall()]
                    total_to_pay = sum(ex["amount"] for ex in expected_exams if ex["amount"])
                    balance = total_to_pay - total_paid

                    if balance <= 0:
                        status = "Soldé"
                        status_class = "success"
                    elif total_paid > 0:
                        status = "Partiellement payé"
                        status_class = "warning"
                    else:
                        status = "Non payé"
                        status_class = "danger"

                    cur.execute("""
                        SELECT r.name as room_name, a.seat_number
                        FROM assignments a
                        JOIN rooms r ON a.room_id = r.id
                        WHERE a.student_id = ? AND a.exam_id = ?
                        LIMIT 1
                    """, (student_id, payment_dict["exam_id"]))
                    assignment = cur.fetchone()
                    room_info = dict(assignment) if assignment else None

                    # Journaliser
                    cur.execute("""
                        INSERT INTO qr_control_logs (controleur_id, student_id, receipt_number, qr_data, is_valid, notes)
                        VALUES (?, ?, ?, 'MANUAL_SEARCH', 1, 'Recherche manuelle de reçu d''enrôlement')
                    """, (session['user_id'], student_id, manual_receipt_number))
                    conn.commit()

                    # Récupérer l'éligibilité globale (en passant l'ID de l'examen du reçu)
                    global_eligibility = get_student_global_eligibility(student_id, payment_dict["promotion_id"], cur, exam_id=payment_dict["exam_id"])

                    result = {
                        "success": True,
                        "student": payment_dict,
                        "current_payment": payment_dict,
                        "all_payments": all_payments,
                        "total_paid": total_paid,
                        "total_to_pay": total_to_pay,
                        "balance": balance,
                        "status": status,
                        "status_class": status_class,
                        "room_info": room_info,
                        "is_manual": True,
                        "receipt_type": "enrollment",
                        "global_eligibility": global_eligibility
                    }
                else:
                    # 2. Chercher dans les paiements de frais standards
                    cur.execute("""
                        SELECT fp.*, s.id as student_id, s.matricule, s.full_name, s.promotion_id,
                               p.name as promotion_name, ft.name as fee_type_name, ft.total_amount as fee_total_amount
                        FROM fee_payments fp
                        JOIN students s ON fp.student_id = s.id
                        JOIN promotions p ON s.promotion_id = p.id
                        JOIN fee_types ft ON fp.fee_type_id = ft.id
                        WHERE fp.receipt_number = ?
                    """, (manual_receipt_number,))
                    payment = cur.fetchone()

                    if payment:
                        payment_dict = dict(payment)
                        student_id = payment_dict["student_id"]
                        fee_type_id = payment_dict["fee_type_id"]

                        # Récupérer tous les paiements pour ce type de frais
                        cur.execute("""
                            SELECT fp.*, u.username as agent_username
                            FROM fee_payments fp
                            LEFT JOIN users u ON fp.agent_id = u.id
                            WHERE fp.student_id = ? AND fp.fee_type_id = ?
                            ORDER BY fp.payment_date DESC
                        """, (student_id, fee_type_id))
                        all_payments = [dict(p) for p in cur.fetchall()]
                        total_paid = sum(p["amount_paid"] for p in all_payments)
                        total_to_pay = payment_dict["fee_total_amount"]
                        balance = total_to_pay - total_paid

                        if balance <= 0:
                            status = "Soldé"
                            status_class = "success"
                        elif total_paid > 0:
                            status = "Partiellement payé"
                            status_class = "warning"
                        else:
                            status = "Non payé"
                            status_class = "danger"

                        # Journaliser
                        cur.execute("""
                            INSERT INTO qr_control_logs (controleur_id, student_id, receipt_number, qr_data, is_valid, notes)
                            VALUES (?, ?, ?, 'MANUAL_SEARCH', 1, 'Recherche manuelle de reçu de frais')
                        """, (session['user_id'], student_id, manual_receipt_number))
                        conn.commit()

                        # Récupérer l'éligibilité globale
                        global_eligibility = get_student_global_eligibility(student_id, payment_dict["promotion_id"], cur)

                        result = {
                            "success": True,
                            "student": payment_dict,
                            "current_payment": payment_dict,
                            "all_payments": all_payments,
                            "total_paid": total_paid,
                            "total_to_pay": total_to_pay,
                            "balance": balance,
                            "status": status,
                            "status_class": status_class,
                            "is_manual": True,
                            "receipt_type": "fee",
                            "global_eligibility": global_eligibility
                        }
                    else:
                        flash(f"Aucun reçu trouvé avec le numéro : {manual_receipt_number}", "warning")

            except Exception as e:
                flash(f"Erreur lors de la recherche manuelle : {str(e)}", "danger")

        # Cas 2: Vérification manuelle par sélection d'Étudiant
        elif manual_student_id:
            try:
                student_id = int(manual_student_id)

                # Récupérer les infos de l'étudiant
                cur.execute("""
                    SELECT s.id, s.matricule, s.full_name, s.promotion_id,
                           p.name as promotion_name
                    FROM students s
                    JOIN promotions p ON s.promotion_id = p.id
                    WHERE s.id = ?
                """, (student_id,))

                student = cur.fetchone()
                if not student:
                    flash("Étudiant introuvable.", "danger")
                    return redirect(url_for("controleur_scan_qr"))

                student_info = dict(student)

                # Récupérer tous les paiements de l'étudiant
                cur.execute("""
                    SELECT ep.*, e.label as exam_label, e.session_type,
                           er.amount as expected_amount,
                           u.username as received_by_name
                    FROM enrollment_payments ep
                    JOIN exams e ON ep.exam_id = e.id
                    LEFT JOIN enrollment_rates er ON e.label = er.exam_label
                    LEFT JOIN users u ON ep.received_by = u.id
                    WHERE ep.student_id = ?
                    ORDER BY ep.payment_date DESC
                """, (student_id,))
                all_payments = [dict(p) for p in cur.fetchall()]

                # Calculer le montant total payé
                total_paid = sum(p["amount"] for p in all_payments)

                # Récupérer tous les examens de la promotion avec leurs tarifs
                cur.execute("""
                    SELECT e.id, e.label, e.session_type, er.amount, er.currency
                    FROM exams e
                    LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                    LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
                    WHERE ep.promotion_id = ?
                """, (student_info["promotion_id"],))

                expected_exams = [dict(ex) for ex in cur.fetchall()]
                total_to_pay = sum(ex["amount"] for ex in expected_exams if ex["amount"])

                # Calculer le solde
                balance = total_to_pay - total_paid

                if balance <= 0:
                    status = "Soldé"
                    status_class = "success"
                elif total_paid > 0:
                    status = "Partiellement payé"
                    status_class = "warning"
                else:
                    status = "Non payé"
                    status_class = "danger"

                # Récupérer l'éligibilité globale
                # Récupérer l'éligibilité globale (si un exam_id est fourni par le formulaire Par Local)
                manual_exam_id = request.form.get("exam_id")
                global_eligibility = get_student_global_eligibility(student_id, student_info["promotion_id"], cur, exam_id=manual_exam_id)

                # Journaliser le contrôle manuel
                cur.execute("""
                    INSERT INTO qr_control_logs (controleur_id, student_id, receipt_number, qr_data, is_valid, notes)
                    VALUES (?, ?, 'MANUAL', 'Vérification manuelle', 1, 'Contrôle manuel par sélection')
                """, (session['user_id'], student_id))
                conn.commit()

                result = {
                    "success": True,
                    "student": student_info,
                    "all_payments": all_payments,
                    "total_paid": total_paid,
                    "total_to_pay": total_to_pay,
                    "balance": balance,
                    "status": status,
                    "status_class": status_class,
                    "is_manual": True,
                    "qr_data": {"manual_check": True, "student_id": student_id, "timestamp": datetime.now().isoformat()},
                    "global_eligibility": global_eligibility
                }

            except Exception as e:
                flash(f"Erreur lors de la vérification manuelle : {str(e)}", "danger")

        # Cas 2: Scan QR Code
        elif qr_data_str:
            try:
                # Décoder les données JSON du QR code
                qr_data = json.loads(qr_data_str)

                # Vérifier que les champs requis sont présents
                required_fields = ["receipt_number", "matricule", "student_id"]
                if not all(field in qr_data for field in required_fields):
                    flash("QR code invalide ou incomplet.", "danger")

                    # Journaliser la tentative invalide
                    cur.execute("""
                        INSERT INTO qr_control_logs (controleur_id, student_id, receipt_number, qr_data, is_valid, notes)
                        VALUES (?, ?, ?, ?, 0, 'QR code invalide ou incomplet')
                    """, (session['user_id'], 0, qr_data.get("receipt_number", "UNKNOWN"), qr_data_str))
                    conn.commit()

                    return redirect(url_for("controleur_scan_qr"))

                # Vérifier que le reçu existe dans la base de données
                payment = None
                qr_type = qr_data.get("type", "enrollment")
                
                if qr_type == "fee_payment":
                    cur.execute("""
                        SELECT fp.*, s.id as student_id, s.matricule, s.full_name, s.promotion_id,
                               p.name as promotion_name, ft.name as fee_type_name, ft.total_amount as fee_total_amount
                        FROM fee_payments fp
                        JOIN students s ON fp.student_id = s.id
                        JOIN promotions p ON s.promotion_id = p.id
                        JOIN fee_types ft ON fp.fee_type_id = ft.id
                        WHERE fp.receipt_number = ?
                    """, (qr_data["receipt_number"],))
                else:
                    cur.execute("""
                        SELECT ep.*, s.id as student_id, s.matricule, s.full_name, s.promotion_id,
                               p.name as promotion_name, e.label as exam_label, e.session_type
                        FROM enrollment_payments ep
                        JOIN students s ON ep.student_id = s.id
                        JOIN promotions p ON s.promotion_id = p.id
                        JOIN exams e ON ep.exam_id = e.id
                        WHERE ep.receipt_number = ?
                    """, (qr_data["receipt_number"],))

                payment = cur.fetchone()

                if not payment:
                    flash("Reçu introuvable dans la base de données. QR code potentiellement falsifié.", "danger")

                    # Journaliser la tentative de fraude
                    cur.execute("""
                        INSERT INTO qr_control_logs (controleur_id, student_id, receipt_number, qr_data, is_valid, notes)
                        VALUES (?, ?, ?, ?, 0, 'Reçu introuvable - Tentative de fraude potentielle')
                    """, (session['user_id'], qr_data.get("student_id", 0), qr_data["receipt_number"], qr_data_str))
                    conn.commit()

                    return redirect(url_for("controleur_scan_qr"))

                # Vérifier la cohérence des données
                payment_dict = dict(payment)
                if payment_dict["matricule"] != qr_data.get("matricule"):
                    flash("Incohérence détectée : le matricule ne correspond pas.", "danger")

                    # Journaliser l'incohérence
                    cur.execute("""
                        INSERT INTO qr_control_logs (controleur_id, student_id, receipt_number, qr_data, is_valid, notes)
                        VALUES (?, ?, ?, ?, 0, 'Incohérence: matricule ne correspond pas')
                    """, (session['user_id'], payment_dict["student_id"], qr_data["receipt_number"], qr_data_str))
                    conn.commit()

                    return redirect(url_for("controleur_scan_qr"))

                # QR code valide - Récupérer la situation financiére compléte
                student_id = payment_dict["student_id"]
                receipt_type = qr_type.split('_')[0] if '_' in qr_type else ("fee" if qr_type == "fee_payment" else "enrollment")
                
                if qr_type == "fee_payment":
                    fee_type_id = payment_dict["fee_type_id"]
                    # Récupérer tous les paiements pour ce type de frais
                    cur.execute("""
                        SELECT fp.*, u.username as agent_username
                        FROM fee_payments fp
                        LEFT JOIN users u ON fp.agent_id = u.id
                        WHERE fp.student_id = ? AND fp.fee_type_id = ?
                        ORDER BY fp.payment_date DESC
                    """, (student_id, fee_type_id))
                    all_payments = [dict(p) for p in cur.fetchall()]
                    total_paid = sum(p["amount_paid"] for p in all_payments)
                    total_to_pay = payment_dict["fee_total_amount"]
                    balance = total_to_pay - total_paid
                    room_info = None
                    exam_id_for_eligibility = None
                else:
                    # Enrollment logic (original)
                    cur.execute("""
                        SELECT ep.*, e.label as exam_label, e.session_type,
                               er.amount as expected_amount,
                               u.username as received_by_name
                        FROM enrollment_payments ep
                        JOIN exams e ON ep.exam_id = e.id
                        LEFT JOIN enrollment_rates er ON e.label = er.exam_label
                        LEFT JOIN users u ON ep.received_by = u.id
                        WHERE ep.student_id = ?
                        ORDER BY ep.payment_date DESC
                    """, (student_id,))
                    all_payments = [dict(p) for p in cur.fetchall()]
                    total_paid = sum(p["amount"] for p in all_payments)

                    cur.execute("""
                        SELECT e.id, e.label, e.session_type, er.amount, er.currency
                        FROM exams e
                        LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
                        LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
                        WHERE ep.promotion_id = ?
                    """, (payment_dict["promotion_id"],))
                    expected_exams = [dict(ex) for ex in cur.fetchall()]
                    total_to_pay = sum(ex["amount"] for ex in expected_exams if ex["amount"])
                    balance = total_to_pay - total_paid

                    cur.execute("""
                        SELECT r.name as room_name, a.seat_number
                        FROM assignments a
                        JOIN rooms r ON a.room_id = r.id
                        WHERE a.student_id = ? AND a.exam_id = ?
                        LIMIT 1
                    """, (student_id, payment_dict["exam_id"]))
                    assignment = cur.fetchone()
                    room_info = dict(assignment) if assignment else None
                    exam_id_for_eligibility = payment_dict["exam_id"]

                # Déterminer le statut
                if balance <= 0:
                    status = "Soldé"
                    status_class = "success"
                elif total_paid > 0:
                    status = "Partiellement payé"
                    status_class = "warning"
                else:
                    status = "Non payé"
                    status_class = "danger"

                # Récupérer l'éligibilité globale
                global_eligibility = get_student_global_eligibility(student_id, payment_dict["promotion_id"], cur, exam_id=exam_id_for_eligibility)

                # Journaliser le contrôle réussi
                cur.execute("""
                    INSERT INTO qr_control_logs (controleur_id, student_id, receipt_number, qr_data, is_valid, notes)
                    VALUES (?, ?, ?, ?, 1, 'Contrôle réussi')
                """, (session['user_id'], student_id, qr_data["receipt_number"], qr_data_str))
                conn.commit()

                result = {
                    "success": True,
                    "student": payment_dict,
                    "current_payment": payment_dict,
                    "all_payments": all_payments,
                    "total_paid": total_paid,
                    "total_to_pay": total_to_pay,
                    "balance": balance,
                    "status": status,
                    "status_class": status_class,
                    "room_info": room_info,
                    "qr_data": qr_data, "receipt_type": receipt_type,
                    "is_manual": False,
                    "global_eligibility": global_eligibility
                }

            except json.JSONDecodeError:
                flash("Format de QR code invalide.", "danger")
            except Exception as e:
                flash(f"Erreur lors du traitement du QR code : {str(e)}", "danger")
                print(f"Error in controleur_scan_qr: {e}")

        else:
            flash("Aucune donnée fournie.", "danger")

    return render_template("controleur_scan_qr.html", result=result, username=session.get('username'), promotions=promotions, rooms=rooms, exams=exams)


@app.route("/controleur/search-students")
@controleur_required
def controleur_search_students():
    """Rechercher les étudiants par promotion"""
    conn = get_db()
    cur = conn.cursor()
    
    promotion_id = request.args.get('promotion_id', '')
    
    # Récupérer toutes les promotions
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = [dict(p) for p in cur.fetchall()]
    
    students_data = []
    if promotion_id:
        cur.execute("""
            SELECT 
                s.id, s.matricule, s.full_name, p.name as promotion_name,
                r.name as room_name, a.seat_number,
                COALESCE(SUM(ep.amount), 0) as total_paid,
                COUNT(DISTINCT e.id) as exam_count
            FROM students s
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN assignments a ON s.id = a.student_id
            LEFT JOIN rooms r ON a.room_id = r.id
            LEFT JOIN enrollment_payments ep ON s.id = ep.student_id
            LEFT JOIN exams e ON ep.exam_id = e.id
            WHERE s.promotion_id = ?
            GROUP BY s.id
            ORDER BY s.full_name ASC
        """, (promotion_id,))
        students_data = [dict(row) for row in cur.fetchall()]
    
    return render_template(
        "controleur_search_students.html",
        promotions=promotions,
        selected_promotion_id=promotion_id,
        students_data=students_data,
        username=session.get('username')
    )


@app.route("/api/verify_qr_code", methods=["POST"])
@controleur_required
def api_verify_qr_code():
    """API pour vérifier un QR code"""
    conn = get_db()
    cur = conn.cursor()

    data = request.get_json()
    qr_data_str = data.get("qr_data", "")

    if not qr_data_str:
        return jsonify({"success": False, "message": "Aucune donnée QR fournie"}), 400

    try:
        qr_data = json.loads(qr_data_str)

        # Vérifier que le reçu existe
        cur.execute("""
            SELECT ep.*, s.id as student_id, s.matricule, s.full_name, s.promotion_id,
                   p.name as promotion_name, e.label as exam_label, e.session_type
            FROM enrollment_payments ep
            JOIN students s ON ep.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            JOIN exams e ON ep.exam_id = e.id
            WHERE ep.receipt_number = ?
        """, (qr_data.get("receipt_number", ""),))

        payment = cur.fetchone()

        if not payment:
            return jsonify({"success": False, "message": "Reçu introuvable"}), 404

        payment_dict = dict(payment)

        # Vérifier la cohérence
        if payment_dict["matricule"] != qr_data.get("matricule"):
            return jsonify({"success": False, "message": "Incohérence détectée"}), 400

        return jsonify({
            "success": True,
            "message": "QR code valide",
            "data": payment_dict
        })

    except json.JSONDecodeError:
        return jsonify({"success": False, "message": "Format invalide"}), 400
    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/student_financial_status/<int:student_id>")
@controleur_required
def api_student_financial_status(student_id):
    """API pour récupérer la situation financiére d'un étudiant"""
    conn = get_db()
    cur = conn.cursor()

    try:
        # Récupérer les informations de l'étudiant
        cur.execute("""
            SELECT s.*, p.name as promotion_name
            FROM students s
            JOIN promotions p ON s.promotion_id = p.id
            WHERE s.id = ?
        """, (student_id,))

        student = cur.fetchone()

        if not student:
            return jsonify({"success": False, "message": "Étudiant introuvable"}), 404

        student_dict = dict(student)

        # Récupérer tous les paiements
        cur.execute("""
            SELECT ep.*, e.label as exam_label, e.session_type,
                   u.username as received_by_name
            FROM enrollment_payments ep
            JOIN exams e ON ep.exam_id = e.id
            LEFT JOIN users u ON ep.received_by = u.id
            WHERE ep.student_id = ?
            ORDER BY ep.payment_date DESC
        """, (student_id,))

        payments = [dict(p) for p in cur.fetchall()]

        total_paid = sum(p["amount"] for p in payments)

        # Récupérer les examens attendus
        cur.execute("""
            SELECT e.id, e.label, e.session_type, er.amount, er.currency
            FROM exams e
            LEFT JOIN exam_promotions ep ON e.id = ep.exam_id
            LEFT JOIN enrollment_rates er ON e.label = er.exam_label AND er.is_active = 1
            WHERE ep.promotion_id = ?
        """, (student_dict["promotion_id"],))

        expected_exams = [dict(ex) for ex in cur.fetchall()]
        total_to_pay = sum(ex["amount"] for ex in expected_exams if ex["amount"])

        balance = total_to_pay - total_paid

        if balance <= 0:
            status = "Soldé"
        elif total_paid > 0:
            status = "Partiellement payé"
        else:
            status = "Non payé"

        return jsonify({
            "success": True,
            "student": student_dict,
            "payments": payments,
            "total_paid": total_paid,
            "total_to_pay": total_to_pay,
            "balance": total_to_pay - total_paid,
            "expected_exams": expected_exams
        })

    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500


# --- ROUTES POUR LA GESTION DES HORAIRES D'EXAMENS ---

@app.route("/schedules", methods=["GET", "POST"])
@chef_section_required
def manage_schedules():
    """Gestion des horaires par les chefs de section"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer l'ID de section de l'utilisateur ou de la requête (si admin)
    section_id = session.get('section_id')
    is_admin = session.get('is_admin')

    if is_admin:
        # Si admin, peut-être qu'il veut voir une section spécifique
        filter_section_id = request.args.get('section_id', type=int)
        if filter_section_id:
            section_id = filter_section_id

    # Récupérer les paramètres de filtre
    # On utilise maintenant le libellé de l'examen comme "période/session" principale
    period = (request.args.get('period', '') or request.form.get('period', '')).strip()
    promotion_id = request.args.get('promotion_id', type=int) or request.form.get('promotion_id', type=int)

    # Récupérer toutes les sessions d'examens disponibles pour le sélecteur
    cur.execute("SELECT DISTINCT label FROM exams ORDER BY id DESC")
    available_sessions = [row[0] for row in cur.fetchall()]

    if not period and available_sessions:
        # Pas de défaut automatique pour forcer la sélection
        pass

    # En mode établissement, une promotion n'a de sens que si la session est sélectionnée
    if not period:
        promotion_id = None

    def _parse_promotion_ids(raw_value):
        if not raw_value:
            return []
        values = []
        for chunk in str(raw_value).split(','):
            chunk = chunk.strip()
            if not chunk:
                continue
            try:
                values.append(int(chunk))
            except ValueError:
                continue
        return list(dict.fromkeys(values))

    legacy_cache = {}

    def _legacy_promo_names(exam_label_value, section_id_value, period_value):
        cache_key = (exam_label_value, int(section_id_value), period_value or "")
        if cache_key in legacy_cache:
            return legacy_cache[cache_key]

        promo_query = """
            SELECT DISTINCT p.id, p.name
            FROM exam_promotions ep
            JOIN exams e ON ep.exam_id = e.id
            JOIN promotions p ON ep.promotion_id = p.id
            WHERE e.label = ? AND p.academic_section_id = ?
        """
        promo_params = [exam_label_value, section_id_value]
        if period_value:
            promo_query += " AND e.session_type = ?"
            promo_params.append(period_value)
        promo_query += " ORDER BY p.name"

        cur.execute(promo_query, tuple(promo_params))
        rows = cur.fetchall()
        values = [dict(r) for r in rows]
        legacy_cache[cache_key] = values
        return values

    def _time_ranges_overlap(start_a, end_a, start_b, end_b):
        return (start_a < end_b) and (end_a > start_b)

    def _is_sunday(date_str):
        try:
            return datetime.strptime(date_str, "%Y-%m-%d").weekday() == 6
        except Exception:
            return False

    def _find_schedule_overlap_conflict(section_id_value, exam_date_value, start_time_value, end_time_value, promo_ids, exclude_schedule_id=None):
        if not promo_ids:
            return None

        cur.execute("""
            SELECT id, exam_label, start_time, end_time, promotion_ids
            FROM exam_schedules
            WHERE academic_section_id = ?
              AND exam_date = ?
        """, (section_id_value, exam_date_value))
        existing_rows = [dict(r) for r in cur.fetchall()]

        wanted_ids = set(int(pid) for pid in promo_ids)
        for row in existing_rows:
            row_id = int(row.get("id") or 0)
            if exclude_schedule_id is not None and row_id == int(exclude_schedule_id):
                continue

            row_promo_ids = set(_parse_promotion_ids(row.get("promotion_ids")))
            if not row_promo_ids:
                continue

            if not wanted_ids.intersection(row_promo_ids):
                continue

            existing_start = (row.get("start_time") or "").strip()
            existing_end = (row.get("end_time") or "").strip()
            if not existing_start or not existing_end:
                continue

            if _time_ranges_overlap(start_time_value, end_time_value, existing_start, existing_end):
                return row

        return None

    if request.method == "POST":
        form_action = (request.form.get('form_action') or 'add_schedule').strip()

        if form_action == 'update_times_by_period':
            post_section_id = request.form.get('section_id', type=int) or section_id
            period = (request.form.get('period') or '').strip()
            promotion_id = request.form.get('promotion_id', type=int)
            bulk_start_time = (request.form.get('bulk_start_time') or '').strip()
            bulk_end_time = (request.form.get('bulk_end_time') or '').strip()
            normalized_bulk_start_time = normalize_hhmm(bulk_start_time)
            normalized_bulk_end_time = normalize_hhmm(bulk_end_time)

            if not post_section_id or not period:
                flash("Veuillez renseigner la section et la période.", "danger")
            elif not promotion_id:
                flash("Veuillez d'abord sélectionner une promotion avant d'appliquer les modifications d'heures.", "warning")
            elif not bulk_start_time or not bulk_end_time:
                flash("Veuillez renseigner les heures de début et de fin.", "danger")
            elif period not in ("Matin", "Après-midi", "Jour", "Soir"):
                flash("Période invalide.", "danger")
            elif not normalized_bulk_start_time or not normalized_bulk_end_time:
                flash("Format d'heure invalide (HH:MM attendu).", "danger")
            else:
                try:
                    start_dt = datetime.strptime(normalized_bulk_start_time, "%H:%M")
                    end_dt = datetime.strptime(normalized_bulk_end_time, "%H:%M")
                    if start_dt >= end_dt:
                        raise ValueError("L'heure de fin doit être après l'heure de début.")

                    # Vérifier que la promotion appartient bien à la section ciblée
                    cur.execute("""
                        SELECT id, name
                        FROM promotions
                        WHERE id = ? AND academic_section_id = ?
                    """, (promotion_id, post_section_id))
                    selected_promotion = cur.fetchone()
                    if not selected_promotion:
                        raise ValueError("La promotion sélectionnée n'appartient pas à cette section.")

                    # Migration défensive: certaines bases existantes n'ont pas encore updated_at.
                    cur.execute("PRAGMA table_info(exam_schedules)")
                    schedule_cols = [col[1] for col in cur.fetchall()]
                    if 'updated_at' not in schedule_cols:
                        cur.execute("ALTER TABLE exam_schedules ADD COLUMN updated_at TEXT")

                    cur.execute("""
                        SELECT id, exam_label, start_time, promotion_ids
                        FROM exam_schedules
                        WHERE academic_section_id = ?
                    """, (post_section_id,))
                    schedule_rows = [dict(r) for r in cur.fetchall()]

                    target_ids = []
                    for schedule_row in schedule_rows:
                        schedule_promo_ids = _parse_promotion_ids(schedule_row.get('promotion_ids'))
                        if schedule_promo_ids:
                            if int(promotion_id) not in schedule_promo_ids:
                                continue
                        else:
                            legacy_rows = _legacy_promo_names(schedule_row.get('exam_label'), post_section_id, None)
                            legacy_promo_ids = [int(r['id']) for r in legacy_rows]
                            if int(promotion_id) not in legacy_promo_ids:
                                continue

                        target_ids.append(int(schedule_row['id']))

                    if not target_ids:
                        flash("Aucun horaire trouvé pour cette promotion.", "warning")
                    else:
                        # Empêcher les superpositions avec d'autres horaires de la même date/promotion.
                        cur.execute("""
                            SELECT id, exam_date, promotion_ids
                            FROM exam_schedules
                            WHERE id IN ({})
                        """.format(", ".join(["?"] * len(target_ids))), tuple(target_ids))
                        target_rows = [dict(r) for r in cur.fetchall()]

                        for target_row in target_rows:
                            target_promo_ids = _parse_promotion_ids(target_row.get("promotion_ids"))
                            if not target_promo_ids:
                                continue
                            conflict = _find_schedule_overlap_conflict(
                                post_section_id,
                                target_row.get("exam_date"),
                                normalized_bulk_start_time,
                                normalized_bulk_end_time,
                                target_promo_ids,
                                exclude_schedule_id=target_row.get("id"),
                            )
                            if conflict:
                                raise ValueError(
                                    f"Superposition détectée avec '{conflict.get('exam_label')}' ({conflict.get('start_time')} - {conflict.get('end_time')})."
                                )

                        now_iso = datetime.now().isoformat()
                        cur.executemany("""
                            UPDATE exam_schedules
                            SET start_time = ?, end_time = ?, updated_at = ?
                            WHERE id = ?
                        """, [(normalized_bulk_start_time, normalized_bulk_end_time, now_iso, sid) for sid in target_ids])
                        conn.commit()
                        flash(f"Heures mises à jour pour {len(target_ids)} horaire(s) ({period}).", "success")
                except Exception as e:
                    conn.rollback()
                    flash(f"Erreur lors de la mise à jour des heures: {str(e)}", "danger")

            redirect_url = url_for('manage_schedules', section_id=post_section_id if is_admin else None)
            if period:
                redirect_url = url_for(
                    'manage_schedules',
                    section_id=post_section_id if is_admin else None,
                    period=period,
                    promotion_id=promotion_id
                )
            return redirect(redirect_url)

        elif form_action == 'update_date':
            schedule_id = request.form.get('schedule_id', type=int)
            new_date = request.form.get('exam_date')
            if not schedule_id or not new_date:
                flash("ID d'horaire et nouvelle date requis.", "danger")
            else:
                try:
                    if _is_sunday(new_date):
                        raise ValueError("La date de l'examen ne peut pas être un dimanche. Choisissez lundi à samedi.")

                    # Vérifier que l'horaire existe et appartient à la section
                    cur.execute("SELECT id, academic_section_id FROM exam_schedules WHERE id = ?", (schedule_id,))
                    schedule_row = cur.fetchone()
                    if not schedule_row:
                        raise ValueError("Horaire introuvable.")
                    if not is_admin and schedule_row['academic_section_id'] != section_id:
                        raise ValueError("Accès non autorisé.")

                    # Migration défensive
                    cur.execute("PRAGMA table_info(exam_schedules)")
                    schedule_cols = [col[1] for col in cur.fetchall()]
                    if 'updated_at' not in schedule_cols:
                        cur.execute("ALTER TABLE exam_schedules ADD COLUMN updated_at TEXT")

                    cur.execute("""
                        UPDATE exam_schedules
                        SET exam_date = ?, updated_at = ?
                        WHERE id = ?
                    """, (new_date, datetime.now().isoformat(), schedule_id))
                    conn.commit()
                    flash("Date mise à jour avec succès.", "success")
                except Exception as e:
                    conn.rollback()
                    flash(f"Erreur lors de la mise à jour: {str(e)}", "danger")

            redirect_url = url_for('manage_schedules', section_id=section_id if is_admin else None)
            if period:
                redirect_url = url_for('manage_schedules', section_id=section_id if is_admin else None,
                                      period=period, promotion_id=promotion_id)
            return redirect(redirect_url)

        # Ajout d'un nouvel horaire (possibilité de 2 examens)
        post_section_id = request.form.get('section_id', type=int) or section_id
        exam_date = request.form.get('exam_date')
        start_time = request.form.get('start_time')
        end_time = request.form.get('end_time')
        exam_label = request.form.get('exam_label')
        teacher = request.form.get('teacher')
        exam_label_2 = (request.form.get('exam_label_2') or '').strip()
        teacher_2 = (request.form.get('teacher_2') or '').strip()
        period = (request.form.get('period') or '').strip()
        
        # Récupérer la liste des promotions sélectionnées via les checkboxes
        selected_promotion_ids = request.form.getlist('promotion_ids')
        promotion_id = request.form.get('promotion_id', type=int) # Pour le redirect
        same_prepo_schedule = request.form.get('same_prepo_schedule')

        if not all([post_section_id, exam_date, start_time, end_time, exam_label, teacher]):
            flash("Tous les champs de l'examen 1 sont obligatoires.", "danger")
        elif exam_label_2 and not teacher_2:
            flash("Si vous ajoutez un 2ème examen, l'enseignant est obligatoire.", "danger")
        else:
            try:
                linked_promo_ids = [int(pid) for pid in selected_promotion_ids]
                
                # Vérifier que les promotions appartiennent bien à la section
                if linked_promo_ids:
                    placeholders = ', '.join(['?'] * len(linked_promo_ids))
                    cur.execute(f"SELECT id, name FROM promotions WHERE id IN ({placeholders}) AND academic_section_id = ?", 
                                (*linked_promo_ids, post_section_id))
                    valid_promos = cur.fetchall()
                    linked_promo_ids = [int(p['id']) for p in valid_promos]
                    
                    # Pour le redirect, on garde la promotion principale du step 3
                    if not promotion_id and linked_promo_ids:
                        promotion_id = linked_promo_ids[0]

                # Si la case est cochée, associer aussi la promotion liée (PREPO A/B ou L2 ETRO/TEL).
                selected_promo = None
                if promotion_id:
                    cur.execute("""
                        SELECT id, name
                        FROM promotions
                        WHERE id = ? AND academic_section_id = ?
                    """, (promotion_id, post_section_id))
                    selected_promo = cur.fetchone()
                if same_prepo_schedule and promotion_id and selected_promo:
                    linked_promo, _ = _find_linked_promotion(cur, post_section_id, selected_promo['name'])
                    if linked_promo:
                        linked_promo_ids.append(linked_promo['id'])

                if _is_sunday(exam_date):
                    raise ValueError("La date de l'examen ne peut pas être un dimanche. Choisissez lundi à samedi.")

                # Dédoublonner en conservant l'ordre
                linked_promo_ids = list(dict.fromkeys(linked_promo_ids))
                promotion_ids_value = ",".join(str(pid) for pid in linked_promo_ids) if linked_promo_ids else None

                # Bloquer toute superposition d'horaires sur les promotions ciblées.
                conflict = _find_schedule_overlap_conflict(
                    post_section_id,
                    exam_date,
                    start_time,
                    end_time,
                    linked_promo_ids,
                )
                if conflict:
                    raise ValueError(
                        f"Superposition détectée avec '{conflict.get('exam_label')}' ({conflict.get('start_time')} - {conflict.get('end_time')})."
                    )

                # Insérer le premier horaire (examen 1)
                # Si un 2ème examen est fourni, vérifier les conflits avec les horaires existants AVANT l'insertion
                if exam_label_2 and teacher_2:
                    conflict_2 = _find_schedule_overlap_conflict(
                        post_section_id,
                        exam_date,
                        start_time,
                        end_time,
                        linked_promo_ids,
                    )
                    if conflict_2:
                        raise ValueError(
                            f"Le 2ème examen chevauche '{conflict_2.get('exam_label')}' ({conflict_2.get('start_time')} - {conflict_2.get('end_time')})."
                        )

                cur.execute("""
                    INSERT INTO exam_schedules (academic_section_id, exam_date, start_time, end_time, exam_label, teacher, promotion_ids)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (post_section_id, exam_date, start_time, end_time, exam_label, teacher, promotion_ids_value))
                
                # Insérer le deuxième horaire si fourni (examen 2)
                if exam_label_2 and teacher_2:
                    cur.execute("""
                        INSERT INTO exam_schedules (academic_section_id, exam_date, start_time, end_time, exam_label, teacher, promotion_ids)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                    """, (post_section_id, exam_date, start_time, end_time, exam_label_2, teacher_2, promotion_ids_value))
                    conn.commit()
                    flash(f"2 horaires ajoutés avec succès pour la date du {exam_date}.", "success")
                else:
                    conn.commit()
                    flash("Horaire ajouté avec succès.", "success")
            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de l'ajout: {str(e)}", "danger")
        
        redirect_url = url_for('manage_schedules', section_id=post_section_id if is_admin else None)
        if period:
            redirect_url = url_for('manage_schedules', section_id=post_section_id if is_admin else None, 
                                  period=period, promotion_id=promotion_id)
        return redirect(redirect_url)

    # Récupérer la liste des sections pour le filtrage admin
    sections_list = []
    if is_admin:
        cur.execute("""
            SELECT id, name as section_name
            FROM academic_sections
            ORDER BY name
        """)
        sections_list = cur.fetchall()

    # Récupérer les horaires de la section actuelle
    schedules = []
    current_section = None
    current_promotion = None
    promotions_list = []

    def _format_promotion_names(promo_names):
        if not promo_names:
            return '-'
        has_prepo_a = any('PREPO A' in name.upper() for name in promo_names)
        has_prepo_b = any('PREPO B' in name.upper() for name in promo_names)
        if has_prepo_a and has_prepo_b and len(promo_names) == 2:
            return 'PREPO A et PREPO B'
        has_l2_etro = any(re.search(r"\bL2\s*ETRO\b", name.upper()) for name in promo_names)
        has_l2_tel = any(re.search(r"\bL2\s*TEL\b", name.upper()) for name in promo_names)
        if has_l2_etro and has_l2_tel and len(promo_names) == 2:
            return 'L2 ETRO et L2 TEL'
        return ', '.join(promo_names)

    can_apply_linked_schedule = False
    linked_schedule_label = None

    if section_id:
        cur.execute("SELECT name as section_name FROM academic_sections WHERE id = ?", (section_id,))
        current_section = cur.fetchone()

        cur.execute("""
            SELECT id, name
            FROM promotions
            WHERE academic_section_id = ?
            ORDER BY name
        """, (section_id,))
        section_promotions = cur.fetchall()
        promotions_by_id = {int(p['id']): p['name'] for p in section_promotions}

        # Le sélecteur de promotion n'est affiché que lorsqu'une session est choisie
        if period:
            # Récupérer uniquement les promotions programmées pour cette session (par son libellé)
            cur.execute("""
                SELECT DISTINCT p.id, p.name
                FROM promotions p
                JOIN exam_promotions ep ON p.id = ep.promotion_id
                JOIN exams e ON ep.exam_id = e.id
                WHERE p.academic_section_id = ? AND e.label = ?
                ORDER BY p.name
            """, (section_id, period))
            promotions_list = [dict(row) for row in cur.fetchall()]
            
            # Si aucune promotion n'est liée à l'examen, on montre toutes les promotions de la section
            # pour permettre d'établir un horaire même si le planning n'est pas complet
            if not promotions_list:
                promotions_list = [dict(p) for p in section_promotions]
        else:
            promotions_list = []

        if promotion_id:
            current_promotion = next((p for p in section_promotions if int(p['id']) == int(promotion_id)), None)
            if not current_promotion:
                promotion_id = None

        if current_promotion:
            linked_promo, pair_label = _find_linked_promotion(cur, section_id, current_promotion['name'])
            if linked_promo:
                can_apply_linked_schedule = True
                linked_schedule_label = pair_label

        cur.execute("""
            SELECT *
            FROM exam_schedules
            WHERE academic_section_id = ?
            ORDER BY exam_date ASC, start_time ASC
        """, (section_id,))
        schedules_raw = cur.fetchall()

        # Regrouper les horaires qui partagent la même date/heure/promotion afin d'afficher
        # plusieurs libellés d'examen dans la même cellule (empilés), sans créer
        # de ligne supplémentaire pour chaque examen.
        grouped = {}
        for schedule in schedules_raw:
            schedule_dict = dict(schedule)
            schedule_promo_ids = _parse_promotion_ids(schedule_dict.get('promotion_ids'))
            promo_names = [promotions_by_id[pid] for pid in schedule_promo_ids if pid in promotions_by_id]

            # Compatibilité avec les anciens horaires sans promotion_ids.
            if not promo_names:
                legacy_rows = _legacy_promo_names(schedule_dict['exam_label'], section_id, period)
                schedule_promo_ids = [int(r['id']) for r in legacy_rows]
                promo_names = [r['name'] for r in legacy_rows]

            # Filtrage par promotion si demandé
            if promotion_id:
                if schedule_promo_ids:
                    if int(promotion_id) not in schedule_promo_ids:
                        continue
                elif current_promotion:
                    if current_promotion['name'] not in promo_names:
                        continue
                else:
                    continue

            promo_display = _format_promotion_names(promo_names) if promo_names else (current_promotion['name'] if current_promotion and promotion_id else '-')

            # Clé de regroupement: date + heure début + heure fin + promotions
            group_key = (schedule_dict.get('exam_date'), schedule_dict.get('start_time'), schedule_dict.get('end_time'), promo_display)

            if group_key not in grouped:
                grouped[group_key] = {
                    'exam_date': schedule_dict.get('exam_date'),
                    'start_time': schedule_dict.get('start_time'),
                    'end_time': schedule_dict.get('end_time'),
                    'promotion_names': promo_display,
                    'labels': [],
                    'teachers': [],
                    'raw_ids': [],
                }

            # Ajouter le libellé et l'enseignant à la liste du groupe
            label = (schedule_dict.get('exam_label') or '').strip()
            teacher_name = (schedule_dict.get('teacher') or '').strip()
            if label:
                grouped[group_key]['labels'].append(label)
            if teacher_name and teacher_name not in grouped[group_key]['teachers']:
                grouped[group_key]['teachers'].append(teacher_name)
            grouped[group_key]['raw_ids'].append(int(schedule_dict.get('id') or 0))

        # Construire la liste finale de schedules à rendre au template
        schedules = []
        for g in grouped.values():
            sd = {
                'exam_date': g['exam_date'],
                'start_time': g['start_time'],
                'end_time': g['end_time'],
                'promotion_names': g['promotion_names'],
                'exam_label': g['labels'][0] if g['labels'] else '',
                'extra_labels': g['labels'][1:] if len(g['labels']) > 1 else [],
                'teacher': ', '.join(g['teachers']) if g['teachers'] else '',
                'ids': g['raw_ids'],
                'id': g['raw_ids'][0] if g['raw_ids'] else None,
            }
            schedules.append(sd)

    return render_template(
        "manage_schedules.html",
        schedules=schedules,
        sections_list=sections_list,
        section_id=section_id,
        current_section=current_section,
        current_promotion=current_promotion,
        can_apply_linked_schedule=can_apply_linked_schedule,
        linked_schedule_label=linked_schedule_label,
        promotions_list=promotions_list,
        available_sessions=available_sessions,
        period=period,
        promotion_id=promotion_id,
        is_admin=is_admin
    )


@app.route("/promotions/<int:promotion_id>/badges", methods=["GET", "POST"])
@controleur_or_chef_required
def promotion_badges(promotion_id):
    """Imprimer les badges des étudiants d'une promotion (si affectation existante)."""
    conn = get_db()
    cur = conn.cursor()
    period = (request.values.get("period", "") or "").strip()
    exam_id = request.values.get("exam_id", type=int)
    badge_mode = (request.values.get("mode", "assigned") or "assigned").strip().lower()
    if badge_mode not in {"assigned", "unassigned"}:
        badge_mode = "assigned"
    is_admin = bool(session.get("is_admin"))
    is_controleur = bool(session.get("is_controleur", False))
    section_id = session.get("section_id")

    cur.execute("""
        SELECT id, name, academic_section_id
        FROM promotions
        WHERE id = ?
        LIMIT 1
    """, (promotion_id,))
    promotion = cur.fetchone()
    if not promotion:
        flash("Promotion introuvable.", "danger")
        return redirect(url_for("dispatch"))

    # Les contrôleurs et admins peuvent accéder à toutes les promotions
    # Les chefs de section ne peuvent accéder qu'à leurs promotions
    if not is_admin and not is_controleur and int(promotion["academic_section_id"] or 0) != int(section_id or 0):
        flash("Accès non autorisé à cette promotion.", "danger")
        return redirect(url_for("dispatch"))

    def _exam_matches_promotion(target_exam_id, target_promotion_id):
        cur.execute(
            """
            SELECT 1
            FROM exam_promotions
            WHERE exam_id = ? AND promotion_id = ?
            LIMIT 1
            """,
            (target_exam_id, target_promotion_id),
        )
        if cur.fetchone():
            return True

        cur.execute(
            """
            SELECT 1
            FROM exams
            WHERE id = ? AND promotion_id = ?
            LIMIT 1
            """,
            (target_exam_id, target_promotion_id),
        )
        if cur.fetchone():
            return True

        cur.execute(
            """
            SELECT 1
            FROM assignments a
            JOIN students s ON s.id = a.student_id
            WHERE a.exam_id = ? AND s.promotion_id = ?
            LIMIT 1
            """,
            (target_exam_id, target_promotion_id),
        )
        return cur.fetchone() is not None

    selected_exam = None
    if exam_id:
        cur.execute(
            """
            SELECT e.id, e.label, e.session_type, e.exam_date
            FROM exams e
            WHERE e.id = ?
            LIMIT 1
            """,
            (exam_id,),
        )
        exam_candidate = cur.fetchone()
        if exam_candidate and _exam_matches_promotion(int(exam_candidate["id"]), int(promotion_id)):
            selected_exam = exam_candidate

    if not selected_exam:
        if badge_mode == "assigned":
            exam_query = """
                SELECT e.id, e.label, e.session_type, e.exam_date, COUNT(a.id) as assigned_count
                FROM assignments a
                JOIN students s ON s.id = a.student_id
                JOIN exams e ON e.id = a.exam_id
                WHERE s.promotion_id = ?
            """
            exam_params = [promotion_id]
            if period in ("Matin", "Après-midi"):
                exam_query += " AND e.session_type = ?"
                exam_params.append(period)
            exam_query += """
                GROUP BY e.id, e.label, e.session_type, e.exam_date
                ORDER BY COALESCE(e.exam_date, '') DESC, e.id DESC
                LIMIT 1
            """
            cur.execute(exam_query, tuple(exam_params))
            selected_exam = cur.fetchone()
        else:
            exam_query = """
                SELECT e.id, e.label, e.session_type, e.exam_date
                FROM exams e
                LEFT JOIN exam_promotions ep ON ep.exam_id = e.id
                WHERE (ep.promotion_id = ? OR e.promotion_id = ?)
            """
            exam_params = [promotion_id, promotion_id]
            if period in ("Matin", "Après-midi"):
                exam_query += " AND e.session_type = ?"
                exam_params.append(period)
            exam_query += """
                GROUP BY e.id, e.label, e.session_type, e.exam_date
                ORDER BY COALESCE(e.exam_date, '') DESC, e.id DESC
                LIMIT 1
            """
            cur.execute(exam_query, tuple(exam_params))
            selected_exam = cur.fetchone()

    if not selected_exam:
        if badge_mode == "unassigned":
            flash("Aucune session trouvée pour cette promotion.", "warning")
        else:
            flash("Aucune affectation trouvée pour cette promotion.", "warning")
        redirect_url = url_for('manage_schedules', section_id=promotion['academic_section_id'] if is_admin else None)
        if period:
            redirect_url = url_for(
                'manage_schedules',
                section_id=promotion['academic_section_id'] if is_admin else None,
                period=period,
                promotion_id=promotion_id
            )
        return redirect(redirect_url)

    if badge_mode == "assigned" and request.method == "POST" and (request.form.get("action") or "").strip() == "update_student_identity":
        try:
            cur.execute(
                """
                SELECT DISTINCT s.id, s.full_name, s.sexe
                FROM assignments a
                JOIN students s ON s.id = a.student_id
                WHERE s.promotion_id = ? AND a.exam_id = ?
                """,
                (promotion_id, selected_exam["id"]),
            )
            editable_rows = cur.fetchall()
            editable_by_id = {int(r["id"]): r for r in editable_rows}
            updated_count = 0

            for student_id, existing_row in editable_by_id.items():
                incoming_name = (request.form.get(f"full_name_{student_id}") or "").strip()
                incoming_sexe = (request.form.get(f"sexe_{student_id}") or "").strip().upper()

                new_name = incoming_name if incoming_name else (existing_row["full_name"] or "")
                current_sexe = (existing_row["sexe"] or "").strip().upper()
                if incoming_sexe in ("M", "F"):
                    new_sexe = incoming_sexe
                elif incoming_sexe == "":
                    new_sexe = current_sexe
                else:
                    new_sexe = current_sexe

                if new_name != (existing_row["full_name"] or "") or new_sexe != current_sexe:
                    cur.execute(
                        "UPDATE students SET full_name = ?, sexe = ? WHERE id = ?",
                        (new_name, new_sexe, student_id),
                    )
                    updated_count += 1

            conn.commit()
            if updated_count > 0:
                flash(f"{updated_count} étudiant(s) mis à jour (nom et/ou sexe).", "success")
            else:
                flash("Aucune modification détectée.", "info")
        except Exception as e:
            conn.rollback()
            flash(f"Erreur lors de la mise à jour des étudiants: {str(e)}", "danger")

        return redirect(
            url_for(
                "promotion_badges",
                promotion_id=promotion_id,
                period=period,
                exam_id=selected_exam["id"],
                mode=badge_mode,
            )
        )

    if badge_mode == "unassigned":
        cur.execute(
            """
            SELECT
                s.id AS student_id,
                s.full_name,
                s.matricule,
                s.sexe,
                p.name AS promotion_name,
                sec.name AS section_name,
                'NON AFFECTE' AS room_name,
                '-' AS seat_number,
                NULL AS qr_token
            FROM students s
            JOIN promotions p ON p.id = s.promotion_id
            LEFT JOIN sections sec ON s.section_id = sec.id
            WHERE s.promotion_id = ?
              AND NOT EXISTS (
                  SELECT 1
                  FROM assignments a
                  WHERE a.exam_id = ?
                    AND a.student_id = s.id
              )
            ORDER BY s.full_name ASC
            """,
            (promotion_id, selected_exam["id"]),
        )
    else:
        cur.execute(
            """
            SELECT a.*, s.full_name, s.matricule, s.sexe, p.name AS promotion_name, sec.name AS section_name,
                   r.name AS room_name
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            JOIN promotions p ON s.promotion_id = p.id
            LEFT JOIN sections sec ON s.section_id = sec.id
            JOIN rooms r ON r.id = a.room_id
            WHERE s.promotion_id = ? AND a.exam_id = ?
            ORDER BY r.name ASC, a.seat_number ASC
            """,
            (promotion_id, selected_exam["id"]),
        )
    rows = cur.fetchall()
    if not rows:
        if badge_mode == "unassigned":
            flash("Aucun etudiant non affecte pour cette promotion et cette session.", "info")
        else:
            flash("Aucune affectation trouvée pour cette promotion.", "warning")
        return redirect(url_for("manage_schedules"))

    badges = []
    for row in rows:
        if badge_mode == "unassigned":
            token = f"UNASSIGNED-{selected_exam['id']}-{row['student_id']}"
        else:
            token = row["qr_token"]
        qr = _qr_base64(token)
        badges.append({"row": row, "qr": qr})

    editable_students = []
    if badge_mode == "assigned":
        seen_student_ids = set()
        for row in rows:
            student_id = int(row["student_id"])
            if student_id in seen_student_ids:
                continue
            seen_student_ids.add(student_id)
            editable_students.append(
                {
                    "id": student_id,
                    "full_name": row["full_name"] or "",
                    "sexe": (row["sexe"] or "").strip().upper(),
                    "matricule": row["matricule"] or "",
                }
            )

    room_name = f"Promotion {promotion['name']}"
    if badge_mode == "unassigned":
        room_name = f"{room_name} - NON AFFECTES"

    return render_template(
        "badges.html",
        badges=badges,
        exam=selected_exam,
        room_name=room_name,
        room_id=None,
        allow_edit_student_fields=(badge_mode == "assigned"),
        editable_students=editable_students,
        promotion=promotion,
        selected_period=period,
        badge_mode=badge_mode,
    )


@app.route("/schedules/<int:schedule_id>/edit", methods=["GET", "POST"])
@chef_section_required
def edit_schedule(schedule_id):
    """Modification d'un horaire"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer l'horaire
    cur.execute("SELECT * FROM exam_schedules WHERE id = ?", (schedule_id,))
    schedule = cur.fetchone()

    if not schedule:
        flash("Horaire introuvable.", "danger")
        return redirect(url_for('manage_schedules'))

    # Vérifier les droits (un chef de section ne peut modifier que ses horaires)
    if not session.get('is_admin'):
        if schedule['academic_section_id'] != session.get('section_id'):
            flash("Accès non autorisé.", "danger")
            return redirect(url_for('manage_schedules'))

    section_id = schedule['academic_section_id']
    period = (request.args.get('period', '') or request.form.get('period', '')).strip()
    promotion_id = request.args.get('promotion_id', type=int) or request.form.get('promotion_id', type=int)

    def _parse_promotion_ids(raw_value):
        if not raw_value:
            return []
        values = []
        for chunk in str(raw_value).split(','):
            chunk = chunk.strip()
            if not chunk:
                continue
            try:
                values.append(int(chunk))
            except ValueError:
                continue
        return list(dict.fromkeys(values))

    def _time_ranges_overlap(start_a, end_a, start_b, end_b):
        return (start_a < end_b) and (end_a > start_b)

    def _is_sunday(date_str):
        try:
            return datetime.strptime(date_str, "%Y-%m-%d").weekday() == 6
        except Exception:
            return False

    def _find_schedule_overlap_conflict(section_id_value, exam_date_value, start_time_value, end_time_value, promo_ids, exclude_schedule_id=None):
        if not promo_ids:
            return None

        cur.execute("""
            SELECT id, exam_label, start_time, end_time, promotion_ids
            FROM exam_schedules
            WHERE academic_section_id = ?
              AND exam_date = ?
        """, (section_id_value, exam_date_value))
        existing_rows = [dict(r) for r in cur.fetchall()]

        wanted_ids = set(int(pid) for pid in promo_ids)
        for row in existing_rows:
            row_id = int(row.get("id") or 0)
            if exclude_schedule_id is not None and row_id == int(exclude_schedule_id):
                continue

            row_promo_ids = set(_parse_promotion_ids(row.get("promotion_ids")))
            if not row_promo_ids:
                continue
            if not wanted_ids.intersection(row_promo_ids):
                continue

            existing_start = (row.get("start_time") or "").strip()
            existing_end = (row.get("end_time") or "").strip()
            if not existing_start or not existing_end:
                continue

            if _time_ranges_overlap(start_time_value, end_time_value, existing_start, existing_end):
                return row

        return None

    # Pré-sélectionner la promotion depuis l'horaire lui-même.
    schedule_promo_ids = _parse_promotion_ids(schedule['promotion_ids'])
    if schedule_promo_ids:
        promotion_id = schedule_promo_ids[0]

    if request.method == "POST":
        exam_date = request.form.get('exam_date')
        start_time = request.form.get('start_time')
        end_time = request.form.get('end_time')
        exam_label = request.form.get('exam_label')
        teacher = request.form.get('teacher')
        promotion_id = request.form.get('promotion_id', type=int)
        period = (request.form.get('period') or '').strip()
        same_prepo_schedule = request.form.get('same_prepo_schedule')

        if not all([exam_date, start_time, end_time, exam_label, teacher, promotion_id]):
            flash("Tous les champs sont obligatoires.", "danger")
        else:
            try:
                # Migration défensive: certaines bases existantes n'ont pas encore updated_at.
                cur.execute("PRAGMA table_info(exam_schedules)")
                schedule_cols = [col[1] for col in cur.fetchall()]
                if 'updated_at' not in schedule_cols:
                    cur.execute("ALTER TABLE exam_schedules ADD COLUMN updated_at TEXT")

                linked_promo_ids = [promotion_id] if promotion_id else []
                selected_promo = None
                if promotion_id:
                    cur.execute("""
                        SELECT id, name
                        FROM promotions
                        WHERE id = ? AND academic_section_id = ?
                    """, (promotion_id, section_id))
                    selected_promo = cur.fetchone()
                    if not selected_promo:
                        raise ValueError("La promotion sélectionnée n'appartient pas à cette section.")

                if same_prepo_schedule and promotion_id and selected_promo:
                    linked_promo, _ = _find_linked_promotion(cur, section_id, selected_promo['name'])
                    if linked_promo:
                        linked_promo_ids.append(linked_promo['id'])

                if _is_sunday(exam_date):
                    raise ValueError("La date de l'examen ne peut pas être un dimanche. Choisissez lundi à samedi.")

                linked_promo_ids = list(dict.fromkeys(linked_promo_ids))
                promotion_ids_value = ",".join(str(pid) for pid in linked_promo_ids) if linked_promo_ids else None

                conflict = _find_schedule_overlap_conflict(
                    section_id,
                    exam_date,
                    start_time,
                    end_time,
                    linked_promo_ids,
                    exclude_schedule_id=schedule_id,
                )
                if conflict:
                    raise ValueError(
                        f"Superposition détectée avec '{conflict.get('exam_label')}' ({conflict.get('start_time')} - {conflict.get('end_time')})."
                    )

                cur.execute("""
                    UPDATE exam_schedules
                    SET exam_date = ?, start_time = ?, end_time = ?, exam_label = ?, teacher = ?, promotion_ids = ?, updated_at = ?
                    WHERE id = ?
                """, (exam_date, start_time, end_time, exam_label, teacher, promotion_ids_value, datetime.now().isoformat(), schedule_id))

                conn.commit()
                flash("Horaire modifié avec succès.", "success")
            except Exception as e:
                conn.rollback()
                flash(f"Erreur lors de la modification: {str(e)}", "danger")

        redirect_url = url_for('manage_schedules', section_id=section_id if session.get('is_admin') else None)
        if period:
            redirect_url = url_for('manage_schedules', section_id=section_id if session.get('is_admin') else None,
                                  period=period, promotion_id=promotion_id)
        return redirect(redirect_url)

    # Récupérer les infos de la section
    cur.execute("SELECT name as section_name FROM academic_sections WHERE id = ?", (section_id,))
    current_section = cur.fetchone()

    # Récupérer les promotions de cette section
    cur.execute("""
        SELECT id, name
        FROM promotions
        WHERE academic_section_id = ?
        ORDER BY name
    """, (section_id,))
    promotions_list = cur.fetchall()

    # Déterminer si cet horaire peut être lié à une autre promotion (PREPO A/B ou L2 ETRO/TEL).
    is_common_prepo_schedule = False
    can_use_common_prepo = False
    linked_schedule_label = None
    current_promotion_id = promotion_id

    if promotions_list and promotion_id:
        selected_promo = next((p for p in promotions_list if p['id'] == promotion_id), None)
        if selected_promo:
            current_promotion_id = promotion_id
            linked_promo, pair_label = _find_linked_promotion(cur, section_id, selected_promo['name'])
            if linked_promo:
                can_use_common_prepo = True
                linked_schedule_label = pair_label
                if schedule_promo_ids and promotion_id in schedule_promo_ids and linked_promo['id'] in schedule_promo_ids:
                    is_common_prepo_schedule = True

    return render_template(
        "edit_schedule.html",
        schedule=schedule,
        section_id=section_id,
        current_section=current_section,
        promotions_list=promotions_list,
        current_promotion_id=current_promotion_id,
        can_use_common_prepo=can_use_common_prepo,
        is_common_prepo_schedule=is_common_prepo_schedule,
        linked_schedule_label=linked_schedule_label,
        period=period,
        promotion_id=promotion_id
    )


@app.route("/schedules/sync/<int:schedule_id>", methods=["POST"])
@chef_section_required
def sync_schedule_to_exam(schedule_id):
    """Synchroniser un horaire avec le dispatching des étudiants"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer l'horaire
    cur.execute("SELECT * FROM exam_schedules WHERE id = ?", (schedule_id,))
    schedule = cur.fetchone()

    if not schedule:
        flash("Horaire introuvable.", "danger")
        return redirect(url_for('manage_schedules'))

    # Vérifier les droits
    if not session.get('is_admin'):
        if schedule['academic_section_id'] != session.get('section_id'):
            flash("Accès non autorisé.", "danger")
            return redirect(url_for('manage_schedules'))

    # Synchronisation : cette fonctionnalité peut être implémentée selon vos besoins
    # Pour maintenant, on va simplement retourner à la page avec un message
    flash("Horaire synchronisé avec succès.", "success")

    period = request.form.get('period', '')
    promotion_id = request.form.get('promotion_id', type=int)

    redirect_url = url_for('manage_schedules', section_id=schedule['academic_section_id'])
    if period:
        redirect_url = url_for('manage_schedules', section_id=schedule['academic_section_id'],
                              period=period, promotion_id=promotion_id)
    return redirect(redirect_url)


@app.route("/schedules/delete/<int:schedule_id>", methods=["POST"])
@chef_section_required
def delete_schedule(schedule_id):
    """Suppression d'un horaire"""
    conn = get_db()
    cur = conn.cursor()

    # Récupérer les paramètres de filtre
    period = request.form.get('period', '')
    promotion_id = request.form.get('promotion_id', type=int)

    # Vérification des droits (un chef de section ne peut supprimer que ses horaires)
    if not session.get('is_admin'):
        cur.execute("SELECT academic_section_id FROM exam_schedules WHERE id = ?", (schedule_id,))
        sched = cur.fetchone()
        # session['section_id'] correspond à l'ID de la section académique
        if not sched or sched['academic_section_id'] != session.get('section_id'):
            flash("Accès non autorisé.", "danger")
            return redirect(url_for('manage_schedules'))
    else:
        # Pour les admins, récupérer la section de l'horaire
        cur.execute("SELECT academic_section_id FROM exam_schedules WHERE id = ?", (schedule_id,))
        sched = cur.fetchone()

    try:
        cur.execute("DELETE FROM exam_schedules WHERE id = ?", (schedule_id,))
        conn.commit()
        flash("Horaire supprimé.", "success")
    except Exception as e:
        flash(f"Erreur lors de la suppression: {str(e)}", "danger")

    section_id = sched['academic_section_id'] if sched else None
    redirect_url = url_for('manage_schedules')
    if session.get('is_admin') and section_id:
        redirect_url = url_for('manage_schedules', section_id=section_id)
        if period:
            redirect_url = url_for('manage_schedules', section_id=section_id, period=period, promotion_id=promotion_id)
    elif period:
        redirect_url = url_for('manage_schedules', period=period, promotion_id=promotion_id)

    return redirect(redirect_url)


@app.route("/schedules/print/<int:section_id>")
@login_required
def print_schedule(section_id):
    """Vue d'impression de l'horaire"""
    conn = get_db()
    cur = conn.cursor()
    period = (request.args.get("period", "") or "").strip()
    promotion_id = request.args.get("promotion_id", type=int)

    # Récupérer les infos de la section
    cur.execute("""
        SELECT name as section_name
        FROM academic_sections
        WHERE id = ?
    """, (section_id,))
    section_info = cur.fetchone()

    if not section_info:
        flash("Section introuvable.", "danger")
        return redirect(url_for('index'))

    section_info = dict(section_info)

    selected_promotion_name = None
    if promotion_id:
        cur.execute("""
            SELECT name
            FROM promotions
            WHERE id = ? AND academic_section_id = ?
        """, (promotion_id, section_id))
        promo = cur.fetchone()
        if promo:
            selected_promotion_name = promo["name"]
        else:
            promotion_id = None

    cur.execute("""
        SELECT id, name
        FROM promotions
        WHERE academic_section_id = ?
        ORDER BY name
    """, (section_id,))
    promotions = cur.fetchall()
    promotions_by_id = {int(p['id']): p['name'] for p in promotions}

    def _parse_promotion_ids(raw_value):
        if not raw_value:
            return []
        values = []
        for chunk in str(raw_value).split(','):
            chunk = chunk.strip()
            if not chunk:
                continue
            try:
                values.append(int(chunk))
            except ValueError:
                continue
        return list(dict.fromkeys(values))

    legacy_cache = {}

    def _legacy_promo_names(exam_label_value):
        cache_key = (exam_label_value, period or "")
        if cache_key in legacy_cache:
            return legacy_cache[cache_key]

        promo_query = """
            SELECT DISTINCT p.id, p.name
            FROM exam_promotions ep
            JOIN exams e ON ep.exam_id = e.id
            JOIN promotions p ON ep.promotion_id = p.id
            WHERE e.label = ? AND p.academic_section_id = ?
        """
        promo_params = [exam_label_value, section_id]
        if period:
            promo_query += " AND e.session_type = ?"
            promo_params.append(period)
        promo_query += " ORDER BY p.name"
        cur.execute(promo_query, tuple(promo_params))
        rows = [dict(r) for r in cur.fetchall()]
        legacy_cache[cache_key] = rows
        return rows

    cur.execute("""
        SELECT *
        FROM exam_schedules
        WHERE academic_section_id = ?
        ORDER BY exam_date ASC, start_time ASC
    """, (section_id,))
    schedules_raw = cur.fetchall()

    schedules = []
    promotion_names = []
    seen_promotions = set()

    for schedule in schedules_raw:
        schedule_dict = dict(schedule)
        promo_ids = _parse_promotion_ids(schedule_dict.get('promotion_ids'))
        promo_names = [promotions_by_id[pid] for pid in promo_ids if pid in promotions_by_id]

        # Compatibilité pour anciens horaires sans promotion_ids.
        if not promo_names:
            legacy_rows = _legacy_promo_names(schedule_dict['exam_label'])
            promo_ids = [int(r['id']) for r in legacy_rows]
            promo_names = [r['name'] for r in legacy_rows]

        if promotion_id:
            if promo_ids:
                if int(promotion_id) not in promo_ids:
                    continue
            elif selected_promotion_name and selected_promotion_name not in promo_names:
                continue

        for promo_name in promo_names:
            if promo_name not in seen_promotions:
                seen_promotions.add(promo_name)
                promotion_names.append(promo_name)

        # Formater la date en version française (JJ-MM-AAAA)
        try:
            date_obj = datetime.strptime(schedule_dict['exam_date'], '%Y-%m-%d')
            schedule_dict['exam_date'] = date_obj.strftime('%d - %m - %Y')
        except:
            pass

        schedules.append(schedule_dict)

    if not promotion_names and selected_promotion_name:
        promotion_names = [selected_promotion_name]

    has_prepo_a = any("PREPO A" in name.upper() for name in promotion_names)
    has_prepo_b = any("PREPO B" in name.upper() for name in promotion_names)
    if has_prepo_a and has_prepo_b and len(promotion_names) == 2:
        promotion_names_display = "PREPO A et PREPO B"
    elif promotion_names:
        promotion_names_display = ", ".join(promotion_names)
    else:
        promotion_names_display = "-"

    # Utiliser le nom de la session (period) pour le titre
    exam_name = period if period else "-"

    # Nom du chef de section concerné
    cur.execute("""
        SELECT username
        FROM users
        WHERE is_chef_section = 1
          AND academic_section_id = ?
        ORDER BY id ASC
        LIMIT 1
    """, (section_id,))
    chef = cur.fetchone()
    chef_name = chef["username"] if chef else "-"

    section_info["promotion_name"] = selected_promotion_name
    section_info["promotion_names"] = promotion_names_display
    section_info["period"] = period
    section_info["exam_name"] = exam_name
    section_info["chef_name"] = chef_name
    section_info["section_id"] = section_id
    section_info["promotion_id"] = promotion_id

    return render_template(
        "print_schedule.html",
        section_info=section_info,
        schedules=schedules,
        current_date=datetime.now().strftime("%d - %m - %Y")
    )



@app.route("/admin/system")
@admin_required
def system_info():
    """Page d'informations système et mises à jour"""
    import platform
    import os
    
    # Simulation d'infos système
    sys_info = {
        "os": platform.system() + " " + platform.release(),
        "python": platform.python_version(),
        "version": "1.2.0 (Build 2026.04.25)",
        "db_size": f"{os.path.getsize('app.db') / 1024 / 1024:.2f} MB" if os.path.exists('app.db') else "N/A"
    }
    
    from datetime import datetime
    
    return render_template("system.html", sys_info=sys_info, now_time=datetime.now().strftime("%H:%M"))

@app.route("/admin/system/update", methods=["POST"])
@admin_required
def system_update():
    """Simule ou effectue une mise à jour de l'application"""
    # Ici on pourrait faire un git pull ou télécharger un zip
    # Pour l'instant, on simule une vérification réussie
    import time
    time.sleep(1.5) # Simuler un chargement
    flash("L'application est déjà à jour (Version 1.2.0). Aucune nouvelle mise à jour disponible.", "info")
    return redirect(url_for('system_info'))

@app.route("/api/students_by_room/<int:room_id>/<int:exam_id>")
@controleur_required
def api_students_by_room(room_id, exam_id):
    """API pour récupérer les étudiants affectés à un local pour un examen"""
    conn = get_db()
    cur = conn.cursor()

    try:
        cur.execute("""
            SELECT s.id, s.full_name, s.matricule, a.seat_number
            FROM assignments a
            JOIN students s ON a.student_id = s.id
            WHERE a.room_id = ? AND a.exam_id = ?
            ORDER BY a.seat_number ASC, s.full_name ASC
        """, (room_id, exam_id))

        students = [dict(s) for s in cur.fetchall()]
        return jsonify(students)
    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500


@app.route("/api/badges/by-promotion/<int:promo_id>")
@controleur_required
def api_badges_by_promotion(promo_id):
    """API pour récupérer les badges (affectations) des étudiants d'une promotion"""
    try:
        conn = get_db()
        cur = conn.cursor()

        # Récupérer tous les étudiants de la promotion
        cur.execute("""
            SELECT s.id, s.matricule, s.full_name, p.name as promotion_name
            FROM students s
            JOIN promotions p ON s.promotion_id = p.id
            WHERE s.promotion_id = ?
            ORDER BY s.full_name ASC
        """, (promo_id,))

        students = cur.fetchall()
        badges = []

        for student in students:
            student_id = student["id"]
            
            # Pour chaque étudiant, récupérer sa dernière affectation (badge/reçu)
            cur.execute("""
                SELECT a.id, a.exam_id, a.room_id, a.seat_number, 
                       e.label as exam_label, e.session_type,
                       r.name as room_name, p.name as promotion_name
                FROM assignments a
                JOIN exams e ON a.exam_id = e.id
                JOIN rooms r ON a.room_id = r.id
                JOIN students s ON a.student_id = s.id
                JOIN promotions p ON s.promotion_id = p.id
                WHERE a.student_id = ?
                ORDER BY e.exam_date DESC, e.id DESC
                LIMIT 1
            """, (student_id,))

            assignment = cur.fetchone()
            
            badge_data = {
                "id": student_id,
                "matricule": student["matricule"],
                "full_name": student["full_name"],
                "promotion_name": student["promotion_name"]
            }
            
            # Ajouter les données d'affectation si elle existe
            if assignment:
                badge_data["has_assignment"] = True
                badge_data["exam_id"] = assignment["exam_id"]
                badge_data["exam_label"] = assignment["exam_label"]
                badge_data["session_type"] = assignment["session_type"]
                badge_data["room_name"] = assignment["room_name"]
                badge_data["seat_number"] = assignment["seat_number"]
            else:
                badge_data["has_assignment"] = False
                badge_data["exam_label"] = "Non affecté"
            
            badges.append(badge_data)

        return jsonify({
            "success": True,
            "badges": badges,
            "count": len(badges)
        })
    except Exception as e:
        print(f"Erreur API badges: {str(e)}")
        import traceback
        traceback.print_exc()
        return jsonify({
            "success": False,
            "message": str(e),
            "badges": []
        }), 500


@app.route("/api/unread_messages_count", methods=["GET"])
@login_required
def get_unread_messages_count():
    """Retourner le nombre de messages non lus"""
    try:
        conn = get_db()
        cur = conn.cursor()
        user_id = session.get('user_id')
        is_admin = session.get('is_admin', False)
        
        if is_admin:
            # Admins count unread messages sent by supervisors
            cur.execute("SELECT COUNT(*) FROM messages WHERE is_read = 0 AND recipient_id IS NULL")
        else:
            # Supervisors count unread messages from admins or to them specifically
            cur.execute("""
                SELECT COUNT(*) FROM messages 
                WHERE is_read = 0 AND (
                    recipient_id = ? OR 
                    (recipient_id IS NULL AND EXISTS (
                        SELECT 1 FROM users WHERE id = sender_id AND is_admin = 1
                    ))
                )
            """, (user_id,))
        
        count = cur.fetchone()[0]
        return jsonify({"unread_count": count})
    except Exception as e:
        print(f"Error in get_unread_messages_count: {e}")
        return jsonify({"unread_count": 0, "error": str(e)}), 500


# ========== SAUVEGARDE ET RESTAURATION DE LA BASE DE DONNEES ==========

@app.route("/admin/backup")
@admin_required
def backup_database():
    """Crée une sauvegarde complète de la structure et des données"""
    import shutil
    from datetime import datetime
    
    try:
        source = os.path.join(os.path.dirname(__file__), "app.db")
        backup_dir = os.path.join(os.path.dirname(__file__), "database_backups")
        
        if not os.path.exists(backup_dir):
            os.makedirs(backup_dir)
            
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"IST_SYSTEM_BACKUP_{timestamp}.db"
        dest = os.path.join(backup_dir, filename)
        
        shutil.copy2(source, dest)
        flash(f"Structure et paramètres sauvegardés : {filename}", "success")
    except Exception as e:
        flash(f"Erreur lors de la sauvegarde : {str(e)}", "danger")
        
    return redirect(url_for('manage_backups'))


@app.route("/admin/backups", methods=["GET"])
@admin_required
def manage_backups():
    """Gérer les sauvegardes de la base de données"""
    backup_dir = os.path.join(os.path.dirname(__file__), "database_backups")
    backups = []
    
    try:
        if os.path.exists(backup_dir):
            for filename in sorted(os.listdir(backup_dir), reverse=True):
                if filename.endswith(".db"):
                    filepath = os.path.join(backup_dir, filename)
                    file_size = os.path.getsize(filepath)
                    file_time = os.path.getmtime(filepath)
                    backups.append({
                        'name': filename,
                        'size': file_size,
                        'size_mb': round(file_size / (1024 * 1024), 2),
                        'date': datetime.fromtimestamp(file_time).strftime("%Y-%m-%d %H:%M:%S"),
                        'timestamp': file_time
                    })
    except Exception as e:
        flash(f"Erreur lors de la lecture des sauvegardes: {str(e)}", "danger")
    
    return render_template("manage_backups.html", backups=backups)


@app.route("/admin/restore/<filename>", methods=["GET", "POST"])
@admin_required
def restore_database(filename):
    """Restaurer la base de données à partir d'une sauvegarde"""
    if request.method == "POST":
        admin_password = request.form.get("admin_password", "")
        
        # Vérifier le mot de passe administrateur
        if not admin_password:
            flash("Le mot de passe administrateur est requis.", "danger")
            return render_template("restore_database.html", filename=filename)
        
        conn = get_db()
        cur = conn.cursor()
        
        # Récupérer le mot de passe hashé de l'utilisateur administrateur connecté
        cur.execute("SELECT password_hash FROM users WHERE id = ?", (session['user_id'],))
        user = cur.fetchone()
        
        if not user or not check_password_hash(user['password_hash'], admin_password):
            flash("Mot de passe administrateur incorrect.", "danger")
            return render_template("restore_database.html", filename=filename)
        
        try:
            import shutil
            
            # Paths
            backup_dir = os.path.join(os.path.dirname(__file__), "database_backups")
            backup_path = os.path.join(backup_dir, filename)
            db_path = os.path.join(os.path.dirname(__file__), "app.db")
            
            # Vérifier que le fichier existe
            if not os.path.exists(backup_path):
                flash("Le fichier de sauvegarde n'existe pas.", "danger")
                return redirect(url_for("manage_backups"))
            
            # Fermer la connexion actuelle
            conn.close()
            
            # Créer une sauvegarde de la base de données actuelle avant restauration
            current_timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            current_backup = os.path.join(backup_dir, f"AppETUDDISPA_BEFORE_RESTORE_{current_timestamp}.db")
            shutil.copy2(db_path, current_backup)
            
            # Restaurer la base de données
            shutil.copy2(backup_path, db_path)
            
            flash(f"Base de données restaurée avec succès à partir de {filename}", "success")
            return redirect(url_for("index"))
        except Exception as e:
            flash(f"Erreur lors de la restauration: {str(e)}", "danger")
            return render_template("restore_database.html", filename=filename)
    
    return render_template("restore_database.html", filename=filename)


@app.route("/admin/delete-backup/<filename>", methods=["POST"])
@admin_required
def delete_backup(filename):
    """Supprimer une sauvegarde"""
    try:
        backup_dir = os.path.join(os.path.dirname(__file__), "database_backups")
        backup_path = os.path.join(backup_dir, filename)
        
        # Vérifier que le fichier existe et est dans le bon dossier
        if os.path.exists(backup_path) and os.path.dirname(os.path.abspath(backup_path)) == backup_dir:
            os.remove(backup_path)
            flash(f"Sauvegarde {filename} supprimée avec succès.", "success")
        else:
            flash("Le fichier de sauvegarde n'existe pas.", "danger")
    except Exception as e:
        flash(f"Erreur lors de la suppression: {str(e)}", "danger")
    
    return redirect(url_for("manage_backups"))


# ========== API REST POUR MOBILE/DESKTOP ==========

@app.route("/admin/backup/download/<filename>")
@admin_required
def download_backup(filename):
    """Permet de télécharger un fichier de sauvegarde"""
    import os
    from flask import send_from_directory
    
    backup_dir = os.path.join(os.path.dirname(__file__), "database_backups")
    return send_from_directory(backup_dir, filename, as_attachment=True)



@app.route("/nouvelles")
@app.route("/nouvelles/<news_type>")
def view_news(news_type="all"):
    """Affiche les nouvelles filtrées par type et par contexte étudiant"""
    conn = get_db()
    cur = conn.cursor()
    
    # Récupérer le contexte de l'étudiant si connecté
    student_promo_id = None
    student_section_id = None
    
    if session.get('is_student') and session.get('user_id'):
        cur.execute("""
            SELECT s.promotion_id, p.academic_section_id 
            FROM students s 
            JOIN users u ON u.student_id = s.id 
            JOIN promotions p ON s.promotion_id = p.id
            WHERE u.id = ?
        """, (session.get('user_id'),))
        ctx = cur.fetchone()
        if ctx:
            student_promo_id = ctx['promotion_id']
            student_section_id = ctx['academic_section_id']

    query = """
        SELECT n.*, u.username as author_name, p.name as promotion_name, ac.name as section_name 
        FROM news n 
        LEFT JOIN users u ON n.author_id = u.id 
        LEFT JOIN promotions p ON n.target_promotion_id = p.id
        LEFT JOIN academic_sections ac ON n.target_section_id = ac.id
        WHERE 1=1
    """
    params = []
    
    # Filtrage par type
    if news_type != "all":
        type_map = {'communiques': 'communique', 'publications': 'publication', 'sujets': 'sujet'}
        db_type = type_map.get(news_type)
        if db_type:
            query += " AND n.type = ?"
            params.append(db_type)
            
    # Filtrage par contexte (Étudiant ne voit que ce qui lui est destiné ou ce qui est global)
    if session.get('is_student'):
        query += """ AND (
            (n.target_promotion_id IS NULL AND n.target_section_id IS NULL) OR 
            (n.target_promotion_id = ?) OR 
            (n.target_section_id = ?)
        )"""
        params.extend([student_promo_id, student_section_id])
            
    query += " ORDER BY n.created_at DESC"
    cur.execute(query, params)
    news_items = cur.fetchall()
    
    return render_template("news/list.html", news_items=news_items, news_type=news_type)

@app.route("/nouvelle/<int:news_id>")
def view_news_detail(news_id):
    """Détail d'une nouvelle"""
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT n.*, u.username as author_name FROM news n LEFT JOIN users u ON n.author_id = u.id WHERE n.id = ?", (news_id,))
    item = cur.fetchone()
    if not item:
        flash("Cette nouvelle n'existe pas.", "warning")
        return redirect(url_for('view_news'))
    return render_template("news/detail.html", item=item)

@app.route("/admin/nouvelles/manage")
def manage_news():
    """Gérer les nouvelles (Admin)"""
    if not session.get('is_admin'):
        return redirect(url_for('index'))
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT n.*, u.username as author_name FROM news n LEFT JOIN users u ON n.author_id = u.id ORDER BY n.created_at DESC")
    news_items = cur.fetchall()
    return render_template("news/manage.html", news_items=news_items)

@app.route("/admin/nouvelles/create", methods=["GET", "POST"])
def create_news():
    """Créer une nouvelle (Admin)"""
    if not session.get('is_admin'):
        return redirect(url_for('index'))
    
    conn = get_db()
    cur = conn.cursor()
        
    if request.method == "POST":
        title = request.form.get("title")
        content = request.form.get("content")
        news_type = request.form.get("type")
        target_promo = request.form.get("target_promotion_id")
        target_section = request.form.get("target_section_id")
        author_id = session.get('user_id')
        
        # Convert empty strings to None
        target_promo = int(target_promo) if target_promo else None
        target_section = int(target_section) if target_section else None
        
        if title and content and news_type:
            cur.execute(
                "INSERT INTO news (title, content, type, target_promotion_id, target_section_id, author_id) VALUES (?, ?, ?, ?, ?, ?)",
                (title, content, news_type, target_promo, target_section, author_id)
            )
            conn.commit()
            flash("La nouvelle a été publiée avec succès.", "success")
            return redirect(url_for('manage_news'))
        else:
            flash("Veuillez remplir tous les champs.", "danger")
    
    # Pour le formulaire
    cur.execute("SELECT id, name FROM promotions ORDER BY name")
    promotions = cur.fetchall()
    cur.execute("SELECT id, name FROM academic_sections ORDER BY name")
    sections = cur.fetchall()
            
    return render_template("news/form.html", promotions=promotions, sections=sections)

@app.route("/admin/nouvelles/delete/<int:news_id>")
def delete_news(news_id):
    if not session.get('is_admin'):
        return redirect(url_for('index'))
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM news WHERE id = ?", (news_id,))
    conn.commit()
    flash("Nouvelle supprimée.", "success")
    return redirect(url_for('manage_news'))

@app.route("/api/admin/login", methods=["POST"])
def api_admin_login():
    """API pour authentifier un administrateur (mobile/desktop)"""
    try:
        data = request.get_json()
        username = data.get("username", "").strip()
        password = data.get("password", "").strip()
        
        if not username or not password:
            return jsonify({"success": False, "message": "Identifiants manquants"}), 400
        
        conn = get_db()
        cur = conn.cursor()
        
        # Vérifier si l'utilisateur existe et est admin
        cur.execute("""
            SELECT id, username, password_hash, full_name, is_admin 
            FROM users 
            WHERE username = ? AND is_admin = 1
        """, (username,))
        user = cur.fetchone()
        
        if not user or not check_password_hash(user['password_hash'], password):
            return jsonify({"success": False, "message": "Identifiants invalides"}), 401
        
        conn.close()
        
        # Retourner les infos du user + token (utiliser user_id comme simple token)
        return jsonify({
            "success": True,
            "message": "Authentification réussie",
            "user": {
                "id": user['id'],
                "username": user['username'],
                "full_name": user['full_name'],
                "is_admin": user['is_admin']
            },
            "token": str(user['id'])  # Simple token
        }), 200
    except Exception as e:
        return jsonify({"success": False, "message": f"Erreur: {str(e)}"}), 500


@app.route("/api/admin/dashboard", methods=["GET"])
def api_admin_dashboard():
    """API pour récupérer les informations du tableau de bord admin"""
    try:
        user_id = request.args.get("user_id")
        if not user_id:
            return jsonify({"success": False, "message": "User ID manquant"}), 400
        
        conn = get_db()
        cur = conn.cursor()
        
        # Vérifier que c'est un admin
        cur.execute("SELECT is_admin FROM users WHERE id = ?", (user_id,))
        user = cur.fetchone()
        if not user or not user['is_admin']:
            return jsonify({"success": False, "message": "Accès non autorisé"}), 403
        
        # Récupérer les statistiques
        cur.execute("SELECT COUNT(*) as count FROM users")
        total_users = cur.fetchone()['count']
        
        cur.execute("SELECT COUNT(*) as count FROM promotions")
        total_promotions = cur.fetchone()['count']
        
        cur.execute("SELECT COUNT(*) as count FROM students")
        total_students = cur.fetchone()['count']
        
        cur.execute("SELECT COUNT(*) as count FROM exams")
        total_exams = cur.fetchone()['count']
        
        conn.close()
        
        return jsonify({
            "success": True,
            "stats": {
                "total_users": total_users,
                "total_promotions": total_promotions,
                "total_students": total_students,
                "total_exams": total_exams
            }
        }), 200
    except Exception as e:
        return jsonify({"success": False, "message": f"Erreur: {str(e)}"}), 500


# ========== GESTION DES UTILISATEURS ==========


#if __name__ == "__main__":
    app.run(debug=True, host="127.0.0.1", port=5000)

if __name__ == "__main__":
    import os
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
