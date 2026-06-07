# -*- coding: utf-8 -*-
import os
import sqlite3
from pathlib import Path

DB_PATH = Path(os.environ.get("APP_DB_PATH", "app.db"))

def get_connection():
    try:
        DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass

    conn = sqlite3.connect(DB_PATH, check_same_thread=False, timeout=30.0)
    conn.row_factory = sqlite3.Row
    # Configure SQLite for UTF-8
    conn.execute('PRAGMA encoding = "UTF-8"')
    conn.execute('PRAGMA foreign_keys = ON')
    return conn

def init_db():
    conn = get_connection()
    cur = conn.cursor()
    
    # Ensure UTF-8 encoding from the start
    cur.execute('PRAGMA encoding = "UTF-8"')
    
    # script SQL sans commande "." (qui causent l'OperationalError)
    cur.executescript(
        """
        PRAGMA journal_mode = WAL;
        PRAGMA foreign_keys = ON;
        
        CREATE TABLE IF NOT EXISTS academic_sections (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE
        );

        CREATE TABLE IF NOT EXISTS promotions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            academic_section_id INTEGER,
            FOREIGN KEY (academic_section_id) REFERENCES academic_sections(id) ON DELETE SET NULL
        );

        CREATE TABLE IF NOT EXISTS sections (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            promotion_id INTEGER NOT NULL,
            UNIQUE(name, promotion_id),
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            matricule TEXT,
            full_name TEXT NOT NULL,
            sexe TEXT,
            promotion_id INTEGER NOT NULL,
            section_id INTEGER,
            UNIQUE(matricule),
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE CASCADE,
            FOREIGN KEY (section_id) REFERENCES sections(id) ON DELETE SET NULL
        );
        
        CREATE TABLE IF NOT EXISTS rooms (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            benches INTEGER NOT NULL DEFAULT 0,
            students_per_bench INTEGER NOT NULL DEFAULT 1
        );

        CREATE TABLE IF NOT EXISTS exams (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            label TEXT NOT NULL,
            session_type TEXT NOT NULL,
            promotion_id INTEGER NOT NULL,
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS assignments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            exam_id INTEGER NOT NULL,
            room_id INTEGER NOT NULL,
            seat_number INTEGER NOT NULL,
            qr_token TEXT NOT NULL UNIQUE,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(student_id, exam_id),
            FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS supervisor_assignments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            exam_id INTEGER NOT NULL,
            room_id INTEGER NOT NULL,
            date_assign TEXT NOT NULL,
            is_room_leader INTEGER DEFAULT 0,
            FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            is_admin INTEGER NOT NULL DEFAULT 0,
            is_agent_percepteur INTEGER NOT NULL DEFAULT 0,
            is_controleur INTEGER NOT NULL DEFAULT 0,
            is_chef_section INTEGER NOT NULL DEFAULT 0,
            is_financier INTEGER NOT NULL DEFAULT 0,
            is_dg INTEGER NOT NULL DEFAULT 0,
            is_student INTEGER NOT NULL DEFAULT 0,
            academic_section_id INTEGER,
            section_id INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (academic_section_id) REFERENCES academic_sections(id) ON DELETE SET NULL
        );
        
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
        );

        CREATE TABLE IF NOT EXISTS messages (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sender_id INTEGER NOT NULL,
            recipient_id INTEGER NOT NULL,
            subject TEXT NOT NULL,
            message TEXT NOT NULL,
            is_read INTEGER DEFAULT 0,
            exam_id INTEGER,
            room_id INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (sender_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (recipient_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE SET NULL,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE SET NULL
        );

        CREATE TABLE IF NOT EXISTS notifications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            message TEXT NOT NULL,
            is_read INTEGER DEFAULT 0,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS supervisor_archives (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archive_name TEXT NOT NULL,
            exam_date TEXT NOT NULL,
            user_id INTEGER NOT NULL,
            username TEXT NOT NULL,
            exam_id INTEGER,
            exam_label TEXT,
            room_id INTEGER,
            room_name TEXT,
            is_room_leader INTEGER DEFAULT 0,
            archived_by INTEGER NOT NULL,
            archived_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE SET NULL,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE SET NULL,
            FOREIGN KEY (archived_by) REFERENCES users(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS assignment_archives (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archive_name TEXT NOT NULL,
            exam_id INTEGER NOT NULL,
            exam_label TEXT NOT NULL,
            exam_session_type TEXT,
            period_start_date TEXT NOT NULL,
            period_end_date TEXT NOT NULL,
            student_id INTEGER NOT NULL,
            student_matricule TEXT,
            student_full_name TEXT NOT NULL,
            student_promotion_id INTEGER,
            student_promotion_name TEXT,
            student_section_id INTEGER,
            student_section_name TEXT,
            room_id INTEGER NOT NULL,
            room_name TEXT NOT NULL,
            seat_number INTEGER NOT NULL,
            qr_token TEXT,
            archived_by INTEGER NOT NULL,
            archived_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
            FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE CASCADE,
            FOREIGN KEY (archived_by) REFERENCES users(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS schedule_archives (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archive_name TEXT NOT NULL,
            academic_section_id INTEGER NOT NULL,
            section_name TEXT NOT NULL,
            promotion_id INTEGER NOT NULL,
            promotion_name TEXT NOT NULL,
            exam_date TEXT NOT NULL,
            start_time TEXT NOT NULL,
            end_time TEXT NOT NULL,
            exam_label TEXT NOT NULL,
            teacher TEXT NOT NULL,
            archived_by INTEGER NOT NULL,
            archived_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (archived_by) REFERENCES users(id) ON DELETE CASCADE
        );

        -- Table pour le journal d'audit
        CREATE TABLE IF NOT EXISTS audit_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER,
            username TEXT,
            action TEXT NOT NULL,
            target_table TEXT,
            details TEXT,
            ip_address TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        );

        -- Table pour les procès verbaux de surveillance
        CREATE TABLE IF NOT EXISTS exam_supervision_reports (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_id INTEGER NOT NULL,
            room_id INTEGER NOT NULL,
            exam_label TEXT NOT NULL,
            exam_date TEXT NOT NULL,
            room_name TEXT NOT NULL,
            room_leader_id INTEGER NOT NULL,
            room_leader_name TEXT NOT NULL,
            supervisor_ids TEXT,
            supervisor_names TEXT,
            session_label TEXT,
            academic_year TEXT,
            enrolled_students_count INTEGER DEFAULT 0,
            retrieved_copies_count INTEGER DEFAULT 0,
            notes TEXT,
            status TEXT DEFAULT 'draft',
            created_by INTEGER NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE CASCADE,
            FOREIGN KEY (room_leader_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (created_by) REFERENCES users(id) ON DELETE CASCADE,
            UNIQUE(exam_id, room_id)
        );

        -- Table pour les nouvelles (Communiqués, Publications, Sujets)
        CREATE TABLE IF NOT EXISTS news (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            content TEXT NOT NULL,
            type TEXT NOT NULL CHECK(type IN ('communique', 'publication', 'sujet')),
            target_promotion_id INTEGER,
            target_section_id INTEGER,
            author_id INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (target_promotion_id) REFERENCES promotions(id) ON DELETE SET NULL,
            FOREIGN KEY (target_section_id) REFERENCES academic_sections(id) ON DELETE SET NULL,
            FOREIGN KEY (author_id) REFERENCES users(id) ON DELETE SET NULL
        );

        -- Table pour la réinitialisation des mots de passe
        CREATE TABLE IF NOT EXISTS password_reset_tokens (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            token TEXT NOT NULL UNIQUE,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            expires_at TEXT NOT NULL,
            used INTEGER DEFAULT 0,
            FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE
        );
    """)

    # Migration: add promotion_stats column to exam_supervision_reports if missing
    try:
        cur.execute("PRAGMA table_info(exam_supervision_reports)")
        cols = [c[1] for c in cur.fetchall()]
        if 'promotion_stats' not in cols:
            cur.execute("ALTER TABLE exam_supervision_reports ADD COLUMN promotion_stats TEXT")
            conn.commit()
            print("Colonne 'promotion_stats' ajoutée à exam_supervision_reports")
    except Exception as e:
        print(f"Erreur migration promotion_stats: {e}")

    # Migration: add session_label and academic_year columns if missing
    try:
        cur.execute("PRAGMA table_info(exam_supervision_reports)")
        cols = [c[1] for c in cur.fetchall()]
        if 'session_label' not in cols:
            cur.execute("ALTER TABLE exam_supervision_reports ADD COLUMN session_label TEXT")
            conn.commit()
            print("Colonne 'session_label' ajoutée à exam_supervision_reports")
        if 'academic_year' not in cols:
            cur.execute("ALTER TABLE exam_supervision_reports ADD COLUMN academic_year TEXT")
            conn.commit()
            print("Colonne 'academic_year' ajoutée à exam_supervision_reports")
    except Exception as e:
        print(f"Erreur migration session_label/academic_year: {e}")

    # Migration: add email column to users if missing
    try:
        cur.execute("SELECT email FROM users LIMIT 1")
    except Exception:
        try:
            cur.execute("ALTER TABLE users ADD COLUMN email TEXT")
            conn.commit()
            print("Colonne 'email' ajoutée à users")
        except Exception as e:
            print(f"Erreur migration email: {e}")

    # Migration: add full_name column to users if missing
    try:
        cur.execute("SELECT full_name FROM users LIMIT 1")
    except Exception:
        try:
            cur.execute("ALTER TABLE users ADD COLUMN full_name TEXT")
            conn.commit()
            print("Colonne 'full_name' ajoutée à users")
        except Exception as e:
            print(f"Erreur migration full_name: {e}")

    # Migration: add profile_photo column to users if missing
    try:
        cur.execute("SELECT profile_photo FROM users LIMIT 1")
    except Exception:
        try:
            cur.execute("ALTER TABLE users ADD COLUMN profile_photo TEXT")
            conn.commit()
            print("Colonne 'profile_photo' ajoutée à users")
        except Exception as e:
            print(f"Erreur migration profile_photo: {e}")

    # --- Bloc de migrations et maintenance ---
    
    # Migration pour ajouter la colonne promotion_ids à exam_schedules si elle n'existe pas
    try:
        cur.execute("PRAGMA table_info(exam_schedules)")
        columns = [col[1] for col in cur.fetchall()]
        if 'promotion_ids' not in columns:
            cur.execute("ALTER TABLE exam_schedules ADD COLUMN promotion_ids TEXT")
            conn.commit()
            print("Colonne 'promotion_ids' ajoutée à exam_schedules")
    except Exception as e:
        print(f"Erreur lors de la migration promotion_ids: {e}")
    
    # Migration pour la table presence
    cur.execute("""
        CREATE TABLE IF NOT EXISTS presence (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            assignment_id INTEGER NOT NULL,
            status TEXT NOT NULL DEFAULT 'pending',
            scanned_at TEXT,
            scan_date TEXT,
            scanned_by INTEGER,
            FOREIGN KEY (assignment_id) REFERENCES assignments(id) ON DELETE CASCADE,
            UNIQUE(assignment_id, scan_date)
        )
    """)
    # Ajouter la colonne session_type et migrer la table pour permettre plusieurs périodes par même date
    try:
        cur.execute("PRAGMA table_info(presence)")
        cols = [c[1] for c in cur.fetchall()]
        if 'session_type' not in cols:
            # Rename old table
            cur.execute("ALTER TABLE presence RENAME TO temp_presence")
            # Create new presence table with session_type and unique constraint including it
            cur.execute("""
                CREATE TABLE presence (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    assignment_id INTEGER NOT NULL,
                    status TEXT NOT NULL DEFAULT 'pending',
                    scanned_at TEXT,
                    scan_date TEXT,
                    scanned_by INTEGER,
                    session_type TEXT DEFAULT '',
                    FOREIGN KEY (assignment_id) REFERENCES assignments(id) ON DELETE CASCADE,
                    UNIQUE(assignment_id, scan_date, session_type)
                )
            """)
            # Copy old data, set session_type to empty string
            cur.execute("INSERT INTO presence (assignment_id, status, scanned_at, scan_date, scanned_by, session_type) SELECT assignment_id, status, scanned_at, scan_date, scanned_by, '' FROM temp_presence")
            cur.execute("DROP TABLE temp_presence")
            conn.commit()
            print("Migration: presence table upgraded with session_type")
    except Exception as e:
        print(f"Erreur migration presence session_type: {e}")

    # Table pour les périodes d'examens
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

    # Table pour les tarifs d'enrôlement
    cur.execute("""
        CREATE TABLE IF NOT EXISTS enrollment_rates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            exam_id INTEGER NOT NULL,
            amount REAL NOT NULL,
            currency TEXT DEFAULT 'CDF',
            is_active INTEGER DEFAULT 1,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
            UNIQUE(exam_id)
        )
    """)

    # Config enrôlement (ex. nom agent percepteur)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS enrollment_config (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    """)

    # Table pour les paiements d'enrôlement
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

    # Table pour les affectations d'étudiants aux percepteurs
    cur.execute("""
        CREATE TABLE IF NOT EXISTS student_percepteur_assignments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            promotion_id INTEGER, -- NULLABLE means all promotions
            percepteur_id INTEGER NOT NULL,
            fee_type_id INTEGER, -- For academic fees
            exam_id INTEGER, -- For enrollment fees
            assigned_by INTEGER NOT NULL,
            assigned_at TEXT DEFAULT CURRENT_TIMESTAMP,
            is_active INTEGER DEFAULT 1,
            notes TEXT,
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE CASCADE,
            FOREIGN KEY (percepteur_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (fee_type_id) REFERENCES fee_types(id) ON DELETE CASCADE,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
            FOREIGN KEY (assigned_by) REFERENCES users(id)
        )
    """)

    # Table pour l'historique des affectations
    cur.execute("""
        CREATE TABLE IF NOT EXISTS student_percepteur_assignment_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            assignment_id INTEGER,
            promotion_id INTEGER, -- NULLABLE
            percepteur_id INTEGER NOT NULL,
            fee_type_id INTEGER,
            exam_id INTEGER,
            action TEXT NOT NULL,
            performed_by INTEGER NOT NULL,
            performed_at TEXT DEFAULT CURRENT_TIMESTAMP,
            notes TEXT,
            FOREIGN KEY (assignment_id) REFERENCES student_percepteur_assignments(id) ON DELETE SET NULL,
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE CASCADE,
            FOREIGN KEY (percepteur_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (performed_by) REFERENCES users(id)
        )
    """)

    # Table pour la journalisation des contrôles QR
    cur.execute("""
        CREATE TABLE IF NOT EXISTS qr_control_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            controleur_id INTEGER NOT NULL,
            student_id INTEGER NOT NULL,
            receipt_number TEXT NOT NULL,
            scan_date TEXT DEFAULT CURRENT_TIMESTAMP,
            qr_data TEXT,
            is_valid INTEGER DEFAULT 1,
            notes TEXT,
            FOREIGN KEY (controleur_id) REFERENCES users(id),
            FOREIGN KEY (student_id) REFERENCES students(id)
        )
    """)

    # Table pour les catégories de frais académiques
    cur.execute("""
        CREATE TABLE IF NOT EXISTS academic_fee_categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            total_amount REAL NOT NULL,
            currency TEXT DEFAULT 'USD',
            promotion_id INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE SET NULL
        )
    """)

    # Table pour les paiements de frais académiques
    cur.execute("""
        CREATE TABLE IF NOT EXISTS academic_fee_payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            category_id INTEGER NOT NULL,
            amount_paid REAL NOT NULL,
            payment_date TEXT DEFAULT CURRENT_TIMESTAMP,
            received_by INTEGER,
            notes TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
            FOREIGN KEY (category_id) REFERENCES academic_fee_categories(id) ON DELETE CASCADE,
            FOREIGN KEY (received_by) REFERENCES users(id) ON DELETE SET NULL
        )
    """)

    # Tables modernes pour les frais academiques utilises par gestion_frais_routes.py
    cur.execute("""
        CREATE TABLE IF NOT EXISTS fee_types (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            category TEXT NOT NULL,
            total_amount REAL NOT NULL,
            currency TEXT DEFAULT 'USD',
            installments_count INTEGER NOT NULL DEFAULT 1,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS fee_installments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fee_type_id INTEGER NOT NULL,
            installment_number INTEGER NOT NULL,
            amount_due REAL NOT NULL,
            deadline_date TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (fee_type_id) REFERENCES fee_types(id) ON DELETE CASCADE,
            UNIQUE(fee_type_id, installment_number)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS fee_type_promotions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            fee_type_id INTEGER NOT NULL,
            promotion_id INTEGER NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (fee_type_id) REFERENCES fee_types(id) ON DELETE CASCADE,
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE CASCADE,
            UNIQUE(fee_type_id, promotion_id)
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS fee_payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            fee_type_id INTEGER NOT NULL,
            installment_number INTEGER,
            amount_paid REAL NOT NULL,
            currency TEXT DEFAULT 'USD',
            agent_id INTEGER,
            notes TEXT,
            payment_date TEXT DEFAULT CURRENT_TIMESTAMP,
            receipt_number TEXT,
            qr_code_data TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
            FOREIGN KEY (fee_type_id) REFERENCES fee_types(id) ON DELETE CASCADE,
            FOREIGN KEY (agent_id) REFERENCES users(id) ON DELETE SET NULL
        )
    """)

    # Tables du flux de derogation academique
    cur.execute("""
        CREATE TABLE IF NOT EXISTS academic_derogations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            user_id INTEGER,
            explanation TEXT NOT NULL,
            academic_fees_json TEXT,
            academic_fees_summary TEXT,
            academic_due_total REAL DEFAULT 0,
            academic_paid_total REAL DEFAULT 0,
            academic_balance_total REAL DEFAULT 0,
            academic_currency TEXT,
            enrollment_json TEXT,
            enrollment_due_total REAL DEFAULT 0,
            enrollment_paid_total REAL DEFAULT 0,
            enrollment_status TEXT DEFAULT 'unknown',
            assignment_json TEXT,
            exam_id INTEGER,
            room_id INTEGER,
            room_name TEXT,
            status TEXT DEFAULT 'pending',
            dg_comment TEXT,
            reviewed_by INTEGER,
            reviewed_at TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
            FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE SET NULL,
            FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE SET NULL,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE SET NULL,
            FOREIGN KEY (reviewed_by) REFERENCES users(id) ON DELETE SET NULL
        )
    """)

    # Migration légère: ajouter colonnes pour chef de section et controleur si manquantes
    try:
        cur.execute("PRAGMA table_info(academic_derogations)")
        existing_cols = {row[1] for row in cur.fetchall()}
        if 'chef_comment' not in existing_cols:
            cur.execute("ALTER TABLE academic_derogations ADD COLUMN chef_comment TEXT")
        if 'chef_proposed' not in existing_cols:
            cur.execute("ALTER TABLE academic_derogations ADD COLUMN chef_proposed INTEGER DEFAULT 0")
        if 'controleur_comment' not in existing_cols:
            cur.execute("ALTER TABLE academic_derogations ADD COLUMN controleur_comment TEXT")
        # commit if we've altered
        conn.commit()
    except Exception:
        pass

    cur.execute("""
        CREATE TABLE IF NOT EXISTS academic_derogation_config (
            key TEXT PRIMARY KEY,
            value TEXT,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)

    for key, value in {
        "require_enrollment_paid": "1",
        "max_academic_balance": "",
        "target_promotion_id": "",
        "target_section_id": "",
        "notify_dg_on_submit": "1",
    }.items():
        cur.execute(
            "INSERT OR IGNORE INTO academic_derogation_config (key, value) VALUES (?, ?)",
            (key, value),
        )

    # Table pour les tarifs de paiement des surveillants
    cur.execute("""
        CREATE TABLE IF NOT EXISTS payment_rates (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            rate_type TEXT NOT NULL,
            amount REAL NOT NULL,
            currency TEXT DEFAULT 'CDF',
            is_active INTEGER DEFAULT 1,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # Table pour les avances sur salaire des surveillants
    cur.execute("""
        CREATE TABLE IF NOT EXISTS advances (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            supervisor_id INTEGER NOT NULL,
            amount REAL NOT NULL,
            currency TEXT DEFAULT 'CDF',
            reason TEXT,
            status TEXT DEFAULT 'active',
            granted_by INTEGER,
            granted_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (supervisor_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (granted_by) REFERENCES users(id) ON DELETE SET NULL
        )
    """)

    # Table pour les paiements des avances (encaissements faits aux surveillants)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS advance_payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            advance_id INTEGER,
            supervisor_id INTEGER NOT NULL,
            amount REAL NOT NULL,
            currency TEXT DEFAULT 'CDF',
            payment_date TEXT DEFAULT CURRENT_TIMESTAMP,
            paid_by INTEGER,
            notes TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (advance_id) REFERENCES advances(id) ON DELETE SET NULL,
            FOREIGN KEY (supervisor_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (paid_by) REFERENCES users(id) ON DELETE SET NULL
        )
    """)



    # Migration : supprimer la contrainte CHECK restrictive sur fee_types.category
    # (elle bloquait les catégories comme 'Inscription', 'Assurance', etc.)
    try:
        cur.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='fee_types'")
        row = cur.fetchone()
        if row and row[0] and "CHECK" in str(row[0]):
            print("Migration: suppression de la contrainte CHECK sur fee_types.category...")
            cur.executescript("""
                -- Sauvegarder les données
                CREATE TABLE IF NOT EXISTS fee_types_backup AS SELECT * FROM fee_types;

                -- Supprimer l'ancienne table (avec la contrainte CHECK restrictive)
                DROP TABLE fee_types;

                -- Recréer la table SANS contrainte CHECK sur category
                CREATE TABLE fee_types (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    category TEXT NOT NULL,
                    total_amount REAL NOT NULL,
                    currency TEXT DEFAULT 'USD',
                    installments_count INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP
                );

                -- Restaurer les données
                INSERT INTO fee_types SELECT * FROM fee_types_backup;

                -- Supprimer la sauvegarde
                DROP TABLE fee_types_backup;
            """)
            conn.commit()
            print("✓ Migration fee_types.category réussie.")
    except Exception as e:
        print(f"Migration fee_types CHECK: {e}")

    # Migration : ajouter payment_date, receipt_number et qr_code_data à fee_payments
    try:
        cur.execute("PRAGMA table_info(fee_payments)")
        fee_cols = [c[1] for c in cur.fetchall()]
        if fee_cols:  # table existe
            if 'payment_date' not in fee_cols:
                cur.execute("ALTER TABLE fee_payments ADD COLUMN payment_date TEXT")
                conn.commit()
                print("Colonne 'payment_date' ajoutée à fee_payments")
            if 'receipt_number' not in fee_cols:
                cur.execute("ALTER TABLE fee_payments ADD COLUMN receipt_number TEXT")
                conn.commit()
                print("Colonne 'receipt_number' ajoutée à fee_payments")
            if 'qr_code_data' not in fee_cols:
                cur.execute("ALTER TABLE fee_payments ADD COLUMN qr_code_data TEXT")
                conn.commit()
                print("Colonne 'qr_code_data' ajoutée à fee_payments")
    except Exception as e:
        print(f"Migration fee_payments colonnes: {e}")

    # Migration : ajouter qr_code_data à academic_fee_payments
    try:
        cur.execute("PRAGMA table_info(academic_fee_payments)")
        acad_cols = [c[1] for c in cur.fetchall()]
        if acad_cols:
            if 'qr_code_data' not in acad_cols:
                cur.execute("ALTER TABLE academic_fee_payments ADD COLUMN qr_code_data TEXT")
                conn.commit()
                print("Colonne 'qr_code_data' ajoutée à academic_fee_payments")
    except Exception as e:
        print(f"Migration academic_fee_payments colonnes: {e}")

    # Migration pour ajouter les colonnes is_financier et is_dg si elles n'existent pas

    try:
        cur.execute("PRAGMA table_info(users)")
        columns = [col[1] for col in cur.fetchall()]
        if 'is_financier' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN is_financier INTEGER NOT NULL DEFAULT 0")
        if 'is_dg' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN is_dg INTEGER NOT NULL DEFAULT 0")
        conn.commit()
    except Exception as e:
        print(f"Erreur lors de la migration des rôles : {e}")

    # Migration pour ajouter student_id et is_active à users
    try:
        cur.execute("PRAGMA table_info(users)")
        columns = [col[1] for col in cur.fetchall()]
        if 'student_id' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN student_id INTEGER REFERENCES students(id) ON DELETE CASCADE")
        if 'is_active' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN is_active INTEGER DEFAULT 1")
        if 'plain_password' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN plain_password TEXT")
        conn.commit()
    except Exception as e:
        print(f"Erreur lors de la migration student_id/is_active: {e}")

    # Migration pour ajouter exam_date à la table exams
    try:
        cur.execute("PRAGMA table_info(exams)")
        columns = [col[1] for col in cur.fetchall()]
        if 'exam_date' not in columns:
            cur.execute("ALTER TABLE exams ADD COLUMN exam_date TEXT")
            conn.commit()
            print("Colonne exam_date ajoutée à la table exams")
    except Exception as e:
        print(f"Erreur lors de la migration exam_date: {e}")

    # Migration pour créer exam_regulations si elle n'existe pas (déjà fait au-dessus mais par sécurité)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS exam_regulations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            content TEXT NOT NULL,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)
    
    # Insérer une valeur par défaut si vide
    cur.execute("SELECT COUNT(*) as count FROM exam_regulations")
    if cur.fetchone()["count"] == 0:
        default_rules = """
        1. Présentez-vous 30 minutes avant le début de l'épreuve.
        2. Ayez votre carte d'étudiant et votre reçu d'enrôlement.
        3. Aucun téléphone portable n'est autorisé.
        4. Le silence est de rigueur.
        5. Respectez les consignes des surveillants.
        """
        cur.execute("INSERT INTO exam_regulations (content) VALUES (?)", (default_rules.strip(),))


    # Migration: add targeting columns to news if missing
    try:
        cur.execute("PRAGMA table_info(news)")
        cols = [c[1] for c in cur.fetchall()]
        if 'target_promotion_id' not in cols:
            cur.execute("ALTER TABLE news ADD COLUMN target_promotion_id INTEGER")
            conn.commit()
            print("Colonne 'target_promotion_id' ajoutée à news")
        if 'target_section_id' not in cols:
            cur.execute("ALTER TABLE news ADD COLUMN target_section_id INTEGER")
            conn.commit()
            print("Colonne 'target_section_id' ajoutée à news")
    except Exception as e:
        print(f"Erreur migration news: {e}")

    # Migration pour ajouter is_academique à la table users
    try:
        cur.execute("PRAGMA table_info(users)")
        columns = [col[1] for col in cur.fetchall()]
        if 'is_academique' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN is_academique INTEGER NOT NULL DEFAULT 0")
            conn.commit()
            print("Colonne is_academique ajoutée à la table users")
    except Exception as e:
        print(f"Erreur lors de la migration is_academique: {e}")

    # =========================================================================================
    # TABLES POUR LE MODULE DE GESTION DE PRESENCE EN COURS
    # =========================================================================================
    
    # Table pour les matières
    cur.execute("""
        CREATE TABLE IF NOT EXISTS subjects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            code TEXT UNIQUE,
            description TEXT,
            academic_section_id INTEGER,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (academic_section_id) REFERENCES academic_sections(id) ON DELETE SET NULL
        )
    """)

    # Table pour les horaires de cours
    cur.execute("""
        CREATE TABLE IF NOT EXISTS course_schedules (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            promotion_id INTEGER NOT NULL,
            subject_id INTEGER NOT NULL,
            teacher_id INTEGER NOT NULL,
            room_id INTEGER NOT NULL,
            day_of_week TEXT NOT NULL,
            start_time TEXT NOT NULL,
            end_time TEXT NOT NULL,
            is_active INTEGER DEFAULT 1,
            notes TEXT,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (promotion_id) REFERENCES promotions(id) ON DELETE CASCADE,
            FOREIGN KEY (subject_id) REFERENCES subjects(id) ON DELETE CASCADE,
            FOREIGN KEY (teacher_id) REFERENCES users(id) ON DELETE RESTRICT,
            FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE RESTRICT
        )
    """)

    # Table pour les affectations supplémentaires d'enseignants (titulaire/surveillant)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS teaching_assignments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            course_schedule_id INTEGER NOT NULL,
            user_id INTEGER NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('titulaire', 'surveillant')),
            assigned_at TEXT DEFAULT CURRENT_TIMESTAMP,
            is_active INTEGER DEFAULT 1,
            FOREIGN KEY (course_schedule_id) REFERENCES course_schedules(id) ON DELETE CASCADE,
            FOREIGN KEY (user_id) REFERENCES users(id) ON DELETE CASCADE,
            UNIQUE(course_schedule_id, user_id, role)
        )
    """)

    # Table pour les présences en cours
    cur.execute("""
        CREATE TABLE IF NOT EXISTS course_attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            course_schedule_id INTEGER NOT NULL,
            student_id INTEGER NOT NULL,
            attendance_date TEXT NOT NULL,
            session_type TEXT NOT NULL CHECK(session_type IN ('matin', 'apres-midi', 'unique')),
            status TEXT NOT NULL CHECK(status IN ('present', 'absent', 'retard')),
            recorded_by INTEGER NOT NULL,
            recorded_at TEXT DEFAULT CURRENT_TIMESTAMP,
            notes TEXT,
            FOREIGN KEY (course_schedule_id) REFERENCES course_schedules(id) ON DELETE CASCADE,
            FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
            FOREIGN KEY (recorded_by) REFERENCES users(id) ON DELETE RESTRICT,
            UNIQUE(course_schedule_id, student_id, attendance_date, session_type)
        )
    """)

    # Ajouter les colonnes is_teacher et is_supervisor à la table users si elles n'existent pas
    try:
        cur.execute("PRAGMA table_info(users)")
        columns = [col[1] for col in cur.fetchall()]
        if 'is_teacher' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN is_teacher INTEGER NOT NULL DEFAULT 0")
        if 'is_supervisor' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN is_supervisor INTEGER NOT NULL DEFAULT 0")
        # Ajouter la colonne pour pédagogical context (si superviseur est aussi enseignant)
        if 'can_be_teacher' not in columns:
            cur.execute("ALTER TABLE users ADD COLUMN can_be_teacher INTEGER NOT NULL DEFAULT 0")
        conn.commit()
    except Exception as e:
        print(f"Erreur lors de l'ajout des colonnes is_teacher/is_supervisor: {e}")

    # Table pour les associations supervisor → cours (en tant que titulaire)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS supervisor_course_teaching (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            supervisor_id INTEGER NOT NULL,
            course_schedule_id INTEGER NOT NULL,
            assigned_at TEXT DEFAULT CURRENT_TIMESTAMP,
            is_active INTEGER DEFAULT 1,
            notes TEXT,
            FOREIGN KEY (supervisor_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY (course_schedule_id) REFERENCES course_schedules(id) ON DELETE CASCADE,
            UNIQUE(supervisor_id, course_schedule_id)
        )
    """)

    # Création du compte admin par défaut si vide
    cur.execute("SELECT COUNT(*) as count FROM users")
    if cur.fetchone()["count"] == 0:
        from werkzeug.security import generate_password_hash
        cur.execute(
            "INSERT INTO users (username, password_hash, is_admin) VALUES (?, ?, ?)",
            ("elistudexam@pythonanywhere.com", generate_password_hash("1234"), 1)
        )
        print("Compte administrateur par défaut créé : elistudexam@pythonanywhere.com / 1234")

    conn.commit()
    conn.close()

# Migration: Update assignment_archives schema to add NOT NULL constraints
try:
    conn = get_connection()
    cur = conn.cursor()
    
    # Check if assignment_archives table exists
    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='assignment_archives'")
    if cur.fetchone():
        # Check the current schema
        cur.execute("PRAGMA table_info(assignment_archives)")
        columns = {c[1]: {'notnull': c[3], 'type': c[2]} for c in cur.fetchall()}
        
        # Check if we need to migrate (if exam_id is not NOT NULL)
        needs_migration = (
            'exam_id' in columns and not columns['exam_id']['notnull'] or
            'exam_label' in columns and not columns['exam_label']['notnull'] or
            'period_start_date' in columns and not columns['period_start_date']['notnull'] or
            'period_end_date' in columns and not columns['period_end_date']['notnull'] or
            'student_id' in columns and not columns['student_id']['notnull'] or
            'student_full_name' in columns and not columns['student_full_name']['notnull'] or
            'room_id' in columns and not columns['room_id']['notnull'] or
            'room_name' in columns and not columns['room_name']['notnull'] or
            'seat_number' in columns and not columns['seat_number']['notnull']
        )
        
        if needs_migration:
            print("Migration: Updating assignment_archives schema with NOT NULL constraints...")
            cur.executescript("""
                -- Backup existing data
                CREATE TABLE IF NOT EXISTS assignment_archives_backup AS 
                SELECT * FROM assignment_archives;
                
                -- Drop the old table
                DROP TABLE IF EXISTS assignment_archives;
                
                -- Create the new table with proper constraints
                CREATE TABLE assignment_archives (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    archive_name TEXT NOT NULL,
                    exam_id INTEGER NOT NULL,
                    exam_label TEXT NOT NULL,
                    exam_session_type TEXT,
                    period_start_date TEXT NOT NULL,
                    period_end_date TEXT NOT NULL,
                    student_id INTEGER NOT NULL,
                    student_matricule TEXT,
                    student_full_name TEXT NOT NULL,
                    student_promotion_id INTEGER,
                    student_promotion_name TEXT,
                    student_section_id INTEGER,
                    student_section_name TEXT,
                    room_id INTEGER NOT NULL,
                    room_name TEXT NOT NULL,
                    seat_number INTEGER NOT NULL,
                    qr_token TEXT,
                    archived_by INTEGER NOT NULL,
                    archived_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (exam_id) REFERENCES exams(id) ON DELETE CASCADE,
                    FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
                    FOREIGN KEY (room_id) REFERENCES rooms(id) ON DELETE CASCADE,
                    FOREIGN KEY (archived_by) REFERENCES users(id) ON DELETE CASCADE
                );
                
                -- Restore valid data (where all NOT NULL fields have values)
                INSERT INTO assignment_archives 
                SELECT * FROM assignment_archives_backup 
                WHERE exam_id IS NOT NULL 
                  AND exam_label IS NOT NULL
                  AND period_start_date IS NOT NULL
                  AND period_end_date IS NOT NULL
                  AND student_id IS NOT NULL
                  AND student_full_name IS NOT NULL
                  AND room_id IS NOT NULL
                  AND room_name IS NOT NULL
                  AND seat_number IS NOT NULL;
                
                -- Drop backup
                DROP TABLE IF EXISTS assignment_archives_backup;
            """)
            conn.commit()
            print("✓ assignment_archives schema updated successfully")
    
    conn.close()
except Exception as e:
    print(f"Migration assignment_archives error: {e}")

# Migration pour ajouter le support du statut 'malade' dans course_attendance
try:
    conn = get_connection()
    cur = conn.cursor()
    
    # Récréer la table course_attendance avec les nouveaux statuts
    cur.execute("PRAGMA table_info(course_attendance)")
    cols = {c[1]: c for c in cur.fetchall()}
    
    # Vérifier si la migration est nécessaire (CHECK constraint ne contient pas 'malade')
    cur.execute(".schema course_attendance" if False else "SELECT sql FROM sqlite_master WHERE type='table' AND name='course_attendance'")
    schema = cur.fetchone()
    
    if schema and 'malade' not in str(schema):
        # Créer une nouvelle table avec les bons statuts
        cur.executescript("""
            -- Sauvegarder les données existantes
            CREATE TABLE course_attendance_backup AS SELECT * FROM course_attendance;
            
            -- Supprimer l'ancienne table
            DROP TABLE course_attendance;
            
            -- Créer la nouvelle table avec les statuts corrects
            CREATE TABLE course_attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                course_schedule_id INTEGER NOT NULL,
                student_id INTEGER NOT NULL,
                attendance_date TEXT NOT NULL,
                session_type TEXT NOT NULL CHECK(session_type IN ('matin', 'apres-midi', 'unique')),
                status TEXT NOT NULL CHECK(status IN ('present', 'absent', 'malade', 'retard')),
                recorded_by INTEGER NOT NULL,
                recorded_at TEXT DEFAULT CURRENT_TIMESTAMP,
                notes TEXT,
                FOREIGN KEY (course_schedule_id) REFERENCES course_schedules(id) ON DELETE CASCADE,
                FOREIGN KEY (student_id) REFERENCES students(id) ON DELETE CASCADE,
                FOREIGN KEY (recorded_by) REFERENCES users(id) ON DELETE RESTRICT,
                UNIQUE(course_schedule_id, student_id, attendance_date, session_type)
            );
            
            -- Restaurer les données
            INSERT INTO course_attendance SELECT * FROM course_attendance_backup;
            
            -- Supprimer la sauvegarde
            DROP TABLE course_attendance_backup;
        """)
        conn.commit()
        print("Migration: course_attendance mise à jour avec le statut 'malade'")
    
    conn.close()
except Exception as e:
    print(f"Migration course_attendance: {e}")
