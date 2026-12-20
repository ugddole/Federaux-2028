from flask import Flask, render_template, request, redirect, url_for, flash, jsonify, send_file, abort
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
import sqlite3, qrcode, os, uuid, csv, json, unicodedata, tempfile, re, shutil, threading, time, glob
import urllib.request, urllib.error
from datetime import datetime, timedelta
from io import BytesIO, StringIO
import base64
from fpdf import FPDF
from PIL import Image, ImageDraw, ImageFont
import zipfile
from functools import wraps
from excel_export import build_export_workbook
from google_login import init_google_login, emails_env

app = Flask(__name__)
def _cle_secrete():
    """Clé de signature des sessions : variable SECRET_KEY, sinon clé aléatoire gardée à côté
    de la base (volume Railway). Elle ne doit plus figurer dans le code (dépôt public)."""
    cle = os.environ.get('SECRET_KEY')
    if cle:
        return cle
    chemin = os.path.join(os.path.dirname(os.path.abspath(os.environ.get('DATABASE_PATH', 'dole2028.db'))),
                          'secret_key.txt')
    try:
        with open(chemin) as f:
            cle = f.read().strip()
    except OSError:
        cle = ''
    if not cle:
        cle = uuid.uuid4().hex + uuid.uuid4().hex
        try:
            with open(chemin, 'w') as f:
                f.write(cle)
        except OSError:
            pass
    return cle

app.secret_key = _cle_secrete()

login_manager = LoginManager(app)
login_manager.login_view = 'login'
login_manager.login_message = 'Veuillez vous connecter.'
login_manager.login_message_category = 'warning'

DATABASE = os.environ.get('DATABASE_PATH', 'dole2028.db')
BACKUPS_DIR = os.environ.get('BACKUPS_DIR', 'backups')
os.makedirs(BACKUPS_DIR, exist_ok=True)
BACKUP_INTERVAL_SECONDS = 3600  # sauvegarde automatique toutes les heures
BACKUP_KEEP_COUNT = 72          # conserve les 72 dernières (3 jours à raison d'une/heure)

# ── EMAIL (API Brevo, en HTTPS — le SMTP sortant est bloqué par Railway) ──────
BREVO_API_KEY = os.environ.get('BREVO_API_KEY', '')
SMTP_FROM = os.environ.get('SMTP_FROM', os.environ.get('SMTP_USER', ''))
SMTP_FROM_NAME = os.environ.get('SMTP_FROM_NAME', 'Dole 2028')
EMAIL_ENABLED = bool(BREVO_API_KEY and SMTP_FROM)
BADGES_DIR = 'badges'
QR_DIR = os.path.join('static', 'qr')
TMP_DIR  = os.path.join('static', 'tmp')
os.makedirs(BADGES_DIR, exist_ok=True)
os.makedirs(QR_DIR, exist_ok=True)
os.makedirs(TMP_DIR, exist_ok=True)

# ── DATABASE ──────────────────────────────────────────────────────────────────
def get_db():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn

PER_PAGE = 30

def backup_db():
    """Copie le fichier de base de données vers le dossier de sauvegardes, horodaté."""
    try:
        if not os.path.exists(DATABASE):
            return None
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        dest = os.path.join(BACKUPS_DIR, f'dole2028_{stamp}.db')
        shutil.copy2(DATABASE, dest)
        # purge des sauvegardes les plus anciennes au-delà de BACKUP_KEEP_COUNT
        backups = sorted(glob.glob(os.path.join(BACKUPS_DIR, 'dole2028_*.db')))
        for old in backups[:-BACKUP_KEEP_COUNT]:
            try:
                os.remove(old)
            except OSError:
                pass
        return dest
    except Exception as e:
        print(f'[backup] échec de la sauvegarde : {e}')
        return None

def _backup_loop():
    while True:
        time.sleep(BACKUP_INTERVAL_SECONDS)
        backup_db()

def start_backup_thread():
    # Remarque : en mode debug avec le reloader Flask, cette fonction peut être
    # appelée deux fois (process parent + process enfant rechargé), ce qui démarre
    # deux threads de sauvegarde redondants — sans conséquence (backup_db() est
    # idempotente, juste un peu de travail disque en double toutes les heures).
    t = threading.Thread(target=_backup_loop, daemon=True)
    t.start()

def send_email(to_email, subject, html_body):
    """Envoie un email via l'API HTTPS de Brevo. Retourne True/False. N'interrompt
    jamais l'appelant en cas d'échec (compte créé même si l'email ne part pas) —
    juste loggé en console.
    (Le SMTP sortant classique est bloqué par Railway sur tous les plans, d'où
    le passage par une API HTTPS.)"""
    if not EMAIL_ENABLED:
        print(f'[email] Brevo non configuré — email à {to_email} non envoyé ("{subject}").')
        return False
    try:
        payload = json.dumps({
            'sender': {'name': SMTP_FROM_NAME, 'email': SMTP_FROM},
            'to': [{'email': to_email}],
            'subject': subject,
            'htmlContent': html_body,
        }).encode('utf-8')
        req = urllib.request.Request(
            'https://api.brevo.com/v3/smtp/email',
            data=payload,
            method='POST',
            headers={
                'accept': 'application/json',
                'api-key': BREVO_API_KEY,
                'content-type': 'application/json',
            },
        )
        with urllib.request.urlopen(req, timeout=15) as resp:
            resp.read()
        return True
    except urllib.error.HTTPError as e:
        detail = e.read().decode('utf-8', errors='replace')
        print(f'[email] échec d\'envoi à {to_email} : HTTP {e.code} — {detail}')
        return False
    except Exception as e:
        print(f'[email] échec d\'envoi à {to_email} : {e}')
        return False

def send_email_async(to_email, subject, html_body):
    """Envoie l'email dans un thread séparé pour ne jamais ralentir la réponse HTTP
    (le SMTP peut être lent) ni faire échouer la création de compte."""
    t = threading.Thread(target=send_email, args=(to_email, subject, html_body), daemon=True)
    t.start()

def send_welcome_email(email, prenom, nom, password, login_url):
    subject = 'Bienvenue sur Dole 2028 — vos identifiants de connexion'
    html = f'''
    <div style="font-family:Arial,sans-serif;max-width:480px;margin:0 auto;">
      <div style="background:#E2007A;padding:20px;text-align:center;border-radius:10px 10px 0 0;">
        <h1 style="color:#fff;margin:0;font-size:20px;">DOLE 2028</h1>
        <p style="color:#fff;margin:4px 0 0;font-size:12px;">Manifestation Nationale FSCF</p>
      </div>
      <div style="background:#fff;padding:24px;border:1px solid #eee;border-top:none;border-radius:0 0 10px 10px;">
        <p>Bonjour {prenom},</p>
        <p>Un compte a été créé pour vous sur l'application <strong>Dole 2028</strong>. Voici vos identifiants de connexion :</p>
        <table style="width:100%;background:#f8f9fa;border-radius:8px;padding:12px;margin:16px 0;border-collapse:collapse;">
          <tr><td style="padding:6px 12px;color:#888;font-size:13px;">Email</td><td style="padding:6px 12px;font-weight:bold;">{email}</td></tr>
          <tr><td style="padding:6px 12px;color:#888;font-size:13px;">Mot de passe</td><td style="padding:6px 12px;font-weight:bold;">{password}</td></tr>
        </table>
        <p style="font-size:13px;color:#888;">Pour des raisons de sécurité, il vous sera demandé de choisir un nouveau mot de passe dès votre première connexion.</p>
        <div style="text-align:center;margin:24px 0;">
          <a href="{login_url}" style="background:#E2007A;color:#fff;padding:12px 28px;border-radius:8px;text-decoration:none;font-weight:bold;">Se connecter</a>
        </div>
        <p style="font-size:12px;color:#aaa;">À bientôt à Dole !</p>
      </div>
    </div>
    '''
    send_email_async(email, subject, html)

def init_db():
    conn = get_db()
    c = conn.cursor()
    c.executescript('''
        CREATE TABLE IF NOT EXISTS droits_config (
            resource_type TEXT NOT NULL,
            resource_key TEXT NOT NULL,
            droit TEXT NOT NULL,
            PRIMARY KEY (resource_type, resource_key, droit)
        );
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            nom TEXT NOT NULL,
            prenom TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'participant',
            created_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS participants (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            club TEXT NOT NULL,
            region TEXT DEFAULT '',
            categorie TEXT NOT NULL,
            numero_dossard TEXT UNIQUE,
            qr_token TEXT UNIQUE,
            badge_generated INTEGER DEFAULT 0,
            notes TEXT DEFAULT '',
            FOREIGN KEY (user_id) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS benevoles (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            telephone TEXT DEFAULT '',
            tshirt TEXT DEFAULT 'M',
            notes TEXT DEFAULT '',
            qr_token TEXT UNIQUE,
            badge_generated INTEGER DEFAULT 0,
            FOREIGN KEY (user_id) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS juges (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            club TEXT NOT NULL,
            region TEXT DEFAULT '',
            categorie TEXT NOT NULL,
            numero_dossard TEXT UNIQUE,
            qr_token TEXT UNIQUE,
            badge_generated INTEGER DEFAULT 0,
            notes TEXT DEFAULT '',
            telephone TEXT DEFAULT '',
            repas_samedi_midi INTEGER DEFAULT 0,
            repas_samedi_soir INTEGER DEFAULT 0,
            soiree_juges INTEGER DEFAULT 0,
            collation_dimanche_midi INTEGER DEFAULT 0,
            FOREIGN KEY (user_id) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS missions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nom TEXT NOT NULL,
            description TEXT DEFAULT '',
            site TEXT NOT NULL,
            jour TEXT NOT NULL,
            heure_debut TEXT NOT NULL,
            heure_fin TEXT NOT NULL,
            nb_places INTEGER DEFAULT 1,
            couleur TEXT DEFAULT '#E2007A'
        );
        CREATE TABLE IF NOT EXISTS affectations (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            benevole_id INTEGER NOT NULL,
            mission_id INTEGER NOT NULL,
            UNIQUE(benevole_id, mission_id),
            FOREIGN KEY (benevole_id) REFERENCES benevoles(id),
            FOREIGN KEY (mission_id) REFERENCES missions(id)
        );
        CREATE TABLE IF NOT EXISTS programme (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            categorie TEXT NOT NULL,
            site TEXT NOT NULL,
            jour TEXT NOT NULL,
            heure_debut TEXT NOT NULL,
            heure_fin TEXT NOT NULL,
            nb_gymnastes INTEGER DEFAULT 0,
            notes TEXT DEFAULT '',
            ordre INTEGER DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS forum_categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nom TEXT NOT NULL,
            description TEXT DEFAULT '',
            icon TEXT DEFAULT '💬',
            ordre INTEGER DEFAULT 0
        );
        CREATE TABLE IF NOT EXISTS forum_questions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            auteur_id INTEGER NOT NULL,
            categorie_id INTEGER NOT NULL,
            titre TEXT NOT NULL,
            contenu TEXT NOT NULL,
            created_at TEXT DEFAULT (datetime('now')),
            is_resolved INTEGER DEFAULT 0,
            FOREIGN KEY (auteur_id) REFERENCES users(id),
            FOREIGN KEY (categorie_id) REFERENCES forum_categories(id)
        );
        CREATE TABLE IF NOT EXISTS forum_reponses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            question_id INTEGER NOT NULL,
            auteur_id INTEGER NOT NULL,
            contenu TEXT NOT NULL,
            created_at TEXT DEFAULT (datetime('now')),
            is_best INTEGER DEFAULT 0,
            FOREIGN KEY (question_id) REFERENCES forum_questions(id),
            FOREIGN KEY (auteur_id) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS access_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            participant_id INTEGER,
            scanner_id INTEGER,
            qr_token TEXT,
            timestamp TEXT DEFAULT (datetime('now')),
            site TEXT DEFAULT 'Entrée principale',
            statut TEXT DEFAULT 'ok'
        );
        CREATE TABLE IF NOT EXISTS taches (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            titre TEXT NOT NULL,
            description TEXT DEFAULT '',
            statut TEXT DEFAULT 'todo',
            priorite TEXT DEFAULT 'normale',
            echeance TEXT DEFAULT '',
            created_at TEXT DEFAULT (datetime('now')),
            created_by INTEGER,
            FOREIGN KEY (created_by) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS sous_taches (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            tache_id INTEGER NOT NULL,
            titre TEXT NOT NULL,
            statut TEXT DEFAULT 'todo',
            created_at TEXT DEFAULT (datetime('now')),
            FOREIGN KEY (tache_id) REFERENCES taches(id)
        );
        CREATE TABLE IF NOT EXISTS responsable_categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            categorie TEXT NOT NULL,
            UNIQUE(user_id, categorie),
            FOREIGN KEY (user_id) REFERENCES users(id)
        );
        CREATE TABLE IF NOT EXISTS budget_lignes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            categorie TEXT NOT NULL,
            code TEXT DEFAULT '',
            poste TEXT NOT NULL,
            detail TEXT DEFAULT '',
            cout_estime REAL DEFAULT 0,
            subvention_prevue REAL DEFAULT 0,
            reste_a_charge_prevu REAL DEFAULT 0,
            cout_reel REAL DEFAULT 0,
            subvention_recue REAL DEFAULT 0,
            statut TEXT DEFAULT 'prevu',
            notes TEXT DEFAULT '',
            updated_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS materiel (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            intitule TEXT NOT NULL,
            description TEXT DEFAULT '',
            fournisseur TEXT DEFAULT '',
            quantite INTEGER DEFAULT 1,
            statut TEXT DEFAULT 'a_faire',
            created_at TEXT DEFAULT (datetime('now')),
            updated_at TEXT DEFAULT (datetime('now'))
        );
        CREATE TABLE IF NOT EXISTS contacts (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            societe TEXT DEFAULT '',
            nom TEXT NOT NULL,
            prenom TEXT DEFAULT '',
            fonction TEXT DEFAULT '',
            telephone TEXT DEFAULT '',
            email TEXT DEFAULT '',
            description TEXT DEFAULT '',
            created_at TEXT DEFAULT (datetime('now')),
            updated_at TEXT DEFAULT (datetime('now'))
        );
    ''')
    conn.commit()
    conn.close()

# ── Valeurs de départ, reproduisant les règles qui existaient avant le passage
# à la matrice éditable — ne s'appliquent que si la table est encore vide, pour
# ne jamais écraser des réglages que l'admin aurait déjà faits.
DEFAULT_DROITS_CONFIG = {
    ('page', 'participants'): {'participants', 'competition', 'organisation'},
    ('page', 'juges'): {'juges'},
    ('page', 'benevoles'): set(),  # ouvert à tout utilisateur connecté
    ('page', 'planning'): {'organisation', 'communication'},
    ('page', 'programme'): {'competition', 'participants', 'communication', 'organisation', 'role_juge'},
    ('page', 'forum'): {'communication', 'organisation', 'role_juge'},
    ('page', 'scanner'): {'competition', 'organisation', 'juges', 'staff'},
    ('page', 'taches'): {'organisation', 'communication', 'staff'},
    ('page', 'materiel'): {'organisation', 'communication', 'staff'},
    ('page', 'contacts'): {'organisation', 'communication', 'administration', 'staff'},
    ('page', 'budget'): {'organisation', 'staff'},
    ('page', 'programme_national'): {'organisation', 'administration'},
    ('page', 'reunions'): {'organisation', 'administration'},
    ('page', 'idees'): {'communication', 'organisation', 'administration'},
    ('page', 'organigramme'): {'communication', 'organisation', 'administration', 'staff'},
    ('forum_cat', 'Bénévoles'): {'organisation', 'communication', 'staff'},
    ('forum_cat', 'Technique & Matériel'): {'organisation', 'communication', 'staff'},
}

def seed_droits_config_if_empty():
    conn = get_db()
    count = conn.execute('SELECT COUNT(*) FROM droits_config').fetchone()[0]
    if count == 0:
        for (rtype, rkey), droits in DEFAULT_DROITS_CONFIG.items():
            for d in droits:
                conn.execute(
                    'INSERT OR IGNORE INTO droits_config (resource_type,resource_key,droit) VALUES (?,?,?)',
                    (rtype, rkey, d))
        conn.commit()
    conn.close()

ORGANIGRAMME_DEPART = [
    ('Administration et finances', [('Administrative', 1), ('Finances', 1), ('Partenariats publics et privés', 0)]),
    ('Communication', [('Communication', 0), ('Presse', 0), ('Publicité et programme', 1)]),
    ('Accueil et restauration', [('Accueil', 1), ('Hébergement', 1), ('Restauration', 1), ('Buvette et bar', 1)]),
    ('Logistique et sécurité', [('Logistique', 1), ('Transport', 0), ('Sécurité', 1), ('Développement durable', 0)]),
    ('Animation et protocole', [('Protocole / Récompenses', 0), ('Décoration', 0), ('Fête de nuit', 0)]),
]

def migrate_db():
    conn = get_db()
    c = conn.cursor()

    # Migrations
    try:
        c.execute("ALTER TABLE taches ADD COLUMN mission_id INTEGER DEFAULT NULL REFERENCES missions(id)")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE missions ADD COLUMN parent_id INTEGER DEFAULT NULL REFERENCES missions(id)")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE taches ADD COLUMN categorie TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE taches ADD COLUMN responsable_id INTEGER DEFAULT NULL REFERENCES users(id)")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE taches ADD COLUMN delai_libelle TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE taches ADD COLUMN lien TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE users ADD COLUMN droits TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE taches ADD COLUMN lien TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass
    try:
         c.execute("ALTER TABLE sous_taches ADD COLUMN lien TEXT DEFAULT ''")
         conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE sous_taches ADD COLUMN responsable_id INTEGER DEFAULT NULL REFERENCES users(id)")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE users ADD COLUMN must_change_password INTEGER DEFAULT 0")
        conn.commit()
    except Exception:
        pass
    for col in ('repas_samedi_midi', 'repas_samedi_soir', 'gala', 'collation_dimanche_midi'):
        try:
            c.execute(f"ALTER TABLE participants ADD COLUMN {col} INTEGER DEFAULT 0")
            conn.commit()
        except Exception:
            pass
    try:
        c.execute("ALTER TABLE access_logs ADD COLUMN juge_id INTEGER DEFAULT NULL")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE access_logs ADD COLUMN benevole_id INTEGER DEFAULT NULL")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE juges ADD COLUMN telephone TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE benevoles ADD COLUMN qr_token TEXT")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE benevoles ADD COLUMN badge_generated INTEGER DEFAULT 0")
        conn.commit()
    except Exception:
        pass
    # génère un qr_token pour les bénévoles existants qui n'en ont pas encore (migration antérieure à cette fonctionnalité)
    try:
        rows = c.execute("SELECT id FROM benevoles WHERE qr_token IS NULL OR qr_token=''").fetchall()
        for r in rows:
            c.execute("UPDATE benevoles SET qr_token=? WHERE id=?", (str(uuid.uuid4()), r['id']))
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE participants ADD COLUMN telephone TEXT DEFAULT ''")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE materiel ADD COLUMN statut TEXT DEFAULT 'a_faire'")
        conn.commit()
    except Exception:
        pass
    # Documents de la manifestation (page « Documents ») : fichiers déposés par le comité
    c.execute('''CREATE TABLE IF NOT EXISTS documents (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        titre TEXT NOT NULL,
        description TEXT DEFAULT '',
        fichier TEXT NOT NULL,          -- nom du fichier stocké (uuid + extension)
        nom_original TEXT NOT NULL,
        taille INTEGER DEFAULT 0,
        token TEXT NOT NULL UNIQUE,     -- lien de partage (non devinable)
        created_at TEXT DEFAULT (datetime('now'))
    )''')
    conn.commit()
    try:
        # Commission du comité d'organisation (id d'une ligne type='commission' de la table organigramme)
        c.execute("ALTER TABLE materiel ADD COLUMN commission_id INTEGER DEFAULT NULL")
        conn.commit()
    except Exception:
        pass
    try:
        c.execute("ALTER TABLE participants ADD COLUMN coach_id INTEGER DEFAULT NULL REFERENCES participants(id)")
        conn.commit()
    except Exception:
        pass

    # --- Secours : réinitialisation du mot de passe admin ---
    # Si la variable Railway RESET_ADMIN_PASSWORD existe, le mot de passe du
    # premier compte admin est remplacé par cette valeur au démarrage.
    # A SUPPRIMER de Railway une fois connecté.
    _reset_pwd = os.environ.get('RESET_ADMIN_PASSWORD')
    if _reset_pwd:
        _adm = c.execute("SELECT id, email FROM users WHERE role='admin' ORDER BY id LIMIT 1").fetchone()
        if _adm:
            c.execute("UPDATE users SET password_hash=? WHERE id=?",
                      (generate_password_hash(_reset_pwd), _adm['id']))
            conn.commit()
            print('RESET ADMIN: mot de passe réinitialisé pour', _adm['email'], flush=True)

    if not c.execute("SELECT id FROM users WHERE email='admin@dole2028.fr'").fetchone():
        c.execute("INSERT INTO users (email,password_hash,nom,prenom,role) VALUES (?,?,?,?,?)",
                  ('admin@dole2028.fr', generate_password_hash('admin2028'), 'Admin', 'Dole 2028', 'admin'))
        c.executemany("INSERT INTO forum_categories (nom,description,icon,ordre) VALUES (?,?,?,?)", [
            ('Informations générales', 'Questions générales sur la manifestation', '📋', 1),
            ('Compétition', 'Règlements, épreuves, catégories', '🤸', 2),
            ('Hébergement & Transport', 'Logistique, hôtels, navettes', '🏨', 3),
            ('Bénévoles', 'Organisation, missions, planning', '🙋', 4),
            ('Technique & Matériel', 'Questions techniques sur le site', '⚙️', 5),
        ])
        c.executemany("INSERT INTO missions (nom,description,site,jour,heure_debut,heure_fin,nb_places,couleur) VALUES (?,?,?,?,?,?,?,?)", [
            ('Accueil entrée matin','Accueil des participants à l\'entrée','Dole Expo','Samedi 1er Juillet','07:00','09:00',4,'#E2007A'),
            ('Contrôle accès badges','Vérification QR codes entrée','Dole Expo','Samedi 1er Juillet','07:30','18:00',6,'#0066CC'),
            ('Service restauration midi','Repas de midi participants','Dole Expo','Samedi 1er Juillet','12:00','14:00',8,'#009944'),
            ('Encadrement défilé','Encadrement du défilé centre-ville','Centre-ville','Dimanche 2 Juillet','08:30','11:00',5,'#6a0dad'),
            ('Podium et cérémonie','Gestion du podium remise des prix','Stade Robert Bobin','Dimanche 2 Juillet','10:00','13:30',4,'#009944'),
            ('Accueil associations','Enregistrement des délégations','Dole Expo','Vendredi 30 Juin','15:00','20:00',4,'#E2007A'),
        ])
        c.executemany("INSERT INTO programme (categorie,site,jour,heure_debut,heure_fin,nb_gymnastes,notes,ordre) VALUES (?,?,?,?,?,?,?,?)", [
            ('Poussines / Benjamines','Dole Expo','Samedi 1er Juillet','09:00','10:30',180,'',1),
            ('Minimes Féminines','Dole Expo','Samedi 1er Juillet','09:30','11:30',250,'',2),
            ('Cadettes','Dole Expo','Samedi 1er Juillet','10:30','12:30',220,'',3),
            ('Juniors Féminines','Dole Expo','Samedi 1er Juillet','14:00','15:45',200,'',4),
            ('Séniors Féminines','Dole Expo','Samedi 1er Juillet','15:30','17:00',150,'',5),
            ('Grand Mouvement d\'Ensemble','Stade Robert Bobin','Dimanche 2 Juillet','11:30','12:15',1800,'Toutes catégories',6),
            ('Cérémonie Remise des Prix','Stade Robert Bobin','Dimanche 2 Juillet','12:15','13:15',1800,'',7),
        ])

    try:
        c.execute('''CREATE TABLE IF NOT EXISTS reunions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            titre TEXT NOT NULL DEFAULT 'Réunion d''organisation',
            date TEXT NOT NULL,
            heure TEXT DEFAULT '',
            lieu TEXT DEFAULT '',
            ordre_du_jour TEXT DEFAULT '',
            compte_rendu TEXT DEFAULT '',
            created_at TEXT DEFAULT (datetime('now')),
            created_by INTEGER,
            FOREIGN KEY (created_by) REFERENCES users(id)
        )''')
        conn.commit()
    except Exception:
        pass
    # seed_droits_config_if_empty() ne tourne que si la table droits_config est
    # encore vide — sur une base déjà initialisée, on force ici l'entrée par
    # défaut pour "reunions" (organisation + administration uniquement).
    try:
        for d in ('organisation', 'administration'):
            c.execute("INSERT OR IGNORE INTO droits_config (resource_type,resource_key,droit) VALUES ('page','reunions',?)", (d,))
        conn.commit()
    except Exception:
        pass

    # ── Boîte à idées ──
    try:
        c.execute('''CREATE TABLE IF NOT EXISTS idees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            titre TEXT NOT NULL,
            description TEXT DEFAULT '',
            categorie TEXT DEFAULT '',
            statut TEXT DEFAULT 'nouvelle',
            reponse TEXT DEFAULT '',
            created_by INTEGER,
            created_at TEXT DEFAULT (datetime('now')),
            updated_at TEXT DEFAULT (datetime('now')),
            FOREIGN KEY (created_by) REFERENCES users(id)
        )''')
        conn.commit()
    except Exception:
        pass
    # Droits par défaut de la Boîte à idées, posés UNE SEULE FOIS : si l'admin
    # modifie ensuite la ligne dans /admin/droits, ses réglages sont conservés.
    try:
        deja = c.execute("SELECT COUNT(*) FROM droits_config WHERE resource_type='page' AND resource_key='idees'").fetchone()[0]
        if not deja:
            for d in ('communication', 'organisation', 'administration'):
                c.execute("INSERT OR IGNORE INTO droits_config (resource_type,resource_key,droit) VALUES ('page','idees',?)", (d,))
            conn.commit()
    except Exception:
        pass

    # ── Organigramme du comité d'organisation ──
    c.execute('''CREATE TABLE IF NOT EXISTS organigramme (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        type TEXT NOT NULL,              -- responsable | pole | commission
        parent_id INTEGER,               -- pôle d'une commission
        titre TEXT DEFAULT '',
        prenom TEXT DEFAULT '',
        nom TEXT DEFAULT '',
        email TEXT DEFAULT '',
        telephone TEXT DEFAULT '',
        imperative INTEGER DEFAULT 0
    )''')
    # Structure de départ, créée une seule fois (les noms et coordonnées se
    # saisissent dans l'application : ils ne sont pas écrits dans le code).
    c.execute('BEGIN IMMEDIATE')
    if not c.execute('SELECT COUNT(*) FROM organigramme').fetchone()[0]:
        for _ in range(2):
            c.execute("INSERT INTO organigramme (type) VALUES ('responsable')")
        for pole, commissions in ORGANIGRAMME_DEPART:
            c.execute("INSERT INTO organigramme (type,titre) VALUES ('pole',?)", (pole,))
            pid = c.lastrowid
            for titre, imperative in commissions:
                c.execute("INSERT INTO organigramme (type,parent_id,titre,imperative) VALUES ('commission',?,?,?)",
                          (pid, titre, imperative))
        for d in ('communication', 'organisation', 'administration', 'staff'):
            c.execute("INSERT OR IGNORE INTO droits_config (resource_type,resource_key,droit) VALUES ('page','organigramme',?)", (d,))

    conn.commit()
    conn.close()

# ── USER MODEL ────────────────────────────────────────────────────────────────
DROITS_DISPONIBLES = ['participants', 'competition', 'communication', 'organisation', 'administration', 'juges']

class User(UserMixin):
    def __init__(self, row):
        self.id = row['id']
        self.email = row['email']
        self.nom = row['nom']
        self.prenom = row['prenom']
        self.role = row['role']
        self.droits = (row['droits'] or '').split(',') if row['droits'] else []
        self.must_change_password = bool(row['must_change_password']) if row['must_change_password'] is not None else False
    @property
    def is_admin(self): return self.role == 'admin'
    @property
    def is_staff(self): return self.role in ('admin', 'responsable')
    @property
    def full_name(self): return f"{self.prenom} {self.nom}"
    def has_droit(self, droit):
        return self.is_admin or droit in self.droits
    def categories(self):
        if not hasattr(self, '_categories'):
            conn = get_db()
            rows = conn.execute('SELECT categorie FROM responsable_categories WHERE user_id=?', (self.id,)).fetchall()
            conn.close()
            self._categories = [r['categorie'] for r in rows]
        return self._categories

@login_manager.user_loader
def load_user(uid):
    conn = get_db()
    row = conn.execute('SELECT * FROM users WHERE id=?', (uid,)).fetchone()
    conn.close()
    return User(row) if row else None

def can_edit(categorie):
    return current_user.is_admin or categorie in current_user.categories()
app.jinja_env.globals['can_edit'] = can_edit
app.jinja_env.globals['DROITS_DISPONIBLES'] = DROITS_DISPONIBLES

def require_droit(droit):
    def decorator(f):
        @wraps(f)
        def wrapped(*args, **kwargs):
            if not current_user.has_droit(droit):
                abort(403)
            return f(*args, **kwargs)
        return wrapped
    return decorator

def peut_gerer_contacts():
    """Lecture/écriture sur les Contacts : communication, organisation, administration, ou staff."""
    return (current_user.is_staff or current_user.has_droit('organisation')
            or current_user.has_droit('communication') or current_user.has_droit('administration'))

PAGE_DEFS = {
    'participants': {'url': 'participants_list', 'icon': 'bi-people-fill', 'label': 'Participants'},
    'juges': {'url': 'juges_list', 'icon': 'bi-award-fill', 'label': 'Juges'},
    'benevoles': {'url': 'benevoles_list', 'icon': 'bi-person-heart', 'label': 'Bénévoles'},
    'planning': {'url': 'planning', 'icon': 'bi-calendar-week-fill', 'label': 'Planning'},
    'programme': {'url': 'programme', 'icon': 'bi-list-columns-reverse', 'label': 'Programme'},
    'forum': {'url': 'forum', 'icon': 'bi-chat-dots-fill', 'label': 'Forum'},
    'scanner': {'url': 'scanner', 'icon': 'bi-qr-code-scan', 'label': 'Scanner'},
    'taches': {'url': 'taches_list', 'icon': 'bi-check2-square', 'label': 'Tâches'},
    'materiel': {'url': 'materiel_list', 'icon': 'bi-box-seam-fill', 'label': 'Matériel'},
    'contacts': {'url': 'contacts_list', 'icon': 'bi-person-lines-fill', 'label': 'Contacts'},
    'budget': {'url': 'budget_list', 'icon': 'bi-cash-coin', 'label': 'Budget'},
    'programme_national': {'url': 'programme_national', 'icon': 'bi-file-earmark-text-fill', 'label': 'Documents'},
    'reunions': {'url': 'reunions_list', 'icon': 'bi-calendar-event', 'label': 'Réunions'},
    'idees': {'url': 'idees_list', 'icon': 'bi-lightbulb-fill', 'label': 'Boîte à idées'},
    'organigramme': {'url': 'organigramme', 'icon': 'bi-diagram-3-fill', 'label': 'Organigramme'},
}
# 'administration' et 'droits_recap' restent volontairement hors matrice éditable
# (accès admin uniquement, en dur) pour qu'un mauvais réglage ne puisse jamais
# verrouiller l'accès à la page qui sert justement à corriger les réglages.
PAGE_DEFS_ADMIN_ONLY = {
    'administration': {'url': 'admin', 'icon': 'bi-gear-fill', 'label': 'Administration'},
    'droits_recap': {'url': 'admin_droits_config', 'icon': 'bi-shield-check', 'label': 'Gérer les droits'},
}

# Colonnes de la matrice de droits : les droits attribuables aux bénévoles,
# + deux profils calculés à partir du rôle (non cochables sur une fiche
# bénévole, mais utilisables comme condition d'accès dans la matrice).
PROFILS_CONFIG = DROITS_DISPONIBLES + ['role_juge', 'staff']
PROFILS_LABELS = {
    'participants': 'Participants', 'competition': 'Compétition', 'communication': 'Communication',
    'organisation': 'Organisation', 'administration': 'Administration', 'juges': 'Juges',
    'role_juge': 'Rôle : Juge', 'staff': 'Staff (admin/responsable)',
}

def get_droits_config():
    """Lit toute la table droits_config en une fois : {(resource_type, resource_key): {droits...}}"""
    conn = get_db()
    rows = conn.execute('SELECT resource_type, resource_key, droit FROM droits_config').fetchall()
    conn.close()
    config = {}
    for r in rows:
        config.setdefault((r['resource_type'], r['resource_key']), set()).add(r['droit'])
    return config

def get_profil_set(user):
    """Ensemble des 'profils' que possède cet utilisateur, pour comparaison avec
    les droits requis d'une ressource (OR logique : un seul en commun suffit)."""
    s = set(user.droits)
    if user.role == 'juge':
        s.add('role_juge')
    if user.is_staff:
        s.add('staff')
    return s

def est_autorise(resource_type, resource_key, user, config=None):
    if user.is_admin:
        return True
    if config is None:
        config = get_droits_config()
    requis = config.get((resource_type, resource_key))
    if not requis:
        return True  # ressource non configurée = ouverte à tout utilisateur connecté
    return bool(requis & get_profil_set(user))

def get_menus_visibles(user):
    """Renvoie les menus/pages disponibles pour cet utilisateur, en s'appuyant
    sur la matrice de droits configurable par l'admin (table droits_config)."""
    config = get_droits_config()
    menus = {}
    for key, info in PAGE_DEFS.items():
        menus[key] = dict(info)
        menus[key]['visible'] = est_autorise('page', key, user, config)
    for key, info in PAGE_DEFS_ADMIN_ONLY.items():
        menus[key] = dict(info)
        menus[key]['visible'] = user.is_admin
    return menus
app.jinja_env.globals['get_menus_visibles'] = get_menus_visibles
app.jinja_env.globals['est_autorise'] = est_autorise

# ── QR / BADGE ────────────────────────────────────────────────────────────────
def qr_to_base64(token):
    qr = qrcode.QRCode(version=1, box_size=10, border=3)
    qr.add_data(token)
    qr.make(fit=True)
    img = qr.make_image(fill_color='#1a1a2e', back_color='white')
    buf = BytesIO()
    img.save(buf, 'PNG')
    return base64.b64encode(buf.getvalue()).decode()

BADGE_SCALE = 10  # pixels par mm (badge rendu à 254 dpi environ, net sur smartphone)
FONT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'fonts')

def _mm(v):
    return int(round(v * BADGE_SCALE))

def _badge_font(bold, size_mm):
    """Police embarquée dans /fonts (DejaVu Sans) — ne dépend pas des polices
    installées sur le serveur Railway. size_mm est converti en taille pixel."""
    name = 'DejaVuSans-Bold.ttf' if bold else 'DejaVuSans.ttf'
    path = os.path.join(FONT_DIR, name)
    try:
        return ImageFont.truetype(path, _mm(size_mm))
    except Exception:
        return ImageFont.load_default()

def _center_text(draw, text, center_x, center_y, font, fill):
    bbox = draw.textbbox((0, 0), text, font=font)
    w, h = bbox[2] - bbox[0], bbox[3] - bbox[1]
    draw.text((center_x - w / 2 - bbox[0], center_y - h / 2 - bbox[1]), text, font=font, fill=fill)

def _draw_badge_image(header_color, categorie, prenom, nom, club, numero_dossard, qr_path,
                       options, numero_label='Dossard N°'):
    """Dessine un badge au format A6 (105x148mm) et retourne une image PIL (PNG)."""
    W, H = _mm(105), _mm(148)
    img = Image.new('RGB', (W, H), 'white')
    d = ImageDraw.Draw(img)

    # Bandeau titre
    d.rectangle([0, 0, W, _mm(30)], fill=header_color)
    _center_text(d, 'DOLE 2028', W / 2, _mm(10), _badge_font(True, 5), 'white')
    _center_text(d, 'Manifestation Nationale FSCF', W / 2, _mm(17), _badge_font(False, 3), 'white')
    _center_text(d, 'Gymnastique Artistique Feminine', W / 2, _mm(22.5), _badge_font(False, 3), 'white')

    # Bandeau catégorie
    d.rectangle([0, _mm(30), W, _mm(39)], fill=(26, 26, 46))
    _center_text(d, str(categorie).upper(), W / 2, _mm(35), _badge_font(True, 3.2), 'white')

    # Nom / prénom
    _center_text(d, str(prenom).upper(), W / 2, _mm(48.5), _badge_font(True, 6), (26, 26, 46))
    _center_text(d, str(nom).upper(), W / 2, _mm(58), _badge_font(True, 5.3), (26, 26, 46))

    # Club
    club_txt = str(club)
    if len(club_txt) > 42:
        club_txt = club_txt[:40] + '...'
    _center_text(d, club_txt, W / 2, _mm(67), _badge_font(False, 3.5), (80, 80, 80))

    # Bandeau numéro
    d.rectangle([_mm(4), _mm(73), _mm(101), _mm(82)], fill=(245, 245, 245))
    _center_text(d, f"{numero_label} {numero_dossard}", W / 2, _mm(77.7), _badge_font(True, 4.2), header_color)

    # Options repas / gala / soirée
    pill_w, pill_h, gap = 23.125, 8, 1.5
    x = 4.0
    y_pills = 85
    for label, active, color in options:
        x0, y0 = _mm(x), _mm(y_pills)
        x1, y1 = _mm(x + pill_w), _mm(y_pills + pill_h)
        if active:
            d.rectangle([x0, y0, x1, y1], fill=tuple(color))
            text_color = 'white'
        else:
            d.rectangle([x0, y0, x1, y1], outline=(210, 210, 210), width=max(1, _mm(0.2)))
            text_color = (190, 190, 190)
        _center_text(d, label, (x0 + x1) / 2, _mm(y_pills + 4.5), _badge_font(True, 2.5), text_color)
        x += pill_w + gap

    # QR code
    qr_size = _mm(46)
    qr_img = Image.open(qr_path).convert('RGB').resize((qr_size, qr_size))
    img.paste(qr_img, (int((W - qr_size) / 2), _mm(97)))

    # Pied de page
    _center_text(d, "Scanner ce badge pour valider l'acces", W / 2, _mm(145), _badge_font(False, 2.5), (160, 160, 160))
    d.rectangle([0, _mm(146), W, H], fill=header_color)

    return img

def _make_qr(token, path):
    qr = qrcode.QRCode(version=1, box_size=8, border=2)
    qr.add_data(token)
    qr.make(fit=True)
    qr.make_image(fill_color='#1a1a2e', back_color='white').save(path)

def generate_badge(p_id):
    conn = get_db()
    p = conn.execute('SELECT p.*,u.nom,u.prenom FROM participants p JOIN users u ON p.user_id=u.id WHERE p.id=?', (p_id,)).fetchone()
    conn.close()
    if not p:
        return None

    token = p['qr_token']
    if not token:
        # sécurité : génère un token à la volée si jamais il manque (anciens comptes / tests)
        token = str(uuid.uuid4())
        conn = get_db()
        conn.execute('UPDATE participants SET qr_token=? WHERE id=?', (token, p_id))
        conn.commit(); conn.close()

    qr_path = os.path.join(QR_DIR, f'qr_{p_id}.png')
    _make_qr(token, qr_path)

    options = [
        ('S.MIDI', bool(p['repas_samedi_midi']), (226, 0, 122)),
        ('S.SOIR', bool(p['repas_samedi_soir']), (0, 102, 204)),
        ('GALA', bool(p['gala']), (106, 13, 173)),
        ('D.MIDI', bool(p['collation_dimanche_midi']), (0, 153, 68)),
    ]
    img = _draw_badge_image((226, 0, 122), p['categorie'], p['prenom'], p['nom'], p['club'], p['numero_dossard'], qr_path, options,
                             numero_label='Licence N°')

    out = os.path.join(BADGES_DIR, f'badge_{p_id}.png')
    img.save(out, 'PNG')
    return out

def generate_badges_participants_all(only_missing=True):
    """Génère un fichier ZIP contenant le badge PNG de tous les participants
    (ou seulement ceux sans badge encore généré si only_missing=True)."""
    conn = get_db()
    sql = "SELECT p.*,u.nom,u.prenom FROM participants p JOIN users u ON p.user_id=u.id"
    if only_missing:
        sql += " WHERE p.badge_generated=0"
    sql += " ORDER BY u.nom,u.prenom"
    items = conn.execute(sql).fetchall()
    if not items:
        conn.close()
        return None, 0

    ids = []
    fichiers = []
    for p in items:
        token = p['qr_token']
        if not token:
            token = str(uuid.uuid4())
            conn.execute('UPDATE participants SET qr_token=? WHERE id=?', (token, p['id']))
            conn.commit()
        qr_path = os.path.join(QR_DIR, f'qr_{p["id"]}.png')
        _make_qr(token, qr_path)
        options = [
            ('S.MIDI', bool(p['repas_samedi_midi']), (226, 0, 122)),
            ('S.SOIR', bool(p['repas_samedi_soir']), (0, 102, 204)),
            ('GALA', bool(p['gala']), (106, 13, 173)),
            ('D.MIDI', bool(p['collation_dimanche_midi']), (0, 153, 68)),
        ]
        img = _draw_badge_image((226, 0, 122), p['categorie'], p['prenom'], p['nom'], p['club'], p['numero_dossard'], qr_path, options,
                                 numero_label='Licence N°')
        png_path = os.path.join(BADGES_DIR, f'badge_{p["id"]}.png')
        img.save(png_path, 'PNG')
        fichiers.append((png_path, f"{p['nom']}_{p['prenom']}_{p['numero_dossard']}.png"))
        ids.append(p['id'])

    conn.execute(f"UPDATE participants SET badge_generated=1 WHERE id IN ({','.join('?'*len(ids))})", ids)
    conn.commit(); conn.close()

    out = os.path.join(BADGES_DIR, f'badges_participants_{datetime.now().strftime("%Y%m%d_%H%M%S")}.zip')
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zf:
        for path, arcname in fichiers:
            zf.write(path, arcname)
    return out, len(ids)

def generate_badge_juge(j_id):
    conn = get_db()
    j = conn.execute('SELECT j.*,u.nom,u.prenom FROM juges j JOIN users u ON j.user_id=u.id WHERE j.id=?', (j_id,)).fetchone()
    conn.close()
    if not j:
        return None

    token = j['qr_token']
    if not token:
        token = str(uuid.uuid4())
        conn = get_db()
        conn.execute('UPDATE juges SET qr_token=? WHERE id=?', (token, j_id))
        conn.commit(); conn.close()

    qr_path = os.path.join(QR_DIR, f'qr_juge_{j_id}.png')
    _make_qr(token, qr_path)

    options = [
        ('S.MIDI', bool(j['repas_samedi_midi']), (226, 0, 122)),
        ('S.SOIR', bool(j['repas_samedi_soir']), (0, 102, 204)),
        ('SOIREE', bool(j['soiree_juges']), (106, 13, 173)),
        ('D.MIDI', bool(j['collation_dimanche_midi']), (0, 153, 68)),
    ]
    img = _draw_badge_image((106, 13, 173), j['categorie'], j['prenom'], j['nom'], j['club'], j['numero_dossard'], qr_path, options)

    out = os.path.join(BADGES_DIR, f'badge_juge_{j_id}.png')
    img.save(out, 'PNG')
    return out

def generate_badges_juges_all(only_missing=True):
    """Génère un fichier ZIP contenant le badge PNG de tous les juges
    (ou seulement ceux sans badge encore généré si only_missing=True)."""
    conn = get_db()
    sql = "SELECT j.*,u.nom,u.prenom FROM juges j JOIN users u ON j.user_id=u.id"
    if only_missing:
        sql += " WHERE j.badge_generated=0"
    sql += " ORDER BY u.nom,u.prenom"
    items = conn.execute(sql).fetchall()
    if not items:
        conn.close()
        return None, 0

    ids = []
    fichiers = []
    for j in items:
        token = j['qr_token']
        if not token:
            token = str(uuid.uuid4())
            conn.execute('UPDATE juges SET qr_token=? WHERE id=?', (token, j['id']))
            conn.commit()
        qr_path = os.path.join(QR_DIR, f'qr_juge_{j["id"]}.png')
        _make_qr(token, qr_path)
        options = [
            ('S.MIDI', bool(j['repas_samedi_midi']), (226, 0, 122)),
            ('S.SOIR', bool(j['repas_samedi_soir']), (0, 102, 204)),
            ('SOIREE', bool(j['soiree_juges']), (106, 13, 173)),
            ('D.MIDI', bool(j['collation_dimanche_midi']), (0, 153, 68)),
        ]
        img = _draw_badge_image((106, 13, 173), j['categorie'], j['prenom'], j['nom'], j['club'], j['numero_dossard'], qr_path, options)
        png_path = os.path.join(BADGES_DIR, f'badge_juge_{j["id"]}.png')
        img.save(png_path, 'PNG')
        fichiers.append((png_path, f"{j['nom']}_{j['prenom']}_{j['numero_dossard']}.png"))
        ids.append(j['id'])

    conn.execute(f"UPDATE juges SET badge_generated=1 WHERE id IN ({','.join('?'*len(ids))})", ids)
    conn.commit(); conn.close()

    out = os.path.join(BADGES_DIR, f'badges_juges_{datetime.now().strftime("%Y%m%d_%H%M%S")}.zip')
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zf:
        for path, arcname in fichiers:
            zf.write(path, arcname)
    return out, len(ids)

def generate_badge_benevole(b_id):
    conn = get_db()
    b = conn.execute('SELECT b.*,u.nom,u.prenom FROM benevoles b JOIN users u ON b.user_id=u.id WHERE b.id=?', (b_id,)).fetchone()
    conn.close()
    if not b:
        return None
    if not b['qr_token']:
        # sécurité : génère un token à la volée si jamais il manque (anciens comptes)
        token = str(uuid.uuid4())
        conn = get_db()
        conn.execute('UPDATE benevoles SET qr_token=? WHERE id=?', (token, b_id))
        conn.commit(); conn.close()
    else:
        token = b['qr_token']

    qr_path = os.path.join(QR_DIR, f'qr_benevole_{b_id}.png')
    _make_qr(token, qr_path)

    numero = f'B{2028}{b_id:04d}'
    img = _draw_badge_image((0, 153, 68), 'BÉNÉVOLE', b['prenom'], b['nom'], f"Taille T-shirt : {b['tshirt']}", numero,
                             qr_path, [], numero_label='N° Bénévole')

    out = os.path.join(BADGES_DIR, f'badge_benevole_{b_id}.png')
    img.save(out, 'PNG')
    return out

def generate_badges_benevoles_all(only_missing=True):
    """Génère un fichier ZIP contenant le badge PNG de tous les bénévoles
    (ou seulement ceux sans badge encore généré si only_missing=True)."""
    conn = get_db()
    sql = "SELECT b.*,u.nom,u.prenom FROM benevoles b JOIN users u ON b.user_id=u.id"
    if only_missing:
        sql += " WHERE b.badge_generated=0"
    sql += " ORDER BY u.nom,u.prenom"
    items = conn.execute(sql).fetchall()
    if not items:
        conn.close()
        return None, 0

    ids = []
    fichiers = []
    for b in items:
        token = b['qr_token'] or str(uuid.uuid4())
        if not b['qr_token']:
            conn.execute('UPDATE benevoles SET qr_token=? WHERE id=?', (token, b['id']))
        qr_path = os.path.join(QR_DIR, f'qr_benevole_{b["id"]}.png')
        _make_qr(token, qr_path)
        numero = f'B{2028}{b["id"]:04d}'
        img = _draw_badge_image((0, 153, 68), 'BÉNÉVOLE', b['prenom'], b['nom'], f"Taille T-shirt : {b['tshirt']}", numero,
                                 qr_path, [], numero_label='N° Bénévole')
        png_path = os.path.join(BADGES_DIR, f'badge_benevole_{b["id"]}.png')
        img.save(png_path, 'PNG')
        fichiers.append((png_path, f"{b['nom']}_{b['prenom']}_{numero}.png"))
        ids.append(b['id'])

    conn.execute(f"UPDATE benevoles SET badge_generated=1 WHERE id IN ({','.join('?'*len(ids))})", ids)
    conn.commit(); conn.close()

    out = os.path.join(BADGES_DIR, f'badges_benevoles_{datetime.now().strftime("%Y%m%d_%H%M%S")}.zip')
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zf:
        for path, arcname in fichiers:
            zf.write(path, arcname)
    return out, len(ids)

# ── AUTH ──────────────────────────────────────────────────────────────────────
def connexion_google(email, nom):
    """Qui entre avec Google ? Les comptes existants (même adresse e-mail), et les adresses
    de la variable ADMIN_EMAILS (créées administrateurs si besoin). Les autres sont refusés."""
    admins = emails_env('ADMIN_EMAILS')
    conn = get_db()
    row = conn.execute('SELECT * FROM users WHERE lower(email)=?', (email,)).fetchone()
    if row is None and email in admins:
        mots = (nom or email.split('@')[0]).split()
        prenom, nom_famille = (mots[0], ' '.join(mots[1:]) or '-') if mots else ('Admin', '-')
        conn.execute("INSERT INTO users (email,password_hash,nom,prenom,role) VALUES (?,?,?,?,'admin')",
                     (email, generate_password_hash(uuid.uuid4().hex), nom_famille, prenom))
        conn.commit()
        row = conn.execute('SELECT * FROM users WHERE lower(email)=?', (email,)).fetchone()
    elif row is not None and email in admins and row['role'] != 'admin':
        conn.execute("UPDATE users SET role='admin' WHERE id=?", (row['id'],))
        conn.commit()
        row = conn.execute('SELECT * FROM users WHERE id=?', (row['id'],)).fetchone()
    if row is None:
        conn.close()
        return None
    # Pas de mot de passe provisoire à changer quand on entre avec Google
    conn.execute('UPDATE users SET must_change_password=0 WHERE id=?', (row['id'],))
    conn.commit()
    row = conn.execute('SELECT * FROM users WHERE id=?', (row['id'],)).fetchone()
    conn.close()
    login_user(User(row), remember=True)
    return redirect(url_for('dashboard'))

init_google_login(app, on_login=connexion_google)

@app.route('/login', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('dashboard'))
    if request.method == 'POST':
        conn = get_db()
        row = conn.execute('SELECT * FROM users WHERE email=?', (request.form['email'].strip().lower(),)).fetchone()
        conn.close()
        if row and check_password_hash(row['password_hash'], request.form['password']):
            login_user(User(row), remember=True)
            return redirect(request.args.get('next') or url_for('dashboard'))
        flash('Email ou mot de passe incorrect.', 'danger')
    return render_template('login.html')

@app.route('/logout')
@login_required
def logout():
    logout_user()
    return redirect(url_for('login'))

@app.before_request
def force_password_change():
    if current_user.is_authenticated and getattr(current_user, 'must_change_password', False):
        allowed = {'change_password', 'logout', 'static'}
        if request.endpoint not in allowed:
            return redirect(url_for('change_password'))

@app.route('/change-password', methods=['GET', 'POST'])
@login_required
def change_password():
    if request.method == 'POST':
        conn = get_db()
        row = conn.execute('SELECT * FROM users WHERE id=?', (current_user.id,)).fetchone()
        current_pwd = request.form.get('current_password', '')
        new_pwd = request.form.get('new_password', '')
        confirm_pwd = request.form.get('confirm_password', '')

        if not check_password_hash(row['password_hash'], current_pwd):
            conn.close()
            flash('Mot de passe actuel incorrect.', 'danger')
            return render_template('change_password.html', hide_sidebar=True)
        if len(new_pwd) < 6:
            conn.close()
            flash('Le nouveau mot de passe doit contenir au moins 6 caractères.', 'danger')
            return render_template('change_password.html', hide_sidebar=True)
        if new_pwd != confirm_pwd:
            conn.close()
            flash('Les deux mots de passe ne correspondent pas.', 'danger')
            return render_template('change_password.html', hide_sidebar=True)

        conn.execute('UPDATE users SET password_hash=?, must_change_password=0 WHERE id=?',
                      (generate_password_hash(new_pwd), current_user.id))
        conn.commit()
        conn.close()
        flash('Mot de passe modifié avec succès.', 'success')
        return redirect(url_for('dashboard'))
    return render_template('change_password.html', hide_sidebar=True)

# ── DASHBOARD ─────────────────────────────────────────────────────────────────
@app.route('/')
@login_required
def dashboard():
    conn = get_db()
    
    # Stats participants par catégorie
    cats = conn.execute('SELECT categorie, COUNT(*) as cnt FROM participants GROUP BY categorie').fetchall()
    by_category = {c['categorie']: c['cnt'] for c in cats}
    total_participants = conn.execute('SELECT COUNT(*) FROM participants').fetchone()[0]
    
    # Tâches urgentes (échéance dans le mois)
    taches_urgentes = conn.execute('''
        SELECT COUNT(*) FROM taches 
        WHERE statut != 'termine' AND echeance IS NOT NULL 
        AND date(echeance) <= date('now', '+30 days')
    ''').fetchone()[0]
    
    stats = {
        'total_participants': total_participants,
        'by_category': by_category,
        'benevoles': conn.execute('SELECT COUNT(*) FROM benevoles').fetchone()[0],
        'juges': conn.execute('SELECT COUNT(*) FROM juges').fetchone()[0],
        'missions': conn.execute('SELECT COUNT(*) FROM missions').fetchone()[0],
        'questions': conn.execute('SELECT COUNT(*) FROM forum_questions').fetchone()[0],
        'badges': conn.execute('SELECT COUNT(*) FROM participants WHERE badge_generated=1').fetchone()[0],
        'scans': conn.execute("SELECT COUNT(*) FROM access_logs WHERE date(timestamp)=date('now')").fetchone()[0],
        'taches': conn.execute("SELECT COUNT(*) FROM taches WHERE statut != 'termine'").fetchone()[0],
        'taches_urgentes': taches_urgentes,
    }
    
    logs = conn.execute('''
        SELECT al.timestamp, al.site, al.statut, u.nom, u.prenom, p.categorie, p.numero_dossard
        FROM access_logs al
        JOIN participants p ON al.participant_id=p.id
        JOIN users u ON p.user_id=u.id
        UNION ALL
        SELECT al.timestamp, al.site, al.statut, u.nom, u.prenom, j.categorie, j.numero_dossard
        FROM access_logs al
        JOIN juges j ON al.juge_id=j.id
        JOIN users u ON j.user_id=u.id
        ORDER BY timestamp DESC LIMIT 8
    ''').fetchall()
    conn.close()
    menus = get_menus_visibles(current_user)
    orga = get_organigramme() if est_autorise('page', 'organigramme', current_user) else None
    return render_template('dashboard.html', stats=stats, logs=logs, menus=menus,
                           orga=orga, orga_gestion=peut_gerer_organigramme())

# ── PARTICIPANTS ──────────────────────────────────────────────────────────────
@app.route('/participants')
@login_required
def participants_list():
    if not est_autorise('page', 'participants', current_user): abort(403)
    conn = get_db()
    q, cat = request.args.get('q',''), request.args.get('cat','')
    page = max(1, request.args.get('page', 1, type=int))
    where = ' WHERE 1=1'
    params = []
    if q:
        where += ' AND (u.nom LIKE ? OR u.prenom LIKE ? OR p.club LIKE ? OR p.numero_dossard LIKE ?)'
        params += [f'%{q}%']*4
    if cat:
        where += ' AND p.categorie=?'
        params.append(cat)
    total = conn.execute(f'SELECT COUNT(*) FROM participants p JOIN users u ON p.user_id=u.id{where}', params).fetchone()[0]
    total_pages = max(1, (total + PER_PAGE - 1) // PER_PAGE)
    page = min(page, total_pages)
    sql = f'SELECT p.*,u.nom,u.prenom,u.email FROM participants p JOIN users u ON p.user_id=u.id{where} ORDER BY u.nom,u.prenom LIMIT ? OFFSET ?'
    items = conn.execute(sql, params + [PER_PAGE, (page-1)*PER_PAGE]).fetchall()
    cats = conn.execute('SELECT DISTINCT categorie FROM participants ORDER BY categorie').fetchall()
    conn.close()
    return render_template('participants_list.html', items=items, cats=cats, q=q, cat=cat,
                            page=page, total_pages=total_pages, total=total)

@app.route('/participants/export')
@login_required
def participants_export():
    if not (current_user.is_admin or current_user.has_droit('competition')): abort(403)
    conn = get_db()
    items = conn.execute('''
        SELECT p.*,u.nom,u.prenom,u.email FROM participants p
        JOIN users u ON p.user_id=u.id ORDER BY p.categorie, u.nom, u.prenom
    ''').fetchall()
    conn.close()

    headers = ['Dossard', 'Nom', 'Prénom', 'Email', 'Club', 'Région', 'Catégorie', 'Badge généré']
    rows = []
    for p in items:
        rows.append({
            'dossard': p['numero_dossard'] or '',
            'nom': p['nom'],
            'prenom': p['prenom'],
            'email': p['email'],
            'club': p['club'],
            'region': p['region'] or '',
            'categorie': p['categorie'],
            'badge': 'Oui' if p['badge_generated'] else 'Non',
        })

    wb = build_export_workbook(
        export_name="Gymnastes participants",
        headers=headers,
        rows=rows,
        category_field="categorie",
    )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'gymnastes_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

@app.route('/participants/new', methods=['GET','POST'])
@login_required
def participant_new():
    if not (current_user.is_admin or current_user.has_droit('competition')):
        abort(403)
    if request.method == 'POST':
        f = request.form
        email = f['email'].strip().lower()
        password = f.get('password','dole2028')
        conn = get_db()
        try:
            conn.execute('INSERT INTO users (email,password_hash,nom,prenom,role,must_change_password) VALUES (?,?,?,?,?,1)',
                (email, generate_password_hash(password),
                 f['nom'].strip(), f['prenom'].strip(), 'participant'))
            uid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            token = str(uuid.uuid4())
            count = conn.execute('SELECT COUNT(*) FROM participants').fetchone()[0]
            dossard = f.get('dossard','').strip() or f'D{2028}{count+1:04d}'
            coach_id = f.get('coach_id') or None
            conn.execute('''INSERT INTO participants
                (user_id,club,region,categorie,numero_dossard,qr_token,notes,telephone,coach_id,
                 repas_samedi_midi,repas_samedi_soir,gala,collation_dimanche_midi)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)''',
                (uid, f['club'].strip(), f.get('region','').strip(), f['categorie'].strip(), dossard, token, f.get('notes',''), f.get('telephone','').strip(), coach_id,
                 1 if f.get('repas_samedi_midi') else 0,
                 1 if f.get('repas_samedi_soir') else 0,
                 1 if f.get('gala') else 0,
                 1 if f.get('collation_dimanche_midi') else 0))
            pid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            conn.commit(); conn.close()
            send_welcome_email(email, f['prenom'].strip(), f['nom'].strip(), password, url_for('login', _external=True))
            flash(f'Participant créé — Licence : {dossard}', 'success')
            return redirect(url_for('participant_detail', id=pid))
        except sqlite3.IntegrityError as e:
            conn.rollback(); conn.close()
            flash('Email ou dossard déjà utilisé.', 'danger')
    coachs = get_db().execute('''
        SELECT p.id, u.nom, u.prenom FROM participants p JOIN users u ON p.user_id=u.id
        WHERE p.categorie='Coach' ORDER BY u.nom, u.prenom
    ''').fetchall()
    return render_template('participant_form.html', action='new', item=None, cats=PARTICIPANT_CATEGORIES, coachs=coachs)

@app.route('/participants/<int:id>')
@login_required
def participant_detail(id):
    conn = get_db()
    p = conn.execute('''SELECT p.*, u.nom, u.prenom, u.email,
                        cu.nom AS coach_nom, cu.prenom AS coach_prenom, cp.telephone AS coach_telephone
                        FROM participants p
                        JOIN users u ON p.user_id=u.id
                        LEFT JOIN participants cp ON p.coach_id=cp.id
                        LEFT JOIN users cu ON cp.user_id=cu.id
                        WHERE p.id=?''', (id,)).fetchone()
    if not p: abort(404)
    logs = conn.execute('''
        SELECT al.*,su.nom snom,su.prenom sprenom FROM access_logs al
        LEFT JOIN users su ON al.scanner_id=su.id WHERE al.participant_id=? ORDER BY al.timestamp DESC
    ''', (id,)).fetchall()
    conn.close()
    qr = qr_to_base64(p['qr_token'])
    return render_template('participant_detail.html', p=p, qr=qr, logs=logs)

@app.route('/participants/<int:id>/edit', methods=['GET','POST'])
@login_required
def participant_edit(id):
    if not (current_user.is_admin or current_user.has_droit('competition')): abort(403)
    conn = get_db()
    p = conn.execute('SELECT p.*,u.nom,u.prenom,u.email FROM participants p JOIN users u ON p.user_id=u.id WHERE p.id=?',(id,)).fetchone()
    if not p: abort(404)
    if request.method == 'POST':
        f = request.form
        conn.execute('UPDATE users SET nom=?,prenom=? WHERE id=?',(f['nom'],f['prenom'],p['user_id']))
        coach_id = f.get('coach_id') or None
        conn.execute('''UPDATE participants SET club=?,region=?,categorie=?,numero_dossard=?,notes=?,telephone=?,coach_id=?,
                        repas_samedi_midi=?,repas_samedi_soir=?,gala=?,collation_dimanche_midi=? WHERE id=?''',
            (f['club'],f.get('region',''),f['categorie'],f['dossard'],f.get('notes',''),f.get('telephone','').strip(),coach_id,
             1 if f.get('repas_samedi_midi') else 0,
             1 if f.get('repas_samedi_soir') else 0,
             1 if f.get('gala') else 0,
             1 if f.get('collation_dimanche_midi') else 0,
             id))
        conn.commit(); conn.close()
        flash('Participant mis à jour.','success')
        return redirect(url_for('participant_detail', id=id))
    coachs = conn.execute('''
        SELECT p2.id, u2.nom, u2.prenom FROM participants p2 JOIN users u2 ON p2.user_id=u2.id
        WHERE p2.categorie='Coach' AND p2.id!=? ORDER BY u2.nom, u2.prenom
    ''', (id,)).fetchall()
    conn.close()
    return render_template('participant_form.html', action='edit', item=p, cats=PARTICIPANT_CATEGORIES, coachs=coachs)

@app.route('/participants/<int:id>/delete', methods=['POST'])
@login_required
def participant_delete(id):
    if not current_user.is_admin: return jsonify(error='Non autorisé'), 403
    conn = get_db()
    p = conn.execute('SELECT user_id FROM participants WHERE id=?',(id,)).fetchone()
    if p:
        conn.execute('DELETE FROM participants WHERE id=?',(id,))
        conn.execute('DELETE FROM users WHERE id=?',(p['user_id'],))
        conn.commit()
    conn.close()
    return jsonify(success=True)

@app.route('/participants/<int:id>/badge')
@login_required
def participant_badge(id):
    path = generate_badge(id)
    if not path: abort(404)
    conn = get_db()
    conn.execute('UPDATE participants SET badge_generated=1 WHERE id=?',(id,))
    p = conn.execute('SELECT u.nom,u.prenom FROM participants p JOIN users u ON p.user_id=u.id WHERE p.id=?',(id,)).fetchone()
    conn.commit(); conn.close()
    return send_file(path, as_attachment=True, download_name=f"badge_{p['prenom']}_{p['nom']}.png")

@app.route('/participants/badges/all')
@login_required
def participants_badges_all():
    if not (current_user.is_admin or current_user.has_droit('competition')): abort(403)
    only_missing = request.args.get('all') != '1'
    path, count = generate_badges_participants_all(only_missing=only_missing)
    if not path:
        flash('Aucun badge à générer (tous les participants ont déjà un badge).', 'warning')
        return redirect(url_for('participants_list'))
    flash(f'{count} badge(s) généré(s) dans une archive ZIP (PNG).', 'success')
    return send_file(path, as_attachment=True, download_name=os.path.basename(path))

# ── JUGES ─────────────────────────────────────────────────────────────────────
PARTICIPANT_CATEGORIES = ['Jeunesse Fédéral', 'Jeunesse Fédéral 1', 'Ainée Fédéral', 'Ainée Fédéral 1', 'Coach']
JUGE_CATEGORIES = ['Juge Régional', 'Juge National', 'Juge International', 'Juge Fédéral']

@app.route('/juges')
@login_required
def juges_list():
    if not est_autorise('page', 'juges', current_user): abort(403)
    conn = get_db()
    q, cat = request.args.get('q',''), request.args.get('cat','')
    page = max(1, request.args.get('page', 1, type=int))
    where = ' WHERE 1=1'
    params = []
    if q:
        where += ' AND (u.nom LIKE ? OR u.prenom LIKE ? OR j.club LIKE ?)'
        params += [f'%{q}%', f'%{q}%', f'%{q}%']
    if cat:
        where += ' AND j.categorie=?'
        params.append(cat)
    total = conn.execute(f'SELECT COUNT(*) FROM juges j JOIN users u ON j.user_id=u.id{where}', params).fetchone()[0]
    total_pages = max(1, (total + PER_PAGE - 1) // PER_PAGE)
    page = min(page, total_pages)
    sql = f'SELECT j.*,u.nom,u.prenom,u.email FROM juges j JOIN users u ON j.user_id=u.id{where} ORDER BY u.nom,u.prenom LIMIT ? OFFSET ?'
    items = conn.execute(sql, params + [PER_PAGE, (page-1)*PER_PAGE]).fetchall()
    conn.close()
    return render_template('juges_list.html', items=items, cats=JUGE_CATEGORIES, q=q, cat=cat,
                            page=page, total_pages=total_pages, total=total)

@app.route('/juges/new', methods=['GET','POST'])
@login_required
def juge_new():
    if current_user.role == 'juge':
        abort(403)
    if not (current_user.is_admin or current_user.has_droit('juges')):
        abort(403)
    if request.method == 'POST':
        f = request.form
        email = f['email'].strip().lower()
        password = f.get('password','dole2028')
        conn = get_db()
        try:
            conn.execute('INSERT INTO users (email,password_hash,nom,prenom,role,must_change_password) VALUES (?,?,?,?,?,1)',
                (email, generate_password_hash(password),
                 f['nom'].strip(), f['prenom'].strip(), 'juge'))
            uid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            token = str(uuid.uuid4())
            maxnum = conn.execute(
                "SELECT MAX(CAST(SUBSTR(numero_dossard, 6) AS INTEGER)) FROM juges WHERE numero_dossard LIKE 'J2028%'"
            ).fetchone()[0] or 0
            dossard = f.get('dossard','').strip() or f'J{2028}{maxnum+1:04d}'
            conn.execute('''INSERT INTO juges
                (user_id,club,region,categorie,numero_dossard,qr_token,notes,telephone,
                 repas_samedi_midi,repas_samedi_soir,soiree_juges,collation_dimanche_midi)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?)''',
                (uid, f['club'].strip(), f.get('region','').strip(), f['categorie'].strip(), dossard, token, f.get('notes',''), f.get('telephone','').strip(),
                 1 if f.get('repas_samedi_midi') else 0,
                 1 if f.get('repas_samedi_soir') else 0,
                 1 if f.get('soiree_juges') else 0,
                 1 if f.get('collation_dimanche_midi') else 0))
            jid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            conn.commit(); conn.close()
            send_welcome_email(email, f['prenom'].strip(), f['nom'].strip(), password, url_for('login', _external=True))
            flash(f'Juge créé — Dossard : {dossard}', 'success')
            return redirect(url_for('juge_detail', id=jid))
        except sqlite3.IntegrityError:
            conn.rollback(); conn.close()
            flash('Email ou dossard déjà utilisé.', 'danger')
    return render_template('juge_form.html', action='new', item=None, cats=JUGE_CATEGORIES)

@app.route('/juges/<int:id>')
@login_required
def juge_detail(id):
    if not (current_user.has_droit('juges')): abort(403)
    conn = get_db()
    j = conn.execute('SELECT j.*,u.nom,u.prenom,u.email FROM juges j JOIN users u ON j.user_id=u.id WHERE j.id=?',(id,)).fetchone()
    if not j: abort(404)
    logs = conn.execute('''
        SELECT al.*,su.nom snom,su.prenom sprenom FROM access_logs al
        LEFT JOIN users su ON al.scanner_id=su.id WHERE al.juge_id=? ORDER BY al.timestamp DESC
    ''', (id,)).fetchall()
    conn.close()
    qr = qr_to_base64(j['qr_token'])
    return render_template('juge_detail.html', j=j, qr=qr, logs=logs)

@app.route('/juges/<int:id>/edit', methods=['GET','POST'])
@login_required
def juge_edit(id):
    if not (current_user.is_admin or current_user.has_droit('juges')): abort(403)
    conn = get_db()
    j = conn.execute('SELECT j.*,u.nom,u.prenom,u.email FROM juges j JOIN users u ON j.user_id=u.id WHERE j.id=?',(id,)).fetchone()
    if not j: abort(404)
    if request.method == 'POST':
        f = request.form
        conn.execute('UPDATE users SET nom=?,prenom=? WHERE id=?',(f['nom'],f['prenom'],j['user_id']))
        conn.execute('''UPDATE juges SET club=?,region=?,categorie=?,numero_dossard=?,notes=?,telephone=?,
                        repas_samedi_midi=?,repas_samedi_soir=?,soiree_juges=?,collation_dimanche_midi=? WHERE id=?''',
            (f['club'],f.get('region',''),f['categorie'],f['dossard'],f.get('notes',''),f.get('telephone','').strip(),
             1 if f.get('repas_samedi_midi') else 0,
             1 if f.get('repas_samedi_soir') else 0,
             1 if f.get('soiree_juges') else 0,
             1 if f.get('collation_dimanche_midi') else 0,
             id))
        conn.commit(); conn.close()
        flash('Juge mis à jour.','success')
        return redirect(url_for('juge_detail', id=id))
    conn.close()
    return render_template('juge_form.html', action='edit', item=j, cats=JUGE_CATEGORIES)

@app.route('/juges/<int:id>/delete', methods=['POST'])
@login_required
def juge_delete(id):
    if not current_user.is_admin: return jsonify(error='Non autorisé'), 403
    conn = get_db()
    j = conn.execute('SELECT user_id FROM juges WHERE id=?',(id,)).fetchone()
    if j:
        conn.execute('DELETE FROM juges WHERE id=?',(id,))
        conn.execute('DELETE FROM users WHERE id=?',(j['user_id'],))
        conn.commit()
    conn.close()
    return jsonify(success=True)

@app.route('/juges/<int:id>/badge')
@login_required
def juge_badge(id):
    path = generate_badge_juge(id)
    if not path: abort(404)
    conn = get_db()
    conn.execute('UPDATE juges SET badge_generated=1 WHERE id=?',(id,))
    j = conn.execute('SELECT u.nom,u.prenom FROM juges j JOIN users u ON j.user_id=u.id WHERE j.id=?',(id,)).fetchone()
    conn.commit(); conn.close()
    return send_file(path, as_attachment=True, download_name=f"badge_{j['prenom']}_{j['nom']}.png")

@app.route('/juges/badges/all')
@login_required
def juges_badges_all():
    if not (current_user.is_admin or current_user.has_droit('juges')): abort(403)
    only_missing = request.args.get('all') != '1'
    path, count = generate_badges_juges_all(only_missing=only_missing)
    if not path:
        flash('Aucun badge à générer (tous les juges ont déjà un badge).', 'warning')
        return redirect(url_for('juges_list'))
    flash(f'{count} badge(s) généré(s) dans une archive ZIP (PNG).', 'success')
    return send_file(path, as_attachment=True, download_name=os.path.basename(path))

@app.route('/juges/export')
@login_required
def juges_export():
    if not current_user.is_admin: abort(403)
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    conn = get_db()
    items = conn.execute('''
        SELECT j.*,u.nom,u.prenom,u.email FROM juges j
        JOIN users u ON j.user_id=u.id ORDER BY u.nom,u.prenom
    ''').fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Juges'

    headers = ['Nom', 'Prénom', 'Email', 'Club/Comité', 'Région', 'Catégorie', 'Dossard',
               'Repas S.Midi', 'Repas S.Soir', 'Soirée Juges', 'Collation D.Midi', 'Notes']
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='6A0DAD')

    for j in items:
        ws.append([
            j['nom'], j['prenom'], j['email'], j['club'], j['region'], j['categorie'], j['numero_dossard'],
            'x' if j['repas_samedi_midi'] else '',
            'x' if j['repas_samedi_soir'] else '',
            'x' if j['soiree_juges'] else '',
            'x' if j['collation_dimanche_midi'] else '',
            j['notes'] or '',
        ])

    for col in ws.columns:
        length = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(length + 2, 10), 45)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'juges_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

def parse_juges_file(file_storage):
    import openpyxl
    wb = openpyxl.load_workbook(file_storage, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))

    def is_true(v):
        return str(v).strip().lower() in ('x', 'oui', '1', 'vrai', 'true') if v is not None else False

    data = []
    for row in rows[1:]:
        if not row or not any(row):
            continue
        nom, prenom, email, club, region, categorie, dossard, r_midi, r_soir, soiree, coll, notes = (list(row) + [None]*12)[:12]
        email = str(email).strip().lower() if email else ''
        nom = str(nom).strip() if nom else ''
        prenom = str(prenom).strip() if prenom else ''
        if not email or not nom or not prenom:
            continue
        data.append(dict(
            nom=nom, prenom=prenom, email=email,
            club=str(club).strip() if club else '',
            region=str(region).strip() if region else '',
            categorie=str(categorie).strip() if categorie else (JUGE_CATEGORIES[0]),
            dossard=str(dossard).strip() if dossard else '',
            repas_samedi_midi=1 if is_true(r_midi) else 0,
            repas_samedi_soir=1 if is_true(r_soir) else 0,
            soiree_juges=1 if is_true(soiree) else 0,
            collation_dimanche_midi=1 if is_true(coll) else 0,
            notes=str(notes).strip() if notes else '',
        ))
    return data

@app.route('/juges/import', methods=['GET', 'POST'])
@login_required
def juges_import():
    if not current_user.is_admin: abort(403)
    if request.method == 'POST':
        file = request.files.get('fichier')
        if not file or not file.filename:
            flash('Aucun fichier sélectionné.', 'warning')
            return redirect(url_for('juges_import'))
        try:
            data = parse_juges_file(file)
        except Exception as e:
            flash(f'Erreur de lecture du fichier : {e}', 'danger')
            return redirect(url_for('juges_import'))

        conn = get_db()
        ok, skip = 0, 0
        for d in data:
            try:
                conn.execute('INSERT INTO users (email,password_hash,nom,prenom,role,must_change_password) VALUES (?,?,?,?,?,1)',
                    (d['email'], generate_password_hash('dole2028'), d['nom'], d['prenom'], 'juge'))
                uid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
                token = str(uuid.uuid4())
                count = conn.execute('SELECT COUNT(*) FROM juges').fetchone()[0]
                dossard = d['dossard'] or f'J{2028}{count+1:04d}'
                conn.execute('''INSERT INTO juges
                    (user_id,club,region,categorie,numero_dossard,qr_token,notes,
                     repas_samedi_midi,repas_samedi_soir,soiree_juges,collation_dimanche_midi)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?)''',
                    (uid, d['club'], d['region'], d['categorie'], dossard, token, d['notes'],
                     d['repas_samedi_midi'], d['repas_samedi_soir'], d['soiree_juges'], d['collation_dimanche_midi']))
                conn.commit()
                ok += 1
            except sqlite3.IntegrityError:
                conn.rollback()
                skip += 1
        conn.close()
        flash(f"Import terminé — {ok} juge(s) ajouté(s), {skip} ignoré(s) (email ou dossard déjà utilisé).", 'success')
        return redirect(url_for('juges_list'))
    return render_template('juges_import.html')

# ── BÉNÉVOLES ─────────────────────────────────────────────────────────────────
@app.route('/benevoles')
@login_required
def benevoles_list():
    if not est_autorise('page', 'benevoles', current_user): abort(403)
    conn = get_db()
    page = max(1, request.args.get('page', 1, type=int))
    total = conn.execute('SELECT COUNT(*) FROM benevoles').fetchone()[0]
    total_pages = max(1, (total + PER_PAGE - 1) // PER_PAGE)
    page = min(page, total_pages)
    items = conn.execute('''
        SELECT b.*,u.nom,u.prenom,u.email,u.droits,COUNT(a.id) nb
        FROM benevoles b JOIN users u ON b.user_id=u.id
        LEFT JOIN affectations a ON b.id=a.benevole_id
        GROUP BY b.id ORDER BY u.nom,u.prenom LIMIT ? OFFSET ?
    ''', (PER_PAGE, (page-1)*PER_PAGE)).fetchall()
    conn.close()
    return render_template('benevoles_list.html', items=items, page=page, total_pages=total_pages, total=total)

@app.route('/benevoles/export')
@login_required
def benevoles_export():
    if not current_user.is_admin: abort(403)
    conn = get_db()
    items = conn.execute('''
        SELECT b.*,u.nom,u.prenom,u.email,u.droits,COUNT(a.id) nb
        FROM benevoles b JOIN users u ON b.user_id=u.id
        LEFT JOIN affectations a ON b.id=a.benevole_id
        GROUP BY b.id ORDER BY u.nom,u.prenom
    ''').fetchall()
    conn.close()

    droit_labels = {
        'participants': 'Participants', 'competition': 'Compétition', 'communication': 'Communication',
        'organisation': 'Organisation', 'administration': 'Administration', 'juges': 'Juges',
    }

    headers = ['Nom', 'Prénom', 'Email', 'Téléphone', 'T-shirt', 'Missions', 'Droits']
    rows = []
    for b in items:
        b_droits = (b['droits'] or '').split(',') if b['droits'] else []
        droits_txt = ', '.join(droit_labels.get(d, d) for d in b_droits if d)
        rows.append({
            'nom': b['nom'],
            'prenom': b['prenom'],
            'email': b['email'],
            'telephone': b['telephone'] or '',
            'tshirt': b['tshirt'] or '',
            'missions': b['nb'],
            'droits': droits_txt,
        })

    wb = build_export_workbook(
        export_name="Bénévoles",
        headers=headers,
        rows=rows,
    )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'benevoles_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# ── IMPORT BÉNÉVOLES ──────────────────────────────────────────────────────────
DROIT_LABELS_BENEVOLES = {
    'participants': 'Participants', 'competition': 'Compétition', 'communication': 'Communication',
    'organisation': 'Organisation', 'administration': 'Administration', 'juges': 'Juges',
}
_DROIT_LABEL_TO_KEY = {v.lower(): k for k, v in DROIT_LABELS_BENEVOLES.items()}

def _parse_droits_txt(txt):
    if not txt:
        return ''
    keys = []
    for part in re.split(r'[,;/]', str(txt)):
        part = part.strip().lower()
        if not part:
            continue
        if part in DROITS_DISPONIBLES:
            keys.append(part)
        elif part in _DROIT_LABEL_TO_KEY:
            keys.append(_DROIT_LABEL_TO_KEY[part])
    return ','.join(dict.fromkeys(keys))  # dédoublonne en gardant l'ordre

def parse_benevoles_file(file_storage):
    import openpyxl
    wb = openpyxl.load_workbook(file_storage, data_only=True)
    ws = None
    for s in wb.worksheets:
        if 'benevol' in _normalize(s.title):
            ws = s
            break
    if ws is None:
        ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))

    data = []
    for row in rows[2:]:
        if not row or not row[0]:
            continue  # ligne vide ou bandeau de titre
        nom = str(row[0]).strip()
        prenom = str(row[1]).strip() if len(row) > 1 and row[1] else ''
        email = str(row[2]).strip().lower() if len(row) > 2 and row[2] else ''
        if not nom or not email:
            continue
        telephone = str(row[3]).strip() if len(row) > 3 and row[3] else ''
        tshirt = str(row[4]).strip() if len(row) > 4 and row[4] else 'M'
        droits_txt = str(row[5]).strip() if len(row) > 5 and row[5] else ''
        data.append(dict(nom=nom, prenom=prenom, email=email, telephone=telephone,
                          tshirt=tshirt, droits=_parse_droits_txt(droits_txt)))
    return data

@app.route('/benevoles/import', methods=['GET', 'POST'])
@login_required
def benevoles_import():
    if not (current_user.is_admin or current_user.has_droit('organisation')): abort(403)
    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not file.filename:
            flash('Aucun fichier sélectionné.', 'danger')
            return redirect(request.url)
        try:
            rows = parse_benevoles_file(file)
            if not rows:
                flash('Aucune ligne de bénévole détectée dans ce fichier.', 'warning')
                return redirect(request.url)

            conn = get_db()
            existing = {u['email'].lower() for u in conn.execute('SELECT email FROM users').fetchall()}
            conn.close()
            for r in rows:
                r['doublon'] = r['email'] in existing

            tmp_path = os.path.join(TMP_DIR, f'benevoles_{uuid.uuid4().hex}.json')
            with open(tmp_path, 'w', encoding='utf-8') as fp:
                json.dump(rows, fp, ensure_ascii=False)

            nb_doublons = sum(1 for r in rows if r['doublon'])
            return render_template('benevoles_import_preview.html', rows=rows, total=len(rows),
                                   nb_doublons=nb_doublons, tmp_file=os.path.basename(tmp_path),
                                   droit_labels=DROIT_LABELS_BENEVOLES)
        except Exception as e:
            flash(f'Erreur de lecture : {e}', 'danger')
    return render_template('benevoles_import.html')

@app.route('/benevoles/import/confirm', methods=['POST'])
@login_required
def benevoles_import_confirm():
    if not (current_user.is_admin or current_user.has_droit('organisation')): abort(403)
    tmp_name = request.form.get('tmp_file', '')
    tmp_path = os.path.join(TMP_DIR, tmp_name)
    if not tmp_name or not os.path.exists(tmp_path):
        flash('Session expirée. Veuillez relancer l\'import.', 'danger')
        return redirect(url_for('benevoles_import'))
    with open(tmp_path, encoding='utf-8') as fp:
        rows = json.load(fp)
    os.unlink(tmp_path)

    skip_doublons = request.form.get('skip_doublons') == '1'
    conn = get_db()
    ok, skip = 0, 0
    for r in rows:
        if r.get('doublon') and skip_doublons:
            skip += 1
            continue
        password = uuid.uuid4().hex[:10]
        try:
            conn.execute('''INSERT INTO users (email,password_hash,nom,prenom,role,droits,must_change_password)
                VALUES (?,?,?,?,?,?,1)''',
                (r['email'], generate_password_hash(password), r['nom'], r['prenom'], 'benevole', r['droits']))
            uid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            token = str(uuid.uuid4())
            conn.execute('INSERT INTO benevoles (user_id,telephone,tshirt,qr_token) VALUES (?,?,?,?)',
                (uid, r['telephone'], r['tshirt'] or 'M', token))
            conn.commit()
            send_welcome_email(r['email'], r['prenom'], r['nom'], password, url_for('login', _external=True))
            ok += 1
        except sqlite3.IntegrityError:
            conn.rollback()
            skip += 1
    conn.close()
    flash(f'✅ Import terminé — {ok} bénévole(s) créé(s), {skip} ignoré(s).', 'success' if ok else 'warning')
    return redirect(url_for('benevoles_list'))

@app.route('/benevoles/<int:id>/badge')
@login_required
def benevole_badge(id):
    if not (current_user.is_admin or current_user.has_droit('organisation')): abort(403)
    path = generate_badge_benevole(id)
    if not path: abort(404)
    conn = get_db()
    conn.execute('UPDATE benevoles SET badge_generated=1 WHERE id=?',(id,))
    b = conn.execute('SELECT u.nom,u.prenom FROM benevoles b JOIN users u ON b.user_id=u.id WHERE b.id=?',(id,)).fetchone()
    conn.commit(); conn.close()
    return send_file(path, as_attachment=True, download_name=f"badge_{b['prenom']}_{b['nom']}.png")

@app.route('/benevoles/badges/all')
@login_required
def benevoles_badges_all():
    if not (current_user.is_admin or current_user.has_droit('organisation')): abort(403)
    only_missing = request.args.get('all') != '1'
    path, count = generate_badges_benevoles_all(only_missing=only_missing)
    if not path:
        flash('Aucun badge à générer (tous les bénévoles ont déjà un badge).', 'warning')
        return redirect(url_for('benevoles_list'))
    flash(f'{count} badge(s) généré(s) dans une archive ZIP (PNG).', 'success')
    return send_file(path, as_attachment=True, download_name=os.path.basename(path))

@app.route('/benevoles/new', methods=['GET','POST'])
@login_required
def benevole_new():
    if not (current_user.is_admin or current_user.has_droit('organisation')): abort(403)
    if request.method == 'POST':
        f = request.form
        droits = ','.join(request.form.getlist('droits'))
        email = f['email'].strip().lower()
        password = f.get('password','benevole2028')
        conn = get_db()
        try:
            conn.execute('INSERT INTO users (email,password_hash,nom,prenom,role,droits,must_change_password) VALUES (?,?,?,?,?,?,1)',
                (email, generate_password_hash(password),
                 f['nom'].strip(), f['prenom'].strip(), 'benevole', droits))
            uid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            token = str(uuid.uuid4())
            conn.execute('INSERT INTO benevoles (user_id,telephone,tshirt,notes,qr_token) VALUES (?,?,?,?,?)',
                (uid, f.get('tel',''), f.get('tshirt','M'), f.get('notes',''), token))
            conn.commit(); conn.close()
            send_welcome_email(email, f['prenom'].strip(), f['nom'].strip(), password, url_for('login', _external=True))
            flash(f"Bénévole {f['prenom']} {f['nom']} créé.", 'success')
            return redirect(url_for('benevoles_list'))
        except sqlite3.IntegrityError:
            conn.rollback(); conn.close()
            flash('Email déjà utilisé.', 'danger')
    return render_template('benevole_form.html', action='new', item=None)

@app.route('/benevoles/<int:id>/edit', methods=['GET','POST'])
@login_required
def benevole_edit(id):
    if not current_user.is_admin: abort(403)
    conn = get_db()
    b = conn.execute('SELECT b.*,u.nom,u.prenom,u.email,u.droits FROM benevoles b JOIN users u ON b.user_id=u.id WHERE b.id=?',(id,)).fetchone()
    if not b: abort(404)
    if request.method == 'POST':
        f = request.form
        droits = ','.join(request.form.getlist('droits'))
        conn.execute('UPDATE users SET nom=?,prenom=?,droits=? WHERE id=?',(f['nom'],f['prenom'],droits,b['user_id']))
        conn.execute('UPDATE benevoles SET telephone=?,tshirt=?,notes=? WHERE id=?',
            (f.get('tel',''),f.get('tshirt','M'),f.get('notes',''),id))
        conn.commit(); conn.close()
        flash('Bénévole mis à jour.','success')
        return redirect(url_for('benevoles_list'))
    conn.close()
    return render_template('benevole_form.html', action='edit', item=b)

@app.route('/benevoles/<int:id>/delete', methods=['POST'])
@login_required
def benevole_delete(id):
    if not current_user.is_admin: return jsonify(error='Non autorisé'), 403
    conn = get_db()
    b = conn.execute('SELECT user_id FROM benevoles WHERE id=?', (id,)).fetchone()
    if b:
        conn.execute('DELETE FROM affectations WHERE benevole_id=?', (id,))
        conn.execute('DELETE FROM access_logs WHERE benevole_id=?', (id,))
        conn.execute('DELETE FROM benevoles WHERE id=?', (id,))
        conn.execute('DELETE FROM users WHERE id=?', (b['user_id'],))
        conn.commit()
    conn.close()
    return jsonify(success=True)

def _mission_item(conn, m):
    aff = conn.execute('''
        SELECT b.id,u.nom,u.prenom FROM affectations a
        JOIN benevoles b ON a.benevole_id=b.id
        JOIN users u ON b.user_id=u.id
        WHERE a.mission_id=? ORDER BY u.nom
    ''', (m['id'],)).fetchall()
    taches = conn.execute('''
        SELECT t.*,
            COUNT(st.id) total_st,
            SUM(CASE WHEN st.statut='fait' THEN 1 ELSE 0 END) done_st
        FROM taches t
        LEFT JOIN sous_taches st ON st.tache_id=t.id
        WHERE t.mission_id=?
        GROUP BY t.id
        ORDER BY CASE t.priorite WHEN 'urgente' THEN 0 WHEN 'haute' THEN 1 WHEN 'normale' THEN 2 ELSE 3 END, t.created_at
    ''', (m['id'],)).fetchall()
    return {'m': m, 'aff': aff, 'manque': m['nb_places'] - len(aff), 'taches': taches}

@app.route('/planning')
@login_required
def planning():
    if not est_autorise('page', 'planning', current_user): abort(403)
    conn = get_db()
    parent_missions = conn.execute(
        'SELECT * FROM missions WHERE parent_id IS NULL ORDER BY jour, heure_debut'
    ).fetchall()
    benevoles = conn.execute(
        'SELECT b.id,u.nom,u.prenom FROM benevoles b JOIN users u ON b.user_id=u.id ORDER BY u.nom'
    ).fetchall()
    data = []
    for m in parent_missions:
        item = _mission_item(conn, m)
        sub_missions = conn.execute(
            'SELECT * FROM missions WHERE parent_id=? ORDER BY heure_debut', (m['id'],)
        ).fetchall()
        item['sous_data'] = [_mission_item(conn, sm) for sm in sub_missions]
        data.append(item)
    conn.close()
    return render_template('planning.html', data=data, benevoles=benevoles)

@app.route('/missions/new', methods=['GET','POST'])
@login_required
def mission_new():
    if not current_user.is_admin: abort(403)
    conn = get_db()
    parent_missions = conn.execute(
        'SELECT * FROM missions WHERE parent_id IS NULL ORDER BY jour, heure_debut'
    ).fetchall()
    if request.method == 'POST':
        f = request.form
        parent_id = f.get('parent_id') or None
        conn.execute(
            'INSERT INTO missions (nom,description,site,jour,heure_debut,heure_fin,nb_places,couleur,parent_id) VALUES (?,?,?,?,?,?,?,?,?)',
            (f['nom'], f.get('desc',''), f['site'], f['jour'], f['hdebut'], f['hfin'],
             int(f.get('places',1)), f.get('couleur','#E2007A'), parent_id))
        conn.commit(); conn.close()
        flash('Mission créée.','success')
        return redirect(url_for('planning'))
    preselect_parent = request.args.get('parent', '')
    conn.close()
    return render_template('mission_form.html', item=None, parent_missions=parent_missions, preselect_parent=preselect_parent)

@app.route('/missions/<int:id>/delete', methods=['POST'])
@login_required
def mission_delete(id):
    if not current_user.is_admin: abort(403)
    conn = get_db()
    sub_ids = [r['id'] for r in conn.execute('SELECT id FROM missions WHERE parent_id=?', (id,)).fetchall()]
    for sid in sub_ids:
        conn.execute('DELETE FROM affectations WHERE mission_id=?', (sid,))
        conn.execute('UPDATE taches SET mission_id=NULL WHERE mission_id=?', (sid,))
    if sub_ids:
        conn.execute('DELETE FROM missions WHERE parent_id=?', (id,))
    conn.execute('DELETE FROM affectations WHERE mission_id=?', (id,))
    conn.execute('UPDATE taches SET mission_id=NULL WHERE mission_id=?', (id,))
    conn.execute('DELETE FROM missions WHERE id=?', (id,))
    conn.commit(); conn.close()
    flash('Mission supprimée.', 'success')
    return redirect(url_for('planning'))

@app.route('/api/affecter', methods=['POST'])
@login_required
def api_affecter():
    if not current_user.is_admin: return jsonify(error='Non autorisé'), 403
    d = request.get_json()
    conn = get_db()
    try:
        if d.get('action') == 'remove':
            conn.execute('DELETE FROM affectations WHERE benevole_id=? AND mission_id=?',(d['bid'],d['mid']))
        else:
            conn.execute('INSERT OR IGNORE INTO affectations (benevole_id,mission_id) VALUES (?,?)',(d['bid'],d['mid']))
        conn.commit(); conn.close()
        return jsonify(success=True)
    except Exception as e:
        conn.close()
        return jsonify(error=str(e)), 500

# ── PROGRAMME ─────────────────────────────────────────────────────────────────
@app.route('/programme')
@login_required
def programme():
    if not est_autorise('page', 'programme', current_user): abort(403)
    conn = get_db()
    items = conn.execute('SELECT * FROM programme ORDER BY ordre,heure_debut').fetchall()
    conn.close()
    by_day = {}
    for it in items:
        by_day.setdefault(it['jour'], []).append(it)
    return render_template('programme.html', by_day=by_day)

@app.route('/programme/new', methods=['GET','POST'])
@login_required
def programme_new():
    if not (current_user.is_admin or current_user.has_droit('organisation')): abort(403)
    if request.method == 'POST':
        f = request.form
        conn = get_db()
        conn.execute('INSERT INTO programme (categorie,site,jour,heure_debut,heure_fin,nb_gymnastes,notes,ordre) VALUES (?,?,?,?,?,?,?,?)',
            (f['cat'],f['site'],f['jour'],f['hdebut'],f['hfin'],int(f.get('nb',0)),f.get('notes',''),int(f.get('ordre',0))))
        conn.commit(); conn.close()
        flash('Créneau ajouté.','success')
        return redirect(url_for('programme'))
    return render_template('programme_form.html', item=None)

@app.route('/programme/<int:id>/edit', methods=['GET','POST'])
@login_required
def programme_edit(id):
    if not (current_user.is_admin or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    item = conn.execute('SELECT * FROM programme WHERE id=?',(id,)).fetchone()
    if not item: abort(404)
    if request.method == 'POST':
        f = request.form
        conn.execute('UPDATE programme SET categorie=?,site=?,jour=?,heure_debut=?,heure_fin=?,nb_gymnastes=?,notes=?,ordre=? WHERE id=?',
            (f['cat'],f['site'],f['jour'],f['hdebut'],f['hfin'],int(f.get('nb',0)),f.get('notes',''),int(f.get('ordre',0)),id))
        conn.commit(); conn.close()
        flash('Créneau mis à jour.','success')
        return redirect(url_for('programme'))
    conn.close()
    return render_template('programme_form.html', item=item)

@app.route('/programme/<int:id>/delete', methods=['POST'])
@login_required
def programme_del(id):
    if not current_user.is_admin: abort(403)
    conn = get_db()
    conn.execute('DELETE FROM programme WHERE id=?',(id,))
    conn.commit(); conn.close()
    flash('Créneau supprimé.','success')
    return redirect(url_for('programme'))

@app.route('/programme/export')
@login_required
def programme_export():
    if not current_user.is_admin: abort(403)
    import openpyxl
    from openpyxl.styles import Font, PatternFill

    conn = get_db()
    items = conn.execute('SELECT * FROM programme ORDER BY ordre,heure_debut').fetchall()
    conn.close()

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Programme'

    headers = ['Ordre', 'Jour', 'Heure début', 'Heure fin', 'Catégorie', 'Site', 'Nb gymnastes', 'Notes']
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='E2007A')

    for it in items:
        ws.append([
            it['ordre'], it['jour'], it['heure_debut'], it['heure_fin'],
            it['categorie'], it['site'], it['nb_gymnastes'], it['notes'] or '',
        ])

    for col in ws.columns:
        length = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(max(length + 2, 10), 50)

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'programme_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

def parse_programme_file(file_storage):
    import openpyxl
    wb = openpyxl.load_workbook(file_storage, data_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))

    data = []
    for row in rows[1:]:
        if not row or not any(row):
            continue
        ordre, jour, hdebut, hfin, categorie, site, nb, notes = (list(row) + [None]*8)[:8]
        categorie = str(categorie).strip() if categorie else ''
        if not categorie:
            continue
        jour = str(jour).strip() if jour else ''
        hdebut = str(hdebut).strip() if hdebut else ''
        hfin = str(hfin).strip() if hfin else ''
        site = str(site).strip() if site else ''
        try:
            nb = int(nb) if nb not in (None, '') else 0
        except (ValueError, TypeError):
            nb = 0
        try:
            ordre = int(ordre) if ordre not in (None, '') else 0
        except (ValueError, TypeError):
            ordre = 0
        notes = str(notes).strip() if notes else ''
        data.append(dict(ordre=ordre, jour=jour, heure_debut=hdebut, heure_fin=hfin,
                          categorie=categorie, site=site, nb_gymnastes=nb, notes=notes))
    return data

@app.route('/programme/import', methods=['GET', 'POST'])
@login_required
def programme_import():
    if not current_user.is_admin: abort(403)
    if request.method == 'POST':
        file = request.files.get('fichier')
        if not file or not file.filename:
            flash('Aucun fichier sélectionné.', 'warning')
            return redirect(url_for('programme_import'))
        try:
            data = parse_programme_file(file)
        except Exception as e:
            flash(f'Erreur de lecture du fichier : {e}', 'danger')
            return redirect(url_for('programme_import'))

        conn = get_db()
        for d in data:
            conn.execute('''INSERT INTO programme (categorie,site,jour,heure_debut,heure_fin,nb_gymnastes,notes,ordre)
                             VALUES (?,?,?,?,?,?,?,?)''',
                (d['categorie'], d['site'], d['jour'], d['heure_debut'], d['heure_fin'],
                 d['nb_gymnastes'], d['notes'], d['ordre']))
        conn.commit(); conn.close()
        flash(f"Import terminé — {len(data)} créneau(x) ajouté(s).", 'success')
        return redirect(url_for('programme'))
    return render_template('programme_import.html')

# ── DOCUMENTS DE LA MANIFESTATION (programme national + fichiers déposés) ────
# Les fichiers sont stockés à côté de la base de données (donc sur le volume
# persistant de Railway quand DATABASE_PATH pointe dessus).
DOCUMENTS_DIR = os.path.join(os.path.dirname(os.path.abspath(DATABASE)), 'documents_manifestation')
DOCUMENTS_EXTENSIONS = {'pdf', 'pptx', 'ppt', 'docx', 'doc', 'xlsx', 'xls', 'csv', 'txt',
                        'png', 'jpg', 'jpeg', 'odt', 'ods', 'odp', 'zip'}
DOCUMENTS_INLINE = {'pdf', 'png', 'jpg', 'jpeg', 'txt'}   # ouverts dans le navigateur, les autres sont téléchargés
DOCUMENTS_MAX_OCTETS = 30 * 1024 * 1024

def _taille_lisible(n):
    n = n or 0
    if n >= 1024 * 1024: return f"{n / (1024 * 1024):.1f} Mo".replace('.', ',')
    if n >= 1024: return f"{round(n / 1024)} Ko"
    return f"{n} o"
app.jinja_env.filters['taille_lisible'] = _taille_lisible

@app.route('/programme-national')
@login_required
def programme_national():
    if not est_autorise('page', 'programme_national', current_user):
        abort(403)
    conn = get_db()
    docs = [dict(r) for r in conn.execute('SELECT * FROM documents ORDER BY id DESC').fetchall()]
    conn.close()
    for d in docs:
        d['ext'] = d['nom_original'].rsplit('.', 1)[-1].lower() if '.' in d['nom_original'] else ''
        d['public_url'] = url_for('document_public', token=d['token'], nom=d['nom_original'], _external=True)
    public_url = url_for('static', filename='documents/programme_national_dole2028.html', _external=True)
    return render_template('programme_national.html', public_url=public_url, docs=docs,
                           extensions=sorted(DOCUMENTS_EXTENSIONS))

@app.route('/documents/ajouter', methods=['POST'])
@login_required
def document_ajouter():
    if not est_autorise('page', 'programme_national', current_user):
        abort(403)
    fichier = request.files.get('fichier')
    if not fichier or not fichier.filename:
        flash('Choisissez un fichier à ajouter.', 'danger')
        return redirect(url_for('programme_national'))
    nom_original = os.path.basename(fichier.filename.replace('\\', '/')).strip()
    ext = nom_original.rsplit('.', 1)[-1].lower() if '.' in nom_original else ''
    if ext not in DOCUMENTS_EXTENSIONS:
        flash("Ce type de fichier n'est pas accepté. Formats possibles : " + ', '.join(sorted(DOCUMENTS_EXTENSIONS)) + '.', 'danger')
        return redirect(url_for('programme_national'))
    os.makedirs(DOCUMENTS_DIR, exist_ok=True)
    stocke = f"{uuid.uuid4().hex}.{ext}"
    chemin = os.path.join(DOCUMENTS_DIR, stocke)
    fichier.save(chemin)
    taille = os.path.getsize(chemin)
    if taille > DOCUMENTS_MAX_OCTETS:
        os.remove(chemin)
        flash(f"Fichier trop volumineux (maximum {DOCUMENTS_MAX_OCTETS // (1024 * 1024)} Mo).", 'danger')
        return redirect(url_for('programme_national'))
    titre = (request.form.get('titre') or '').strip() or nom_original.rsplit('.', 1)[0]
    conn = get_db()
    conn.execute('INSERT INTO documents (titre, description, fichier, nom_original, taille, token) VALUES (?,?,?,?,?,?)',
                 (titre[:200], (request.form.get('description') or '').strip()[:500],
                  stocke, nom_original, taille, uuid.uuid4().hex))
    conn.commit(); conn.close()
    flash('Document ajouté.', 'success')
    return redirect(url_for('programme_national'))

@app.route('/documents/<int:id>/supprimer', methods=['POST'])
@login_required
def document_supprimer(id):
    if not est_autorise('page', 'programme_national', current_user):
        abort(403)
    conn = get_db()
    doc = conn.execute('SELECT fichier FROM documents WHERE id=?', (id,)).fetchone()
    if not doc: conn.close(); abort(404)
    conn.execute('DELETE FROM documents WHERE id=?', (id,))
    conn.commit(); conn.close()
    try:
        os.remove(os.path.join(DOCUMENTS_DIR, doc['fichier']))
    except OSError:
        pass
    flash('Document supprimé.', 'success')
    return redirect(url_for('programme_national'))

@app.route('/d/<token>/<path:nom>')
def document_public(token, nom):
    """Lien de partage : accessible sans connexion à qui possède le lien."""
    conn = get_db()
    doc = conn.execute('SELECT * FROM documents WHERE token=?', (token,)).fetchone()
    conn.close()
    if not doc: abort(404)
    chemin = os.path.join(DOCUMENTS_DIR, doc['fichier'])
    if not os.path.isfile(chemin): abort(404)
    ext = doc['nom_original'].rsplit('.', 1)[-1].lower() if '.' in doc['nom_original'] else ''
    return send_file(chemin, as_attachment=ext not in DOCUMENTS_INLINE, download_name=doc['nom_original'])

@app.route('/confidentialite')
def confidentialite():
    """Page publique : règles de confidentialité (exigée par Google pour la connexion Google)."""
    return """<!doctype html><html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Confidentialité - Dole 2028</title>
<style>body{font-family:system-ui,sans-serif;max-width:720px;margin:2rem auto;padding:0 1rem;line-height:1.6;color:#222}</style>
</head><body>
<h1>Règles de confidentialité</h1>
<p>Cette application est utilisée par l'Union Gymnique Doloise (UGD) pour organiser la compétition Fédéraux 2028 à Dole et d'autres activités de l'association.</p>
<h2>Données utilisées avec la connexion Google</h2>
<p>Quand vous choisissez « Se connecter avec Google », nous recevons uniquement votre adresse e-mail et votre nom. Elles servent à vous reconnaître et à vous donner l'accès prévu pour votre rôle (bénévole, entraîneur, bureau...). Nous ne recevons ni votre mot de passe Google, ni vos contacts, ni vos fichiers.</p>
<h2>Conservation et partage</h2>
<p>Ces informations restent dans la base de l'application, ne sont ni vendues ni transmises à des tiers, et ne servent à aucune publicité. Elles sont supprimées sur simple demande.</p>
<h2>Contact</h2>
<p>Union Gymnique Doloise - ugddole@gmail.com</p>
</body></html>"""

# ── FORUM ─────────────────────────────────────────────────────────────────────
def forum_categories_masquees(user):
    """Catégories du forum non visibles pour cet utilisateur, d'après la matrice
    de droits configurable (/admin/droits). Une catégorie non configurée est
    ouverte à tout utilisateur ayant accès au forum."""
    if user.is_admin:
        return set()
    conn = get_db()
    all_cats = [r['nom'] for r in conn.execute('SELECT nom FROM forum_categories').fetchall()]
    conn.close()
    config = get_droits_config()
    return {cat for cat in all_cats if not est_autorise('forum_cat', cat, user, config)}

@app.route('/forum')
@login_required
def forum():
    if not est_autorise('page', 'forum', current_user): abort(403)
    conn = get_db()
    masquees = forum_categories_masquees(current_user)
    cats = conn.execute('''
        SELECT fc.*,COUNT(fq.id) nb,SUM(CASE WHEN fq.is_resolved=0 THEN 1 ELSE 0 END) ouvertes
        FROM forum_categories fc LEFT JOIN forum_questions fq ON fc.id=fq.categorie_id
        GROUP BY fc.id ORDER BY fc.ordre
    ''').fetchall()
    cats = [c for c in cats if c['nom'] not in masquees]
    recent = conn.execute('''
        SELECT fq.*,u.nom,u.prenom,fc.nom cat_nom,COUNT(fr.id) nb_rep
        FROM forum_questions fq JOIN users u ON fq.auteur_id=u.id
        JOIN forum_categories fc ON fq.categorie_id=fc.id
        LEFT JOIN forum_reponses fr ON fq.id=fr.question_id
        GROUP BY fq.id ORDER BY fq.created_at DESC LIMIT 6
    ''').fetchall()
    recent = [q for q in recent if q['cat_nom'] not in masquees]
    conn.close()
    return render_template('forum_index.html', cats=cats, recent=recent)

@app.route('/forum/cat/<int:id>')
@login_required
def forum_cat(id):
    conn = get_db()
    cat = conn.execute('SELECT * FROM forum_categories WHERE id=?',(id,)).fetchone()
    if not cat: abort(404)
    if cat['nom'] in forum_categories_masquees(current_user): abort(403)
    qs = conn.execute('''
        SELECT fq.*,u.nom,u.prenom,COUNT(fr.id) nb FROM forum_questions fq
        JOIN users u ON fq.auteur_id=u.id
        LEFT JOIN forum_reponses fr ON fq.id=fr.question_id
        WHERE fq.categorie_id=? GROUP BY fq.id ORDER BY fq.created_at DESC
    ''', (id,)).fetchall()
    conn.close()
    return render_template('forum_cat.html', cat=cat, qs=qs)

@app.route('/forum/q/<int:id>', methods=['GET','POST'])
@login_required
def forum_question(id):
    conn = get_db()
    q = conn.execute('''
        SELECT fq.*,u.nom,u.prenom,fc.nom cat_nom FROM forum_questions fq
        JOIN users u ON fq.auteur_id=u.id
        JOIN forum_categories fc ON fq.categorie_id=fc.id WHERE fq.id=?
    ''', (id,)).fetchone()
    if not q: abort(404)
    if q['cat_nom'] in forum_categories_masquees(current_user): abort(403)
    if request.method == 'POST':
        txt = request.form.get('contenu','').strip()
        if txt:
            conn.execute('INSERT INTO forum_reponses (question_id,auteur_id,contenu) VALUES (?,?,?)',(id,current_user.id,txt))
            conn.commit()
            flash('Réponse publiée.','success')
    reps = conn.execute('''
        SELECT fr.*,u.nom,u.prenom,u.role FROM forum_reponses fr
        JOIN users u ON fr.auteur_id=u.id WHERE fr.question_id=? ORDER BY fr.created_at
    ''', (id,)).fetchall()
    conn.close()
    return render_template('forum_question.html', q=q, reps=reps)

@app.route('/forum/ask', methods=['GET','POST'])
@login_required
def forum_ask():
    conn = get_db()
    masquees = forum_categories_masquees(current_user)
    cats = conn.execute('SELECT * FROM forum_categories ORDER BY ordre').fetchall()
    cats = [c for c in cats if c['nom'] not in masquees]
    if request.method == 'POST':
        f = request.form
        cat_choisie = conn.execute('SELECT * FROM forum_categories WHERE id=?', (f.get('cat'),)).fetchone()
        if cat_choisie and cat_choisie['nom'] in masquees:
            conn.close(); abort(403)
        if f.get('titre') and f.get('contenu') and f.get('cat'):
            conn.execute('INSERT INTO forum_questions (auteur_id,categorie_id,titre,contenu) VALUES (?,?,?,?)',
                (current_user.id, f['cat'], f['titre'].strip(), f['contenu'].strip()))
            qid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            conn.commit(); conn.close()
            flash('Question publiée.','success')
            return redirect(url_for('forum_question', id=qid))
        flash('Veuillez remplir tous les champs.','danger')
    conn.close()
    return render_template('forum_ask.html', cats=cats)

@app.route('/forum/q/<int:id>/resolve', methods=['POST'])
@login_required
def forum_resolve(id):
    conn = get_db()
    q = conn.execute('SELECT * FROM forum_questions WHERE id=?',(id,)).fetchone()
    if q and (current_user.is_admin or q['auteur_id'] == current_user.id):
        conn.execute('UPDATE forum_questions SET is_resolved=? WHERE id=?',(0 if q['is_resolved'] else 1, id))
        conn.commit()
    conn.close()
    return redirect(url_for('forum_question', id=id))

# ── SCANNER ───────────────────────────────────────────────────────────────────
@app.route('/scanner')
@login_required
def scanner():
    if not est_autorise('page', 'scanner', current_user):
        abort(403)
    return render_template('scanner.html')

@app.route('/scanner/reset', methods=['POST'])
@login_required
def scanner_reset():
    if not current_user.is_admin:
        abort(403)
    conn = get_db()
    conn.execute('DELETE FROM access_logs')
    conn.commit()
    conn.close()
    flash('🗑️ Historique des scans réinitialisé.', 'success')
    return redirect(url_for('scanner'))

@app.route('/api/scan', methods=['POST'])
@login_required
def api_scan():
    if not (current_user.is_staff or current_user.has_droit('competition') or current_user.has_droit('organisation') or current_user.has_droit('juges')):
        return jsonify(statut='invalide', message='Non autorisé'), 403
    d = request.get_json()
    token = (d.get('token') or '').strip()
    site  = d.get('site', 'Entrée principale')
    conn = get_db()
    p = conn.execute('''
        SELECT p.*,u.nom,u.prenom FROM participants p
        JOIN users u ON p.user_id=u.id WHERE p.qr_token=?
    ''', (token,)).fetchone()
    if p:
        already = conn.execute("SELECT id FROM access_logs WHERE participant_id=? AND date(timestamp)=date('now')",(p['id'],)).fetchone()
        statut = 'deja_scanne' if already else 'ok'
        conn.execute('INSERT INTO access_logs (participant_id,scanner_id,qr_token,site,statut) VALUES (?,?,?,?,?)',
            (p['id'], current_user.id, token, site, statut))
        conn.commit()
        coach = None
        if p['coach_id']:
            coach = conn.execute('''
                SELECT cu.nom AS coach_nom, cu.prenom AS coach_prenom, cp.telephone AS coach_telephone
                FROM participants cp JOIN users cu ON cp.user_id=cu.id WHERE cp.id=?
            ''', (p['coach_id'],)).fetchone()
        historique = conn.execute('''
            SELECT timestamp, site, statut FROM access_logs
            WHERE participant_id=? ORDER BY timestamp DESC LIMIT 50
        ''', (p['id'],)).fetchall()
        conn.close()
        return jsonify(statut=statut, type='participant', nom=p['nom'], prenom=p['prenom'],
                       club=p['club'], categorie=p['categorie'], dossard=p['numero_dossard'],
                       telephone=p['telephone'] or '',
                       options=[
                           {'label': 'Repas samedi midi', 'actif': bool(p['repas_samedi_midi'])},
                           {'label': 'Repas samedi soir', 'actif': bool(p['repas_samedi_soir'])},
                           {'label': 'Gala', 'actif': bool(p['gala'])},
                           {'label': 'Collation dimanche midi', 'actif': bool(p['collation_dimanche_midi'])},
                       ],
                       coach_nom=coach['coach_nom'] if coach else None,
                       coach_prenom=coach['coach_prenom'] if coach else None,
                       coach_telephone=coach['coach_telephone'] if coach else None,
                       historique=[{'timestamp': l['timestamp'], 'site': l['site'], 'statut': l['statut']} for l in historique])

    j = conn.execute('''
        SELECT j.*,u.nom,u.prenom FROM juges j
        JOIN users u ON j.user_id=u.id WHERE j.qr_token=?
    ''', (token,)).fetchone()
    if j:
        already = conn.execute("SELECT id FROM access_logs WHERE juge_id=? AND date(timestamp)=date('now')",(j['id'],)).fetchone()
        statut = 'deja_scanne' if already else 'ok'
        conn.execute('INSERT INTO access_logs (juge_id,scanner_id,qr_token,site,statut) VALUES (?,?,?,?,?)',
            (j['id'], current_user.id, token, site, statut))
        conn.commit()
        historique = conn.execute('''
            SELECT timestamp, site, statut FROM access_logs
            WHERE juge_id=? ORDER BY timestamp DESC LIMIT 50
        ''', (j['id'],)).fetchall()
        conn.close()
        return jsonify(statut=statut, type='juge', nom=j['nom'], prenom=j['prenom'],
                       club=j['club'], categorie=j['categorie'], dossard=j['numero_dossard'],
                       telephone=j['telephone'] or '',
                       options=[
                           {'label': 'Repas samedi midi', 'actif': bool(j['repas_samedi_midi'])},
                           {'label': 'Repas samedi soir', 'actif': bool(j['repas_samedi_soir'])},
                           {'label': 'Soirée juges', 'actif': bool(j['soiree_juges'])},
                           {'label': 'Collation dimanche midi', 'actif': bool(j['collation_dimanche_midi'])},
                       ],
                       historique=[{'timestamp': l['timestamp'], 'site': l['site'], 'statut': l['statut']} for l in historique])

    b = conn.execute('''
        SELECT b.*,u.nom,u.prenom FROM benevoles b
        JOIN users u ON b.user_id=u.id WHERE b.qr_token=?
    ''', (token,)).fetchone()
    if b:
        already = conn.execute("SELECT id FROM access_logs WHERE benevole_id=? AND date(timestamp)=date('now')",(b['id'],)).fetchone()
        statut = 'deja_scanne' if already else 'ok'
        conn.execute('INSERT INTO access_logs (benevole_id,scanner_id,qr_token,site,statut) VALUES (?,?,?,?,?)',
            (b['id'], current_user.id, token, site, statut))
        conn.commit()
        historique = conn.execute('''
            SELECT timestamp, site, statut FROM access_logs
            WHERE benevole_id=? ORDER BY timestamp DESC LIMIT 50
        ''', (b['id'],)).fetchall()
        conn.close()
        return jsonify(statut=statut, type='benevole', nom=b['nom'], prenom=b['prenom'],
                       club='Bénévole', categorie='BÉNÉVOLE', dossard=f'B{2028}{b["id"]:04d}',
                       telephone=b['telephone'] or '',
                       options=[],
                       historique=[{'timestamp': l['timestamp'], 'site': l['site'], 'statut': l['statut']} for l in historique])

    conn.close()
    return jsonify(statut='invalide', message='QR code non reconnu'), 404

# ── ADMIN ─────────────────────────────────────────────────────────────────────
@app.route('/admin/droits', methods=['GET', 'POST'])
@login_required
def admin_droits_config():
    if not current_user.is_admin: abort(403)
    conn = get_db()

    if request.method == 'POST':
        forum_cats = [r['nom'] for r in conn.execute('SELECT nom FROM forum_categories').fetchall()]
        resources = [('page', k) for k in PAGE_DEFS] + [('forum_cat', c) for c in forum_cats]
        conn.execute('DELETE FROM droits_config')
        for resource_type, resource_key in resources:
            for droit in PROFILS_CONFIG:
                champ = f"{resource_type}__{resource_key}__{droit}"
                if request.form.get(champ):
                    conn.execute(
                        'INSERT INTO droits_config (resource_type, resource_key, droit) VALUES (?,?,?)',
                        (resource_type, resource_key, droit))
        conn.commit()
        conn.close()
        flash('✅ Droits mis à jour.', 'success')
        return redirect(url_for('admin_droits_config'))

    config = get_droits_config()
    pages_rows = [{'key': k, 'label': v['label'], 'icon': v['icon']} for k, v in PAGE_DEFS.items()]
    forum_cats = [r['nom'] for r in conn.execute('SELECT nom FROM forum_categories ORDER BY ordre').fetchall()]
    conn.close()
    return render_template('admin_droits_config.html',
                            profils=PROFILS_CONFIG, profils_labels=PROFILS_LABELS,
                            pages=pages_rows, forum_cats=forum_cats, config=config)

@app.route('/admin')
@login_required
@require_droit('administration')
def admin():
    if not current_user.is_admin: abort(403)
    conn = get_db()
    users = conn.execute('SELECT * FROM users ORDER BY role,nom').fetchall()
    responsables = conn.execute("SELECT * FROM users WHERE role='responsable' ORDER BY nom").fetchall()
    resp_cats = {}
    for u in responsables:
        rows = conn.execute('SELECT categorie FROM responsable_categories WHERE user_id=?', (u['id'],)).fetchall()
        resp_cats[u['id']] = [r['categorie'] for r in rows]
    cats_taches = [r['categorie'] for r in conn.execute(
        "SELECT DISTINCT categorie FROM taches WHERE categorie!='' ORDER BY categorie").fetchall()]
    cats_budget = [r['categorie'] for r in conn.execute(
        "SELECT DISTINCT categorie FROM budget_lignes ORDER BY categorie").fetchall()]
    all_cats = sorted(set(cats_taches) | set(cats_budget))
    conn.close()
    return render_template('admin.html', users=users, responsables=responsables, resp_cats=resp_cats, all_cats=all_cats)

@app.route('/admin/responsable/new', methods=['POST'])
@login_required
def admin_responsable_new():
    if not current_user.is_admin: abort(403)
    f = request.form
    email = f['email'].strip().lower()
    password = f.get('password','dole2028')
    conn = get_db()
    try:
        conn.execute('INSERT INTO users (email,password_hash,nom,prenom,role,must_change_password) VALUES (?,?,?,?,?,1)',
            (email, generate_password_hash(password),
             f['nom'].strip(), f['prenom'].strip(), 'responsable'))
        conn.commit()
        send_welcome_email(email, f['prenom'].strip(), f['nom'].strip(), password, url_for('login', _external=True))
        flash(f"Responsable {f['prenom']} {f['nom']} créé.", 'success')
    except sqlite3.IntegrityError:
        conn.rollback()
        flash('Email déjà utilisé.', 'danger')
    conn.close()
    return redirect(url_for('admin'))

@app.route('/admin/responsable/<int:id>/categories', methods=['POST'])
@login_required
def admin_responsable_categories(id):
    if not current_user.is_admin: abort(403)
    conn = get_db()
    u = conn.execute("SELECT * FROM users WHERE id=? AND role='responsable'", (id,)).fetchone()
    if not u:
        conn.close(); abort(404)
    cats = [c.strip() for c in request.form.getlist('categories') if c.strip()]
    conn.execute('DELETE FROM responsable_categories WHERE user_id=?', (id,))
    for c in cats:
        conn.execute('INSERT OR IGNORE INTO responsable_categories (user_id,categorie) VALUES (?,?)', (id, c))
    conn.commit(); conn.close()
    flash(f"Catégories mises à jour pour {u['prenom']} {u['nom']}.", 'success')
    return redirect(url_for('admin'))

@app.route('/admin/user/<int:id>/reset', methods=['POST'])
@login_required
def admin_reset(id):
    if not current_user.is_admin: abort(403)
    pwd = request.form.get('password','dole2028')
    conn = get_db()
    conn.execute('UPDATE users SET password_hash=?, must_change_password=1 WHERE id=?',(generate_password_hash(pwd),id))
    u = conn.execute('SELECT email,nom,prenom FROM users WHERE id=?',(id,)).fetchone()
    conn.commit(); conn.close()
    if u:
        send_welcome_email(u['email'], u['prenom'], u['nom'], pwd, url_for('login', _external=True))
    flash('Mot de passe réinitialisé.','success')
    return redirect(url_for('admin'))

@app.route('/admin/user/<int:id>/delete', methods=['POST'])
@login_required
def admin_user_delete(id):
    if not current_user.is_admin: abort(403)
    if id == current_user.id:
        flash('Vous ne pouvez pas supprimer votre propre compte.','danger')
        return redirect(url_for('admin'))
    conn = get_db()
    conn.execute('DELETE FROM users WHERE id=?',(id,))
    conn.commit(); conn.close()
    flash('Utilisateur supprimé.','success')
    return redirect(url_for('admin'))

# ── SAUVEGARDE BASE DE DONNÉES ──────────────────────────────────────────────────
@app.route('/admin/backup')
@login_required
def admin_backup():
    if not current_user.is_admin: abort(403)
    files = sorted(glob.glob(os.path.join(BACKUPS_DIR, 'dole2028_*.db')), reverse=True)
    backups = [{
        'name': os.path.basename(f),
        'size_ko': round(os.path.getsize(f) / 1024, 1),
        'date': datetime.fromtimestamp(os.path.getmtime(f)).strftime('%d/%m/%Y %H:%M'),
    } for f in files]
    return render_template('admin_backup.html', backups=backups,
                            interval_min=BACKUP_INTERVAL_SECONDS // 60, keep=BACKUP_KEEP_COUNT)

@app.route('/admin/backup/now', methods=['POST'])
@login_required
def admin_backup_now():
    if not current_user.is_admin: abort(403)
    path = backup_db()
    if path:
        flash(f'Sauvegarde créée : {os.path.basename(path)}', 'success')
    else:
        flash('Échec de la sauvegarde — voir les logs serveur.', 'danger')
    return redirect(url_for('admin_backup'))

@app.route('/admin/backup/download/<path:filename>')
@login_required
def admin_backup_download(filename):
    if not current_user.is_admin: abort(403)
    # sécurité : empêcher toute traversée de répertoire, on ne sert que depuis BACKUPS_DIR
    safe_name = os.path.basename(filename)
    path = os.path.join(BACKUPS_DIR, safe_name)
    if not os.path.isfile(path) or not safe_name.startswith('dole2028_'):
        abort(404)
    return send_file(path, as_attachment=True, download_name=safe_name)

# ── IMPORT ADAGIO ─────────────────────────────────────────────────────────────

def _normalize(s):
    """Remove accents and lowercase for email generation."""
    return ''.join(c for c in unicodedata.normalize('NFD', str(s))
                   if unicodedata.category(c) != 'Mn').lower()

def _find_col(headers_upper, candidates):
    """Find a column by trying several candidate names (case-insensitive partial match)."""
    for cand in candidates:
        for i, h in enumerate(headers_upper):
            if cand in h or h in cand:
                return i
    return None

def parse_adagio_file(file_storage):
    """
    Parse a CSV or Excel export from ADAGIO.
    Returns (headers, raw_rows_as_dicts).
    """
    fname = file_storage.filename.lower()

    if fname.endswith('.csv'):
        raw = file_storage.read().decode('utf-8-sig', errors='replace')
        # Detect delimiter: semicolon is standard in French exports
        delim = ';' if raw.count(';') >= raw.count(',') else ','
        reader = csv.DictReader(StringIO(raw), delimiter=delim)
        headers = list(reader.fieldnames or [])
        rows = [dict(r) for r in reader if any(v and str(v).strip() for v in r.values())]

    elif fname.endswith(('.xlsx', '.xls')):
        import openpyxl
        wb = openpyxl.load_workbook(file_storage, read_only=True, data_only=True)
        ws = wb.active
        data = [row for row in ws.iter_rows(values_only=True)]
        if not data:
            return [], []
        headers = [str(c).strip() if c is not None else f'Col{i}' for i, c in enumerate(data[0])]
        rows = []
        for row in data[1:]:
            if any(v is not None for v in row):
                rows.append({headers[i]: (str(v).strip() if v is not None else '') for i, v in enumerate(row)})
    else:
        raise ValueError('Format non supporté. Utilisez CSV (.csv) ou Excel (.xlsx).')

    return headers, rows


def map_adagio_rows(headers, rows):
    """
    Auto-map ADAGIO columns to internal fields.
    Returns list of dicts with keys: nom, prenom, club, region, categorie, email, licence.
    """
    H = [h.upper().strip() for h in headers]

    col_idx = {
        'nom':       _find_col(H, ['NOM', 'LAST_NAME', 'GYMNASTE_NOM']),
        'prenom':    _find_col(H, ['PRENOM', 'PRÉNOM', 'FIRST_NAME', 'GYMNASTE_PRENOM']),
        'club':      _find_col(H, ['CLUB', 'ASSOCIATION', 'STRUCT', 'LIBELLE_ASSO', 'LIBASSOC']),
        'region':    _find_col(H, ['REGION', 'LIGUE', 'COMITE', 'COMITÉ', 'LIBLIGUE', 'LIBCOMITE']),
        'categorie': _find_col(H, ['CATEG', 'CATEGORY', 'DIVISION', 'NIVEAU']),
        'email':     _find_col(H, ['EMAIL', 'MAIL', 'COURRIEL', 'E-MAIL']),
        'licence':   _find_col(H, ['LICENCE', 'LICENSE', 'NUMLICENCE', 'N_LICENCE']),
    }

    # Build readable mapping for display (col name → field)
    col_names = {field: (headers[idx] if idx is not None else None) for field, idx in col_idx.items()}

    mapped = []
    for row in rows:
        def get(field):
            idx = col_idx.get(field)
            if idx is None:
                return ''
            return list(row.values())[idx] if idx < len(row) else row.get(headers[idx], '')

        nom      = get('nom').strip().upper()
        prenom   = get('prenom').strip().capitalize()
        club     = get('club').strip() or 'Non renseigné'
        region   = get('region').strip()
        categorie = get('categorie').strip() or 'Non renseignée'
        email    = get('email').strip().lower()
        licence  = get('licence').strip()

        if not nom or not prenom:
            continue

        # Auto-generate email from name if missing
        if not email:
            p = _normalize(prenom).replace(' ', '').replace('-', '')
            n = _normalize(nom).replace(' ', '').replace('-', '')
            email = f"{p}.{n}@dole2028.fr"

        mapped.append(dict(nom=nom, prenom=prenom, club=club, region=region,
                           categorie=categorie, email=email, licence=licence))

    return mapped, col_names


@app.route('/import', methods=['GET', 'POST'])
@login_required
def import_adagio():
    if not current_user.is_admin:
        abort(403)

    if request.method == 'POST':
        f = request.files.get('file')
        if not f or not f.filename:
            flash('Aucun fichier sélectionné.', 'danger')
            return redirect(request.url)
        try:
            headers, raw_rows = parse_adagio_file(f)
            mapped, col_names = map_adagio_rows(headers, raw_rows)

            if not mapped:
                flash('Aucune ligne exploitable trouvée dans le fichier. Vérifiez le format.', 'warning')
                return redirect(request.url)

            # Check duplicates against existing DB
            conn = get_db()
            existing_emails = {r[0] for r in conn.execute('SELECT email FROM users').fetchall()}
            conn.close()
            for r in mapped:
                r['doublon'] = (r['email'] in existing_emails)

            # Store full dataset in a temp JSON file
            tmp_path = os.path.join(TMP_DIR, f'adagio_{uuid.uuid4().hex}.json')
            with open(tmp_path, 'w', encoding='utf-8') as fp:
                json.dump(mapped, fp, ensure_ascii=False)

            nb_doublons = sum(1 for r in mapped if r['doublon'])
            return render_template('import_preview.html',
                                   rows=mapped[:50], total=len(mapped),
                                   nb_doublons=nb_doublons,
                                   col_names=col_names,
                                   tmp_file=os.path.basename(tmp_path))
        except Exception as e:
            flash(f'Erreur de lecture : {e}', 'danger')

    return render_template('import_adagio.html')


@app.route('/import/confirm', methods=['POST'])
@login_required
def import_confirm():
    if not current_user.is_admin:
        abort(403)

    tmp_name = request.form.get('tmp_file', '')
    tmp_path = os.path.join(TMP_DIR, tmp_name)

    if not tmp_name or not os.path.exists(tmp_path):
        flash('Session expirée. Veuillez relancer l\'import.', 'danger')
        return redirect(url_for('import_adagio'))

    with open(tmp_path, encoding='utf-8') as fp:
        rows = json.load(fp)
    os.unlink(tmp_path)

    skip_doublons = request.form.get('skip_doublons') == '1'
    conn = get_db()
    ok, skip, err = 0, 0, 0

    for r in rows:
        if r.get('doublon') and skip_doublons:
            skip += 1
            continue
        try:
            conn.execute('INSERT INTO users (email,password_hash,nom,prenom,role,must_change_password) VALUES (?,?,?,?,?,1)',
                (r['email'], generate_password_hash('dole2028'), r['nom'], r['prenom'], 'participant'))
            uid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
            token = str(uuid.uuid4())
            count = conn.execute('SELECT COUNT(*) FROM participants').fetchone()[0]
            dossard = f"D{2028}{count + 1:04d}"
            conn.execute('INSERT INTO participants (user_id,club,region,categorie,numero_dossard,qr_token) VALUES (?,?,?,?,?,?)',
                (uid, r['club'], r['region'], r['categorie'], dossard, token))
            conn.commit()
            ok += 1
        except sqlite3.IntegrityError:
            conn.rollback()
            skip += 1
        except Exception:
            conn.rollback()
            err += 1

    conn.close()
    cat = 'success' if ok > 0 else 'warning'
    flash(f'✅ Import terminé — {ok} gymnaste(s) créé(s), {skip} doublon(s) ignoré(s), {err} erreur(s).', cat)
    return redirect(url_for('participants_list'))


# ── TÂCHES ───────────────────────────────────────────────────────────────────
def _tache_categories(conn):
    return [r['categorie'] for r in conn.execute(
        "SELECT DISTINCT categorie FROM taches WHERE categorie!='' ORDER BY categorie").fetchall()]

def _editable_categories(conn):
    """Categories the current user may create/edit tasks in."""
    if current_user.is_admin:
        return _tache_categories(conn)
    return current_user.categories()
    
@app.route('/taches/urgentes')
@login_required
def taches_urgentes():
    if not (current_user.is_staff or current_user.has_droit('organisation') or current_user.has_droit('communication')): abort(403)
    conn = get_db()
    taches = conn.execute('''
        SELECT t.*, m.nom mission_nom, m.couleur mission_couleur, u.nom resp_nom, u.prenom resp_prenom
        FROM taches t
        LEFT JOIN missions m ON t.mission_id = m.id
        LEFT JOIN users u ON t.responsable_id = u.id
        WHERE t.echeance != '' AND t.statut != 'termine'
        ORDER BY t.echeance
    ''').fetchall()
    conn.close()

    today = datetime.now().date()
    limite = today + timedelta(days=60)

    en_retard, a_venir = [], []
    for t in taches:
        try:
            d = datetime.strptime(t['echeance'], '%Y-%m-%d').date()
        except (ValueError, TypeError):
            continue
        if d < today:
            en_retard.append(t)
        elif d <= limite:
            a_venir.append(t)

    return render_template('taches_urgentes.html', en_retard=en_retard, a_venir=a_venir, today=today)

@app.route('/taches')
@login_required
def taches_list():
    if not est_autorise('page', 'taches', current_user): abort(403)
    conn = get_db()
    taches = conn.execute('''
        SELECT t.*, m.nom mission_nom, m.couleur mission_couleur, u.nom resp_nom, u.prenom resp_prenom
        FROM taches t
        LEFT JOIN missions m ON t.mission_id = m.id
        LEFT JOIN users u ON t.responsable_id = u.id
        ORDER BY t.categorie, t.created_at
    ''').fetchall()
    by_cat = {}
    for t in taches:
        total = conn.execute('SELECT COUNT(*) FROM sous_taches WHERE tache_id=?', (t['id'],)).fetchone()[0]
        done  = conn.execute("SELECT COUNT(*) FROM sous_taches WHERE tache_id=? AND statut='fait'", (t['id'],)).fetchone()[0]
        cat = t['categorie'] or 'Sans catégorie'
        by_cat.setdefault(cat, []).append({'t': t, 'total': total, 'done': done, 'can_edit': can_edit(t['categorie'])})
    conn.close()
    return render_template('taches_list.html', by_cat=by_cat)

def _get_responsables_taches(conn):
    return conn.execute('''
        SELECT * FROM users
        WHERE role='benevole'
        AND (droits LIKE '%communication%' OR droits LIKE '%organisation%' OR droits LIKE '%administration%')
        ORDER BY nom, prenom
    ''').fetchall()

@app.route('/taches/new', methods=['GET','POST'])
@login_required
def tache_new():
    if not (current_user.is_staff or current_user.has_droit('organisation') or current_user.has_droit('communication')): abort(403)
    conn = get_db()
    missions = conn.execute('SELECT * FROM missions ORDER BY jour, heure_debut').fetchall()
    responsables = _get_responsables_taches(conn)
    editable_cats = _editable_categories(conn)
    if request.method == 'POST':
        f = request.form
        categorie = f.get('categorie','').strip()
        if not can_edit(categorie):
            conn.close(); abort(403)
        mid = f.get('mission_id') or None
        rid = f.get('responsable_id') or None
        conn.execute('''INSERT INTO taches
            (titre,description,statut,priorite,echeance,mission_id,created_by,categorie,responsable_id,delai_libelle,lien)
            VALUES (?,?,?,?,?,?,?,?,?,?,?)''',
            (f['titre'].strip(), f.get('description','').strip(),
             f.get('statut','todo'), f.get('priorite','normale'),
             f.get('echeance',''), mid, current_user.id,
             categorie, rid, f.get('delai_libelle','').strip(),
             f.get('lien','').strip()))
        tid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
        conn.commit(); conn.close()
        flash('Tâche créée.', 'success')
        return redirect(url_for('tache_detail', id=tid))
    preselect_mission = request.args.get('mission', '')
    conn.close()
    return render_template('tache_form.html', action='new', item=None, missions=missions,
                           responsables=responsables, editable_cats=editable_cats, preselect_mission=preselect_mission)

@app.route('/taches/<int:id>')
@login_required
def tache_detail(id):
    if not (current_user.is_staff or current_user.has_droit('organisation') or current_user.has_droit('communication')): abort(403)
    conn = get_db()
    t = conn.execute('''
        SELECT t.*, u.nom resp_nom, u.prenom resp_prenom
        FROM taches t LEFT JOIN users u ON t.responsable_id = u.id WHERE t.id=?''', (id,)).fetchone()
    if not t: abort(404)
    sous_taches = conn.execute('''
        SELECT st.*, u.nom resp_nom, u.prenom resp_prenom
        FROM sous_taches st LEFT JOIN users u ON st.responsable_id = u.id
        WHERE st.tache_id=? ORDER BY st.created_at''', (id,)).fetchall()
    mission = conn.execute('SELECT * FROM missions WHERE id=?', (t['mission_id'],)).fetchone() if t['mission_id'] else None
    responsables = _get_responsables_taches(conn)
    conn.close()
    total = len(sous_taches)
    done  = sum(1 for s in sous_taches if s['statut'] == 'fait')
    editable = can_edit(t['categorie'])
    return render_template('tache_detail.html', t=t, sous_taches=sous_taches, total=total, done=done,
                           mission=mission, editable=editable, responsables=responsables)

@app.route('/taches/<int:id>/edit', methods=['GET','POST'])
@login_required
def tache_edit(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    t = conn.execute('SELECT * FROM taches WHERE id=?', (id,)).fetchone()
    if not t: abort(404)
    if not can_edit(t['categorie']):
        conn.close(); abort(403)
    missions = conn.execute('SELECT * FROM missions ORDER BY jour, heure_debut').fetchall()
    responsables = _get_responsables_taches(conn)
    editable_cats = _editable_categories(conn)
    if request.method == 'POST':
        f = request.form
        categorie = f.get('categorie','').strip()
        if not can_edit(categorie):
            conn.close(); abort(403)
        mid = f.get('mission_id') or None
        rid = f.get('responsable_id') or None
        conn.execute('''UPDATE taches SET titre=?,description=?,statut=?,priorite=?,echeance=?,mission_id=?,
            categorie=?,responsable_id=?,delai_libelle=?,lien=? WHERE id=?''',
            (f['titre'].strip(), f.get('description','').strip(),
             f.get('statut','todo'), f.get('priorite','normale'),
             f.get('echeance',''), mid, categorie, rid, f.get('delai_libelle','').strip(),
             f.get('lien','').strip(), id))
        conn.commit(); conn.close()
        flash('Tâche mise à jour.', 'success')
        return redirect(url_for('tache_detail', id=id))
    conn.close()
    return render_template('tache_form.html', action='edit', item=t, missions=missions,
                           responsables=responsables, editable_cats=editable_cats, preselect_mission='')

@app.route('/taches/<int:id>/delete', methods=['POST'])
@login_required
def tache_delete(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    t = conn.execute('SELECT categorie FROM taches WHERE id=?', (id,)).fetchone()
    if not t: conn.close(); abort(404)
    if not can_edit(t['categorie']):
        conn.close(); abort(403)
    conn.execute('DELETE FROM sous_taches WHERE tache_id=?', (id,))
    conn.execute('DELETE FROM taches WHERE id=?', (id,))
    conn.commit(); conn.close()
    flash('Tâche supprimée.', 'success')
    return redirect(url_for('taches_list'))

@app.route('/taches/<int:id>/sous-tache', methods=['POST'])
@login_required
def sous_tache_new(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    t = conn.execute('SELECT categorie FROM taches WHERE id=?', (id,)).fetchone()
    if not t: conn.close(); abort(404)
    if not can_edit(t['categorie']):
        conn.close(); abort(403)
    titre = request.form.get('titre','').strip()
    lien = request.form.get('lien','').strip()
    rid = request.form.get('responsable_id') or None
    if titre:
        conn.execute('INSERT INTO sous_taches (tache_id,titre,lien,responsable_id) VALUES (?,?,?,?)', (id, titre, lien, rid))
        conn.commit()
    conn.close()
    return redirect(url_for('tache_detail', id=id))
    
@app.route('/sous-tache/<int:id>/toggle', methods=['POST'])
@login_required
def sous_tache_toggle(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    st = conn.execute('''SELECT st.*, t.categorie FROM sous_taches st
        JOIN taches t ON st.tache_id = t.id WHERE st.id=?''', (id,)).fetchone()
    if not st: conn.close(); abort(404)
    if not can_edit(st['categorie']):
        conn.close(); abort(403)
    new_statut = 'todo' if st['statut'] == 'fait' else 'fait'
    conn.execute('UPDATE sous_taches SET statut=? WHERE id=?', (new_statut, id))
    conn.commit()
    tache_id = st['tache_id']
    conn.close()
    return redirect(url_for('tache_detail', id=tache_id))
    
@app.route('/sous-tache/<int:id>/edit', methods=['POST'])
@login_required
def sous_tache_edit(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    st = conn.execute('''SELECT st.*, t.categorie FROM sous_taches st
        JOIN taches t ON st.tache_id = t.id WHERE st.id=?''', (id,)).fetchone()
    if not st: conn.close(); abort(404)
    if not can_edit(st['categorie']):
        conn.close(); abort(403)
    titre = request.form.get('titre','').strip()
    lien = request.form.get('lien','').strip()
    rid = request.form.get('responsable_id') or None
    tache_id = st['tache_id']
    if titre:
        conn.execute('UPDATE sous_taches SET titre=?, lien=?, responsable_id=? WHERE id=?', (titre, lien, rid, id))
        conn.commit()
    conn.close()
    return redirect(url_for('tache_detail', id=tache_id))

@app.route('/sous-tache/<int:id>/delete', methods=['POST'])
@login_required
def sous_tache_delete(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    st = conn.execute('''SELECT st.*, t.categorie FROM sous_taches st
        JOIN taches t ON st.tache_id = t.id WHERE st.id=?''', (id,)).fetchone()
    if not st: conn.close(); abort(404)
    if not can_edit(st['categorie']):
        conn.close(); abort(403)
    tache_id = st['tache_id']
    conn.execute('DELETE FROM sous_taches WHERE id=?', (id,))
    conn.commit(); conn.close()
    return redirect(url_for('tache_detail', id=tache_id))

# ── IMPORT TÂCHES ─────────────────────────────────────────────────────────────
STATUT_MAP = {
    'a faire': 'todo', 'à faire': 'todo',
    'en cours': 'en_cours',
    'termine': 'termine', 'terminé': 'termine', 'fait': 'termine',
}

def parse_taches_file(file_storage):
    import openpyxl
    wb = openpyxl.load_workbook(file_storage, data_only=True)
    ws = None
    for s in wb.worksheets:
        if 'tach' in _normalize(s.title):
            ws = s
            break
    if ws is None:
        ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))

    data = []
    for row in rows[2:]:
        if not row or row[0] is None or not isinstance(row[0], (int, float)):
            continue  # blank line or section header ("▶ CATEGORIE")
        categorie = str(row[1]).strip() if row[1] else ''
        titre = str(row[2]).strip() if row[2] else ''
        if not titre:
            continue
        delai_libelle = str(row[3]).strip() if row[3] else ''
        deadline = row[4] if len(row) > 4 else None
        if isinstance(deadline, datetime):
            echeance = deadline.strftime('%Y-%m-%d')
        elif deadline:
            echeance = str(deadline).strip()
        else:
            echeance = ''
        priorite = str(row[5]).strip() if len(row) > 5 and row[5] else ''
        responsable_txt = str(row[6]).strip() if len(row) > 6 and row[6] else ''
        statut_txt = _normalize(row[7]).strip() if len(row) > 7 and row[7] else ''
        statut = STATUT_MAP.get(statut_txt, 'todo')
        lien = str(row[8]).strip() if len(row) > 8 and row[8] else ''
        notes = str(row[9]).strip() if len(row) > 9 and row[9] else ''
        data.append(dict(categorie=categorie, titre=titre, delai_libelle=delai_libelle,
                          echeance=echeance, priorite=priorite, responsable_txt=responsable_txt,
                          statut=statut, lien=lien, notes=notes))
    return data

def _match_responsable(conn, txt):
    if not txt:
        return None
    t = _normalize(txt)
    for u in conn.execute("SELECT id,nom,prenom FROM users WHERE role IN ('admin','responsable')").fetchall():
        if _normalize(u['nom']) in t or _normalize(f"{u['prenom']} {u['nom']}") in t or t in _normalize(f"{u['prenom']} {u['nom']}"):
            return u['id']
    return None

@app.route('/taches/import', methods=['GET', 'POST'])
@login_required
def taches_import():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    if request.method == 'POST':
        f = request.files.get('file')
        if not f or not f.filename:
            flash('Aucun fichier sélectionné.', 'danger')
            return redirect(request.url)
        try:
            rows = parse_taches_file(f)
            if not rows:
                flash('Aucune tâche exploitable trouvée dans le fichier.', 'warning')
                return redirect(request.url)

            conn = get_db()
            existing = {(r['titre'], r['categorie']) for r in conn.execute('SELECT titre,categorie FROM taches').fetchall()}
            for r in rows:
                r['doublon'] = (r['titre'], r['categorie']) in existing
                r['responsable_id'] = _match_responsable(conn, r['responsable_txt'])
            conn.close()

            tmp_path = os.path.join(TMP_DIR, f'taches_{uuid.uuid4().hex}.json')
            with open(tmp_path, 'w', encoding='utf-8') as fp:
                json.dump(rows, fp, ensure_ascii=False)

            nb_doublons = sum(1 for r in rows if r['doublon'])
            cats = sorted(set(r['categorie'] for r in rows))
            return render_template('taches_import_preview.html', rows=rows, total=len(rows),
                                   nb_doublons=nb_doublons, cats=cats, tmp_file=os.path.basename(tmp_path))
        except Exception as e:
            flash(f'Erreur de lecture : {e}', 'danger')
    return render_template('taches_import.html')

@app.route('/taches/import/confirm', methods=['POST'])
@login_required
def taches_import_confirm():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    tmp_name = request.form.get('tmp_file', '')
    tmp_path = os.path.join(TMP_DIR, tmp_name)
    if not tmp_name or not os.path.exists(tmp_path):
        flash('Session expirée. Veuillez relancer l\'import.', 'danger')
        return redirect(url_for('taches_import'))
    with open(tmp_path, encoding='utf-8') as fp:
        rows = json.load(fp)
    os.unlink(tmp_path)

    skip_doublons = request.form.get('skip_doublons') == '1'
    conn = get_db()
    ok, skip = 0, 0
    for r in rows:
        if not can_edit(r['categorie']):
            skip += 1
            continue
        if r.get('doublon') and skip_doublons:
            skip += 1
            continue
        conn.execute('''INSERT INTO taches
            (titre,description,statut,priorite,echeance,categorie,responsable_id,delai_libelle,lien,created_by)
            VALUES (?,?,?,?,?,?,?,?,?,?)''',
            (r['titre'], r.get('notes',''), r['statut'], r['priorite'], r['echeance'],
             r['categorie'], r.get('responsable_id'), r['delai_libelle'], r.get('lien',''), current_user.id))
        ok += 1
    conn.commit(); conn.close()
    flash(f'✅ Import terminé — {ok} tâche(s) créée(s), {skip} ignorée(s).', 'success' if ok else 'warning')
    return redirect(url_for('taches_list'))

# ── BUDGET ────────────────────────────────────────────────────────────────────
def _budget_categories(conn):
    return [r['categorie'] for r in conn.execute(
        'SELECT DISTINCT categorie FROM budget_lignes ORDER BY categorie').fetchall()]

def _editable_budget_categories(conn):
    if current_user.is_admin:
        return _budget_categories(conn)
    return current_user.categories()

@app.route('/budget')
@login_required
def budget_list():
    if not est_autorise('page', 'budget', current_user): abort(403)
    conn = get_db()
    lignes = conn.execute('SELECT * FROM budget_lignes ORDER BY categorie, code').fetchall()
    by_cat = {}
    for l in lignes:
        by_cat.setdefault(l['categorie'], []).append(l)
    subtotals = {}
    for cat, items in by_cat.items():
        subtotals[cat] = {
            'cout_estime': sum(l['cout_estime'] for l in items),
            'subvention_prevue': sum(l['subvention_prevue'] for l in items),
            'reste_a_charge_prevu': sum(l['reste_a_charge_prevu'] for l in items),
            'cout_reel': sum(l['cout_reel'] for l in items),
            'subvention_recue': sum(l['subvention_recue'] for l in items),
        }
    totals = {
        'cout_estime': sum(l['cout_estime'] for l in lignes),
        'subvention_prevue': sum(l['subvention_prevue'] for l in lignes),
        'reste_a_charge_prevu': sum(l['reste_a_charge_prevu'] for l in lignes),
        'cout_reel': sum(l['cout_reel'] for l in lignes),
        'subvention_recue': sum(l['subvention_recue'] for l in lignes),
    }
    conn.close()
    return render_template('budget_list.html', by_cat=by_cat, subtotals=subtotals, totals=totals)

@app.route('/budget/new', methods=['GET','POST'])
@login_required
def budget_new():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    editable_cats = _editable_budget_categories(conn)
    if request.method == 'POST':
        f = request.form
        categorie = f.get('categorie','').strip()
        if not can_edit(categorie):
            conn.close(); abort(403)
        cout = float(f.get('cout_estime') or 0)
        subv = float(f.get('subvention_prevue') or 0)
        conn.execute('''INSERT INTO budget_lignes
            (categorie,code,poste,detail,cout_estime,subvention_prevue,reste_a_charge_prevu,
             cout_reel,subvention_recue,statut,notes,updated_at)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,datetime('now'))''',
            (categorie, f.get('code','').strip(), f['poste'].strip(), f.get('detail','').strip(),
             cout, subv, cout - subv,
             float(f.get('cout_reel') or 0), float(f.get('subvention_recue') or 0),
             f.get('statut','prevu'), f.get('notes','').strip()))
        conn.commit(); conn.close()
        flash('Ligne de budget créée.', 'success')
        return redirect(url_for('budget_list'))
    conn.close()
    return render_template('budget_form.html', action='new', item=None, editable_cats=editable_cats)

@app.route('/budget/<int:id>/edit', methods=['GET','POST'])
@login_required
def budget_edit(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    item = conn.execute('SELECT * FROM budget_lignes WHERE id=?', (id,)).fetchone()
    if not item: conn.close(); abort(404)
    if not can_edit(item['categorie']):
        conn.close(); abort(403)
    editable_cats = _editable_budget_categories(conn)
    if request.method == 'POST':
        f = request.form
        categorie = f.get('categorie','').strip()
        if not can_edit(categorie):
            conn.close(); abort(403)
        cout = float(f.get('cout_estime') or 0)
        subv = float(f.get('subvention_prevue') or 0)
        conn.execute('''UPDATE budget_lignes SET categorie=?,code=?,poste=?,detail=?,cout_estime=?,
            subvention_prevue=?,reste_a_charge_prevu=?,cout_reel=?,subvention_recue=?,statut=?,notes=?,
            updated_at=datetime('now') WHERE id=?''',
            (categorie, f.get('code','').strip(), f['poste'].strip(), f.get('detail','').strip(),
             cout, subv, cout - subv,
             float(f.get('cout_reel') or 0), float(f.get('subvention_recue') or 0),
             f.get('statut','prevu'), f.get('notes','').strip(), id))
        conn.commit(); conn.close()
        flash('Ligne de budget mise à jour.', 'success')
        return redirect(url_for('budget_list'))
    conn.close()
    return render_template('budget_form.html', action='edit', item=item, editable_cats=editable_cats)

@app.route('/budget/<int:id>/delete', methods=['POST'])
@login_required
def budget_delete(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    item = conn.execute('SELECT categorie FROM budget_lignes WHERE id=?', (id,)).fetchone()
    if not item: conn.close(); abort(404)
    if not can_edit(item['categorie']):
        conn.close(); abort(403)
    conn.execute('DELETE FROM budget_lignes WHERE id=?', (id,))
    conn.commit(); conn.close()
    flash('Ligne de budget supprimée.', 'success')
    return redirect(url_for('budget_list'))

# ── EXPORT BUDGET ─────────────────────────────────────────────────────────────
STATUT_BUDGET_LABELS = {'prevu': 'Prévu', 'engage': 'Engagé', 'realise': 'Réalisé'}

@app.route('/budget/export')
@login_required
def budget_export():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    lignes = conn.execute('SELECT * FROM budget_lignes ORDER BY categorie, code').fetchall()
    conn.close()

    headers = ['Catégorie', 'Code', 'Poste', 'Détail', 'Coût estimé', 'Subvention prévue',
               'Reste à charge (prév.)', 'Coût réel', 'Subvention reçue', 'Statut', 'Notes']
    rows = []
    for l in lignes:
        rows.append({
            'categorie': l['categorie'] or '',
            'code': l['code'] or '',
            'poste': l['poste'],
            'detail': l['detail'] or '',
            'cout_estime': l['cout_estime'],
            'subvention_prevue': l['subvention_prevue'],
            'reste_a_charge_prevu': l['reste_a_charge_prevu'],
            'cout_reel': l['cout_reel'],
            'subvention_recue': l['subvention_recue'],
            'statut': STATUT_BUDGET_LABELS.get(l['statut'], l['statut']),
            'notes': l['notes'] or '',
        })

    wb = build_export_workbook(
        export_name="Suivi budgétaire",
        headers=headers,
        rows=rows,
        category_field="categorie",
    )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'budget_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# ── IMPORT BUDGET ─────────────────────────────────────────────────────────────
_CAT_RE = re.compile(r'^\s*\d+\s*-\s*')
_SUB_RE = re.compile(r'^\d+\.\d+$')

def parse_budget_file(file_storage):
    import openpyxl
    wb = openpyxl.load_workbook(file_storage, data_only=True)
    ws = None
    for s in wb.worksheets:
        if 'budget' in _normalize(s.title):
            ws = s
            break
    if ws is None:
        ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))

    data = []
    current_cat = ''
    for row in rows[8:]:
        if not row or row[0] is None:
            continue
        code_s = str(row[0]).strip()
        if code_s.upper().startswith('TOTAL'):
            continue
        if _CAT_RE.match(code_s):
            current_cat = _CAT_RE.sub('', code_s).strip()
            continue
        if not _SUB_RE.match(code_s):
            continue
        poste = row[1] if len(row) > 1 else None
        if not poste:
            continue  # placeholder empty sub-line
        detail = row[2] if len(row) > 2 and row[2] else ''
        cout = float(row[3]) if len(row) > 3 and row[3] else 0.0
        subv = float(row[4]) if len(row) > 4 and row[4] else 0.0
        reste = float(row[5]) if len(row) > 5 and row[5] is not None else (cout - subv)
        data.append(dict(categorie=current_cat, code=code_s, poste=str(poste).strip(),
                          detail=str(detail).strip(), cout_estime=cout, subvention_prevue=subv,
                          reste_a_charge_prevu=reste))
    return data

@app.route('/budget/import', methods=['GET', 'POST'])
@login_required
def budget_import():
    if not current_user.is_admin: abort(403)
    if request.method == 'POST':
        f = request.files.get('file')
        if not f or not f.filename:
            flash('Aucun fichier sélectionné.', 'danger')
            return redirect(request.url)
        try:
            rows = parse_budget_file(f)
            if not rows:
                flash('Aucune ligne de budget exploitable trouvée dans le fichier.', 'warning')
                return redirect(request.url)

            conn = get_db()
            existing = {(r['categorie'], r['code']) for r in conn.execute('SELECT categorie,code FROM budget_lignes').fetchall()}
            conn.close()
            for r in rows:
                r['doublon'] = (r['categorie'], r['code']) in existing

            tmp_path = os.path.join(TMP_DIR, f'budget_{uuid.uuid4().hex}.json')
            with open(tmp_path, 'w', encoding='utf-8') as fp:
                json.dump(rows, fp, ensure_ascii=False)

            nb_doublons = sum(1 for r in rows if r['doublon'])
            total_estime = sum(r['cout_estime'] for r in rows)
            total_subv = sum(r['subvention_prevue'] for r in rows)
            return render_template('budget_import_preview.html', rows=rows, total=len(rows),
                                   nb_doublons=nb_doublons, total_estime=total_estime, total_subv=total_subv,
                                   tmp_file=os.path.basename(tmp_path))
        except Exception as e:
            flash(f'Erreur de lecture : {e}', 'danger')
    return render_template('budget_import.html')

@app.route('/budget/import/confirm', methods=['POST'])
@login_required
def budget_import_confirm():
    if not current_user.is_admin: abort(403)
    tmp_name = request.form.get('tmp_file', '')
    tmp_path = os.path.join(TMP_DIR, tmp_name)
    if not tmp_name or not os.path.exists(tmp_path):
        flash('Session expirée. Veuillez relancer l\'import.', 'danger')
        return redirect(url_for('budget_import'))
    with open(tmp_path, encoding='utf-8') as fp:
        rows = json.load(fp)
    os.unlink(tmp_path)

    skip_doublons = request.form.get('skip_doublons') == '1'
    conn = get_db()
    ok, skip = 0, 0
    for r in rows:
        if r.get('doublon') and skip_doublons:
            skip += 1
            continue
        conn.execute('''INSERT INTO budget_lignes
            (categorie,code,poste,detail,cout_estime,subvention_prevue,reste_a_charge_prevu,updated_at)
            VALUES (?,?,?,?,?,?,?,datetime('now'))''',
            (r['categorie'], r['code'], r['poste'], r['detail'],
             r['cout_estime'], r['subvention_prevue'], r['reste_a_charge_prevu']))
        ok += 1
    conn.commit(); conn.close()
    flash(f'✅ Import terminé — {ok} ligne(s) créée(s), {skip} ignorée(s).', 'success' if ok else 'warning')
    return redirect(url_for('budget_list'))

# ── EXPORT TÂCHES ────────────────────────────────────────────────────────────
STATUT_LABELS = {'todo': 'À faire', 'en_cours': 'En cours', 'termine': 'Terminé'}

from excel_export import build_export_workbook  # à ajouter en haut du fichier avec tes autres imports

@app.route('/taches/export')
@login_required
def taches_export():
    if not (current_user.is_staff or current_user.has_droit('organisation')):
        abort(403)
    conn = get_db()
    taches = conn.execute('''
        SELECT t.*, u.nom resp_nom, u.prenom resp_prenom
        FROM taches t
        LEFT JOIN users u ON t.responsable_id = u.id
        ORDER BY t.categorie, t.created_at
    ''').fetchall()

    headers = ['N°', 'Catégorie', 'Titre', 'Délai', 'Échéance', 'Priorité',
               'Responsable', 'Statut', 'Lien', 'Notes']

    rows = []
    for i, t in enumerate(taches, start=1):
        responsable = f"{t['resp_prenom']} {t['resp_nom']}" if t['resp_nom'] else ''
        rows.append({
            'n': str(i),
            'categorie': t['categorie'] or '',
            'titre': t['titre'],
            'delai': t['delai_libelle'] or '',
            'echeance': t['echeance'] or '',
            'priorite': t['priorite'] or '',
            'responsable': responsable,
            'statut': STATUT_LABELS.get(t['statut'], t['statut']),
            'lien': t['lien'] or '',
            'notes': t['description'] or '',
        })

        sous_taches = conn.execute(
            'SELECT * FROM sous_taches WHERE tache_id=? ORDER BY created_at', (t['id'],)
        ).fetchall()
        for j, st in enumerate(sous_taches, start=1):
            rows.append({
                'n': f'{i}.{j}',
                'categorie': t['categorie'] or '',
                'titre': f"      ↳ {st['titre']}",
                'delai': '',
                'echeance': '',
                'priorite': '',
                'responsable': '',
                'statut': 'Fait' if st['statut'] == 'fait' else 'À faire',
                'lien': st['lien'] or '',
                'notes': '',
            })

    conn.close()

    wb = build_export_workbook(
        export_name="Tâches",
        headers=headers,
        rows=rows,
        category_field="categorie",
        priority_field="priorite",
    )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'taches_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# ── EXPORT PLANNING ───────────────────────────────────────────────────────────
@app.route('/planning/export')
@login_required
def planning_export():
    if not current_user.is_staff:
        abort(403)
    conn = get_db()
    missions = conn.execute('''
        SELECT m.*, pm.nom parent_nom
        FROM missions m
        LEFT JOIN missions pm ON m.parent_id = pm.id
        ORDER BY m.jour, m.heure_debut
    ''').fetchall()

    headers = ['Jour', 'Mission', 'Site', 'Début', 'Fin', 'Places',
               'Affectés', 'Manque', 'Bénévoles', 'Sous-mission de']

    rows = []
    for m in missions:
        aff = conn.execute('''
            SELECT u.nom, u.prenom FROM affectations a
            JOIN benevoles b ON a.benevole_id = b.id
            JOIN users u ON b.user_id = u.id
            WHERE a.mission_id=? ORDER BY u.nom
        ''', (m['id'],)).fetchall()
        noms = ', '.join(f"{a['prenom']} {a['nom']}" for a in aff)
        rows.append({
            'jour': m['jour'],
            'mission': m['nom'],
            'site': m['site'],
            'debut': m['heure_debut'],
            'fin': m['heure_fin'],
            'places': m['nb_places'],
            'affectes': len(aff),
            'manque': max(m['nb_places'] - len(aff), 0),
            'benevoles': noms,
            'parent': m['parent_nom'] or '',
        })
    conn.close()

    wb = build_export_workbook(
        export_name="Planning bénévoles",
        headers=headers,
        rows=rows,
        category_field="jour",
    )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'planning_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# ── MATÉRIEL ──────────────────────────────────────────────────────────────────
MATERIEL_STATUTS = {'a_faire': 'À faire', 'en_cours': 'En cours', 'fait': 'Fait'}
app.jinja_env.globals['MATERIEL_STATUTS'] = MATERIEL_STATUTS

def get_commissions(conn):
    """Commissions du comité d'organisation (table organigramme), avec leur pôle."""
    return [dict(r) for r in conn.execute(
        """SELECT o.id, o.titre, p.titre AS pole
           FROM organigramme o LEFT JOIN organigramme p ON p.id = o.parent_id
           WHERE o.type='commission' ORDER BY o.id""").fetchall()]

def _commission_id_form(f, commissions):
    """Lit le champ commission_id du formulaire ; None si vide ou inconnu."""
    try:
        cid = int(f.get('commission_id') or 0)
    except ValueError:
        return None
    return cid if cid in {c['id'] for c in commissions} else None

@app.route('/materiel')
@login_required
def materiel_list():
    if not est_autorise('page', 'materiel', current_user): abort(403)
    conn = get_db()
    items = conn.execute('SELECT * FROM materiel ORDER BY intitule').fetchall()
    commissions = get_commissions(conn)
    conn.close()
    # Sections : une par commission (dans l'ordre de l'organigramme), puis « Sans commission ».
    # Les commissions sans matériel restent affichées pour pouvoir y ajouter facilement.
    par_commission = {c['id']: [] for c in commissions}
    sans_commission = []
    for m in items:
        if m['commission_id'] in par_commission:
            par_commission[m['commission_id']].append(m)
        else:
            sans_commission.append(m)
    sections = [dict(c, items=par_commission[c['id']]) for c in commissions]
    return render_template('materiel_list.html', items=items, sections=sections,
                           sans_commission=sans_commission)

@app.route('/materiel/new', methods=['GET', 'POST'])
@login_required
def materiel_new():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    if request.method == 'POST':
        f = request.form
        intitule = f.get('intitule', '').strip()
        if not intitule:
            flash('L\'intitulé est obligatoire.', 'danger')
            conn = get_db(); commissions = get_commissions(conn); conn.close()
            return render_template('materiel_form.html', action='new', item=None, commissions=commissions)
        statut = f.get('statut') if f.get('statut') in MATERIEL_STATUTS else 'a_faire'
        conn = get_db()
        commission_id = _commission_id_form(f, get_commissions(conn))
        conn.execute('''INSERT INTO materiel (intitule, description, fournisseur, quantite, statut, commission_id, updated_at)
            VALUES (?,?,?,?,?,?,datetime('now'))''',
            (intitule, f.get('description', '').strip(), f.get('fournisseur', '').strip(),
             int(f.get('quantite') or 1), statut, commission_id))
        conn.commit(); conn.close()
        flash('Matériel ajouté.', 'success')
        return redirect(url_for('materiel_list'))
    conn = get_db(); commissions = get_commissions(conn); conn.close()
    preselect = request.args.get('commission_id', type=int)
    return render_template('materiel_form.html', action='new', item=None, commissions=commissions,
                           preselect=preselect)

@app.route('/materiel/<int:id>/edit', methods=['GET', 'POST'])
@login_required
def materiel_edit(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    item = conn.execute('SELECT * FROM materiel WHERE id=?', (id,)).fetchone()
    if not item: conn.close(); abort(404)
    if request.method == 'POST':
        f = request.form
        intitule = f.get('intitule', '').strip()
        if not intitule:
            conn.close()
            commissions = get_commissions(conn)
            conn.close()
            flash('L\'intitulé est obligatoire.', 'danger')
            return render_template('materiel_form.html', action='edit', item=item, commissions=commissions)
        statut = f.get('statut') if f.get('statut') in MATERIEL_STATUTS else 'a_faire'
        commission_id = _commission_id_form(f, get_commissions(conn))
        conn.execute('''UPDATE materiel SET intitule=?, description=?, fournisseur=?, quantite=?, statut=?, commission_id=?, updated_at=datetime('now')
            WHERE id=?''',
            (intitule, f.get('description', '').strip(), f.get('fournisseur', '').strip(),
             int(f.get('quantite') or 1), statut, commission_id, id))
        conn.commit(); conn.close()
        flash('Matériel mis à jour.', 'success')
        return redirect(url_for('materiel_list'))
    commissions = get_commissions(conn)
    conn.close()
    return render_template('materiel_form.html', action='edit', item=item, commissions=commissions)

@app.route('/materiel/<int:id>/delete', methods=['POST'])
@login_required
def materiel_delete(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    conn.execute('DELETE FROM materiel WHERE id=?', (id,))
    conn.commit(); conn.close()
    flash('Matériel supprimé.', 'success')
    return redirect(url_for('materiel_list'))

@app.route('/materiel/<int:id>/statut', methods=['POST'])
@login_required
def materiel_statut(id):
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    statut = request.form.get('statut')
    if statut not in MATERIEL_STATUTS: abort(400)
    conn = get_db()
    conn.execute("UPDATE materiel SET statut=?, updated_at=datetime('now') WHERE id=?", (statut, id))
    conn.commit(); conn.close()
    return redirect(url_for('materiel_list'))

@app.route('/materiel/export')
@login_required
def materiel_export():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    conn = get_db()
    items = conn.execute('SELECT * FROM materiel ORDER BY intitule').fetchall()
    noms_commissions = {c['id']: c['titre'] for c in get_commissions(conn)}
    conn.close()
    ordre = list(noms_commissions)
    items = sorted(items, key=lambda m: (ordre.index(m['commission_id']) if m['commission_id'] in noms_commissions else len(ordre),
                                         (m['intitule'] or '').lower()))

    headers = ['Commission', 'Intitulé', 'Description', 'Fournisseur', 'Quantité', 'Statut']
    rows = []
    for m in items:
        rows.append({
            'commission': noms_commissions.get(m['commission_id'], 'Sans commission'),
            'intitule': m['intitule'],
            'description': m['description'] or '',
            'fournisseur': m['fournisseur'] or '',
            'quantite': m['quantite'],
            'statut': MATERIEL_STATUTS.get(m['statut'], m['statut'] or ''),
        })

    wb = build_export_workbook(
        export_name="Matériel",
        headers=headers,
        rows=rows,
        category_field='commission',
    )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'materiel_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

MATERIEL_IMPORT_MAX_LIGNES = 2000   # au-delà, le fichier n'est sûrement pas une liste de matériel
MATERIEL_IMPORT_MAX_VIDES  = 200    # on arrête la lecture après autant de lignes vides d'affilée


def reparer_xlsx_tronque(contenu):
    """Reconstruit un .xlsx dont la fin a été coupée pendant l'envoi.

    Sur certaines tablettes Android, le navigateur se trompe sur la taille d'un
    fichier modifié par une autre appli (Excel, Sheets…) et n'envoie pas les
    derniers octets. Un .xlsx est un zip : la fin contient seulement l'index
    (« répertoire central »), les données sont toutes au début. On relit donc
    chaque élément à partir de son en-tête local et on réécrit un zip propre.
    Retourne les octets du nouveau zip, ou None si rien n'est récupérable.
    """
    import struct, zlib, zipfile
    entrees = []
    pos = 0
    while True:
        pos = contenu.find(b'PK\x03\x04', pos)
        if pos < 0 or pos + 30 > len(contenu):
            break
        (_, flag, methode, _, _, _, csize, _, nlen, xlen) = struct.unpack('<HHHHHIIIHH', contenu[pos + 4:pos + 30])
        nom = contenu[pos + 30:pos + 30 + nlen].decode('utf-8' if flag & 0x800 else 'cp437', errors='replace')
        debut = pos + 30 + nlen + xlen
        try:
            if methode == 8:      # deflate : le flux se termine tout seul
                d = zlib.decompressobj(-15)
                donnees = d.decompress(contenu[debut:])
                if not d.eof:
                    break             # élément coupé : on s'arrête là
                fin = len(contenu) - len(d.unused_data)
            elif methode == 0 and csize:
                donnees = contenu[debut:debut + csize]
                if len(donnees) < csize:
                    break
                fin = debut + csize
            else:
                break
        except zlib.error:
            break
        entrees.append((nom, donnees))
        pos = fin
    if not entrees or not any(n == '[Content_Types].xml' for n, _ in entrees):
        return None
    sortie = BytesIO()
    with zipfile.ZipFile(sortie, 'w', zipfile.ZIP_DEFLATED) as z:
        for nom, donnees in entrees:
            z.writestr(nom, donnees)
    return sortie.getvalue()


def parse_materiel_file(file_storage):
    """Lit un fichier Excel de matériel.

    Lecture en mode « read_only » (flux) : un classeur dont la mise en forme
    descend jusqu'à la ligne 1 048 576 ne charge plus tout en mémoire, ce qui
    faisait tomber le serveur. Lève ValueError avec un message lisible si le
    fichier ne convient pas.
    """
    import openpyxl
    from zipfile import BadZipFile

    nom = (file_storage.filename or '').lower()
    if not nom.endswith(('.xlsx', '.xlsm')):
        raise ValueError("format non pris en charge. Enregistrez le fichier au format Excel (.xlsx) puis réessayez.")
    contenu = file_storage.read()
    taille = len(contenu)
    app.logger.warning('Import matériel : %r reçu, %d octets, début %r', file_storage.filename, taille, contenu[:8])
    if taille == 0:
        raise ValueError("le fichier est arrivé vide (0 octet). Le téléphone n'a pas pu le lire : "
                         "ouvrez-le une fois dans l'application Fichiers, ou copiez-le dans Téléchargements, puis réessayez.")
    if not contenu.startswith(b'PK'):
        raise ValueError(f"le fichier reçu ({taille} octets) n'est pas un classeur .xlsx "
                         f"(début : {contenu[:8]!r}).")
    try:
        wb = openpyxl.load_workbook(BytesIO(contenu), read_only=True, data_only=True)
    except (BadZipFile, KeyError, OSError, ValueError) as e:
        app.logger.warning('Import matériel : classeur illisible (%d octets) : %r, tentative de réparation', taille, e)
        repare = reparer_xlsx_tronque(contenu)
        wb = None
        if repare:
            try:
                wb = openpyxl.load_workbook(BytesIO(repare), read_only=True, data_only=True)
                app.logger.warning('Import matériel : fichier réparé (%d -> %d octets)', taille, len(repare))
            except Exception as e2:
                app.logger.warning('Import matériel : réparation impossible : %r', e2)
        if wb is None:
            raise ValueError(f"ce fichier n'est pas un classeur Excel .xlsx valide "
                             f"({taille} octets reçus, détail : {e}).")

    try:
        ws = None
        for s in wb.worksheets:
            if 'materiel' in _normalize(s.title):
                ws = s
                break
        if ws is None:
            ws = wb.worksheets[0]

        lignes = ws.iter_rows(values_only=True)

        # Repère la ligne d'en-tête (« Intitulé ») dans les 10 premières lignes ;
        # sinon on garde l'ancien comportement : bandeau titre + en-tête = 2 lignes.
        debut = []
        for _ in range(10):
            try:
                debut.append(next(lignes))
            except StopIteration:
                break
        idx_entete = None
        for i, row in enumerate(debut):
            if row and row[0] is not None and 'intitul' in _normalize(row[0]):
                idx_entete = i
                break
        premieres = debut[idx_entete + 1:] if idx_entete is not None else debut[2:]

        data = []
        vides = 0

        def traiter(row):
            nonlocal vides
            row = tuple(row or ())
            if not row or row[0] is None or not str(row[0]).strip():
                vides += 1
                return
            vides = 0
            intitule = str(row[0]).strip()
            description = str(row[1]).strip() if len(row) > 1 and row[1] is not None else ''
            fournisseur = str(row[2]).strip() if len(row) > 2 and row[2] is not None else ''
            qte_raw = row[3] if len(row) > 3 else None
            try:
                quantite = int(float(qte_raw)) if qte_raw not in (None, '') else 1
            except (ValueError, TypeError):
                quantite = 1
            data.append(dict(intitule=intitule[:200], description=description[:1000],
                             fournisseur=fournisseur[:200], quantite=quantite))

        for row in premieres:
            traiter(row)
        for row in lignes:
            if vides >= MATERIEL_IMPORT_MAX_VIDES:
                break
            traiter(row)
            if len(data) > MATERIEL_IMPORT_MAX_LIGNES:
                raise ValueError(f"plus de {MATERIEL_IMPORT_MAX_LIGNES} lignes détectées. "
                                 "Vérifiez qu'il s'agit bien de la liste du matériel.")
        return data
    finally:
        wb.close()

@app.route('/materiel/import', methods=['GET', 'POST'])
@login_required
def materiel_import():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not file.filename:
            flash('Aucun fichier sélectionné.', 'danger')
            return redirect(request.url)
        try:
            rows = parse_materiel_file(file)
            if not rows:
                flash('Aucune ligne de matériel détectée dans ce fichier.', 'warning')
                return redirect(request.url)

            conn = get_db()
            existing = {r['intitule'].strip().lower() for r in conn.execute('SELECT intitule FROM materiel').fetchall()}
            conn.close()
            for r in rows:
                r['doublon'] = r['intitule'].strip().lower() in existing

            tmp_path = os.path.join(TMP_DIR, f'materiel_{uuid.uuid4().hex}.json')
            with open(tmp_path, 'w', encoding='utf-8') as fp:
                json.dump(rows, fp, ensure_ascii=False)

            nb_doublons = sum(1 for r in rows if r['doublon'])
            return render_template('materiel_import_preview.html', rows=rows, total=len(rows),
                                   nb_doublons=nb_doublons, tmp_file=os.path.basename(tmp_path))
        except ValueError as e:
            flash(f'Import impossible : {e}', 'danger')
        except Exception as e:
            app.logger.exception('Erreur pendant l\'analyse du fichier matériel %r', file.filename)
            flash(f'Erreur de lecture du fichier : {e}', 'danger')
    return render_template('materiel_import.html')

@app.route('/materiel/import/confirm', methods=['POST'])
@login_required
def materiel_import_confirm():
    if not (current_user.is_staff or current_user.has_droit('organisation')): abort(403)
    tmp_name = request.form.get('tmp_file', '')
    tmp_path = os.path.join(TMP_DIR, tmp_name)
    if not tmp_name or not os.path.exists(tmp_path):
        flash('Session expirée. Veuillez relancer l\'import.', 'danger')
        return redirect(url_for('materiel_import'))
    with open(tmp_path, encoding='utf-8') as fp:
        rows = json.load(fp)
    os.unlink(tmp_path)

    skip_doublons = request.form.get('skip_doublons') == '1'
    conn = get_db()
    ok, skip = 0, 0
    for r in rows:
        if r.get('doublon') and skip_doublons:
            skip += 1
            continue
        conn.execute('''INSERT INTO materiel (intitule, description, fournisseur, quantite, updated_at)
            VALUES (?,?,?,?,datetime('now'))''',
            (r['intitule'], r['description'], r['fournisseur'], r['quantite']))
        ok += 1
    conn.commit(); conn.close()
    flash(f'✅ Import terminé — {ok} article(s) créé(s), {skip} ignoré(s).', 'success' if ok else 'warning')
    return redirect(url_for('materiel_list'))

# ── CONTACTS ──────────────────────────────────────────────────────────────────
@app.route('/contacts')
@login_required
def contacts_list():
    if not est_autorise('page', 'contacts', current_user): abort(403)
    q = (request.args.get('q') or '').strip()
    conn = get_db()
    if q:
        like = f'%{q}%'
        items = conn.execute('''SELECT * FROM contacts
            WHERE societe LIKE ? OR nom LIKE ? OR prenom LIKE ? OR fonction LIKE ? OR email LIKE ?
            ORDER BY societe, nom''', (like, like, like, like, like)).fetchall()
    else:
        items = conn.execute('SELECT * FROM contacts ORDER BY societe, nom').fetchall()
    conn.close()
    return render_template('contacts_list.html', items=items, q=q)

@app.route('/contacts/new', methods=['GET', 'POST'])
@login_required
def contact_new():
    if not peut_gerer_contacts(): abort(403)
    if request.method == 'POST':
        f = request.form
        nom = f.get('nom', '').strip()
        if not nom:
            flash('Le nom est obligatoire.', 'danger')
            return render_template('contact_form.html', action='new', item=None)
        conn = get_db()
        conn.execute('''INSERT INTO contacts (societe, nom, prenom, fonction, telephone, email, description, updated_at)
            VALUES (?,?,?,?,?,?,?,datetime('now'))''',
            (f.get('societe', '').strip(), nom, f.get('prenom', '').strip(),
             f.get('fonction', '').strip(), f.get('telephone', '').strip(),
             f.get('email', '').strip(), f.get('description', '').strip()))
        conn.commit(); conn.close()
        flash('Contact ajouté.', 'success')
        return redirect(url_for('contacts_list'))
    return render_template('contact_form.html', action='new', item=None)

@app.route('/contacts/<int:id>/edit', methods=['GET', 'POST'])
@login_required
def contact_edit(id):
    if not peut_gerer_contacts(): abort(403)
    conn = get_db()
    item = conn.execute('SELECT * FROM contacts WHERE id=?', (id,)).fetchone()
    if not item: conn.close(); abort(404)
    if request.method == 'POST':
        f = request.form
        nom = f.get('nom', '').strip()
        if not nom:
            conn.close()
            flash('Le nom est obligatoire.', 'danger')
            return render_template('contact_form.html', action='edit', item=item)
        conn.execute('''UPDATE contacts SET societe=?, nom=?, prenom=?, fonction=?, telephone=?, email=?,
            description=?, updated_at=datetime('now') WHERE id=?''',
            (f.get('societe', '').strip(), nom, f.get('prenom', '').strip(),
             f.get('fonction', '').strip(), f.get('telephone', '').strip(),
             f.get('email', '').strip(), f.get('description', '').strip(), id))
        conn.commit(); conn.close()
        flash('Contact mis à jour.', 'success')
        return redirect(url_for('contacts_list'))
    conn.close()
    return render_template('contact_form.html', action='edit', item=item)

@app.route('/contacts/<int:id>/delete', methods=['POST'])
@login_required
def contact_delete(id):
    if not peut_gerer_contacts(): abort(403)
    conn = get_db()
    conn.execute('DELETE FROM contacts WHERE id=?', (id,))
    conn.commit(); conn.close()
    flash('Contact supprimé.', 'success')
    return redirect(url_for('contacts_list'))

@app.route('/contacts/export')
@login_required
def contacts_export():
    if not peut_gerer_contacts(): abort(403)
    conn = get_db()
    items = conn.execute('SELECT * FROM contacts ORDER BY societe, nom').fetchall()
    conn.close()

    headers = ['Société', 'Nom', 'Prénom', 'Fonction', 'Téléphone', 'Email', 'Description']
    rows = []
    for c in items:
        rows.append({
            'societe': c['societe'] or '',
            'nom': c['nom'],
            'prenom': c['prenom'] or '',
            'fonction': c['fonction'] or '',
            'telephone': c['telephone'] or '',
            'email': c['email'] or '',
            'description': c['description'] or '',
        })

    wb = build_export_workbook(
        export_name="Contacts",
        headers=headers,
        rows=rows,
    )

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                      download_name=f'contacts_dole2028_{datetime.now().strftime("%Y%m%d_%H%M")}.xlsx',
                      mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

def parse_contacts_file(file_storage):
    import openpyxl
    wb = openpyxl.load_workbook(file_storage, data_only=True)
    ws = None
    for s in wb.worksheets:
        if 'contact' in _normalize(s.title):
            ws = s
            break
    if ws is None:
        ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))

    data = []
    for row in rows[2:]:
        if not row or not row[1]:
            continue  # ligne vide ou bandeau de titre (colonne Nom = index 1)
        societe = str(row[0]).strip() if len(row) > 0 and row[0] else ''
        nom = str(row[1]).strip() if row[1] else ''
        if not nom:
            continue
        prenom = str(row[2]).strip() if len(row) > 2 and row[2] else ''
        fonction = str(row[3]).strip() if len(row) > 3 and row[3] else ''
        telephone = str(row[4]).strip() if len(row) > 4 and row[4] else ''
        email = str(row[5]).strip() if len(row) > 5 and row[5] else ''
        description = str(row[6]).strip() if len(row) > 6 and row[6] else ''
        data.append(dict(societe=societe, nom=nom, prenom=prenom, fonction=fonction,
                          telephone=telephone, email=email, description=description))
    return data

@app.route('/contacts/import', methods=['GET', 'POST'])
@login_required
def contacts_import():
    if not peut_gerer_contacts(): abort(403)
    if request.method == 'POST':
        file = request.files.get('file')
        if not file or not file.filename:
            flash('Aucun fichier sélectionné.', 'danger')
            return redirect(request.url)
        try:
            rows = parse_contacts_file(file)
            if not rows:
                flash('Aucune ligne de contact détectée dans ce fichier.', 'warning')
                return redirect(request.url)

            conn = get_db()
            existing = {(r['nom'].strip().lower(), (r['societe'] or '').strip().lower())
                        for r in conn.execute('SELECT nom, societe FROM contacts').fetchall()}
            conn.close()
            for r in rows:
                r['doublon'] = (r['nom'].strip().lower(), r['societe'].strip().lower()) in existing

            tmp_path = os.path.join(TMP_DIR, f'contacts_{uuid.uuid4().hex}.json')
            with open(tmp_path, 'w', encoding='utf-8') as fp:
                json.dump(rows, fp, ensure_ascii=False)

            nb_doublons = sum(1 for r in rows if r['doublon'])
            return render_template('contacts_import_preview.html', rows=rows, total=len(rows),
                                   nb_doublons=nb_doublons, tmp_file=os.path.basename(tmp_path))
        except Exception as e:
            flash(f'Erreur de lecture : {e}', 'danger')
    return render_template('contacts_import.html')

@app.route('/contacts/import/confirm', methods=['POST'])
@login_required
def contacts_import_confirm():
    if not peut_gerer_contacts(): abort(403)
    tmp_name = request.form.get('tmp_file', '')
    tmp_path = os.path.join(TMP_DIR, tmp_name)
    if not tmp_name or not os.path.exists(tmp_path):
        flash('Session expirée. Veuillez relancer l\'import.', 'danger')
        return redirect(url_for('contacts_import'))
    with open(tmp_path, encoding='utf-8') as fp:
        rows = json.load(fp)
    os.unlink(tmp_path)

    skip_doublons = request.form.get('skip_doublons') == '1'
    conn = get_db()
    ok, skip = 0, 0
    for r in rows:
        if r.get('doublon') and skip_doublons:
            skip += 1
            continue
        conn.execute('''INSERT INTO contacts (societe, nom, prenom, fonction, telephone, email, description, updated_at)
            VALUES (?,?,?,?,?,?,?,datetime('now'))''',
            (r['societe'], r['nom'], r['prenom'], r['fonction'], r['telephone'], r['email'], r['description']))
        ok += 1
    conn.commit(); conn.close()
    flash(f'✅ Import terminé — {ok} contact(s) créé(s), {skip} ignoré(s).', 'success' if ok else 'warning')
    return redirect(url_for('contacts_list'))

# ── RÉUNIONS D'ORGANISATION ─────────────────────────────────────────────────
@app.route('/reunions')
@login_required
def reunions_list():
    if not est_autorise('page', 'reunions', current_user): abort(403)
    conn = get_db()
    items = conn.execute('''
        SELECT r.*, u.nom crnom, u.prenom crprenom
        FROM reunions r LEFT JOIN users u ON r.created_by = u.id
        ORDER BY r.date, r.heure
    ''').fetchall()
    conn.close()
    return render_template('reunions_list.html', items=items)

@app.route('/reunions/new', methods=['GET', 'POST'])
@login_required
def reunion_new():
    if not est_autorise('page', 'reunions', current_user): abort(403)
    if request.method == 'POST':
        f = request.form
        conn = get_db()
        conn.execute(
            'INSERT INTO reunions (titre,date,heure,lieu,ordre_du_jour,compte_rendu,created_by) VALUES (?,?,?,?,?,?,?)',
            (f.get('titre', '').strip() or "Réunion d'organisation", f['date'], f.get('heure', ''),
             f.get('lieu', ''), f.get('ordre_du_jour', ''), f.get('compte_rendu', ''), current_user.id))
        rid = conn.execute('SELECT last_insert_rowid()').fetchone()[0]
        conn.commit(); conn.close()
        flash('Réunion créée.', 'success')
        return redirect(url_for('reunion_detail', id=rid))
    return render_template('reunion_form.html', action='new', item=None)

@app.route('/reunions/<int:id>')
@login_required
def reunion_detail(id):
    if not est_autorise('page', 'reunions', current_user): abort(403)
    conn = get_db()
    item = conn.execute('SELECT * FROM reunions WHERE id=?', (id,)).fetchone()
    conn.close()
    if not item: abort(404)
    return render_template('reunion_detail.html', item=item)

@app.route('/reunions/<int:id>/edit', methods=['GET', 'POST'])
@login_required
def reunion_edit(id):
    if not est_autorise('page', 'reunions', current_user): abort(403)
    conn = get_db()
    item = conn.execute('SELECT * FROM reunions WHERE id=?', (id,)).fetchone()
    if not item:
        conn.close(); abort(404)
    if request.method == 'POST':
        f = request.form
        conn.execute(
            'UPDATE reunions SET titre=?,date=?,heure=?,lieu=?,ordre_du_jour=?,compte_rendu=? WHERE id=?',
            (f.get('titre', '').strip() or "Réunion d'organisation", f['date'], f.get('heure', ''),
             f.get('lieu', ''), f.get('ordre_du_jour', ''), f.get('compte_rendu', ''), id))
        conn.commit(); conn.close()
        flash('Réunion mise à jour.', 'success')
        return redirect(url_for('reunion_detail', id=id))
    conn.close()
    return render_template('reunion_form.html', action='edit', item=item)

@app.route('/reunions/<int:id>/delete', methods=['POST'])
@login_required
def reunion_delete(id):
    if not est_autorise('page', 'reunions', current_user): abort(403)
    conn = get_db()
    conn.execute('DELETE FROM reunions WHERE id=?', (id,))
    conn.commit(); conn.close()
    flash('Réunion supprimée.', 'success')
    return redirect(url_for('reunions_list'))

# ── BOÎTE À IDÉES ─────────────────────────────────────────────────────────────
IDEE_CATEGORIES = ['Organisation', 'Communication', 'Compétition', 'Bénévoles', 'Logistique & Matériel', 'Animations', 'Autre']
IDEE_STATUTS = {
    'nouvelle': ('Nouvelle', 'secondary'),
    'etude':    ("À l'étude", 'warning'),
    'retenue':  ('Retenue', 'success'),
    'ecartee':  ('Écartée', 'danger'),
}
app.jinja_env.globals['IDEE_STATUTS'] = IDEE_STATUTS

def peut_gerer_idees():
    """Changer le statut, répondre, supprimer : organisation, administration (et admin)."""
    return current_user.has_droit('organisation') or current_user.has_droit('administration')
app.jinja_env.globals['peut_gerer_idees'] = peut_gerer_idees

@app.route('/idees')
@login_required
def idees_list():
    if not est_autorise('page', 'idees', current_user): abort(403)
    statut = request.args.get('statut', '')
    conn = get_db()
    sql = """SELECT i.*, u.nom anom, u.prenom aprenom
             FROM idees i LEFT JOIN users u ON i.created_by = u.id WHERE 1=1"""
    params = []
    if not peut_gerer_idees():
        sql += ' AND i.created_by = ?'; params.append(current_user.id)
    if statut in IDEE_STATUTS:
        sql += ' AND i.statut = ?'; params.append(statut)
    sql += ' ORDER BY i.created_at DESC'
    items = conn.execute(sql, params).fetchall()
    conn.close()
    return render_template('idees_list.html', items=items, statut=statut, gestion=peut_gerer_idees())

@app.route('/idees/new', methods=['GET', 'POST'])
@login_required
def idee_new():
    if not est_autorise('page', 'idees', current_user): abort(403)
    if request.method == 'POST':
        f = request.form
        titre = f.get('titre', '').strip()
        if not titre:
            flash('Merci de donner un titre à ton idée.', 'warning')
            return render_template('idee_form.html', categories=IDEE_CATEGORIES, form=f)
        conn = get_db()
        conn.execute('INSERT INTO idees (titre, description, categorie, created_by) VALUES (?,?,?,?)',
                     (titre, f.get('description', '').strip(), f.get('categorie', ''), current_user.id))
        conn.commit(); conn.close()
        flash('💡 Merci ! Ton idée a bien été envoyée.', 'success')
        return redirect(url_for('idees_list'))
    return render_template('idee_form.html', categories=IDEE_CATEGORIES, form={})

@app.route('/idees/<int:id>', methods=['GET', 'POST'])
@login_required
def idee_detail(id):
    if not est_autorise('page', 'idees', current_user): abort(403)
    conn = get_db()
    item = conn.execute("""SELECT i.*, u.nom anom, u.prenom aprenom
                           FROM idees i LEFT JOIN users u ON i.created_by = u.id WHERE i.id=?""", (id,)).fetchone()
    if not item:
        conn.close(); abort(404)
    if not peut_gerer_idees() and item['created_by'] != current_user.id:
        conn.close(); abort(403)
    if request.method == 'POST':
        if not peut_gerer_idees():
            conn.close(); abort(403)
        statut = request.form.get('statut', 'nouvelle')
        if statut not in IDEE_STATUTS: statut = 'nouvelle'
        conn.execute("UPDATE idees SET statut=?, reponse=?, updated_at=datetime('now') WHERE id=?",
                     (statut, request.form.get('reponse', '').strip(), id))
        conn.commit(); conn.close()
        flash('Idée mise à jour.', 'success')
        return redirect(url_for('idee_detail', id=id))
    conn.close()
    return render_template('idee_detail.html', item=item, gestion=peut_gerer_idees())

@app.route('/idees/<int:id>/delete', methods=['POST'])
@login_required
def idee_delete(id):
    if not est_autorise('page', 'idees', current_user) or not peut_gerer_idees(): abort(403)
    conn = get_db()
    conn.execute('DELETE FROM idees WHERE id=?', (id,))
    conn.commit(); conn.close()
    flash('Idée supprimée.', 'success')
    return redirect(url_for('idees_list'))

# ── ORGANIGRAMME DU COMITÉ D'ORGANISATION ──────────────────────────────────
def peut_gerer_organigramme():
    return (est_autorise('page', 'organigramme', current_user)
            and (current_user.is_staff or current_user.has_droit('organisation')
                 or current_user.has_droit('administration')))

def get_organigramme():
    conn = get_db()
    rows = [dict(r) for r in conn.execute('SELECT * FROM organigramme ORDER BY id').fetchall()]
    conn.close()
    poles = [r for r in rows if r['type'] == 'pole']
    for p in poles:
        p['commissions'] = [r for r in rows if r['type'] == 'commission' and r['parent_id'] == p['id']]
    return {'responsables': [r for r in rows if r['type'] == 'responsable'], 'poles': poles}

def _champs_organigramme():
    return [request.form.get(k, '').strip()[:120] for k in ('prenom', 'nom', 'email', 'telephone')]

def _retour_organigramme():
    return redirect(url_for('dashboard', _anchor='organigramme'))

@app.route('/organigramme')
@login_required
def organigramme():
    if not est_autorise('page', 'organigramme', current_user): abort(403)
    return _retour_organigramme()

@app.route('/organigramme/<int:id>/edit', methods=['POST'])
@login_required
def organigramme_edit(id):
    if not peut_gerer_organigramme(): abort(403)
    conn = get_db()
    item = conn.execute('SELECT * FROM organigramme WHERE id=?', (id,)).fetchone()
    if not item:
        conn.close(); abort(404)
    titre = request.form.get('titre', '').strip()[:120] or item['titre']
    imperative = item['imperative']
    if item['type'] == 'commission':
        imperative = 1 if request.form.get('imperative') else 0
    conn.execute('UPDATE organigramme SET prenom=?,nom=?,email=?,telephone=?,titre=?,imperative=? WHERE id=?',
                 (*_champs_organigramme(), titre, imperative, id))
    conn.commit(); conn.close()
    flash('Organigramme mis à jour.', 'success')
    return _retour_organigramme()

@app.route('/organigramme/<int:pole_id>/ajouter', methods=['POST'])
@login_required
def organigramme_add(pole_id):
    if not peut_gerer_organigramme(): abort(403)
    titre = request.form.get('titre', '').strip()[:120]
    conn = get_db()
    if not conn.execute("SELECT 1 FROM organigramme WHERE id=? AND type='pole'", (pole_id,)).fetchone():
        conn.close(); abort(404)
    if titre:
        conn.execute("INSERT INTO organigramme (type,parent_id,titre,prenom,nom,email,telephone,imperative) "
                     "VALUES ('commission',?,?,?,?,?,?,?)",
                     (pole_id, titre, *_champs_organigramme(), 1 if request.form.get('imperative') else 0))
        conn.commit()
        flash('Sous-tâche ajoutée.', 'success')
    else:
        flash('Indiquez le nom de la sous-tâche.', 'warning')
    conn.close()
    return _retour_organigramme()

@app.route('/organigramme/<int:id>/supprimer', methods=['POST'])
@login_required
def organigramme_delete(id):
    if not peut_gerer_organigramme(): abort(403)
    conn = get_db()
    conn.execute("DELETE FROM organigramme WHERE id=? AND type='commission'", (id,))
    conn.commit(); conn.close()
    flash('Sous-tâche supprimée.', 'success')
    return _retour_organigramme()

# ── RUN ───────────────────────────────────────────────────────────────────────
init_db()
migrate_db()
seed_droits_config_if_empty()
start_backup_thread()

if __name__ == '__main__':
    init_db()
    print("\n" + "="*52)
    print("   DOLE 2028 — Application de Gestion FSCF")
    print("="*52)
    print("   Navigateur  : http://localhost:5000")
    print("   Admin       : admin@dole2028.fr")
    print("   Mot de passe: admin2028")
    print("="*52 + "\n")
    app.run(debug=True, host='0.0.0.0', port=5000)
 
