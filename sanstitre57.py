# -*- coding: utf-8 -*-
"""
Created on Fri Jun 12 12:47:35 2026

@author: USER
"""

# -*- coding: utf-8 -*-
"""
Created on Thu Jun 11 22:39:27 2026

@author: USER
"""

# -*- coding: utf-8 -*-
"""
=============================================================================
  CITÉ TELICO — Système de Gestion Immobilier de Haute Sécurité
  Architecture Modulaire (POO & Requêtes Préparées) — Multi-chambres par Contrat
  Développé avec Python + Tkinter Style Web Moderne + SQLite + ReportLab PDF
  VERSION 6 — Contrat corrigé + PDF avec choix de dossier + aperçu
=============================================================================
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3
import hashlib
import os
import re
import secrets
import subprocess
import sys
from datetime import datetime
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
import logging
import textwrap

# ───────────────────────────────────────────────────────────────────────────
#  CONFIGURATION GLOBALE & PALETTE DE COULEURS
# ───────────────────────────────────────────────────────────────────────────
CONFIG_FILE = "config.txt"

def get_db_path():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            path = f.read().strip()
            if path:
                return path
    return "telico_v4.db"

def set_db_path(new_path):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        f.write(new_path.strip())

C = {
    "bg":         "#0F172A",   # Dark Navy
    "sidebar":    "#1E293B",   
    "card":       "#1E293B",   
    "card2":      "#273449",   
    "accent":     "#6366F1",   # Indigo
    "accent2":    "#8B5CF6",   
    "success":    "#10B981",   
    "warning":    "#F59E0B",   
    "danger":     "#EF4444",   
    "text":       "#F1F5F9",   
    "text2":      "#94A3B8",   
    "border":     "#334155",   
    "input_bg":   "#0F172A",   
    "hover":      "#334155",   
    "white":      "#FFFFFF",
}

def get_conn():
    conn = sqlite3.connect(get_db_path())
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def validate_date(d):
    try:
        datetime.strptime(d, "%Y-%m-%d")
        return True
    except Exception:
        return False


def validate_positive_float(s):
    try:
        v = float(s)
        return v >= 0
    except Exception:
        return False

def hash_password(password, salt=None):
    if salt is None:
        salt = secrets.token_hex(16)
    calc = hashlib.sha256((salt + password).encode('utf-8')).hexdigest()
    return f"{salt}$|{calc}"

def verify_password(stored_password, provided_password):
    if "$|" not in stored_password:
        return False
    salt, hashed = stored_password.split("$|", 1)
    calc = hashlib.sha256((salt + provided_password).encode('utf-8')).hexdigest()
    return calc == hashed

def open_pdf(filepath):
    try:
        if sys.platform.startswith('darwin'):
            subprocess.Popen(['open', filepath])
        elif sys.platform.startswith('win32'):
            os.startfile(filepath)
        else:
            subprocess.Popen(['xdg-open', filepath])
    except Exception as e:
        messagebox.showerror("Erreur d'ouverture", f"Impossible d'ouvrir le PDF automatiquement : {str(e)}")

def init_db():
    with get_conn() as conn:
        c = conn.cursor()
        
        try:
            c.execute("PRAGMA table_info(contrat)")
            columns = [col[1] for col in c.fetchall()]
            if "id_chambre" in columns:
                c.execute("SELECT id_contrat, id_client, date_debut, date_fin, montant FROM contrat")
                anciens_contrats = c.fetchall()
                c.execute("DROP TABLE contrat")
                conn.commit()
        except sqlite3.OperationalError:
            pass

        c.executescript("""
        CREATE TABLE IF NOT EXISTS users (
            id_user     INTEGER PRIMARY KEY AUTOINCREMENT,
            nom         TEXT NOT NULL,
            prenom      TEXT NOT NULL,
            login       TEXT NOT NULL UNIQUE,
            mot_de_passe TEXT NOT NULL,
            role        TEXT NOT NULL DEFAULT 'gerant'
        );

        CREATE TABLE IF NOT EXISTS chambre (
            id_chambre  INTEGER PRIMARY KEY AUTOINCREMENT,
            numero      TEXT NOT NULL UNIQUE,
            type_chambre TEXT NOT NULL,
            prix        REAL NOT NULL,
            statut      TEXT NOT NULL DEFAULT 'Libre'
        );

        CREATE TABLE IF NOT EXISTS client (
            id_client   INTEGER PRIMARY KEY AUTOINCREMENT,
            nom         TEXT NOT NULL,
            prenom      TEXT NOT NULL,
            sexe        TEXT NOT NULL,
            telephone   TEXT,
            profession  TEXT,
            id_chambre  INTEGER REFERENCES chambre(id_chambre) ON DELETE SET NULL,
            date_entree TEXT NOT NULL,
            statut      TEXT NOT NULL DEFAULT 'Actif'
        );

        CREATE TABLE IF NOT EXISTS contrat (
            id_contrat  INTEGER PRIMARY KEY AUTOINCREMENT,
            id_client   INTEGER NOT NULL REFERENCES client(id_client) ON DELETE CASCADE,
            date_debut  TEXT NOT NULL,
            date_fin    TEXT,
            montant     REAL NOT NULL
        );

        CREATE TABLE IF NOT EXISTS contrat_chambre (
            id_contrat  INTEGER NOT NULL REFERENCES contrat(id_contrat) ON DELETE CASCADE,
            id_chambre  INTEGER NOT NULL REFERENCES chambre(id_chambre) ON DELETE CASCADE,
            PRIMARY KEY (id_contrat, id_chambre)
        );

        CREATE TABLE IF NOT EXISTS paiement (
            id_paiement  INTEGER PRIMARY KEY AUTOINCREMENT,
            id_client    INTEGER NOT NULL REFERENCES client(id_client) ON DELETE CASCADE,
            id_contrat   INTEGER REFERENCES contrat(id_contrat) ON DELETE SET NULL,
            date_paiement TEXT NOT NULL,
            mois_paye    TEXT NOT NULL,
            montant      REAL NOT NULL,
            statut       TEXT NOT NULL DEFAULT 'Complet',
            numero_recu  TEXT NOT NULL UNIQUE
        );

        CREATE TABLE IF NOT EXISTS depense (
            id_depense   INTEGER PRIMARY KEY AUTOINCREMENT,
            libelle      TEXT NOT NULL,
            montant      REAL NOT NULL,
            date_depense TEXT NOT NULL
        );
        
        CREATE TABLE IF NOT EXISTS reconciliation (
            id_reco      INTEGER PRIMARY KEY AUTOINCREMENT,
            month        TEXT NOT NULL,
            total_paiements REAL NOT NULL,
            total_depenses   REAL NOT NULL,
            solde           REAL NOT NULL,
            actual_remitted REAL,
            status       TEXT NOT NULL DEFAULT 'pending',
            note         TEXT,
            created_by   TEXT,
            created_at   TEXT NOT NULL,
            approved_by  TEXT,
            approved_at  TEXT
        );
        """)
        
        if 'anciens_contrats' in locals() and anciens_contrats:
            for row in anciens_contrats:
                c.execute("INSERT OR IGNORE INTO contrat (id_contrat, id_client, date_debut, date_fin, montant) VALUES (?, ?, ?, ?, ?)", row)

        # ── Migration : ajout des colonnes id_contrat / statut sur paiement ──
        # (nécessaire pour les bases créées avec une version antérieure)
        c.execute("PRAGMA table_info(paiement)")
        pcols = [col[1] for col in c.fetchall()]
        if "id_contrat" not in pcols:
            c.execute("ALTER TABLE paiement ADD COLUMN id_contrat INTEGER REFERENCES contrat(id_contrat) ON DELETE SET NULL")
        if "statut" not in pcols:
            c.execute("ALTER TABLE paiement ADD COLUMN statut TEXT NOT NULL DEFAULT 'Complet'")
        conn.commit()
        try:
            # Attempt to migrate legacy cloture rows into reconciliation on first run
            migrate_cloture_to_reconciliation()
        except Exception:
            # non-fatal: don't block startup if migration fails
            logging.exception("Migration cloture -> reconciliation failed")

        # Migration: ensure reconciliation has required columns and unique index on month
        try:
            c.execute("PRAGMA table_info(reconciliation)")
            reco_cols = [col[1] for col in c.fetchall()]
            if 'approved_by' not in reco_cols:
                c.execute("ALTER TABLE reconciliation ADD COLUMN approved_by TEXT")
            if 'approved_at' not in reco_cols:
                c.execute("ALTER TABLE reconciliation ADD COLUMN approved_at TEXT")
            # create unique index on month to prevent duplicate reconciliations
            c.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_reco_month ON reconciliation(month)")
            conn.commit()
        except sqlite3.OperationalError:
            pass

        res = conn.execute("SELECT COUNT(*) FROM users WHERE role='admin'").fetchone()
        if res[0] == 0:
            hashed_master = hash_password("Aziz224@")
            conn.execute("""INSERT INTO users (nom, prenom, login, mot_de_passe, role) 
                            VALUES ('DIALLO', 'Abdoul Aziz', 'Aziz', ?, 'admin')""", (hashed_master,))
        conn.commit()

def migrate_cloture_to_reconciliation():
    """Migrate legacy `cloture` rows into `reconciliation`.
    Creates a DB backup, converts `mois` labels to ISO (YYYY-MM) and inserts
    records into `reconciliation` when absent. Writes a small report file.
    """
    db = get_db_path()
    if not os.path.exists(db):
        return
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup = f"{db}.bak_{ts}"
    try:
        import shutil
        shutil.copyfile(db, backup)
    except Exception:
        logging.exception("Failed to create DB backup for migration")

    migrated = []
    skipped = []
    failed = []
    with get_conn() as conn:
        try:
            rows = conn.execute("SELECT id_cloture, mois, date_cloture, total_du, total_encaisse, total_depense, solde, statut, valide_par, commentaire FROM cloture").fetchall()
        except Exception:
            rows = []
        for r in rows:
            idc, mois_label, date_cloture, total_du, total_encaisse, total_depense, solde, statut, valide_par, commentaire = r
            ym = parse_mois_vers_annee_mois(mois_label) if mois_label else None
            if not ym:
                failed.append((mois_label, 'parse_failed'))
                continue
            exists = conn.execute("SELECT 1 FROM reconciliation WHERE month=?", (ym,)).fetchone()
            if exists:
                skipped.append((ym, 'exists'))
                continue
            rec_status = 'closed' if (statut and 'valid' in statut.lower()) else 'discrepancy_approved'
            created_by = valide_par or 'system'
            created_at = date_cloture or datetime.now().isoformat()
            approved_by = valide_par if rec_status == 'closed' else None
            approved_at = date_cloture if rec_status == 'closed' else None
            try:
                conn.execute(
                    "INSERT INTO reconciliation (month, total_paiements, total_depenses, solde, actual_remitted, status, note, created_by, created_at, approved_by, approved_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (ym, total_encaisse or 0, total_depense or 0, solde or 0, total_encaisse or None, rec_status, (commentaire or None), created_by, created_at, approved_by, approved_at)
                )
                migrated.append(ym)
            except sqlite3.IntegrityError:
                skipped.append((ym, 'integrity'))
            except Exception:
                logging.exception('Failed inserting migrated row for %s', ym)
                failed.append((ym, 'insert_failed'))
        conn.commit()

    report = f"migration_reco_report_{ts}.txt"
    try:
        with open(report, 'w', encoding='utf-8') as rf:
            rf.write(f"DB backup: {backup}\n")
            rf.write(f"Migrated: {len(migrated)}\n")
            for m in migrated:
                rf.write(f"MIGRATED: {m}\n")
            rf.write(f"Skipped: {len(skipped)}\n")
            for s in skipped:
                rf.write(f"SKIPPED: {s}\n")
            rf.write(f"Failed: {len(failed)}\n")
            for f_ in failed:
                rf.write(f"FAILED: {f_}\n")
    except Exception:
        logging.exception('Failed to write migration report')

def reconcile_month(month=None):
    """Return totals for the given month (YYYY-MM). If month is None, uses current month."""
    if month is None:
        month = datetime.now().strftime("%Y-%m")
    with get_conn() as conn:
        total_paiements = conn.execute("SELECT COALESCE(SUM(montant),0) FROM paiement WHERE strftime('%Y-%m', date_paiement)=?", (month,)).fetchone()[0]
        total_depenses = conn.execute("SELECT COALESCE(SUM(montant),0) FROM depense WHERE strftime('%Y-%m', date_depense)=?", (month,)).fetchone()[0]
    solde = total_paiements - total_depenses
    return {"month": month, "total_paiements": total_paiements, "total_depenses": total_depenses, "solde": solde}

def insert_reconciliation(record):
    """Insert a reconciliation record. record is a dict with keys matching columns."""
    with get_conn() as conn:
        conn.execute(
            "INSERT INTO reconciliation (month, total_paiements, total_depenses, solde, actual_remitted, status, note, created_by, created_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (
                record.get("month"),
                record.get("total_paiements", 0),
                record.get("total_depenses", 0),
                record.get("solde", 0),
                record.get("actual_remitted"),
                record.get("status", "pending"),
                record.get("note"),
                record.get("created_by", "gerant"),
                record.get("created_at", datetime.now().isoformat())
            )
        )
        conn.commit()

MOIS_MAP = {
    "janvier": 1, "january": 1,
    "février": 2, "fevrier": 2, "february": 2,
    "mars": 3, "march": 3,
    "avril": 4, "april": 4,
    "mai": 5, "may": 5,
    "juin": 6, "june": 6,
    "juillet": 7, "july": 7,
    "août": 8, "aout": 8, "august": 8,
    "septembre": 9, "september": 9,
    "octobre": 10, "october": 10,
    "novembre": 11, "november": 11,
    "décembre": 12, "decembre": 12, "december": 12,
}

def parse_mois_vers_annee_mois(mois_str):
    """Convertit 'Juillet 2026' (ou 'July 2026') en '2026-07'. Retourne None si non reconnu."""
    try:
        parts = mois_str.strip().split()
        if len(parts) != 2:
            return None
        nom, annee = parts[0].lower(), parts[1]
        num = MOIS_MAP.get(nom)
        if not num or not annee.isdigit():
            return None
        return f"{annee}-{num:02d}"
    except Exception:
        return None

def get_montant_paye_mois(id_client, mois, conn=None):
    """Somme déjà encaissée pour ce client, pour ce mois donné (toutes tranches confondues)."""
    close = conn is None
    conn = conn or get_conn()
    try:
        row = conn.execute(
            "SELECT COALESCE(SUM(montant),0) FROM paiement WHERE id_client=? AND mois_paye=?",
            (id_client, mois)
        ).fetchone()
        return row[0]
    finally:
        if close:
            conn.close()

# ───────────────────────────────────────────────────────────────────────────
#  COMPOSANTS GRAPHIQUES MODERNES
# ───────────────────────────────────────────────────────────────────────────
def make_entry(parent, show="", width=30):
    frame = tk.Frame(parent, bg=C["border"], bd=0)
    entry = tk.Entry(frame, bg=C["input_bg"], fg=C["text"], insertbackground=C["text"],
                     relief="flat", bd=0, font=("Segoe UI", 11), show=show, width=width)
    entry.pack(padx=1, pady=1, fill="x", ipady=6, ipadx=10)
    entry.bind("<FocusIn>", lambda e: frame.config(bg=C["accent"]))
    entry.bind("<FocusOut>", lambda e: frame.config(bg=C["border"]))
    return frame, entry

def make_btn(parent, text, cmd, color=None, small=False):
    bg = color or C["accent"]
    fsize = 10 if small else 11
    pad = (12, 6) if small else (20, 8)
    btn = tk.Button(parent, text=text, command=cmd, bg=bg, fg=C["white"],
                    relief="flat", bd=0, cursor="hand2",
                    font=("Segoe UI", fsize, "bold"), padx=pad[0], pady=pad[1],
                    activebackground=C["accent2"], activeforeground=C["white"])
    btn.bind("<Enter>", lambda e: btn.config(bg=C["accent2"]))
    btn.bind("<Leave>", lambda e: btn.config(bg=bg))
    return btn

def make_label(parent, text, size=11, bold=False, color=None):
    fw = "bold" if bold else "normal"
    col = color or C["text"]
    return tk.Label(parent, text=text, bg=parent["bg"], fg=col, font=("Segoe UI", size, fw))

def make_combo(parent, values, width=25):
    style = ttk.Style()
    style.theme_use("clam")
    style.configure("Tel.TCombobox", fieldbackground=C["input_bg"], background=C["input_bg"],
                    foreground=C["text"], selectbackground=C["accent"], bordercolor=C["border"],
                    lightcolor=C["border"], darkcolor=C["border"], arrowcolor=C["text2"])
    cb = ttk.Combobox(parent, values=values, width=width, style="Tel.TCombobox", font=("Segoe UI", 11), state="readonly")
    return cb

def styled_table(parent, cols, height=12):
    style = ttk.Style()
    style.configure("Tel.Treeview", background=C["card"], foreground=C["text"], fieldbackground=C["card"],
                    borderwidth=0, font=("Segoe UI", 10), rowheight=34)
    style.configure("Tel.Treeview.Heading", background=C["bg"], foreground=C["accent"],
                    font=("Segoe UI", 10, "bold"), relief="flat")
    # light variant for white cards
    style.configure("Tel.Treeview.Light", background=C["white"], foreground=C["sidebar"], fieldbackground=C["white"],
                    borderwidth=0, font=("Segoe UI", 10), rowheight=30)
    style.configure("Tel.Treeview.Light.Heading", background=C["white"], foreground=C["sidebar"],
                    font=("Segoe UI", 10, "bold"), relief="flat")
    style.map("Tel.Treeview", background=[("selected", C["accent"])], foreground=[("selected", C["white"])])
    
    frame = tk.Frame(parent, bg=C["bg"])
    tree = ttk.Treeview(frame, columns=cols, show="headings", height=height, style="Tel.Treeview")
    for col in cols:
        tree.heading(col, text=col)
        tree.column(col, width=120, anchor="center")
    
    vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
    hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
    tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
    
    tree.grid(row=0, column=0, sticky="nsew")
    vsb.grid(row=0, column=1, sticky="ns")
    hsb.grid(row=1, column=0, sticky="ew")
    frame.grid_rowconfigure(0, weight=1)
    frame.grid_columnconfigure(0, weight=1)
    return frame, tree

def card_frame(parent, title=""):
    outer = tk.Frame(parent, bg=C["card"], highlightthickness=1, highlightbackground=C["border"])
    if title:
        tk.Label(outer, text=title, bg=C["card"], fg=C["text"], font=("Segoe UI", 12, "bold"), pady=10, padx=15).pack(anchor="w")
    inner = tk.Frame(outer, bg=C["card"], padx=15, pady=15)
    inner.pack(fill="both", expand=True)
    return outer, inner

def stat_card(parent, title, value, icon, color, col, row):
    # Use a light card on dark background for better contrast
    f = tk.Frame(parent, bg=C["white"], bd=0, relief="flat")
    f.grid(row=row, column=col, padx=8, pady=8, sticky="nsew")
    # Icon badge
    badge = tk.Frame(f, bg=color, width=46, height=46)
    badge.pack(pady=(12, 6))
    badge.pack_propagate(False)
    tk.Label(badge, text=icon, bg=color, fg=C["white"], font=("Segoe UI", 16)).pack(expand=True)
    # Value and title
    tk.Label(f, text=str(value), bg=C["white"], fg=C["sidebar"], font=("Segoe UI", 16, "bold")).pack()
    tk.Label(f, text=title, bg=C["white"], fg=C["text2"], font=("Segoe UI", 9)).pack(pady=(0, 12))


def draw_sparkline(parent, data, width=180, height=36, line_color="#FFFFFF"):
    """Dessine une mini-graphique (sparkline) dans un Canvas Tkinter."""
    # use a light background for the sparkline card
    c = tk.Canvas(parent, width=width, height=height, bg=C["white"], highlightthickness=0)
    if not data:
        c.pack(padx=6, pady=(4, 8))
        return c
    # normalize
    vals = list(map(float, data))
    mn, mx = min(vals), max(vals)
    rng = mx - mn if mx != mn else 1
    pts = []
    for i, v in enumerate(vals):
        x = (i / (len(vals) - 1)) * (width - 6) + 3
        y = height - 3 - ((v - mn) / rng) * (height - 6)
        pts.append((x, y))
    # draw line
    for a, b in zip(pts, pts[1:]):
        c.create_line(a[0], a[1], b[0], b[1], fill=line_color, width=2, smooth=True)
    # area fill subtle
    poly = []
    poly.extend([coord for p in pts for coord in p])
    poly = [pts[0][0], height - 2] + poly + [pts[-1][0], height - 2]
    # Tkinter does not support 8-digit hex with alpha (RRGGBBAA). Replace the
    # invalid alpha color and guard against TclError so the app doesn't crash
    # during initialization if the canvas cannot parse a color.
    try:
        c.create_polygon(poly, fill=C.get("white", "#ffffff"), outline="")
    except tk.TclError:
        # If color parsing fails for any reason, silently skip the area fill
        # to avoid breaking app startup; the sparkline lines will still draw.
        pass
    c.pack(padx=6, pady=(4, 8))
    return c

# ───────────────────────────────────────────────────────────────────────────
#  MOTEUR D'EXPORTATION PDF
# ───────────────────────────────────────────────────────────────────────────
class PDFExporter:
    @staticmethod
    def get_save_path(default_name):
        path = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("Fichiers PDF", "*.pdf")],
            initialfile=default_name,
            title="Enregistrer le rapport PDF"
        )
        return path

    @staticmethod
    def _draw_header(pdf, width, height, title, subtitle, right_lines=None):
        pdf.setFillColor(colors.HexColor("#1E293B"))
        pdf.rect(0, height - 100, width, 100, fill=True, stroke=False)
        pdf.setFillColor(colors.white)
        pdf.setFont("Helvetica-Bold", 20)
        pdf.drawString(30, height - 52, title)
        pdf.setFont("Helvetica", 12)
        pdf.drawCentredString(width / 2, height - 72, subtitle)
        if right_lines:
            pdf.setFont("Helvetica-Bold", 10)
            y = height - 48
            for line in right_lines:
                pdf.drawRightString(width - 30, y, line)
                y -= 14

    @staticmethod
    def _draw_footer(pdf, width, page_num=None):
        pdf.setFont("Helvetica-Oblique", 8)
        pdf.setFillColor(colors.HexColor("#94A3B8"))
        pdf.drawCentredString(width / 2, 30, f"Document généré automatiquement — {datetime.now().strftime('%Y-%m-%d %H:%M')}")
        if page_num is not None:
            pdf.drawRightString(width - 30, 30, f"Page {page_num}")

    @staticmethod
    def generate_list(filename_default, title, headers, rows, totals=None, center=False):
        """totals: liste optionnelle de tuples (libellé, valeur_formatée) affichés en bas du tableau."""
        filepath = PDFExporter.get_save_path(filename_default)
        if not filepath:
            return
        try:
            pdf = canvas.Canvas(filepath, pagesize=A4)
            width, height = A4

            page_num = 1
            PDFExporter._draw_header(pdf, width, height, "CITÉ TELICO", title, [datetime.now().strftime("%Y-%m-%d %H:%M")])

            # Table drawing setup
            margin_x = 30
            y = height - 120
            row_h = 20
            col_width = (width - 2 * margin_x) / max(len(headers), 1)

            # Draw header row with accent background
            pdf.setFillColor(colors.HexColor("#6366F1"))
            pdf.rect(margin_x, y - row_h + 4, width - 2 * margin_x, row_h + 2, fill=True, stroke=False)
            pdf.setFillColor(colors.white)
            pdf.setFont("Helvetica-Bold", 10)
            for idx, h in enumerate(headers):
                if center:
                    cx = margin_x + idx * col_width + (col_width / 2)
                    pdf.drawCentredString(cx, y - 14, str(h))
                else:
                    pdf.drawString(margin_x + idx * col_width + 4, y - 14, str(h))
            y -= (row_h + 6)

            pdf.setFont("Helvetica", 9)

            def ensure_space(min_y=80):
                nonlocal y, page_num
                if y < min_y:
                    PDFExporter._draw_footer(pdf, width, page_num=page_num)
                    pdf.showPage()
                    page_num += 1
                    PDFExporter._draw_header(pdf, width, height, "CITÉ TELICO", title, [datetime.now().strftime("%Y-%m-%d %H:%M")])
                    y = height - 120
                    # header row on new page
                    pdf.setFillColor(colors.HexColor("#6366F1"))
                    pdf.rect(margin_x, y - row_h + 4, width - 2 * margin_x, row_h + 2, fill=True, stroke=False)
                    pdf.setFillColor(colors.white)
                    pdf.setFont("Helvetica-Bold", 10)
                    for idx, h in enumerate(headers):
                        if center:
                            cx = margin_x + idx * col_width + (col_width / 2)
                            pdf.drawCentredString(cx, y - 14, str(h))
                        else:
                            pdf.drawString(margin_x + idx * col_width + 4, y - 14, str(h))
                    y -= (row_h + 6)
                    pdf.setFont("Helvetica", 9)

            # Draw rows with alternating background
            alternate = False
            for r in rows:
                ensure_space()
                if alternate:
                    pdf.setFillColor(colors.HexColor("#F8FAFC"))
                    pdf.rect(margin_x, y - row_h + 4, width - 2 * margin_x, row_h + 2, fill=True, stroke=False)
                    pdf.setFillColor(colors.HexColor("#1E293B"))
                else:
                    pdf.setFillColor(colors.HexColor("#1E293B"))
                for idx, val in enumerate(r):
                    tx = str(val)
                    # numeric formatting
                    try:
                        fv = float(val)
                        txt_val = f"{fv:,.0f}"
                        if center:
                            cx = margin_x + idx * col_width + (col_width / 2)
                            pdf.drawCentredString(cx, y - 14, txt_val)
                        else:
                            pdf.drawRightString(margin_x + (idx + 1) * col_width - 6, y - 14, txt_val)
                    except Exception:
                        # wrap long text
                        wrapped = textwrap.shorten(tx, width=30, placeholder="...")
                        if center:
                            cx = margin_x + idx * col_width + (col_width / 2)
                            pdf.drawCentredString(cx, y - 14, wrapped)
                        else:
                            pdf.drawString(margin_x + idx * col_width + 4, y - 14, wrapped)
                y -= (row_h + 6)
                alternate = not alternate

            # Totals box
            if totals:
                ensure_space(140)
                box_w = min(300, width - 2 * margin_x)
                box_h = 18 * len(totals) + 16
                bx = (width - box_w) / 2
                by = y - box_h
                pdf.setFillColor(colors.HexColor("#E6E7FF"))
                pdf.roundRect(bx, by, box_w, box_h, 6, fill=True, stroke=False)
                pdf.setFillColor(colors.HexColor("#1E293B"))
                pdf.setFont("Helvetica-Bold", 11)
                ty = by + box_h - 20
                for label, value in totals:
                    if center:
                        pdf.drawCentredString(bx + box_w / 2, ty, f"{label} : {value}")
                    else:
                        pdf.drawString(bx + 12, ty, str(label))
                        pdf.drawRightString(bx + box_w - 12, ty, str(value))
                    ty -= 18
                y = by - 20

            # Footer
            PDFExporter._draw_footer(pdf, width)

            pdf.save()
            messagebox.showinfo("Export PDF", f"Rapport enregistré avec succès.")
            open_pdf(filepath)
        except Exception as ex:
            logging.exception(ex)
            messagebox.showerror("Erreur PDF", f"Échec de l'exportation : {str(ex)}")

    @staticmethod
    def generate_receipt(filepath, data):
        """Génère un reçu de paiement individuel.
        data: dict avec client, chambres, mois, date, numero_recu, montant_verse,
              montant_du, deja_paye_avant, reste, statut
        """
        width, height = A4
        pdf = canvas.Canvas(filepath, pagesize=A4)

        PDFExporter._draw_header(pdf, width, height, "CITÉ TELICO", "Reçu de Paiement de Loyer", [f"N° Reçu : {data['numero_recu']}", f"Date : {data['date']}"])

        # Client info box
        box_x = 30
        box_y = height - 140
        box_w = width - 60
        pdf.setFillColor(colors.HexColor("#F8FAFC"))
        pdf.roundRect(box_x, box_y - 60, box_w, 56, 6, fill=True, stroke=False)
        pdf.setFillColor(colors.HexColor("#1E293B"))
        pdf.setFont("Helvetica-Bold", 11)
        pdf.drawString(box_x + 10, box_y - 18, f"Locataire : {data['client']}")
        pdf.setFont("Helvetica", 10)
        pdf.drawString(box_x + 10, box_y - 34, f"Chambres : {data.get('chambres','')}")
        pdf.drawRightString(box_x + box_w - 10, box_y - 18, f"Mois : {data['mois']}")

        # Payment details
        y = box_y - 80
        pdf.setFont("Helvetica-Bold", 12)
        pdf.setFillColor(colors.HexColor("#6366F1"))
        pdf.drawString(30, y, "Détails du Paiement")
        y -= 18
        pdf.setStrokeColor(colors.HexColor("#E6EEF8"))
        pdf.line(30, y, width - 30, y)
        y -= 14

        pdf.setFont("Helvetica", 11)
        pdf.setFillColor(colors.HexColor("#1E293B"))
        pdf.drawString(30, y, "Loyer mensuel dû :")
        pdf.drawRightString(width - 30, y, f"{data['montant_du']:,.0f} GNF")
        y -= 18
        if data.get('deja_paye_avant', 0) > 0:
            pdf.drawString(30, y, "Déjà versé précédemment (ce mois) :")
            pdf.drawRightString(width - 30, y, f"{data['deja_paye_avant']:,.0f} GNF")
            y -= 18

        # Big amount box
        amt_box_h = 48
        pdf.setFillColor(colors.HexColor("#10B981") if data['statut'] == "Complet" else colors.HexColor("#F59E0B"))
        pdf.roundRect(30, y - amt_box_h, width - 60, amt_box_h, 6, fill=True, stroke=False)
        pdf.setFillColor(colors.white)
        pdf.setFont("Helvetica-Bold", 14)
        pdf.drawString(40, y - 28, f"Montant versé : {data['montant_verse']:,.0f} GNF")
        y -= (amt_box_h + 14)

        pdf.setFont("Helvetica-Bold", 12)
        pdf.setFillColor(colors.HexColor("#1E293B"))
        if data['statut'] == "Complet":
            pdf.drawString(30, y, "Statut : LOYER ENTIÈREMENT PAYÉ")
        else:
            pdf.drawString(30, y, "Statut : PAIEMENT PARTIEL (ACOMPTE)")
            y -= 18
            pdf.setFillColor(colors.HexColor("#EF4444"))
            pdf.drawString(30, y, f"Reste à payer : {data['reste']:,.0f} GNF")

        # Signatures
        y -= 60
        pdf.setStrokeColor(colors.HexColor("#CBD5E1"))
        pdf.line(30, y, 200, y)
        pdf.line(width - 200, y, width - 30, y)
        pdf.setFont("Helvetica", 10)
        pdf.setFillColor(colors.HexColor("#1E293B"))
        pdf.drawString(30, y - 14, "Signature du Locataire")
        pdf.drawString(width - 200, y - 14, "Signature du Gérant / Bailleur")

        # Footer
        PDFExporter._draw_footer(pdf, width, page_num=1)
        pdf.save()

    @staticmethod
    def generate_reconciliation(filename_default, record):
        """Generate a reconciliation PDF for a single month.
        record: dict or tuple (month, total_paiements, total_depenses, solde, actual_remitted, status, note, created_by, created_at, approved_by, approved_at)
        """
        filepath = PDFExporter.get_save_path(filename_default)
        if not filepath:
            return
        try:
            pdf = canvas.Canvas(filepath, pagesize=A4)
            width, height = A4
            # Normalize record into a dict
            if isinstance(record, tuple) or isinstance(record, list):
                (month, pay, dep, solde, remit, status, note, created_by, created_at, approved_by, approved_at) = (
                    record[0], record[1], record[2], record[3], record[4], record[5], record[6] if len(record) > 6 else None,
                    record[7] if len(record) > 7 else None, record[8] if len(record) > 8 else None, record[9] if len(record) > 9 else None, record[10] if len(record) > 10 else None
                )
            elif isinstance(record, dict):
                month = record.get('month')
                pay = record.get('total_paiements')
                dep = record.get('total_depenses')
                solde = record.get('solde')
                remit = record.get('actual_remitted')
                status = record.get('status')
                note = record.get('note')
                created_by = record.get('created_by')
                created_at = record.get('created_at')
                approved_by = record.get('approved_by')
                approved_at = record.get('approved_at')
            else:
                messagebox.showerror("Erreur PDF", "Format d'enregistrement inconnu pour l'export.")
                return

            title = f"Réconciliation — {month}"
            PDFExporter._draw_header(pdf, width, height, "CITÉ TELICO", title)
            y = height - 140
            pdf.setFont("Helvetica", 11)
            pdf.setFillColor(colors.HexColor("#1E293B"))
            pdf.drawString(40, y, f"Mois : {month}")
            y -= 18
            pdf.drawString(40, y, f"Total encaissements : {pay:,.0f} GNF")
            y -= 18
            pdf.drawString(40, y, f"Total dépenses     : {dep:,.0f} GNF")
            y -= 18
            pdf.drawString(40, y, f"Solde attendu       : {solde:,.0f} GNF")
            y -= 18
            if remit is not None:
                pdf.drawString(40, y, f"Montant remis       : {remit:,.0f} GNF")
                y -= 18
                pdf.drawString(40, y, f"Écart               : {(remit - solde):,.0f} GNF")
                y -= 18
            pdf.drawString(40, y, f"Statut              : {status}")
            y -= 18
            if note:
                pdf.drawString(40, y, "Note :")
                y -= 14
                for line in textwrap.wrap(note, 90):
                    pdf.drawString(50, y, line)
                    y -= 14
                y -= 6
            # Created / approved info
            if created_by or created_at:
                pdf.drawString(40, y, f"Enregistré par : {created_by or '-'} le {created_at or '-'}")
                y -= 18
            if approved_by or approved_at:
                pdf.drawString(40, y, f"Approuvé par    : {approved_by or '-'} le {approved_at or '-'}")
                y -= 18

            # Signature lines
            y -= 24
            pdf.setStrokeColor(colors.HexColor("#CBD5E1"))
            pdf.line(40, y, 240, y)
            pdf.line(width - 240, y, width - 40, y)
            pdf.setFont("Helvetica", 10)
            pdf.drawString(40, y - 14, "Signature du Gérant")
            pdf.drawString(width - 240, y - 14, "Signature du Boss / Vérificateur")

            PDFExporter._draw_footer(pdf, width)
            pdf.save()
            messagebox.showinfo("Export PDF", "Réconciliation exportée en PDF avec succès.")
            open_pdf(filepath)
        except Exception as ex:
            logging.exception(ex)
            messagebox.showerror("Erreur PDF", f"Échec de l'exportation : {str(ex)}")

# ───────────────────────────────────────────────────────────────────────────
#  FONCTIONS MÉTIER — CONTRATS / PAIEMENTS / SITUATION MENSUELLE
# ───────────────────────────────────────────────────────────────────────────
def get_contrat_actif(id_client, conn=None):
    """Retourne (id_contrat, montant, date_debut, date_fin, chambres_str) du contrat
    actif (non résilié) le plus récent pour ce client, ou None."""
    today = datetime.now().strftime("%Y-%m-%d")
    close = conn is None
    conn = conn or get_conn()
    try:
        row = conn.execute("""
            SELECT id_contrat, montant, date_debut, date_fin FROM contrat
            WHERE id_client=? AND (date_fin IS NULL OR date_fin = '' OR date_fin >= ?)
            ORDER BY id_contrat DESC LIMIT 1
        """, (id_client, today)).fetchone()
        if not row:
            return None
        chambres = conn.execute("""
            SELECT group_concat(ch.numero, ', ') FROM contrat_chambre cc
            JOIN chambre ch ON cc.id_chambre = ch.id_chambre
            WHERE cc.id_contrat = ?
        """, (row[0],)).fetchone()[0] or ""
        return (row[0], row[1], row[2], row[3], chambres)
    finally:
        if close:
            conn.close()

def situation_mensuelle(mois, conn=None):
    """Retourne une liste de tuples décrivant la situation de chaque locataire actif
    pour le mois donné : (id_client, nom_complet, chambres, montant_du, montant_paye, reste, statut)."""
    close = conn is None
    conn = conn or get_conn()
    try:
        clients = conn.execute(
            "SELECT id_client, nom || ' ' || prenom FROM client WHERE statut='Actif'"
        ).fetchall()
        resultats = []
        for id_client, nom_complet in clients:
            contrat = get_contrat_actif(id_client, conn)
            if not contrat:
                continue
            _, montant_du, _, _, chambres = contrat
            paye = get_montant_paye_mois(id_client, mois, conn)
            reste = max(montant_du - paye, 0)
            if paye <= 0:
                statut = "Impayé"
            elif reste > 0:
                statut = "Partiel"
            else:
                statut = "Complet"
            resultats.append((id_client, nom_complet, chambres, montant_du, paye, reste, statut))
        return resultats
    finally:
        if close:
            conn.close()

# ───────────────────────────────────────────────────────────────────────────
#  AUTHENTIFICATION
# ───────────────────────────────────────────────────────────────────────────
class LoginWindow(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Cité TELICO — Authentification Sûre")
        self.geometry("450x520")
        self.configure(bg=C["bg"])
        self.resizable(False, False)
        init_db()
        self._build()

    def _build(self):
        tk.Frame(self, bg=C["accent"], height=5).pack(fill="x")
        tk.Label(self, text="🏢", bg=C["bg"], font=("Segoe UI", 44)).pack(pady=(30, 0))
        tk.Label(self, text="Cité TELICO", bg=C["bg"], fg=C["text"], font=("Segoe UI", 22, "bold")).pack()
        
        tk.Label(self, text="Identifiant", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=50, pady=(30, 2))
        self.f_log, self.e_login = make_entry(self, width=32)
        self.f_log.pack(padx=50, fill="x")
        
        tk.Label(self, text="Mot de passe", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=50, pady=(15, 2))
        self.f_pwd, self.e_pwd = make_entry(self, show="*", width=32)
        self.f_pwd.pack(padx=50, fill="x")
        
        self.lbl_msg = tk.Label(self, text="", bg=C["bg"], fg=C["danger"], font=("Segoe UI", 10))
        self.lbl_msg.pack(pady=10)
        
        make_btn(self, "Entrer Sécurisé  →", self._login).pack(pady=10, padx=50, fill="x")
        self.bind("<Return>", lambda e: self._login())

    def _login(self):
        login = self.e_login.get().strip()
        pwd = self.e_pwd.get().strip()
        if not login or not pwd:
            self.lbl_msg.config(text="Veuillez remplir tous les champs.")
            return
        with get_conn() as conn:
            row = conn.execute("SELECT id_user, prenom || ' ' || nom, mot_de_passe, role FROM users WHERE login = ?", (login,)).fetchone()
        if row and verify_password(row[2], pwd):
            self.destroy()
            MainApp(user_id=row[0], user_nom=row[1], user_role=row[3]).mainloop()
        else:
            self.lbl_msg.config(text="Identifiants invalides ou inconnus.")

# ───────────────────────────────────────────────────────────────────────────
#  APPLICATION EN CHEF
# ───────────────────────────────────────────────────────────────────────────
class MainApp(tk.Tk):
    def __init__(self, user_id, user_nom, user_role):
        super().__init__()
        self.user_id = user_id
        self.user_nom = user_nom
        self.user_role = user_role
        self.title("Système Directeur — Cité TELICO")
        self.geometry("1250x780")
        self.configure(bg=C["bg"])
        self._build()
        self.show_page("dashboard")

    def _build(self):
        top = tk.Frame(self, bg=C["sidebar"], height=60)
        top.pack(fill="x", side="top")
        top.pack_propagate(False)
        tk.Label(top, text="🏢  Cité TELICO", bg=C["sidebar"], fg=C["text"], font=("Segoe UI", 14, "bold")).pack(side="left", padx=25)
        tk.Label(top, text=f"👤 Session : {self.user_nom} [{self.user_role.upper()}]", bg=C["sidebar"], fg=C["text2"], font=("Segoe UI", 10, "italic")).pack(side="right", padx=20)
        
        body = tk.Frame(self, bg=C["bg"])
        body.pack(fill="both", expand=True)
        self.sidebar = tk.Frame(body, bg=C["sidebar"], width=220)
        self.sidebar.pack(fill="y", side="left")
        self.sidebar.pack_propagate(False)
        
        self.content = tk.Frame(body, bg=C["bg"])
        self.content.pack(fill="both", expand=True)
        self._build_nav()

    def _build_nav(self):
        nav_items = [
            ("dashboard",  "📊  Tableau de Bord"),
            ("clients",    "👥  Gestion Clients"),
            ("chambres",   "🚪  Gestion Chambres"),
            ("contrats",   "📋  Suivi Contrats"),
            ("paiements",  "💳  Flux Paiements"),
            ("situation",  "📅  Situation Mensuelle"),
            ("depenses",   "💸  Registre Dépenses"),
            ("reconciliation", "📆  Historique Réconciliations"),
            ("settings",   "⚙️  Paramètres"),
        ]
        self.nav_btns = {}
        tk.Frame(self.sidebar, bg=C["border"], height=1).pack(fill="x", pady=15)
        for key, text in nav_items:
            btn = tk.Button(self.sidebar, text=f"  {text}", anchor="w", bg=C["sidebar"], fg=C["text2"],
                            activebackground=C["accent"], activeforeground=C["white"], relief="flat", bd=0,
                            cursor="hand2", font=("Segoe UI", 11), padx=15, pady=12, command=lambda k=key: self.show_page(k))
            btn.pack(fill="x", padx=8, pady=2)
            self.nav_btns[key] = btn
            
        logout_container = tk.Frame(self.sidebar, bg=C["sidebar"])
        logout_container.pack(fill="x", side="bottom", pady=20, padx=8)
        btn_logout = tk.Button(logout_container, text="  🚪  Déconnexion", anchor="w", bg=C["danger"], fg=C["white"],
                               relief="flat", bd=0, cursor="hand2", font=("Segoe UI", 11, "bold"), padx=15, pady=12, command=self._logout)
        btn_logout.pack(fill="x")

    def show_page(self, key):
        for k, b in self.nav_btns.items():
            if k == key: b.config(bg=C["accent"], fg=C["white"])
            else: b.config(bg=C["sidebar"], fg=C["text2"])
        for w in self.content.winfo_children(): w.destroy()
        
        pages_map = {
            "dashboard": PageDashboard, "clients": PageClients, "chambres": PageChambres,
            "contrats": PageContrats, "paiements": PagePaiements, "situation": PageSituation, "depenses": PageDepenses, "settings": PageSettings,
            "reconciliation": PageReconciliation,
        }
        if key in pages_map: pages_map[key](self.content, self).pack(fill="both", expand=True)

    def _logout(self):
        if messagebox.askyesno("Déconnexion", "Fermer la session en cours ?"):
            self.destroy()
            LoginWindow().mainloop()

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 1 : TABLEAU DE BORD
# ───────────────────────────────────────────────────────────────────────────
class PageDashboard(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=C["bg"])
        hdr.pack(fill="x", padx=30, pady=(15, 5))
        make_label(hdr, "Tableau de Bord & Vue d'ensemble", 16, bold=True).pack(side="left")
        make_btn(hdr, "Clôturer le mois", self._open_reconcile, color=C["accent2"]).pack(side="right", padx=6)
        
        with get_conn() as conn:
            ch_tot = conn.execute("SELECT COUNT(*) FROM chambre").fetchone()[0]
            ch_occ = conn.execute("SELECT COUNT(*) FROM chambre WHERE statut='Occupée'").fetchone()[0]
            ch_lib = ch_tot - ch_occ
            cl_act = conn.execute("SELECT COUNT(*) FROM client WHERE statut='Actif'").fetchone()[0]
            p_tot = conn.execute("SELECT COALESCE(SUM(montant),0) FROM paiement").fetchone()[0]
            d_tot = conn.execute("SELECT COALESCE(SUM(montant),0) FROM depense").fetchone()[0]
            solde = p_tot - d_tot

        grid1 = tk.Frame(self, bg=C["bg"])
        grid1.pack(fill="x", padx=22, pady=2)
        for i in range(4): grid1.columnconfigure(i, weight=1)
        stat_card(grid1, "Chambres de la Cité", ch_tot, "🏠", C["accent"], 0, 0)
        stat_card(grid1, "Occupations réelles", ch_occ, "🔑", C["warning"], 1, 0)
        stat_card(grid1, "Chambres Disponibles", ch_lib, "✅", C["success"], 2, 0)
        stat_card(grid1, "Locataires Actifs", cl_act, "👥", C["accent2"], 3, 0)

        grid2 = tk.Frame(self, bg=C["bg"])
        grid2.pack(fill="x", padx=22, pady=2)
        for i in range(3): grid2.columnconfigure(i, weight=1)
        stat_card(grid2, "Encaissements Totaux (GNF)", f"{p_tot:,.0f}", "💰", C["success"], 0, 0)
        stat_card(grid2, "Dépenses Totales (GNF)", f"{d_tot:,.0f}", "💸", C["danger"], 1, 0)
        stat_card(grid2, "Bénéfice Net Constaté", f"{solde:,.0f}", "📈", C["accent"], 2, 0)

        # Sparklines: données mensuelles (6 mois)
        months = []
        today = datetime.now()
        for i in range(5, -1, -1):
            total_month = today.year * 12 + today.month - 1 - i
            yy = total_month // 12
            mm = total_month % 12 + 1
            months.append(f"{yy}-{mm:02d}")

        pay_data = []
        dep_data = []
        with get_conn() as conn:
            for mth in months:
                pay = conn.execute("SELECT COALESCE(SUM(montant),0) FROM paiement WHERE strftime('%Y-%m', date_paiement)=?", (mth,)).fetchone()[0]
                dep = conn.execute("SELECT COALESCE(SUM(montant),0) FROM depense WHERE strftime('%Y-%m', date_depense)=?", (mth,)).fetchone()[0]
                pay_data.append(pay)
                dep_data.append(dep)

        spark_frame = tk.Frame(self, bg=C["bg"])
        spark_frame.pack(fill="x", padx=22, pady=(10, 4))
        # Encaissements sparkline
        left = tk.Frame(spark_frame, bg=C["card"], bd=0)
        left.pack(side="left", padx=12, pady=2, fill="x", expand=True)
        tk.Label(left, text="Encaissements (6 mois)", bg=C["card"], fg=C["text"], font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=8, pady=(8,0))
        tk.Label(left, text=f"{p_tot:,.0f} GNF", bg=C["card"], fg=C["success"], font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=8)
        draw_sparkline(left, pay_data, width=360, height=48, line_color="#10B981")

        # Dépenses sparkline
        right = tk.Frame(spark_frame, bg=C["card"], bd=0)
        right.pack(side="left", padx=12, pady=2, fill="x", expand=True)
        tk.Label(right, text="Dépenses (6 mois)", bg=C["card"], fg=C["text"], font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=8, pady=(8,0))
        tk.Label(right, text=f"{d_tot:,.0f} GNF", bg=C["card"], fg=C["danger"], font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=8)
        draw_sparkline(right, dep_data, width=360, height=48, line_color="#EF4444")

        tbl_title_frame = tk.Frame(self, bg=C["bg"])
        tbl_title_frame.pack(fill="x", padx=30, pady=(20, 5))
        make_label(tbl_title_frame, "📋 Les 10 derniers locataires enregistrés", 12, bold=True, color=C["accent"]).pack(side="left")

        cols = ("ID", "Nom", "Prénom", "Sexe", "Téléphone", "Profession", "Date Entrée", "Statut")
        _, self.recent_tree = styled_table(self, cols, height=6)
        _.pack(fill="both", expand=True, padx=30, pady=(0, 15))

        self._load_recent_clients()

    def _load_recent_clients(self):
        for c in self.recent_tree.get_children(): 
            self.recent_tree.delete(c)
        with get_conn() as conn:
            query = """SELECT id_client, nom, prenom, sexe, telephone, profession, date_entree, statut 
                       FROM client 
                       ORDER BY id_client DESC 
                       LIMIT 10"""
            for row in conn.execute(query).fetchall():
                self.recent_tree.insert("", "end", values=row)

    def _open_reconcile(self):
        ReconcileDialog(self)

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 2 : CLIENTS
# ───────────────────────────────────────────────────────────────────────────
class PageClients(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._sel_id = None
        self._build()
        self._refresh()

    def _build(self):
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=25, pady=(20, 10))
        make_label(bar, "Registre Général des Clients", 16, bold=True).pack(side="left")
        make_btn(bar, "📥 Télécharger Liste (PDF)", self._pdf_export, color=C["accent2"]).pack(side="right", padx=4)
        make_btn(bar, "❌ Désactiver", self._disable, color=C["danger"]).pack(side="right", padx=4)
        make_btn(bar, "✏️ Modifier", self._open_edit, color=C["warning"]).pack(side="right", padx=4)
        make_btn(bar, "➕ Ajouter Locataire", self._open_add, color=C["success"]).pack(side="right", padx=4)

        cols = ("ID", "Nom", "Prénom", "Sexe", "Téléphone", "Profession", "Date Entrée", "Statut")
        _, self.tree = styled_table(self, cols, height=14)
        _.pack(fill="both", expand=True, padx=25, pady=10)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

    def _on_select(self, e):
        sel = self.tree.selection()
        if sel: self._sel_id = self.tree.item(sel[0])["values"][0]

    def _refresh(self):
        for c in self.tree.get_children(): self.tree.delete(c)
        with get_conn() as conn:
            for row in conn.execute("SELECT id_client, nom, prenom, sexe, telephone, profession, date_entree, statut FROM client").fetchall():
                self.tree.insert("", "end", values=row)

    def _open_add(self): ClientForm(self, None)
    def _open_edit(self):
        if self._sel_id: ClientForm(self, self._sel_id)
        else: messagebox.showwarning("Sélection", "Sélectionnez un client.")

    def _disable(self):
        if not self._sel_id: return
        if messagebox.askyesno("Confirmation", "Désactiver ce client ?"):
            with get_conn() as conn:
                conn.execute("UPDATE client SET statut='Inactif' WHERE id_client=?", (self._sel_id,))
                conn.commit()
            self._refresh()

    def _pdf_export(self):
        with get_conn() as conn:
            rows = conn.execute("SELECT nom, prenom, sexe, telephone, profession, date_entree, statut FROM client").fetchall()
        PDFExporter.generate_list("liste_clients.pdf", "REGISTRE DES LOCATAIRES", ["Nom", "Prénom", "Sexe", "Tél", "Profession", "Entrée", "Statut"], rows, center=True)

class ClientForm(tk.Toplevel):
    def __init__(self, page, client_id):
        super().__init__(page)
        self.page = page
        self.client_id = client_id
        self.title("Fiche Client")
        self.geometry("460x540")
        self.configure(bg=C["bg"])
        self.grab_set()
        self._build()

    def _build(self):
        tk.Label(self, text="📝 Informations Locataire", bg=C["bg"], fg=C["accent"], font=("Segoe UI", 14, "bold")).pack(pady=15)
        fields = [("Nom *", "nom"), ("Prénom *", "prenom"), ("Téléphone", "tel"), ("Profession", "prof")]
        self.entries = {}
        for lbl, key in fields:
            tk.Label(self, text=lbl, bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
            _, e = make_entry(self, width=35)
            _.pack(padx=40, pady=(2, 6))
            self.entries[key] = e
            
        tk.Label(self, text="Sexe *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        self.cb_sexe = make_combo(self, ["M", "F"], width=32)
        self.cb_sexe.pack(padx=40, pady=(2, 6))
        self.cb_sexe.set("M")

        tk.Label(self, text="Date Entrée (AAAA-MM-JJ) *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, self.e_date = make_entry(self, width=35)
        _.pack(padx=40, pady=(2, 12))
        self.e_date.insert(0, datetime.now().strftime("%Y-%m-%d"))

        make_btn(self, "💾 Enregistrer la Fiche", self._save, color=C["success"]).pack(pady=15)
        if self.client_id: self._load_data()


class ReconcileDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.title("Clôture Mensuelle - Réconciliation")
        self.geometry("520x360")
        self.configure(bg=C["bg"])
        self.grab_set()
        self._build()

    def _build(self):
        month = datetime.now().strftime("%Y-%m")
        data = reconcile_month(month)

        tk.Label(self, text=f"Réconciliation pour {month}", bg=C["bg"], fg=C["accent"], font=("Segoe UI", 14, "bold")).pack(pady=12)

        box = tk.Frame(self, bg=C["card"], padx=12, pady=12)
        box.pack(fill="x", padx=20, pady=8)
        tk.Label(box, text=f"Total encaissements : {data['total_paiements']:,.0f} GNF", bg=C["card"], fg=C["text"], font=("Segoe UI", 11)).pack(anchor="w")
        tk.Label(box, text=f"Total dépenses     : {data['total_depenses']:,.0f} GNF", bg=C["card"], fg=C["text"], font=("Segoe UI", 11)).pack(anchor="w")
        tk.Label(box, text=f"Solde attendu       : {data['solde']:,.0f} GNF", bg=C["card"], fg=C["text"], font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=(6,0))

        form = tk.Frame(self, bg=self["bg"])
        form.pack(fill="x", padx=20, pady=(8,4))
        tk.Label(form, text="Montant remis au boss (GNF)", bg=self["bg"], fg=C["text2"]).pack(anchor="w")
        _, self.e_remitted = make_entry(form, width=30)
        _.pack(pady=4)

        tk.Label(form, text="Note / Explication (si écart)", bg=self["bg"], fg=C["text2"]).pack(anchor="w")
        self.txt_note = tk.Text(form, height=4, bg=C["card"], fg=C["text"], bd=0)
        self.txt_note.pack(fill="x", pady=(4,6))

        actions = tk.Frame(self, bg=self["bg"])
        actions.pack(fill="x", padx=20, pady=8)
        make_btn(actions, "Valider et Clôturer", lambda: self._validate(data), color=C["success"]).pack(side="right", padx=6)
        make_btn(actions, "Signaler écart", lambda: self._report_discrepancy(data), color=C["warning"]).pack(side="right", padx=6)

    def _validate(self, data):
        try:
            rem = float(self.e_remitted.get())
        except Exception:
            messagebox.showerror("Saisie invalide", "Entrez un montant valide pour le montant remis.")
            return
        # Create pending record awaiting boss approval
        has_discrepancy = abs(rem - data['solde']) >= 0.5
        status = "discrepancy_pending" if has_discrepancy else "approved_pending"
        record = {
            "month": data['month'],
            "total_paiements": data['total_paiements'],
            "total_depenses": data['total_depenses'],
            "solde": data['solde'],
            "actual_remitted": rem,
            "status": status,
            "note": self.txt_note.get("1.0", "end").strip(),
            "created_by": "gerant",
            "created_at": datetime.now().isoformat()
        }
        insert_reconciliation(record)
        msg = "Réconciliation enregistrée et en attente d'approbation par le boss." if not has_discrepancy else "Écart détecté - en attente d'examen par le boss."
        messagebox.showinfo("Réconciliation", msg)
        # Optionally generate a simple PDF report
        try:
            fname = f"reconciliation_{data['month']}.pdf"
            width, height = A4
            pdf = canvas.Canvas(fname, pagesize=A4)
            header_text = f"Réconciliation - {data['month']}" + (" (ALERTÉ: Écart détecté)" if has_discrepancy else " (En attente d'approbation)")
            PDFExporter._draw_header(pdf, width, height, "CITÉ TELICO", header_text)
            pdf.setFont("Helvetica", 11)
            y = height - 140
            pdf.drawString(40, y, f"Total encaissements : {data['total_paiements']:,.0f} GNF")
            y -= 18
            pdf.drawString(40, y, f"Total dépenses     : {data['total_depenses']:,.0f} GNF")
            y -= 18
            pdf.drawString(40, y, f"Solde attendu       : {data['solde']:,.0f} GNF")
            y -= 28
            pdf.drawString(40, y, f"Montant remis       : {rem:,.0f} GNF")
            y -= 18
            pdf.drawString(40, y, f"Statut              : {status}")
            y -= 28
            note = record.get('note','')
            if note:
                pdf.drawString(40, y, "Note:")
                y -= 14
                for line in textwrap.wrap(note, 90):
                    pdf.drawString(50, y, line)
                    y -= 14
            PDFExporter._draw_footer(pdf, width)
            pdf.save()
            open_pdf(fname)
        except Exception:
            pass
        self.destroy()

    def _report_discrepancy(self, data):
        # Mark as discrepancy even if remitted blank; requires note
        try:
            rem = float(self.e_remitted.get()) if self.e_remitted.get().strip() else None
        except Exception:
            rem = None
        note = self.txt_note.get("1.0", "end").strip()
        if not note:
            messagebox.showwarning("Note requise", "Veuillez préciser la raison de l'écart.")
            return
        record = {
            "month": data['month'],
            "total_paiements": data['total_paiements'],
            "total_depenses": data['total_depenses'],
            "solde": data['solde'],
            "actual_remitted": rem,
            "status": "discrepancy_pending",
            "note": note,
            "created_by": "gerant",
            "created_at": datetime.now().isoformat()
        }
        insert_reconciliation(record)
        messagebox.showinfo("Signalement", "Écart enregistré. Demandez la validation du boss.")
        self.destroy()

    def _load_data(self):
        with get_conn() as conn:
            r = conn.execute("SELECT nom, prenom, sexe, telephone, profession, date_entree FROM client WHERE id_client=?", (self.client_id,)).fetchone()
        if r:
            self.entries["nom"].insert(0, r[0]); self.entries["prenom"].insert(0, r[1])
            self.cb_sexe.set(r[2]); self.entries["tel"].insert(0, r[3] or ""); self.entries["prof"].insert(0, r[4] or "")
            self.e_date.delete(0, tk.END); self.e_date.insert(0, r[5])

    def _save(self):
        nom = self.entries["nom"].get().strip()
        prenom = self.entries["prenom"].get().strip()
        sexe = self.cb_sexe.get()
        date = self.e_date.get().strip()
        if not nom or not prenom or not date:
            messagebox.showerror("Erreur", "Champs obligatoires manquants.", parent=self); return
        with get_conn() as conn:
            if self.client_id:
                conn.execute("UPDATE client SET nom=?, prenom=?, sexe=?, telephone=?, profession=?, date_entree=? WHERE id_client=?",
                             (nom, prenom, sexe, self.entries["tel"].get(), self.entries["prof"].get(), date, self.client_id))
            else:
                conn.execute("INSERT INTO client (nom, prenom, sexe, telephone, profession, date_entree, statut) VALUES (?, ?, ?, ?, ?, ?, 'Actif')",
                             (nom, prenom, sexe, self.entries["tel"].get(), self.entries["prof"].get(), date))
            conn.commit()
        self.page._refresh(); self.destroy()

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 3 : CHAMBRES
# ───────────────────────────────────────────────────────────────────────────
class PageChambres(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._sel_id = None
        self._build()
        self._refresh()

    def _build(self):
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=25, pady=(20, 10))
        make_label(bar, "Parc des Chambres", 16, bold=True).pack(side="left")
        make_btn(bar, "📥 Liste PDF", self._pdf_export, color=C["accent2"]).pack(side="right", padx=4)
        make_btn(bar, "🗑️ Supprimer", self._delete, color=C["danger"]).pack(side="right", padx=4)
        make_btn(bar, "✏️ Modifier", self._open_edit, color=C["warning"]).pack(side="right", padx=4)
        make_btn(bar, "➕ Ajouter Chambre", self._open_add, color=C["success"]).pack(side="right", padx=4)

        cols = ("ID", "Numéro", "Type", "Tarif Mensuel (GNF)", "Statut")
        _, self.tree = styled_table(self, cols, height=15)
        _.pack(fill="both", expand=True, padx=25, pady=10)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

    def _on_select(self, e):
        sel = self.tree.selection()
        if sel: self._sel_id = self.tree.item(sel[0])["values"][0]

    def _refresh(self):
        for c in self.tree.get_children(): self.tree.delete(c)
        with get_conn() as conn:
            for row in conn.execute("SELECT id_chambre, numero, type_chambre, prix, statut FROM chambre").fetchall():
                self.tree.insert("", "end", values=row)

    def _open_add(self): ChambreForm(self, None)
    def _open_edit(self):
        if self._sel_id: ChambreForm(self, self._sel_id)
        else: messagebox.showwarning("Sélection", "Sélectionnez une chambre.")

    def _delete(self):
        if not self._sel_id: return
        if messagebox.askyesno("Attention", "Supprimer cette chambre ?"):
            with get_conn() as conn:
                conn.execute("DELETE FROM chambre WHERE id_chambre=?", (self._sel_id,))
                conn.commit()
            self._refresh()

    def _pdf_export(self):
        with get_conn() as conn:
            rows = conn.execute("SELECT numero, type_chambre, prix, statut FROM chambre").fetchall()
        total_chambres = len(rows)
        totals = [("Nombre total de chambres", f"{total_chambres}")]
        PDFExporter.generate_list("liste_chambres.pdf", "INVENTAIRE DES CHAMBRES", ["Numéro", "Type", "Prix (GNF)", "Statut"], rows, totals=totals, center=True)

class ChambreForm(tk.Toplevel):
    def __init__(self, page, chambre_id):
        super().__init__(page)
        self.page = page
        self.chambre_id = chambre_id
        self.title("Fiche Chambre")
        self.geometry("400x420")
        self.configure(bg=C["bg"])
        self.grab_set()
        self._build()

    def _build(self):
        tk.Label(self, text="🚪 Configuration Chambre", bg=C["bg"], fg=C["accent"], font=("Segoe UI", 14, "bold")).pack(pady=15)
        tk.Label(self, text="Numéro de Chambre *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, self.e_num = make_entry(self, width=30)
        _.pack(padx=40, pady=4)
        
        tk.Label(self, text="Type de Chambre *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        self.cb_type = make_combo(self, ["Standard", "Premium", "Studio", "Appartement", "Chambre Salon", "Chambre Douche", "Chambre Simple"], width=27)
        self.cb_type.pack(padx=40, pady=4)
        
        tk.Label(self, text="Tarif Mensuel (GNF) *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, self.e_prix = make_entry(self, width=30)
        _.pack(padx=40, pady=4)

        tk.Label(self, text="Statut", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        self.cb_statut = make_combo(self, ["Libre", "Occupée"], width=27)
        self.cb_statut.pack(padx=40, pady=4)
        
        make_btn(self, "💾 Enregistrer", self._save, color=C["success"]).pack(pady=20)
        if self.chambre_id: self._load_data()

    def _load_data(self):
        with get_conn() as conn:
            r = conn.execute("SELECT numero, type_chambre, prix, statut FROM chambre WHERE id_chambre=?", (self.chambre_id,)).fetchone()
        if r:
            self.e_num.insert(0, r[0]); self.cb_type.set(r[1]); self.e_prix.insert(0, str(r[2])); self.cb_statut.set(r[3])

    def _save(self):
        num, prix = self.e_num.get().strip(), self.e_prix.get().strip()
        if not num or not prix: return
        with get_conn() as conn:
            if self.chambre_id:
                conn.execute("UPDATE chambre SET numero=?, type_chambre=?, prix=?, statut=? WHERE id_chambre=?", (num, self.cb_type.get(), float(prix), self.cb_statut.get(), self.chambre_id))
            else:
                conn.execute("INSERT INTO chambre (numero, type_chambre, prix, statut) VALUES (?, ?, ?, ?)", (num, self.cb_type.get(), float(prix), self.cb_statut.get()))
            conn.commit()
        self.page._refresh(); self.destroy()

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 4 : CONTRATS 
# ───────────────────────────────────────────────────────────────────────────
class PageContrats(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._sel_id = None
        self._build()
        self._refresh()

    def _build(self):
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=25, pady=(20, 10))
        make_label(bar, "Registre Général des Engagements (Contrats)", 16, bold=True).pack(side="left")
        make_btn(bar, "📄 Imprimer Contrat Sélectionné (PDF)", self._print_single_contrat, color=C["accent2"]).pack(side="right", padx=4)
        make_btn(bar, "➕ Émettre Contrat Multi-Chambres", self._open_add, color=C["success"]).pack(side="right", padx=4)

        cols = ("ID Contrat", "Nom Locataire", "Chambres Groupées", "Date Début", "Date Fin", "Loyer Global Total (GNF)")
        _, self.tree = styled_table(self, cols, height=15)
        _.pack(fill="both", expand=True, padx=25, pady=10)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

    def _on_select(self, e):
        sel = self.tree.selection()
        if sel: self._sel_id = self.tree.item(sel[0])["values"][0]

    def _refresh(self):
        for c in self.tree.get_children(): self.tree.delete(c)
        with get_conn() as conn:
            query = """
                SELECT ct.id_contrat, cl.nom || ' ' || cl.prenom, 
                       (SELECT group_concat(ch.numero, ', ') FROM contrat_chambre cc JOIN chambre ch ON cc.id_chambre = ch.id_chambre WHERE cc.id_contrat = ct.id_contrat),
                       ct.date_debut, ct.date_fin, ct.montant
                FROM contrat ct
                JOIN client cl ON ct.id_client = cl.id_client
            """
            for row in conn.execute(query).fetchall():
                self.tree.insert("", "end", values=row)

    def _open_add(self):
        win = tk.Toplevel(self)
        win.title("Émission d'Engagement")
        win.geometry("500x580")
        win.configure(bg=C["bg"])
        win.grab_set()
        
        tk.Label(win, text="📋 Rédaction du Contrat Groupé", bg=C["bg"], fg=C["accent"], font=("Segoe UI", 14, "bold")).pack(pady=15)
        
        with get_conn() as conn:
            clients = conn.execute("SELECT id_client, nom || ' ' || prenom FROM client WHERE statut='Actif'").fetchall()
            chambres = conn.execute("SELECT id_chambre, numero, prix FROM chambre WHERE statut='Libre'").fetchall()
            
        tk.Label(win, text="Sélectionner le Client *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        cb_cl = make_combo(win, [f"{id_c} - {nm}" for id_c, nm in clients], width=38)
        cb_cl.pack(padx=40, pady=(2, 8), fill="x")
        
        tk.Label(win, text="Chambres Disponibles * (Maintenir Ctrl pour en choisir plusieurs)", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        lb_frame = tk.Frame(win, bg=C["input_bg"], highlightthickness=1, highlightbackground=C["border"])
        lb_frame.pack(padx=40, pady=4, fill="x")
        
        listbox = tk.Listbox(lb_frame, selectmode="multiple", bg=C["input_bg"], fg=C["text"], 
                             font=("Segoe UI", 10), height=6, relief="flat", highlightthickness=0)
        listbox.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        
        sb = tk.Scrollbar(lb_frame, orient="vertical", command=listbox.yview)
        sb.pack(side="right", fill="y")
        listbox.config(yscrollcommand=sb.set)
        
        for id_h, num, pr in chambres:
            listbox.insert(tk.END, f"{id_h} - N°{num} ({pr:,.0f} GNF)")

        tk.Label(win, text="Date Début (AAAA-MM-JJ) *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, e_deb = make_entry(win, width=41)
        _.pack(padx=40, pady=4)
        e_deb.insert(0, datetime.now().strftime("%Y-%m-%d"))
        
        tk.Label(win, text="Date Fin (Optionnel)", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, e_fin = make_entry(win, width=41)
        _.pack(padx=40, pady=4)
        
        tk.Label(win, text="Loyer Cumulé Total Estimé (GNF) *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, e_mt = make_entry(win, width=41)
        _.pack(padx=40, pady=4)
        
        def on_lb_select(event):
            total = 0.0
            for idx in listbox.curselection():
                txt = listbox.get(idx)
                try:
                    p_str = txt.split('(')[1].split(' GNF')[0].replace(',', '')
                    total += float(p_str)
                except: pass
            e_mt.delete(0, tk.END)
            e_mt.insert(0, str(total))
            
        listbox.bind("<<ListboxSelect>>", on_lb_select)
        
        def save():
            cl_s, d_b, mt = cb_cl.get(), e_deb.get().strip(), e_mt.get().strip()
            sel_indices = listbox.curselection()
            if not cl_s or not d_b or not mt or not sel_indices:
                messagebox.showerror("Erreur", "Veuillez remplir tous les champs et choisir au moins une chambre.", parent=win)
                return
            
            id_client = int(cl_s.split(" - ")[0])
            
            with get_conn() as conn:
                cursor = conn.cursor()
                cursor.execute("INSERT INTO contrat (id_client, date_debut, date_fin, montant) VALUES (?, ?, ?, ?)",
                             (id_client, d_b, e_fin.get().strip() or None, float(mt)))
                id_contrat = cursor.lastrowid
                
                for idx in sel_indices:
                    txt = listbox.get(idx)
                    id_chambre = int(txt.split(" - ")[0])
                    conn.execute("INSERT INTO contrat_chambre (id_contrat, id_chambre) VALUES (?, ?)", (id_contrat, id_chambre))
                    conn.execute("UPDATE chambre SET statut='Occupée' WHERE id_chambre=?", (id_chambre,))
                conn.commit()
                
            self._refresh()
            win.destroy()
            
        make_btn(win, "✍️ Signer et Valider l'Engagement", save, color=C["success"]).pack(pady=15)

    def _print_single_contrat(self):
        if not self._sel_id: return
        with get_conn() as conn:
            row = conn.execute("""
                SELECT ct.id_contrat, cl.nom || ' ' || cl.prenom,
                       (SELECT group_concat(ch.numero, ', ') FROM contrat_chambre cc JOIN chambre ch ON cc.id_chambre = ch.id_chambre WHERE cc.id_contrat = ct.id_contrat),
                       ct.date_debut, COALESCE(ct.date_fin,'Indéterminée'), ct.montant
                FROM contrat ct JOIN client cl ON ct.id_client=cl.id_client WHERE ct.id_contrat=?
            """, (self._sel_id,)).fetchone()
            
        if row:
            filepath = PDFExporter.get_save_path(f"contrat_bail_{row[0]}.pdf")
            if not filepath:
                return
            try:
                pdf = canvas.Canvas(filepath, pagesize=A4)
                width, height = A4

                PDFExporter._draw_header(pdf, width, height, "CITÉ TELICO", "Contrat de Bail — Multi-Chambres", [f"Réf : TELICO-CT-{row[0]}", f"Date : {datetime.now().strftime('%Y-%m-%d')}"])

                margin = 40
                y = height - 120

                # Client box
                box_h = 70
                pdf.setFillColor(colors.HexColor("#F8FAFC"))
                pdf.roundRect(margin, y - box_h, width - 2 * margin, box_h, 6, fill=True, stroke=False)
                pdf.setFillColor(colors.HexColor("#1E293B"))
                pdf.setFont("Helvetica-Bold", 11)
                pdf.drawString(margin + 10, y - 22, f"Preneur : {row[1]}")
                pdf.setFont("Helvetica", 10)
                pdf.drawString(margin + 10, y - 40, f"Chambres louées : {row[2]}")
                pdf.drawRightString(width - margin - 10, y - 22, f"Loyer mensuel : {row[5]:,.0f} GNF")
                y -= (box_h + 10)

                # Contract period box
                pdf.setFont("Helvetica-Bold", 11)
                pdf.setFillColor(colors.HexColor("#6366F1"))
                pdf.drawString(margin, y, "Durée du Contrat")
                y -= 14
                pdf.setStrokeColor(colors.HexColor("#E6EEF8"))
                pdf.line(margin, y, width - margin, y)
                y -= 12
                pdf.setFillColor(colors.HexColor("#1E293B"))
                pdf.setFont("Helvetica", 10)
                pdf.drawString(margin, y, f"Date de début : {row[3]}")
                pdf.drawRightString(width - margin, y, f"Date de fin : {row[4]}")
                y -= 30

                # Clauses (wrapped)
                pdf.setFont("Helvetica-Bold", 11)
                pdf.setFillColor(colors.HexColor("#6366F1"))
                pdf.drawString(margin, y, "Clauses Principales")
                y -= 16
                pdf.setFont("Helvetica", 10)
                clauses = [
                    f"Le preneur s'engage à respecter le règlement intérieur de la Cité TELICO.",
                    f"Le loyer mensuel global est de {row[5]:,.0f} GNF payable selon les modalités convenues.",
                    "Les charges locatives, réparations et autres frais sont à la charge du preneur lorsque spécifié.",
                    "Résiliation : respecter le préavis prévu par la réglementation locale ou le contrat."
                ]
                for cl in clauses:
                    wrapped = textwrap.wrap(cl, width=100)
                    for ln in wrapped:
                        pdf.drawString(margin + 6, y, ln)
                        y -= 14
                    y -= 6

                # Signature area
                y -= 10
                pdf.setStrokeColor(colors.HexColor("#CBD5E1"))
                pdf.line(margin, y, margin + 200, y)
                pdf.line(width - margin - 200, y, width - margin, y)
                pdf.setFont("Helvetica", 10)
                pdf.drawString(margin, y - 14, "Signature du Preneur")
                pdf.drawString(width - margin - 200, y - 14, "Signature du Bailleur")

                # Footer
                PDFExporter._draw_footer(pdf, width, page_num=1)

                pdf.save()
                messagebox.showinfo("Contrat Exporté", "Fichier généré avec succès.")
                open_pdf(filepath)
            except Exception as e:
                logging.exception(e)
                messagebox.showerror("Erreur", f"Échec d'impression du contrat : {str(e)}")

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 5 : PAIEMENTS (CORRIGÉE SANS id_chambre)
# ───────────────────────────────────────────────────────────────────────────
class PagePaiements(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._sel_id = None
        self._build()
        self._refresh()

    def _build(self):
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=25, pady=(20, 10))
        make_label(bar, "Registre Global des Flux Financiers", 16, bold=True).pack(side="left")
        make_btn(bar, "📥 Exporter Flux (PDF)", self._pdf_export, color=C["accent2"]).pack(side="right", padx=4)
        make_btn(bar, "➕ Nouvel Encaissement", self._open_add, color=C["success"]).pack(side="right", padx=4)
        make_btn(bar, "✏️ Modifier Paiement", self._open_edit, color=C["warning"]).pack(side="right", padx=4)
        make_btn(bar, "🗑️ Supprimer Paiement", self._delete, color=C["danger"]).pack(side="right", padx=4)

        cols = ("ID Flux", "Locataire", "Date Perception", "Période (Mois)", "Volume Perçu (GNF)", "Numéro Reçu")
        _, self.tree = styled_table(self, cols, height=15)
        _.pack(fill="both", expand=True, padx=25, pady=10)
        self.tree.bind("<<TreeviewSelect>>", self._on_select)

    def _refresh(self):
        for c in self.tree.get_children(): self.tree.delete(c)
        with get_conn() as conn:
            query = """SELECT p.id_paiement, cl.nom || ' ' || cl.prenom, p.date_paiement, p.mois_paye, p.montant, p.numero_recu 
                       FROM paiement p JOIN client cl ON p.id_client = cl.id_client"""
            for row in conn.execute(query).fetchall(): self.tree.insert("", "end", values=row)

    def _on_select(self, e):
        sel = self.tree.selection()
        if sel: self._sel_id = self.tree.item(sel[0])["values"][0]

    def _open_add(self): PaymentForm(self, None)

    def _open_edit(self):
        if not self._sel_id:
            messagebox.showwarning("Sélection", "Sélectionnez un paiement à modifier.")
            return
        PaymentForm(self, self._sel_id)

    def _delete(self):
        if not self._sel_id: return
        if messagebox.askyesno("Confirmation", "Supprimer ce paiement ?"):
            with get_conn() as conn:
                conn.execute("DELETE FROM paiement WHERE id_paiement=?", (self._sel_id,))
                conn.commit()
            self._refresh()

    def _pdf_export(self):
        with get_conn() as conn:
            rows = conn.execute("SELECT cl.nom || ' ' || cl.prenom, p.date_paiement, p.mois_paye, p.montant, p.numero_recu FROM paiement p JOIN client cl ON p.id_client=cl.id_client").fetchall()
        total_amount = sum((r[3] or 0) for r in rows)
        totals = [
            ("Montant total perçu (GNF)", f"{total_amount:,.0f}"),
            ("Nombre de paiements", f"{len(rows)}")
        ]
        PDFExporter.generate_list("journal_paiements.pdf", "JOURNAL DES ENCAISSEMENTS", ["Locataire", "Date", "Mois", "Volume (GNF)", "Code Reçu"], rows, totals=totals, center=True)

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 6 : DÉPENSES
# ───────────────────────────────────────────────────────────────────────────
class PageDepenses(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._build()
        self._refresh()

    def _build(self):
        bar = tk.Frame(self, bg=C["bg"])
        bar.pack(fill="x", padx=25, pady=(20, 10))
        make_label(bar, "Registre des Dépenses d'Exploitation", 16, bold=True).pack(side="left")
        make_btn(bar, "📥 Livre des Charges PDF", self._pdf_export, color=C["accent2"]).pack(side="right", padx=4)
        make_btn(bar, "➕ Engager Charge", self._open_add, color=C["success"]).pack(side="right", padx=4)

        cols = ("ID Émission", "Libellé de la Charge", "Montant Décaissé (GNF)", "Date Enregistrement")
        _, self.tree = styled_table(self, cols, height=15)
        _.pack(fill="both", expand=True, padx=25, pady=10)

    def _refresh(self):
        for c in self.tree.get_children():
            self.tree.delete(c)
        with get_conn() as conn:
            for row in conn.execute("SELECT id_depense, libelle, montant, date_depense FROM depense").fetchall():
                self.tree.insert("", "end", values=row)

    def _open_add(self):
        win = tk.Toplevel(self)
        win.title("Déclaration de Charge")
        win.geometry("400x320")
        win.configure(bg=C["bg"])
        win.grab_set()
        
        tk.Label(win, text="💸 Sortie de Caisse", bg=C["bg"], fg=C["accent"], font=("Segoe UI", 14, "bold")).pack(pady=15)
        tk.Label(win, text="Désignation de la Dépense *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, e_lib = make_entry(win, width=30)
        _.pack(padx=40, pady=4)
        tk.Label(win, text="Somme Décaissée (GNF) *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, e_mt = make_entry(win, width=30)
        _.pack(padx=40, pady=4)
        
        def save():
            lb, mt = e_lib.get().strip(), e_mt.get().strip()
            if not lb or not mt: return
            with get_conn() as conn:
                conn.execute("INSERT INTO depense (libelle, montant, date_depense) VALUES (?, ?, ?)", (lb, float(mt), datetime.now().strftime("%Y-%m-%d")))
                conn.commit()
            self._refresh(); win.destroy()
        make_btn(win, "Enregistrer", save, color=C["danger"]).pack(pady=15)

    def _pdf_export(self):
        with get_conn() as conn:
            rows = conn.execute("SELECT libelle, montant, date_depense FROM depense").fetchall()
        total_amount = sum((r[1] or 0) for r in rows)
        totals = [
            ("Total dépenses (GNF)", f"{total_amount:,.0f}"),
            ("Nombre d'opérations", f"{len(rows)}")
        ]
        PDFExporter.generate_list("registre_charges.pdf", "REGISTRE DES CHARGES D'EXPLOITATION", ["Libellé", "Montant (GNF)", "Date"], rows, totals=totals, center=True)


class PaymentForm(tk.Toplevel):
    def __init__(self, page, paiement_id=None):
        super().__init__(page)
        self.page = page
        self.paiement_id = paiement_id
        self.title("Perception de Loyer")
        self.geometry("480x420")
        self.configure(bg=C["bg"])
        self.grab_set()
        self._build()
        if self.paiement_id: self._load_data()

    def _build(self):
        tk.Label(self, text="💳 Enregistrement de Paiement", bg=C["bg"], fg=C["accent"], font=("Segoe UI", 14, "bold")).pack(pady=12)
        with get_conn() as conn:
            clients = conn.execute("SELECT id_client, nom || ' ' || prenom FROM client WHERE statut='Actif'").fetchall()

        tk.Label(self, text="Locataire *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        self.cb_cl = make_combo(self, [f"{id_c} - {nm}" for id_c, nm in clients], width=36)
        self.cb_cl.pack(padx=40, pady=4)

        tk.Label(self, text="Mois Payé (Ex: Juillet 2026) *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, self.e_mois = make_entry(self, width=36)
        _.pack(padx=40, pady=4)

        tk.Label(self, text="Montant Reçu (GNF) *", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=40)
        _, self.e_mt = make_entry(self, width=36)
        _.pack(padx=40, pady=4)

        make_btn(self, "Enregistrer Paiement", self._save, color=C["success"]).pack(pady=12)

    def _load_data(self):
        with get_conn() as conn:
            r = conn.execute("SELECT id_client, date_paiement, mois_paye, montant, numero_recu FROM paiement WHERE id_paiement=?", (self.paiement_id,)).fetchone()
            if r:
                client_name = conn.execute('SELECT nom || " " || prenom FROM client WHERE id_client=?', (r[0],)).fetchone()[0]
        if r:
            self.cb_cl.set(f"{r[0]} - {client_name}")
            self.e_mois.insert(0, r[2])
            self.e_mt.insert(0, str(r[3]))

    def _save(self):
        cl_s, ms, mt = self.cb_cl.get(), self.e_mois.get().strip(), self.e_mt.get().strip()
        if not cl_s or not ms or not mt:
            messagebox.showerror("Erreur", "Veuillez remplir tous les champs obligatoires.", parent=self); return
        if not validate_positive_float(mt):
            messagebox.showerror("Erreur", "Montant invalide.", parent=self); return

        id_client = int(cl_s.split(" - ")[0])
        try:
            with get_conn() as conn:
                if self.paiement_id:
                    conn.execute("UPDATE paiement SET id_client=?, date_paiement=?, mois_paye=?, montant=? WHERE id_paiement=?",
                                 (id_client, datetime.now().strftime("%Y-%m-%d"), ms, float(mt), self.paiement_id))
                    conn.commit()
                    pid = self.paiement_id
                else:
                    ref_recu = f"REC-{secrets.token_hex(4).upper()}"
                    cursor = conn.cursor()
                    cursor.execute("INSERT INTO paiement (id_client, date_paiement, mois_paye, montant, numero_recu) VALUES (?, ?, ?, ?, ?)",
                                   (id_client, datetime.now().strftime("%Y-%m-%d"), ms, float(mt), ref_recu))
                    conn.commit()
                    pid = cursor.lastrowid
                    # après insertion, proposer reçu
                    if messagebox.askyesno("Reçu", "Générer et enregistrer le reçu PDF maintenant ?"):
                        filepath = PDFExporter.get_save_path(f"recu_{ref_recu}.pdf")
                        if filepath:
                            # préparer données pour le reçu
                            client_name = conn.execute("SELECT nom || ' ' || prenom FROM client WHERE id_client=?", (id_client,)).fetchone()[0]
                            contrat = get_contrat_actif(id_client, conn)
                            montant_du = contrat[1] if contrat else float(mt)
                            chambres = contrat[4] if contrat else ""
                            deja = get_montant_paye_mois(id_client, ms, conn)
                            deja = float(deja)
                            reste = max(montant_du - (deja + float(mt)), 0)
                            statut = "Complet" if (deja + float(mt)) >= montant_du else "Partiel"
                            data = {
                                'client': client_name,
                                'chambres': chambres,
                                'mois': ms,
                                'date': datetime.now().strftime("%Y-%m-%d"),
                                'numero_recu': ref_recu,
                                'montant_verse': float(mt),
                                'montant_du': montant_du,
                                'deja_paye_avant': deja,
                                'reste': reste,
                                'statut': statut
                            }
                            try:
                                PDFExporter.generate_receipt(filepath, data)
                            except Exception as e:
                                messagebox.showerror("Erreur PDF", f"Impossible de générer le reçu : {str(e)}")

            self.page._refresh(); self.destroy()
            messagebox.showinfo("Succès", "Paiement enregistré.")
        except Exception as e:
            logging.exception(e)
            messagebox.showerror("Erreur Base de données", f"Impossible d'enregistrer le paiement : {str(e)}", parent=self)


class PageSituation(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=C["bg"]) 
        hdr.pack(fill="x", padx=30, pady=(15, 5))
        make_label(hdr, "Situation Mensuelle", 16, bold=True).pack(side="left")
        make_btn(hdr, "📥 Exporter (PDF)", self._export_pdf, color=C["accent2"]).pack(side="right")

        tk.Label(self, text="Mois (Ex: Juillet 2026)", bg=C["bg"], fg=C["text2"]).pack(anchor="w", padx=30)
        _, self.e_mois = make_entry(self, width=30)
        _.pack(padx=30, pady=4)
        self.e_mois.insert(0, datetime.now().strftime("%B %Y"))

        cols = ("ID", "Nom", "Chambres", "Montant dû (GNF)", "Payé (GNF)", "Reste (GNF)", "Statut")
        _, self.tree = styled_table(self, cols, height=15)
        _.pack(fill="both", expand=True, padx=25, pady=10)

        make_btn(self, "Charger", self._load, color=C["accent"]).pack(pady=6)

    def _load(self):
        mois = self.e_mois.get().strip()
        if not mois:
            messagebox.showwarning("Mois", "Indiquez un mois."); return
        # appeler situation_mensuelle
        # la fonction attend un format libre (on l'utilise tel quel)
        rows = situation_mensuelle(mois)
        for c in self.tree.get_children(): self.tree.delete(c)
        for r in rows:
            self.tree.insert("", "end", values=r)

    def _export_pdf(self):
        mois = self.e_mois.get().strip()
        if not mois:
            messagebox.showwarning("Mois", "Indiquez un mois."); return
        rows = situation_mensuelle(mois)
        pretty = [(r[1], r[2], r[3], r[4], r[5], r[6]) for r in rows]
        # Calculer les totaux (Montant dû, Payé, Reste)
        total_due = sum((r[3] or 0) for r in rows)
        total_paid = sum((r[4] or 0) for r in rows)
        total_reste = sum((r[5] or 0) for r in rows)
        totals = [
            ("Total dû (GNF)", f"{total_due:,.0f}"),
            ("Total payé (GNF)", f"{total_paid:,.0f}"),
            ("Total reste (GNF)", f"{total_reste:,.0f}"),
        ]
        PDFExporter.generate_list(f"situation_{mois}.pdf", f"SITUATION MENSUELLE - {mois}", ["Nom", "Chambres", "Montant dû", "Payé", "Reste", "Statut"], pretty, totals=totals, center=True)

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 7 : PARAMÈTRES AVANCÉS
# ───────────────────────────────────────────────────────────────────────────
class PageSettings(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=C["bg"])
        hdr.pack(fill="x", padx=30, pady=(20, 15))
        make_label(hdr, "🛠️ Paramètres Système", 18, bold=True).pack(side="left")
        
        grid = tk.Frame(self, bg=C["bg"])
        grid.pack(fill="both", expand=True, padx=25)
        grid.columnconfigure(0, weight=1); grid.columnconfigure(1, weight=1)
        
        _, f_user = card_frame(grid, "👥 Comptes Opérateurs")
        _.grid(row=0, column=0, padx=10, pady=10, sticky="nsew")
        if self.app.user_role == "admin":
            cols = ("ID", "Nom", "Prénom", "Login", "Rôle")
            _, self.tree_u = styled_table(f_user, cols, height=5)
            _.pack(fill="x", pady=5)
            make_btn(f_user, "➕ Créer Opérateur", self._add_user).pack(anchor="w", pady=5)
            self._refresh_users()
        else:
            make_label(f_user, "Droits Administrateur requis.", color=C["danger"]).pack(pady=20)
            
        _, f_prof = card_frame(grid, "🔒 Sécurité")
        _.grid(row=0, column=1, padx=10, pady=10, sticky="nsew")
        tk.Label(f_prof, text="Nouveau Mot de Passe", bg=C["card"], fg=C["text2"]).pack(anchor="w")
        _, self.e_my_pwd = make_entry(f_prof, show="*", width=30)
        _.pack(pady=4, anchor="w")
        make_btn(f_prof, "Modifier mon Pass", self._update_my_pwd, color=C["warning"]).pack(pady=8, anchor="w")
        
        _, f_db = card_frame(grid, "🗄️ Maintenance Base de Données")
        _.grid(row=1, column=0, columnspan=2, padx=10, pady=10, sticky="nsew")
        tk.Label(f_db, text=f"Fichier Actuel : {get_db_path()}", bg=C["card"], fg=C["text"], font=("Segoe UI", 11, "bold")).pack(anchor="w", pady=5)
        _, self.e_db = make_entry(f_db, width=40)
        _.pack(pady=4, anchor="w")
        self.e_db.insert(0, get_db_path())
        
        btn_box = tk.Frame(f_db, bg=C["card"])
        btn_box.pack(fill="x", pady=10)
        make_btn(btn_box, "🔄 Changer de fichier DB", self._change_db).pack(side="left", padx=5)
        make_btn(btn_box, "💾 Sauvegarder la Base", self._backup_db, color=C["success"]).pack(side="left", padx=5)
        
        if self.app.user_role == "admin":
            make_btn(btn_box, "💥 Vider les données", self._purge_db, color=C["danger"]).pack(side="right", padx=5)

    def _refresh_users(self):
        for c in self.tree_u.get_children(): self.tree_u.delete(c)
        with get_conn() as conn:
            for row in conn.execute("SELECT id_user, nom, prenom, login, role FROM users").fetchall(): self.tree_u.insert("", "end", values=row)

    def _add_user(self):
        win = tk.Toplevel(self); win.geometry("400x420"); win.configure(bg=C["bg"]); win.grab_set()
        tk.Label(win, text="👥 Créer un Utilisateur", bg=C["bg"], fg=C["accent"], font=("Segoe UI", 13, "bold")).pack(pady=15)
        
        _, e_n = make_entry(win, width=30); _.pack(padx=40, pady=4)
        _, e_p = make_entry(win, width=30); _.pack(padx=40, pady=4)
        _, e_l = make_entry(win, width=30); _.pack(padx=40, pady=4)
        _, e_pwd = make_entry(win, show="*", width=30); _.pack(padx=40, pady=4)
        cb_r = make_combo(win, ["gerant", "admin"], width=27); cb_r.pack(padx=40, pady=4); cb_r.set("gerant")
        
        def save():
            with get_conn() as conn:
                conn.execute("INSERT INTO users (nom, prenom, login, mot_de_passe, role) VALUES (?, ?, ?, ?, ?)",
                             (e_n.get().upper(), e_p.get(), e_l.get(), hash_password(e_pwd.get()), cb_r.get()))
                conn.commit()
            self._refresh_users(); win.destroy()
        make_btn(win, "Enregistrer Opérateur", save, color=C["success"]).pack(pady=15)

    def _update_my_pwd(self):
        new_pwd = self.e_my_pwd.get().strip()
        if not new_pwd:
            messagebox.showwarning("Sécurité", "Entrez un nouveau mot de passe."); return
        with get_conn() as conn:
            conn.execute("UPDATE users SET mot_de_passe=? WHERE id_user=?",
                         (hash_password(new_pwd), self.app.user_id))
            conn.commit()
        self.e_my_pwd.delete(0, tk.END)
        messagebox.showinfo("Sécurité", "Mot de passe modifié avec succès.")

    def _change_db(self):
        nn = self.e_db.get().strip()
        if not nn: return
        set_db_path(nn)
        messagebox.showinfo("Configuration", "Base réorientée. Veuillez redémarrer l'application.")
        self.app.destroy()

    def _backup_db(self):
        db_file = get_db_path()
        if not os.path.exists(db_file):
            messagebox.showerror("Sauvegarde", "Le fichier de base de données actuel est introuvable.")
            return
        default_name = f"backup_telico_{datetime.now().strftime('%Y-%m-%d')}.db"
        dest_file = filedialog.asksaveasfilename(
            defaultextension=".db",
            filetypes=[("Fichiers Base de données SQLite", "*.db")],
            initialfile=default_name,
            title="Enregistrer la sauvegarde de la base sous..."
        )
        if not dest_file:
            return
        try:
            import shutil
            shutil.copyfile(db_file, dest_file)
            messagebox.showinfo("Sauvegarde", "Base de données sauvegardée avec succès !")
        except Exception as e:
            messagebox.showerror("Sauvegarde", f"Erreur lors de la sauvegarde : {str(e)}")

    def _purge_db(self):
        if messagebox.askyesno("⚠️ DANGER", "Vider TOUTES les données ? Cette action est irréversible."):
            with get_conn() as conn:
                conn.execute("DELETE FROM paiement")
                conn.execute("DELETE FROM contrat_chambre")
                conn.execute("DELETE FROM contrat")
                conn.execute("DELETE FROM client")
                conn.execute("DELETE FROM chambre")
                conn.execute("DELETE FROM depense")
                conn.execute("DELETE FROM users WHERE id_user != ?", (self.app.user_id,))
                conn.commit()
            self.app.show_page("dashboard")

# ───────────────────────────────────────────────────────────────────────────
#  PAGE 8 : HISTORIQUE DES RÉCONCILIATIONS
# ───────────────────────────────────────────────────────────────────────────
class PageReconciliation(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=C["bg"])
        self.app = app
        self._build()
        self._refresh()

    def _build(self):
        hdr = tk.Frame(self, bg=C["bg"])
        hdr.pack(fill="x", padx=30, pady=(15, 10))
        make_label(hdr, "📆 Historique des Réconciliations", 16, bold=True).pack(side="left")
        if self.app.user_role == "admin":
            make_btn(hdr, "🔄 Actualiser", self._refresh, color=C["accent"]).pack(side="right", padx=6)

        cols = ("Mois", "Encaissements", "Dépenses", "Solde Attendu", "Remis", "Écart", "Statut", "Note")
        _, self.tree = styled_table(self, cols, height=12)
        _.pack(fill="both", expand=True, padx=25, pady=10)
        # Configure visual tags for reconciliation statuses to avoid invalid
        # tag config usage which previously caused display issues.
        try:
            self.tree.tag_configure("pending", background=C["card"], foreground=C["text"]) 
            self.tree.tag_configure("approved", background="#E8FFF0", foreground=C["sidebar"]) 
            self.tree.tag_configure("rejected", background="#FFEDEE", foreground=C["sidebar"]) 
            self.tree.tag_configure("discrepancy", background="#FFF7E6", foreground=C["sidebar"]) 
        except Exception:
            # Silently ignore styling errors on some platforms; tags are non-critical.
            pass
        if self.app.user_role == "admin":
            actions = tk.Frame(self, bg=C["bg"])
            actions.pack(fill="x", padx=25, pady=(0, 15))
            make_btn(actions, "✅ Approuver", self._approve, color=C["success"]).pack(side="left", padx=4)
            make_btn(actions, "❌ Rejeter", self._reject, color=C["danger"]).pack(side="left", padx=4)
            make_btn(actions, "📄 États", self._view_details, color=C["accent2"]).pack(side="left", padx=4)

    def _refresh(self):
        for c in self.tree.get_children():
            self.tree.delete(c)
        with get_conn() as conn:
            query = "SELECT id_reco, month, total_paiements, total_depenses, solde, actual_remitted, status, note FROM reconciliation ORDER BY month DESC"
            for row_id, month, pay, dep, solde, remit, status, note in conn.execute(query).fetchall():
                ecart = (remit - solde) if remit else 0
                if "pending" in status:
                    status_display = "🟡 En attente"
                    status_tag = "pending"
                elif status in ("closed", "approved"):
                    status_display = "✅ Approuvé"
                    status_tag = "approved"
                elif status == "rejected":
                    status_display = "❌ Rejeté"
                    status_tag = "rejected"
                else:
                    status_display = "⚠️ Divergence"
                    status_tag = "discrepancy"

                values = (month, f"{pay:,.0f}", f"{dep:,.0f}", f"{solde:,.0f}", f"{remit:,.0f}" if remit else "-", f"{ecart:,.0f}", status_display, note or "")
                tag = f"reco_{row_id}"
                # Insert the row with both an id tag and a status tag (for styling)
                self.tree.insert("", "end", values=values, tags=(tag, status_tag))

    def _get_selected_reco(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showwarning("Sélection", "Veuillez sélectionner une réconciliation.")
            return None
        item = self.tree.item(sel[0])
        if not item["tags"]:
            return None
        tag = item["tags"][0]
        # Extract id_reco from tag "reco_ID"
        try:
            id_reco = int(tag.split("_")[1])
            return id_reco
        except:
            return None

    def _approve(self):
        id_reco = self._get_selected_reco()
        if not id_reco:
            return
        with get_conn() as conn:
            rec = conn.execute("SELECT status, month FROM reconciliation WHERE id_reco=?", (id_reco,)).fetchone()
            if not rec or "pending" not in rec[0]:
                messagebox.showwarning("Opération", "Seules les réconciliations en attente peuvent être approuvées.")
                return
            new_status = "closed" if rec[0] == "approved_pending" else "discrepancy_approved"
            conn.execute("UPDATE reconciliation SET status=? WHERE id_reco=?", (new_status, id_reco))
            conn.commit()
        messagebox.showinfo("Approbation", f"Réconciliation du {rec[1]} approuvée.")
        self._refresh()

    def _reject(self):
        id_reco = self._get_selected_reco()
        if not id_reco:
            return
        with get_conn() as conn:
            rec = conn.execute("SELECT status, month FROM reconciliation WHERE id_reco=?", (id_reco,)).fetchone()
            if not rec or "pending" not in rec[0]:
                messagebox.showwarning("Opération", "Seules les réconciliations en attente peuvent être rejetées.")
                return
            conn.execute("UPDATE reconciliation SET status='rejected' WHERE id_reco=?", (id_reco,))
            conn.commit()
        messagebox.showinfo("Rejet", f"Réconciliation du {rec[1]} rejetée. Le gérant devra recommencer.")
        self._refresh()

    def _view_details(self):
        id_reco = self._get_selected_reco()
        if not id_reco:
            return
        with get_conn() as conn:
            rec = conn.execute("SELECT month, total_paiements, total_depenses, solde, actual_remitted, status, note FROM reconciliation WHERE id_reco=?", (id_reco,)).fetchone()
        if not rec:
            messagebox.showerror("Erreur", "Enregistrement non trouvé.")
            return
        month, pay, dep, solde, remit, status, note = rec
        msg = f"Réconciliation : {month}\n\nEncaissements : {pay:,.0f} GNF\nDépenses : {dep:,.0f} GNF\nSolde théorique : {solde:,.0f} GNF\n"
        if remit:
            msg += f"Montant remis : {remit:,.0f} GNF\nÉcart : {(remit - solde):,.0f} GNF\n"
        msg += f"\nStatut : {status}\n"
        if note:
            msg += f"Note : {note}"
        # Show details and offer export to PDF
        if messagebox.askyesno("Détails de la Réconciliation", msg + "\n\nVoulez-vous exporter ce rapport en PDF ?"):
            try:
                # fetch extended fields for PDF (created_by/approved data)
                with get_conn() as conn:
                    full = conn.execute("SELECT month, total_paiements, total_depenses, solde, actual_remitted, status, note, created_by, created_at, approved_by, approved_at FROM reconciliation WHERE id_reco=?", (id_reco,)).fetchone()
                fname = f"reconciliation_{month}.pdf"
                PDFExporter.generate_reconciliation(fname, full)
            except Exception:
                logging.exception("Export reconciliation failed")

# ───────────────────────────────────────────────────────────────────────────
#  POINT D'ENTRÉE DU PROGRAMME MAÎTRE
# ───────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app_gateway = LoginWindow()
    app_gateway.mainloop()