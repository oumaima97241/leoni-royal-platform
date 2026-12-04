"""
Leoni Wiring Systems Berchid - Plateforme de pilotage de ligne
Production management : affectation, capacité, équilibrage, routines, tableau de bord.

Toutes les données affichées proviennent d'un fichier Excel (modèle téléchargeable dans l'onglet Données).
Ordre de lecture des données :
  1. fichier importé dans la session (onglet Données) ;
  2. fichier « donnees_usine.xlsx » placé à côté de app.py (mode site / serveur interne) ;
  3. données d'exemple du modèle.
Logo : placer « logo.png » à côté de app.py.

Lancer :  python -m streamlit run app.py
"""
import base64
from html import escape
import datetime as dt
import hashlib
import io
import math
from pathlib import Path

import altair as alt
import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

st.set_page_config(page_title="Leoni Berchid · Pilotage de ligne", page_icon=":material/precision_manufacturing:",
                   layout="wide", initial_sidebar_state="collapsed")

HERE = Path(__file__).parent
DATA_FILE = HERE / "donnees_usine.xlsx"
LOGO_FILE = next((HERE / n for n in ("logo.png", "logo_leoni.png", "leoni.png", "logo.svg") if (HERE / n).exists()), None)

# ------------------------------------------------------------------ palette (bleus Leoni)
NAVY, BLUE, CYAN, SKY = "#101F50", "#294FC5", "#00AFC1", "#EEF3FF"
INK, MUTED, LINE, BG = "#16202E", "#66758A", "#E4EAF2", "#F5F7FA"
OK, WARN, CRIT, BAD = "#07866D", "#D49A32", "#BD7019", "#D83F59"
STATUS_COL = {"Surchargé": BAD, "Bien chargé": OK, "Sous-chargé": "#D49A32"}

# ------------------------------------------------------------------ style
st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
html {{ font-size:15px; }}
html, body, [class*="css"], .stMarkdown, button, input, textarea, select {{ font-family:'Inter','Segoe UI',sans-serif; }}
[data-testid="stAppViewContainer"], [data-testid="stMain"] {{ background:{BG}; }}
header[data-testid="stHeader"] {{ background:{NAVY}; border-bottom:1px solid #12305A; }}
header[data-testid="stHeader"] a, header[data-testid="stHeader"] button {{ border-radius:8px !important; }}
header[data-testid="stHeader"] a *, header[data-testid="stHeader"] button *, header[data-testid="stHeader"] span {{ color:#C9D6E8 !important; }}
header[data-testid="stHeader"] a:hover {{ background:rgba(255,255,255,.08) !important; }}
header[data-testid="stHeader"] a[aria-current="page"] {{ background:{BLUE} !important; }}
header[data-testid="stHeader"] a[aria-current="page"] * {{ color:#fff !important; }}
header[data-testid="stHeader"] svg {{ fill:#C9D6E8; }}
.block-container {{ max-width:1180px !important; padding-top:4.6rem !important; padding-bottom:2.5rem; }}
@keyframes up {{ from {{ opacity:0; transform:translateY(10px); }} to {{ opacity:1; transform:none; }} }}
.anim {{ animation: up .45s cubic-bezier(.2,.8,.2,1) both; }}
/* titres */
.ph {{ display:flex; justify-content:space-between; align-items:flex-end; gap:16px; flex-wrap:wrap; margin-bottom:1.1rem; }}
.ph .k {{ color:{BLUE}; font-size:.72rem; font-weight:700; letter-spacing:.16em; text-transform:uppercase; }}
.ph h1 {{ color:{NAVY}; font-size:1.75rem; font-weight:800; letter-spacing:-.02em; margin:.15rem 0 .2rem; padding:0; }}
.ph p {{ color:{MUTED}; margin:0; font-size:.93rem; max-width:720px; }}
.st-title {{ color:{NAVY}; font-weight:700; font-size:1rem; margin:.2rem 0 .6rem; display:flex; align-items:center; gap:8px; }}
.st-title:before {{ content:""; width:4px; height:16px; border-radius:2px; background:{BLUE}; display:inline-block; }}
/* puces */
.chip {{ display:inline-flex; align-items:center; gap:6px; padding:4px 11px; border-radius:999px; font-size:.75rem; font-weight:600;
        border:1px solid {LINE}; background:#fff; color:{INK}; white-space:nowrap; }}
.chip .dot {{ width:7px; height:7px; border-radius:50%; display:inline-block; }}
/* cartes */
.card {{ background:#fff; border:1px solid {LINE}; border-radius:14px; padding:16px 18px; height:100%;
        box-shadow:0 1px 2px rgba(11,35,65,.04), 0 8px 24px rgba(11,35,65,.05); animation: up .45s cubic-bezier(.2,.8,.2,1) both; }}
.kpi {{ background:#fff; border:1px solid {LINE}; border-radius:14px; padding:14px 16px 12px; height:100%; position:relative; overflow:hidden;
       box-shadow:0 1px 2px rgba(11,35,65,.04), 0 8px 24px rgba(11,35,65,.05); animation: up .45s cubic-bezier(.2,.8,.2,1) both; }}
.kpi:before {{ content:""; position:absolute; left:0; top:0; bottom:0; width:4px; background:var(--c); }}
.kpi .l {{ color:{MUTED}; font-size:.7rem; font-weight:700; letter-spacing:.08em; text-transform:uppercase; }}
.kpi .v {{ color:{NAVY}; font-size:1.75rem; font-weight:800; letter-spacing:-.02em; line-height:1.15; margin-top:4px; }}
.kpi .v small {{ font-size:.95rem; color:{MUTED}; font-weight:600; margin-left:3px; }}
.kpi .s {{ color:{MUTED}; font-size:.76rem; margin-top:3px; }}
.kpi .b {{ position:absolute; right:14px; top:12px; min-width:34px; height:34px; padding:0 8px; border-radius:10px; display:flex;
          align-items:center; justify-content:center; font-weight:800; font-size:.95rem; color:var(--c); background:var(--bg); }}
.kpi .b svg {{ width:18px; height:18px; stroke:var(--c); }}
/* hero */
.hero {{ background:linear-gradient(120deg,{NAVY} 0%,#0E3566 55%,{BLUE} 100%); border-radius:20px; padding:28px 32px; color:#fff;
        position:relative; overflow:hidden; animation: up .5s cubic-bezier(.2,.8,.2,1) both; }}
.hero svg.w {{ position:absolute; right:-20px; bottom:-10px; width:62%; opacity:.35; }}
.hero .t {{ font-size:2rem; font-weight:800; letter-spacing:-.02em; margin:.6rem 0 .3rem; line-height:1.15; }}
.hero .d {{ color:#C9D6E8; max-width:560px; font-size:.95rem; }}
.hero .meta {{ display:flex; gap:28px; flex-wrap:wrap; margin-top:1.2rem; position:relative; }}
.hero .meta div {{ font-size:.72rem; color:#9FB4D1; letter-spacing:.08em; text-transform:uppercase; font-weight:600; }}
.hero .meta b {{ display:block; color:#fff; font-size:.95rem; letter-spacing:0; text-transform:none; margin-top:2px; }}
.wordmark {{ font-weight:800; letter-spacing:.32em; font-size:1.05rem; color:#fff; }}
.wordmark span {{ color:{CYAN}; }}
/* étapes */
.stepper {{ display:flex; gap:0; margin:.2rem 0 1.2rem; }}
.step {{ flex:1; position:relative; padding:0 10px 0 0; }}
.step .bar {{ height:4px; border-radius:2px; background:{LINE}; margin-bottom:10px; }}
.step.done .bar {{ background:{OK}; }} .step.cur .bar {{ background:{BLUE}; }}
.step .n {{ font-size:.7rem; font-weight:700; letter-spacing:.1em; color:{MUTED}; text-transform:uppercase; }}
.step.done .n {{ color:{OK}; }} .step.cur .n {{ color:{BLUE}; }}
.step .t {{ font-weight:700; color:{NAVY}; font-size:.95rem; margin-top:2px; }}
.step .d {{ color:{MUTED}; font-size:.8rem; }}
/* lignes de plan */
.row {{ display:flex; align-items:center; justify-content:space-between; gap:12px; padding:10px 14px; border:1px solid {LINE};
       border-radius:12px; background:#fff; margin-bottom:8px; animation: up .4s cubic-bezier(.2,.8,.2,1) both; }}
.row .p {{ font-weight:800; color:{NAVY}; min-width:44px; }}
.row .dsg {{ color:{MUTED}; font-size:.82rem; }}
.row .who {{ font-weight:700; color:{INK}; }}
.tag {{ display:inline-block; padding:2px 9px; border-radius:999px; font-size:.7rem; font-weight:700; margin-left:6px; }}
.lvl {{ letter-spacing:2px; color:{BLUE}; font-size:.8rem; }}
.alert {{ display:flex; gap:10px; align-items:flex-start; padding:10px 12px; border-radius:12px; margin-bottom:8px; font-size:.86rem;
         border:1px solid; animation: up .4s cubic-bezier(.2,.8,.2,1) both; }}
.alert svg {{ width:18px; height:18px; flex:none; margin-top:1px; }}
.legend {{ display:grid; grid-template-columns:auto 1fr; gap:6px 10px; font-size:.82rem; align-items:center; }}
.legend .sw {{ width:12px; height:12px; border-radius:3px; }}
.formula {{ background:{SKY}; border-radius:10px; padding:10px 12px; font-size:.84rem; color:{NAVY}; }}
/* widgets */
div[data-testid="stVerticalBlockBorderWrapper"] {{ border-radius:14px; background:#fff; border-color:{LINE} !important; }}
div[data-testid="stMetric"] {{ background:#fff; border:1px solid {LINE}; border-radius:14px; padding:10px 14px; }}
.stTabs [role="tablist"] {{ gap:4px; background:#fff; padding:4px; border-radius:12px; border:1px solid {LINE} !important; width:fit-content; max-width:100%; }}
.stTabs [data-testid="stTab"] {{ border-radius:9px; padding:6px 16px; height:auto; }}
.stTabs [data-testid="stTab"] p {{ font-weight:600; color:{MUTED}; }}
.stTabs [data-testid="stTab"][aria-selected="true"] {{ background:{NAVY} !important; }}
.stTabs [data-testid="stTab"][aria-selected="true"] p {{ color:#fff !important; }}
.stTabs .react-aria-SelectionIndicator {{ display:none !important; }}
.stTabs [role="tabpanel"] {{ animation: up .35s cubic-bezier(.2,.8,.2,1) both; padding-top:.6rem; }}
div[data-testid="stExpander"] details {{ border-radius:12px; border-color:{LINE}; background:#fff; }}
button[kind="primary"] {{ background:{BLUE} !important; border-color:{BLUE} !important; }}
button[kind="primary"]:hover {{ background:{NAVY} !important; border-color:{NAVY} !important; }}
a[data-testid="stPageLink-NavLink"] {{ background:#fff; border:1px solid {LINE}; border-radius:10px; transition:all .2s; }}
a[data-testid="stPageLink-NavLink"]:hover {{ background:{NAVY}; border-color:{NAVY}; }}
a[data-testid="stPageLink-NavLink"]:hover * {{ color:#fff !important; }}
* {{ scrollbar-width:thin; scrollbar-color:#B7C6DA transparent; }}
html, [data-testid="stMain"] {{ scroll-behavior:smooth; }}
.foot {{ color:#93A1B5; font-size:.74rem; text-align:center; margin-top:2rem; }}
@media (max-width: 700px) {{ .hero {{ padding:22px; }} .hero .t {{ font-size:1.5rem; }} .hero svg.w {{ display:none; }} .stepper {{ flex-direction:column; gap:10px; }} }}
</style>
""", unsafe_allow_html=True)


@alt.theme.register("leoni", enable=True)
def _alt_theme():
    return alt.theme.ThemeConfig({"config": {
        "font": "Inter", "background": "transparent", "view": {"stroke": None},
        "axis": {"labelColor": MUTED, "titleColor": MUTED, "gridColor": "#EEF2F7", "domainColor": LINE, "tickColor": LINE,
                 "labelFontSize": 11, "titleFontSize": 11, "titleFontWeight": 600},
        "legend": {"labelColor": INK, "titleColor": MUTED, "labelFontSize": 11, "symbolType": "square"}}})


# ------------------------------------------------------------------ icônes
ICONS = {
    "clock": '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
    "target": '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1"/>',
    "gauge": '<path d="M12 14l4-4"/><path d="M3.3 19a10 10 0 1 1 17.4 0"/>',
    "trend": '<path d="m3 17 6-6 4 4 8-8"/><path d="M15 7h6v6"/>',
    "layers": '<path d="M12 2 2 7l10 5 10-5-10-5z"/><path d="m2 17 10 5 10-5"/><path d="m2 12 10 5 10-5"/>',
    "users": '<path d="M16 21v-2a4 4 0 0 0-4-4H6a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M22 21v-2a4 4 0 0 0-3-3.9M16 3.1a4 4 0 0 1 0 7.8"/>',
    "check": '<path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>',
    "alert": '<path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/><path d="M12 9v4M12 17h.01"/>',
    "ok": '<circle cx="12" cy="12" r="9"/><path d="m8 12 3 3 5-6"/>',
    "x": '<circle cx="12" cy="12" r="9"/><path d="m15 9-6 6M9 9l6 6"/>',
    "body": '<circle cx="12" cy="4.5" r="2"/><path d="M12 7v7M8 10l4-2 4 2M9 21l3-7 3 7"/>',
}


def svg(name, color):
    return (f'<svg viewBox="0 0 24 24" fill="none" stroke="{color}" stroke-width="2" stroke-linecap="round" '
            f'stroke-linejoin="round">{ICONS[name]}</svg>')


def html(s):
    st.markdown(s, unsafe_allow_html=True)


def page_header(kicker, title, sub="", right=""):
    html(f'<div class="ph"><div><div class="k">{kicker}</div><h1>{title}</h1>{f"<p>{sub}</p>" if sub else ""}</div>'
         f'<div style="display:flex;gap:8px;flex-wrap:wrap">{right}</div></div>')


def section(title):
    html(f'<div class="st-title">{title}</div>')


def kpi(label, value, sub="", color=BLUE, badge="", icon=None, unit=""):
    bg = color + "1A"
    b = f'<div class="b">{svg(icon, color)}</div>' if icon else (f'<div class="b">{badge}</div>' if badge != "" else "")
    return (f'<div class="kpi" style="--c:{color};--bg:{bg}"><div class="l">{label}</div>'
            f'<div class="v">{value}{f"<small>{unit}</small>" if unit else ""}</div><div class="s">{sub}</div>{b}</div>')


def chip(text, color=MUTED):
    return f'<span class="chip"><span class="dot" style="background:{color}"></span>{text}</span>'


def alert_box(level, text):
    c = {"bad": (BAD, "#FDF0F0", "#F5CACA"), "warn": (CRIT, "#FEF5EC", "#F7D9BD"), "info": (BLUE, SKY, "#C9DDF2"),
         "ok": (OK, "#ECF8F2", "#BFE6D3")}[level]
    ic = {"bad": "x", "warn": "alert", "info": "alert", "ok": "ok"}[level]
    return f'<div class="alert" style="color:{INK};background:{c[1]};border-color:{c[2]}">{svg(ic, c[0])}<div>{text}</div></div>'


def logo_html(height=34):
    if LOGO_FILE is not None:
        mime = "image/svg+xml" if LOGO_FILE.suffix == ".svg" else "image/png"
        b64 = base64.b64encode(LOGO_FILE.read_bytes()).decode()
        return f'<img src="data:{mime};base64,{b64}" style="height:{height}px">'
    return '<div class="wordmark">LEONI<span>.</span></div>'


# ================================================================== MODÈLE EXCEL (source unique des données d'exemple)
EX_PROJET = [
    ("Site", "Leoni Wiring Systems Berchid", "Usine"),
    ("Projet", "Projet HAB-24 Habitacle", "Nom du projet client"),
    ("Client", "Client automobile (exemple)", "Client final"),
    ("Famille_cables", "Faisceau habitacle (cockpit)", "Famille de câbles / faisceaux traitée sur la ligne"),
    ("Reference_cable", "HB-5G0-971-111", "Référence du faisceau produit"),
    ("Ligne", "Ligne d'assemblage A3", "Ligne concernée"),
    ("Version_gamme", "Gamme V2.1", "Version de la gamme des méthodes"),
    ("Mise_a_jour", dt.date(2026, 12, 4), "Date de mise à jour du fichier"),
]
EX_PARAMS = [
    ("Demande_jour", 600, "pièces / jour", "Commande client journalière"),
    ("Nb_shifts", 2, "shifts", "Nombre d'équipes par jour"),
    ("Duree_shift_min", 480, "min", "Durée d'un shift"),
    ("Pause_min", 30, "min", "Pauses par shift"),
    ("Rendement", 1.0, "-", "1 = 100 %"),
    ("Taux_absenteisme_pct", 9, "%", "Absentéisme moyen (absences, congés, formation)"),
    ("Couverture_absences_pct", 95, "%", "Part des jours à couvrir sans manque de polyvalents"),
    ("Seuil_surcharge_pct", 100, "% du takt", "Au-dessus : poste surchargé"),
    ("Seuil_sous_charge_pct", 85, "% du takt", "En dessous : poste sous-chargé"),
    ("Rotation_h", 2, "h", "Rotation conseillée sur les postes à forte contrainte"),
    ("Niveau_min_remplacement", 2, "niveau", "Niveau de polyvalence minimum pour remplacer (2 = autonome)"),
]
EX_POSTES = [
    ("P01", "Préparation du kit", 1, "Non", 1, "Faible"),
    ("P02", "Pose fils zone A", 1, "Non", 2, "Bras levés sur planche"),
    ("P03", "Pose fils zone B", 1, "Non", 2, "Bras levés sur planche"),
    ("P04", "Rubanage (taping)", 1, "Oui", 3, "Force et répétitivité"),
    ("P05", "Contrôle électrique", 1, "Oui", 1, "Faible"),
    ("P06", "Contrôle final et emballage", 1, "Non", 2, "Port de charge"),
]
EX_OPS = [("P01", "Préparer le kit", 45), ("P01", "Étiqueter", 30), ("P02", "Poser fils zone A", 50), ("P02", "Clipser", 32),
          ("P03", "Poser fils zone B", 47), ("P03", "Vérifier position", 20), ("P03", "Épissure", 30), ("P04", "Rubaner", 48),
          ("P04", "Poser gaine", 34), ("P05", "Test électrique", 55), ("P05", "Contrôle visuel", 25), ("P06", "Contrôle final", 40),
          ("P06", "Emballer", 30)]
EX_OPERATEURS = [  # matricule, nom, poste habituel, contrainte max autorisée, restriction
    ("M1021", "M1021", "P01", 3, "Aucune"), ("M1034", "M1034", "P02", 3, "Aucune"), ("M1047", "M1047", "P03", 3, "Aucune"),
    ("M1052", "M1052", "P04", 3, "Aucune"), ("M1068", "M1068", "P05", 3, "Aucune"),
    ("M1075", "M1075", "P06", 2, "Port de charge limité"),
]
EX_POLY = {  # niveaux 0 = non formé, 1 = en formation, 2 = autonome, 3 = expert
    "M1021": [3, 2, 0, 0, 1, 2], "M1034": [0, 3, 2, 0, 0, 0], "M1047": [0, 2, 3, 1, 0, 0], "M1052": [0, 0, 1, 3, 2, 0],
    "M1068": [1, 0, 0, 0, 3, 2], "M1075": [2, 0, 0, 0, 1, 3],
}
EX_ROUTINES = [("Effectif présent conforme au plan", "Chef de ligne", "Début de shift"),
               ("Postes et outillages prêts", "Chef d'équipe", "Début de shift"),
               ("Premier faisceau validé (OK démarrage)", "Qualité", "Début de shift"),
               ("Documents de poste à jour", "Chef d'équipe", "Début de shift"),
               ("Banc de test électrique vérifié", "Qualité", "Début de shift"),
               ("Zone 5S en ordre", "Chef de ligne", "Début de shift")]
EX_SCENARIOS = [("Normal", 0, 0, 0)]


def _ex_presence():
    """20 jours ouvrés d'historique de pointage (absences réalistes), le dernier jour = aujourd'hui."""
    names = [o[1] for o in EX_OPERATEURS]
    absences = {0: ["M1034"], 2: ["M1068"], 3: ["M1047", "M1075"], 5: ["M1021"], 8: ["M1052"],
                10: ["M1034", "M1068"], 12: ["M1075"], 13: ["M1047"], 15: ["M1021"], 16: ["M1068"], 18: ["M1034"], 19: ["M1052"]}
    days, d = [], dt.date(2026, 12, 4)
    while len(days) < 20:
        if d.weekday() < 6:
            days.append(d)
        d -= dt.timedelta(days=1)
    days = days[::-1]
    return [(day, n, "Absent" if n in absences.get(i, []) else "Présent") for i, day in enumerate(days) for n in names]


SHEETS = {
    "Projet": ["Champ", "Valeur"],
    "Parametres": ["Parametre", "Valeur"],
    "Postes": ["Poste", "Designation", "Nb_operateurs", "Critique", "Contrainte_ergo"],
    "Operations": ["Poste", "Operation", "Temps_s"],
    "Operateurs": ["Matricule", "Nom", "Poste_habituel", "Contrainte_max", "Restriction"],
    "Polyvalence": ["Nom"],
    "Presence": ["Date", "Nom", "Statut"],
    "Routines": ["Point_de_controle", "Responsable", "Frequence"],
    "Scenarios": ["Scenario", "Variation_demande_pct", "Absenteisme_pct", "Heures_sup_min"],
}


@st.cache_data(show_spinner=False)
def template_bytes():
    hdr_f, hdr_fill = Font(bold=True, color="FFFFFF", name="Calibri"), PatternFill("solid", fgColor=NAVY[1:])
    inp = PatternFill("solid", fgColor="FFF6D6")
    thin = Side(style="thin", color="D5DEEA")
    bd = Border(left=thin, right=thin, top=thin, bottom=thin)

    def sheet(ws, headers, rows, widths, inputs=()):
        for j, h in enumerate(headers, 1):
            c = ws.cell(1, j, h); c.font = hdr_f; c.fill = hdr_fill; c.border = bd
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for i, r in enumerate(rows, 2):
            for j, v in enumerate(r, 1):
                c = ws.cell(i, j, v); c.border = bd; c.font = Font(name="Calibri")
                if j in inputs: c.fill = inp
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[ws.cell(1, j).column_letter].width = w
        ws.freeze_panes = "A2"; ws.row_dimensions[1].height = 22

    wb = Workbook()
    ws = wb.active; ws.title = "Lisez-moi"
    ws["A1"] = "Données de la ligne - Plateforme de pilotage Leoni Berchid"; ws["A1"].font = Font(size=15, bold=True, color=NAVY[1:])
    ws["A2"] = "Ce classeur contient les données de production. Modifiez-le, puis importez-le (ou remplacez donnees_usine.xlsx sur le serveur) : la plateforme recalcule tout."
    ws["A2"].font = Font(italic=True, color="66758A")
    info = [("Onglet", "Contenu", "Responsable de la mise à jour"),
            ("Projet", "Site, projet, client, famille de câbles, référence, ligne, version de gamme", "Méthodes / projet"),
            ("Parametres", "Demande, horaires, rendement, absentéisme, seuils de charge, règles de polyvalence", "Planification / production"),
            ("Postes", "Postes, nombre d'opérateurs, poste critique, contrainte ergonomique 1 à 3", "Méthodes / ergonomie HSE"),
            ("Operations", "Gamme : opérations par poste et temps standard en secondes", "Méthodes"),
            ("Operateurs", "Matricule, nom, poste habituel (ou Polyvalent), contrainte max autorisée, restriction médicale", "Production / RH / médecine du travail"),
            ("Polyvalence", "Matrice de compétences : 0 non formé, 1 en formation, 2 autonome, 3 expert", "Production / formation"),
            ("Presence", "Pointage par jour (Présent / Absent) : sert à l'affectation et au calcul des polyvalents", "Pointage / RH"),
            ("Routines", "Points de contrôle de début de shift", "Chef de ligne / qualité"),
            ("Scenarios", "Scénarios proposés dans la plateforme (variation de demande, absentéisme, heures sup)", "Planification"),
            ("Verification", "Contrôle des calculs de capacité avec formules Excel (non importé)", "Calculé")]
    for i, r in enumerate(info, 4):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v); c.border = bd
            if i == 4: c.font = hdr_f; c.fill = hdr_fill
    ws["A17"] = "Règles"; ws["A17"].font = Font(bold=True, color=NAVY[1:])
    for k, t in enumerate(["Ne pas renommer les onglets ni les titres des colonnes : la plateforme les vérifie à l'import.",
                           "Cellules jaunes = valeurs à saisir. Les codes de postes doivent être identiques dans tous les onglets.",
                           "Contrainte ergonomique : 1 faible, 2 moyenne, 3 forte (force, posture, répétitivité).",
                           "Contrainte max autorisée (opérateur) : niveau maximal compatible avec son aptitude (médecine du travail)."], 18):
        ws.cell(k, 1, t)
    for c, w in zip("ABC", [16, 92, 34]): ws.column_dimensions[c].width = w
    ws.sheet_view.showGridLines = False

    ws = wb.create_sheet("Projet"); sheet(ws, ["Champ", "Valeur", "Description"], EX_PROJET, [18, 38, 52], inputs=(2,))
    ws["B9"].number_format = "DD/MM/YYYY"
    ws = wb.create_sheet("Parametres"); sheet(ws, ["Parametre", "Valeur", "Unite", "Description"], EX_PARAMS, [26, 10, 14, 58], inputs=(2,))
    ws = wb.create_sheet("Postes")
    sheet(ws, ["Poste", "Designation", "Nb_operateurs", "Critique", "Contrainte_ergo", "Type_contrainte"], EX_POSTES, [9, 30, 15, 10, 16, 26], inputs=(3, 4, 5))
    dv = DataValidation(type="list", formula1='"Oui,Non"'); ws.add_data_validation(dv); dv.add("D2:D100")
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3"); ws.add_data_validation(dv); dv.add("E2:E100")
    ws = wb.create_sheet("Operations"); sheet(ws, ["Poste", "Operation", "Temps_s"], EX_OPS, [9, 30, 11], inputs=(3,))
    ws["C1"].comment = Comment("Temps standard en secondes par pièce (méthodes : chronométrage / MTM).", "Méthodes")
    ws = wb.create_sheet("Operateurs")
    sheet(ws, ["Matricule", "Nom", "Poste_habituel", "Contrainte_max", "Restriction"], EX_OPERATEURS, [11, 16, 15, 15, 26], inputs=(3, 4, 5))
    dv = DataValidation(type="whole", operator="between", formula1="1", formula2="3"); ws.add_data_validation(dv); dv.add("D2:D300")
    ws = wb.create_sheet("Polyvalence")
    postes = [p[0] for p in EX_POSTES]
    sheet(ws, ["Nom"] + postes, [[n] + lv for n, lv in EX_POLY.items()], [16] + [7] * len(postes), inputs=tuple(range(2, 2 + len(postes))))
    dv = DataValidation(type="whole", operator="between", formula1="0", formula2="3"); ws.add_data_validation(dv); dv.add("B2:Z300")
    ws.conditional_formatting.add("B2:Z300", ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                            mid_type="num", mid_value=1.5, mid_color="BFD7EF", end_type="num", end_value=3, end_color="2F74C0"))
    ws = wb.create_sheet("Presence"); pres = _ex_presence()
    sheet(ws, ["Date", "Nom", "Statut"], pres, [13, 16, 11], inputs=(3,))
    for r in range(2, 2 + len(pres)): ws.cell(r, 1).number_format = "DD/MM/YYYY"
    dv = DataValidation(type="list", formula1='"Présent,Absent"'); ws.add_data_validation(dv); dv.add("C2:C5000")
    ws.conditional_formatting.add("C2:C5000", CellIsRule(operator="equal", formula=['"Absent"'], font=Font(bold=True, color="C2393D")))
    ws = wb.create_sheet("Routines"); sheet(ws, ["Point_de_controle", "Responsable", "Frequence"], EX_ROUTINES, [42, 16, 16], inputs=(1, 2, 3))
    ws = wb.create_sheet("Scenarios")
    sheet(ws, ["Scenario", "Variation_demande_pct", "Absenteisme_pct", "Heures_sup_min"], EX_SCENARIOS, [28, 20, 16, 16], inputs=(2, 3, 4))
    # vérification par formules
    ws = wb.create_sheet("Verification")
    ws["A1"] = "Vérification des calculs (scénario Normal)"; ws["A1"].font = Font(size=13, bold=True, color=NAVY[1:])
    rows = [("Temps d'ouverture (min)", "=Parametres!B3*(Parametres!B4-Parametres!B5)"),
            ("Takt (s)", "=B3*60/Parametres!B2"),
            ("Charge du goulot (s)", "=MAX(SUMIF(Operations!A:A,\"P01\",Operations!C:C),SUMIF(Operations!A:A,\"P02\",Operations!C:C),"
                                     "SUMIF(Operations!A:A,\"P03\",Operations!C:C),SUMIF(Operations!A:A,\"P04\",Operations!C:C),"
                                     "SUMIF(Operations!A:A,\"P05\",Operations!C:C),SUMIF(Operations!A:A,\"P06\",Operations!C:C))"),
            ("Capacité (pièces / jour)", "=INT(B3*60*Parametres!B6/B5)"),
            ("Couverture de la demande", "=B6/Parametres!B2"),
            ("Polyvalents nécessaires (règle absentéisme)", "=ROUNDUP(SUM(Postes!C:C)*Parametres!B7/100,0)")]
    for i, (a, f) in enumerate(rows, 3):
        ws.cell(i, 1, a).border = bd; c = ws.cell(i, 2, f); c.border = bd; c.font = Font(bold=True)
    ws["B4"].number_format = "0.0"; ws["B7"].number_format = "0.0%"
    ws.column_dimensions["A"].width = 44; ws.column_dimensions["B"].width = 16
    wb.properties.creator = "Leoni Berchid - Production management"
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO(); wb.save(buf)
    return buf.getvalue()


# ================================================================== LECTURE ET CONTRÔLE DU FICHIER
def _num(x, default=0.0):
    try:
        v = float(x)
        return default if math.isnan(v) else v
    except (TypeError, ValueError):
        return default


@st.cache_data(show_spinner=False)
def parse(content: bytes):
    """Lit le classeur et renvoie (modèle, rapport de contrôle). Le modèle vaut None si une erreur bloque."""
    report = []
    try:
        xl = pd.read_excel(io.BytesIO(content), sheet_name=None)
    except Exception as e:
        return None, [(False, f"Fichier illisible : {e}")]
    m = {}
    for sh, cols in SHEETS.items():
        if sh not in xl:
            if sh == "Scenarios":
                m[sh] = pd.DataFrame(EX_SCENARIOS, columns=cols); report.append((True, "Onglet Scenarios absent : scénarios par défaut"))
                continue
            report.append((False, f"Onglet manquant : {sh}")); continue
        df = xl[sh].dropna(how="all")
        df.columns = [str(c).strip() for c in df.columns]
        miss = [c for c in cols if c not in df.columns]
        if miss:
            report.append((False, f"{sh} : colonnes manquantes ({', '.join(miss)})")); continue
        m[sh] = df
    if any(not ok for ok, _ in report):
        return None, report
    report.append((True, "Tous les onglets et toutes les colonnes attendus sont présents"))

    projet = {str(r["Champ"]).strip(): r["Valeur"] for _, r in m["Projet"].iterrows()}
    params = {str(r["Parametre"]).strip(): _num(r["Valeur"]) for _, r in m["Parametres"].iterrows()}
    defaults = {p[0]: p[1] for p in EX_PARAMS}
    for k, v in defaults.items():
        if k not in params:
            params[k] = float(v); report.append((True, f"Paramètre {k} absent : valeur par défaut {v}"))
    if params["Demande_jour"] <= 0:
        report.append((False, "Parametres : la demande journalière doit être positive"))

    postes = m["Postes"].copy()
    postes["Poste"] = postes["Poste"].astype(str).str.strip()
    postes["Nb_operateurs"] = pd.to_numeric(postes["Nb_operateurs"], errors="coerce").fillna(1).clip(lower=1).astype(int)
    postes["Contrainte_ergo"] = pd.to_numeric(postes["Contrainte_ergo"], errors="coerce").fillna(1).clip(1, 3).astype(int)
    postes["Critique"] = postes["Critique"].astype(str).str.strip().str.lower().str.startswith("o")
    if "Type_contrainte" not in postes.columns:
        postes["Type_contrainte"] = ""
    plist = postes["Poste"].tolist()

    ops = m["Operations"].copy()
    ops["Poste"] = ops["Poste"].astype(str).str.strip()
    ops["Temps_s"] = pd.to_numeric(ops["Temps_s"], errors="coerce")
    if ops["Temps_s"].isna().any():
        report.append((False, "Operations : certains temps ne sont pas des nombres"))
    unknown = sorted(set(ops["Poste"]) - set(plist))
    if unknown:
        report.append((False, f"Operations : postes inconnus ({', '.join(unknown)})"))
    else:
        report.append((True, f"Gamme cohérente : {len(ops)} opérations sur {len(plist)} postes"))

    opr = m["Operateurs"].copy()
    opr["Nom"] = opr["Nom"].astype(str).str.strip()
    opr["Poste_habituel"] = opr["Poste_habituel"].astype(str).str.strip()
    opr["Contrainte_max"] = pd.to_numeric(opr["Contrainte_max"], errors="coerce").fillna(3).clip(1, 3).astype(int)
    opr["Restriction"] = opr["Restriction"].fillna("Aucune").astype(str)
    badp = sorted(set(opr["Poste_habituel"]) - set(plist) - {"Polyvalent"})
    if badp:
        report.append((False, f"Operateurs : poste habituel inconnu ({', '.join(badp)}) - utiliser un code poste ou « Polyvalent »"))

    poly = m["Polyvalence"].copy()
    poly["Nom"] = poly["Nom"].astype(str).str.strip()
    nocol = [p for p in plist if p not in poly.columns]
    if nocol:
        report.append((False, f"Polyvalence : colonnes manquantes pour {', '.join(nocol)}"))
    else:
        poly = poly.set_index("Nom")[plist].apply(pd.to_numeric, errors="coerce").fillna(0).clip(0, 3).astype(int)
        miss = sorted(set(opr["Nom"]) - set(poly.index))
        if miss:
            report.append((False, f"Polyvalence : opérateurs absents de la matrice ({', '.join(miss)})"))
        else:
            report.append((True, f"Matrice de polyvalence complète : {len(opr)} opérateurs × {len(plist)} postes"))

    pres = m["Presence"].copy()
    pres["Date"] = pd.to_datetime(pres["Date"], errors="coerce", dayfirst=True).dt.date
    pres["Nom"] = pres["Nom"].astype(str).str.strip()
    pres["Absent"] = pres["Statut"].astype(str).str.lower().str.startswith("a")
    pres = pres.dropna(subset=["Date"])
    report.append((True, f"Pointage : {pres['Date'].nunique()} jour(s) d'historique"))

    sc = m["Scenarios"].copy()
    for c in ["Variation_demande_pct", "Absenteisme_pct", "Heures_sup_min"]:
        sc[c] = pd.to_numeric(sc[c], errors="coerce").fillna(0)
    sc["Scenario"] = sc["Scenario"].astype(str)

    if any(not ok for ok, _ in report):
        return None, report
    ids = dict(zip(opr["Nom"], opr["Matricule"].astype(str)))
    opr["Nom"] = opr["Nom"].map(ids)
    poly = poly.rename(index=ids)
    pres["Nom"] = pres["Nom"].map(ids)
    pres = pres.dropna(subset=["Nom"])
    for sh in ("Operateurs", "Polyvalence", "Presence"):
        xl[sh] = xl[sh].copy()
        xl[sh]["Nom"] = xl[sh]["Nom"].map(ids)
    params["Seuil_surcharge_pct"] = 100
    params["Seuil_sous_charge_pct"] = min(100, max(0, params["Seuil_sous_charge_pct"]))
    model = dict(projet=projet, params=params, postes=postes, ops=ops, opr=opr, poly=poly, pres=pres,
                 routines=m["Routines"].dropna(subset=["Point_de_controle"]), scenarios=sc,
                 raw={k: xl[k] for k in xl if k in SHEETS})
    return model, report


def source():
    """(contenu, nom, type) du fichier utilisé, selon l'ordre : import session > fichier site > exemple."""
    if "up_bytes" in st.session_state:
        return st.session_state["up_bytes"], st.session_state["up_name"], "Fichier importé"
    if DATA_FILE.exists():
        return DATA_FILE.read_bytes(), DATA_FILE.name, "Fichier du site"
    return template_bytes(), "Modèle (données d'exemple)", "Exemple"


def model():
    content, name, kind = source()
    m, rep = parse(content)
    if m is None and kind != "Exemple":
        st.error(f"Le fichier « {name} » contient des erreurs : retour aux données d'exemple. Voir l'onglet Données.")
        m, rep = parse(template_bytes()); name, kind = "Modèle (données d'exemple)", "Exemple"
    m["name"], m["kind"], m["report"] = name, kind, rep
    m["key"] = hashlib.md5(content).hexdigest()[:8]
    m["projet"].update(st.session_state.get("project_override", {}))
    return m


def src_chip(m):
    return chip('DÉMONSTRATION' if m['kind']=='Exemple' else 'DOSSIER DE PRODUCTION', WARN if m['kind']=='Exemple' else BLUE)


def status_of(rate, p):
    if rate > 1: return "Surchargé"
    if rate >= p["Seuil_sous_charge_pct"] / 100: return "Bien chargé"
    return "Sous-chargé"


def polyvalents(m):
    p, pres = m["params"], m["pres"]
    n_post = int(m["postes"]["Nb_operateurs"].sum())
    by_rule = math.ceil(n_post * p["Taux_absenteisme_pct"] / 100 - 1e-9)
    daily = pres.groupby("Date")["Absent"].sum() if len(pres) else pd.Series(dtype=float)
    q = p["Couverture_absences_pct"] / 100
    by_hist = int(math.ceil(np.quantile(daily, q, method="inverted_cdf") - 1e-9)) if len(daily) else 0
    obs_rate = daily.mean() / max(1, pres["Nom"].nunique()) if len(daily) else 0
    dispo = 0
    return dict(n_post=n_post, by_rule=by_rule, by_hist=by_hist, need=by_hist if len(daily) else by_rule, dispo=dispo,
                days=len(daily), obs_rate=obs_rate, daily=daily)


def line_calc(m, demande=None, absent_pct=None, hs=0.0, ops=None):
    p = m["params"]
    demande = p["Demande_jour"] if demande is None else demande
    absent_pct = p["Taux_absenteisme_pct"] if absent_pct is None else absent_pct
    ops = m["ops"] if ops is None else ops
    ouv0 = p["Nb_shifts"] * (p["Duree_shift_min"] - p["Pause_min"])
    ouv = ouv0 + hs
    takt = ouv0 * 60 / demande
    ch = m["postes"].merge(ops.groupby("Poste")["Temps_s"].sum().rename("Charge_s"), on="Poste", how="left").fillna({"Charge_s": 0})
    ch["Charge_op_s"] = ch["Charge_s"] / ch["Nb_operateurs"]
    ch["Taux"] = ch["Charge_op_s"] / takt
    ch["Statut"] = ch["Taux"].map(lambda r: status_of(r, p))
    gi = ch["Charge_op_s"].idxmax()
    goulot, cyc0 = ch.loc[gi, "Poste"], ch.loc[gi, "Charge_op_s"]
    pv = polyvalents(m)
    uncovered = max(0.0, absent_pct / 100 - pv["dispo"] / max(1, pv["n_post"]))
    cyc = cyc0 / (1 - uncovered) if uncovered < 1 else float("inf")
    cap = int(ouv * 60 * p["Rendement"] / cyc) if cyc else 0
    eff = ch["Charge_s"].sum() / (ch["Nb_operateurs"].sum() * cyc0) if cyc0 else 0
    manque = max(0, demande - cap)
    hs_need = max(0, math.ceil(demande * cyc / (60 * p["Rendement"]) - ouv - 1e-9)) if math.isfinite(cyc) and cyc > 0 and p["Rendement"] > 0 else None
    return dict(demande=int(demande), absent=absent_pct, hs=hs, ouv=ouv, takt=takt, ch=ch, goulot=goulot, cyc0=cyc0, cyc=cyc,
                cap=cap, couv=cap / demande, eff=eff, uncovered=uncovered, manque=manque, hs_need=hs_need)


def assign(m, absents):
    """Affectation : titulaires présents, puis remplaçants choisis par compétence, aptitude ergonomique et polyvalence."""
    p, postes, opr, poly = m["params"], m["postes"], m["opr"], m["poly"]
    lvl_min = int(p["Niveau_min_remplacement"])
    present = opr[(~opr["Nom"].isin(absents)) & (opr["Poste_habituel"] != "Polyvalent")].copy()
    used, rows = set(), []
    for _, r in postes.iterrows():
        tit = present[(present["Poste_habituel"] == r["Poste"]) & (present["Contrainte_max"] >= r["Contrainte_ergo"]) & present["Nom"].map(lambda n: poly.loc[n,r["Poste"]] >= lvl_min)]["Nom"].tolist()[: r["Nb_operateurs"]]
        for o in tit:
            rows.append(dict(Poste=r["Poste"], Operateur=o, Statut="Titulaire", Niveau=int(poly.loc[o, r["Poste"]]), Motif=""))
            used.add(o)
    order = postes.sort_values(["Critique", "Contrainte_ergo"], ascending=[False, False])
    for _, r in order.iterrows():
        have = sum(1 for x in rows if x["Poste"] == r["Poste"])
        for _ in range(r["Nb_operateurs"] - have):
            cand = present[~present["Nom"].isin(used)].copy()
            cand["Niveau"] = cand["Nom"].map(lambda n: int(poly.loc[n, r["Poste"]]))
            cand["Poly"] = cand["Nom"].map(lambda n: int((poly.loc[n] >= lvl_min).sum()))
            cand["Marge"] = cand["Contrainte_max"] - r["Contrainte_ergo"]
            cand["Jockey"] = (cand["Poste_habituel"] == "Polyvalent").astype(int)
            ok = cand[(cand["Niveau"] >= lvl_min) & (cand["Marge"] >= 0)]
            if len(ok):
                best = ok.sort_values(["Jockey", "Niveau", "Marge", "Poly"], ascending=[False, False, False, False]).iloc[0]
                rows.append(dict(Poste=r["Poste"], Operateur=best["Nom"], Statut="Remplaçant", Niveau=int(best["Niveau"]),
                                 Motif=f"niveau {int(best['Niveau'])}, aptitude {int(best['Contrainte_max'])}/{r['Contrainte_ergo']}"))
                used.add(best["Nom"])
            else:
                trained = cand[cand["Niveau"] >= lvl_min]
                motif = "aucun opérateur présent formé" if trained.empty else "formés présents mais restriction ergonomique"
                rows.append(dict(Poste=r["Poste"], Operateur="—", Statut="Non tenu", Niveau=0, Motif=motif))
    plan = pd.DataFrame(rows).merge(postes[["Poste", "Designation", "Critique", "Contrainte_ergo"]], on="Poste", how="left")
    plan = plan.sort_values("Poste", key=lambda s: s.map({q: i for i, q in enumerate(postes["Poste"])}))
    soutien = [o for o in present["Nom"] if o not in used]
    ergo = plan[(plan["Contrainte_ergo"] >= 3) & (plan["Operateur"] != "—")]
    return plan.reset_index(drop=True), soutien, ergo


def coverage(m):
    lvl = int(m["params"]["Niveau_min_remplacement"])
    poly = m["poly"]
    per_post = (poly >= lvl).sum(axis=0).rename("Formés")
    per_op = (poly >= lvl).sum(axis=1).rename("Postes maîtrisés")
    return per_post, per_op


# ================================================================== WIDGETS COMMUNS
def scenario_controls(m, prefix):
    p=m['params']; k=f"{prefix}_{m['key']}"
    with st.container(border=True):
        html('<div class="panelhead"><span>SIMULATION / WHAT IF</span><h3>Configurez votre scénario</h3></div>')
        mode=st.radio("Mode", ["Normal", "Personnalisé"], horizontal=True, key=k+'_mode')
        if mode == "Normal":
            variation, ab, hs = 0., 0., 0.
            st.caption("Demande nominale · absentéisme 0 % · aucune heure supplémentaire planifiée")
        else:
            a,b,c=st.columns(3)
            variation=a.number_input("Variation de la demande (%)", min_value=-99., max_value=1000., value=0., step=1., key=k+'_var', help="Valeur négative : baisse ; positive : hausse.")
            ab=b.number_input("Absentéisme (%)", min_value=0., max_value=100., value=0., step=1., key=k+'_abs2')
            hs=c.number_input("Heures sup. déjà planifiées (min/j)", min_value=0., value=0., step=15., key=k+'_hs2')
        dem=max(1,math.ceil(p['Demande_jour']*(1+variation/100)))
        st.caption(f"Demande nominale : {p['Demande_jour']:g} pièces/j · variation : {variation:+g} % · objectif : {dem} pièces/j")
    return dem,ab,hs


def to_excel(sheets):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name[:31], index=False)
            ws = xw.sheets[name[:31]]
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor=NAVY[1:])
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = max(12, min(45, max(len(str(x.value or "")) for x in col) + 2))
    return buf.getvalue()


def thresholds_legend(p):
    u = p["Seuil_sous_charge_pct"]
    return '<div class="thresholds">'+chip(f'Sous-chargé : &lt; {u:g} %', STATUS_COL['Sous-chargé'])+chip(f'Bien chargé : {u:g}–100 %', OK)+chip('Surchargé : &gt; 100 %', BAD)+'</div><div class="smallnote">Charge (%) = temps par opérateur / Takt Time × 100. Seuil bas configurable dans le classeur ; 85 % par défaut.</div>'


def yamazumi_legend(m, res):
    html(f'<div class="smallnote"><b>━━ Takt Time : {res["takt"]:.1f} s</b> · Seule ligne de référence</div>')


def yamazumi(m, res, ops=None, height=330):
    ops = m["ops"] if ops is None else ops
    p = m["params"]
    e = ops.merge(m["postes"][["Poste", "Nb_operateurs"]], on="Poste", how="left")
    e["Temps_op"] = e["Temps_s"] / e["Nb_operateurs"].fillna(1)
    e["Rang"] = "Opération " + (e.groupby("Poste").cumcount() + 1).astype(str)
    plist = m["postes"]["Poste"].tolist()
    bars = alt.Chart(e).mark_bar(stroke="#fff", strokeWidth=1.2, cornerRadius=2).encode(
        x=alt.X("Poste:N", sort=plist, title=None, axis=alt.Axis(labelAngle=0, labelFontWeight=600)),
        y=alt.Y("sum(Temps_op):Q", title="Secondes par opérateur", axis=alt.Axis(grid=False)),
        color=alt.Color("Rang:N", legend=alt.Legend(orient="bottom", title=None),
                        scale=alt.Scale(range=[NAVY, BLUE, "#3B8FD9", "#7FB8E8", "#B9D7F2", "#DCEBFA"])),
        order=alt.Order("Rang:N"), tooltip=["Poste", "Operation", alt.Tooltip("Temps_s:Q", title="Temps (s)")])
    lines = pd.DataFrame({"y": [res["takt"]]})
    rule = alt.Chart(lines).mark_rule(color="#C2393D", strokeWidth=2.5, strokeDash=[7,4]).encode(y="y:Q", tooltip=[alt.Tooltip("y:Q", title="Takt Time (s)", format=".1f")])
    return (bars + rule).properties(height=height)


def footer(m):
    pj = m["projet"]
    html(f'<div class="foot">{pj.get("Site", "")} · {pj.get("Projet", "")} · {pj.get("Ligne", "")} · '
         f'Données : {m["name"]} · Production management</div>')


# ================================================================== PAGES
def candidate_table(m):
    rows=[]; lvl=max(2,int(m['params']['Niveau_min_remplacement']))
    for _,r in m['opr'].iterrows():
        skills=m['poly'].loc[r['Nom']]; eligible=[p for p in skills.index if p!=r['Poste_habituel'] and skills[p]>=lvl and r['Contrainte_max']>=m['postes'].set_index('Poste').loc[p,'Contrainte_ergo']]
        if eligible: rows.append({'Matricule':r['Nom'],'Poste actuel':r['Poste_habituel'],'Postes alternatifs':', '.join(eligible),'Couverture':len(eligible),'Niveau moyen':round(float(skills[eligible].mean()),2)})
    return pd.DataFrame(rows,columns=['Matricule','Poste actuel','Postes alternatifs','Couverture','Niveau moyen']).sort_values(['Couverture','Niveau moyen','Matricule'],ascending=[False,False,True])

def page_home():
    m = model(); pj = m["projet"]; res = line_calc(m)
    maj = pj.get("Mise_a_jour", "")
    maj = maj.strftime("%d/%m/%Y") if hasattr(maj, "strftime") else str(maj)
    wires = "".join(f'<path d="M0,{120 + i * 14} C180,{60 + i * 14} 320,{190 + i * 14} 520,{120 + i * 14} S820,{60 + i * 14} 980,{120 + i * 14}" '
                    f'fill="none" stroke="{c}" stroke-width="2.4" stroke-linecap="round"/>'
                    for i, c in enumerate([CYAN, "#FFFFFF", "#7FB8E8", CYAN, "#3B8FD9"]))
    html(f'<div class="hero"><svg class="w" viewBox="0 0 980 260">{wires}</svg>'
         f'<div style="position:relative">{logo_html(34)}'
         f'<div class="t">Plateforme de pilotage de ligne</div>'
         f'<div class="d">Affectation selon les présents, capacité, équilibrage, routines de shift et tableau de bord, '
         f'calculés en temps réel à partir des données Excel de l\'usine.</div>'
         f'<div class="meta"><div>Projet<b>{pj.get("Projet", "-")}</b></div><div>Famille de câbles<b>{pj.get("Famille_cables", "-")}</b></div>'
         f'<div>Référence<b>{pj.get("Reference_cable", "-")}</b></div><div>Ligne<b>{pj.get("Ligne", "-")}</b></div>'
         f'<div>Mise à jour<b>{maj}</b></div></div></div></div>')
    st.write("")
    c = st.columns(4)
    c[0].markdown(kpi("Takt", f"{res['takt']:.0f}", "rythme demandé par le client", BLUE, icon="clock", unit="s"), unsafe_allow_html=True)
    c[1].markdown(kpi("Capacité", f"{res['cap']}", f"goulot {res['goulot']} · {res['cyc0']:.0f} s", OK if res["couv"] >= 1 else CRIT,
                      icon="gauge", unit="pcs/j"), unsafe_allow_html=True)
    c[2].markdown(kpi("Couverture", f"{res['couv']:.0%}", f"{res['cap'] - res['demande']:+d} pièces / jour",
                      OK if res["couv"] >= 1 else (CRIT if res["couv"] >= .9 else BAD), icon="trend"), unsafe_allow_html=True)
    c[3].markdown(kpi("Efficience", f"{res['eff']:.0%}", "équilibrage de la ligne", OK if res["eff"] >= .85 else CRIT, icon="layers"),
                  unsafe_allow_html=True)
    st.write("")
    section("Modules")
    mods = [("Répartition", "Affectation du jour par compétences, ergonomie et présence", PG["rep"]),
            ("Capacité", "Demande, capacité et scénarios de production", PG["cap"]),
            ("Concept Line", "Gamme, Yamazumi et rééquilibrage des postes", PG["cl"]),
            ("Routines", "Checklists de démarrage et suivi des écarts", PG["rout"])]
    cols = st.columns(4)
    for col, (t, d, pg) in zip(cols, mods):
        with col:
            html(f'<div class="card" style="min-height:96px"><div style="font-weight:700;color:{NAVY}">{t}</div>'
                 f'<div style="color:{MUTED};font-size:.84rem;margin-top:4px">{d}</div></div>')
            st.page_link(pg, label="Ouvrir", icon=":material/arrow_forward:")
    footer(m)


def page_data():
    m = model(); pj = m['projet']; k = m['key']
    page_header('Gestion des données', 'Données du projet', 'Identification, import et validation du dossier de production.')
    step = st.session_state.get('workflow', 1)
    html('<div class="workflow">'+''.join(f'<div class="{"active" if step==i else ""}"><b>{i:02}</b> {t}</div>' for i,t in enumerate(['Identification du projet','Import du fichier','Contrôle & validation','Analyse'],1))+'</div>')
    if step == 1:
        with st.form('project_'+k):
            a,b,c=st.columns(3)
            project=a.text_input('Nom du projet',str(pj.get('Projet','')))
            family=b.text_input('Famille de câbles',str(pj.get('Famille_cables','')))
            ref=c.text_input('Référence câble',str(pj.get('Reference_cable','')))
            a,b,c=st.columns(3)
            line=a.text_input('Ligne',str(pj.get('Ligne','')))
            day=b.date_input('Date de production')
            shift=c.selectbox('Shift',['Matin','Après-midi','Nuit'])
            if st.form_submit_button('Continuer vers l’import',type='primary'):
                if not all(x.strip() for x in (project,family,ref,line)): st.error('Tous les champs sont requis.')
                else:
                    st.session_state['project_override']={'Projet':project,'Famille_cables':family,'Reference_cable':ref,'Ligne':line,'Date':str(day),'Shift':shift}
                    st.session_state.workflow=2; st.rerun()
    elif step == 2:
        st.download_button('Modèle Excel',template_bytes(),'Modele_LEONI.xlsx')
        up=st.file_uploader('Classeur de production',type=['xlsx','xlsm'])
        if up is not None:
            mm,rep=parse(up.getvalue())
            if mm is None:
                for ok,msg in rep:
                    if not ok: st.error(msg)
            else:
                if st.button('Valider le fichier',type='primary'):
                    st.session_state.update(up_bytes=up.getvalue(),up_name=up.name,workflow=3); st.rerun()
        if st.button('Utiliser les données actuellement chargées'):
            st.session_state.workflow=3; st.rerun()
    elif step == 3:
        for ok,msg in m['report']: html(alert_box('ok' if ok else 'bad',msg))
        if all(ok for ok,_ in m['report']) and st.button('Confirmer et accéder à l’analyse',type='primary'):
            st.session_state.workflow=4; st.rerun()
    else:
        st.success('Dossier validé pour analyse.')
        st.page_link(PG['dash'],label='Ouvrir le tableau de bord')
    if step>1 and st.button('Étape précédente'):
        st.session_state.workflow=step-1; st.rerun()
    section('Dossier de production')
    c=st.columns(3)
    for col,label,key in zip(c,['Projet','Famille de câbles','Référence câble'],['Projet','Famille_cables','Reference_cable']):
        col.markdown(kpi(label,pj.get(key,'—')),unsafe_allow_html=True)
    with st.expander('Consulter les tables de production'):
        tabs=st.tabs(['Postes','Opérations','Opérateurs','Polyvalence','Présence'])
        for t,sh in zip(tabs,['Postes','Operations','Operateurs','Polyvalence','Presence']):
            t.dataframe(m['raw'][sh],hide_index=True,width='stretch')


def page_rep():
    m=model(); p=m['params']; pv=polyvalents(m)
    page_header('Gestion des effectifs','Affectation & polyvalence','Plan de continuité sans personnel de réserve.',src_chip(m))
    dates=sorted(m['pres']['Date'].unique(),reverse=True)
    a,b=st.columns([1,2]); day=a.selectbox('Date du pointage',dates) if dates else None
    default=m['pres'][(m['pres']['Date']==day)&m['pres']['Absent']]['Nom'].tolist() if day else []
    absents=b.multiselect('Matricules absents',m['opr']['Nom'].tolist(),default=default,key=f'abs_{m["key"]}_{day}')
    plan,_,_=assign(m,absents)
    nt=int((plan.Statut=='Non tenu').sum())
    cols=st.columns(3)
    for col,label,value,sub in zip(cols,['Remplaçants recommandés','Postes non tenus','Effectif absent'],[pv['need'],nt,len(absents)],['Besoin de planification','À traiter par le chef de ligne','Pointage sélectionné']): col.markdown(kpi(label,value,sub),unsafe_allow_html=True)
    a,b=st.columns([1.25,1])
    with a:
        section('Affectation réelle')
        st.dataframe(plan[['Poste','Designation','Operateur','Statut','Niveau','Motif']],hide_index=True,width='stretch')
        st.caption('Un titulaire n’est jamais libéré automatiquement de son poste. Tout poste non tenu doit faire l’objet d’une décision de production.')
    with b:
        section('Dimensionnement des remplaçants')
        html(f'<div class="formula">Règle moyenne : ⌈{pv["n_post"]} × {p["Taux_absenteisme_pct"]:g} %⌉ = <b>{pv["by_rule"]}</b><br>Historique : quantile empirique à {p["Couverture_absences_pct"]:g} % = <b>{pv["by_hist"]}</b> ({pv["days"]} jours)<br>Besoin retenu : <b>{pv["need"]}</b></div>')
        st.caption('Le quantile est utilisé si un historique existe. Le besoin ne signifie pas que des personnes supplémentaires sont disponibles.')
        section('Candidats polyvalents à planifier')
        st.dataframe(candidate_table(m),hide_index=True,width='stretch')
    with st.expander('Matrice de polyvalence (matricules)'):
        st.dataframe(m['poly'],width='stretch')
        st.caption('0 non formé · 1 en formation · 2 autonome · 3 expert')
    st.download_button('Exporter le plan',to_excel({'Affectation':plan,'Candidats':candidate_table(m)}),'Affectation.xlsx')


def page_cap():
    m=model(); p=m['params']
    page_header("CAPACITY LAB / 02", "Simulateur de capacité", "Anticipez les variations de commande et dimensionnez le temps supplémentaire.")
    dem,ab,hs=scenario_controls(m,'cap'); res=line_calc(m,dem,ab,hs)
    normal=line_calc(m,int(p['Demande_jour']),0,0)
    extra=res['hs_need']; after=line_calc(m,dem,ab,hs+extra) if extra is not None else None
    display='Impossible' if extra is None else f'{extra//60} h {extra%60:02d}'
    cards=[('target','Demande cible',dem,'pcs/j','Objectif de production',BLUE),('gauge','Capacité estimée',res['cap'],'pcs/j','Avant ajout recommandé',BLUE),('trend','Couverture',f"{res['couv']:.0%}",'',f"{res['manque']} pièces manquantes",OK if not res['manque'] else BAD),('clock','Heures sup. à ajouter',display,'','Minutes nettes de ligne / jour',OK if extra==0 else CRIT)]
    render_deck(cards)
    a,b=st.columns([1.35,1])
    rows=[]
    for label,r in [('Normal',normal),('Votre scénario',res)]+([('Après ajustement',after)] if after else []):
        rows.extend([dict(Scenario=label,Type='Demande',Pieces=r['demande']),dict(Scenario=label,Type='Capacité',Pieces=r['cap'])])
    sdf=pd.DataFrame(rows)
    with a:
        with st.container(border=True):
            section('Comparaison dynamique')
            chart=alt.Chart(sdf).mark_bar(cornerRadiusTopLeft=6,cornerRadiusTopRight=6).encode(x=alt.X('Scenario:N',sort=['Normal','Votre scénario','Après ajustement'],title=None,axis=alt.Axis(labelAngle=0)),xOffset='Type:N',y=alt.Y('Pieces:Q',title='Pièces / jour'),color=alt.Color('Type:N',scale=alt.Scale(domain=['Demande','Capacité'],range=['#A8BBD3',BLUE]),legend=alt.Legend(orient='bottom',title=None)),tooltip=['Scenario','Type','Pieces'])
            st.altair_chart(chart.properties(height=285),width='stretch')
    with b:
        with st.container(border=True):
            section('Plan de décision')
            html(f'<div class="decisionhero"><small>TEMPS SUPPLÉMENTAIRE À AJOUTER</small><strong>{display}</strong><span>par jour · pour la ligne entière</span></div>')
            if extra is None: st.error('Production impossible avec ces hypothèses. Rétablissez la présence et une capacité positive.')
            else:
                st.write(f"**{extra} min** à ajouter aux {hs:g} min déjà planifiées. Capacité après ajustement : **{after['cap']} pièces/j**.")
                st.caption('Calcul : maximum de 0 et (demande × cycle effectif / (60 × rendement) − temps disponible), arrondi à la minute supérieure.')
                st.caption('Estimation à valider selon les postes réellement tenus, les horaires et les limites de travail. L’absentéisme est modélisé comme perte proportionnelle de capacité.')
            st.write(f"Goulot : **{res['goulot']}** · Takt nominal du scénario : **{res['takt']:.1f} s**")
    st.download_button('Exporter la simulation Excel',to_excel({'Comparaison':sdf,'Charge_postes':res['ch'],'Plan':pd.DataFrame([{'Demande':dem,'Absenteisme_pct':ab,'HS_planifiees_min':hs,'HS_a_ajouter_min':extra}])}),'Simulation_capacite.xlsx')


def page_cl():
    m = model(); p = m["params"]
    page_header("Module 3", "Concept Line digitale", "Gamme de la ligne, charge des postes et Yamazumi. Testez un rééquilibrage avant de "
                "l'appliquer sur le terrain.", src_chip(m))
    kb = f"cl_ops_{m['key']}"
    ops = st.session_state.get(kb, m["ops"][["Poste", "Operation", "Temps_s"]].reset_index(drop=True))
    c1, c2 = st.columns([1, 2.4])
    dem = c1.number_input("Demande (pièces / jour)", min_value=1, step=10, value=int(p["Demande_jour"]), key=f"cl_dem_{m['key']}")
    with c2.container(border=True):
        labels = [f"{r.Poste} · {r.Operation} ({r.Temps_s:.0f} s)" for r in ops.itertuples()]
        x1, x2, x3, x4 = st.columns([2.2, 1, .9, .9], vertical_alignment="bottom")
        i_op = x1.selectbox("Déplacer l'opération", range(len(labels)), format_func=lambda i: labels[i], key=f"cl_op_{m['key']}")
        to = x2.selectbox("vers", m["postes"]["Poste"].tolist(), key=f"cl_to_{m['key']}")
        if x3.button("Déplacer", type="primary", width="stretch"):
            o2 = ops.copy(); o2.loc[i_op, "Poste"] = to; st.session_state[kb] = o2; st.rerun()
        if x4.button("Initial", width="stretch"):
            st.session_state.pop(kb, None); st.rerun()
    res = line_calc(m, dem, ops=ops)
    k = st.columns(4)
    nsur = int((res["ch"]["Statut"] == "Surchargé").sum()); ncrit = int((res["ch"]["Statut"] == "Critique").sum())
    k[0].markdown(kpi("Takt", f"{res['takt']:.0f}", "temps d'ouverture ÷ demande", BLUE, icon="clock", unit="s"), unsafe_allow_html=True)
    k[1].markdown(kpi("Goulot", res["goulot"], f"{res['cyc0']:.0f} s par opérateur", BAD if res["cyc0"] > res["takt"] else OK, icon="target"),
                  unsafe_allow_html=True)
    k[2].markdown(kpi("Postes surchargés", f"{nsur}", "selon les seuils du fichier", BAD if nsur else (CRIT if ncrit else OK),
                      icon="alert"), unsafe_allow_html=True)
    k[3].markdown(kpi("Efficience", f"{res['eff']:.0%}", "Σ charges ÷ (opérateurs × goulot)", OK if res["eff"] >= .85 else CRIT, icon="layers"),
                  unsafe_allow_html=True)
    st.write("")
    a, b = st.columns([1.6, 1], gap="large")
    with a:
        section("Yamazumi")
        yamazumi_legend(m, res)
        st.altair_chart(yamazumi(m, res, ops), width="stretch")
    with b:
        with st.container(border=True):
            section("Règle de classement des postes")
            html(thresholds_legend(p))
        ch = res["ch"]
        bars = alt.Chart(ch).mark_bar(cornerRadiusEnd=4, height=16).encode(
            y=alt.Y("Poste:N", sort=m["postes"]["Poste"].tolist(), title=None),
            x=alt.X("Taux:Q", title="Taux de charge", axis=alt.Axis(format="%")),
            color=alt.Color("Statut:N", scale=alt.Scale(domain=list(STATUS_COL), range=list(STATUS_COL.values())), legend=None),
            tooltip=["Poste", "Designation", alt.Tooltip("Taux:Q", format=".0%"), "Statut"])
        r1 = alt.Chart(pd.DataFrame({"x": [1.0]})).mark_rule(
            strokeDash=[4, 4], color=MUTED).encode(x="x:Q")
        st.altair_chart((bars + r1).properties(height=210), width="stretch")
    with st.expander("Détail par poste", icon=":material/table_rows:"):
        st.dataframe(res["ch"][["Poste", "Designation", "Nb_operateurs", "Charge_s", "Charge_op_s", "Taux", "Statut", "Contrainte_ergo"]],
                     hide_index=True, width="stretch",
                     column_config={"Taux": st.column_config.ProgressColumn("Taux de charge", min_value=0, max_value=1.3, format="percent"),
                                    "Charge_op_s": st.column_config.NumberColumn("Charge / opérateur (s)", format="%.0f")})
    with st.expander("Modifier la gamme (temps, opérations)", icon=":material/edit:"):
        ed = st.data_editor(ops, hide_index=True, num_rows="dynamic", width="stretch", key=f"cl_ed_{m['key']}_{hash(tuple(ops['Poste']))}",
                            column_config={"Poste": st.column_config.SelectboxColumn(options=m["postes"]["Poste"].tolist(), required=True),
                                           "Temps_s": st.column_config.NumberColumn("Temps (s)", min_value=0, step=1)})
        if st.button("Appliquer les modifications", icon=":material/check:"):
            st.session_state[kb] = ed.dropna(subset=["Poste"]).reset_index(drop=True); st.rerun()
    st.download_button("Exporter la Concept Line (Excel)", to_excel({"Operations": ops, "Charge_postes": res["ch"]}), "Concept_Line.xlsx",
                       icon=":material/download:")
    footer(m)


def page_rout():
    m = model(); rout = m["routines"]
    page_header("Module 4", "Routines digitales", "Checklist de démarrage de shift. Chaque point non conforme devient un écart, "
                "visible immédiatement dans le tableau de bord.", src_chip(m))
    h1, h2, h3 = st.columns(3)
    day = h1.date_input("Date", dt.date.today(), format="DD/MM/YYYY")
    shift = h2.selectbox("Shift", ["Matin", "Après-midi", "Nuit"])
    resp = h3.selectbox("Responsable", ["Tous"] + sorted(rout["Responsable"].astype(str).unique()))
    sel = rout if resp == "Tous" else rout[rout["Responsable"].astype(str) == resp]
    a, b = st.columns([1.3, 1], gap="large")
    res_ = []
    with a:
        with st.container(border=True):
            for i, r in sel.reset_index(drop=True).iterrows():
                ok = st.toggle(str(r["Point_de_controle"]), value=True, key=f"rt_{m['key']}_{resp}_{i}")
                com = "" if ok else st.text_input("Écart", key=f"cm_{m['key']}_{resp}_{i}", placeholder="Décrire l'écart",
                                                  label_visibility="collapsed")
                res_.append(dict(Date=day, Shift=shift, Point_de_controle=r["Point_de_controle"], Responsable=r["Responsable"],
                                 Conforme="Oui" if ok else "Non", Commentaire=com))
    with b:
        rdf = pd.DataFrame(res_)
        n_ok = int((rdf["Conforme"] == "Oui").sum()) if len(rdf) else 0
        rate = n_ok / len(rdf) if len(rdf) else 0
        html(kpi("Conformité", f"{rate:.0%}", f"{n_ok} / {len(rdf)} points conformes", OK if rate == 1 else (CRIT if rate >= .8 else BAD), icon="check"))
        st.write("")
        ec = rdf[rdf["Conforme"] == "Non"] if len(rdf) else rdf
        html("".join(alert_box("bad", f"<b>{e['Point_de_controle']}</b> · {e['Responsable']}"
                                      f"{'<br>' + e['Commentaire'] if e['Commentaire'] else ''}") for _, e in ec.iterrows())
             or alert_box("ok", "Aucun écart : démarrage validé."))
        if st.button("Enregistrer la checklist", icon=":material/save:", type="primary", width="stretch"):
            st.session_state["hist"] = pd.concat([st.session_state.get("hist", pd.DataFrame()), rdf], ignore_index=True)
            st.toast("Checklist enregistrée", icon=":material/check:")
    hist = st.session_state.get("hist")
    if hist is not None and len(hist):
        with st.expander(f"Historique de la session ({len(hist)} lignes)", icon=":material/history:"):
            st.dataframe(hist, hide_index=True, width="stretch")
            st.download_button("Exporter l'historique (Excel)", to_excel({"Historique": hist, "Ecarts": hist[hist["Conforme"] == "Non"]}),
                               "Routines.xlsx", icon=":material/download:")
    footer(m)


def render_deck(cards):
    html('<div class="atlasdeck">'+''.join(f'<article class="atlascard" style="--accent:{color}"><div class="atlasicon">{svg(ic,color)}</div><div class="atlaslabel">{escape(str(label))}</div><div class="atlasvalue">{escape(str(value))}<small>{escape(str(unit))}</small></div><div class="atlassub">{escape(str(sub))}</div></article>' for ic,label,value,unit,sub,color in cards)+'</div>')

def page_dash():
    m=model(); p=m['params']; pj=m['projet']; pv=polyvalents(m)
    with st.expander('Paramètres de simulation · demande, présence et horaires', expanded=False):
        dem,ab,hs=scenario_controls(m,'dash')
    res=line_calc(m,dem,ab,hs); ch=res['ch'].copy()
    need=math.ceil(pv['n_post']*ab/100)
    overload=ch[ch['Taux']>1]; under=ch[ch['Taux']<p['Seuil_sous_charge_pct']/100]
    good=len(ch)-len(overload)-len(under)
    mode='DONNÉES DE DÉMONSTRATION' if m['kind']=='Exemple' else 'DOSSIER DE PRODUCTION'
    html(f'''<div class="commandhero"><svg class="harness-art" viewBox="0 0 600 240" fill="none" aria-hidden="true"><g stroke="#a7d9ff" stroke-width="1.2" opacity=".42"><path d="M-20 210 H110 Q150 210 180 170 L270 60 Q290 35 330 35 H600"/><path d="M-20 224 H125 Q165 224 195 184 L285 74 Q305 49 345 49 H600"/><path d="M-20 238 H140 Q180 238 210 198 L300 88 Q320 63 360 63 H600"/><path d="M190 184 H330 Q360 184 385 160 L455 90 Q480 65 510 65 H600"/><circle cx="270" cy="60" r="4"/><circle cx="385" cy="160" r="4"/><circle cx="455" cy="90" r="4"/><path d="M330 184 V215 H550" stroke-dasharray="3 5"/></g><g fill="#b9e7ff" opacity=".55"><circle cx="110" cy="210" r="2.5"/><circle cx="345" cy="49" r="2.5"/><circle cx="550" cy="215" r="3"/></g></svg><div class="hero-copy"><div class="eyebrow">PRODUCTION INTELLIGENCE / 01 &nbsp; · &nbsp; {mode}</div><h1>Line Control<span>.</span></h1><p>{escape(str(pj.get('Projet','')))} &nbsp; / &nbsp; {escape(str(pj.get('Ligne','')))}</p><div class="projectref">{escape(str(pj.get('Famille_cables','')))} &nbsp; · &nbsp; {escape(str(pj.get('Reference_cable','')))}</div></div><div class="hero-score"><div class="ring" style="--progress:{min(100,max(0,res['couv']*100)):.2f}%"><div><strong>{res['couv']:.0%}</strong><small>COUVERTURE</small></div></div><div><div class="eyebrow">DEMANDE CLIENT</div><strong class="targetnum">{res['cap']:,} / {dem:,}</strong><p>pièces / jour · capacité estimée</p></div></div></div>''')
    cards=[('clock','Takt Time',f"{res['takt']:.1f}",'s','Cadence cible',BLUE),('target','Temps de cycle',f"{res['cyc']:.1f}",'s',f"Goulot {res['goulot']}",BAD if res['cyc']>res['takt'] else OK),('gauge','Capacité',res['cap'],'pcs/j','Capacité estimée',BLUE),('trend','Couverture',f"{res['couv']:.0%}",'',f"{res['cap']-dem:+d} pièces/j",OK if res['couv']>=1 else BAD),('layers','Efficience',f"{res['eff']:.0%}",'','Équilibrage de ligne',BLUE),('users','Remplaçants',need,'',f'⌈{pv["n_post"]} × {ab:g} %⌉ · besoin',BLUE),('alert','Postes surchargés',len(overload),'',f'Sur {len(ch)} postes',BAD if len(overload) else OK),('clock','Heures sup. à ajouter',str(res['hs_need']) if res['hs_need'] is not None else '—','min/j','Estimation du scénario',CRIT if res['hs_need'] else OK)]
    render_deck(cards)
    html(f'<div class="decisionstrip"><div><span>PRIORITÉ DE PRODUCTION</span><b>{escape(str(res["goulot"]))} · poste goulot</b></div><div><span>ÉCART AU TAKT</span><b>{res["cyc0"]-res["takt"]:+.1f} s</b></div><div><span>POSTES SURCHARGÉS</span><b>{len(overload)} / {len(ch)}</b></div><div><span>DEMANDE NON COUVERTE</span><b>{res["manque"]} pcs/j</b></div></div>')
    a,b=st.columns([1,1.25],gap='medium')
    with a:
        with st.container(border=True):
            html('<div class="panelhead"><span>01 / LOAD PROFILE</span><h3>Charge des postes</h3></div>')
            base=alt.Chart(ch).encode(y=alt.Y('Poste:N',sort=m['postes']['Poste'].tolist(),title=None,axis=alt.Axis(ticks=False,domain=False)))
            xmax=max(1.15,float(ch['Taux'].max())*1.16)
            bars=base.mark_bar(cornerRadiusEnd=7,size=17).encode(x=alt.X('Taux:Q',scale=alt.Scale(domain=[0,xmax]),axis=alt.Axis(format='%',grid=True),title=None),color=alt.Color('Statut:N',scale=alt.Scale(domain=list(STATUS_COL),range=list(STATUS_COL.values())),legend=None),tooltip=['Poste','Designation',alt.Tooltip('Taux:Q',format='.1%'),'Statut'])
            labels=base.mark_text(align='left',dx=7,color=NAVY,fontWeight=600).encode(x='Taux:Q',text=alt.Text('Taux:Q',format='.0%'))
            rule=alt.Chart(pd.DataFrame({'x':[1]})).mark_rule(color=NAVY,strokeDash=[4,4]).encode(x='x:Q')
            st.altair_chart((bars+labels+rule).properties(height=max(220,len(ch)*32)),width='stretch')
            html(f'<div class="loadkey"><div><b style="color:#b77916">{len(under):02}</b> Sous-chargés<br><small>&lt; {p["Seuil_sous_charge_pct"]:g} %</small></div><div><b style="color:#07866D">{good:02}</b> Bien chargés<br><small>{p["Seuil_sous_charge_pct"]:g}–100 %</small></div><div><b style="color:#D83F59">{len(overload):02}</b> Surchargés<br><small>&gt; 100 %</small></div></div>')
    with b:
        with st.container(border=True):
            html(f'<div class="panelhead"><span>02 / WORK CONTENT</span><h3>Yamazumi <small>· {res["takt"]:.1f} s / takt</small></h3></div>')
            st.altair_chart(yamazumi(m,res,height=max(270,len(ch)*32)),width='stretch')
    with st.container(border=True):
        html('<div class="panelhead"><span>03 / LINE MAP</span><h3>Cartographie des postes</h3></div>')
        tiles=[]
        for r in ch.itertuples():
            color=STATUS_COL[r.Statut]
            tiles.append(f'<div class="station" style="--status:{color}"><div class="stationcode">{escape(str(r.Poste))}<span>{r.Taux:.0%}</span></div><div class="stationname">{escape(str(r.Designation))}</div><div class="stationtrack"><i style="width:{min(100,r.Taux*100):.1f}%"></i></div><small>{r.Charge_op_s:.1f} s · {r.Statut}</small></div>')
        html('<div class="stationgrid">'+''.join(tiles)+'</div>')
    a,b=st.columns([1,1.4])
    with a:
        with st.container(border=True):
            section('Dimensionnement des remplacements')
            html(f'<div class="formula">Besoin moyen : <b>{need}</b> · ⌈{pv["n_post"]} × {ab:g} %⌉<br>Historique : {pv["by_hist"]} à {p["Couverture_absences_pct"]:g} % ({pv["days"]} jours).<br>Besoin à planifier, sans réserve supposée.</div>')
    with b:
        with st.container(border=True):
            section('Polyvalence · candidats à planifier')
            st.dataframe(candidate_table(m),hide_index=True,width='stretch',height=220)
    st.download_button('Exporter les indicateurs',to_excel({'Charge':ch,'Candidats':candidate_table(m)}),'Tableau_de_bord.xlsx')


st.markdown("""<style>
.block-container{max-width:1700px!important;padding:2.7rem 2.1rem 2rem!important}
[data-testid="stSidebar"]{background:linear-gradient(160deg,#09264d,#064784);border-right:0}
[data-testid="stSidebar"] [data-testid="stSidebarNav"] a{color:white!important;border-radius:9px;margin:4px 9px;padding:12px}
[data-testid="stSidebar"] [data-testid="stSidebarNav"] a span{color:white!important;font-weight:600}
[data-testid="stSidebar"] [aria-current="page"]{background:#2169af!important}
[data-testid="stHeader"]{background:#fff!important;border-bottom:1px solid #dce5f0!important}
[data-testid="stHeader"] svg{fill:#17477c!important}
.stApp{background:linear-gradient(135deg,#f7faff,#eaf0f8)}
.kpi{border-radius:12px;min-height:105px;box-shadow:0 5px 18px #0b23410b}.kpi .v{font-size:2rem}
.ph h1{font-size:1.85rem;color:#09264d}.ph .k{letter-spacing:.14em}.ph{margin-bottom:.6rem}
.workflow{display:flex;gap:10px;margin:8px 0 20px;flex-wrap:wrap}.workflow div{flex:1;background:#fff;border:1px solid #d8e4f2;border-radius:30px;padding:12px 16px;font-weight:600;color:#365675}.workflow b{margin-right:8px}.workflow .active{background:#084886;color:white;border-color:#084886}
.thresholds{display:flex;gap:7px;flex-wrap:wrap;margin:5px 0}.smallnote{font-size:.8rem;color:#526782;margin:6px 0 10px}
[data-testid="stNumberInput"] input,[data-testid="stTextInput"] input{background:white;color:#09264d;font-weight:600}
[data-testid="stVerticalBlockBorderWrapper"]{box-shadow:0 5px 20px #123b6410}
</style>""",unsafe_allow_html=True)
st.markdown('<div style="display:flex;align-items:center;justify-content:space-between;background:white;border-bottom:1px solid #dce6f2;padding:8px 18px;margin:0 0 8px;border-radius:12px"><img style="width:105px;max-width:100%" src="data:image/png;base64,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"/><span style="font-size:12px;letter-spacing:.18em;color:#526782;font-weight:700">MANUFACTURING SYSTEMS &nbsp; / &nbsp; BERCHID</span></div>',unsafe_allow_html=True)

st.markdown('\n<style>\n[data-testid="stAppViewContainer"], [data-testid="stMain"]{background:#edf2f8!important}\n.block-container{max-width:1700px!important;padding:1.6rem 2.4rem 3rem!important}\n[data-testid="stHeader"]{background:#fff!important}\n[data-testid="stVerticalBlockBorderWrapper"]{background:#fff!important;border:1px solid #dce5f0!important;border-radius:18px!important;box-shadow:0 8px 28px #183a6810!important}\n.commandhero{display:flex;align-items:center;justify-content:space-between;gap:30px;overflow:hidden;position:relative;padding:30px 36px;border-radius:22px;background:radial-gradient(ellipse at 95% 0%,#1966ae 0%,transparent 55%),linear-gradient(125deg,#07182f,#0a3666);color:#fff;box-shadow:0 14px 32px #0a29482b;min-height:190px}\n.commandhero:before{content:\'\';position:absolute;inset:0;background:repeating-linear-gradient(120deg,transparent 0 45px,#8dbdf30b 46px 47px);pointer-events:none}\n.hero-copy,.hero-score{position:relative}.eyebrow{font-size:10px;letter-spacing:.19em;font-weight:700;color:#a7c9ef}.commandhero h1{font-size:clamp(32px,4vw,56px);line-height:1.05;color:white;margin:8px 0;font-weight:800;letter-spacing:-.045em}.commandhero h1 span{color:#68d7ff}.commandhero p{color:#d8e7fb;margin:4px 0;font-size:14px}.projectref{color:#a7c9ef;font-size:12px}.hero-score{display:flex;align-items:center;gap:22px}.ring{height:132px;width:132px;border-radius:50%;background:conic-gradient(#79d8ff var(--progress),#ffffff20 0);padding:8px;display:grid;place-items:center;flex:none}.ring>div{background:#103b68;width:100%;height:100%;border-radius:50%;display:flex;align-items:center;justify-content:center;flex-direction:column}.ring strong{font-size:32px;color:#fff}.ring small{font-size:9px;letter-spacing:.1em;color:#b5d4f5}.targetnum{font-size:24px;color:white;white-space:nowrap}\n.metricdeck{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin:4px 0}.metriclux{background:#fff;border:1px solid #dce5f0;border-radius:17px;padding:18px 20px;position:relative;box-shadow:0 6px 18px #173b6410;overflow:hidden}.metriclux:nth-child(3){background:linear-gradient(145deg,#e0efff,#f8fbff);border-color:#bbd8f5}.metricindex{position:absolute;right:14px;top:12px;color:#a0b3ca;font-size:12px;font-weight:700}.metriclabel{font-size:10px;font-weight:800;letter-spacing:.13em;color:#526b87}.metricnumber{font-size:36px;line-height:1.3;font-weight:800;letter-spacing:-.045em;color:#09264d}.metricnumber small{font-size:13px;margin-left:6px;letter-spacing:0;color:#69809b}.metriccaption{font-size:12px;color:#526b87}.decisionstrip{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;background:#102d50;border-radius:13px;padding:13px 20px;color:#fff}.decisionstrip div{border-right:1px solid #ffffff20;padding-right:10px}.decisionstrip div:last-child{border:0}.decisionstrip span{display:block;font-size:9px;letter-spacing:.10em;color:#a9c4e2;font-weight:700}.decisionstrip b{display:block;font-size:15px;color:white;margin-top:3px}.panelhead span{font-size:10px;font-weight:800;color:#4475a8;letter-spacing:.15em}.panelhead h3{color:#102d50;font-size:21px;font-weight:750;margin:0;padding:3px 0 9px;letter-spacing:-.03em}.panelhead small{font-size:12px;color:#607995;font-weight:500}.loadkey{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;border-top:1px solid #e3ebf4;padding-top:12px;font-size:11px;color:#334e6b}.loadkey b{font-size:19px;margin-right:4px}.loadkey small{color:#637a95}.stationgrid{display:grid;grid-template-columns:repeat(auto-fit,minmax(145px,1fr));gap:10px}.station{background:#f5f8fc;border:1px solid #e1e9f3;border-top:3px solid var(--status);padding:12px;border-radius:12px}.stationcode{font-size:16px;font-weight:800;color:#12345a;display:flex;justify-content:space-between;gap:6px}.stationcode span{color:var(--status)}.stationname{font-size:12px;min-height:36px;color:#49627d;margin:5px 0}.stationtrack{height:5px;border-radius:8px;background:#dfe7f1;overflow:hidden;margin:8px 0}.stationtrack i{display:block;height:100%;background:var(--status)}.station small{font-size:10px;color:#526b87}\n@media(max-width:850px){.commandhero{flex-direction:column;align-items:flex-start;padding:22px}.metricdeck,.decisionstrip{grid-template-columns:repeat(2,1fr)}.block-container{padding:1rem!important}}\n</style>\n', unsafe_allow_html=True)
st.markdown("""<style>
[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:radial-gradient(ellipse at top right,#dbe9fa 0,transparent 45%),#f3f6fb!important}
.block-container{padding-top:3.8rem!important;max-width:1650px!important}
.atlasdeck{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:14px;margin:8px 0 15px}
.atlascard{position:relative;overflow:hidden;background:linear-gradient(155deg,#fff 65%,#eaf1fa);border:1px solid #dbe5f0;border-top:3px solid var(--accent);border-radius:17px;padding:19px 17px 16px;box-shadow:0 8px 22px #0b23410b;min-height:132px;transition:transform .2s,box-shadow .2s}
.atlascard:hover{transform:translateY(-3px);box-shadow:0 14px 30px #0b234120}
.atlasicon{position:absolute;right:13px;top:13px;width:43px;height:43px;border-radius:13px;background:color-mix(in srgb,var(--accent) 10%,white);display:grid;place-items:center}.atlasicon svg{width:25px;height:25px}
.atlaslabel{font-size:12px;color:#4b607c;font-weight:700;max-width:75%;min-height:30px}.atlasvalue{font-size:clamp(23px,2.7vw,38px);font-weight:800;color:#09264d;line-height:1.15;letter-spacing:-.05em}.atlasvalue small{font-size:12px;letter-spacing:0;margin-left:5px;color:#60738b}.atlassub{font-size:11px;color:#60738b;margin-top:9px}
.decisionhero{padding:24px;border-radius:18px;background:radial-gradient(ellipse at top right,#176eb4,transparent 70%),#09264d;color:white;display:flex;flex-direction:column;gap:8px}.decisionhero small{color:#b9d9f7;letter-spacing:.12em;font-size:10px}.decisionhero strong{font-size:40px;line-height:1.1}.decisionhero span{font-size:12px;color:#d8e8fa}
@media(max-width:900px){.atlasdeck{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:480px){.atlasdeck{grid-template-columns:1fr}}
</style>""",unsafe_allow_html=True)

st.markdown('\n<style>\n:root{--paper:#f4f7fb;--ink:#102e50;--accent-blue:#0057a4;--border-soft:#dde7f0}\n[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:radial-gradient(ellipse at 96% 4%,#dceaf8 0%,transparent 34%),radial-gradient(ellipse at 0% 72%,#e8f1fa 0%,transparent 30%),#f5f8fc!important;color:#102e50}\n.block-container{max-width:1540px!important;padding:3.4rem 2.6rem 2.8rem!important}\n[data-testid="stHeader"]{background:rgba(255,255,255,.97)!important;border-bottom:1px solid #e2eaf3!important}\n[data-testid="stVerticalBlockBorderWrapper"],[data-testid="stVerticalBlockBorderWrapper"]>div{border-color:#dce6f0!important;border-radius:20px!important}\n[data-testid="stVerticalBlockBorderWrapper"]{background:rgba(255,255,255,.98)!important;box-shadow:0 5px 22px #193d6310!important}\n.commandhero{min-height:188px;padding:28px 34px!important;border-radius:24px!important;background:linear-gradient(115deg,#0a2545 0%,#124e81 70%,#216fa7 100%)!important;box-shadow:0 13px 28px #113a6824!important;border:1px solid #ffffff20;isolation:isolate}\n.commandhero:before{background:radial-gradient(circle at 80% 8%,#d1eaff20,transparent 45%)!important}\n.harness-art{position:absolute;right:4%;bottom:-12%;width:55%;height:115%;pointer-events:none;z-index:-1;opacity:.66}\n.hero-copy,.hero-score{z-index:1}.commandhero h1{font-size:clamp(30px,3.4vw,48px)!important;letter-spacing:-.035em!important;font-weight:750!important}.commandhero h1 span{color:#99d8ff!important}\n.hero-score{padding:12px 18px;border-radius:20px;background:#092b4d65;border:1px solid #c4e7ff30;backdrop-filter:blur(8px)}\n.ring{width:110px!important;height:110px!important;padding:6px!important;background:conic-gradient(#a9dfff var(--progress),#c7ddf12b 0)!important}.ring>div{background:#123d61!important}.ring strong{font-size:29px!important}\n.atlasdeck{gap:13px!important;margin:12px 0 15px!important}\n.atlascard{min-height:125px!important;padding:17px 18px!important;border:1px solid #dbe6f0!important;border-top:1px solid #dbe6f0!important;border-radius:19px!important;background:#fff!important;box-shadow:0 5px 17px #173b640a!important;isolation:isolate}\n.atlascard:before{content:"";position:absolute;left:17px;top:0;width:37px;height:3px;background:var(--accent);border-radius:0 0 4px 4px}\n.atlascard:after{content:"";position:absolute;z-index:-1;right:-31px;bottom:-52px;width:125px;height:125px;border:1px solid #dce9f6;border-radius:50%;box-shadow:0 0 0 10px #eef4fa,0 0 0 11px #e0ebf5,0 0 0 21px #f6f9fc;opacity:.65;pointer-events:none}\n.atlascard:hover{transform:translateY(-2px)!important;box-shadow:0 9px 24px #163b6217!important}\n.atlasicon{width:39px!important;height:39px!important;border-radius:12px!important;right:14px!important;top:14px!important;border:1px solid color-mix(in srgb,var(--accent) 12%,white);background:color-mix(in srgb,var(--accent) 8%,white)!important}.atlasicon svg{width:22px!important;height:22px!important}\n.atlaslabel{font-size:12px!important;font-weight:650!important;color:#51677e!important;min-height:27px!important}.atlasvalue{font-size:clamp(23px,2.5vw,35px)!important;letter-spacing:-.035em!important;font-weight:750!important}.atlassub{font-size:11px!important;line-height:1.4;max-width:90%}\n.panelhead{padding:4px 0 10px!important;position:relative}.panelhead span{color:#537a9e!important;font-size:10px!important;letter-spacing:.13em!important}.panelhead h3{font-weight:700!important;color:#173b60!important;letter-spacing:-.02em!important}.panelhead:after{content:"";display:block;height:1px;margin-top:9px;background:linear-gradient(90deg,#b9d6ef,transparent 78%)}\n.decisionstrip{background:#e9f2fa!important;border:1px solid #d4e3f1!important;border-radius:16px!important;box-shadow:none!important}.decisionstrip b{color:#183e64!important}.decisionstrip span{color:#547390!important}\n.station{border-radius:15px!important;box-shadow:none!important;background:linear-gradient(160deg,#fff,#f3f8fc)!important}.stationtrack{height:6px!important;border-radius:10px!important}.stationtrack i{border-radius:10px!important}\n.decisionhero{background:linear-gradient(120deg,#123b60,#276b9e)!important;border-radius:20px!important;position:relative;overflow:hidden}.decisionhero:after{content:"";position:absolute;right:-30px;bottom:-65px;width:180px;height:180px;border-radius:50%;border:1px solid #ffffff35;box-shadow:0 0 0 15px #ffffff09,0 0 0 30px #ffffff07;pointer-events:none}\n.ph h1{font-weight:750!important;letter-spacing:-.035em!important}.workflow div{border-radius:13px!important}.workflow .active{background:#165a90!important}\n.stButton button,.stDownloadButton button{border-radius:11px!important;font-weight:600!important;transition:background .15s,border-color .15s}\n@media(max-width:900px){.block-container{padding:3rem 1rem 2rem!important}.commandhero{flex-wrap:wrap!important;padding:20px!important}.harness-art{width:95%;opacity:.35}.hero-score{width:100%;justify-content:flex-start}.atlasdeck{grid-template-columns:repeat(2,minmax(0,1fr))!important}}\n@media(max-width:480px){.atlasdeck{grid-template-columns:1fr!important}.hero-score{flex-wrap:wrap}.commandhero h1{font-size:32px!important}}\n@media(prefers-reduced-motion:reduce){*,*:before,*:after{animation:none!important;transition:none!important}}\n</style>\n', unsafe_allow_html=True)

st.markdown('<style>\n:root{--royal:#101F50;--electric:#345DE0;--aqua:#00AFC1;--gold:#E5BB75}\n[data-testid="stAppViewContainer"],[data-testid="stMain"]{background:radial-gradient(ellipse at 92% 0%,#DAE5FF 0,transparent 36%),radial-gradient(ellipse at 0% 75%,#DDF4F5 0,transparent 35%),#F5F7FD!important;color:#101F50}\n[data-testid="stHeader"]{background:#fff!important;border-bottom:1px solid #DEE5F5!important}\n[data-testid="stHeader"] a *,[data-testid="stHeader"] button *,[data-testid="stHeader"] span{color:#101F50!important}\n[data-testid="stHeader"] a[aria-current="page"]{background:#101F50!important}\n[data-testid="stHeader"] a[aria-current="page"] *{color:white!important}\n.commandhero{background:radial-gradient(ellipse at 85% 0%,#345DE0 0,transparent 60%),linear-gradient(115deg,#0A1539,#142B70 65%,#176A91)!important;border:1px solid #486AC0!important;box-shadow:0 16px 34px #101F5030!important}\n.commandhero:before{background:radial-gradient(circle at 70% 5%,#79DFF333,transparent 50%),repeating-linear-gradient(125deg,transparent 0 42px,#ffffff0b 43px 44px)!important}\n.commandhero h1 span{color:#6EE7E7!important}.harness-art{opacity:.85!important;filter:drop-shadow(0 0 5px #64E8E8)}\n.hero-score{background:#0A153980!important;border:1px solid #A5C6FF55!important}.ring{background:conic-gradient(#6EE7E7 var(--progress),#ffffff24 0)!important}.ring>div{background:#132758!important}\n.atlascard{background:linear-gradient(145deg,#fff 55%,#EEF3FF)!important;border-color:#DAE3F6!important;box-shadow:0 6px 20px #101F5010!important}\n.atlascard:before{width:52px!important;background:linear-gradient(90deg,var(--accent),color-mix(in srgb,var(--accent) 55%,white))!important}\n.atlascard:after{border-color:#C8D8FC!important;box-shadow:0 0 0 10px #E5EDFF,0 0 0 11px #D6E3FF,0 0 0 21px #F0F5FF!important}\n.atlascard:hover{transform:translateY(-4px)!important;box-shadow:0 12px 26px #294FC528!important;border-color:#A9BDF0!important}\n.atlasvalue{color:#101F50!important}.atlaslabel{color:#40547A!important}\n.atlasicon{background:color-mix(in srgb,var(--accent) 13%,white)!important}\n.panelhead h3,.ph h1{color:#101F50!important}.panelhead span{color:#294FC5!important}.panelhead:after{background:linear-gradient(90deg,#345DE0,#00AFC1,#E5BB75,transparent 90%)!important}\n.decisionstrip{background:linear-gradient(105deg,#101F50,#243D84)!important;border:1px solid #34539A!important;box-shadow:0 8px 18px #101F5020!important}.decisionstrip b{color:#FFFFFF!important}.decisionstrip span{color:#C6DAFF!important}\n.decisionhero{background:radial-gradient(ellipse at top right,#2C62C7,transparent 75%),#101F50!important}\n.station{background:linear-gradient(150deg,#fff,#EDF3FF)!important;border-color:#DCE5F5}.stationcode{color:#101F50!important}\n.workflow .active,button[kind="primary"]{background:#294FC5!important;border-color:#294FC5!important;color:#fff!important}\nbutton[kind="primary"]:hover{background:#101F50!important}.stTabs [data-testid="stTab"][aria-selected="true"]{background:#101F50!important}\n[data-testid="stVerticalBlockBorderWrapper"]{border-color:#DCE5F5!important;box-shadow:0 7px 22px #101F500C!important}\n@media(prefers-reduced-motion:reduce){*,*:before,*:after{animation:none!important;transition:none!important}}\n</style>', unsafe_allow_html=True)

PG = {
"dash":st.Page(page_dash,title="Tableau de bord",default=True),
"data":st.Page(page_data,title="Données",url_path="donnees"),
"cap":st.Page(page_cap,title="Capacité",url_path="capacite"),
"cl":st.Page(page_cl,title="Charge des postes",url_path="charge"),
"rep":st.Page(page_rep,title="Affectation & polyvalence",url_path="affectation"),
"rout":st.Page(page_rout,title="Routines",url_path="routines"),
}
st.navigation(list(PG.values()),position="top").run()
