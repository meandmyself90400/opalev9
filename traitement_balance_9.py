"""
Application Comptable
=====================
Interface graphique à trois onglets :
  1. Balance Agée        – colorisation par ancienneté, export Excel + PDF verrouillé
  2. Pièces à rapprocher – tiers ayant simultanément un Solde débit ET un Solde crédit,
                           option par compte ou tous comptes confondus
  3. Synthèse Op@le      – synthèse budgétaire par activité / domaine / service,
                           avec surlignade des subventions (fichier subventions.xlsx)

Usage : python application_comptable.py
"""

import os, sys, subprocess, threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
from datetime import date, datetime
from dateutil.relativedelta import relativedelta
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors as rl_colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import mm
from reportlab.platypus import (SimpleDocTemplate, Table, TableStyle,
                                 Paragraph, Spacer, HRFlowable)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from pypdf import PdfReader, PdfWriter

# ═══════════════════════════════════════════════════════════════════════════════
#  CONSTANTES PARTAGÉES
# ═══════════════════════════════════════════════════════════════════════════════

HEADER_MARKERS = {"Montant débit", "Montant crédit", "Solde débit", "Solde crédit"}

COLS_BALANCE = [
    "Compte", "Tiers principal", "Libellé Tiers Principal",
    "Solde débit", "Solde crédit", "Montant débit", "Montant crédit",
    "Référence", "Libellé", "Comptable", "Echéance",
    "Tiers associé", "Libellé Tiers Associé", "Dom tiers associé", "Niveau",
]

COLS_RAPPROCH = [
    "Compte", "Tiers principal", "Libellé Tiers Principal",
    "Tiers associé", "Libellé Tiers Associé",
    "Référence", "Libellé", "Comptable", "Echéance",
    "Solde débit", "Solde crédit", "Montant débit", "Montant crédit",
]

MONEY_COLS = {"Solde débit", "Solde crédit", "Montant débit", "Montant crédit"}
DATE_COLS  = {"Comptable", "Echéance"}

# Palette couleurs Balance Agée
BA_COLORS = {
    "jaune":  {"bg": "FFFF00", "fg": "000000"},
    "orange": {"bg": "FF8C00", "fg": "000000"},
    "rouge":  {"bg": "FF0000", "fg": "000000"},
    "noir":   {"bg": "000000", "fg": "FFFFFF"},
    "blanc":  {"bg": "FFFFFF", "fg": "000000"},
    "header": {"bg": "1F4E79", "fg": "FFFFFF"},
}

# Palette couleurs Rapprochement
RAP_COLORS = {
    "header_group": {"bg": "D0D8E4", "fg": "000000"},   # gris-bleu : ligne groupe
    "debit":        {"bg": "DDEEFF", "fg": "000000"},   # bleu clair : ligne débit
    "credit":       {"bg": "DDFFDD", "fg": "000000"},   # vert clair : ligne crédit
    "total_debit":  {"bg": "AACCEE", "fg": "000000"},   # bleu moyen : total débit
    "total_credit": {"bg": "AAEEBB", "fg": "000000"},   # vert moyen : total crédit
    "header":       {"bg": "1F4E79", "fg": "FFFFFF"},
}

# Équivalents ReportLab
def _rl(hex6):
    r, g, b = int(hex6[0:2],16)/255, int(hex6[2:4],16)/255, int(hex6[4:6],16)/255
    return rl_colors.Color(r, g, b)

RL_BA  = {k: _rl(v["bg"]) for k, v in BA_COLORS.items()}
RL_RAP = {k: _rl(v["bg"]) for k, v in RAP_COLORS.items()}
RL_FG  = {"000000": rl_colors.black, "FFFFFF": rl_colors.white}

# ═══════════════════════════════════════════════════════════════════════════════
#  FONCTIONS UTILITAIRES PARTAGÉES
# ═══════════════════════════════════════════════════════════════════════════════

def find_header_row(filepath, sheet_name):
    raw = pd.read_excel(filepath, sheet_name=sheet_name, header=None, dtype=str)
    for i, row in raw.iterrows():
        vals = set(str(v).strip() for v in row if pd.notna(v))
        if HEADER_MARKERS.issubset(vals):
            return i
    raise ValueError("Ligne d'en-tête introuvable (marqueurs : Montant/Solde débit/crédit)")

def load_dataframe(filepath, sheet_name=None):
    xl    = pd.ExcelFile(filepath)
    sheet = sheet_name or xl.sheet_names[0]
    hrow  = find_header_row(filepath, sheet)
    df    = pd.read_excel(filepath, sheet_name=sheet, header=hrow, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    df.dropna(how="all", inplace=True)
    df.reset_index(drop=True, inplace=True)
    return df, sheet

def parse_date(val):
    try:
        if val is None or pd.isna(val): return None
    except Exception: pass
    if isinstance(val, (datetime, pd.Timestamp)): return val.date()
    if isinstance(val, date): return val
    s = str(val).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"):
        try: return datetime.strptime(s, fmt).date()
        except ValueError: continue
    return None

def fmt_date(d):   return d.strftime("%d/%m/%Y") if d else ""
def fmt_money(val):
    try:
        f = float(str(val).replace(",", ".").replace(" ", ""))
        return f"{f:,.2f} €".replace(",", "\u202f")
    except Exception: return str(val) if val else ""

def to_float(val):
    try: return float(str(val).replace(",", ".").replace(" ", ""))
    except Exception: return 0.0

def thin_border(color="CCCCCC"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def thick_bottom(color="888888"):
    return Border(bottom=Side(style="medium", color=color))

def apply_cell(cell, val, col_name, color_dict=None, font_size=9):
    # Les colonnes "tiers" sont toujours stockées en texte pur
    is_tiers = "tiers" in col_name.lower()
    if is_tiers and val is not None and val != "":
        val = str(val).strip()
    cell.value = val
    if color_dict:
        cell.fill = PatternFill("solid", fgColor=color_dict["bg"])
        cell.font = Font(name="Arial", color=color_dict["fg"], size=font_size)
    else:
        cell.font = Font(name="Arial", size=font_size)
    if is_tiers:
        cell.number_format = "@"          # format Texte dans Excel
    elif col_name in MONEY_COLS and val is not None and val != "":
        cell.number_format = '#,##0.00 €'
    elif col_name in DATE_COLS and isinstance(val, date):
        cell.number_format = "DD/MM/YYYY"
    cell.alignment = Alignment(
        horizontal="right" if col_name in MONEY_COLS else "left",
        vertical="center")
    cell.border = thin_border()

def open_file(path):
    if sys.platform.startswith("win"):   os.startfile(path)
    elif sys.platform == "darwin":        subprocess.Popen(["open", path])
    else:                                 subprocess.Popen(["xdg-open", path])

def lock_pdf(tmp_path, out_path):
    reader = PdfReader(tmp_path)
    writer = PdfWriter()
    for p in reader.pages: writer.add_page(p)
    writer.encrypt(user_password="", owner_password="COMPTA_LOCK",
                   use_128bit=True, permissions_flag=4)
    with open(out_path, "wb") as f: writer.write(f)
    os.remove(tmp_path)

# ═══════════════════════════════════════════════════════════════════════════════
#  ONGLET 1 – BALANCE AGÉE
# ═══════════════════════════════════════════════════════════════════════════════

def get_ba_color(d, today):
    if d is None: return None
    if d < today - relativedelta(months=36): return BA_COLORS["noir"]
    if d < today - relativedelta(months=12): return BA_COLORS["rouge"]
    if d < today - relativedelta(months=6):  return BA_COLORS["orange"]
    if d < today - relativedelta(months=3):  return BA_COLORS["jaune"]
    return BA_COLORS["blanc"]   # < 3 mois : fond blanc

def run_balance_agee(filepaths, outdir, do_pdf, nom_pdf, date_pdf, log):
    today  = date.today()
    suffix = today.strftime("%Y%m%d")
    xlsx_out = os.path.join(outdir, f"balance_agee_{suffix}.xlsx")
    pdf_out  = os.path.join(outdir, f"balance_agee_{suffix}.pdf")

    # Chargement et concaténation des fichiers
    frames = []
    for fp in filepaths:
        log(f"Chargement : {os.path.basename(fp)}…")
        df_i, sheet = load_dataframe(fp)
        log(f"  Onglet : {sheet} — {len(df_i)} lignes")
        frames.append(df_i)
    df = pd.concat(frames, ignore_index=True) if len(frames) > 1 else frames[0]
    if len(frames) > 1:
        log(f"  Total après fusion : {len(df)} lignes")

    available = [c for c in COLS_BALANCE if c in df.columns]
    missing   = [c for c in COLS_BALANCE if c not in df.columns]
    if missing: log(f"  [AVERT.] Colonnes absentes : {missing}")

    df = df[available].copy()
    df.dropna(how="all", inplace=True)
    df.reset_index(drop=True, inplace=True)

    comptable_dates = [parse_date(v) for v in df["Comptable"]] if "Comptable" in df.columns \
                      else [None] * len(df)

    # Filtre : on exclut uniquement les lignes sans date
    mask = [d is not None for d in comptable_dates]
    df   = df[mask].reset_index(drop=True)
    comptable_dates = [d for d, k in zip(comptable_dates, mask) if k]
    log(f"  {len(df)} lignes conservées (dates présentes)")

    sort_order = sorted(range(len(comptable_dates)),
                        key=lambda i: comptable_dates[i] or date.min)
    df = df.iloc[sort_order].reset_index(drop=True)
    comptable_dates = [comptable_dates[i] for i in sort_order]

    # ── Excel ──
    log("Génération Excel…")
    _ba_excel(df, available, comptable_dates, today, xlsx_out)
    log(f"  ✔ {xlsx_out}")
    open_file(xlsx_out)

    # ── PDF ──
    if do_pdf:
        log("Génération PDF verrouillé…")
        _ba_pdf(df, available, comptable_dates, today, pdf_out, nom_pdf, date_pdf)
        log(f"  ✔ {pdf_out}")

    log("✅ Balance Agée terminée.")

def _ba_excel(df, available, comptable_dates, today, out_path):
    wb = Workbook(); ws = wb.active; ws.title = "Balance agée"
    hf = PatternFill("solid", fgColor=BA_COLORS["header"]["bg"])
    hfont = Font(name="Arial", bold=True, color=BA_COLORS["header"]["fg"], size=10)

    for ci, col in enumerate(available, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.fill = hf; c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border()
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"

    for ri, (_, row) in enumerate(df.iterrows(), 2):
        color = get_ba_color(comptable_dates[ri - 2], today)
        for ci, col in enumerate(available, 1):
            raw = row[col]
            if col in MONEY_COLS:
                try:    val = float(str(raw).replace(",", ".").replace(" ", ""))
                except: val = None
            elif col in DATE_COLS: val = parse_date(raw)
            else: val = None if (isinstance(raw, float) and pd.isna(raw)) else str(raw).strip()
            apply_cell(ws.cell(row=ri, column=ci), val, col, color_dict=color)

    col_widths = {
        "Compte":12,"Tiers principal":16,"Libellé Tiers Principal":28,
        "Solde débit":14,"Solde crédit":14,"Montant débit":14,"Montant crédit":14,
        "Référence":14,"Libellé":30,"Comptable":12,"Echéance":12,
        "Tiers associé":16,"Libellé Tiers Associé":26,"Dom tiers associé":20,"Niveau":10,
    }
    for ci, col in enumerate(available, 1):
        ws.column_dimensions[get_column_letter(ci)].width = col_widths.get(col, 16)

    # Légende
    lws = wb.create_sheet("Légende")
    for ri, (col, label, desc) in enumerate([
        (BA_COLORS["header"],"Couleur","Signification"),
        (BA_COLORS["jaune"], "Jaune",  "< 3 mois"),
        (BA_COLORS["orange"],"Orange", "< 6 mois"),
        (BA_COLORS["rouge"], "Rouge",  "< 12 mois"),
        (BA_COLORS["noir"],  "Noir/blanc","< 36 mois"),
    ], 1):
        for ci, txt in enumerate([label, desc], 1):
            cell = lws.cell(row=ri, column=ci, value=txt)
            cell.fill = PatternFill("solid", fgColor=col["bg"])
            cell.font = Font(name="Arial", color=col["fg"], bold=(ri==1), size=10)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border()
    lws.column_dimensions["A"].width = 18; lws.column_dimensions["B"].width = 30
    wb.save(out_path)

def _ba_pdf(df, available, comptable_dates, today, out_path, nom_ed, date_ed):
    tmp = out_path + ".tmp.pdf"
    doc = SimpleDocTemplate(tmp, pagesize=landscape(A4),
                            leftMargin=10*mm, rightMargin=10*mm,
                            topMargin=15*mm, bottomMargin=15*mm)
    styles = getSampleStyleSheet()
    S = lambda name, **kw: ParagraphStyle(name, parent=styles["Normal"], **kw)
    title_s = S("t", fontSize=13, fontName="Helvetica-Bold", spaceAfter=3)
    meta_s  = S("m", fontSize=8,  spaceAfter=6, textColor=rl_colors.grey)
    cell_s  = S("c", fontSize=6.5, leading=8)

    story = [
        Paragraph("Balance Agée", title_s),
        Paragraph(f"Édité par : <b>{nom_ed}</b> &nbsp;|&nbsp; "
                  f"Date : <b>{date_ed}</b> &nbsp;|&nbsp; "
                  f"Généré le : <b>{today.strftime('%d/%m/%Y')}</b>", meta_s),
        Spacer(1, 3*mm),
    ]
    tdata = [[Paragraph(f"<b>{c}</b>", cell_s) for c in available]]
    for i, (_, row) in enumerate(df.iterrows()):
        cells = []
        for col in available:
            raw = row[col]
            txt = fmt_money(raw) if col in MONEY_COLS else \
                  fmt_date(parse_date(raw)) if col in DATE_COLS else \
                  ("" if (isinstance(raw, float) and pd.isna(raw)) else str(raw).strip())
            cells.append(Paragraph(txt, cell_s))
        tdata.append(cells)

    pw = landscape(A4)[0] - 20*mm
    rw = {"Compte":6,"Tiers principal":8,"Libellé Tiers Principal":13,
          "Solde débit":7,"Solde crédit":7,"Montant débit":7,"Montant crédit":7,
          "Référence":7,"Libellé":14,"Comptable":7,"Echéance":7,
          "Tiers associé":8,"Libellé Tiers Associé":12,"Dom tiers associé":10,"Niveau":5}
    tp = sum(rw.get(c, 7) for c in available)
    cw = [pw * rw.get(c, 7) / tp for c in available]

    tbl = Table(tdata, colWidths=cw, repeatRows=1)
    ts  = [
        ("BACKGROUND",(0,0),(-1,0), RL_BA["header"]),
        ("TEXTCOLOR", (0,0),(-1,0), rl_colors.white),
        ("FONTNAME",  (0,0),(-1,0), "Helvetica-Bold"),
        ("FONTSIZE",  (0,0),(-1,-1), 6.5),
        ("VALIGN",    (0,0),(-1,-1), "MIDDLE"),
        ("ALIGN",     (0,0),(-1, 0), "CENTER"),
        ("ROWBACKGROUNDS",(0,1),(-1,-1),[rl_colors.white, rl_colors.Color(.97,.97,.97)]),
        ("GRID",(0,0),(-1,-1), 0.3, rl_colors.Color(.8,.8,.8)),
        ("TOPPADDING",   (0,0),(-1,-1), 2),
        ("BOTTOMPADDING",(0,0),(-1,-1), 2),
    ]
    for i, d in enumerate(comptable_dates, 1):
        col = get_ba_color(d, today)
        if col:
            ts += [("BACKGROUND",(0,i),(-1,i), _rl(col["bg"])),
                   ("TEXTCOLOR", (0,i),(-1,i), _rl(col["fg"]))]
    for ci, col in enumerate(available):
        if col in MONEY_COLS:
            ts.append(("ALIGN",(ci,1),(ci,-1),"RIGHT"))
    tbl.setStyle(TableStyle(ts)); story.append(tbl)
    doc.build(story)
    lock_pdf(tmp, out_path)


# ═══════════════════════════════════════════════════════════════════════════════
#  ONGLET 2 – PIÈCES À RAPPROCHER
# ═══════════════════════════════════════════════════════════════════════════════

def run_rapprochement(filepaths, outdir, par_compte, log):
    today  = date.today()
    suffix = today.strftime("%Y%m%d")
    mode   = "par_compte" if par_compte else "tous_comptes"
    xlsx_out = os.path.join(outdir, f"rapprochement_{mode}_{suffix}.xlsx")
    pdf_out  = os.path.join(outdir, f"rapprochement_{mode}_{suffix}.pdf")

    # Chargement et concaténation des fichiers
    frames = []
    for fp in filepaths:
        log(f"Chargement : {os.path.basename(fp)}…")
        df_i, sheet = load_dataframe(fp)
        log(f"  Onglet : {sheet} — {len(df_i)} lignes")
        frames.append(df_i)
    df = pd.concat(frames, ignore_index=True) if len(frames) > 1 else frames[0]
    if len(frames) > 1:
        log(f"  Total après fusion : {len(df)} lignes")

    available = [c for c in COLS_RAPPROCH if c in df.columns]
    df = df[available].copy()
    df.dropna(how="all", inplace=True)
    df.reset_index(drop=True, inplace=True)

    # Conversion numérique des soldes
    for col in ["Solde débit", "Solde crédit"]:
        if col in df.columns:
            df[f"__{col}"] = df[col].apply(to_float)
        else:
            df[f"__{col}"] = 0.0

    # Clé de groupement
    group_key = (["Compte", "Tiers principal"] if par_compte else ["Tiers principal"])
    group_key_present = [c for c in group_key if c in df.columns]

    log(f"  Mode : {'par compte' if par_compte else 'tous comptes confondus'}")

    # Identification des groupes avec à la fois un Solde débit et un Solde crédit non nuls
    groups = []
    for key_vals, grp in df.groupby(group_key_present, sort=True, dropna=False):
        has_d = (grp["__Solde débit"]  > 0).any()
        has_c = (grp["__Solde crédit"] > 0).any()
        if has_d and has_c:
            groups.append((key_vals if isinstance(key_vals, tuple) else (key_vals,), grp))

    log(f"  {len(groups)} tiers avec Solde débit ET Solde crédit non nuls")

    if not groups:
        log("  ℹ Aucune pièce à rapprocher trouvée.")
        return

    log("Génération Excel…")
    _rap_excel(groups, available, group_key_present, par_compte, today, xlsx_out)
    log(f"  ✔ {xlsx_out}")
    open_file(xlsx_out)

    log("✅ Rapprochement terminé.")

def _rap_excel(groups, available, group_key_present, par_compte, today, out_path):
    wb = Workbook(); ws = wb.active; ws.title = "Pièces à rapprocher"

    hf    = PatternFill("solid", fgColor=RAP_COLORS["header"]["bg"])
    hfont = Font(name="Arial", bold=True, color=RAP_COLORS["header"]["fg"], size=10)
    cols_display = [c for c in available if not c.startswith("__")]

    # En-têtes colonnes
    for ci, col in enumerate(cols_display, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.fill = hf; c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border()
    ws.row_dimensions[1].height = 28
    ws.freeze_panes = "A2"

    ri = 2
    for key_vals, grp in groups:
        # Ligne de groupe (titre)
        label_parts = []
        for k, v in zip(group_key_present, key_vals):
            label_parts.append(f"{k} : {v}")
        label = "   |   ".join(label_parts)

        nb_d = int((grp["__Solde débit"]  > 0).sum())
        nb_c = int((grp["__Solde crédit"] > 0).sum())
        tot_d = grp["__Solde débit"].sum()
        tot_c = grp["__Solde crédit"].sum()

        # Ligne d'en-tête du groupe
        gf = PatternFill("solid", fgColor=RAP_COLORS["header_group"]["bg"])
        gfont = Font(name="Arial", bold=True, color=RAP_COLORS["header_group"]["fg"], size=9)
        ws.cell(row=ri, column=1, value=label).fill = gf
        ws.cell(row=ri, column=1).font = gfont
        ws.cell(row=ri, column=1).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=ri, column=1).border = thin_border()
        info = f"↓ {nb_d} ligne(s) débit  |  {nb_c} ligne(s) crédit  |  " \
               f"Total Sd : {tot_d:,.2f} €  |  Total Sc : {tot_c:,.2f} €"
        ws.cell(row=ri, column=2, value=info).fill = gf
        ws.cell(row=ri, column=2).font = gfont
        ws.cell(row=ri, column=2).alignment = Alignment(horizontal="left", vertical="center")
        ws.cell(row=ri, column=2).border = thin_border()
        ws.merge_cells(start_row=ri, start_column=2,
                       end_row=ri, end_column=len(cols_display))
        ws.row_dimensions[ri].height = 18
        ri += 1

        # Lignes débit puis crédit
        for side, col_flag, color_key in [
            ("__Solde débit",  "__Solde débit",  "debit"),
            ("__Solde crédit", "__Solde crédit", "credit"),
        ]:
            sub = grp[grp[col_flag] > 0]
            for _, row in sub.iterrows():
                color = RAP_COLORS[color_key]
                for ci, col in enumerate(cols_display, 1):
                    raw = row.get(col, "")
                    if col in MONEY_COLS:
                        try:    val = float(str(raw).replace(",", ".").replace(" ", ""))
                        except: val = None
                    elif col in DATE_COLS: val = parse_date(raw)
                    else: val = None if (isinstance(raw, float) and pd.isna(raw)) else str(raw).strip()
                    apply_cell(ws.cell(row=ri, column=ci), val, col, color_dict=color)
                ri += 1

        # Ligne totaux
        for ci, col in enumerate(cols_display, 1):
            if col == "Solde débit":
                val = tot_d; c_dict = RAP_COLORS["total_debit"]
            elif col == "Solde crédit":
                val = tot_c; c_dict = RAP_COLORS["total_credit"]
            elif ci == 1:
                val = "TOTAL"; c_dict = RAP_COLORS["total_debit"]
            else:
                val = ""; c_dict = RAP_COLORS["total_debit"]
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.fill = PatternFill("solid", fgColor=c_dict["bg"])
            cell.font = Font(name="Arial", bold=True, color=c_dict["fg"], size=9)
            cell.alignment = Alignment(
                horizontal="right" if col in MONEY_COLS else "left",
                vertical="center")
            cell.border = thin_border()
            if col in MONEY_COLS and val: cell.number_format = '#,##0.00 €'
        ri += 2   # ligne vide de séparation

    col_widths = {
        "Compte":12,"Tiers principal":16,"Libellé Tiers Principal":28,
        "Tiers associé":16,"Libellé Tiers Associé":28,
        "Référence":14,"Libellé":28,"Comptable":12,"Echéance":12,
        "Solde débit":14,"Solde crédit":14,"Montant débit":14,"Montant crédit":14,
    }
    for ci, col in enumerate(cols_display, 1):
        ws.column_dimensions[get_column_letter(ci)].width = col_widths.get(col, 16)

    wb.save(out_path)

def _rap_pdf(groups, available, group_key_present, par_compte,
             today, out_path, nom_ed, date_ed):
    tmp = out_path + ".tmp.pdf"
    doc = SimpleDocTemplate(tmp, pagesize=landscape(A4),
                            leftMargin=8*mm, rightMargin=8*mm,
                            topMargin=12*mm, bottomMargin=12*mm)
    styles = getSampleStyleSheet()
    S = lambda name, **kw: ParagraphStyle(name, parent=styles["Normal"], **kw)
    title_s  = S("t",  fontSize=13, fontName="Helvetica-Bold", spaceAfter=3)
    meta_s   = S("m",  fontSize=8,  spaceAfter=5, textColor=rl_colors.grey)
    group_s  = S("g",  fontSize=8,  fontName="Helvetica-Bold", spaceAfter=2)
    cell_s   = S("c",  fontSize=6,  leading=7.5)
    total_s  = S("ct", fontSize=6,  fontName="Helvetica-Bold", leading=7.5)

    cols_display = [c for c in available if not c.startswith("__")]
    pw = landscape(A4)[0] - 16*mm
    rw = {"Compte":6,"Tiers principal":9,"Libellé Tiers Principal":14,
          "Tiers associé":9,"Libellé Tiers Associé":14,
          "Référence":7,"Libellé":13,"Comptable":7,"Echéance":7,
          "Solde débit":8,"Solde crédit":8,"Montant débit":8,"Montant crédit":8}
    tp = sum(rw.get(c, 7) for c in cols_display)
    cw = [pw * rw.get(c, 7) / tp for c in cols_display]

    mode_txt = "par compte" if par_compte else "tous comptes confondus"
    story = [
        Paragraph("Pièces à Rapprocher", title_s),
        Paragraph(f"Mode : <b>{mode_txt}</b> &nbsp;|&nbsp; "
                  f"Édité par : <b>{nom_ed}</b> &nbsp;|&nbsp; "
                  f"Date : <b>{date_ed}</b> &nbsp;|&nbsp; "
                  f"Généré le : <b>{today.strftime('%d/%m/%Y')}</b>", meta_s),
        Spacer(1, 3*mm),
    ]

    for key_vals, grp in groups:
        label_parts = [f"{k} : {v}" for k, v in zip(group_key_present, key_vals)]
        label = "   |   ".join(label_parts)
        tot_d = grp["__Solde débit"].sum()
        tot_c = grp["__Solde crédit"].sum()

        story.append(Paragraph(
            f"▶ {label}   "
            f"(Sd total : <b>{tot_d:,.2f} €</b>  |  Sc total : <b>{tot_c:,.2f} €</b>)",
            group_s))

        # En-têtes du sous-tableau
        tdata = [[Paragraph(f"<b>{c}</b>", cell_s) for c in cols_display]]

        def make_row(row_data, style):
            row = []
            for col in cols_display:
                raw = row_data.get(col, "")
                txt = fmt_money(raw) if col in MONEY_COLS else \
                      fmt_date(parse_date(raw)) if col in DATE_COLS else \
                      ("" if (isinstance(raw, float) and pd.isna(raw)) else str(raw).strip())
                row.append(Paragraph(txt, style))
            return row

        ts = [
            ("BACKGROUND",(0,0),(-1,0), RL_RAP["header"]),
            ("TEXTCOLOR", (0,0),(-1,0), rl_colors.white),
            ("FONTNAME",  (0,0),(-1,0), "Helvetica-Bold"),
            ("FONTSIZE",  (0,0),(-1,-1), 6),
            ("VALIGN",    (0,0),(-1,-1), "MIDDLE"),
            ("ALIGN",     (0,0),(-1, 0), "CENTER"),
            ("GRID",      (0,0),(-1,-1), 0.3, rl_colors.Color(.8,.8,.8)),
            ("TOPPADDING",   (0,0),(-1,-1), 1),
            ("BOTTOMPADDING",(0,0),(-1,-1), 1),
        ]

        ri = 1
        for side, flag, color_key in [("débit", "__Solde débit", "debit"),
                                       ("crédit","__Solde crédit","credit")]:
            sub = grp[grp[flag] > 0]
            for _, row in sub.iterrows():
                tdata.append(make_row(row, cell_s))
                ts.append(("BACKGROUND",(0,ri),(-1,ri), RL_RAP[color_key]))
                ri += 1

        # Ligne totaux
        tot_row = []
        for col in cols_display:
            if col == "Solde débit":   tot_row.append(Paragraph(fmt_money(tot_d), total_s))
            elif col == "Solde crédit":tot_row.append(Paragraph(fmt_money(tot_c), total_s))
            elif col == cols_display[0]:tot_row.append(Paragraph("TOTAL", total_s))
            else:                       tot_row.append(Paragraph("", total_s))
        tdata.append(tot_row)
        ts.append(("BACKGROUND",(0,ri),(-1,ri), rl_colors.Color(.85,.85,.85)))
        ts.append(("FONTNAME",  (0,ri),(-1,ri), "Helvetica-Bold"))
        for ci, col in enumerate(cols_display):
            if col in MONEY_COLS: ts.append(("ALIGN",(ci,1),(ci,-1),"RIGHT"))

        tbl = Table(tdata, colWidths=cw, repeatRows=1)
        tbl.setStyle(TableStyle(ts))
        story += [tbl, Spacer(1, 4*mm)]

    doc.build(story)
    lock_pdf(tmp, out_path)



# ═══════════════════════════════════════════════════════════════════════════════
#  ONGLET 3 – SYNTHÈSE OP@LE
# ═══════════════════════════════════════════════════════════════════════════════

def _opale_ajuster_colonnes(worksheet, dataframe):
    # Largeurs minimales imposées pour certaines colonnes
    min_widths = {"CAF": 16, "Solde + CAF": 18, "Réalisé comptable": 20}
    for i, col in enumerate(dataframe.columns):
        max_len = max(
            dataframe[col].astype(str).map(len).max(),
            len(str(col))
        ) + 2
        max_len = max(max_len, min_widths.get(col, 0))
        worksheet.set_column(i, i, max_len)


def _opale_bordures_paires(ws, df, workbook, valeurs_surlignees, col_q):
    """Bordure épaisse entre les paires de lignes identiques en col A,
    coloration vert/orange selon subventions et valeur du Solde."""
    col_a_index   = 0
    col_solde     = df.columns.get_loc("Solde")
    col_q_index   = df.columns.get_loc(col_q)
    currency_cols = ["Budget", "Engage", "Realise comptable", "En cours", "Disponible", "Solde", "CAF", "Solde + CAF"]
    currency_idx  = [df.columns.get_loc(c) for c in currency_cols if c in df.columns]

    FMT = {
        "normal_top_pos":    workbook.add_format({'border':1,'font_color':'black','top':2,'num_format':'#,##0.00 €'}),
        "normal_bottom_pos": workbook.add_format({'border':1,'font_color':'black','bottom':2,'num_format':'#,##0.00 €'}),
        "normal_none_pos":   workbook.add_format({'border':1,'font_color':'black','num_format':'#,##0.00 €'}),
        "vert_top_pos":      workbook.add_format({'bg_color':'#C6EFCE','font_color':'black','border':1,'top':2,'num_format':'#,##0.00 €'}),
        "vert_bottom_pos":   workbook.add_format({'bg_color':'#C6EFCE','font_color':'black','border':1,'bottom':2,'num_format':'#,##0.00 €'}),
        "vert_none_pos":     workbook.add_format({'bg_color':'#C6EFCE','font_color':'black','border':1,'num_format':'#,##0.00 €'}),
        "orange_top_pos":    workbook.add_format({'bg_color':'#FCE4D6','font_color':'black','border':1,'top':2,'num_format':'#,##0.00 €'}),
        "orange_bottom_pos": workbook.add_format({'bg_color':'#FCE4D6','font_color':'black','border':1,'bottom':2,'num_format':'#,##0.00 €'}),
        "orange_none_pos":   workbook.add_format({'bg_color':'#FCE4D6','font_color':'black','border':1,'num_format':'#,##0.00 €'}),
        "normal_top_neg":    workbook.add_format({'border':1,'font_color':'red','top':2,'num_format':'#,##0.00 €'}),
        "normal_bottom_neg": workbook.add_format({'border':1,'font_color':'red','bottom':2,'num_format':'#,##0.00 €'}),
        "normal_none_neg":   workbook.add_format({'border':1,'font_color':'red','num_format':'#,##0.00 €'}),
        "vert_top_neg":      workbook.add_format({'bg_color':'#C6EFCE','font_color':'red','border':1,'top':2,'num_format':'#,##0.00 €'}),
        "vert_bottom_neg":   workbook.add_format({'bg_color':'#C6EFCE','font_color':'red','border':1,'bottom':2,'num_format':'#,##0.00 €'}),
        "vert_none_neg":     workbook.add_format({'bg_color':'#C6EFCE','font_color':'red','border':1,'num_format':'#,##0.00 €'}),
        "orange_top_neg":    workbook.add_format({'bg_color':'#FCE4D6','font_color':'red','border':1,'top':2,'num_format':'#,##0.00 €'}),
        "orange_bottom_neg": workbook.add_format({'bg_color':'#FCE4D6','font_color':'red','border':1,'bottom':2,'num_format':'#,##0.00 €'}),
        "orange_none_neg":   workbook.add_format({'bg_color':'#FCE4D6','font_color':'red','border':1,'num_format':'#,##0.00 €'}),
        "header":            workbook.add_format({'bold':True,'border':1}),
        "total_bold":        workbook.add_format({'bold':True,'border':1,'font_size':16,'top':2,'bottom':2,'left':2,'right':2,'num_format':'#,##0.00 €'}),
        "total_label_bold":  workbook.add_format({'bold':True,'border':1,'font_size':16,'top':2,'bottom':2,'left':2,'right':2}),
    }

    def fmt_for(row_i, col_i, pos):
        val_q = df.iloc[row_i, col_q_index]
        solde = df.iloc[row_i, col_solde]
        base  = "normal"
        if val_q in valeurs_surlignees:
            base = "vert" if solde == 0 else "orange"
        if col_i in currency_idx:
            suffix = "pos" if df.iloc[row_i, col_i] >= 0 else "neg"
        else:
            suffix = "pos"
        return FMT.get(f"{base}_{pos}_{suffix}")

    for ci, col_name in enumerate(df.columns):
        ws.write(0, ci, col_name, FMT["header"])

    vals = df.iloc[:, col_a_index].tolist()
    i = 0
    while i < len(vals) - 1:
        if vals[i] == vals[i + 1]:
            for j in range(len(df.columns)):
                ws.write(i + 1, j, df.iloc[i, j],     fmt_for(i,     j, "top"))
                ws.write(i + 2, j, df.iloc[i + 1, j], fmt_for(i + 1, j, "bottom"))
            i += 2
        else:
            for j in range(len(df.columns)):
                ws.write(i + 1, j, df.iloc[i, j], fmt_for(i, j, "none"))
            i += 1
    if i == len(vals) - 1:
        for j in range(len(df.columns)):
            ws.write(i + 1, j, df.iloc[i, j], fmt_for(i, j, "none"))


def _opale_fusionner_solde(ws, df, workbook, valeurs_surlignees, col_q):
    """Fusionne les cellules Solde pour les groupes de même activité surlignés."""
    col_q_idx     = df.columns.get_loc(col_q)
    col_solde_idx = df.columns.get_loc("Solde")
    FMT = {
        'vert_merged':     workbook.add_format({'bg_color':'#C6EFCE','font_color':'black','border':1,'align':'center','valign':'vcenter','num_format':'#,##0.00 €'}),
        'orange_merged':   workbook.add_format({'bg_color':'#FCE4D6','font_color':'black','border':1,'align':'center','valign':'vcenter','num_format':'#,##0.00 €'}),
        'vert_merged_neg': workbook.add_format({'bg_color':'#C6EFCE','font_color':'red',  'border':1,'align':'center','valign':'vcenter','num_format':'#,##0.00 €'}),
        'orange_merged_neg':workbook.add_format({'bg_color':'#FCE4D6','font_color':'red', 'border':1,'align':'center','valign':'vcenter','num_format':'#,##0.00 €'}),
        'clear_format':    workbook.add_format({'border':1}),
    }
    i = 0
    while i < len(df):
        start  = i
        val_q  = df.iloc[i, col_q_idx]
        solde  = df.iloc[i, col_solde_idx]
        end    = i
        while end < len(df) and df.iloc[end, col_q_idx] == val_q:
            end += 1
        if val_q in valeurs_surlignees:
            neg  = solde < 0
            if solde == 0:
                fmt = FMT['vert_merged_neg']  if neg else FMT['vert_merged']
            else:
                fmt = FMT['orange_merged_neg'] if neg else FMT['orange_merged']
            excel_s = 1 + start
            excel_e = 1 + end - 1
            ws.merge_range(excel_s, col_solde_idx, excel_e, col_solde_idx, solde, fmt)
            for r in range(excel_s + 1, excel_e + 1):
                ws.write_blank(r, col_solde_idx, None, FMT['clear_format'])
        i = end


def run_opale(filepath, subv_path, outdir, caf_dict, log):
    """Traitement complet Synthèse Op@le.
    caf_dict : dict {nom_service: montant_caf} saisi dans l'interface.
    """
    today    = date.today()
    suffix   = today.strftime("%Y%m%d")
    out_path = os.path.join(outdir, f"synthese_opale_{suffix}.xlsx")

    log("Chargement du fichier budget…")
    df = pd.read_excel(filepath, sheet_name="Donnees", header=1)

    df = df.rename(columns={
        'Montant colonne 1':  'Budget',
        'Montant colonne 2':  'Engage',
        'Montant colonne 3':  'Realise comptable',
        'Montant colonne 4':  'En cours',
        'Montant colonne 5':  'Disponible',
        'Intutilé réduit.11': 'Depense/recette',
        'CGR de niveau 4':    'Service',
        'CGR de niveau 5':    'Domaine',
        'CGR de niveau 6':    'Activité',
    })

    col_q  = "Activité"
    col_aj = "Depense/recette"
    col_bl = df.columns[63]   # Budget
    col_bm = df.columns[64]   # Engage
    col_bn = df.columns[65]   # Realise comptable
    col_bo = df.columns[66]   # En cours
    col_bp = df.columns[67]   # Disponible
    col_k  = df.columns[10]   # Service
    col_n  = df.columns[13]   # Domaine

    for col in [col_q, col_aj, col_bl, col_bm, col_bn, col_bo, col_bp, col_k]:
        if col not in df.columns:
            raise ValueError(f"Colonne introuvable : {col}")

    agg = {c: 'sum' for c in [col_bl, col_bm, col_bn, col_bo, col_bp]} # somme pour le budget.



    # ── Synthèse par activité (inchangée)
    df_act = df.groupby([col_q, col_aj], as_index=False).agg(agg)
    df_act = df_act.merge(df.groupby(col_q)[col_bn].sum().rename("Solde"), on=col_q)
    df_act = df_act[[col_q, col_aj, col_bl, col_bm, col_bn, col_bo, col_bp, "Solde"]]
    # Arrondis au millième sur les colonnes numériques de df_act
    for col_r in [col_bl, col_bm, col_bn, col_bo, col_bp, "Solde"]:
        df_act[col_r] = df_act[col_r].round(3)

    # ── Synthèse par service ──────────────────────────────────────────────────
    # Colonne filtre DEP/REC : indice 34 du fichier source ("Poste de niveau 2")
    # qui contient exactement les valeurs "DEP" ou "REC".
    # Différent de col_aj (indice 35) qui contient "Total Dépenses"/"Total Recettes".
    col_dep_rec = df.columns[34]
    log(f"  Colonne filtre DEP/REC : '{col_dep_rec}' → {df[col_dep_rec].unique().tolist()}")

    df_depenses = df[df[col_dep_rec] == "DEP"].copy()
    df_recettes = df[df[col_dep_rec] == "REC"].copy()
    log(f"  Dépenses : {len(df_depenses)} lignes  |  Recettes : {len(df_recettes)} lignes")

    # Budget, Réalisé comptable, Disponible → somme des lignes DEP uniquement
    df_svc = (df_depenses
              .groupby(col_k, as_index=False)[[col_bl, col_bn, col_bp]]
              .sum()
              .rename(columns={
                  col_bl: "Budget",
                  col_bn: "Réalisé comptable",
                  col_bp: "Disponible",
              }))

    # Solde → somme col BN sur TOUTES les lignes (DEP + REC) par service
    solde = df.groupby(col_k)[col_bn].sum().rename("Solde").reset_index()
    df_svc = df_svc.merge(solde, on=col_k, how="left")
    df_svc["Solde"] = df_svc["Solde"].fillna(0.0)

    # CAF : appariement par inclusion du nom de service (insensible à la casse)
    # Priorité : ALO > AP > SRH > VE. Tout service inconnu → valeur AUTRE.
    named_keys = ["ALO", "AP", "SRH", "VE"]
    def _get_caf(svc_name):
        s = str(svc_name).upper()
        for key in named_keys:
            if key in s:
                return caf_dict.get(key, 0.0)
        return caf_dict.get("AUTRE", 0.0)

    df_svc["CAF"] = df_svc[col_k].apply(_get_caf)

    # Solde + CAF = Solde (toutes lignes) + CAF
    df_svc["Solde + CAF"] = df_svc["Solde"] + df_svc["CAF"]

    # Inversion du signe : Budget, Réalisé comptable, Disponible
    # Les montants dépenses sont négatifs dans le fichier source → on les passe en positif
    for col_inv in ["Budget", "Réalisé comptable", "Disponible"]:
        df_svc[col_inv] = -df_svc[col_inv]

    # Arrondis au millième pour éliminer les erreurs de virgule flottante
    for col_round in ["Budget", "Réalisé comptable", "Disponible", "Solde", "CAF", "Solde + CAF"]:
        df_svc[col_round] = df_svc[col_round].round(3)

    # Ordre final des colonnes
    df_svc = df_svc[[col_k, "Budget", "Réalisé comptable", "Disponible",
                      "Solde", "CAF", "Solde + CAF"]]

    log(f"  {len(df_act)} lignes Activité  |  {len(df_svc)} lignes Service")
    caf_renseignes = {k: v for k, v in caf_dict.items() if v != 0.0}
    if caf_renseignes:
        log(f"  CAF renseignées : {caf_renseignes}")
    else:
        log("  [INFO] Aucune valeur CAF saisie — colonne CAF = 0")

    # Chargement des subventions
    valeurs_surlignees = []
    subv_file = subv_path.strip() if subv_path else ""
    if not subv_file:
        subv_file = os.path.join(os.path.dirname(filepath), "Subventions.xlsx")
    if os.path.isfile(subv_file):
        try:
            df_sub = pd.read_excel(subv_file, sheet_name="subventions")
            valeurs_surlignees = df_sub["subventions"].dropna().unique().tolist()
            log(f"  {len(valeurs_surlignees)} subvention(s) chargée(s) depuis {os.path.basename(subv_file)}")
        except Exception as e:
            log(f"  [AVERT.] Lecture subventions impossible : {e}")
    else:
        log("  [INFO] Fichier subventions.xlsx non trouvé — surlignade désactivée")

    # Suppression du fichier de sortie s'il existe
    if os.path.exists(out_path):
        try:
            os.remove(out_path)
        except PermissionError:
            raise Exception(f"Le fichier '{out_path}' est déjà ouvert. Veuillez le fermer.")

    log("Génération Excel…")
    with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
        df_act.to_excel(writer, sheet_name="Synthèse par activité", index=False)
        df_svc.to_excel(writer, sheet_name="Synthèse par service",  index=False)

        wb     = writer.book
        ws_act = writer.sheets["Synthèse par activité"]
        ws_svc = writer.sheets["Synthèse par service"]

        ws_act.freeze_panes(1, 0)
        ws_svc.freeze_panes(1, 0)

        _opale_ajuster_colonnes(ws_act, df_act)
        _opale_ajuster_colonnes(ws_svc, df_svc)

        _opale_bordures_paires(ws_act, df_act, wb, valeurs_surlignees, col_q)
        _opale_bordures_paires(ws_svc, df_svc, wb, valeurs_surlignees, col_k)

        _opale_fusionner_solde(ws_act, df_act, wb, valeurs_surlignees, col_q)
        _opale_fusionner_solde(ws_svc, df_svc, wb, valeurs_surlignees, col_k)

        # ── Ligne Résultat en bas de la feuille Service (somme de Solde) ──
        fmt_total = wb.add_format({
            'bold':True,'border':1,'font_size':14,
            'top':2,'bottom':2,'left':2,'right':2,'num_format':'#,##0.00 €'
        })
        fmt_label = wb.add_format({
            'bold':True,'border':1,'font_size':14,
            'top':2,'bottom':2,'left':2,'right':2
        })
        nb_svc = len(df_svc)
        ci_solde = df_svc.columns.get_loc("Solde")
        col_l_solde = chr(ord('A') + ci_solde)

        fmt_label = wb.add_format({
            'bold': True, 'border': 1, 'font_size': 14,
            'top': 2, 'bottom': 2, 'left': 2, 'right': 2,
            'align': 'right',
        })
        fmt_total = wb.add_format({
            'bold': True, 'border': 1, 'font_size': 14,
            'top': 2, 'bottom': 2, 'left': 2, 'right': 2,
            'num_format': '#,##0.00 €', 'align': 'center',
        })
        nb_cols = len(df_svc.columns)   # 7 colonnes A→G

        # Somme de Solde calculée en Python → valeur statique, aucune formule Excel
        somme_solde = round(float(df_svc["Solde"].sum()), 3)

        # Cellule gauche fusionnée (A→D) : libellé "Résultat :"
        ws_svc.merge_range(nb_svc + 1, 0, nb_svc + 1, ci_solde - 1,
                           "Résultat :", fmt_label)

        # Cellule droite fusionnée (E→G) : valeur numérique du Solde total
        ws_svc.merge_range(nb_svc + 1, ci_solde, nb_svc + 1, nb_cols - 1,
                           somme_solde, fmt_total)

    log(f"  ✔ {out_path}")
    open_file(out_path)
    log("✅ Synthèse Op@le terminée.")

# ═══════════════════════════════════════════════════════════════════════════════
#  INTERFACE GRAPHIQUE
# ═══════════════════════════════════════════════════════════════════════════════

class App:
    TITLE = "Outil Comptable"
    W, H  = 700, 560

    def __init__(self):
        self.root = tk.Tk()
        self.root.title(self.TITLE)
        self.root.geometry(f"{self.W}x{self.H}")
        self.root.resizable(True, True)
        self._build_ui()
        self.root.mainloop()

    # ── Construction de l'interface ────────────────────────────────────────────

    def _build_ui(self):
        # Barre de titre
        header = tk.Frame(self.root, bg="#1F4E79", height=46)
        header.pack(fill="x")
        tk.Label(header, text=self.TITLE, bg="#1F4E79", fg="white",
                 font=("Arial", 15, "bold")).pack(side="left", padx=18, pady=10)

        # Notebook
        nb = ttk.Notebook(self.root)
        nb.pack(fill="both", expand=True, padx=10, pady=8)

        self._build_tab_balance(nb)
        self._build_tab_rapproch(nb)
        self._build_tab_opale(nb)

    def _file_row(self, parent, row, label, var):
        """Ligne : Label + Entry + Bouton Parcourir"""
        tk.Label(parent, text=label, anchor="e", width=22).grid(row=row, column=0, sticky="e", padx=6, pady=4)
        tk.Entry(parent, textvariable=var, width=42).grid(row=row, column=1, sticky="ew", pady=4)
        tk.Button(parent, text="…", width=3,
                  command=lambda v=var: self._browse_file(v)).grid(row=row, column=2, padx=4)

    def _dir_row(self, parent, row, label, var):
        tk.Label(parent, text=label, anchor="e", width=22).grid(row=row, column=0, sticky="e", padx=6, pady=4)
        tk.Entry(parent, textvariable=var, width=42).grid(row=row, column=1, sticky="ew", pady=4)
        tk.Button(parent, text="…", width=3,
                  command=lambda v=var: self._browse_dir(v)).grid(row=row, column=2, padx=4)

    def _pdf_frame(self, parent, start_row, pdf_var, nom_var, date_var):
        """Bloc PDF verrouillé avec checkbox qui démasque les champs."""
        sep = ttk.Separator(parent, orient="horizontal")
        sep.grid(row=start_row, column=0, columnspan=3, sticky="ew", pady=(8, 2))

        chk = tk.Checkbutton(parent, text="Générer un PDF verrouillé (archivage)",
                             variable=pdf_var, command=lambda: self._toggle_pdf(frm, pdf_var))
        chk.grid(row=start_row+1, column=0, columnspan=3, sticky="w", padx=8)

        frm = tk.Frame(parent)
        frm.grid(row=start_row+2, column=0, columnspan=3, sticky="ew", padx=8)
        tk.Label(frm, text="Nom de l'éditeur :", width=22, anchor="e").grid(row=0, column=0, sticky="e", padx=6, pady=3)
        tk.Entry(frm, textvariable=nom_var, width=30).grid(row=0, column=1, sticky="w")
        tk.Label(frm, text="Date d'édition (JJ/MM/AAAA) :", width=22, anchor="e").grid(row=1, column=0, sticky="e", padx=6, pady=3)
        today_str = date.today().strftime("%d/%m/%Y")
        date_var.set(today_str)
        tk.Entry(frm, textvariable=date_var, width=14).grid(row=1, column=1, sticky="w")
        frm.grid_remove()   # caché par défaut
        return frm


    def _multi_files_frame(self, parent, row, multi_var, file2_var, file3_var):
        """Checkbox 'Fichiers multiples' qui révèle deux lignes de fichiers supplémentaires."""
        outer = tk.Frame(parent)
        outer.grid(row=row, column=0, columnspan=3, sticky="ew", padx=8, pady=(2, 0))
        outer.columnconfigure(1, weight=1)

        inner = tk.Frame(outer)   # contiendra les lignes fichier 2 et 3

        def toggle():
            if multi_var.get():
                inner.grid(row=1, column=0, columnspan=3, sticky="ew")
            else:
                inner.grid_remove()
                file2_var.set("")
                file3_var.set("")

        tk.Checkbutton(
            outer, text="Fichiers multiples (max. 3 fichiers)",
            variable=multi_var, command=toggle,
            font=("Arial", 9),
        ).grid(row=0, column=0, columnspan=3, sticky="w")

        inner.columnconfigure(1, weight=1)
        for i, (lbl, var) in enumerate([
            ("Fichier 2 :", file2_var),
            ("Fichier 3 :", file3_var),
        ]):
            tk.Label(inner, text=lbl, anchor="e", width=22).grid(
                row=i, column=0, sticky="e", padx=6, pady=2)
            tk.Entry(inner, textvariable=var, width=42).grid(
                row=i, column=1, sticky="ew", pady=2)
            tk.Button(inner, text="…", width=3,
                      command=lambda v=var: self._browse_file(v)).grid(
                row=i, column=2, padx=4)

        inner.grid_remove()   # caché par défaut
        return outer

    def _toggle_pdf(self, frm, var):
        if var.get(): frm.grid()
        else:         frm.grid_remove()

    def _log_area(self, parent, row):
        txt = scrolledtext.ScrolledText(parent, height=9, state="disabled",
                                        font=("Courier", 9), bg="#F5F5F5")
        txt.grid(row=row, column=0, columnspan=3, sticky="nsew", padx=6, pady=4)
        parent.rowconfigure(row, weight=1)
        return txt

    def _run_btn(self, parent, row, text, color, command):
        btn = tk.Button(parent, text=text, bg=color, fg="white",
                        font=("Arial", 11, "bold"), cursor="hand2",
                        relief="flat", pady=6, command=command)
        btn.grid(row=row, column=0, columnspan=3, sticky="ew", padx=6, pady=(4, 8))
        return btn

    # ── Onglet Balance Agée ────────────────────────────────────────────────────

    def _build_tab_balance(self, nb):
        tab = tk.Frame(nb)
        nb.add(tab, text="  Balance Agée  ")
        tab.columnconfigure(1, weight=1)

        self.ba_file  = tk.StringVar()
        self.ba_file2 = tk.StringVar()
        self.ba_file3 = tk.StringVar()
        self.ba_multi = tk.IntVar(value=0)
        self.ba_dir   = tk.StringVar(value=os.getcwd())
        self.ba_pdf   = tk.IntVar(value=0)
        self.ba_nom   = tk.StringVar()
        self.ba_date  = tk.StringVar()

        self._file_row(tab, 0, "Fichier source :",     self.ba_file)
        self._dir_row( tab, 1, "Dossier de sortie :",  self.ba_dir)

        # Bloc multi-fichiers
        self.ba_multi_frm = self._multi_files_frame(
            tab, row=2,
            multi_var=self.ba_multi,
            file2_var=self.ba_file2,
            file3_var=self.ba_file3,
        )

        # Légende couleurs (compacte)
        leg = tk.LabelFrame(tab, text="Légende couleurs", padx=6, pady=4)
        leg.grid(row=3, column=0, columnspan=3, sticky="ew", padx=8, pady=(6, 2))
        for col_hex, fg_hex, label in [
            ("FFFFFF","000000","< 3 mois"),("FFFF00","000000","3 à 6 mois"),
            ("FF8C00","000000","6 à 12 mois"),("FF0000","000000","12 à 36 mois"),
            ("000000","FFFFFF","+ de 36 mois"),
        ]:
            bg_tk = f"#{col_hex}"
            tk.Label(leg, text=f"  {label}  ", bg=bg_tk, fg=f"#{fg_hex}",
                     font=("Arial", 9, "bold"), padx=4, pady=2,
                     relief="ridge").pack(side="left", padx=4)

        self.ba_pdf_frm = self._pdf_frame(tab, 4, self.ba_pdf, self.ba_nom, self.ba_date)
        self.ba_log = self._log_area(tab, 7)
        self._run_btn(tab, 8, "▶  Générer la Balance Agée", "#1F4E79",
                      self._launch_balance)

    # ── Onglet Pièces à rapprocher ─────────────────────────────────────────────

    def _build_tab_rapproch(self, nb):
        tab = tk.Frame(nb)
        nb.add(tab, text="  Pièces à rapprocher  ")
        tab.columnconfigure(1, weight=1)

        self.rap_file  = tk.StringVar()
        self.rap_file2 = tk.StringVar()
        self.rap_file3 = tk.StringVar()
        self.rap_multi = tk.IntVar(value=0)
        self.rap_dir   = tk.StringVar(value=os.getcwd())
        self.rap_mode  = tk.IntVar(value=1)   # 1 = par compte, 0 = tous comptes

        self._file_row(tab, 0, "Fichier source :",    self.rap_file)
        self._dir_row( tab, 1, "Dossier de sortie :", self.rap_dir)

        # Bloc multi-fichiers
        self.rap_multi_frm = self._multi_files_frame(
            tab, row=2,
            multi_var=self.rap_multi,
            file2_var=self.rap_file2,
            file3_var=self.rap_file3,
        )

        # Option regroupement
        opt = tk.LabelFrame(tab, text="Regroupement des tiers", padx=8, pady=4)
        opt.grid(row=3, column=0, columnspan=3, sticky="ew", padx=8, pady=(6, 2))
        tk.Radiobutton(opt, text="Par compte (Compte + Tiers principal)",
                       variable=self.rap_mode, value=1).pack(anchor="w")
        tk.Radiobutton(opt, text="Tous comptes confondus (Tiers principal uniquement)",
                       variable=self.rap_mode, value=0).pack(anchor="w")

        # Explications
        info = tk.Label(tab,
            text="Seront affichés les tiers principaux ayant simultanément\n"
                 "au moins une ligne avec Solde débit > 0  ET  au moins une ligne avec Solde crédit > 0.",
            fg="#555555", font=("Arial", 9, "italic"), justify="left")
        info.grid(row=4, column=0, columnspan=3, sticky="w", padx=14, pady=(2, 0))

        self.rap_log = self._log_area(tab, 5)
        self._run_btn(tab, 6, "▶  Générer les Pièces à rapprocher", "#2E7D32",
                      self._launch_rapproch)

    # ── Actions ────────────────────────────────────────────────────────────────

    def _browse_file(self, var):
        p = filedialog.askopenfilename(
            filetypes=[("Fichiers Excel","*.xlsx *.xls"), ("Tous","*.*")])
        if p: var.set(p)

    def _browse_dir(self, var):
        p = filedialog.askdirectory()
        if p: var.set(p)

    def _write_log(self, widget, msg):
        widget.configure(state="normal")
        widget.insert("end", msg + "\n")
        widget.see("end")
        widget.configure(state="disabled")

    def _clear_log(self, widget):
        widget.configure(state="normal")
        widget.delete("1.0", "end")
        widget.configure(state="disabled")

    def _validate_pdf(self, pdf_var, nom_var, date_var):
        """Retourne (ok, nom, date_str) ou (False, …)"""
        if not pdf_var.get():
            return True, "", ""
        nom = nom_var.get().strip()
        d   = date_var.get().strip()
        if not nom:
            messagebox.showwarning("Champ manquant", "Veuillez saisir le nom de l'éditeur.")
            return False, "", ""
        try:
            datetime.strptime(d, "%d/%m/%Y")
        except ValueError:
            messagebox.showwarning("Date invalide", "Format attendu : JJ/MM/AAAA")
            return False, "", ""
        return True, nom, d

    def _collect_files(self, file1_var, multi_var, file2_var, file3_var):
        """Retourne la liste des chemins valides (1 à 3). Affiche une erreur et retourne None si pb."""
        fp1 = file1_var.get().strip()
        if not fp1 or not os.path.isfile(fp1):
            messagebox.showerror("Fichier introuvable", f"Vérifiez le fichier 1 :\n{fp1}")
            return None
        paths = [fp1]
        if multi_var.get():
            for i, var in enumerate([file2_var, file3_var], 2):
                fp = var.get().strip()
                if fp:
                    if not os.path.isfile(fp):
                        messagebox.showerror("Fichier introuvable", f"Vérifiez le fichier {i} :\n{fp}")
                        return None
                    paths.append(fp)
        return paths

    def _launch_balance(self):
        od = self.ba_dir.get().strip()
        if not os.path.isdir(od):
            messagebox.showerror("Dossier invalide", od); return
        ok, nom, d = self._validate_pdf(self.ba_pdf, self.ba_nom, self.ba_date)
        if not ok: return

        filepaths = self._collect_files(
            self.ba_file, self.ba_multi,
            self.ba_file2, self.ba_file3
        )
        if filepaths is None: return

        self._clear_log(self.ba_log)
        log = lambda msg: (self._write_log(self.ba_log, msg), self.root.update_idletasks())

        def _run():
            try:
                run_balance_agee(filepaths, od, bool(self.ba_pdf.get()), nom, d, log)
            except Exception as e:
                log(f"❌ Erreur : {e}")
        threading.Thread(target=_run, daemon=True).start()

    def _launch_rapproch(self):
        od = self.rap_dir.get().strip()
        if not os.path.isdir(od):
            messagebox.showerror("Dossier invalide", od); return

        filepaths = self._collect_files(
            self.rap_file, self.rap_multi,
            self.rap_file2, self.rap_file3
        )
        if filepaths is None: return

        self._clear_log(self.rap_log)
        log = lambda msg: (self._write_log(self.rap_log, msg), self.root.update_idletasks())

        def _run():
            try:
                run_rapprochement(filepaths, od, bool(self.rap_mode.get()), log)
            except Exception as e:
                log(f"❌ Erreur : {e}")
        threading.Thread(target=_run, daemon=True).start()


    # ── Onglet Synthèse Op@le ──────────────────────────────────────────────────

    def _build_tab_opale(self, nb):
        tab = tk.Frame(nb)
        nb.add(tab, text="  Synth\u00e8se Op@le  ")
        tab.columnconfigure(1, weight=1)

        self.op_file = tk.StringVar()
        self.op_subv = tk.StringVar()
        self.op_dir  = tk.StringVar(value=os.getcwd())
        # CAF par service : dict {nom_service -> StringVar}
        self.op_caf  = {s: tk.StringVar(value="0")
                        for s in ["ALO", "AP", "SRH", "VE", "OPC", "AUTRE"]}

        self._file_row(tab, 0, "Fichier budget Op@le :", self.op_file)
        self._file_row(tab, 1, "Fichier subventions :",  self.op_subv)
        self._dir_row( tab, 2, "Dossier de sortie :",    self.op_dir)

        # ── Saisie des CAF par service ──────────────────────────────────────
        caf_frm = tk.LabelFrame(tab, text="Valeurs CAF par service (\u20ac)",
                                padx=8, pady=6)
        caf_frm.grid(row=3, column=0, columnspan=3, sticky="ew",
                     padx=8, pady=(4, 2))
        services = ["ALO", "AP", "SRH", "VE", "OPC", "AUTRE"]
        for i, svc in enumerate(services):
            tk.Label(caf_frm, text=f"{svc} :", anchor="e",
                     font=("Arial", 9, "bold"), width=6).grid(
                row=0, column=i * 2, sticky="e", padx=(8, 2), pady=4)
            tk.Entry(caf_frm, textvariable=self.op_caf[svc],
                     width=7, justify="right").grid(
                row=0, column=i * 2 + 1, sticky="w", padx=(0, 4))
        tk.Label(caf_frm,
                 text="Saisir 0 si aucune CAF. "
                      "Colonne \u00ab Solde\u00a0+\u00a0CAF \u00bb\u00a0=\u00a0"
                      "Disponible\u00a0+\u00a0CAF.",
                 fg="#666666", font=("Arial", 8, "italic")).grid(
            row=1, column=0, columnspan=10, sticky="w", padx=4, pady=(0, 2))

        # ── Encart informatif ───────────────────────────────────────────────
        info = tk.LabelFrame(tab, text="Informations", padx=8, pady=4)
        info.grid(row=4, column=0, columnspan=3, sticky="ew",
                  padx=8, pady=(2, 2))
        info_txt = (
            "Le fichier budget doit contenir un onglet \u00ab\u00a0Donnees\u00a0\u00bb"
            " (header ligne\u00a02).\n"
            "Le fichier subventions doit contenir un onglet \u00ab\u00a0subventions\u00a0\u00bb"
            " avec une colonne \u00ab\u00a0subventions\u00a0\u00bb.\n"
            "Si le fichier subventions n'est pas renseign\u00e9, "
            "le programme le cherche dans le m\u00eame dossier que le budget."
        )
        tk.Label(info, text=info_txt, fg="#444444",
                 font=("Arial", 8, "italic"), justify="left").pack(anchor="w")

        # ── L\u00e9gende couleurs ──────────────────────────────────────────────────
        leg = tk.LabelFrame(tab, text="L\u00e9gende couleurs", padx=6, pady=4)
        leg.grid(row=5, column=0, columnspan=3, sticky="ew",
                 padx=8, pady=(2, 4))
        for bg, fg_col, lbl in [
            ("#C6EFCE", "black", "Subvention  \u2014  Solde = 0"),
            ("#FCE4D6", "black", "Subvention  \u2014  Solde \u2260 0"),
        ]:
            tk.Label(leg, text=f"  {lbl}  ", bg=bg, fg=fg_col,
                     font=("Arial", 9, "bold"), padx=4, pady=2,
                     relief="ridge").pack(side="left", padx=6)

        self.op_log = self._log_area(tab, 6)
        self._run_btn(tab, 7, "\u25b6  G\u00e9n\u00e9rer la Synth\u00e8se Op@le",
                      "#5B3A8C", self._launch_opale)

    def _launch_opale(self):
        fp = self.op_file.get().strip()
        sp = self.op_subv.get().strip()
        od = self.op_dir.get().strip()
        if not fp or not os.path.isfile(fp):
            messagebox.showerror("Fichier introuvable", f"Vérifiez le chemin du budget :\n{fp}"); return
        if not os.path.isdir(od):
            messagebox.showerror("Dossier invalide", od); return

        # Lecture et validation des valeurs CAF
        caf_dict = {}
        for svc, var in self.op_caf.items():
            raw = var.get().strip().replace(",", ".")
            try:
                caf_dict[svc] = float(raw)
            except ValueError:
                messagebox.showerror("Valeur CAF invalide",
                    f"La valeur CAF pour « {svc} » n'est pas un nombre : {raw!r}")
                return

        self._clear_log(self.op_log)
        log = lambda msg: (self._write_log(self.op_log, msg), self.root.update_idletasks())

        def _run():
            try:
                run_opale(fp, sp, od, caf_dict, log)
            except Exception as e:
                log(f"❌ Erreur : {e}")
        threading.Thread(target=_run, daemon=True).start()


# ═══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    App()