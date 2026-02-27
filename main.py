"""
ANAPEC – Observatoire de l'Emploi v1.0
Analyse complète des chercheurs d'emploi – FastAPI + Railway
"""
import base64, io
from datetime import datetime
from pathlib import Path

import pandas as pd
from fastapi import FastAPI, File, Form, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

app = FastAPI(title="ANAPEC Observatoire")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

# ══════════════════════════════════════════════
#  CONSTANTES
# ══════════════════════════════════════════════

ORDRE_TRANCHES = ["< 25 ans","25-29 ans","30-34 ans","35-39 ans","40-44 ans","45 ans et +"]

CHART_COLORS = [
    "4472C4","ED7D31","A9D18E","FF6B6B","FFC000",
    "5B9BD5","70AD47","264478","9E480E","636363",
    "8B5CF6","EC4899","14B8A6","F97316","6366F1",
]

# ══════════════════════════════════════════════
#  PARSING
# ══════════════════════════════════════════════

def _tranche(a):
    if pd.isna(a): return "Inconnu"
    if a < 25: return "< 25 ans"
    if a < 30: return "25-29 ans"
    if a < 35: return "30-34 ans"
    if a < 40: return "35-39 ans"
    if a < 45: return "40-44 ans"
    return "45 ans et +"

def _niveau(d):
    if pd.isna(d): return "Non renseigné"
    return str(d).split(",")[0].strip()

def _specialite(d):
    if pd.isna(d): return None
    p = str(d).split(",")
    return p[1].replace("/","").strip() if len(p) >= 2 else None


def analyser(file_bytes: bytes) -> dict:
    df = None
    for enc in ("utf-8", "latin-1", "cp1252"):
        try:
            tables = pd.read_html(io.BytesIO(file_bytes), encoding=enc)
            if tables:
                df = tables[0]
                break
        except Exception:
            continue
    if df is None:
        raise ValueError("Impossible de lire le fichier")

    total = len(df)

    # — Genre —
    gvc   = df["Genre"].value_counts() if "Genre" in df.columns else pd.Series()
    hom   = int(gvc.get("M", 0))
    fem   = int(gvc.get("F", 0))

    # — Âge (vectorisé pd.cut — rapide même à 10 000+ lignes) —
    age_med = age_min = age_max = None
    tranches = {}
    if "Date naissance" in df.columns:
        df["_dob"] = pd.to_datetime(df["Date naissance"], format="%d/%m/%Y", errors="coerce")
        df["_age"] = (datetime.now() - df["_dob"]).dt.days / 365.25
        df["_age"] = pd.to_numeric(df["_age"], errors="coerce")
        av = df.loc[(df["_age"] > 14) & (df["_age"] < 75), "_age"]
        if not av.empty:
            age_med = round(float(av.median()), 1)
            age_min = int(av.min())
            age_max = int(av.max())
        # pd.cut vectorisé — O(n) au lieu de apply() ligne par ligne
        bins   = [0, 25, 30, 35, 40, 45, 200]
        labels = ORDRE_TRANCHES
        df["_tr"] = pd.cut(df["_age"], bins=bins, labels=labels, right=False)
        df["_tr"] = df["_tr"].astype(str).replace("nan", "Inconnu")
        vc = df["_tr"].value_counts()
        tranches = {k: int(vc.get(k, 0)) for k in ORDRE_TRANCHES if vc.get(k, 0) > 0}

    # — Statut activité —
    st_act = {}
    if "Statut Activite" in df.columns:
        st_act = {k: int(v) for k,v in df["Statut Activite"].value_counts().items()}
    actifs   = st_act.get("Actif",   0)
    inseres  = st_act.get("Inséré",  0)
    inactifs = st_act.get("Inactif", 0)
    base_ins = actifs + inseres
    tx_ins   = round(inseres / base_ins * 100, 1) if base_ins else 0

    # taux insertion H/F
    tx_h = tx_f = 0.0
    if "Genre" in df.columns and "Statut Activite" in df.columns:
        for g, attr in [("M","tx_h"),("F","tx_f")]:
            s = df[df["Genre"]==g]
            b = len(s[s["Statut Activite"].isin(["Actif","Inséré"])])
            i = len(s[s["Statut Activite"]=="Inséré"])
            val = round(i/b*100,1) if b else 0.0
            if attr=="tx_h": tx_h=val
            else: tx_f=val

    # — Statut inscription —
    st_ins = {}
    if "Statut Inscription" in df.columns:
        st_ins = {k: int(v) for k,v in df["Statut Inscription"].value_counts().items()}

    # — Diplômes (vectorisé str.split — O(n) pour 6000+ lignes) —
    if "Diplome" in df.columns:
        _split     = df["Diplome"].astype(str).str.split(",", n=2, expand=True)
        df["_niv"] = _split[0].str.strip().replace("nan", "Non renseigné").fillna("Non renseigné")
        df["_spec"]= _split[1].str.replace("/","",regex=False).str.strip() if 1 in _split.columns else None
    else:
        df["_niv"]  = "Non renseigné"
        df["_spec"] = None
    niveaux      = {k: int(v) for k,v in df["_niv"].value_counts().items()}
    specialites  = {k: int(v) for k,v in df["_spec"].value_counts().head(15).items() if pd.notna(k)}

    # taux insertion par niveau
    tx_niv = {}
    if "Statut Activite" in df.columns:
        for niv, grp in df.groupby("_niv"):
            b = len(grp[grp["Statut Activite"].isin(["Actif","Inséré"])])
            i = len(grp[grp["Statut Activite"]=="Inséré"])
            if b >= 5:
                tx_niv[str(niv)] = round(i/b*100,1)

    # — Inscriptions par mois —
    ins_mois = {}
    if "Date Inscription" in df.columns:
        df["_dm"] = pd.to_datetime(df["Date Inscription"], format="%d/%m/%Y", errors="coerce")
        vc = df["_dm"].dt.to_period("M").astype(str).value_counts().sort_index()
        ins_mois = {k: int(v) for k,v in vc.items() if k not in ("NaT","nan")}

    # — Crosstabs —
    act_genre = {}
    if "Statut Activite" in df.columns and "Genre" in df.columns:
        ct = pd.crosstab(df["Statut Activite"], df["Genre"])
        for s in ct.index:
            act_genre[str(s)] = {
                "M": int(ct.loc[s,"M"]) if "M" in ct.columns else 0,
                "F": int(ct.loc[s,"F"]) if "F" in ct.columns else 0,
            }

    niv_genre = {}
    if "Genre" in df.columns:
        ct = pd.crosstab(df["_niv"], df["Genre"])
        for n in ct.index:
            niv_genre[str(n)] = {
                "M": int(ct.loc[n,"M"]) if "M" in ct.columns else 0,
                "F": int(ct.loc[n,"F"]) if "F" in ct.columns else 0,
            }

    age_statut = {}
    if "_tr" in df.columns and "Statut Activite" in df.columns:
        ct = pd.crosstab(df["_tr"], df["Statut Activite"])
        for tr in ORDRE_TRANCHES:
            if tr in ct.index:
                age_statut[tr] = {
                    "Actif":   int(ct.loc[tr,"Actif"])   if "Actif"   in ct.columns else 0,
                    "Inséré":  int(ct.loc[tr,"Inséré"])  if "Inséré"  in ct.columns else 0,
                    "Inactif": int(ct.loc[tr,"Inactif"]) if "Inactif" in ct.columns else 0,
                }

    ins_h = int(len(df[(df.get("Genre", pd.Series())=="M") & (df.get("Statut Activite", pd.Series())=="Inséré")])) if "Genre" in df.columns and "Statut Activite" in df.columns else 0
    ins_f = int(len(df[(df.get("Genre", pd.Series())=="F") & (df.get("Statut Activite", pd.Series())=="Inséré")])) if "Genre" in df.columns and "Statut Activite" in df.columns else 0

    return dict(
        total=total, hommes=hom, femmes=fem,
        actifs=actifs, inseres=inseres, inseres_h=ins_h, inseres_f=ins_f, inactifs=inactifs,
        taux_insertion=tx_ins, taux_insertion_h=tx_h, taux_insertion_f=tx_f,
        age_median=age_med, age_min=age_min, age_max=age_max,
        tranches_age=tranches, statut_activite=st_act, statut_inscription=st_ins,
        niveaux_diplome=niveaux, specialites=specialites, insertion_par_niveau=tx_niv,
        inscriptions_mois=ins_mois, act_genre=act_genre, niv_genre=niv_genre, age_statut=age_statut,
    )


# ══════════════════════════════════════════════
#  HELPERS EXCEL
# ══════════════════════════════════════════════

TITLE_BG="0F3460"; SEC_BG="1D4ED8"; SUB_BG="3B82F6"
HDR_BG="E8F0FE"; ALT_BG="F0F4FF"; BC="BFDBFE"
GRN="D1FAE5"; AMB="FEF9C3"; RED_L="FEE2E2"

def bdr():
    s = Side(style="thin", color=BC)
    return Border(top=s,bottom=s,left=s,right=s)

def xcell(cell, value, bold=False, size=10, fg="111827", bg=None, align="center"):
    cell.value = value
    cell.font = Font(bold=bold, color=fg, size=size, name="Arial")
    if bg: cell.fill = PatternFill("solid", start_color=bg)
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = bdr()

def xmerge(ws, r, c1, c2, value, bold=True, size=11, fg="FFFFFF", bg=SEC_BG, align="left"):
    ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
    c = ws.cell(r, c1)
    c.value = value
    c.font = Font(bold=bold, color=fg, size=size, name="Arial")
    c.fill = PatternFill("solid", start_color=bg)
    c.alignment = Alignment(horizontal=align, vertical="center")

def sec(ws, r, title, bg=SEC_BG):
    ws.row_dimensions[r].height = 26
    xmerge(ws, r, 2, 10, f"  {title}", bold=True, size=11, bg=bg)
    return r+1

def sub(ws, r, title):
    ws.row_dimensions[r].height = 22
    xmerge(ws, r, 2, 10, f"  {title}", bold=True, size=10, bg=SUB_BG)
    return r+1

def hdr(ws, r, headers, cols):
    ws.row_dimensions[r].height = 22
    for c,h in zip(cols, headers):
        xcell(ws.cell(r,c), h, bold=True, fg="1E3A8A", bg=HDR_BG)
    return r+1

def drow(ws, r, values, cols, bg="FFFFFF"):
    ws.row_dimensions[r].height = 20
    for c,v in zip(cols, values):
        xcell(ws.cell(r,c), v, bg=bg, align="left" if c==cols[0] else "center")
    return r+1

def trow(ws, r, values, cols):
    ws.row_dimensions[r].height = 22
    for c,v in zip(cols, values):
        xcell(ws.cell(r,c), v, bold=True, bg=HDR_BG, align="left" if c==cols[0] else "center")
    return r+1

def sp(ws, r):
    ws.row_dimensions[r].height = 8
    return r+1

def pct(n, d):
    return f"{n/d*100:.1f}%" if d else "0.0%"

def kpi_card(ws, r, col, label, val, note, bg, fg):
    for row_off, (v, sz, h) in enumerate([(label,8,18),(val,22,40),(note,8,18)]):
        c = ws.cell(r+row_off, col, v)
        c.font = Font(bold=True, size=sz, color=fg, name="Arial")
        c.fill = PatternFill("solid", start_color=bg)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = bdr()
        ws.row_dimensions[r+row_off].height = h


# ── Chart helpers ──────────────────────────────

def _find_free_row(wc, col, n):
    r = 1
    while wc.cell(r, col).value is not None:
        r += n + 3
    return r

def add_pie(wc, title, data_dict, anchor, w=13, h=9, dc=20):
    if not data_dict or not any(isinstance(v,(int,float)) and v>0 for v in data_dict.values()):
        return dc
    sr = _find_free_row(wc, dc, len(data_dict))
    for i,(k,v) in enumerate(data_dict.items()):
        wc.cell(sr+i, dc, str(k))
        wc.cell(sr+i, dc+1, float(v) if isinstance(v,(int,float)) else 0)
    n = len(data_dict)
    ch = PieChart(); ch.title=title; ch.style=10; ch.width=w; ch.height=h
    ch.add_data(Reference(wc, min_col=dc+1, min_row=sr, max_row=sr+n-1))
    ch.set_categories(Reference(wc, min_col=dc, min_row=sr, max_row=sr+n-1))
    ch.series[0].title = None
    for idx in range(n):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = CHART_COLORS[idx % len(CHART_COLORS)]
        ch.series[0].dPt.append(pt)
    wc.add_chart(ch, anchor)
    return dc+2

def add_bar(wc, title, data_dict, anchor, w=18, h=10, horiz=True, dc=26):
    if not data_dict or not any(isinstance(v,(int,float)) and v>0 for v in data_dict.values()):
        return dc
    sr = _find_free_row(wc, dc, len(data_dict))
    for i,(k,v) in enumerate(data_dict.items()):
        wc.cell(sr+i, dc, str(k)[:35])
        wc.cell(sr+i, dc+1, float(v) if isinstance(v,(int,float)) else 0)
    n = len(data_dict)
    ch = BarChart()
    ch.type = "bar" if horiz else "col"
    ch.barDir = "bar" if horiz else "col"
    ch.title=title; ch.style=10; ch.width=w; ch.height=h
    ch.grouping="clustered"; ch.legend=None
    ch.add_data(Reference(wc, min_col=dc+1, min_row=sr, max_row=sr+n-1))
    ch.set_categories(Reference(wc, min_col=dc, min_row=sr, max_row=sr+n-1))
    ch.series[0].graphicalProperties.solidFill="4472C4"
    ch.series[0].graphicalProperties.ln.solidFill="2E5DA8"
    wc.add_chart(ch, anchor)
    return dc+2

def add_line(wc, title, data_dict, anchor, w=22, h=10, dc=32):
    if not data_dict: return dc
    sr = _find_free_row(wc, dc, len(data_dict))
    for i,(k,v) in enumerate(data_dict.items()):
        wc.cell(sr+i, dc, str(k))
        wc.cell(sr+i, dc+1, int(v))
    n = len(data_dict)
    ch = LineChart()
    ch.title=title; ch.style=10; ch.width=w; ch.height=h; ch.legend=None
    ch.add_data(Reference(wc, min_col=dc+1, min_row=sr, max_row=sr+n-1))
    ch.set_categories(Reference(wc, min_col=dc, min_row=sr, max_row=sr+n-1))
    ch.series[0].graphicalProperties.line.solidFill="1A56DB"
    ch.series[0].graphicalProperties.line.width=28000
    # Marqueurs
    ch.series[0].marker.symbol = "circle"
    ch.series[0].marker.size   = 6
    wc.add_chart(ch, anchor)
    return dc+2


# ══════════════════════════════════════════════
#  GÉNÉRATION EXCEL
# ══════════════════════════════════════════════

def generate_excel(d: dict, periode: str) -> bytes:
    wb = Workbook()

    # ─────────────────────────────────────────
    #  ONGLET 1 — SYNTHÈSE
    # ─────────────────────────────────────────
    ws = wb.active
    ws.title = "Synthèse"
    ws.sheet_view.showGridLines = False
    for col, w in {1:3,2:36,3:15,4:15,5:15,6:15,7:15,8:15,9:15,10:15}.items():
        ws.column_dimensions[get_column_letter(col)].width = w

    r = 1
    ws.row_dimensions[r].height = 12; r += 1
    ws.row_dimensions[r].height = 58
    xmerge(ws, r, 2, 10,
           f"OBSERVATOIRE DE L'EMPLOI  |  ANAPEC AGADIR  |  {periode.upper()}",
           bold=True, size=15, bg=TITLE_BG, align="center")
    r += 1; ws.row_dimensions[r].height = 10; r += 1

    # KPI band (6 cartes)
    total = d["total"]
    kpis = [
        ("INSCRITS TOTAL",   total,
         f"H : {d['hommes']}  |  F : {d['femmes']}",           "DBEAFE","1E3A8A"),
        ("ACTIFS",           d["actifs"],
         f"{pct(d['actifs'],total)} du total",                   "FEF9C3","854D0E"),
        ("INSÉRÉS",          d["inseres"],
         f"H : {d['inseres_h']}  |  F : {d['inseres_f']}",      "D1FAE5","065F46"),
        ("TAUX INSERTION",   f"{d['taux_insertion']}%",
         f"H : {d['taux_insertion_h']}%  |  F : {d['taux_insertion_f']}%", "E0E7FF","3730A3"),
        ("ÂGE MÉDIAN",       f"{d['age_median']} ans" if d['age_median'] else "N/A",
         f"De {d['age_min']} à {d['age_max']} ans" if d['age_min'] else "",  "FCE7F3","831843"),
        ("INACTIFS",         d["inactifs"],
         f"{pct(d['inactifs'],total)} du total",                 "FEE2E2","991B1B"),
    ]
    for col, (lbl, val, note, bg, fg) in enumerate(kpis, start=2):
        kpi_card(ws, r, col, lbl, val, note, bg, fg)
    r += 4
    r = sp(ws, r)

    # ── Section 1 : Démographie ──
    r = sec(ws, r, "1.  DÉMOGRAPHIE  –  RÉPARTITION H / F")
    r = hdr(ws, r, ["Indicateur","Hommes","Femmes","Total","% Hommes","% Femmes"], [2,3,4,5,6,7])
    def ag(statut, key):
        return d["act_genre"].get(statut, {}).get(key, 0)
    r = drow(ws, r, ["Total inscrits", d["hommes"], d["femmes"], total, pct(d["hommes"],total), pct(d["femmes"],total)],[2,3,4,5,6,7])
    r = drow(ws, r, ["Actifs",  ag("Actif","M"),  ag("Actif","F"),  d["actifs"],  pct(ag("Actif","M"),d["actifs"]),  pct(ag("Actif","F"),d["actifs"])], [2,3,4,5,6,7], bg=ALT_BG)
    r = drow(ws, r, ["Insérés", d["inseres_h"],   d["inseres_f"],   d["inseres"], pct(d["inseres_h"],d["inseres"]),  pct(d["inseres_f"],d["inseres"])],[2,3,4,5,6,7], bg=GRN)
    r = sp(ws, r)

    # ── Section 2 : Tranches d'âge ──
    r = sec(ws, r, "2.  TRANCHES D'ÂGE")
    r = hdr(ws, r, ["Tranche d'âge","Inscrits","% total","Actifs","Insérés","Taux insertion"],[2,3,4,5,6,7])
    for i,(tr,nb) in enumerate(d["tranches_age"].items()):
        ast = d["age_statut"].get(tr,{})
        act = ast.get("Actif",0); ins = ast.get("Inséré",0)
        r = drow(ws, r, [tr, nb, pct(nb,total), act, ins, pct(ins,act+ins)],[2,3,4,5,6,7],
                 bg=ALT_BG if i%2==0 else "FFFFFF")
    r = trow(ws, r, ["TOTAL", total, "100%", d["actifs"], d["inseres"], f"{d['taux_insertion']}%"],[2,3,4,5,6,7])
    r = sp(ws, r)

    # ── Section 3 : Statut activité ──
    r = sec(ws, r, "3.  STATUT D'ACTIVITÉ")
    r = hdr(ws, r, ["Statut","Hommes","Femmes","Total","% total","Taux insertion H","Taux insertion F"],[2,3,4,5,6,7,8])
    for i,(st,nb) in enumerate(d["statut_activite"].items()):
        g = d["act_genre"].get(st,{})
        m,f_ = g.get("M",0), g.get("F",0)
        bg = GRN if st=="Inséré" else (AMB if st=="Actif" else (RED_L if st=="Inactif" else ALT_BG))
        # taux insertion de ce statut n'a sens que pour Inséré
        r = drow(ws, r, [st, m, f_, nb, pct(nb,total), "", ""], [2,3,4,5,6,7,8], bg=bg)
    r = trow(ws, r, ["TOTAL", d["hommes"], d["femmes"], total, "100%",
                     f"{d['taux_insertion_h']}%", f"{d['taux_insertion_f']}%"],[2,3,4,5,6,7,8])
    r = sp(ws, r)

    # ── Section 4 : Statut inscription ──
    r = sec(ws, r, "4.  STATUT D'INSCRIPTION")
    r = hdr(ws, r, ["Statut inscription","Nombre","% total"],[2,3,4])
    colors_si = {"Validé administrativement": GRN, "Non fiabilisé": AMB, "Déclaratif": ALT_BG}
    for st,nb in d["statut_inscription"].items():
        r = drow(ws, r, [st, nb, pct(nb,total)],[2,3,4], bg=colors_si.get(st,"FFFFFF"))
    r = trow(ws, r, ["TOTAL", total, "100%"],[2,3,4])
    r = sp(ws, r)

    # ── Section 5 : Niveaux de diplôme ──
    r = sec(ws, r, "5.  NIVEAUX DE DIPLÔME")
    r = hdr(ws, r, ["Niveau de diplôme","Hommes","Femmes","Total","% total","Taux insertion"],[2,3,4,5,6,7])
    niveaux_tries = sorted(d["niveaux_diplome"].items(), key=lambda x:-x[1])
    for i,(niv,nb) in enumerate(niveaux_tries):
        g  = d["niv_genre"].get(niv,{})
        ti = f"{d['insertion_par_niveau'].get(niv,0):.1f}%" if niv in d["insertion_par_niveau"] else "—"
        bg = AMB if niv=="Non renseigné" else (ALT_BG if i%2==0 else "FFFFFF")
        r = drow(ws, r, [niv, g.get("M",0), g.get("F",0), nb, pct(nb,total), ti],[2,3,4,5,6,7], bg=bg)
    r = trow(ws, r, ["TOTAL", d["hommes"], d["femmes"], total, "100%", f"{d['taux_insertion']}%"],[2,3,4,5,6,7])
    r = sp(ws, r)

    # ── Section 6 : Top spécialités ──
    r = sec(ws, r, "6.  TOP 15 SPÉCIALITÉS")
    r = hdr(ws, r, ["Spécialité","Nb inscrits","% total"],[2,3,4])
    for i,(sp_,nb) in enumerate(d["specialites"].items()):
        r = drow(ws, r, [sp_, nb, pct(nb,total)],[2,3,4], bg=ALT_BG if i%2==0 else "FFFFFF")
    r = sp(ws, r)

    # ── Section 7 : Taux insertion par niveau ──
    r = sec(ws, r, "7.  TAUX D'INSERTION PAR NIVEAU DE DIPLÔME")
    r = hdr(ws, r, ["Niveau de diplôme","Taux insertion","Lecture"],[2,3,4])
    for niv, taux in sorted(d["insertion_par_niveau"].items(), key=lambda x:-x[1]):
        bg = GRN if taux>=40 else (AMB if taux>=20 else RED_L)
        lecture = "✅ Fort" if taux>=40 else ("⚠️ Moyen" if taux>=20 else "🔴 Faible")
        r = drow(ws, r, [niv, f"{taux}%", lecture],[2,3,4], bg=bg)
    r = sp(ws, r)

    # ── Section 8 : Évolution inscriptions ──
    if d["inscriptions_mois"]:
        r = sec(ws, r, "8.  ÉVOLUTION DES INSCRIPTIONS PAR MOIS")
        r = hdr(ws, r, ["Mois","Nb inscriptions","% total"],[2,3,4])
        for i,(mois,nb) in enumerate(sorted(d["inscriptions_mois"].items())):
            r = drow(ws, r, [mois, nb, pct(nb,total)],[2,3,4], bg=ALT_BG if i%2==0 else "FFFFFF")
        r = trow(ws, r, ["TOTAL", total, "100%"],[2,3,4])
        r = sp(ws, r)

    # Footer
    ws.row_dimensions[r].height = 20
    xmerge(ws, r, 2, 10,
           f"Rapport généré automatiquement  |  ANAPEC Agadir  |  Observatoire de l'Emploi  |  {periode}",
           bold=False, size=9, fg="6B7280", bg="F9FAFB", align="center")

    # ─────────────────────────────────────────
    #  ONGLET 2 — GRAPHIQUES
    # ─────────────────────────────────────────
    wc = wb.create_sheet("Graphiques")
    wc.sheet_view.showGridLines = False
    wc.column_dimensions["A"].width = 1

    r = 1
    wc.row_dimensions[r].height = 44
    wc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=18)
    t = wc.cell(r, 2, f"GRAPHIQUES & VISUALISATIONS  |  ANAPEC AGADIR  |  {periode.upper()}")
    t.font = Font(bold=True, size=14, color="FFFFFF", name="Arial")
    t.fill = PatternFill("solid", start_color=TITLE_BG)
    t.alignment = Alignment(horizontal="center", vertical="center")
    r += 2

    def section_g(label):
        nonlocal r
        wc.row_dimensions[r].height = 24
        wc.merge_cells(start_row=r, start_column=2, end_row=r, end_column=18)
        c = wc.cell(r, 2, label)
        c.font = Font(bold=True, size=11, color="FFFFFF", name="Arial")
        c.fill = PatternFill("solid", start_color=SEC_BG)
        c.alignment = Alignment(horizontal="left", vertical="center")
        r += 1

    # ① Genre
    section_g("①  Démographie – Répartition Hommes / Femmes")
    add_pie(wc, f"Genre – Total ({total})", {"Hommes": d["hommes"], "Femmes": d["femmes"]}, f"B{r}", dc=20)
    add_pie(wc, f"Insérés H/F ({d['inseres']})", {"Hommes": d["inseres_h"], "Femmes": d["inseres_f"]}, f"I{r}", dc=23)
    r += 17

    # ② Statut activité
    section_g("②  Statut d'Activité")
    add_pie(wc, "Statut Activité", d["statut_activite"], f"B{r}", dc=26)
    # Barres H/F par statut
    hom_par_st = {s: g.get("M",0) for s,g in d["act_genre"].items()}
    fem_par_st = {s: g.get("F",0) for s,g in d["act_genre"].items()}
    add_bar(wc, "Actifs – Hommes", hom_par_st, f"I{r}",  w=13, h=9, horiz=False, dc=29)
    add_bar(wc, "Actifs – Femmes", fem_par_st, f"P{r}", w=13, h=9, horiz=False, dc=32)
    r += 17

    # ③ Statut inscription
    section_g("③  Statut d'Inscription")
    add_pie(wc, "Statut Inscription", d["statut_inscription"], f"B{r}", dc=35)
    r += 17

    # ④ Tranches d'âge
    section_g("④  Répartition par Tranche d'Âge")
    add_bar(wc, "Inscrits par tranche d'âge", d["tranches_age"], f"B{r}", w=20, h=11, horiz=False, dc=38)
    taux_age = {}
    for tr in d["tranches_age"]:
        ast = d["age_statut"].get(tr,{})
        ins = ast.get("Inséré",0)
        base = ast.get("Actif",0) + ins
        taux_age[tr] = round(ins/base*100,1) if base else 0
    add_bar(wc, "Taux insertion par tranche d'âge (%)", taux_age, f"L{r}", w=16, h=11, horiz=False, dc=41)
    r += 19

    # ⑤ Niveaux diplôme (top 10)
    section_g("⑤  Niveau de Diplôme – Top 10")
    top10_niv = dict(sorted(d["niveaux_diplome"].items(), key=lambda x:-x[1])[:10])
    add_bar(wc, "Inscrits par niveau de diplôme", top10_niv, f"B{r}", w=24, h=13, dc=44)
    r += 21

    # ⑥ Taux insertion par niveau
    section_g("⑥  Taux d'Insertion par Niveau de Diplôme (%)")
    ins_tri = dict(sorted(d["insertion_par_niveau"].items(), key=lambda x:-x[1]))
    add_bar(wc, "Taux insertion par niveau (%)", ins_tri, f"B{r}", w=26, h=13, dc=47)
    r += 21

    # ⑦ Top spécialités
    section_g("⑦  Top 15 Spécialités")
    add_bar(wc, "Top spécialités – Inscrits", d["specialites"], f"B{r}", w=26, h=13, dc=50)
    r += 21

    # ⑧ Évolution inscriptions
    if d["inscriptions_mois"]:
        section_g("⑧  Évolution des Inscriptions par Mois")
        add_line(wc, "Inscriptions par mois", d["inscriptions_mois"], f"B{r}", dc=53)
        r += 18

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ══════════════════════════════════════════════
#  API
# ══════════════════════════════════════════════

@app.get("/api/health")
async def health():
    return {"status": "ok", "version": "1.0"}


@app.post("/api/analyse")
async def analyse(
    periode: str        = Form(...),
    fichier: UploadFile = File(...),
):
    b = await fichier.read()
    try:
        data = analyser(b)
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=400)

    try:
        xbytes = generate_excel(data, periode)
    except Exception as e:
        return JSONResponse({"error": f"Erreur génération Excel : {e}"}, status_code=500)

    return JSONResponse({
        "data":      data,
        "periode":   periode,
        "excel_b64": base64.b64encode(xbytes).decode(),
        "filename":  f"Observatoire_Emploi_{periode.replace(' ','_')}.xlsx",
    })


# ══════════════════════════════════════════════
#  STATIC
# ══════════════════════════════════════════════

static_dir = Path(__file__).parent / "static"
if static_dir.exists():
    app.mount("/", StaticFiles(directory=str(static_dir), html=True), name="static")
