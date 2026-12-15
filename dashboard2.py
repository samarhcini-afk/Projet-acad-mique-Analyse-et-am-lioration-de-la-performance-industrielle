import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import warnings
warnings.filterwarnings('ignore')

# ─────────────────────────────────────────
# CONFIG PAGE
# ─────────────────────────────────────────
st.set_page_config(
    page_title="Dashboard TRS – Meubles inc.",
    page_icon="🏭",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ─────────────────────────────────────────
# THEME / CSS
# ─────────────────────────────────────────
st.markdown("""
<style>
  @import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800&display=swap');

  html, body, [class*="css"] { font-family: 'Inter', sans-serif; }

  .main { background: #F0F4F8; }

  /* Hero banner */
  .hero {
    background: linear-gradient(135deg, #0D1B2A 0%, #1A3A5C 60%, #E67E22 100%);
    border-radius: 16px;
    padding: 2rem 2.5rem;
    margin-bottom: 1.5rem;
    color: white;
  }
  .hero h1 { font-size: 2rem; font-weight: 800; margin: 0; letter-spacing: -0.5px; }
  .hero p  { font-size: 1rem; margin: 0.4rem 0 0 0; opacity: 0.8; }

  /* KPI cards */
  .kpi-card {
    background: white;
    border-radius: 14px;
    padding: 1.2rem 1.4rem;
    border-left: 5px solid #E67E22;
    box-shadow: 0 2px 12px rgba(0,0,0,0.07);
    transition: transform 0.2s;
  }
  .kpi-card:hover { transform: translateY(-3px); }
  .kpi-label { font-size: 0.75rem; font-weight: 600; color: #607080; letter-spacing: 1px; text-transform: uppercase; }
  .kpi-value { font-size: 2.2rem; font-weight: 800; color: #0D1B2A; margin: 0.2rem 0; }
  .kpi-delta { font-size: 0.85rem; font-weight: 600; }
  .kpi-delta.bad  { color: #C0392B; }
  .kpi-delta.good { color: #27AE60; }
  .kpi-delta.warn { color: #E67E22; }

  /* Section titles */
  .section-title {
    font-size: 1.1rem;
    font-weight: 700;
    color: #0D1B2A;
    padding: 0.6rem 1rem;
    background: white;
    border-radius: 10px;
    border-left: 4px solid #E67E22;
    margin: 1rem 0 0.8rem 0;
    box-shadow: 0 1px 6px rgba(0,0,0,0.06);
  }

  /* Insight boxes */
  .insight-box {
    background: white;
    border-radius: 12px;
    padding: 1rem 1.2rem;
    box-shadow: 0 1px 8px rgba(0,0,0,0.07);
    margin-top: 0.5rem;
  }
  .insight-box h4 { margin: 0 0 0.4rem 0; font-size: 0.95rem; color: #0D1B2A; }
  .insight-box p  { margin: 0; font-size: 0.85rem; color: #607080; }

  /* Sidebar */
  .css-1d391kg { background: #0D1B2A !important; }

  /* Hide streamlit default elements */
  #MainMenu { visibility: hidden; }
  footer    { visibility: hidden; }

  div[data-testid="stMetricValue"] { font-size: 1.8rem !important; font-weight: 700 !important; }
</style>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────
# LOAD & PROCESS DATA
# ─────────────────────────────────────────
@st.cache_data
def load_data():
    file = "Fichier_Données_Projet_TRS Samar Hssini.xlsx"

    # ── DÉCOUPE ──────────────────────────
    decoupe_raw = pd.read_excel(file, sheet_name="Découpe", header=None)
    col_names_d = [
        "Journée","Produit","Quantite","Rejet_Demarrage","Rejet_Qualite",
        "Panne","Arrets_Mineurs","Nettoyage","Reglage","Inspection",
        "Changement_Outil","Deplacement","Remplacement_Prev","Lubrification",
        "pause","TO","TR","TFB","TN","TU","TD","TQ","TP","TRS"
    ]
    d = decoupe_raw.iloc[2:].copy()
    d = d.iloc[:, :len(col_names_d)]
    d.columns = col_names_d
    d = d.dropna(subset=["Journée"])
    d["Journée"] = pd.to_numeric(d["Journée"], errors="coerce")
    d = d.dropna(subset=["Journée"])
    d = d[d["Journée"] <= 250]
    for col in col_names_d[2:]:
        d[col] = pd.to_numeric(d[col], errors="coerce")
    d = d.sort_values("Journée").reset_index(drop=True)

    # ── USINAGE ──────────────────────────
    usinage_raw = pd.read_excel(file, sheet_name="Usinage", header=None)
    col_names_u = [
        "Journée","Produit","Quantite","Rejet_Demarrage","Rejet_Qualite",
        "Panne","Arrets_Mineurs","Nettoyage","Reglage","Inspection",
        "Changement_Outil","Deplacement","Remplacement_Prev","Lubrification",
        "pause","TO","TR","TFB","TN","TU","TD","TQ","TP","TRS"
    ]
    u = usinage_raw.iloc[2:].copy()
    u = u.iloc[:, :len(col_names_u)]
    u.columns = col_names_u
    u = u.dropna(subset=["Journée"])
    u["Journée"] = pd.to_numeric(u["Journée"], errors="coerce")
    u = u.dropna(subset=["Journée"])
    u = u[u["Journée"] <= 250]
    for col in col_names_u[2:]:
        u[col] = pd.to_numeric(u[col], errors="coerce")
    u = u.sort_values("Journée").reset_index(drop=True)

    # ── PEINTURE ─────────────────────────
    peinture_raw = pd.read_excel(file, sheet_name="Peinture", header=None)
    col_names_p = [
        "Journée","Produit","Quantite","Rejet_Demarrage","Rejet_Qualite",
        "Panne","Arrets_Mineurs","Nettoyage","Reglage","Inspection",
        "Changement_Outil","Deplacement","Remplacement_Prev","Lubrification",
        "pause","TO","TR","TFB","TN","TU","TD","TP","TQ","TRS"
    ]
    p = peinture_raw.iloc[2:].copy()
    p = p.iloc[:, :len(col_names_p)]
    p.columns = col_names_p
    p = p.dropna(subset=["Journée"])
    p["Journée"] = pd.to_numeric(p["Journée"], errors="coerce")
    p = p.dropna(subset=["Journée"])
    p = p[p["Journée"] <= 250]
    for col in col_names_p[2:]:
        p[col] = pd.to_numeric(p[col], errors="coerce")
    p = p.sort_values("Journée").reset_index(drop=True)

    return d, u, p

d, u, p = load_data()

# ─────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────
REF = {"TRS": 0.85, "TD": 0.86, "TP": 0.95, "TQ": 0.98}
TC  = {"Découpe": 0.26, "Usinage": 0.40, "Peinture": 1.32}   # min/cycle
TO_total = 960   # min/jour (Temps d'Ouverture)
COLORS = {
    "Découpe":  "#E67E22",
    "Usinage":  "#2980B9",
    "Peinture": "#8E44AD",
    "ref":      "#27AE60",
    "bad":      "#C0392B",
    "warn":     "#E67E22",
    "good":     "#27AE60",
    "navy":     "#0D1B2A",
}

# ─────────────────────────────────────────
# HELPER: period averages
# ─────────────────────────────────────────
def period_avg(df, col, n=25):
    rows = []
    days = df["Journée"].values
    vals = df[col].values
    for start in range(0, 250, n):
        mask = (days >= start+1) & (days <= start+n)
        if mask.sum() > 0:
            rows.append({
                "Période": f"J{start+1}–J{start+n}",
                "Jours": f"{start+1}–{start+n}",
                "Centre": start + n/2,
                col: np.nanmean(vals[mask])
            })
    return pd.DataFrame(rows)

# ─────────────────────────────────────────
# COMPUTE AVERAGES
# ─────────────────────────────────────────
def dept_summary(df, dept):
    return {
        "dept": dept,
        "TRS": df["TRS"].mean(),
        "TD":  df["TD"].mean(),
        "TP":  df["TP"].mean(),
        "TQ":  df["TQ"].mean(),
        "N":   len(df),
        "Q_total": df["Quantite"].sum(),
    }

sum_d = dept_summary(d, "Découpe")
sum_u = dept_summary(u, "Usinage")
sum_p = dept_summary(p, "Peinture")
summaries = [sum_d, sum_u, sum_p]

def ecart(val, ref): return val - ref
def pct(v): return f"{v*100:.1f}%"

# ─────────────────────────────────────────
# IDENTIFY WORST INDICATOR PER DEPT
# ─────────────────────────────────────────
def worst_indicator(s):
    gaps = {
        "TD": ecart(s["TD"], REF["TD"]),
        "TP": ecart(s["TP"], REF["TP"]),
        "TQ": ecart(s["TQ"], REF["TQ"]),
    }
    worst = min(gaps, key=gaps.get)
    return worst, gaps[worst]

# ─────────────────────────────────────────
# IMPROVEMENT SCENARIO (réduire l'écart de moitié)
# ─────────────────────────────────────────
def improved_scenario(s, df):
    ind, gap = worst_indicator(s)
    ref_val = REF[ind]
    current = s[ind]
    # New value = current + |gap|/2
    new_val = current + abs(gap) / 2

    # Recalculate TRS with improved indicator
    if ind == "TD":
        new_trs = new_val * s["TP"] * s["TQ"]
    elif ind == "TP":
        new_trs = s["TD"] * new_val * s["TQ"]
    else:  # TQ
        new_trs = s["TD"] * s["TP"] * new_val

    # Gain in production
    # TU_mean = df["TU"].mean()  # temps utile moyen
    # Q_per_day_new = TU_mean / TC[s["dept"]]  (already computed in sheet)
    # Gain = (new_trs - old_trs) / old_trs * Q_total
    gain_ratio = (new_trs - s["TRS"]) / s["TRS"]
    q_gain_day = df["Quantite"].mean() * gain_ratio
    q_gain_total = df["Quantite"].sum() * gain_ratio

    return {
        "ind": ind,
        "current": current,
        "ref": ref_val,
        "gap": gap,
        "new_val": new_val,
        "old_trs": s["TRS"],
        "new_trs": new_trs,
        "gain_ratio": gain_ratio,
        "q_gain_day": q_gain_day,
        "q_gain_total": q_gain_total,
    }

scen_d = improved_scenario(sum_d, d)
scen_u = improved_scenario(sum_u, u)
scen_p = improved_scenario(sum_p, p)

# ─────────────────────────────────────────
# SIDEBAR
# ─────────────────────────────────────────
with st.sidebar:
    st.markdown("""
    <div style="text-align:center; padding: 1rem 0;">
      <div style="font-size:2.5rem;">🏭</div>
      <div style="font-weight:800; font-size:1.1rem; color:white; margin-top:0.3rem;">Meubles inc.</div>
      <div style="font-size:0.8rem; color:#8899AA;">Gestion de la Maintenance</div>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("---")
    page = st.radio(
        "*Navigation*",
        ["📊 Vue Globale", "🔍 Analyse par Atelier", "📈 Évolution TRS", "🎯 Plan d'Amélioration", "📋 Données Brutes"],
        label_visibility="visible"
    )

    st.markdown("---")
    st.markdown("*Références TPM*")
    st.markdown(f"- TRS ≥ *{REF['TRS']*100:.0f}%*")
    st.markdown(f"- TD ≥ *{REF['TD']*100:.0f}%*")
    st.markdown(f"- TP ≥ *{REF['TP']*100:.0f}%*")
    st.markdown(f"- TQ ≥ *{REF['TQ']*100:.0f}%*")

    st.markdown("---")
    st.markdown("*Temps de cycle*")
    st.markdown(f"- Découpe: *{TC['Découpe']} min/u*")
    st.markdown(f"- Usinage: *{TC['Usinage']} min/u*")
    st.markdown(f"- Peinture: *{TC['Peinture']} min/u*")

    st.markdown("---")
    st.caption("📘 Cours Gestion de la Maintenance\nA.U 2025–2026")

# ─────────────────────────────────────────
# HERO
# ─────────────────────────────────────────
st.markdown("""
<div class="hero">
  <h1>🏭 Dashboard TRS — Meubles inc.</h1>
  <p>Analyse TPM des 3 départements de production · 250 jours ouvrables · Portes de cuisine</p>
</div>
""", unsafe_allow_html=True)

# ══════════════════════════════════════════
# PAGE 1 – VUE GLOBALE
# ══════════════════════════════════════════
if page == "📊 Vue Globale":

    st.markdown('<div class="section-title">📌 Synthèse globale — TRS moyen par département</div>', unsafe_allow_html=True)

    # ── KPI Row ──────────────────────────────────────
    kpi_cols = st.columns(4)
    depts_info = [
        ("Découpe", sum_d, COLORS["Découpe"]),
        ("Usinage", sum_u, COLORS["Usinage"]),
        ("Peinture", sum_p, COLORS["Peinture"]),
    ]

    # Global avg
    global_trs = np.mean([sum_d["TRS"], sum_u["TRS"], sum_p["TRS"]])
    with kpi_cols[0]:
        delta_g = global_trs - REF["TRS"]
        color_g = "bad" if delta_g < 0 else "good"
        st.markdown(f"""
        <div class="kpi-card" style="border-left-color:#0D1B2A;">
          <div class="kpi-label">TRS Moyen Global</div>
          <div class="kpi-value">{pct(global_trs)}</div>
          <div class="kpi-delta {color_g}">{'▼' if delta_g<0 else '▲'} {abs(delta_g)*100:.1f}% vs objectif 85%</div>
        </div>""", unsafe_allow_html=True)

    for i, (dept, s, col) in enumerate(depts_info):
        delta = s["TRS"] - REF["TRS"]
        color_cls = "bad" if delta < 0 else "good"
        with kpi_cols[i+1]:
            st.markdown(f"""
            <div class="kpi-card" style="border-left-color:{col};">
              <div class="kpi-label">TRS — {dept}</div>
              <div class="kpi-value" style="color:{col};">{pct(s['TRS'])}</div>
              <div class="kpi-delta {color_cls}">{'▼' if delta<0 else '▲'} {abs(delta)*100:.1f}% vs 85%</div>
            </div>""", unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # ── Radar Chart ──────────────────────────────────
    col1, col2 = st.columns([1.2, 1])

    with col1:
        st.markdown('<div class="section-title">🎯 Comparaison multi-indicateurs vs Références</div>', unsafe_allow_html=True)

        categories = ["TD", "TP", "TQ", "TRS"]
        refs_vals = [REF["TD"], REF["TP"], REF["TQ"], REF["TRS"]]

        fig_radar = go.Figure()
        for dept, s, col in depts_info:
            vals = [s["TD"], s["TP"], s["TQ"], s["TRS"]]
            fig_radar.add_trace(go.Scatterpolar(
                r=[v*100 for v in vals] + [vals[0]*100],
                theta=categories + [categories[0]],
                name=dept,
                line=dict(color=col, width=2.5),
                fill='toself',
                fillcolor=col,
                opacity=0.15,
            ))
        # Reference
        fig_radar.add_trace(go.Scatterpolar(
            r=[v*100 for v in refs_vals] + [refs_vals[0]*100],
            theta=categories + [categories[0]],
            name="Référence TPM",
            line=dict(color=COLORS["ref"], width=3, dash="dash"),
            fill='none',
        ))
        fig_radar.update_layout(
            polar=dict(
                radialaxis=dict(visible=True, range=[30, 100], ticksuffix="%", gridcolor="#E0E8F0"),
                angularaxis=dict(gridcolor="#E0E8F0"),
                bgcolor="white",
            ),
            legend=dict(x=0.8, y=1.1, font=dict(size=11)),
            paper_bgcolor="white",
            height=380,
            margin=dict(l=40, r=40, t=30, b=20),
        )
        st.plotly_chart(fig_radar, width='stretch')

    with col2:
        st.markdown('<div class="section-title">📊 Écarts aux références (points %)</div>', unsafe_allow_html=True)

        ind_list = ["TRS", "TD", "TP", "TQ"]
        ref_list = [REF["TRS"], REF["TD"], REF["TP"], REF["TQ"]]

        fig_gap = go.Figure()
        x_labels = []
        colors_bar = []
        y_vals = []

        for dept, s, col in depts_info:
            for ind, ref in zip(ind_list, ref_list):
                gap_val = (s[ind] - ref) * 100
                x_labels.append(f"{dept}<br>{ind}")
                y_vals.append(gap_val)
                colors_bar.append(col if gap_val >= 0 else COLORS["bad"])

        fig_gap.add_trace(go.Bar(
            x=x_labels, y=y_vals,
            marker_color=colors_bar,
            text=[f"{v:+.1f}%" for v in y_vals],
            textposition="outside",
            textfont=dict(size=9),
        ))
        fig_gap.add_hline(y=0, line_color=COLORS["navy"], line_width=2)
        fig_gap.update_layout(
            paper_bgcolor="white", plot_bgcolor="white",
            height=380,
            xaxis=dict(title=None, tickfont=dict(size=9), gridcolor="#F0F4F8"),
            yaxis=dict(title="Écart (pts %)", gridcolor="#F0F4F8", zeroline=False),
            margin=dict(l=20, r=20, t=20, b=20),
            showlegend=False,
        )
        st.plotly_chart(fig_gap, width='stretch')

    # ── Summary table ────────────────────────────────
    st.markdown('<div class="section-title">📋 Tableau de bord comparatif des indicateurs</div>', unsafe_allow_html=True)

    rows = []
    for dept, s, _ in depts_info:
        w_ind, w_gap = worst_indicator(s)
        rows.append({
            "Département": dept,
            "TRS (%)": f"{s['TRS']*100:.2f}%",
            "TD (%)": f"{s['TD']*100:.2f}%",
            "TP (%)": f"{s['TP']*100:.2f}%",
            "TQ (%)": f"{s['TQ']*100:.2f}%",
            "Écart TRS": f"{(s['TRS']-REF['TRS'])*100:+.1f} pts",
            "Écart TD": f"{(s['TD']-REF['TD'])*100:+.1f} pts",
            "Écart TP": f"{(s['TP']-REF['TP'])*100:+.1f} pts",
            "Écart TQ": f"{(s['TQ']-REF['TQ'])*100:+.1f} pts",
            "⚠ Indicateur critique": w_ind,
            "Écart critique": f"{w_gap*100:+.1f} pts",
        })
    df_table = pd.DataFrame(rows)
    st.dataframe(df_table, width='stretch', hide_index=True)

    # ── Insight boxes ────────────────────────────────
    st.markdown('<div class="section-title">💡 Analyses et constats</div>', unsafe_allow_html=True)
    ins_cols = st.columns(3)

    insights = [
        ("🔴 Découpe", COLORS["Découpe"],
         f"TRS moyen = {pct(sum_d['TRS'])} — loin de l'objectif (85%). "
         f"Indicateur critique : *{scen_d['ind']}* ({pct(sum_d[scen_d['ind']])} vs {pct(REF[scen_d['ind']])}). "
         "Pertes de disponibilité dues principalement aux pannes et arrêts non planifiés."),
        ("🔵 Usinage", COLORS["Usinage"],
         f"TRS moyen = {pct(sum_u['TRS'])} — très faible. "
         f"Indicateur critique : *{scen_u['ind']}* ({pct(sum_u[scen_u['ind']])} vs {pct(REF[scen_u['ind']])}). "
         "La performance chute à cause des micro-arrêts fréquents des broches (usure fraises)."),
        ("🟣 Peinture", COLORS["Peinture"],
         f"TRS moyen = {pct(sum_p['TRS'])} — performance insuffisante. "
         f"Indicateur critique : *{scen_p['ind']}* ({pct(sum_p[scen_p['ind']])} vs {pct(REF[scen_p['ind']])}). "
         "Qualité impactée par variation de pression compresseur et défauts de couverture."),
    ]
    for col_idx, (title, color, text) in enumerate(insights):
        with ins_cols[col_idx]:
            st.markdown(f"""
            <div class="insight-box" style="border-top: 4px solid {color}; border-radius:12px; padding:1rem;">
              <h4 style="color:{color};">{title}</h4>
              <p>{text}</p>
            </div>""", unsafe_allow_html=True)

# ══════════════════════════════════════════
# PAGE 2 – ANALYSE PAR ATELIER
# ══════════════════════════════════════════
elif page == "🔍 Analyse par Atelier":

    dept_sel = st.selectbox("*Choisir le département*", ["Découpe", "Usinage", "Peinture"])
    df_sel   = {"Découpe": d, "Usinage": u, "Peinture": p}[dept_sel]
    s_sel    = {"Découpe": sum_d, "Usinage": sum_u, "Peinture": sum_p}[dept_sel]
    col_dept = COLORS[dept_sel]

    st.markdown(f'<div class="section-title">📌 {dept_sel} — Indicateurs moyens sur 250 jours</div>', unsafe_allow_html=True)

    k1, k2, k3, k4 = st.columns(4)
    kpi_data = [
        (k1, "TRS", s_sel["TRS"], REF["TRS"]),
        (k2, "TD",  s_sel["TD"],  REF["TD"]),
        (k3, "TP",  s_sel["TP"],  REF["TP"]),
        (k4, "TQ",  s_sel["TQ"],  REF["TQ"]),
    ]
    for col_k, ind, val, ref in kpi_data:
        gap = val - ref
        cls = "bad" if gap < 0 else "good"
        with col_k:
            st.markdown(f"""
            <div class="kpi-card" style="border-left-color:{col_dept};">
              <div class="kpi-label">{ind}</div>
              <div class="kpi-value" style="color:{'#C0392B' if gap<0 else '#27AE60'};">{pct(val)}</div>
              <div class="kpi-delta {cls}">{'▼' if gap<0 else '▲'} {abs(gap)*100:.1f} pts vs {pct(ref)}</div>
            </div>""", unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # ── Waterfall chart of losses ──────────────────
    col_a, col_b = st.columns(2)

    with col_a:
        st.markdown('<div class="section-title">⚡ Décomposition des pertes (min/jour moyen)</div>', unsafe_allow_html=True)

        loss_cols = ["Panne", "Arrets_Mineurs", "Reglage", "Nettoyage",
                     "Inspection", "Changement_Outil", "Deplacement",
                     "Remplacement_Prev", "Lubrification"]
        loss_means = {}
        for lc in loss_cols:
            if lc in df_sel.columns:
                v = df_sel[lc].mean()
                if not np.isnan(v) and v > 0:
                    loss_means[lc.replace("_", " ")] = v

        loss_labels = list(loss_means.keys())
        loss_vals   = list(loss_means.values())
        loss_sorted = sorted(zip(loss_vals, loss_labels), reverse=True)
        lv, ll = zip(*loss_sorted) if loss_sorted else ([], [])

        fig_losses = go.Figure(go.Bar(
            x=list(lv), y=list(ll),
            orientation="h",
            marker=dict(
                color=list(lv),
                colorscale=[[0, "#FEF9E7"], [0.5, col_dept], [1, COLORS["bad"]]],
                showscale=False,
            ),
            text=[f"{v:.1f} min" for v in lv],
            textposition="outside",
        ))
        fig_losses.update_layout(
            paper_bgcolor="white", plot_bgcolor="white",
            height=340, margin=dict(l=10, r=40, t=20, b=20),
            xaxis=dict(title="Minutes/jour", gridcolor="#F0F4F8"),
            yaxis=dict(title=None),
        )
        st.plotly_chart(fig_losses, width='stretch')

    with col_b:
        st.markdown('<div class="section-title">📊 Répartition Qualité — Bons vs Rebuts</div>', unsafe_allow_html=True)

        q_good   = df_sel["Quantite"].mean() - df_sel["Rejet_Qualite"].mean() - df_sel["Rejet_Demarrage"].mean()
        q_demarr = df_sel["Rejet_Demarrage"].mean()
        q_qual   = df_sel["Rejet_Qualite"].mean()

        fig_pie = go.Figure(go.Pie(
            labels=["Pièces conformes", "Rejets qualité", "Rejets démarrage"],
            values=[q_good, q_qual, q_demarr],
            hole=0.5,
            marker=dict(colors=[col_dept, COLORS["bad"], COLORS["warn"]]),
            textinfo="label+percent",
            insidetextorientation="radial",
        ))
        fig_pie.update_layout(
            paper_bgcolor="white",
            height=340,
            margin=dict(l=20, r=20, t=20, b=20),
            legend=dict(orientation="h", x=0.1, y=-0.15),
            annotations=[dict(text=f"Qualité<br>{pct(s_sel['TQ'])}", x=0.5, y=0.5,
                              font_size=14, showarrow=False, font_color="#0D1B2A")],
        )
        st.plotly_chart(fig_pie, width='stretch')

    # ── Box plots ──────────────────────────────────
    st.markdown('<div class="section-title">📦 Distribution des indicateurs sur 250 jours</div>', unsafe_allow_html=True)

    fig_box = go.Figure()
    for ind, label in [("TD","Disponibilité"), ("TP","Performance"), ("TQ","Qualité"), ("TRS","TRS Global")]:
        if ind in df_sel.columns:
            vals = df_sel[ind].dropna() * 100
            fig_box.add_trace(go.Box(
                y=vals, name=label, boxmean=True,
                marker_color=col_dept,
                line=dict(color=COLORS["navy"]),
            ))

    for ind, ref_val, label in [("TD", REF["TD"]*100, "Réf TD"),
                                  ("TP", REF["TP"]*100, "Réf TP"),
                                  ("TQ", REF["TQ"]*100, "Réf TQ"),
                                  ("TRS", REF["TRS"]*100, "Réf TRS")]:
        fig_box.add_hline(y=ref_val, line_dash="dot", line_color=COLORS["ref"],
                          annotation_text=f"{label}={ref_val:.0f}%",
                          annotation_font=dict(size=9, color=COLORS["ref"]))

    fig_box.update_layout(
        paper_bgcolor="white", plot_bgcolor="white",
        height=360, margin=dict(l=20, r=20, t=20, b=20),
        yaxis=dict(title="%", gridcolor="#F0F4F8"),
        showlegend=False,
    )
    st.plotly_chart(fig_box, width='stretch')

# ══════════════════════════════════════════
# PAGE 3 – ÉVOLUTION TRS
# ══════════════════════════════════════════
elif page == "📈 Évolution TRS":

    st.markdown('<div class="section-title">📈 Évolution du TRS sur 250 jours — par période de 25 jours</div>', unsafe_allow_html=True)

    # ── Périodes de 25 jours ──────────────────────
    periods_d = period_avg(d, "TRS")
    periods_u = period_avg(u, "TRS")
    periods_p = period_avg(p, "TRS")

    fig_evo = go.Figure()
    for dept, periods, col in [("Découpe", periods_d, COLORS["Découpe"]),
                                 ("Usinage", periods_u, COLORS["Usinage"]),
                                 ("Peinture", periods_p, COLORS["Peinture"])]:
        fig_evo.add_trace(go.Scatter(
            x=periods["Période"], y=periods["TRS"]*100,
            name=dept, mode="lines+markers+text",
            line=dict(color=col, width=2.5),
            marker=dict(size=9, symbol="circle"),
            text=[f"{v:.1f}%" for v in periods["TRS"]*100],
            textposition="top center",
            textfont=dict(size=9),
        ))

    fig_evo.add_hline(y=85, line_dash="dash", line_color=COLORS["ref"],
                      annotation_text="Objectif TRS = 85%",
                      annotation_font=dict(color=COLORS["ref"], size=11))
    fig_evo.update_layout(
        paper_bgcolor="white", plot_bgcolor="white",
        height=420, margin=dict(l=20, r=20, t=20, b=60),
        xaxis=dict(title="Période", tickangle=-30, gridcolor="#F0F4F8"),
        yaxis=dict(title="TRS (%)", range=[25, 95], gridcolor="#F0F4F8"),
        legend=dict(orientation="h", y=-0.25, x=0.3),
    )
    st.plotly_chart(fig_evo, width='stretch')

    # Observation
    st.info("""
    *📌 Observation clé :* On remarque une *tendance baissière progressive* sur les 3 départements.  
    - La *Découpe* part de ~62% et descend vers ~40% en fin d'année → dégradation de la disponibilité (pannes cumulées).  
    - L'*Usinage* montre le TRS le plus bas (~30–45%) → performance chroniquement insuffisante.  
    - La *Peinture* oscille entre 50% et 30% avec une chute notable → accumulation des défauts de qualité.  
    Cette tendance confirme l'usure progressive des machines vieillissantes sans maintenance préventive suffisante.
    """)

    # ── Évolution détaillée par indicateur ────────
    st.markdown('<div class="section-title">🔎 Évolution par indicateur — choisir un département</div>', unsafe_allow_html=True)

    dept_sel2 = st.selectbox("Département", ["Découpe", "Usinage", "Peinture"], key="dept_evo")
    df_sel2 = {"Découpe": d, "Usinage": u, "Peinture": p}[dept_sel2]
    col_dep2 = COLORS[dept_sel2]

    fig_detail = make_subplots(rows=2, cols=2,
                                subplot_titles=["TD – Disponibilité", "TP – Performance",
                                                "TQ – Qualité", "TRS Global"],
                                shared_xaxes=False)

    positions = [(1,1,"TD",REF["TD"]), (1,2,"TP",REF["TP"]),
                 (2,1,"TQ",REF["TQ"]), (2,2,"TRS",REF["TRS"])]

    for row, col_n, ind, ref_val in positions:
        periods_det = period_avg(df_sel2, ind)
        fig_detail.add_trace(go.Scatter(
            x=periods_det["Période"], y=periods_det[ind]*100,
            mode="lines+markers", name=ind,
            line=dict(color=col_dep2, width=2),
            marker=dict(size=7),
        ), row=row, col=col_n)
        fig_detail.add_hline(y=ref_val*100, line_dash="dot",
                              line_color=COLORS["ref"], row=row, col=col_n)

    fig_detail.update_layout(
        paper_bgcolor="white", plot_bgcolor="white",
        height=500, margin=dict(l=20, r=20, t=40, b=60),
        showlegend=False,
    )
    fig_detail.update_xaxes(tickangle=-45, tickfont=dict(size=8))
    fig_detail.update_yaxes(gridcolor="#F0F4F8", ticksuffix="%")
    st.plotly_chart(fig_detail, width='stretch')

    # ── Daily raw chart (zoom possible) ───────────
    st.markdown('<div class="section-title">📅 TRS journalier — tous départements</div>', unsafe_allow_html=True)

    fig_daily = go.Figure()
    for dept, df_dept, col in [("Découpe", d, COLORS["Découpe"]),
                                 ("Usinage", u, COLORS["Usinage"]),
                                 ("Peinture", p, COLORS["Peinture"])]:
        fig_daily.add_trace(go.Scatter(
            x=df_dept["Journée"], y=df_dept["TRS"]*100,
            name=dept, mode="lines",
            line=dict(color=col, width=1.2),
            opacity=0.7,
        ))
    fig_daily.add_hline(y=85, line_dash="dash", line_color=COLORS["ref"],
                         annotation_text="Objectif 85%")
    fig_daily.update_layout(
        paper_bgcolor="white", plot_bgcolor="white",
        height=350, margin=dict(l=20, r=20, t=20, b=60),
        xaxis=dict(title="Journée", gridcolor="#F0F4F8", rangeslider_visible=True),
        yaxis=dict(title="TRS (%)", gridcolor="#F0F4F8"),
        legend=dict(orientation="h", y=-0.35),
    )
    st.plotly_chart(fig_daily, width='stretch')

# ══════════════════════════════════════════
# PAGE 4 – PLAN D'AMÉLIORATION
# ══════════════════════════════════════════
elif page == "🎯 Plan d'Amélioration":

    st.markdown('<div class="section-title">🎯 Analyse des écarts & Scénario d\'amélioration (réduction de l\'écart de moitié)</div>', unsafe_allow_html=True)

    # ── Tableau des écarts ─────────────────────────
    rows_imp = []
    for dept, s, scen, col in [("Découpe", sum_d, scen_d, COLORS["Découpe"]),
                                 ("Usinage", sum_u, scen_u, COLORS["Usinage"]),
                                 ("Peinture", sum_p, scen_p, COLORS["Peinture"])]:
        rows_imp.append({
            "Département": dept,
            "Indicateur critique": scen["ind"],
            "Valeur actuelle": pct(scen["current"]),
            "Référence": pct(scen["ref"]),
            "Écart actuel": f"{scen['gap']*100:.1f} pts",
            "Amélioration (½ écart)": f"+{abs(scen['gap'])/2*100:.1f} pts",
            "Nouvelle valeur": pct(scen["new_val"]),
            "TRS actuel": pct(scen["old_trs"]),
            "Nouveau TRS": pct(scen["new_trs"]),
            "Gain TRS": f"+{(scen['new_trs']-scen['old_trs'])*100:.1f} pts",
            "Gain unités/jour": f"+{scen['q_gain_day']:.0f} u/j",
            "Gain total (250j)": f"+{scen['q_gain_total']:.0f} unités",
        })
    df_imp = pd.DataFrame(rows_imp)
    st.dataframe(df_imp, width='stretch', hide_index=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # ── Before/After charts ────────────────────────
    st.markdown('<div class="section-title">📊 Avant / Après amélioration par département</div>', unsafe_allow_html=True)

    fig_ba = make_subplots(rows=1, cols=3,
                            subplot_titles=["Découpe", "Usinage", "Peinture"],
                            shared_yaxes=True)

    scenarios = [(scen_d, sum_d, COLORS["Découpe"], 1),
                 (scen_u, sum_u, COLORS["Usinage"], 2),
                 (scen_p, sum_p, COLORS["Peinture"], 3)]

    for scen, s, col, col_n in scenarios:
        ind = scen["ind"]
        labels = [f"{ind}<br>actuel", f"{ind}<br>amélioré", "TRS<br>actuel", "TRS<br>amélioré"]
        values_before = [scen["current"]*100, None, scen["old_trs"]*100, None]
        values_after  = [None, scen["new_val"]*100, None, scen["new_trs"]*100]
        refs_line     = [REF[ind]*100, REF[ind]*100, REF["TRS"]*100, REF["TRS"]*100]

        x = [0, 1, 2, 3]
        colors_bar = [col, COLORS["good"], col, COLORS["good"]]

        fig_ba.add_trace(go.Bar(
            x=labels,
            y=[scen["current"]*100, scen["new_val"]*100,
               scen["old_trs"]*100, scen["new_trs"]*100],
            marker_color=[col, COLORS["good"], 'rgba(230, 126, 34, 0.5)', 'rgba(39, 174, 96, 0.5)'],
            text=[f"{v:.1f}%" for v in [scen["current"]*100, scen["new_val"]*100,
                                          scen["old_trs"]*100, scen["new_trs"]*100]],
            textposition="outside",
            textfont=dict(size=10),
            showlegend=False,
        ), row=1, col=col_n)

    fig_ba.add_hline(y=REF["TRS"]*100, line_dash="dash", line_color=COLORS["ref"],
                      annotation_text=f"Obj TRS={REF['TRS']*100:.0f}%")
    fig_ba.add_hline(y=REF["TD"]*100, line_dash="dot", line_color="#95A5A6",
                      annotation_text=f"Obj TD={REF['TD']*100:.0f}%")
    fig_ba.add_hline(y=REF["TP"]*100, line_dash="dot", line_color="#BDC3C7",
                      annotation_text=f"Obj TP={REF['TP']*100:.0f}%")

    fig_ba.update_layout(
        paper_bgcolor="white", plot_bgcolor="white",
        height=420, margin=dict(l=20, r=20, t=50, b=20),
        yaxis=dict(range=[0, 115], ticksuffix="%", gridcolor="#F0F4F8"),
    )
    st.plotly_chart(fig_ba, width='stretch')

    # ── Gain quantités ────────────────────────────
    st.markdown('<div class="section-title">📦 Gains quantifiés en production</div>', unsafe_allow_html=True)

    g1, g2, g3 = st.columns(3)
    for col_k, (dept, scen, col) in zip([g1,g2,g3],
                                          [("Découpe", scen_d, COLORS["Découpe"]),
                                           ("Usinage", scen_u, COLORS["Usinage"]),
                                           ("Peinture", scen_p, COLORS["Peinture"])]):
        with col_k:
            st.markdown(f"""
            <div style="background:white; border-radius:14px; padding:1.2rem; border-top: 5px solid {col};
                        box-shadow:0 2px 12px rgba(0,0,0,0.07); margin-bottom:1rem;">
              <div style="font-size:0.8rem; font-weight:600; color:#607080; letter-spacing:1px;">{dept.upper()}</div>
              <div style="font-size:1.1rem; font-weight:700; color:#0D1B2A; margin:0.5rem 0;">
                Levier : <span style="color:{col};">{scen['ind']}</span>
              </div>
              <div style="font-size:0.9rem; color:#607080;">
                {pct(scen['current'])} → <strong style="color:#27AE60;">{pct(scen['new_val'])}</strong>
              </div>
              <div style="font-size:0.9rem; color:#607080; margin-top:0.3rem;">
                TRS : {pct(scen['old_trs'])} → <strong style="color:#27AE60;">{pct(scen['new_trs'])}</strong>
              </div>
              <hr style="border:none; border-top:1px solid #E0E8F0; margin:0.8rem 0;">
              <div style="font-size:1.3rem; font-weight:800; color:#27AE60;">
                +{scen['q_gain_day']:.0f} unités/jour
              </div>
              <div style="font-size:0.85rem; color:#607080;">
                soit +{scen['q_gain_total']:.0f} unités sur 250 jours
              </div>
            </div>""", unsafe_allow_html=True)

    # ── Plan d'action détaillé ─────────────────────
    st.markdown('<div class="section-title">🔧 Plan d\'actions recommandées</div>', unsafe_allow_html=True)

    actions = {
        "Découpe": {
            "ind": scen_d["ind"],
            "color": COLORS["Découpe"],
            "causes": [
                "Pannes fréquentes de la scie à panneaux (machines usagées)",
                "Lames émoussées sans remplacement systématique",
                "Arrêts mineurs non tracés",
                "Réglages dérive machine non standardisés"
            ],
            "solutions": [
                "🔧 Mettre en place un plan de maintenance préventive hebdomadaire",
                "📅 Remplacer les lames selon un intervalle fixe (ex: toutes les 200h)",
                "📊 Implémenter un système de suivi GMAO des arrêts",
                "📋 Standardiser les procédures de réglage (fiche opératoire)",
                "🏭 Appliquer la méthode TPM — pilier maintenance autonome"
            ]
        },
        "Usinage": {
            "ind": scen_u["ind"],
            "color": COLORS["Usinage"],
            "causes": [
                "Micro-arrêts fréquents des 2 broches (fraises usées)",
                "Changement d'outils long et non planifié",
                "Décalage et désalignement non détectés",
                "Absence de maintenance préventive des broches"
            ],
            "solutions": [
                "🔧 Planifier le remplacement des fraises avant usure critique",
                "⚡ Appliquer le SMED pour réduire les temps de changement d'outil",
                "📡 Installer des capteurs de vibration pour détecter l'usure",
                "📋 Créer des fiches de contrôle quotidiennes des broches",
                "🤖 Étudier l'automatisation du chargement/déchargement"
            ]
        },
        "Peinture": {
            "ind": scen_p["ind"],
            "color": COLORS["Peinture"],
            "causes": [
                "Pression compresseur irrégulière → mauvaise couverture",
                "Synchronisation des 5 pistolets défaillante",
                "Temps de séchage insuffisant entre couches",
                "Variabilité qualité de la peinture (fournisseur)"
            ],
            "solutions": [
                "🔧 Maintenance préventive mensuelle du compresseur",
                "📊 Contrôle automatique de la pression (régulateur digital)",
                "🎯 Standardiser les paramètres de pulvérisation par modèle",
                "⏱ Optimiser les temps de séchage (tunnels de séchage)",
                "📋 Cahier des charges fournisseur peinture strict"
            ]
        }
    }

    for dept_name, info in actions.items():
        with st.expander(f"*{dept_name}* — Axe d'amélioration : {info['ind']}", expanded=True):
            c1, c2 = st.columns(2)
            with c1:
                st.markdown(f"*🔴 Causes identifiées :*")
                for cause in info["causes"]:
                    st.markdown(f"- {cause}")
            with c2:
                st.markdown(f"*✅ Actions recommandées :*")
                for sol in info["solutions"]:
                    st.markdown(f"- {sol}")

# ══════════════════════════════════════════
# PAGE 5 – DONNÉES BRUTES
# ══════════════════════════════════════════
elif page == "📋 Données Brutes":

    st.markdown('<div class="section-title">📋 Données brutes — consultation et filtrage</div>', unsafe_allow_html=True)

    dept_raw = st.selectbox("Département", ["Découpe", "Usinage", "Peinture"])
    df_raw = {"Découpe": d, "Usinage": u, "Peinture": p}[dept_raw]

    col_r1, col_r2 = st.columns(2)
    with col_r1:
        j_min, j_max = st.slider("Filtre journées", 1, 250, (1, 250))
    with col_r2:
        produit_filter = st.multiselect("Filtre Produit", df_raw["Produit"].dropna().unique().tolist(),
                                         default=df_raw["Produit"].dropna().unique().tolist())

    df_filtered = df_raw[(df_raw["Journée"] >= j_min) & (df_raw["Journée"] <= j_max)]
    if produit_filter:
        df_filtered = df_filtered[df_filtered["Produit"].isin(produit_filter)]

    # Stats summary
    st.markdown(f"*{len(df_filtered)} jours sélectionnés*")
    stats_cols = st.columns(4)
    for col_s, (ind, ref) in zip(stats_cols, [("TRS",REF["TRS"]),("TD",REF["TD"]),("TP",REF["TP"]),("TQ",REF["TQ"])]):
        val = df_filtered[ind].mean()
        gap = val - ref
        with col_s:
            st.metric(label=ind, value=pct(val),
                      delta=f"{gap*100:+.1f}% vs réf",
                      delta_color="normal")

    # Display table with highlights
    display_cols = ["Journée", "Produit", "Quantite", "TD", "TP", "TQ", "TRS"]
    df_disp = df_filtered[display_cols].copy()
    df_disp["TD"] = df_disp["TD"].map(lambda x: f"{x*100:.1f}%" if pd.notna(x) else "")
    df_disp["TP"] = df_disp["TP"].map(lambda x: f"{x*100:.1f}%" if pd.notna(x) else "")
    df_disp["TQ"] = df_disp["TQ"].map(lambda x: f"{x*100:.1f}%" if pd.notna(x) else "")
    df_disp["TRS"]= df_disp["TRS"].map(lambda x: f"{x*100:.1f}%" if pd.notna(x) else "")
    df_disp["Quantite"] = df_disp["Quantite"].map(lambda x: f"{int(x):,}" if pd.notna(x) else "")

    st.dataframe(df_disp.rename(columns={"Quantite": "Qté produite"}),
                 width='stretch', hide_index=True, height=400)

    # Download
    csv = df_filtered.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="⬇️ Télécharger les données filtrées (CSV)",
        data=csv,
        file_name=f"TRS_{dept_raw}_J{j_min}-J{j_max}.csv",
        mime="text/csv",
    )