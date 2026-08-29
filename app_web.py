"""
Application Web d'Analyse Financière
Format Comptable + Correction des dates trimestrielles
Compatible PC, Tablette et Smartphone
"""

import streamlit as st
import yfinance as yf
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import io
from datetime import datetime

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --- Configuration de la page Streamlit ---
st.set_page_config(
    page_title="Finance Pro - Analyse d'Actions",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

plt.style.use('dark_background')


# =========================================================================
# FONCTIONS UTILITAIRES
# =========================================================================
def formater_label_date(col, is_trim=False):
    """Formate une date en Année (2024) ou Trimestre (T1 24) de façon sécurisée."""
    if hasattr(col, 'strftime'):
        if is_trim:
            t = (col.month - 1) // 3 + 1
            return f"T{t} {col.strftime('%y')}"
        return col.strftime('%Y')
    return str(col)


def formater_cellule_comptable(val, devise="$"):
    if pd.isna(val) or val is None or (isinstance(val, (int, float)) and np.isnan(val)):
        return " - "
    if isinstance(val, (int, float, np.number)):
        if abs(val) < 0.001 and val != 0:
            return " - "
        val_abs = abs(val)
        txt = f"{val_abs:,.0f}".replace(",", " ")
        if val < 0:
            return f"({txt} {devise})"
        return f"{txt} {devise}"
    return str(val)


def formater_dataframe_comptable(df, devise="$", is_trim=False):
    if df is None or df.empty:
        return df
    df_formate = df.copy()
    df_formate.columns = [formater_label_date(c, is_trim) for c in df_formate.columns]
    for col in df_formate.columns:
        df_formate[col] = df_formate[col].apply(lambda x: formater_cellule_comptable(x, devise))
    return df_formate


def formater_valeur_kpi(val, devise="$", type_val="devise"):
    if pd.isna(val) or val is None:
        return "N/A"
    abs_v = abs(val)
    signe = "-" if val < 0 else ""
    if type_val == "pourcent":
        return f"{signe}{abs_v*100:.2f}%"
    elif type_val == "ratio":
        return f"{signe}{abs_v:.2f}"
    if abs_v >= 1e9: return f"{signe}{abs_v/1e9:.2f} Mds {devise}"
    elif abs_v >= 1e6: return f"{signe}{abs_v/1e6:.2f} M {devise}"
    return f"{signe}{abs_v:.2f} {devise}"


def extraire_ligne(df, aliases):
    if df is None or df.empty:
        return None
    for alias in aliases:
        if alias in df.index:
            return df.loc[alias]
    return None


# =========================================================================
# BARRE LATÉRALE
# =========================================================================
st.sidebar.title("📊 Finance Pro")
ticker_input = st.sidebar.text_input("Symbole Ticker (ex: AAPL, NVDA, MC.PA)", value="AAPL").upper().strip()

mode_freq = st.sidebar.radio("Fréquence des résultats :", ["📅 Annuel", "⏱️ Trimestriel"])
is_trim = (mode_freq == "⏱️ Trimestriel")

zoom_cours = st.sidebar.selectbox("Période boursière :", ["1M", "6M", "1A", "5A", "MAX (IPO)"], index=2)


# =========================================================================
# CHARGEMENT DES DONNÉES
# =========================================================================
@st.cache_data(ttl=3600)
def charger_donnees(ticker, zoom):
    entreprise = yf.Ticker(ticker)
    info = entreprise.info
    period_map = {"1M": "1mo", "6M": "6mo", "1A": "1y", "5A": "5y", "MAX (IPO)": "max"}
    hist = entreprise.history(period=period_map.get(zoom, "1y"))
    fin_a = entreprise.financials
    bs_a = entreprise.balance_sheet
    cf_a = entreprise.cashflow
    fin_t = entreprise.quarterly_financials
    bs_t = entreprise.quarterly_balance_sheet
    cf_t = entreprise.quarterly_cashflow
    return info, hist, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t


# =========================================================================
# EXPORT EXCEL
# =========================================================================
def generer_excel_bytes(ticker, info, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t, hist):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        if fin_a is not None and not fin_a.empty: fin_a.to_excel(writer, sheet_name="Résultat (Annuel)")
        if bs_a is not None and not bs_a.empty: bs_a.to_excel(writer, sheet_name="Bilan (Annuel)")
        if cf_a is not None and not cf_a.empty: cf_a.to_excel(writer, sheet_name="Trésorerie (Annuel)")
        if fin_t is not None and not fin_t.empty: fin_t.to_excel(writer, sheet_name="Résultat (Trimestriel)")
        if bs_t is not None and not bs_t.empty: bs_t.to_excel(writer, sheet_name="Bilan (Trimestriel)")
        if cf_t is not None and not cf_t.empty: cf_t.to_excel(writer, sheet_name="Trésorerie (Trimestriel)")
        if hist is not None and not hist.empty:
            h = hist.copy()
            h.index = h.index.strftime('%Y-%m-%d')
            h.to_excel(writer, sheet_name="Historique Cours")
        infos_df = pd.DataFrame(list(info.items()), columns=['Indicateur', 'Valeur'])
        infos_df.to_excel(writer, sheet_name="Informations Clés", index=False)

    output.seek(0)
    wb = openpyxl.load_workbook(output)

    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    index_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    index_font = Font(name="Calibri", size=10, bold=True, color="000000")
    data_font = Font(name="Calibri", size=10, color="000000")
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9')
    )
    FORMAT_COMPTABILITE = '_-* #,##0_-;[Red](* #,##0_);_-* "-"_-;_-@_-'

    for sheet in wb.sheetnames:
        ws = wb[sheet]
        for row in ws.iter_rows():
            for cell in row:
                cell.border = thin_border
                if cell.row == 1:
                    cell.fill = header_fill
                    cell.font = header_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif cell.column == 1:
                    cell.fill = index_fill
                    cell.font = index_font
                else:
                    cell.font = data_font
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = FORMAT_COMPTABILITE
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 3, 14)

    final_output = io.BytesIO()
    wb.save(final_output)
    final_output.seek(0)
    return final_output


# =========================================================================
# APPLICATION PRINCIPALE
# =========================================================================
if ticker_input:
    try:
        with st.spinner(f"Chargement des données pour {ticker_input}..."):
            info, hist, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t = charger_donnees(ticker_input, zoom_cours)

        nom_entreprise = info.get('longName', ticker_input)
        devise = info.get('currency', '$')

        st.title(f"{nom_entreprise} ({ticker_input})")

        cr = fin_t if is_trim else fin_a
        bs = bs_t if is_trim else bs_a
        cf = cf_t if is_trim else cf_a

        # Bouton Excel
        excel_data = generer_excel_bytes(ticker_input, info, fin_a, bs_a, cf_a, fin_t, bs_t, cf_t, hist)
        st.sidebar.download_button(
            label="💾 Télécharger l'Excel Pro",
            data=excel_data,
            file_name=f"Rapport_Comptable_{ticker_input}_{datetime.now().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        # KPIs
        col1, col2, col3, col4, col5, col6 = st.columns(6)
        prix = info.get('currentPrice') or info.get('regularMarketPrice', 'N/A')
        col1.metric("Prix Actuel", f"{prix} {devise}")
        col2.metric("Cap. Boursière", formater_valeur_kpi(info.get('marketCap'), devise))
        per = info.get('trailingPE')
        col3.metric("PER (P/E)", f"{per:.2f}x" if per and not np.isnan(per) else "N/A")
        eps = info.get('trailingEps')
        col4.metric("BPA (EPS)", f"{eps:.2f} {devise}" if eps and not np.isnan(eps) else "N/A")
        div = info.get('dividendYield')
        col5.metric("Dividende", f"{div*100:.2f}%" if div and not np.isnan(div) else "0.00%")
        beta = info.get('beta')
        col6.metric("Beta", f"{beta:.2f}" if beta and not np.isnan(beta) else "N/A")

        tab_cours, tab_res, tab_bilan, tab_ratios, tab_raw = st.tabs([
            "📈 Cours & Volume",
            "📊 Revenus & Marges",
            "🏦 Bilan & Trésorerie",
            "💡 Analyse & Ratios",
            "📋 Données Brutes (Format Comptable)"
        ])

        # === COURS ===
        with tab_cours:
            if not hist.empty:
                fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(12, 6), dpi=100, height_ratios=[3, 1], facecolor="#0E1117")
                ax1.set_facecolor("#161B22")
                ax1.plot(hist.index, hist['Close'], label="Clôture", color="#58A6FF", linewidth=1.5)
                if len(hist) > 50:
                    ax1.plot(hist.index, hist['Close'].rolling(50).mean(), label="MM 50j", color="#D29922", linestyle="--")
                if len(hist) > 200:
                    ax1.plot(hist.index, hist['Close'].rolling(200).mean(), label="MM 200j", color="#F85149", linestyle="--")
                ax1.set_ylabel(f"Prix ({devise})", color="white")
                ax1.legend(loc="upper left")
                ax1.grid(True, alpha=0.15)

                ax2.set_facecolor("#161B22")
                couleurs = ['#3FB950' if hist['Close'].iloc[i] >= hist['Open'].iloc[i] else '#F85149' for i in range(len(hist))]
                ax2.bar(hist.index, hist['Volume'], color=couleurs, alpha=0.7)
                ax2.set_ylabel("Volume", color="white")
                ax2.grid(True, alpha=0.15)
                st.pyplot(fig)
                plt.close(fig)

        # === REVENUS & MARGES ===
        with tab_res:
            row_ca = extraire_ligne(cr, ['Total Revenue', 'Revenue', 'TotalRevenue'])
            if cr is not None and not cr.empty and row_ca is not None:
                fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5), dpi=100, facecolor="#0E1117")
                cols = list(reversed(cr.columns))
                labels = [formater_label_date(c, is_trim) for c in cols]

                ax1.set_facecolor("#161B22")
                ca_vals = [row_ca[c]/1e9 if pd.notna(row_ca[c]) else 0 for c in cols]
                x = range(len(labels))
                ax1.bar([i - 0.17 for i in x], ca_vals, 0.35, label="CA (Mds)", color="#1F6FEB")

                row_rn = extraire_ligne(cr, ['Net Income', 'NetIncome', 'Net Income Common Stockholders'])
                if row_rn is not None:
                    rn_vals = [row_rn[c]/1e9 if pd.notna(row_rn[c]) else 0 for c in cols]
                    ax1.bar([i + 0.17 for i in x], rn_vals, 0.35, label="Résultat Net (Mds)", color="#238636")
                ax1.set_xticks(list(x))
                ax1.set_xticklabels(labels, color="white", rotation=25 if len(labels) > 4 else 0)
                ax1.legend()
                ax1.grid(True, alpha=0.15)
                ax1.set_title("CA vs Résultat Net", color="white")

                ax2.set_facecolor("#161B22")
                if row_rn is not None:
                    marges = []
                    for r, c in zip([row_rn[c] for c in cols], [row_ca[c] for c in cols]):
                        if pd.notna(r) and pd.notna(c) and c != 0:
                            m = (r / c) * 100
                            marges.append(m if not np.isnan(m) and not np.isinf(m) else 0.0)
                        else:
                            marges.append(0.0)

                    ax2.plot(labels, marges, 'o-', color="#D29922", linewidth=2, markersize=8)
                    for i, m in enumerate(marges):
                        ax2.annotate(f"{m:.1f}%", (labels[i], m), color="white",
                                     textcoords="offset points", xytext=(0, 10), ha='center')

                    # Échelle sécurisée
                    valid = [m for m in marges if pd.notna(m) and not np.isinf(m)]
                    if valid:
                        min_m, max_m = min(valid), max(valid)
                        pad = 6 if (max_m - min_m) < 10 else (max_m - min_m) * 0.3
                        y_bas, y_haut = min_m - pad, max_m + pad
                        if y_bas == y_haut:
                            y_bas -= 5
                            y_haut += 5
                        ax2.set_ylim(y_bas, y_haut)
                        if y_bas < 0 < y_haut:
                            ax2.axhline(0, color="#F85149", linestyle="--", alpha=0.7)

                    ax2.set_title("Marge Nette (%)", color="white")
                    ax2.grid(True, alpha=0.15)
                    ax2.tick_params(axis='x', rotation=25 if len(labels) > 4 else 0)

                st.pyplot(fig)
                plt.close(fig)
            else:
                st.info("Données de résultats non disponibles pour cette période.")

        # === BILAN & CASH FLOW ===
        with tab_bilan:
            if bs is not None and not bs.empty:
                fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 5), dpi=100, facecolor="#0E1117")
                cols = list(reversed(bs.columns))
                labels = [formater_label_date(c, is_trim) for c in cols]

                ax1.set_facecolor("#161B22")
                x = range(len(labels))
                row_act = extraire_ligne(bs, ['Total Assets', 'TotalAssets'])
                row_det = extraire_ligne(bs, ['Total Liabilities Net Minority Interest', 'Total Liab', 'Total Liabilities'])
                if row_act is not None:
                    ax1.bar([i - 0.17 for i in x], [row_act[c]/1e9 if pd.notna(row_act[c]) else 0 for c in cols], 0.35, label="Actifs", color="#58A6FF")
                if row_det is not None:
                    ax1.bar([i + 0.17 for i in x], [row_det[c]/1e9 if pd.notna(row_det[c]) else 0 for c in cols], 0.35, label="Passifs", color="#F85149")
                ax1.set_xticks(list(x))
                ax1.set_xticklabels(labels, color="white", rotation=25 if len(labels) > 4 else 0)
                ax1.set_title("Actifs vs Passifs (Mds)", color="white")
                ax1.legend()
                ax1.grid(True, alpha=0.15)

                ax2.set_facecolor("#161B22")
                row_fcf = extraire_ligne(cf, ['Free Cash Flow', 'FreeCashFlow'])
                if row_fcf is None and cf is not None and not cf.empty:
                    row_ops = extraire_ligne(cf, ['Operating Cash Flow', 'Total Cash From Operating Activities'])
                    row_capex = extraire_ligne(cf, ['Capital Expenditure', 'Capital Expenditures'])
                    if row_ops is not None and row_capex is not None:
                        row_fcf = row_ops + row_capex

                if row_fcf is not None:
                    cf_cols = [c for c in cols if c in row_fcf.index]
                    fcf_vals = [row_fcf[c]/1e9 if pd.notna(row_fcf[c]) else 0 for c in cf_cols]
                    labels_cf = [formater_label_date(c, is_trim) for c in cf_cols]
                    ax2.bar(labels_cf, fcf_vals, color=['#238636' if v >= 0 else '#F85149' for v in fcf_vals], alpha=0.85, width=0.4)
                    ax2.set_title("Free Cash Flow (Mds)", color="white")
                    ax2.grid(True, alpha=0.15)
                    ax2.tick_params(axis='x', rotation=25 if len(labels_cf) > 4 else 0)
                else:
                    ax2.text(0.5, 0.5, "Cash Flow non disponible", color="white", ha='center', va='center')

                st.pyplot(fig)
                plt.close(fig)
            else:
                st.info("Données de bilan non disponibles.")

        # === RATIOS ===
        with tab_ratios:
            st.subheader("💡 Analyse Fondamentale & Ratios Clés")

            def get_v(df, aliases):
                row = extraire_ligne(df, aliases)
                return row.iloc[0] if row is not None and not df.empty and pd.notna(row.iloc[0]) else None

            rev = get_v(cr, ['Total Revenue', 'Revenue'])
            ni = get_v(cr, ['Net Income', 'NetIncome'])
            eq = get_v(bs, ['Stockholders Equity', 'Total Stockholder Equity', 'Total Equity', 'Common Stock Equity'])
            ast = get_v(bs, ['Total Assets'])
            ca_a = get_v(bs, ['Current Assets', 'Total Current Assets'])
            cl_l = get_v(bs, ['Current Liabilities', 'Total Current Liabilities'])
            op_c = get_v(cf, ['Operating Cash Flow', 'Total Cash From Operating Activities'])
            cap_e = get_v(cf, ['Capital Expenditure', 'Capital Expenditures'])

            ratios = [
                ("PER (Price to Earnings)", f"{per:.2f}x" if per and not np.isnan(per) else "N/A",
                 "Nombre d'années de bénéfices payées par le marché."),
                ("Marge Nette", formater_valeur_kpi((ni/rev) if ni and rev else info.get('profitMargins'), devise, "pourcent"),
                 "Pourcentage du CA transformé en bénéfice net."),
                ("ROE (Rentabilité Capitaux Propres)", formater_valeur_kpi((ni/eq) if ni and eq else info.get('returnOnEquity'), devise, "pourcent"),
                 "Bénéfice généré par euro investi par les actionnaires."),
                ("ROA (Rentabilité Actifs)", formater_valeur_kpi((ni/ast) if ni and ast else info.get('returnOnAssets'), devise, "pourcent"),
                 "Efficacité de l'utilisation des actifs."),
                ("Ratio de Liquidité", formater_valeur_kpi((ca_a/cl_l) if ca_a and cl_l else info.get('currentRatio'), devise, "ratio"),
                 "Capacité à rembourser les dettes à court terme (> 1 = sain)."),
                ("Free Cash Flow", formater_valeur_kpi((op_c + cap_e) if op_c is not None and cap_e is not None else info.get('freeCashflow'), devise),
                 "Argent réel restant après investissements matériels."),
            ]

            for nom, val, desc in ratios:
                with st.expander(f"**{nom}** : :green[{val}]"):
                    st.write(desc)

        # === DONNÉES BRUTES ===
        with tab_raw:
            st.subheader("Compte de Résultat (Format Comptable)")
            st.dataframe(formater_dataframe_comptable(cr, devise, is_trim), use_container_width=True)

            st.subheader("Bilan Comptable")
            st.dataframe(formater_dataframe_comptable(bs, devise, is_trim), use_container_width=True)

            st.subheader("Flux de Trésorerie")
            st.dataframe(formater_dataframe_comptable(cf, devise, is_trim), use_container_width=True)

    except Exception as e:
        st.error(f"Erreur de chargement : {e}")