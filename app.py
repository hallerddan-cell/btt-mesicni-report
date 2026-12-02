import streamlit as st
import pandas as pd
import numpy as np
import datetime
import re
import io
import unicodedata
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="BTT Měsíční Výkaz (Kontingenční tabulky s rozbalením)", layout="wide")

# ==========================================
# VOLITELNÁ OCHRANA HESLEM (Streamlit Secrets)
# ==========================================
def nacti_secret(klic, vychozi=None):
    try:
        return st.secrets[klic]
    except Exception:
        return vychozi

def zkontroluj_heslo():
    app_pwd = nacti_secret("app_password")
    if not app_pwd:
        return True
    if st.session_state.get("prihlasen", False):
        return True
    st.title("🔒 Přihlášení – BTT Měsíční Výkaz")
    heslo = st.text_input("Zadejte heslo:", type="password")
    if st.button("Přihlásit se"):
        if heslo == app_pwd:
            st.session_state["prihlasen"] = True
            st.rerun()
        else:
            st.error("Nesprávné heslo.")
    return False

if not zkontroluj_heslo():
    st.stop()

# ==========================================
# 1. KONFIGURACE – MĚSÍCE, KONSOLIDÁTOŘI, OBCHOĎÁCI
# ==========================================
MESICE_CZ = {
    1: "LEDEN", 2: "ÚNOR", 3: "BŘEZEN", 4: "DUBEN",
    5: "KVĚTEN", 6: "ČERVEN", 7: "ČERVENEC", 8: "SRPEN",
    9: "ZÁŘÍ", 10: "ŘÍJEN", 11: "LISTOPAD", 12: "PROSINEC"
}

MESICE_TEXT_NA_CISLO = {
    "leden": 1, "led": 1, "unor": 2, "uno": 2, "brezen": 3, "bre": 3,
    "duben": 4, "dub": 4, "kveten": 5, "kve": 5, "cerven": 6, "cer": 6,
    "cervenec": 7, "cvc": 7, "srpen": 8, "srp": 8, "zari": 9, "zar": 9,
    "rijen": 10, "rij": 10, "listopad": 11, "lis": 11, "prosinec": 12, "pro": 12
}

# Pevný seznam KONSOLIDÁTORŮ (9 firem s kódy napevno + původní konsolidátoři)
KONSOLIDATORI_KODY = {
    "308504": "Huihai travel, s.r.o.",
    "308645": "APPIA TRAVEL s.r.o.",
    "305505": "CK HAD",
    "308323": "SLAN tour s.r.o.",
    "304102": "Smartwings a.s. TVS",
    "304144": 'Smartwings Poland Sp.z o.o "TVP"',
    "304146": 'Smartwings Hungary Kft. "TVL"',
    "304197": "Smartwings, a.s. - VIP SERVICE",
    "308093": "Smartwings, a.s.",
}

KONSOLIDATORI_NAZVY_NAVIC = [
    "Agentura SMART, s.r.o.",
    "Agentura SMART s.r.o.",
    "Čedok a.s.",
    "Senator Meetings & Incentives s.r.o.",
    "Silicon Factory s.r.o.",
    "White Grant s.r.o.",
]

# Pevný seznam OBCHOĎÁKŮ (systémové kódy + klíčová příjmení bez diakritiky)
OBCHODACI_KODY = {"Z76612", "Z56261", "Z69805", "Z12231"}
OBCHODACI_JMENA_KLICOVA = [
    "jandosov",   # Jandošová Petra
    "matejkov",   # Matějková Ivona
    "nekol",      # Nekola Tomáš
    "trebick",    # Třebický Tomáš
]

# Překlad systémových kódů referentů na celá jména (pro případy, kdy ve zdroji jsou jen kódy)
KODY_REFERENTI_JMENA = {
    "HM": "Martínková Hana",
    "IO": "Okrouhlíková Iva",
    "Z02424": "Tlamichová Rita",
    "Z02425": "Haller Dan",
    "Z12235": "Pešatová Helena",
    "Z12228": "Gazdová Pavlína",
    "Z56340": "Vidermanova Sabina",
    "Z56261": "Třebický Tomáš",
    "Z69805": "Nekola Tomáš",
    "Z76612": "Jandošová Petra",
    "Z12231": "Matějková Ivona",
    "Z76611": "Adamcová Marta",
    "Z72348": "Flenerová Helena",
    "Z12230": "Zuzánková Nikola",
    "Z12239": "Chumpitaz Pavlína",
    "ZC0003": "Hrubá Ludmila",
}

# Definice přesných sad sloupců podle vzoru List1
SLOUPCE_T1 = [
    "Popisky řádků", "Součet z Poč.dokl.", "Součet z Celkem",
    "Součet z Provize", "Průměr z Provize2"
]
SLOUPCE_7 = [
    "Popisky řádků", "Součet z Poč.dokl.", "Součet z Celkem",
    "Součet z Service fee", "Průměr z Service fee2",
    "Součet z Provize", "Průměr z Provize2"
]
SLOUPCE_KONS = [
    "Popisky řádků", "Součet z Poč.dokl.", "Součet z Celkem",
    "Součet z Service fee", "Součet z Provize"
]
SLOUPCE_OBCH = [
    "Popisky řádků", "Součet z Poč.dokl.", "Součet z Celkem",
    "Součet z Provize"
]
SLOUPCE_HD = [
    "Popisky řádků", "Součet z Poč.dokl.", "Součet z Celkem",
    "Součet z Service fee"
]

# ==========================================
# 2. POMOCNÉ FUNKCE PRO DETEKCI A ČIŠTĚNÍ
# ==========================================
def normalizuj_text(val):
    if pd.isna(val):
        return ""
    s = str(val).strip().lower()
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")
    s = re.sub(r"\s+", " ", s)
    return s

def normalizuj_nazev_pro_shodu(val):
    s = normalizuj_text(val)
    s = re.sub(r'[,"\'\.]', "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

KONSOLIDATORI_NAZVY_NORM = {
    normalizuj_nazev_pro_shodu(v)
    for v in list(KONSOLIDATORI_KODY.values()) + KONSOLIDATORI_NAZVY_NAVIC
}

def normalizuj_kod_org(val):
    if pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s

def je_obchodak_hodnota(val):
    if pd.isna(val):
        return False
    raw = str(val).strip().upper()
    if raw in OBCHODACI_KODY:
        return True
    norm = normalizuj_text(val)
    return any(k in norm for k in OBCHODACI_JMENA_KLICOVA)

def detekuj_obdobi(df, filename=""):
    """Automaticky určí měsíc a rok z dat v souboru (nebo záložně z názvu souboru)."""
    for col in ["Datum vytvoř.", "Datum vytvoření", "Datum"]:
        if col in df.columns:
            dt = pd.to_datetime(df[col], dayfirst=True, errors="coerce").dropna()
            if not dt.empty:
                ym = dt.dt.to_period("M").mode()
                if not ym.empty:
                    period = ym.iloc[0]
                    return f"{MESICE_CZ[period.month]} {period.year}", period.month, period.year

    fname_norm = normalizuj_text(filename)
    rok_match = re.search(r"(20\d{2})", fname_norm)
    rok = int(rok_match.group(1)) if rok_match else datetime.date.today().year
    for klic, mesic_cislo in MESICE_TEXT_NA_CISLO.items():
        if klic in fname_norm:
            return f"{MESICE_CZ[mesic_cislo]} {rok}", mesic_cislo, rok
    m_match = re.search(r"(?:^|[^0-9])(0?[1-9]|1[0-2])(?:[^0-9]|$)", fname_norm)
    if m_match:
        m = int(m_match.group(1))
        return f"{MESICE_CZ[m]} {rok}", m, rok

    d = datetime.date.today().replace(day=1) - datetime.timedelta(days=1)
    return f"{MESICE_CZ[d.month]} {d.year}", d.month, d.year

def priprav_data(df_raw, filename=""):
    df = df_raw.copy()

    # Odstranění systémových patiček a prázdných řádků
    for col_kod in ["Kód", "Zakázka"]:
        if col_kod in df.columns:
            df = df[~df[col_kod].astype(str).str.startswith("Počet")].copy()
    if "Služba" in df.columns:
        df = df.dropna(subset=["Služba"]).copy()

    obdobi_nazev, mesic, rok = detekuj_obdobi(df, filename)

    # Sjednocení klíčových sloupců organizace
    if "Název org." not in df.columns:
        for alt in ["Název org", "Organizace", "Klient"]:
            if alt in df.columns:
                df["Název org."] = df[alt]
                break
        else:
            df["Název org."] = "Neznámá organizace"

    if "Kód org." not in df.columns:
        for alt in ["Kód org", "Číslo org."]:
            if alt in df.columns:
                df["Kód org."] = df[alt]
                break

    # Numerické sloupce – Service fee necháváme s NaN (kvůli přesnému Průměru z Service fee2)
    df["Poč.dokl."] = pd.to_numeric(df["Poč.dokl."], errors="coerce").fillna(0.0) if "Poč.dokl." in df.columns else 1.0
    df["Celkem"] = pd.to_numeric(df["Celkem"], errors="coerce").fillna(0.0) if "Celkem" in df.columns else 0.0
    df["Náklady"] = pd.to_numeric(df["Náklady"], errors="coerce").fillna(0.0) if "Náklady" in df.columns else 0.0

    if "Service fee" in df.columns:
        df["Service fee"] = pd.to_numeric(df["Service fee"], errors="coerce")
    else:
        df["Service fee"] = np.nan

    if "Provize" in df.columns:
        df["Provize"] = pd.to_numeric(df["Provize"], errors="coerce").fillna(0.0)
    else:
        df["Provize"] = df["Celkem"] - df["Náklady"]

    # Normalizace klíčů organizace
    df["_kod_org"] = df["Kód org."].apply(normalizuj_kod_org) if "Kód org." in df.columns else ""
    df["_nazev_org_shoda"] = df["Název org."].apply(normalizuj_nazev_pro_shodu)

    # A) KONSOLIDÁTOŘI (kontrola přes Kód org. i přes normalizovaný Název org.)
    mask_kons_kod = df["_kod_org"].isin(set(KONSOLIDATORI_KODY.keys()))
    mask_kons_nazev = df["_nazev_org_shoda"].isin(KONSOLIDATORI_NAZVY_NORM)
    df["_je_konsolidator"] = mask_kons_kod | mask_kons_nazev

    # B) REFERENTI a OBCHOĎÁCI
    # Pokud má sloupec 'Jméno referenta' více než 1 unikátní hodnotu, obsahuje skutečná jména referentů
    sloupec_obchodak = next(
        (c for c in ["BD", "Obchodník", "Obchoďák", "Obchodnik", "Obchodak"] if c in df.columns),
        None
    )
    if "Jméno referenta" in df.columns and df["Jméno referenta"].dropna().nunique() > 1:
        sloupec_ref = "Jméno referenta"
    elif "Referent" in df.columns:
        sloupec_ref = "Referent"
    elif "Jméno referenta" in df.columns:
        sloupec_ref = "Jméno referenta"
    elif sloupec_obchodak:
        sloupec_ref = sloupec_obchodak
    else:
        df["Referent"] = "Neznámý"
        sloupec_ref = "Referent"

    df["_referent_zobraz"] = (
        df[sloupec_ref]
        .fillna("Neznámý")
        .astype(str)
        .str.strip()
        .map(lambda x: KODY_REFERENTI_JMENA.get(x, x))
    )

    mask_obch_radek = df["_referent_zobraz"].apply(je_obchodak_hodnota) | df[sloupec_ref].apply(je_obchodak_hodnota)

    if sloupec_obchodak:
        mask_obch_bd = df[sloupec_obchodak].apply(je_obchodak_hodnota)
        mask_obch_radek = mask_obch_radek | mask_obch_bd
        firmy_obch_kody = set(df.loc[mask_obch_bd & (df["_kod_org"] != ""), "_kod_org"])
        firmy_obch_nazvy = set(df.loc[mask_obch_bd & (df["_nazev_org_shoda"] != ""), "_nazev_org_shoda"])
    else:
        # Pokud není dedikovaný sloupec BD, určíme firmy přiřazené obchoďákům dle jejich zakázek
        org_stats = df.groupby("_nazev_org_shoda").agg(
            celkem_radku=("_nazev_org_shoda", "count"),
            obch_radku=("_referent_zobraz", lambda s: s.apply(je_obchodak_hodnota).sum())
        )
        firmy_obch_nazvy = set(org_stats[org_stats["obch_radku"] / org_stats["celkem_radku"] >= 0.5].index)
        firmy_obch_kody = set(df.loc[df["_nazev_org_shoda"].isin(firmy_obch_nazvy) & (df["_kod_org"] != ""), "_kod_org"])

    df["_je_obchodak"] = mask_obch_radek
    df["_je_firma_obchodaka"] = (
        df["_je_obchodak"]
        | df["_kod_org"].isin(firmy_obch_kody)
        | df["_nazev_org_shoda"].isin(firmy_obch_nazvy)
    )

    return df, obdobi_nazev, mesic, rok

# ==========================================
# 3. TVORBA KONTINGENČNÍCH TABULEK
# ==========================================
def agreguj_metriky(sub_df, cols):
    vysledek = {}
    if "Součet z Poč.dokl." in cols:
        vysledek["Součet z Poč.dokl."] = sub_df["Poč.dokl."].sum()
    if "Součet z Celkem" in cols:
        vysledek["Součet z Celkem"] = sub_df["Celkem"].sum()
    if "Součet z Service fee" in cols:
        vysledek["Součet z Service fee"] = sub_df["Service fee"].sum(min_count=1)
    if "Průměr z Service fee2" in cols:
        vysledek["Průměr z Service fee2"] = sub_df["Service fee"].mean()
    if "Součet z Provize" in cols:
        vysledek["Součet z Provize"] = sub_df["Provize"].sum()
    if "Průměr z Provize2" in cols:
        vysledek["Průměr z Provize2"] = sub_df["Provize"].mean()
    return vysledek

def vytvor_jednoduchou(df_sub, group_col, cols):
    if df_sub.empty:
        return pd.DataFrame(columns=cols)
    rows = []
    skupiny = sorted(df_sub[group_col].dropna().unique(), key=lambda x: normalizuj_text(x))
    for g in skupiny:
        sub_g = df_sub[df_sub[group_col] == g]
        row = {"Popisky řádků": g}
        row.update(agreguj_metriky(sub_g, cols))
        rows.append(row)
    tot = {"Popisky řádků": "Celkový součet"}
    tot.update(agreguj_metriky(df_sub, cols))
    rows.append(tot)
    return pd.DataFrame(rows, columns=cols)

def vytvor_hierarchickou(df_sub, parent_col, child_col, cols):
    """Vrací (DataFrame, levels), kde 0 = nadřazený řádek / celkem, 1 = podřízený rozbalovací řádek."""
    if df_sub.empty:
        return pd.DataFrame(columns=cols), []
    rows = []
    levels = []
    rodice = sorted(df_sub[parent_col].dropna().unique(), key=lambda x: normalizuj_text(x))
    for p in rodice:
        sub_p = df_sub[df_sub[parent_col] == p]
        row_p = {"Popisky řádků": p}
        row_p.update(agreguj_metriky(sub_p, cols))
        rows.append(row_p)
        levels.append(0)

        potomci = sorted(sub_p[child_col].dropna().unique(), key=lambda x: normalizuj_text(x))
        for c in potomci:
            sub_c = sub_p[sub_p[child_col] == c]
            row_c = {"Popisky řádků": f"    {c}"}
            row_c.update(agreguj_metriky(sub_c, cols))
            rows.append(row_c)
            levels.append(1)

    tot = {"Popisky řádků": "Celkový součet"}
    tot.update(agreguj_metriky(df_sub, cols))
    rows.append(tot)
    levels.append(0)
    return pd.DataFrame(rows, columns=cols), levels

# ==========================================
# 4. ZOBRAZENÍ TABULEK VE STREAMLITU (STYLING)
# ==========================================
def zobraz_tabulku_streamlit(df_tab, levels=None):
    if df_tab.empty:
        st.info("Žádná data pro tuto sekci.")
        return

    fmt = {}
    for col in df_tab.columns:
        if col == "Součet z Poč.dokl.":
            fmt[col] = "{:,.0f}"
        elif col != "Popisky řádků":
            fmt[col] = "{:,.2f}"

    def styl_radku(row):
        idx = row.name
        is_total = str(row["Popisky řádků"]) == "Celkový součet"
        is_parent = (levels is not None) and (levels[idx] == 0) and (not is_total)
        if is_total:
            return ["font-weight: bold; background-color: #D9E1F2; color: #000000;"] * len(row)
        if is_parent:
            return ["font-weight: bold; background-color: #F2F5FA; color: #000000;"] * len(row)
        return [""] * len(row)

    styled = df_tab.style.apply(styl_radku, axis=1).format(fmt, na_rep="")
    st.dataframe(styled, hide_index=True, use_container_width=True)

# ==========================================
# 5. GENERÁTOR EXCELU – JEDEN LIST 'List1' S ROZBALENÍM (+ / -)
# ==========================================
def generuj_excel_list1(sekce_seznam):
    """Vytvoří jeden list 'List1' se všemi tabulkami pod sebou jako ve vzorovém Excelu."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "List1"
    # Tlačítko "+" přímo u nadřazeného řádku (nahoře)
    ws.sheet_properties.outlinePr.summaryBelow = False

    title_font = Font(name="Calibri", size=12, bold=True, color="000000")
    header_fill = PatternFill("solid", fgColor="D9E1F2")
    header_font = Font(name="Calibri", size=11, bold=True, color="000000")
    parent_font = Font(name="Calibri", size=11, bold=True, color="000000")
    child_font = Font(name="Calibri", size=10, bold=False, color="333333")
    total_fill = PatternFill("solid", fgColor="D9E1F2")
    total_font = Font(name="Calibri", size=11, bold=True, color="000000")

    thin = Side(border_style="thin", color="8EA9DB")
    double = Side(border_style="double", color="8EA9DB")
    header_border = Border(top=thin, bottom=thin)
    total_border = Border(top=thin, bottom=double)

    cur_row = 1

    for nadpis, vpravo_text, df_tab, levels in sekce_seznam:
        if df_tab.empty:
            continue

        cols = list(df_tab.columns)
        n_cols = len(cols)

        # Nadpis sekce
        c_title = ws.cell(row=cur_row, column=1, value=nadpis)
        c_title.font = title_font
        if vpravo_text:
            c_right = ws.cell(row=cur_row, column=n_cols, value=vpravo_text)
            c_right.font = title_font
            c_right.alignment = Alignment(horizontal="right")

        cur_row += 2  # 1 prázdný řádek mezi nadpisem a hlavičkou tabulky

        # Hlavička tabulky
        for col_idx, col_name in enumerate(cols, start=1):
            cell = ws.cell(row=cur_row, column=col_idx, value=col_name)
            cell.fill = header_fill
            cell.font = header_font
            cell.border = header_border
            cell.alignment = Alignment(horizontal="left" if col_idx == 1 else "right", vertical="center")
        ws.row_dimensions[cur_row].height = 20
        cur_row += 1

        # Řádky tabulky
        for idx, (_, row) in enumerate(df_tab.iterrows()):
            level = levels[idx] if levels else 0
            is_total = str(row["Popisky řádků"]) == "Celkový součet"
            is_parent = (levels is not None) and (level == 0) and (not is_total)

            for col_idx, col_name in enumerate(cols, start=1):
                val = row[col_name]
                if pd.isna(val):
                    val = None
                elif col_idx == 1 and level == 1:
                    val = str(val).strip()

                cell = ws.cell(row=cur_row, column=col_idx, value=val)

                if col_idx == 1:
                    cell.alignment = Alignment(horizontal="left", indent=2 if level == 1 else 0)
                elif col_name == "Součet z Poč.dokl.":
                    cell.number_format = "#,##0"
                    cell.alignment = Alignment(horizontal="right")
                else:
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right")

                if is_total:
                    cell.fill = total_fill
                    cell.font = total_font
                    cell.border = total_border
                elif is_parent:
                    cell.font = parent_font
                elif level == 1:
                    cell.font = child_font
                else:
                    cell.font = Font(name="Calibri", size=11, color="000000")

            # Rozbalovací osnova (+ / -) – podřízené řádky jsou výchozím stavem sbalené
            if level == 1:
                ws.row_dimensions[cur_row].outlineLevel = 1
                ws.row_dimensions[cur_row].hidden = True

            cur_row += 1

        cur_row += 2  # 2 prázdné řádky mezi sekcemi

    # Automatická šířka sloupců A–G
    for col_idx in range(1, 8):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=col_idx).value
            if v is not None:
                if isinstance(v, (int, float)):
                    txt_len = len(f"{v:,.2f}")
                else:
                    txt_len = len(str(v))
                if txt_len > max_len:
                    max_len = txt_len
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 18), 48)

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# ==========================================
# 6. HLAVNÍ WEBOVÉ ROZHRANÍ
# ==========================================
st.title("📊 BTT Měsíční Výkaz (Kontingenční tabulky s rozbalením)")

uploaded_file = st.file_uploader("Nahrajte zdrojová data (.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    try:
        df_raw = pd.read_excel(uploaded_file)
        df, detekovane_obdobi, mesic, rok = priprav_data(df_raw, uploaded_file.name)
        st.success(f"Data byla úspěšně zpracována ({len(df)} platných řádků). Detekované období: **{detekovane_obdobi}**")

        c_opt1, c_opt2 = st.columns([2, 2])
        with c_opt1:
            obdobi_nazev = st.text_input("Období (automaticky načteno ze souboru):", value=detekovane_obdobi)
        with c_opt2:
            st.write("")
            st.write("")
            zobrazit_obchodaky = st.checkbox(
                "Zahrnout samostatnou sekci OBCHOĎÁCI (jako ve vzorovém Excelu)",
                value=True
            )

        # ------------------------------------------
        # VÝPOČET VŠECH TABULEK DLE VZORU List1
        # ------------------------------------------
        # 1. Měsíční souhrn (všechna data – 5 sloupců)
        t1_celkem = vytvor_jednoduchou(df, "Služba", SLOUPCE_T1)

        # 2. BTT PRAHA (bez Konsolidátorů a bez Obchoďáků – 7 sloupců)
        df_btt = df[(~df["_je_konsolidator"]) & (~df["_je_obchodak"])]
        t2_btt = vytvor_jednoduchou(df_btt, "Služba", SLOUPCE_7)

        # 3. REFERENTI (bez Obchoďáků a bez Konsolidátorů – 7 sloupců, rozbalení po službách)
        t3_referenti, l3_referenti = vytvor_hierarchickou(df_btt, "_referent_zobraz", "Služba", SLOUPCE_7)

        # 4. KONSOLIDÁTOŘI (všech 9 nových + původní; jen firmy přítomné v souboru – 5 sloupců)
        df_kons = df[df["_je_konsolidator"]]
        t4_kons = vytvor_jednoduchou(df_kons, "Název org.", SLOUPCE_KONS)

        # 5. OBCHOĎÁCI (4 sloupce)
        df_obch = df[df["_je_obchodak"]]
        t5_obch = vytvor_jednoduchou(df_obch, "_referent_zobraz", SLOUPCE_OBCH)

        # 6. HELPDESK (4 sloupce, rozbalení HELPDESK -> firmy)
        df_helpdesk = df[df["Služba"].astype(str).str.strip().str.upper() == "HELPDESK"].copy()
        df_helpdesk["Služba"] = "HELPDESK"
        t6_helpdesk, l6_helpdesk = vytvor_hierarchickou(df_helpdesk, "Služba", "Název org.", SLOUPCE_HD)

        # 7. KLIENTI BTT (bez Konsolidátorů a bez firem přiřazených Obchoďákům – 7 sloupců, rozbalení po službách)
        df_klienti_btt = df[(~df["_je_konsolidator"]) & (~df["_je_firma_obchodaka"])]
        t7_klienti, l7_klienti = vytvor_hierarchickou(df_klienti_btt, "Název org.", "Služba", SLOUPCE_7)

        # ------------------------------------------
        # ZOBRAZENÍ V APLIKACI (STEJNÉ POŘADÍ I SLOUPCE)
        # ------------------------------------------
        st.subheader(f"1. {obdobi_nazev} — CELKEM")
        zobraz_tabulku_streamlit(t1_celkem)

        st.subheader("2. BTT PRAHA")
        zobraz_tabulku_streamlit(t2_btt)

        st.subheader("3. REFERENTI")
        zobraz_tabulku_streamlit(t3_referenti, l3_referenti)

        st.subheader("4. KONSOLIDÁTOŘI")
        zobraz_tabulku_streamlit(t4_kons)

        cislo_sekce = 5
        if zobrazit_obchodaky:
            st.subheader(f"{cislo_sekce}. OBCHOĎÁCI")
            zobraz_tabulku_streamlit(t5_obch)
            cislo_sekce += 1

        st.subheader(f"{cislo_sekce}. HELPDESK")
        zobraz_tabulku_streamlit(t6_helpdesk, l6_helpdesk)
        cislo_sekce += 1

        st.subheader(f"{cislo_sekce}. KLIENTI BTT")
        zobraz_tabulku_streamlit(t7_klienti, l7_klienti)

        # ------------------------------------------
        # GENEROVÁNÍ EXCELU (JEDEN LIST 'List1' S ROZBALENÍM)
        # ------------------------------------------
        sekce_excel = [
            (obdobi_nazev, "CELKEM", t1_celkem, None),
            ("BTT PRAHA", None, t2_btt, None),
            ("REFERENTI", None, t3_referenti, l3_referenti),
            ("KONSOLIDÁTOŘI", None, t4_kons, None),
        ]
        if zobrazit_obchodaky:
            sekce_excel.append(("OBCHOĎÁCI", None, t5_obch, None))
        sekce_excel.extend([
            ("HELPDESK", None, t6_helpdesk, l6_helpdesk),
            ("KLIENTI BTT", None, t7_klienti, l7_klienti),
        ])

        excel_bytes = generuj_excel_list1(sekce_excel)
        obdobi_slug = normalizuj_text(obdobi_nazev).replace(" ", "_")
        nazev_souboru = f"Vysledky_BTT_{obdobi_slug}.xlsx"

        st.divider()
        st.download_button(
            label=f"📥 Stáhnout Excel ({nazev_souboru})",
            data=excel_bytes,
            file_name=nazev_souboru,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        # ------------------------------------------
        # VOLITELNÉ ODESLÁNÍ VÝKAZU E-MAILEM
        # ------------------------------------------
        smtp_cfg = nacti_secret("smtp")
        if smtp_cfg:
            st.divider()
            st.subheader("📧 Odeslat výkaz e-mailem")
            prijemce = st.text_input("E-mail příjemce:", value="")
            if st.button("🚀 Odeslat výkaz v příloze"):
                if not prijemce.strip():
                    st.warning("Zadejte prosím e-mailovou adresu příjemce.")
                else:
                    try:
                        sender = smtp_cfg["sender_email"]
                        pwd = smtp_cfg["password"]
                        server_name = smtp_cfg.get("server", "smtp.gmail.com")

                        msg = MIMEMultipart()
                        msg["From"] = sender
                        msg["To"] = prijemce.strip()
                        msg["Subject"] = f"BTT Měsíční Výkaz – {obdobi_nazev}"
                        msg.attach(
                            MIMEText(
                                f"Dobrý den,\n\nv příloze zasílám měsíční výkaz BTT za období {obdobi_nazev}.\n",
                                "plain",
                                "utf-8"
                            )
                        )

                        part = MIMEBase("application", "octet-stream")
                        part.set_payload(excel_bytes)
                        encoders.encode_base64(part)
                        part.add_header("Content-Disposition", f'attachment; filename="{nazev_souboru}"')
                        msg.attach(part)

                        s = smtplib.SMTP(server_name, 587)
                        s.starttls()
                        s.login(sender, pwd)
                        s.sendmail(sender, [prijemce.strip()], msg.as_string())
                        s.quit()
                        st.success(f"Výkaz byl úspěšně odeslán na {prijemce.strip()}.")
                    except Exception as ex:
                        st.error(f"Chyba při odesílání e-mailu: {ex}")

    except Exception as e:
        st.error(f"Chyba při zpracování souboru: {e}")
