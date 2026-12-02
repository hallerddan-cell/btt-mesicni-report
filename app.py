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

st.set_page_config(page_title="BTT Měsíční Výkaz", layout="wide")

# ==========================================
# VOLITELNÁ OCHRANA HESLEM (přes Streamlit Secrets)
# ==========================================
def nacti_secret(klic, vychozi=None):
    try:
        return st.secrets[klic]
    except Exception:
        return vychozi

def zkontroluj_heslo():
    """Pokud je v Secrets nastaveno 'app_password', vyžádá přihlášení."""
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

# Pevný seznam KONSOLIDÁTORŮ (Kód organizace -> Název)
# Vždy se kontrolují všechny firmy; v přehledu se zobrazí jen ty přítomné na listu.
KONSOLIDATORI_KODY = {
    # Nově doplněné firmy napevno:
    "308504": "Huihai travel, s.r.o.",
    "308645": "APPIA TRAVEL s.r.o.",
    "305505": "CK HAD",
    "308323": "SLAN tour s.r.o.",
    "304102": "Smartwings a.s. TVS",
    "304144": 'Smartwings Poland Sp.z o.o "TVP"',
    "304146": 'Smartwings Hungary Kft. "TVL"',
    "304197": "Smartwings, a.s. - VIP SERVICE",
    "308093": "Smartwings, a.s.",
    # Původní konsolidátoři (v případě potřeby snadno upravíte/doplníte zde):
    "304108": "Čedok a.s.",
    "306118": "Agentura SMART, s.r.o.",
    "307642": "Exclusive Tours s.r.o.",
    "305506": "CK PP TOURIST - A TEMPO s.r.o.",
}

# Pevný seznam OBCHOĎÁKŮ (systémové kódy + klíčová příjmení bez diakritiky)
OBCHODACI_KODY = {"Z76612", "Z56261", "Z69805", "Z12231"}
OBCHODACI_JMENA_KLICOVA = [
    "jandosov",   # Jandošová Petra
    "trebick",    # Třebický Tomáš
    "nekol",      # Nekola Tomáš
    "matejkov",   # Matějková Ivona
]

# Překlad systémových kódů referentů na celá jména pro tabulku REFERENTI
KODY_REFERENTI_JMENA = {
    "HM": "Martínková Hana",
    "IO": "Okrouhlíková Iva",
    "Z02424": "Tlamichová Rita",
    "Z02425": "Haller Daniel",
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
    "ZC0003": "Novohradská Lucie",
}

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

KONSOLIDATORI_NAZVY_NORM = {normalizuj_text(v) for v in KONSOLIDATORI_KODY.values()}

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
    """Automaticky určí měsíc a rok ze zdrojových dat (nebo z názvu souboru)."""
    # 1. Priorita: datumový sloupec v datech (nejčastější rok a měsíc)
    for col in ["Datum vytvoř.", "Datum vytvoření", "Datum"]:
        if col in df.columns:
            dt = pd.to_datetime(df[col], dayfirst=True, errors="coerce").dropna()
            if not dt.empty:
                ym = dt.dt.to_period("M").mode()
                if not ym.empty:
                    period = ym.iloc[0]
                    return f"{MESICE_CZ[period.month]} {period.year}", period.month, period.year

    # 2. Záložní detekce z názvu souboru (např. zdrojova_data_rijen_2026.xlsx)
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

    # 3. Fallback: předchozí kalendářní měsíc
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
        for alt in ["Kód org", "Číslo org.", "ICO"]:
            if alt in df.columns:
                df["Kód org."] = df[alt]
                break

    # Numerické sloupce
    for col in ["Poč.dokl.", "Celkem", "Náklady", "Provize"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0.0)

    if "Poč.dokl." not in df.columns:
        df["Poč.dokl."] = 1.0
    if "Celkem" not in df.columns:
        df["Celkem"] = 0.0
    if "Náklady" not in df.columns:
        df["Náklady"] = 0.0
    if "Provize" not in df.columns:
        df["Provize"] = df["Celkem"] - df["Náklady"]

    df["_kod_org"] = df["Kód org."].apply(normalizuj_kod_org) if "Kód org." in df.columns else ""
    df["_nazev_org_norm"] = df["Název org."].apply(normalizuj_text)

    # A) KONSOLIDÁTOŘI (kód organizace NEBO normalizovaný název)
    mask_kons_kod = df["_kod_org"].isin(set(KONSOLIDATORI_KODY.keys()))
    mask_kons_nazev = df["_nazev_org_norm"].isin(KONSOLIDATORI_NAZVY_NORM)
    df["_je_konsolidator"] = mask_kons_kod | mask_kons_nazev

    # B) OBCHOĎÁCI a firmy přiřazené obchoďákům
    sloupec_obchodak = next(
        (c for c in ["BD", "Obchodník", "Obchoďák", "Obchodnik", "Obchodak"] if c in df.columns),
        None
    )

    if "Referent" in df.columns:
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

    mask_obch_radek = df[sloupec_ref].apply(je_obchodak_hodnota)

    if sloupec_obchodak:
        mask_obch_bd = df[sloupec_obchodak].apply(je_obchodak_hodnota)
        mask_obch_radek = mask_obch_radek | mask_obch_bd
        firmy_obch_kody = set(df.loc[mask_obch_bd & (df["_kod_org"] != ""), "_kod_org"])
        firmy_obch_nazvy = set(df.loc[mask_obch_bd & (df["_nazev_org_norm"] != ""), "_nazev_org_norm"])
    else:
        # Záložní logika, pokud zdroj neobsahuje dedikovaný sloupec BD/Obchodník
        org_stats = df.groupby("_nazev_org_norm").agg(
            celkem_radku=("_nazev_org_norm", "count"),
            obch_radku=(sloupec_ref, lambda s: s.apply(je_obchodak_hodnota).sum())
        )
        firmy_obch_nazvy = set(org_stats[org_stats["obch_radku"] / org_stats["celkem_radku"] >= 0.5].index)
        firmy_obch_kody = set(df.loc[df["_nazev_org_norm"].isin(firmy_obch_nazvy) & (df["_kod_org"] != ""), "_kod_org"])

    df["_je_obchodak"] = mask_obch_radek
    df["_je_firma_obchodaka"] = (
        df["_je_obchodak"]
        | df["_kod_org"].isin(firmy_obch_kody)
        | df["_nazev_org_norm"].isin(firmy_obch_nazvy)
    )

    return df, obdobi_nazev, mesic, rok

# ==========================================
# 3. TVORBA KONTINGENČNÍCH TABULEK
# ==========================================
SLOUPCE_VYSTUP = [
    "Popisky řádků",
    "Součet z Poč.dokl.",
    "Součet z Celkem",
    "Součet z Provize",
    "Průměr z Provize2"
]

def vytvor_jednoduchou_kontingenci(df_sub, group_col):
    if df_sub.empty:
        return pd.DataFrame(columns=SLOUPCE_VYSTUP)
    grp = df_sub.groupby(group_col, as_index=False).agg({
        "Poč.dokl.": "sum",
        "Celkem": "sum",
        "Provize": "sum"
    }).sort_values(by=group_col)
    grp["Průměr z Provize2"] = np.where(grp["Poč.dokl."] != 0, grp["Provize"] / grp["Poč.dokl."], np.nan)
    grp = grp.rename(columns={
        group_col: "Popisky řádků",
        "Poč.dokl.": "Součet z Poč.dokl.",
        "Celkem": "Součet z Celkem",
        "Provize": "Součet z Provize"
    })

    tot_dokl = grp["Součet z Poč.dokl."].sum()
    tot_celkem = grp["Součet z Celkem"].sum()
    tot_provize = grp["Součet z Provize"].sum()
    tot_prumer = (tot_provize / tot_dokl) if tot_dokl != 0 else np.nan
    total_row = pd.DataFrame([{
        "Popisky řádků": "Celkový součet",
        "Součet z Poč.dokl.": tot_dokl,
        "Součet z Celkem": tot_celkem,
        "Součet z Provize": tot_provize,
        "Průměr z Provize2": tot_prumer
    }])
    return pd.concat([grp, total_row], ignore_index=True)

def vytvor_hierarchickou_kontingenci(df_sub, parent_col, child_col="Služba"):
    """Vrací (DataFrame, levels) pro rozbalovací excelovské osnovy (+ / -)."""
    if df_sub.empty:
        return pd.DataFrame(columns=SLOUPCE_VYSTUP), []

    rows = []
    levels = []
    parents = sorted(df_sub[parent_col].dropna().unique())

    for p in parents:
        sub_p = df_sub[df_sub[parent_col] == p]
        p_dokl = sub_p["Poč.dokl."].sum()
        p_celkem = sub_p["Celkem"].sum()
        p_prov = sub_p["Provize"].sum()
        p_prum = (p_prov / p_dokl) if p_dokl != 0 else np.nan

        rows.append({
            "Popisky řádků": p,
            "Součet z Poč.dokl.": p_dokl,
            "Součet z Celkem": p_celkem,
            "Součet z Provize": p_prov,
            "Průměr z Provize2": p_prum
        })
        levels.append(0)

        sub_c = sub_p.groupby(child_col, as_index=False).agg({
            "Poč.dokl.": "sum",
            "Celkem": "sum",
            "Provize": "sum"
        }).sort_values(by=child_col)

        for _, r in sub_c.iterrows():
            c_prum = (r["Provize"] / r["Poč.dokl."]) if r["Poč.dokl."] != 0 else np.nan
            rows.append({
                "Popisky řádků": f"    {r[child_col]}",
                "Součet z Poč.dokl.": r["Poč.dokl."],
                "Součet z Celkem": r["Celkem"],
                "Součet z Provize": r["Provize"],
                "Průměr z Provize2": c_prum
            })
            levels.append(1)

    tot_dokl = df_sub["Poč.dokl."].sum()
    tot_celkem = df_sub["Celkem"].sum()
    tot_provize = df_sub["Provize"].sum()
    tot_prumer = (tot_provize / tot_dokl) if tot_dokl != 0 else np.nan
    rows.append({
        "Popisky řádků": "Celkový součet",
        "Součet z Poč.dokl.": tot_dokl,
        "Součet z Celkem": tot_celkem,
        "Součet z Provize": tot_provize,
        "Průměr z Provize2": tot_prumer
    })
    levels.append(0)

    return pd.DataFrame(rows), levels

# ==========================================
# 4. GENERÁTOR EXCELU S ROZBALENÍM (+ / -)
# ==========================================
def zapis_list_excel(wb, sheet_name, df_table, levels=None):
    safe_name = re.sub(r"[\\/*?:\[\]]", "", sheet_name)[:31]
    ws = wb.create_sheet(title=safe_name)
    # Tlačítko "+" přímo u nadřazeného řádku (nahoře)
    ws.sheet_properties.outlinePr.summaryBelow = False

    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    parent_fill = PatternFill("solid", fgColor="D9E1F2")
    parent_font = Font(name="Calibri", size=11, bold=True, color="000000")
    total_fill = PatternFill("solid", fgColor="BDD7EE")
    total_font = Font(name="Calibri", size=11, bold=True, color="000000")
    child_font = Font(name="Calibri", size=10, color="333333")
    thin_side = Side(border_style="thin", color="BFBFBF")
    border_all = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col_idx, col_name in enumerate(SLOUPCE_VYSTUP, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left", vertical="center")
        cell.border = border_all
    ws.row_dimensions[1].height = 24

    for idx, (_, row) in enumerate(df_table.iterrows()):
        excel_row = idx + 2
        level = levels[idx] if levels else 0
        is_total = str(row["Popisky řádků"]) == "Celkový součet"
        is_parent = (levels is not None) and (level == 0) and (not is_total)

        for col_idx, col_name in enumerate(SLOUPCE_VYSTUP, start=1):
            val = row[col_name]
            if pd.isna(val):
                val = None
            cell = ws.cell(row=excel_row, column=col_idx, value=val)
            cell.border = border_all

            if col_idx == 1:
                cell.alignment = Alignment(horizontal="left")
            elif col_idx == 2:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right")

            if is_total:
                cell.fill = total_fill
                cell.font = total_font
            elif is_parent:
                cell.fill = parent_fill
                cell.font = parent_font
            elif level == 1:
                cell.font = child_font

        # Rozbalovací osnova (výchozí stav: sbaleno)
        if level == 1:
            ws.row_dimensions[excel_row].outlineLevel = 1
            ws.row_dimensions[excel_row].hidden = True

    ws.freeze_panes = "A2"

    for col_idx in range(1, len(SLOUPCE_VYSTUP) + 1):
        col_letter = get_column_letter(col_idx)
        max_len = max(
            len(str(ws.cell(row=r, column=col_idx).value or ""))
            for r in range(1, ws.max_row + 1)
        )
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 16), 52)

def generuj_excel_vykaz(tabulky_seznam):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for nazev_listu, df_tab, levels in tabulky_seznam:
        zapis_list_excel(wb, nazev_listu, df_tab, levels)
    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# ==========================================
# 5. HLAVNÍ WEBOVÉ ROZHRANÍ
# ==========================================
st.title("📊 BTT Měsíční Výkaz (Kontingenční tabulky s rozbalením)")

uploaded_file = st.file_uploader("Nahrajte zdrojová data (.xlsx)", type=["xlsx"])

if uploaded_file is not None:
    try:
        df_raw = pd.read_excel(uploaded_file)
        df, detekovane_obdobi, mesic, rok = priprav_data(df_raw, uploaded_file.name)
        st.success(f"Data byla úspěšně zpracována ({len(df)} platných řádků). Detekované období: **{detekovane_obdobi}**")

        obdobi_nazev = st.text_input("Název období (automaticky načteno ze souboru):", value=detekovane_obdobi)

        # ------------------------------------------
        # VÝPOČET VŠECH 6 KONTINGENČNÍCH TABULEK
        # ------------------------------------------
        # 1. Měsíční souhrn (kompletní data – beze změny, dynamický název měsíce)
        t1_celkem = vytvor_jednoduchou_kontingenci(df, "Služba")

        # 2. BTT (bez Konsolidátorů a bez Obchoďáků)
        df_btt = df[(~df["_je_konsolidator"]) & (~df["_je_obchodak"])]
        t2_btt = vytvor_jednoduchou_kontingenci(df_btt, "Služba")

        # 3. REFERENTI (bez Obchoďáků)
        df_referenti = df[~df["_je_obchodak"]]
        t3_referenti, l3_referenti = vytvor_hierarchickou_kontingenci(df_referenti, "_referent_zobraz", "Služba")

        # 4. KONSOLIDÁTOŘI (všech 9 nových + původní; zobrazí se jen ti s daty v souboru)
        df_kons = df[df["_je_konsolidator"]]
        t4_kons, l4_kons = vytvor_hierarchickou_kontingenci(df_kons, "Název org.", "Služba")

        # (Tabulka OBCHOĎÁCI je kompletně vyřazena z přehledu)

        # 5. HELPDESK
        df_helpdesk = df[df["Služba"].astype(str).str.strip().str.upper() == "HELPDESK"]
        t5_helpdesk = vytvor_jednoduchou_kontingenci(df_helpdesk, "Název org.")

        # 6. KLIENTI BTT (bez firem přiřazených Obchoďákům a bez Konsolidátorů)
        df_klienti_btt = df[(~df["_je_konsolidator"]) & (~df["_je_firma_obchodaka"])]
        t6_klienti, l6_klienti = vytvor_hierarchickou_kontingenci(df_klienti_btt, "Název org.", "Služba")

        # ------------------------------------------
        # ZOBRAZENÍ TABULEK V APLIKACI
        # ------------------------------------------
        st.subheader(f"1. {obdobi_nazev}")
        st.dataframe(t1_celkem, use_container_width=True)

        st.subheader("2. BTT")
        st.caption("Očištěno o zakázky Konsolidátorů a Obchoďáků.")
        st.dataframe(t2_btt, use_container_width=True)

        st.subheader("3. REFERENTI")
        st.caption("Bez Obchoďáků (v Excelu rozbalitelné po službách).")
        st.dataframe(t3_referenti, use_container_width=True)

        st.subheader("4. KONSOLIDÁTOŘI")
        if t4_kons.empty:
            st.info("V nahraném souboru nebyla nalezena žádná zakázka ze seznamu konsolidátorů.")
        else:
            st.dataframe(t4_kons, use_container_width=True)

        st.subheader("5. HELPDESK")
        if t5_helpdesk.empty:
            st.info("V nahraném souboru nejsou žádné položky služby HELPDESK.")
        else:
            st.dataframe(t5_helpdesk, use_container_width=True)

        st.subheader("6. KLIENTI BTT")
        st.caption("Bez firem přiřazených Obchoďákům a bez Konsolidátorů (v Excelu rozbalitelné po službách).")
        st.dataframe(t6_klienti, use_container_width=True)

        # ------------------------------------------
        # EXPORT DO EXCELU S ROZBALOVACÍMI OSNOVAMI
        # ------------------------------------------
        tabulky_pro_excel = [
            (obdobi_nazev, t1_celkem, None),
            ("BTT", t2_btt, None),
            ("REFERENTI", t3_referenti, l3_referenti),
            ("KONSOLIDÁTOŘI", t4_kons, l4_kons),
            ("HELPDESK", t5_helpdesk, None),
            ("KLIENTI BTT", t6_klienti, l6_klienti),
        ]
        excel_bytes = generuj_excel_vykaz(tabulky_pro_excel)
        nazev_souboru = f"BTT_Mesicni_Vykaz_{normalizuj_text(obdobi_nazev).replace(' ', '_').upper()}.xlsx"

        st.divider()
        st.download_button(
            label=f"📥 Stáhnout kompletní Excel výkaz ({obdobi_nazev})",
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
