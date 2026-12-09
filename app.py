import io
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Tuple

import pandas as pd
import streamlit as st
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from db_yevmiye import DEFAULT_DB_PATH, load_yevmiye_from_db, save_yevmiye_to_db

st.set_page_config(page_title="m-zan | Yevmiye -> Mizan & Muavin + SQL", page_icon="📘", layout="wide")


def local_name(tag: str) -> str:
    return tag.split("}", 1)[-1] if "}" in tag else tag


def parse_amount(val) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val) if pd.notna(val) else 0.0
    s = str(val).strip().replace(" ", "")
    if not s:
        return 0.0
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def parse_yevmiye_xml(raw_bytes: bytes, kaynak: str) -> List[Dict]:
    root = ET.fromstring(raw_bytes)
    rows: List[Dict] = []

    for elem in root.iter():
        if local_name(elem.tag) in {"JournalEntry", "LedgerEntry"}:
            y_no = ""
            tarih = ""
            aciklama = ""
            for sub in elem.iter():
                lname = local_name(sub.tag)
                if lname in {"JournalEntryID", "EntryNumber"} and sub.text and not y_no:
                    y_no = sub.text.strip()
                elif lname in {"PostingDate", "TransactionDate", "IssueDate"} and sub.text and not tarih:
                    tarih = sub.text.strip()
                elif lname in {"Description", "Note"} and sub.text and not aciklama:
                    aciklama = sub.text.strip()

            for line in elem.iter():
                if local_name(line.tag) in {"JournalEntryLine", "LedgerEntryLine", "AccountLine"}:
                    h_kodu = ""
                    h_adi = ""
                    borc = 0.0
                    alacak = 0.0
                    satir_acik = aciklama
                    for item in line.iter():
                        iname = local_name(item.tag)
                        txt = (item.text or "").strip()
                        if iname in {"AccountID", "AccountCode", "ID"} and txt and not h_kodu:
                            h_kodu = txt
                        elif iname in {"AccountName", "Name"} and txt and not h_adi:
                            h_adi = txt
                        elif iname in {"DebitAmount", "Debit"} and txt:
                            borc = parse_amount(txt)
                        elif iname in {"CreditAmount", "Credit"} and txt:
                            alacak = parse_amount(txt)
                        elif iname in {"Description", "Note"} and txt:
                            satir_acik = txt
                    if h_kodu or borc or alacak:
                        rows.append({
                            "Tarih": tarih,
                            "Yevmiye_No": y_no,
                            "Hesap_Kodu": h_kodu,
                            "Hesap_Adi": h_adi,
                            "Borc": borc,
                            "Alacak": alacak,
                            "Aciklama": satir_acik,
                            "Kaynak_Dosya": kaynak,
                        })
    return rows


def normalize_excel_yevmiye(df_raw: pd.DataFrame, kaynak: str) -> pd.DataFrame:
    col_map = {}
    for col in df_raw.columns:
        c_low = str(col).strip().lower()
        if "tarih" in c_low or "date" in c_low:
            col_map[col] = "Tarih"
        elif "yevmiye" in c_low or "fis" in c_low or "fiş" in c_low or "journal" in c_low:
            col_map[col] = "Yevmiye_No"
        elif "hesap" in c_low and ("kod" in c_low or "no" in c_low):
            col_map[col] = "Hesap_Kodu"
        elif "hesap" in c_low and ("ad" in c_low or "unvan" in c_low or "isim" in c_low):
            col_map[col] = "Hesap_Adi"
        elif "borc" in c_low or "borç" in c_low or "debit" in c_low:
            col_map[col] = "Borc"
        elif "alacak" in c_low or "credit" in c_low:
            col_map[col] = "Alacak"
        elif "acik" in c_low or "açık" in c_low or "desc" in c_low or "not" in c_low:
            col_map[col] = "Aciklama"

    df = df_raw.rename(columns=col_map).copy()
    for req, default in [
        ("Tarih", ""),
        ("Yevmiye_No", ""),
        ("Hesap_Kodu", ""),
        ("Hesap_Adi", ""),
        ("Borc", 0.0),
        ("Alacak", 0.0),
        ("Aciklama", ""),
    ]:
        if req not in df.columns:
            df[req] = default

    df["Hesap_Kodu"] = df["Hesap_Kodu"].astype(str).str.strip()
    df["Hesap_Adi"] = df["Hesap_Adi"].astype(str).str.strip()
    df["Borc"] = df["Borc"].apply(parse_amount)
    df["Alacak"] = df["Alacak"].apply(parse_amount)
    df["Kaynak_Dosya"] = kaynak
    return df[["Tarih", "Yevmiye_No", "Hesap_Kodu", "Hesap_Adi", "Borc", "Alacak", "Aciklama", "Kaynak_Dosya"]]


def build_muavin_and_mizan(df_yev: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    df = df_yev.copy()
    df = df.sort_values(by=["Hesap_Kodu", "Tarih", "Yevmiye_No"], ascending=[True, True, True]).reset_index(drop=True)

    df["Kumulatif_Borc"] = df.groupby("Hesap_Kodu")["Borc"].cumsum()
    df["Kumulatif_Alacak"] = df.groupby("Hesap_Kodu")["Alacak"].cumsum()
    fark = df["Kumulatif_Borc"] - df["Kumulatif_Alacak"]
    df["Borc_Bakiye"] = fark.where(fark > 0, 0.0)
    df["Alacak_Bakiye"] = (-fark).where(fark < 0, 0.0)

    mizan = (
        df.groupby(["Hesap_Kodu", "Hesap_Adi"], as_index=False, dropna=False)
        .agg(
            Islem_Sayisi=("Yevmiye_No", "count"),
            Toplam_Borc=("Borc", "sum"),
            Toplam_Alacak=("Alacak", "sum"),
        )
        .sort_values(by="Hesap_Kodu")
        .reset_index(drop=True)
    )
    m_fark = mizan["Toplam_Borc"] - mizan["Toplam_Alacak"]
    mizan["Borc_Bakiye"] = m_fark.where(m_fark > 0, 0.0)
    mizan["Alacak_Bakiye"] = (-m_fark).where(m_fark < 0, 0.0)

    toplam_satir = pd.DataFrame([{
        "Hesap_Kodu": "GENEL TOPLAM",
        "Hesap_Adi": "",
        "Islem_Sayisi": int(mizan["Islem_Sayisi"].sum()),
        "Toplam_Borc": float(mizan["Toplam_Borc"].sum()),
        "Toplam_Alacak": float(mizan["Toplam_Alacak"].sum()),
        "Borc_Bakiye": float(mizan["Borc_Bakiye"].sum()),
        "Alacak_Bakiye": float(mizan["Alacak_Bakiye"].sum()),
    }])
    mizan_out = pd.concat([mizan, toplam_satir], ignore_index=True)
    return df, mizan_out


def style_sheet(ws, money_cols: set):
    hdr_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    total_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 24
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = hdr_fill
        cell.font = hdr_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border

    for r in range(2, ws.max_row + 1):
        is_last = (r == ws.max_row) and str(ws.cell(row=r, column=1).value or "") == "GENEL TOPLAM"
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border
            h_name = ws.cell(row=1, column=c).value
            if is_last:
                cell.fill = total_fill
                cell.font = Font(name="Calibri", size=10, bold=True, color="0F172A")
            else:
                cell.font = Font(name="Calibri", size=10, color="1E293B")
            if h_name in money_cols:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    for c in range(1, ws.max_column + 1):
        col_let = get_column_letter(c)
        max_len = max(
            [len(str(ws.cell(row=r, column=c).value or "")) for r in range(1, min(ws.max_row + 1, 400))] + [10]
        )
        ws.column_dimensions[col_let].width = min(max_len + 4, 42)


def export_excel(df_mizan: pd.DataFrame, df_muavin: pd.DataFrame, df_yev: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_mizan.to_excel(writer, sheet_name="Mizan", index=False)
        df_muavin.to_excel(writer, sheet_name="Muavin", index=False)
        df_yev.to_excel(writer, sheet_name="Yevmiye_Ham", index=False)
        wb = writer.book
        style_sheet(wb["Mizan"], {"Toplam_Borc", "Toplam_Alacak", "Borc_Bakiye", "Alacak_Bakiye"})
        style_sheet(wb["Muavin"], {"Borc", "Alacak", "Kumulatif_Borc", "Kumulatif_Alacak", "Borc_Bakiye", "Alacak_Bakiye"})
        style_sheet(wb["Yevmiye_Ham"], {"Borc", "Alacak"})
    buf.seek(0)
    return buf.getvalue()


st.title("📘 m-zan | Yevmiye Defteri → Mizan & Muavin + SQLite")
st.caption("Yevmiye XML / ZIP / Excel dosyalarını yükleyip Mizan ve Muavin oluşturun, Excel indirin ve SQLite (.db) dosyasına kaydedin.")

with st.sidebar:
    st.header("SQLite & Dönem Ayarı")
    donem_etiketi = st.text_input("Dönem Etiketi", value="2026_Yevmiye")
    db_path_str = st.text_input("SQLite Dosya Yolu", value=str(DEFAULT_DB_PATH))
    db_path = Path(db_path_str.strip() or str(DEFAULT_DB_PATH))
    db_cnt, _ = load_yevmiye_from_db(db_path)
    st.caption(f"SQLite Kayıtlı Yevmiye Satırı: **{db_cnt:,}**")

uploaded = st.file_uploader(
    "Yevmiye dosyalarını yükleyin (.xml, .zip, .xlsx veya .csv)",
    type=["xml", "zip", "xlsx", "csv"],
    accept_multiple_files=True,
)

all_rows: List[Dict] = []
if uploaded:
    for uf in uploaded:
        name = uf.name
        raw = uf.getvalue()
        if name.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(raw)) as zf:
                for info in zf.infolist():
                    if not info.is_dir() and info.filename.lower().endswith(".xml"):
                        all_rows.extend(parse_yevmiye_xml(zf.read(info.filename), f"{name} :: {info.filename}"))
        elif name.lower().endswith(".xml"):
            all_rows.extend(parse_yevmiye_xml(raw, name))
        elif name.lower().endswith(".xlsx"):
            df_x = pd.read_excel(io.BytesIO(raw))
            all_rows.extend(normalize_excel_yevmiye(df_x, name).to_dict(orient="records"))
        elif name.lower().endswith(".csv"):
            df_c = pd.read_csv(io.BytesIO(raw))
            all_rows.extend(normalize_excel_yevmiye(df_c, name).to_dict(orient="records"))

if all_rows:
    df_yev = pd.DataFrame(all_rows)
    df_muavin, df_mizan = build_muavin_and_mizan(df_yev)

    c1, c2, c3 = st.columns(3)
    c1.metric("Yevmiye Satırı", f"{len(df_yev):,}")
    c2.metric("Hesap Kodu Sayısı", f"{max(len(df_mizan) - 1, 0):,}")
    c3.metric("Toplam Borç", f"{df_yev['Borc'].sum():,.2f}")

    b1, b2 = st.columns(2)
    b1.download_button(
        "📥 Mizan & Muavin Excel (.xlsx) İndir",
        data=export_excel(df_mizan, df_muavin, df_yev),
        file_name=f"{donem_etiketi}_Mizan_Muavin.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )
    if b2.button("💾 SQLite (.db) Veritabanına Kaydet"):
        try:
            saved = save_yevmiye_to_db(df_yev, donem_etiketi, db_path)
            st.success(f"{saved:,} satır '{donem_etiketi}' etiketiyle kaydedildi: {db_path}")
        except Exception as e:
            st.error(f"Kayıt hatası: {e}")

    t1, t2, t3 = st.tabs(["📊 Mizan", "📒 Muavin", "📄 Yevmiye Ham"])
    with t1:
        st.dataframe(df_mizan, use_container_width=True, hide_index=True)
    with t2:
        hesap_sec = st.multiselect(
            "Hesap Kodu Filtrele",
            options=sorted(df_muavin["Hesap_Kodu"].dropna().unique().tolist()),
        )
        view_muavin = df_muavin[df_muavin["Hesap_Kodu"].isin(hesap_sec)] if hesap_sec else df_muavin
        st.dataframe(view_muavin, use_container_width=True, hide_index=True)
    with t3:
        st.dataframe(df_yev, use_container_width=True, hide_index=True)
else:
    st.info("Mizan ve Muavin oluşturmak için sol/üst alandan yevmiye XML, ZIP, XLSX veya CSV dosyası yükleyin.")
