import io
import re
import zipfile
import xml.etree.ElementTree as ET
from concurrent.futures import ThreadPoolExecutor

import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="e-Defter Kâr, Bilanço & Denetim Modülü",
    page_icon="📊",
    layout="wide",
)

# =========================================================
# GİRİŞ / ŞİFRE KORUMASI (ŞİFRE: 1903)
# =========================================================
GIRIS_SIFRESI = "1903"

if "auth_ok" not in st.session_state:
    st.session_state.auth_ok = False

if not st.session_state.auth_ok:
    st.markdown("## e-Defter Kâr, Bilanço & Denetim Modülü")
    st.caption("Devam etmek için erişim şifresini girin.")

    _, mid_col, _ = st.columns([1, 1.3, 1])
    with mid_col:
        with st.form("login_form", clear_on_submit=False):
            sifre_girisi = st.text_input("Şifre", type="password", placeholder="Şifreyi girin")
            giris_butonu = st.form_submit_button("Giriş Yap", type="primary", use_container_width=True)

        if giris_butonu:
            if sifre_girisi == GIRIS_SIFRESI:
                st.session_state.auth_ok = True
                st.rerun()
            else:
                st.error("Hatalı şifre. Lütfen tekrar deneyin.")

    st.stop()


# =========================================================
# SAYI BİÇİMLENDİRME (ONDALIK & BİNLİK AYRILMIŞ)
# =========================================================
def _tr_fmt(val, decimals=2):
    if val is None or pd.isna(val):
        return ""
    try:
        num = float(val)
    except (ValueError, TypeError):
        return str(val)
    s = f"{num:,.{decimals}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def _format_df_ondalik(df, num_cols=None, int_cols=None, decimals=2):
    if df is None or df.empty:
        return df
    out = df.copy()
    num_cols = set(num_cols or [])
    int_cols = set(int_cols or [])
    for col in out.columns:
        if col in int_cols:
            out[col] = out[col].apply(
                lambda v: f"{int(round(float(v))):,}".replace(",", ".")
                if pd.notna(v) and str(v).strip() != ""
                else ""
            )
        elif col in num_cols or pd.api.types.is_float_dtype(out[col]):
            out[col] = out[col].apply(
                lambda v: _tr_fmt(v, decimals=decimals)
                if pd.notna(v) and isinstance(v, (int, float))
                else v
            )
    return out


# =========================================================
# 1. E-DEFTER YEVMİYE (-Y-) XML / ZIP OKUYUCU
# =========================================================
def _local(tag):
    return tag.split("}")[-1] if tag else ""


def _to_float(val):
    if val is None:
        return 0.0
    s = str(val).strip().replace(" ", "").replace(",", ".")
    if not s:
        return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def _temiz_cari_adi(sub_desc, main_desc, desc, ekstra_taraflar):
    adaylar = []
    if sub_desc and sub_desc.strip().upper() not in {"ALICILAR", "SATICILAR", "BANKALAR"}:
        adaylar.append(sub_desc.strip())
    for t in ekstra_taraflar:
        if t and t.strip() not in adaylar:
            adaylar.append(t.strip())
    if desc and desc.strip() not in adaylar:
        adaylar.append(desc.strip())
    if sub_desc and sub_desc.strip() not in adaylar:
        adaylar.append(sub_desc.strip())
    if main_desc and main_desc.strip() not in adaylar:
        adaylar.append(main_desc.strip())
    return " | ".join(adaylar[:2]) if adaylar else ""


def parse_yevmiye_xml_bytes(xml_bytes, kaynak_adi):
    root = ET.fromstring(xml_bytes)
    satirlar = []
    cur_entry_no = ""
    cur_entry_date = ""
    found_gl = False

    taraf_etiketleri = {
        "partyname", "organizationname", "suppliername", "customername",
        "accountantname", "identifier", "partyid", "entityname", "name"
    }

    for elem in root.iter():
        ln = _local(elem.tag)
        if ln == "entryHeader":
            for h in elem.iter():
                hl, ht = _local(h.tag), (h.text or "").strip()
                if hl in {"entryNumber", "EntryNumber"} and ht:
                    cur_entry_no = ht
                elif hl in {"enteredDate", "entryDate", "EntryDate", "creationDate"} and ht:
                    cur_entry_date = ht
        elif ln == "entryDetail":
            found_gl = True
            main_id = sub_id = main_desc = sub_desc = desc = line_no = ""
            amt = 0.0
            dc = ""
            p_date = cur_entry_date
            ekstra_taraflar = []

            for d in elem.iter():
                dl = _local(d.tag)
                dl_low = dl.lower()
                dt = (d.text or "").strip()

                if dl in {"lineNumber", "lineNumberCounter"} and not line_no and dt:
                    line_no = dt
                elif dl in {"accountMainID", "AccountMainID"} and dt:
                    main_id = dt
                elif dl in {"accountSubID", "AccountSubID"} and dt:
                    sub_id = dt
                elif dl in {"accountMainDescription", "AccountMainDescription"} and dt and not main_desc:
                    main_desc = dt
                elif dl in {"accountSubDescription", "AccountSubDescription"} and dt and not sub_desc:
                    sub_desc = dt
                elif dl in {"amount", "Amount"} and dt:
                    amt = _to_float(dt)
                elif dl in {"debitCreditCode", "DebitCreditCode"} and dt:
                    dc = dt.upper()
                elif dl in {"postingDate", "lineDate", "entryDate", "PostingDate"} and dt:
                    p_date = dt
                elif dl in {"detail", "description", "Description"} and dt:
                    desc = dt
                elif dl_low in taraf_etiketleri and dt and len(dt) > 1:
                    if dt not in ekstra_taraflar:
                        ekstra_taraflar.append(dt)

            acc_clean = re.sub(r"[^0-9A-Za-z.]", "", (sub_id or main_id)).strip(".")
            if not acc_clean:
                continue

            if dc in {"D", "B", "BORC", "BORÇ", "DEBIT", "1"}:
                debit, credit = amt, 0.0
            elif dc in {"C", "A", "ALACAK", "CREDIT", "2"}:
                debit, credit = 0.0, amt
            else:
                debit, credit = (amt, 0.0) if amt >= 0 else (0.0, abs(amt))

            hesap_adi_birlesik = sub_desc or main_desc
            cari_bilgisi = _temiz_cari_adi(sub_desc, main_desc, desc, ekstra_taraflar)

            satirlar.append({
                "Kaynak": kaynak_adi,
                "Yevmiye_No": str(cur_entry_no).strip(),
                "Tarih": p_date,
                "Ay": p_date[:7] if len(p_date) >= 7 else "Bilinmiyor",
                "Satir_No": line_no,
                "Hesap_Kodu": acc_clean,
                "Ana_Hesap": acc_clean.split(".")[0][:3],
                "Hesap_Adi": hesap_adi_birlesik,
                "Cari_veya_Taraf": cari_bilgisi,
                "Borc": round(debit, 2),
                "Alacak": round(credit, 2),
                "Aciklama": desc,
            })

    if not found_gl:
        for elem in root.iter():
            if _local(elem.tag) in {"JournalEntryLine", "EntryLine", "Satir", "Hareket"}:
                acc_code = acc_name = desc = cari_txt = ""
                line_date = cur_entry_date
                debit = credit = 0.0
                for l_el in elem.iter():
                    ll, lt = _local(l_el.tag).lower(), (l_el.text or "").strip()
                    if ll in {"accountmainid", "accountid", "accountsubid", "hesapkodu", "hesap_kodu"} and not acc_code and lt:
                        acc_code = lt
                    elif ll in {"accountmaindescription", "accountdescription", "hesapadi", "hesap_adi", "title"} and not acc_name and lt:
                        acc_name = lt
                    elif ll in {"cari", "cariadi", "cari_adi", "unvan", "musteri", "tedarikci", "partyname"} and not cari_txt and lt:
                        cari_txt = lt
                    elif ll in {"debitamount", "borc", "borç"} and lt:
                        debit = _to_float(lt)
                    elif ll in {"creditamount", "alacak"} and lt:
                        credit = _to_float(lt)
                    elif ll in {"description", "detail", "aciklama", "açıklama"} and not desc and lt:
                        desc = lt
                    elif ll in {"postingdate", "linedate", "date", "tarih"} and lt:
                        line_date = lt

                acc_clean = re.sub(r"[^0-9A-Za-z.]", "", acc_code).strip(".")
                if acc_clean:
                    satirlar.append({
                        "Kaynak": kaynak_adi,
                        "Yevmiye_No": str(cur_entry_no).strip(),
                        "Tarih": line_date,
                        "Ay": line_date[:7] if len(line_date) >= 7 else "Bilinmiyor",
                        "Satir_No": "",
                        "Hesap_Kodu": acc_clean,
                        "Ana_Hesap": acc_clean.split(".")[0][:3],
                        "Hesap_Adi": acc_name,
                        "Cari_veya_Taraf": cari_txt or desc or acc_name,
                        "Borc": round(debit, 2),
                        "Alacak": round(credit, 2),
                        "Aciklama": desc,
                    })

    return satirlar


def _collect_files(zip_bytes, prefix, out_list):
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            name = info.filename
            data = zf.read(name)
            rp = f"{prefix}::{name}"
            if name.lower().endswith(".zip"):
                _collect_files(data, rp, out_list)
            elif name.lower().endswith(".xml"):
                out_list.append((rp, data))


@st.cache_data(show_spinner=False)
def islenmis_yevmiye_verisi(files_tuple):
    xml_items = []
    for fn, content in files_tuple:
        if fn.lower().endswith(".zip"):
            _collect_files(content, fn, xml_items)
        elif fn.lower().endswith(".xml"):
            xml_items.append((fn, content))

    all_rows = []
    if xml_items:
        with ThreadPoolExecutor(max_workers=8) as pool:
            for fut in [pool.submit(parse_yevmiye_xml_bytes, b, k) for k, b in xml_items]:
                all_rows.extend(fut.result())

    return pd.DataFrame(all_rows)


# =========================================================
# 2. DASHBOARD EXCEL OLUŞTURMA (HAM YEVMİYE YOK; MUAVİN DAHİL)
# =========================================================
def build_dashboard_excel_bytes(
    kar_ozet_df, gelir_tablosu_df, bilanco_df, ters_bakiyeler_df,
    cari_analiz_df, aylik_df, mizan_df, muavin_cikti_df, sorgu_df,
    donem_kari_zarari, brut_satis_kari, faaliyet_kari,
):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        pd.DataFrame().to_excel(writer, sheet_name="0_Dashboard", index=False)
        kar_ozet_df.to_excel(writer, sheet_name="1_Kar_Analizi", index=False)
        gelir_tablosu_df.to_excel(writer, sheet_name="2_Gelir_Tablosu", index=False)
        bilanco_df.to_excel(writer, sheet_name="3_Bilanco", index=False)
        ters_bakiyeler_df.to_excel(writer, sheet_name="4_Ters_Bakiyeler", index=False)
        cari_analiz_df.to_excel(writer, sheet_name="5_Cari_Analiz", index=False)
        aylik_df.to_excel(writer, sheet_name="6_Aylik_Kar_Akisi", index=False)
        mizan_df.to_excel(writer, sheet_name="7_Mizan", index=False)
        muavin_cikti_df.to_excel(writer, sheet_name="Muavin", index=False)
        sorgu_df.to_excel(writer, sheet_name="9_Sorgulanan_Yevmiye", index=False)

    buf.seek(0)
    wb = load_workbook(buf)

    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    profit_fill = PatternFill(start_color="1E6B52", end_color="1E6B52", fill_type="solid")
    warn_fill = PatternFill(start_color="9B2C2C", end_color="9B2C2C", fill_type="solid")
    kpi_bg = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
    zebra_fill = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")

    title_font = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    sec_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    kpi_lbl_font = Font(name="Calibri", size=9, bold=True, color="4A5568")
    kpi_val_font = Font(name="Calibri", size=12, bold=True, color="1E6B52")
    body_font = Font(name="Calibri", size=10, bold=False, color="1A202C")
    thin = Side(border_style="thin", color="CBD5E0")
    bdr = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        if ws.title == "0_Dashboard":
            continue
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
        for c in range(1, ws.max_column + 1):
            hc = ws.cell(1, c)
            hc.fill = warn_fill if ws.title == "4_Ters_Bakiyeler" else (profit_fill if "Kar" in ws.title else navy_fill)
            hc.font = hdr_font
            hc.alignment = Alignment(horizontal="center", vertical="center")
            hc.border = bdr
        for r in range(2, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                cell.font = body_font
                cell.border = bdr
                if r % 2 == 1:
                    cell.fill = zebra_fill
                if isinstance(cell.value, float):
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
        for c in range(1, ws.max_column + 1):
            col_l = get_column_letter(c)
            w = max([len(str(ws.cell(r, c).value or "")) for r in range(1, ws.max_row + 1)] + [12])
            ws.column_dimensions[col_l].width = min(w + 4, 52)

    dash = wb["0_Dashboard"]
    dash.merge_cells("A1:H1")
    dash["A1"] = "E-DEFTER KÂR ANALİZİ, GELİR TABLOSU, BİLANÇO & TERS BAKİYE DASHBOARD"
    dash["A1"].fill = navy_fill
    dash["A1"].font = title_font
    dash["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    dash.row_dimensions[1].height = 30

    kpis = [
        ("A3:B3", "A4:B4", "NET DÖNEM KÂRI / ZARARI (TL)", donem_kari_zarari),
        ("C3:D3", "C4:D4", "BRÜT KÂR (TL)", brut_satis_kari),
        ("E3:F3", "E4:F4", "FAALİYET KÂRI (TL)", faaliyet_kari),
        ("G3:H3", "G4:H4", "TERS BAKİYE ADEDİ", float(len(ters_bakiyeler_df))),
    ]
    for lr, vr, lt, vn in kpis:
        dash.merge_cells(lr)
        dash.merge_cells(vr)
        dash[lr.split(":")[0]] = lt
        dash[lr.split(":")[0]].font = kpi_lbl_font
        vc = dash[vr.split(":")[0]]
        vc.value = round(float(vn), 2)
        vc.font = kpi_val_font if "KÂR" in lt else Font(name="Calibri", size=12, bold=True, color="9B2C2C")
        vc.number_format = "#,##0" if "ADEDİ" in lt else "#,##0.00"
        for rng in (lr, vr):
            sc, ec = rng.split(":")
            for rr in range(dash[sc].row, dash[ec].row + 1):
                for cc in range(dash[sc].column, dash[ec].column + 1):
                    dash.cell(rr, cc).fill = kpi_bg
                    dash.cell(rr, cc).border = bdr
                    dash.cell(rr, cc).alignment = Alignment(horizontal="center", vertical="center")

    dash.merge_cells("A6:C6")
    dash["A6"] = "GELİR TABLOSU & KÂR KALEMLERİ (TL)"
    dash["A6"].fill = profit_fill
    dash["A6"].font = sec_font
    dash["A7"] = "Kalem"
    dash["B7"] = "Tutar (TL)"
    dash["C7"] = "Etki"
    for cc in range(1, 4):
        dash.cell(7, cc).fill = navy_fill
        dash.cell(7, cc).font = hdr_font
        dash.cell(7, cc).alignment = Alignment(horizontal="center", vertical="center")
        dash.cell(7, cc).border = bdr

    for i, r in gelir_tablosu_df.iterrows():
        rr = 8 + i
        dash.cell(rr, 1, r["Kalem"])
        c2 = dash.cell(rr, 2, float(r["Tutar_TL"]))
        c2.number_format = "#,##0.00"
        c2.alignment = Alignment(horizontal="right", vertical="center")
        dash.cell(rr, 3, "Kâr/Olumlu" if r["Tutar_TL"] >= 0 else "Gider/Azalış").alignment = Alignment(horizontal="center", vertical="center")
        for cc in range(1, 4):
            dash.cell(rr, cc).font = Font(name="Calibri", size=10, bold=("★" in str(r["Kalem"])), color="1A202C")
            dash.cell(rr, cc).border = bdr

    dash.merge_cells("E6:H6")
    dash["E6"] = "BİLANÇO ÖZETİ (TL)"
    dash["E6"].fill = navy_fill
    dash["E6"].font = sec_font
    dash["E7"] = "Bilanço Kalemi"
    dash["F7"] = "Tutar (TL)"
    dash.merge_cells("G7:H7")
    dash["G7"] = "Grup"
    for cc in range(5, 9):
        dash.cell(7, cc).fill = navy_fill
        dash.cell(7, cc).font = hdr_font
        dash.cell(7, cc).alignment = Alignment(horizontal="center", vertical="center")
        dash.cell(7, cc).border = bdr

    for i, r in bilanco_df.iterrows():
        rr = 8 + i
        dash.merge_cells(f"G{rr}:H{rr}")
        dash.cell(rr, 5, r["Kalem"])
        c6 = dash.cell(rr, 6, float(r["Tutar_TL"]))
        c6.number_format = "#,##0.00"
        c6.alignment = Alignment(horizontal="right", vertical="center")
        dash.cell(rr, 7, r["Bilanço_Grubu"]).alignment = Alignment(horizontal="center", vertical="center")
        for cc in range(5, 9):
            dash.cell(rr, cc).font = body_font
            dash.cell(rr, cc).border = bdr

    tb_start = 20
    dash.merge_cells(f"A{tb_start}:H{tb_start}")
    dash[f"A{tb_start}"] = f"TERS BAKİYE GÖSTEREN HESAPLAR ({len(ters_bakiyeler_df)} Adet)"
    dash[f"A{tb_start}"].fill = warn_fill
    dash[f"A{tb_start}"].font = sec_font

    tb_hdr = tb_start + 1
    dash[f"A{tb_hdr}"] = "Hesap Kodu"
    dash.merge_cells(f"B{tb_hdr}:D{tb_hdr}")
    dash[f"B{tb_hdr}"] = "Hesap Adı"
    dash[f"E{tb_hdr}"] = "Beklenen Yön"
    dash[f"F{tb_hdr}"] = "Gerçekleşen Yön"
    dash[f"G{tb_hdr}"] = "Net Bakiye (TL)"
    dash[f"H{tb_hdr}"] = "Ters Tutar (TL)"
    for cc in range(1, 9):
        dash.cell(tb_hdr, cc).fill = navy_fill
        dash.cell(tb_hdr, cc).font = hdr_font
        dash.cell(tb_hdr, cc).alignment = Alignment(horizontal="center", vertical="center")
        dash.cell(tb_hdr, cc).border = bdr

    for i, (_, tr) in enumerate(ters_bakiyeler_df.head(12).iterrows()):
        rr = tb_hdr + 1 + i
        dash.merge_cells(f"B{rr}:D{rr}")
        dash.cell(rr, 1, tr["Hesap_Kodu"])
        dash.cell(rr, 2, tr["Hesap_Adi"])
        dash.cell(rr, 5, tr["Beklenen_Yon"]).alignment = Alignment(horizontal="center", vertical="center")
        dash.cell(rr, 6, tr["Bakiye_Yonu"]).alignment = Alignment(horizontal="center", vertical="center")
        c7 = dash.cell(rr, 7, float(tr["Net_Bakiye"]))
        c7.number_format = "#,##0.00"
        c7.alignment = Alignment(horizontal="right", vertical="center")
        c8 = dash.cell(rr, 8, float(tr["Ters_Tutar_TL"]))
        c8.number_format = "#,##0.00"
        c8.alignment = Alignment(horizontal="right", vertical="center")
        for cc in range(1, 9):
            dash.cell(rr, cc).font = body_font
            dash.cell(rr, cc).border = bdr

    ws_ay = wb["6_Aylik_Kar_Akisi"]
    ch_row = tb_hdr + min(len(ters_bakiyeler_df), 12) + 2
    if ws_ay.max_row >= 2:
        bc = BarChart()
        bc.title = "Aylık Net Satış, Brüt Kâr & Tahmini Net Kâr (TL)"
        bc.add_data(Reference(ws_ay, min_col=2, max_col=4, min_row=1, max_row=ws_ay.max_row), titles_from_data=True)
        bc.set_categories(Reference(ws_ay, min_col=1, min_row=2, max_row=ws_ay.max_row))
        bc.width, bc.height = 16, 8
        dash.add_chart(bc, f"A{ch_row}")

    for c_i, w_v in {1: 18, 2: 20, 3: 24, 4: 14, 5: 30, 6: 18, 7: 18, 8: 18}.items():
        dash.column_dimensions[get_column_letter(c_i)].width = w_v

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    return out_buf.getvalue()


# =========================================================
# 3. STREAMLIT ARAYÜZÜ
# =========================================================
st.title("e-Defter Kâr, Bilanço & Denetim Modülü")
st.caption("e-Defter Yevmiye (-Y-) üzerinden Kâr Analizi, Gelir Tablosu, Bilanço, Ters Bakiyeler, Cari Analiz, Muavin ve Kayıt Sorgulama")

with st.sidebar:
    st.header("Kontrol & Oturum")
    if st.button("Oturumu Kilitle", use_container_width=True):
        st.session_state.auth_ok = False
        st.rerun()

if "sorgu_kayitlari" not in st.session_state:
    st.session_state.sorgu_kayitlari = []

yuklenen = st.file_uploader(
    "e-Defter Yevmiye (-Y-) XML veya ZIP Dosyalarını Yükleyin",
    type=["xml", "zip"],
    accept_multiple_files=True,
)

if not yuklenen:
    st.info("Başlamak için e-Defter Yevmiye (-Y-) XML veya ZIP dosyasını yükleyin.")
    st.stop()

with st.spinner("e-Defter yevmiye kayıtları ayrıştırılıyor..."):
    files_tuple = tuple((f.name, f.getvalue()) for f in yuklenen)
    yev_df = islenmis_yevmiye_verisi(files_tuple)

if yev_df.empty:
    st.error("Yevmiye kaydı bulunamadı. Lütfen geçerli bir Yevmiye (-Y-) XML/ZIP yükleyin.")
    st.stop()

muavin_df = yev_df.copy()
muavin_df["Net_Hareket"] = (muavin_df["Borc"] - muavin_df["Alacak"]).round(2)
muavin_df = muavin_df.sort_values(["Hesap_Kodu", "Tarih", "Yevmiye_No"]).reset_index(drop=True)
muavin_cikti_df = muavin_df[[
    "Hesap_Kodu", "Hesap_Adi", "Cari_veya_Taraf", "Tarih", "Yevmiye_No",
    "Satir_No", "Borc", "Alacak", "Net_Hareket", "Aciklama", "Kaynak"
]]

cari_mask = yev_df["Hesap_Kodu"].astype(str).str.startswith(("120", "320", "131", "331"))
cari_sub = yev_df[cari_mask].copy()
if not cari_sub.empty:
    cari_sub["Cari_Etiket"] = cari_sub.apply(
        lambda r: (r["Cari_veya_Taraf"] or r["Aciklama"] or r["Hesap_Adi"] or r["Hesap_Kodu"]).strip(),
        axis=1,
    )
    cari_analiz_df = cari_sub.groupby(["Ana_Hesap", "Hesap_Kodu", "Cari_Etiket"], as_index=False).agg(
        Islem_Sayisi=("Yevmiye_No", "count"),
        Borc_Toplam=("Borc", "sum"),
        Alacak_Toplam=("Alacak", "sum"),
        Aciklamalar=("Aciklama", lambda s: " / ".join(dict.fromkeys(str(x).strip() for x in s if str(x).strip()))[:180]),
    )
    cari_analiz_df["Borc_Toplam"] = cari_analiz_df["Borc_Toplam"].round(2)
    cari_analiz_df["Alacak_Toplam"] = cari_analiz_df["Alacak_Toplam"].round(2)
    cari_analiz_df["Net_Bakiye"] = (cari_analiz_df["Borc_Toplam"] - cari_analiz_df["Alacak_Toplam"]).round(2)
    cari_analiz_df = cari_analiz_df.sort_values(["Ana_Hesap", "Net_Bakiye"], ascending=[True, False])
else:
    cari_analiz_df = pd.DataFrame(columns=["Ana_Hesap", "Hesap_Kodu", "Cari_Etiket", "Islem_Sayisi", "Borc_Toplam", "Alacak_Toplam", "Net_Bakiye", "Aciklamalar"])

mizan_df = yev_df.groupby(["Ana_Hesap", "Hesap_Kodu"], as_index=False).agg(
    Hesap_Adi=("Hesap_Adi", "first"),
    Ornek_Cari_Aciklama=("Cari_veya_Taraf", lambda s: next((x for x in s if x), "")),
    Borc_Toplam=("Borc", "sum"),
    Alacak_Toplam=("Alacak", "sum"),
)
mizan_df["Borc_Toplam"] = mizan_df["Borc_Toplam"].round(2)
mizan_df["Alacak_Toplam"] = mizan_df["Alacak_Toplam"].round(2)
mizan_df["Net_Bakiye"] = (mizan_df["Borc_Toplam"] - mizan_df["Alacak_Toplam"]).round(2)
mizan_df["Bakiye_Yonu"] = mizan_df["Net_Bakiye"].apply(
    lambda x: "Borç" if x > 0.005 else ("Alacak" if x < -0.005 else "Sıfır")
)


def _beklenen_yon(hesap_kodu):
    k = str(hesap_kodu).strip()
    if k.startswith(("1", "2", "7", "62", "63", "65", "66", "68")):
        return "Borç"
    if k.startswith(("3", "4", "5", "60", "61", "64", "67", "69")):
        return "Alacak"
    return "Kontrol"


mizan_df["Beklenen_Yon"] = mizan_df["Hesap_Kodu"].apply(_beklenen_yon)
mizan_df["Ters_Bakiye_Mi"] = mizan_df.apply(
    lambda r: (
        "EVET (Ters Bakiye)"
        if (
            (r["Beklenen_Yon"] == "Borç" and r["Net_Bakiye"] < -0.01)
            or (r["Beklenen_Yon"] == "Alacak" and r["Net_Bakiye"] > 0.01)
        )
        else "Normal"
    ),
    axis=1,
)

ters_bakiyeler_df = mizan_df[mizan_df["Ters_Bakiye_Mi"] == "EVET (Ters Bakiye)"].copy()
ters_bakiyeler_df["Ters_Tutar_TL"] = ters_bakiyeler_df["Net_Bakiye"].abs().round(2)
ters_bakiyeler_df = ters_bakiyeler_df.sort_values("Ters_Tutar_TL", ascending=False)


def _borc_bakiye_toplam(prefixes):
    sub = mizan_df[mizan_df["Hesap_Kodu"].astype(str).str.startswith(tuple(prefixes))]
    return round(float((sub["Borc_Toplam"] - sub["Alacak_Toplam"]).sum()), 2)


def _alacak_bakiye_toplam(prefixes):
    sub = mizan_df[mizan_df["Hesap_Kodu"].astype(str).str.startswith(tuple(prefixes))]
    return round(float((sub["Alacak_Toplam"] - sub["Borc_Toplam"]).sum()), 2)


donen_varliklar = _borc_bakiye_toplam(["10", "11", "12", "13", "15", "17", "18", "19"])
duran_varliklar = _borc_bakiye_toplam(["22", "23", "24", "25", "26", "27", "28", "29"])
aktif_toplam = round(donen_varliklar + duran_varliklar, 2)

kvyk = _alacak_bakiye_toplam(["30", "32", "33", "34", "35", "36", "37", "38", "39"])
uvyk = _alacak_bakiye_toplam(["40", "42", "43", "44", "47", "48", "49"])
ozkaynaklar = _alacak_bakiye_toplam(["50", "52", "54", "57", "58", "59"])
pasif_toplam = round(kvyk + uvyk + ozkaynaklar, 2)

bilanco_df = pd.DataFrame([
    {"Bilanço_Grubu": "AKTİF (VARLIKLAR)", "Kalem": "Dönen Varlıklar (10-19)", "Tutar_TL": donen_varliklar},
    {"Bilanço_Grubu": "AKTİF (VARLIKLAR)", "Kalem": "Duran Varlıklar (22-29)", "Tutar_TL": duran_varliklar},
    {"Bilanço_Grubu": "AKTİF (VARLIKLAR)", "Kalem": "AKTİF TOPLAMI", "Tutar_TL": aktif_toplam},
    {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "Kısa Vadeli Yabancı Kaynaklar (30-39)", "Tutar_TL": kvyk},
    {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "Uzun Vadeli Yabancı Kaynaklar (40-49)", "Tutar_TL": uvyk},
    {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "Özkaynaklar (50-59)", "Tutar_TL": ozkaynaklar},
    {"Bilanço_Grubu": "PASİF (KAYNAKLAR)", "Kalem": "PASİF TOPLAMI", "Tutar_TL": pasif_toplam},
    {"Bilanço_Grubu": "DENGE KONTROLÜ", "Kalem": "Aktif - Pasif Farkı", "Tutar_TL": round(aktif_toplam - pasif_toplam, 2)},
])

brut_satislar = _alacak_bakiye_toplam(["60"])
satis_indirimleri = _borc_bakiye_toplam(["61"])
net_satislar = round(brut_satislar - satis_indirimleri, 2)
satislarin_maliyeti = _borc_bakiye_toplam(["62"])
brut_satis_kari = round(net_satislar - satislarin_maliyeti, 2)
faaliyet_giderleri = _borc_bakiye_toplam(["63", "76", "77"])
faaliyet_kari = round(brut_satis_kari - faaliyet_giderleri, 2)
diger_gelir_kar = _alacak_bakiye_toplam(["64", "67"])
diger_gider_zarar = _borc_bakiye_toplam(["65", "68"])
finansman_giderleri = _borc_bakiye_toplam(["66", "78"])
donem_kari_zarari = round(faaliyet_kari + diger_gelir_kar - diger_gider_zarar - finansman_giderleri, 2)
net_kar_marji_pct = round((donem_kari_zarari / net_satislar) * 100, 2) if net_satislar else 0.0
brut_kar_marji_pct = round((brut_satis_kari / net_satislar) * 100, 2) if net_satislar else 0.0

gelir_tablosu_df = pd.DataFrame([
    {"Kalem": "Brüt Satışlar (60)", "Tutar_TL": brut_satislar},
    {"Kalem": "Satış İndirimleri (-61)", "Tutar_TL": round(-satis_indirimleri, 2)},
    {"Kalem": "Net Satışlar", "Tutar_TL": net_satislar},
    {"Kalem": "Satışların Maliyeti (-62)", "Tutar_TL": round(-satislarin_maliyeti, 2)},
    {"Kalem": "★ BRÜT KÂR / ZARARI", "Tutar_TL": brut_satis_kari},
    {"Kalem": "Faaliyet Giderleri (-63 / 76-77)", "Tutar_TL": round(-faaliyet_giderleri, 2)},
    {"Kalem": "★ FAALİYET KÂRI / ZARARI", "Tutar_TL": faaliyet_kari},
    {"Kalem": "Diğer Gelir ve Kârlar (64+67)", "Tutar_TL": diger_gelir_kar},
    {"Kalem": "Diğer Gider ve Zararlar (-65-68)", "Tutar_TL": round(-diger_gider_zarar, 2)},
    {"Kalem": "Finansman Giderleri (-66 / 78)", "Tutar_TL": round(-finansman_giderleri, 2)},
    {"Kalem": "★ NET DÖNEM KÂRI / ZARARI", "Tutar_TL": donem_kari_zarari},
])

kar_ozet_df = pd.DataFrame([
    {"Kâr_Göstergesi": "Brüt Kâr Tutarı (TL)", "Değer": _tr_fmt(brut_satis_kari, 2)},
    {"Kâr_Göstergesi": "Brüt Kâr Marjı (%)", "Değer": f"%{_tr_fmt(brut_kar_marji_pct, 2)}"},
    {"Kâr_Göstergesi": "Faaliyet Kârı Tutarı (TL)", "Değer": _tr_fmt(faaliyet_kari, 2)},
    {"Kâr_Göstergesi": "Net Dönem Kârı / Zararı (TL)", "Değer": _tr_fmt(donem_kari_zarari, 2)},
    {"Kâr_Göstergesi": "Net Kâr Marjı (%)", "Değer": f"%{_tr_fmt(net_kar_marji_pct, 2)}"},
])

aylik_rows = []
for ay, g in yev_df.groupby("Ay"):
    ay_satis = float(g[g["Hesap_Kodu"].str.startswith("60")]["Alacak"].sum() - g[g["Hesap_Kodu"].str.startswith("60")]["Borc"].sum())
    ay_maliyet = float(g[g["Hesap_Kodu"].str.startswith("62")]["Borc"].sum() - g[g["Hesap_Kodu"].str.startswith("62")]["Alacak"].sum())
    ay_fg = float(g[g["Hesap_Kodu"].str.startswith(("63", "76", "77"))]["Borc"].sum() - g[g["Hesap_Kodu"].str.startswith(("63", "76", "77"))]["Alacak"].sum())
    ay_fing = float(g[g["Hesap_Kodu"].str.startswith(("66", "78"))]["Borc"].sum() - g[g["Hesap_Kodu"].str.startswith(("66", "78"))]["Alacak"].sum())
    ay_kar = ay_satis - ay_maliyet - ay_fg - ay_fing
    aylik_rows.append({
        "Ay": ay,
        "Net_Satislar": round(ay_satis, 2),
        "Brut_Kar": round(ay_satis - ay_maliyet, 2),
        "Tahmini_Net_Kar": round(ay_kar, 2),
    })
aylik_df = pd.DataFrame(aylik_rows).sort_values("Ay")

sorgu_birlesik_df = (
    pd.concat(st.session_state.sorgu_kayitlari, ignore_index=True).drop_duplicates()
    if st.session_state.sorgu_kayitlari
    else pd.DataFrame(columns=["Yevmiye_No", "Satir_No", "Tarih", "Hesap_Kodu", "Hesap_Adi", "Cari_veya_Taraf", "Borc", "Alacak", "Aciklama"])
)

excel_bytes = build_dashboard_excel_bytes(
    kar_ozet_df, gelir_tablosu_df, bilanco_df, ters_bakiyeler_df,
    cari_analiz_df, aylik_df, mizan_df, muavin_cikti_df, sorgu_birlesik_df,
    donem_kari_zarari, brut_satis_kari, faaliyet_kari,
)

# --- ÜST METRİK KARTLARI ---
m1, m2, m3, m4 = st.columns(4)
m1.metric("Net Dönem Kârı / Zararı", f"{_tr_fmt(donem_kari_zarari, 2)} TL", f"Marj: %{_tr_fmt(net_kar_marji_pct, 2)}")
m2.metric("Brüt Kâr", f"{_tr_fmt(brut_satis_kari, 2)} TL", f"Marj: %{_tr_fmt(brut_kar_marji_pct, 2)}")
m3.metric("Faaliyet Kârı", f"{_tr_fmt(faaliyet_kari, 2)} TL")
m4.metric("Ters Bakiye Adedi", f"{len(ters_bakiyeler_df):,}".replace(",", "."))

st.download_button(
    label="Dashboard Excel Raporunu İndir (.xlsx)",
    data=excel_bytes,
    file_name="edefter_kar_bilanco_cari_muavin_dashboard.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    type="primary",
)

# --- YEVMIYE KAYIT NO SORGULAMA (BORÇ & ALACAK TOPLAMLARI DAHİL) ---
st.markdown("### Yevmiye Kayıt No Sorgulama")
tum_kayit_nolari = sorted(
    set(str(x).strip() for x in yev_df["Yevmiye_No"] if str(x).strip()),
    key=lambda s: (0, int(s)) if s.isdigit() else (1, s),
)

q_col1, q_col2 = st.columns([2, 2])
with q_col1:
    girilen_no = st.text_input("Yevmiye Kayıt No Yazın", placeholder="Örn: 5")
with q_col2:
    secilen_no = st.selectbox("veya Kayıt No Seçin", options=[""] + tum_kayit_nolari)

aktif_no = girilen_no.strip() or secilen_no.strip()
if aktif_no:
    col_no = yev_df["Yevmiye_No"].astype(str).str.strip()
    secili_kayit = yev_df[col_no == aktif_no].copy()
    if secili_kayit.empty:
        st.warning(f"'{aktif_no}' numaralı yevmiye kaydı bulunamadı.")
    else:
        yk_sayi = secili_kayit["Yevmiye_No"].astype(str).str.strip().nunique()
        hs_sayi = secili_kayit["Hesap_Kodu"].astype(str).str.strip().nunique()
        st_sayi = len(secili_kayit)
        tb = round(float(secili_kayit["Borc"].sum()), 2)
        ta = round(float(secili_kayit["Alacak"].sum()), 2)
        fark_tutar = round(tb - ta, 2)

        st.success(f"{yk_sayi} Yevmiye Kaydı | {hs_sayi} Hesap | {st_sayi} Satır")

        k_m1, k_m2, k_m3 = st.columns(3)
        k_m1.metric("Toplam Borç", f"{_tr_fmt(tb, 2)} TL")
        k_m2.metric("Toplam Alacak", f"{_tr_fmt(ta, 2)} TL")
        k_m3.metric("Borç - Alacak Farkı", f"{_tr_fmt(fark_tutar, 2)} TL")

        detay_goster = secili_kayit[[
            "Yevmiye_No", "Satir_No", "Tarih", "Hesap_Kodu", "Hesap_Adi",
            "Cari_veya_Taraf", "Borc", "Alacak", "Aciklama"
        ]].copy()

        toplam_satir = pd.DataFrame([{
            "Yevmiye_No": aktif_no,
            "Satir_No": "",
            "Tarih": "",
            "Hesap_Kodu": "",
            "Hesap_Adi": "TOPLAM",
            "Cari_veya_Taraf": "",
            "Borc": tb,
            "Alacak": ta,
            "Aciklama": f"Fark: {_tr_fmt(fark_tutar, 2)} TL",
        }])
        tablo_ve_toplam = pd.concat([detay_goster, toplam_satir], ignore_index=True)

        st.dataframe(
            _format_df_ondalik(tablo_ve_toplam, num_cols={"Borc", "Alacak"}, decimals=2),
            use_container_width=True,
        )
        st.session_state.sorgu_kayitlari.append(detay_goster)

# --- GRAFİKLER ---
tr_axis_fmt = FuncFormatter(lambda x, pos: _tr_fmt(x, 2))
g_col1, g_col2 = st.columns(2)
with g_col1:
    fig1, ax1 = plt.subplots(figsize=(6.5, 3.5))
    if not aylik_df.empty:
        ax1.bar(aylik_df["Ay"], aylik_df["Net_Satislar"], label="Net Satış")
        ax1.bar(aylik_df["Ay"], aylik_df["Brut_Kar"], label="Brüt Kâr")
        ax1.bar(aylik_df["Ay"], aylik_df["Tahmini_Net_Kar"], label="Tahmini Net Kâr")
        ax1.yaxis.set_major_formatter(tr_axis_fmt)
        ax1.legend()
        ax1.tick_params(axis="x", rotation=25)
    ax1.set_title("Aylık Satış, Brüt Kâr & Tahmini Net Kâr (TL)")
    plt.tight_layout()
    st.pyplot(fig1)

with g_col2:
    fig2, ax2 = plt.subplots(figsize=(6.5, 3.5))
    kar_bar_df = gelir_tablosu_df[gelir_tablosu_df["Kalem"].str.contains("★|Net Satışlar", regex=True)]
    if not kar_bar_df.empty:
        ax2.barh(kar_bar_df["Kalem"], kar_bar_df["Tutar_TL"])
        ax2.xaxis.set_major_formatter(tr_axis_fmt)
    ax2.set_title("Kâr Odaklı Gelir Tablosu Özeti (TL)")
    plt.tight_layout()
    st.pyplot(fig2)

# --- SEKMELER ---
tabs = st.tabs([
    "Gelir Tablosu & Kâr",
    "Bilanço",
    "Ters Bakiyeler",
    "Cari Analiz (120/320)",
    "Muavin & Mizan",
])

with tabs[0]:
    st.dataframe(_format_df_ondalik(gelir_tablosu_df, num_cols={"Tutar_TL"}, decimals=2), use_container_width=True)
    st.dataframe(kar_ozet_df, use_container_width=True)

with tabs[1]:
    st.dataframe(_format_df_ondalik(bilanco_df, num_cols={"Tutar_TL"}, decimals=2), use_container_width=True)

with tabs[2]:
    st.dataframe(
        _format_df_ondalik(
            ters_bakiyeler_df[["Hesap_Kodu", "Hesap_Adi", "Beklenen_Yon", "Bakiye_Yonu", "Net_Bakiye", "Ters_Tutar_TL"]],
            num_cols={"Net_Bakiye", "Ters_Tutar_TL"},
            decimals=2,
        ),
        use_container_width=True,
    )

with tabs[3]:
    st.dataframe(
        _format_df_ondalik(
            cari_analiz_df,
            num_cols={"Borc_Toplam", "Alacak_Toplam", "Net_Bakiye"},
            int_cols={"Islem_Sayisi"},
            decimals=2,
        ),
        use_container_width=True,
    )

with tabs[4]:
    st.subheader("Muavin")
    st.dataframe(
        _format_df_ondalik(muavin_cikti_df, num_cols={"Borc", "Alacak", "Net_Hareket"}, decimals=2),
        use_container_width=True,
    )
    st.subheader("Mizan")
    st.dataframe(
        _format_df_ondalik(mizan_df, num_cols={"Borc_Toplam", "Alacak_Toplam", "Net_Bakiye"}, decimals=2),
        use_container_width=True,
    )
