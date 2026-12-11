import streamlit as st
import threading
import pandas as pd
import math
import os
import json
from google import genai
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

FAYL_KILIDI = threading.Lock()
FAYL_ADI = "Cudo_Klublar_Bazasi.xlsx"
import base64

def logo_base64_al(fayl_yolu="acf_logo.png"):
    if os.path.exists(fayl_yolu):
        with open(fayl_yolu, "rb") as f:
            return base64.b64encode(f.read()).decode()
    return ""
SUTUNLAR = [
    "Klubun yerləşdiyi rayon", "Zalın adı (ümumi)", "Klubun Judo Managerdə adı",
    "Klubun Judo Managerdə kodu", "Klubun Lisenziya kodu", "Sahə (m²)",
    "Zalın ünvanı", "Əlaqə nömrəsi", "Müəllimlərin adı", "Müəllim sayı",
    "Müəllimin yaşı", "Şəxsiyyət vəsiqəsinin FİN kodu", "Qız", "Oğlan",
    "Cəmi idmançı", "Potensial idmançı sayı", "Orta doluluq",
    "Nəticə", "Əlavə not", "Qeyd"
]
import gspread
from google.oauth2.service_account import Credentials

def google_sheets_baglan():
    scopes = [
        "https://googleapis.com",
        "https://googleapis.com"
    ]
    creds = Credentials.from_service_account_info(st.secrets["gcp_service_account"], scopes=scopes)
    gc = gspread.authorize(creds)
    return gc.open("ACF_Databaza")

def buluddan_oxu():
    try:
        sh = google_sheets_baglan()
        butun_data = []
        for vereq_adi in ["Bakı", "Sumqayıt", "Region"]:
            try:
                ws = sh.worksheet(vereq_adi)
                data = ws.get_all_records()
                if data:
                    butun_data.append(pd.DataFrame(data))
            except Exception:
                continue

        if butun_data:
            df = pd.concat(butun_data, ignore_index=True)
            for col in SUTUNLAR:
                if col not in df.columns:
                    df[col] = ""
            return df[SUTUNLAR].fillna("")
    except Exception:
        pass
    return pd.DataFrame(columns=SUTUNLAR)

def buluda_yaz(df_yekun):
    sh = google_sheets_baglan()
    df_temiz = df_yekun.fillna("").astype(str)
    r_ser = df_temiz["Klubun yerləşdiyi rayon"].str.strip()

    bolgeler = {
        "Bakı": df_temiz[r_ser.str.startswith("Bakı")],
        "Sumqayıt": df_temiz[r_ser == "Sumqayıt"],
        "Region": df_temiz[(~r_ser.str.startswith("Bakı")) & (r_ser != "Sumqayıt")]
    }
    for vereq_adi, d_vereq in bolgeler.items():
        ws = sh.worksheet(vereq_adi)
        ws.clear()
        ws.update([d_vereq.columns.values.tolist()] + d_vereq.values.tolist())

RAYONLAR = [
    "Bakı - Binəqədi", "Bakı - Xətai", "Bakı - Xəzər", "Bakı - Qaradağ",
    "Bakı - Nərimanov", "Bakı - Nəsimi", "Bakı - Nizami", "Bakı - Pirallahı",
    "Bakı - Sabunçu", "Bakı - Səbail", "Bakı - Suraxanı", "Bakı - Yasamal",
    "Sumqayıt", "Gəncə", "Mingəçevir", "Şirvan", "Lənkəran", "Şəki", "Yevlax",
    "Abşeron", "Ağcabədi", "Ağdam", "Ağdaş", "Ağstafa", "Ağsu", "Astara",
    "Balakən", "Beyləqan", "Bərdə", "Biləsuvar", "Cəbrayıl", "Cəlilabad",
    "Daşkəsən", "Füzuli", "Gədəbəy", "Goranboy", "Göyçay", "Göygöl",
    "Hacıqabul", "Xaçmaz", "Xızı", "Xocavənd", "İmişli", "İsmayıllı",
    "Kəlbəcər", "Kürdəmir", "Qax", "Qazax", "Qəbələ", "Qobustan", "Quba",
    "Qubadlı", "Qusar", "Laçın", "Lerik", "Masallı", "Neftçala", "Oğuz",
    "Saatlı", "Sabirabad", "Salyan", "Samux", "Siyəzən", "Şabran", "Şamaxı",
    "Şəmkir", "Şuşa", "Tərtər", "Tovuz", "Ucar", "Yardımlı", "Zaqatala",
    "Zəngilan", "Zərdab", "Naxçıvan MR"
]


def hesabla_netice(sahe, qiz, oglan):
    cemi_idmanci = int(qiz) + int(oglan)
    potensial = math.ceil((float(sahe) / 4) * 4)
    if potensial <= 0:
        potensial = 1
    doluluq_faiz = math.ceil((cemi_idmanci / potensial) * 100)

    if doluluq_faiz >= 70:
        netice = "Əla"
    elif doluluq_faiz >= 50:
        netice = "Yaxşı"
    elif doluluq_faiz >= 30:
        netice = "Qənaətbəxş"
    else:
        netice = "Qeyri-qənaətbəxş"

    return cemi_idmanci, potensial, f"{doluluq_faiz}%", netice


def vereqi_dizayn_et(ws):
    basliq_fon = PatternFill(start_color="0F2C59", end_color="0F2C59", fill_type="solid")
    basliq_srift = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    merkez_duzulus = Alignment(horizontal="center", vertical="center", wrap_text=True)
    sol_duzulus = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ince_xett = Side(border_style="thin", color="D9D9D9")
    cercive = Border(left=ince_xett, right=ince_xett, top=ince_xett, bottom=ince_xett)

    reng_ela = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    reng_yaxsi = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    reng_qenaetbexs = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    reng_qeyri = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    ws.row_dimensions[1].height = 34
    for cell in ws[1]:
        cell.fill = basliq_fon
        cell.font = basliq_srift
        cell.alignment = merkez_duzulus
        cell.border = cercive

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        ws.row_dimensions[row[0].row].height = 24
        for cell in row:
            cell.border = cercive
            cell.font = Font(name="Calibri", size=11)
            if cell.column in (1, 2, 3, 7, 9, 19, 20):
                cell.alignment = sol_duzulus
            else:
                cell.alignment = merkez_duzulus

            if cell.column == 18:
                val = str(cell.value)
                if val == "Əla":
                    cell.fill = reng_ela
                elif val == "Yaxşı":
                    cell.fill = reng_yaxsi
                elif val == "Qənaətbəxş":
                    cell.fill = reng_qenaetbexs
                elif val == "Qeyri-qənaətbəxş":
                    cell.fill = reng_qeyri

    if ws.max_row >= 1:
        ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    for col in ws.columns:
        max_uzunluq = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = max(max_uzunluq + 5, 14)


def excele_pesekar_yaz(df):
    rayon_sutunu = df["Klubun yerləşdiyi rayon"].astype(str)
    baki_df = df[rayon_sutunu.str.startswith("Bakı")]
    sumqayit_df = df[rayon_sutunu == "Sumqayıt"]
    region_df = df[(~rayon_sutunu.str.startswith("Bakı")) & (rayon_sutunu != "Sumqayıt")]

    with pd.ExcelWriter(FAYL_ADI, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Ümumi Baza")
        baki_df.to_excel(writer, index=False, sheet_name="Bakı nüsxəsi")
        sumqayit_df.to_excel(writer, index=False, sheet_name="Sumqayıt nüsxəsi")
        region_df.to_excel(writer, index=False, sheet_name="Region nüsxəsi")

        for sheet_name in ["Ümumi Baza", "Bakı nüsxəsi", "Sumqayıt nüsxəsi", "Region nüsxəsi"]:
            vereqi_dizayn_et(writer.sheets[sheet_name])


st.set_page_config(page_title="Azərbaycan Cüdo Federasiyası | Elektron Baza", page_icon="🥋", layout="wide")

logo_b64 = logo_base64_al("acf_logo.png")
bg_watermark = f'url("data:image/png;base64,{logo_b64}")' if logo_b64 else "none"

st.markdown(f"""
<style>
    @import url('https://googleapis.com');

    .stApp {{
        background-color: #16263E !important;
        background-image: 
            linear-gradient(135deg, rgba(15, 29, 51, 0.90) 0%, rgba(30, 53, 87, 0.86) 50%, rgba(15, 29, 51, 0.92) 100%),
            {bg_watermark} !important;
        background-repeat: no-repeat, no-repeat !important;
        background-position: center center, center 55% !important;
        background-attachment: fixed, fixed !important;
        background-size: cover, 520px auto !important;
        color: #F1F5F9 !important;
        font-family: 'Plus Jakarta Sans', sans-serif !important;
    }}
    h1, h2, h3, h4, p, label, .stMarkdown, div[data-testid="stWidgetLabel"] p {{
        color: #F1F5F9 !important;
    }}
    .header-banner {{
        background: linear-gradient(135deg, rgba(10, 22, 42, 0.94) 0%, rgba(20, 44, 78, 0.92) 100%) !important;
        backdrop-filter: blur(10px);
        padding: 38px 32px;
        border-radius: 20px;
        margin-bottom: 24px;
        text-align: center;
        border: 1px solid rgba(56, 189, 248, 0.3);
        box-shadow: 0 18px 40px rgba(0, 0, 0, 0.35);
    }}
    .header-banner h1 {{
        font-family: 'Playfair Display', serif !important;
        color: #38BDF8 !important;
        margin: 0;
        font-size: 36px;
        font-weight: 700;
    }}
    .header-banner p {{
        color: #CBD5E1 !important;
        margin: 10px auto 0 auto;
        font-size: 15px;
    }}
    .header-badge {{
        display: inline-block;
        background-color: rgba(56, 189, 248, 0.16);
        color: #38BDF8 !important;
        border: 1px solid rgba(56, 189, 248, 0.45);
        padding: 5px 16px;
        border-radius: 30px;
        font-size: 12px;
        font-weight: 700 !important;
        letter-spacing: 1px;
        margin-bottom: 12px;
    }}
    .info-card, div[data-testid="stForm"] {{
        background: rgba(18, 34, 58, 0.84) !important;
        backdrop-filter: blur(12px);
        padding: 24px !important;
        border-radius: 16px !important;
        border: 1px solid rgba(56, 189, 248, 0.25) !important;
        box-shadow: 0 12px 30px rgba(0, 0, 0, 0.28) !important;
    }}
    input, textarea, div[data-baseweb="select"] > div, div[data-baseweb="input"] > div {{
        background-color: rgba(11, 22, 39, 0.9) !important;
        color: #F8FAFC !important;
        border: 1px solid rgba(56, 189, 248, 0.35) !important;
        border-radius: 12px !important;
    }}
    .stTabs [data-baseweb="tab"] {{
        background-color: rgba(18, 34, 58, 0.85) !important;
        color: #CBD5E1 !important;
        border-radius: 24px !important;
        padding: 10px 22px !important;
        border: 1px solid rgba(56, 189, 248, 0.25) !important;
        margin-right: 8px;
    }}
    .stTabs [aria-selected="true"] {{
        background: linear-gradient(90deg, #0284C7 0%, #38BDF8 100%) !important;
        color: #071324 !important;
        font-weight: 700 !important;
    }}
    .stTabs [aria-selected="true"] p {{
        color: #071324 !important;
    }}
    button, .stButton > button, .stDownloadButton > button {{
        background: linear-gradient(90deg, #0284C7 0%, #38BDF8 100%) !important;
        color: #071324 !important;
        border: none !important;
        border-radius: 28px !important;
        padding: 10px 24px !important;
        font-weight: 700 !important;
        box-shadow: 0 6px 18px rgba(56, 189, 248, 0.25) !important;
    }}
    button p, .stButton > button p, .stDownloadButton > button p {{
        color: #071324 !important;
    }}
    div[data-testid="metric-container"] {{
        background: rgba(18, 34, 58, 0.86) !important;
        backdrop-filter: blur(10px);
        border: 1px solid rgba(56, 189, 248, 0.25) !important;
        padding: 20px 22px !important;
        border-radius: 16px !important;
    }}
    div[data-testid="stMetricValue"] {{
        color: #38BDF8 !important;
        font-family: 'Playfair Display', serif !important;
        font-size: 34px !important;
    }}
    div[data-testid="stExpander"] summary {{
        background-color: rgba(18, 34, 58, 0.9) !important;
        color: #38BDF8 !important;
        border: 1px solid rgba(56, 189, 248, 0.3) !important;
        border-radius: 14px !important;
    }}
</style>
""", unsafe_allow_html=True)
if "xos_geldiniz_kecildi" not in st.session_state:
    st.session_state.xos_geldiniz_kecildi = False

if not st.session_state.xos_geldiniz_kecildi:
    logo_b64_giris = logo_base64_al("acf_logo.png")
    logo_giris_html = f'<img src="data:image/png;base64,{logo_b64_giris}" class="pulse-logo">' if logo_b64_giris else ""

    st.markdown(f"""
    <style>
        @keyframes fadeInUp {{
            0% {{ opacity: 0; transform: translateY(35px) scale(0.96); }}
            100% {{ opacity: 1; transform: translateY(0) scale(1); }}
        }}
        @keyframes pulseGlow {{
            0% {{ transform: scale(1); filter: drop-shadow(0 0 12px rgba(56, 189, 248, 0.4)); }}
            50% {{ transform: scale(1.06); filter: drop-shadow(0 0 28px rgba(245, 158, 11, 0.8)); }}
            100% {{ transform: scale(1); filter: drop-shadow(0 0 12px rgba(56, 189, 248, 0.4)); }}
        }}
        .welcome-box {{
            animation: fadeInUp 0.9s ease-out forwards;
            background: linear-gradient(145deg, rgba(12, 26, 48, 0.95), rgba(22, 46, 82, 0.92));
            border: 1px solid rgba(56, 189, 248, 0.4);
            border-top: 4px solid #F59E0B;
            border-radius: 24px;
            padding: 50px 30px;
            text-align: center;
            margin-top: 35px;
            box-shadow: 0 24px 50px rgba(0, 0, 0, 0.5);
        }}
        .pulse-logo {{
            height: 120px;
            margin-bottom: 20px;
            animation: pulseGlow 3s infinite ease-in-out;
        }}
        .welcome-title {{
            font-size: 30px;
            font-weight: 700;
            color: #38BDF8 !important;
            margin-bottom: 14px;
        }}
        .welcome-sub {{
            font-size: 16px;
            color: #E2E8F0 !important;
            max-width: 600px;
            margin: 0 auto 10px auto;
            line-height: 1.6;
        }}
    </style>

    <div class="welcome-box">
        {logo_giris_html}
        <div class="welcome-title">Azərbaycan Cüdo Federasiyasının Məlumat Bazasına Xoş Gəlmisiniz!</div>
        <div class="welcome-sub">
            Hörmətli məşqçi-müəllim, ölkə üzrə cüdo zallarının və idmançıların vahid elektron qeydiyyat sisteminə daxil olmaq üçün aşağıdakı düyməyə sıxın.
        </div>
    </div>
    """, unsafe_allow_html=True)

    st.write("")
    _, orta_col, _ = st.columns([1, 1.5, 1])
    with orta_col:
        if st.button("🚀 Məlumatların Daxil Edilməsinə Keç", use_container_width=True):
            st.session_state.xos_geldiniz_kecildi = True
            st.rerun()

    st.stop()
logo_b64 = logo_base64_al("acf_logo.png")
logo_html = f'<img src="data:image/png;base64,{logo_b64}" style="height: 92px; margin-bottom: 14px; filter: drop-shadow(0 6px 16px rgba(56,189,248,0.5));">' if logo_b64 else ""

st.markdown(f"""
<div class="header-banner" style="border-top: 4px solid #F59E0B; border-bottom: 2px solid rgba(56,189,248,0.35);">
    {logo_html}
    <div class="header-badge">AZƏRBAYCAN CÜDO FEDERASİYASI • 2026</div>
    <h1>MƏŞQÇİ-MÜƏLLİMLƏRİN VAHİD QEYDİYYAT PORTALI</h1>
    <p>Ölkə üzrə cüdo zallarının elektron uçotu, infrastruktur monitorinqi və rəqəmsal analitika sistemi</p>
</div>
""", unsafe_allow_html=True)

# Müəllimlər üçün diqqətəlayiq status kartları
k1, k2, k3 = st.columns(3)
with k1:
    st.markdown("""
    <div class="info-card" style="text-align: center; padding: 16px; border-top: 3px solid #38BDF8;">
        <div style="font-size: 20px; color: #38BDF8; font-weight: 700;">100% Rəqəmsal</div>
        <div style="font-size: 13px; color: #94A3B8; margin-top: 4px;">Vahid elektron bazaya birbaşa giriş</div>
    </div>
    """, unsafe_allow_html=True)
with k2:
    st.markdown("""
    <div class="info-card" style="text-align: center; padding: 16px; border-top: 3px solid #F59E0B;">
        <div style="font-size: 20px; color: #F59E0B; font-weight: 700;">AI Dəstəkli</div>
        <div style="font-size: 13px; color: #94A3B8; margin-top: 4px;">Qeydlərin avtomatik rəsmiləşdirilməsi</div>
    </div>
    """, unsafe_allow_html=True)
with k3:
    st.markdown("""
    <div class="info-card" style="text-align: center; padding: 16px; border-top: 3px solid #22C55E;">
        <div style="font-size: 20px; color: #22C55E; font-weight: 700;">Çoxzallı Uçot</div>
        <div style="font-size: 13px; color: #94A3B8; margin-top: 4px;">Bütün filialların eyni anda qeydiyyatı</div>
    </div>
    """, unsafe_allow_html=True)

admin_rejim = st.query_params.get("admin") == "acf2026.2027!1NUSRET"

if admin_rejim:
    tab1, tab2, tab3, tab4 = st.tabs([
        "📝 Müəllim Qeydiyyat Portalı",
        "🔐 Federasiya İdarəetmə Mərkəzi",
        "ℹ️ Təlimat və Dəstək",
        "🤖 AI Köməkçi"
    ])
else:
    tab1, tab3, tab4 = st.tabs([
        "📝 Müəllim Qeydiyyat Portalı",
        "ℹ️ Təlimat və Dəstək",
        "🤖 AI Köməkçi"
    ])
    tab2 = None

with tab1:

    st.info(
        "Hörmətli məşqçi-müəllimlər, klubunuzun bir və ya bir neçə zalı (filialı) varsa, zal sayını seçərək bütün zalları eyni anda bazaya daxil edə bilərsiniz.")

    zal_sayi = st.number_input("Klubun (və ya müəllimin) ümumi zal / filial sayı:", min_value=1, max_value=10, value=1,
                               step=1)

    with st.form("klub_formu", clear_on_submit=True):
        st.markdown("### 👤 Baş Məşqçi və Ümumi Məlumatlar")
        m_col1, m_col2 = st.columns(2)
        with m_col1:
            muellim_adi = st.text_input("Müəllimlərin adı, soyadı *")
            elaqe = st.text_input("Əlaqə nömrəsi (WhatsApp aktiv) *")
        with m_col2:
            muellim_sayi = st.number_input("Ümumi müəllim sayı *", min_value=1, step=1)
            muellim_yasi = st.text_input("Müəllimin yaşı (bir neçədirsə vergüllə yazın) *")
            fin_kod = st.text_input("Baş məşqçinin FİN kodu (7 simvol) *", max_chars=7).upper()

        st.divider()
        zallar_melumat = []

        for i in range(int(zal_sayi)):
            st.markdown(f"### 🏢 Zal #{i + 1} Məlumatları")
            z_col1, z_col2 = st.columns(2)
            with z_col1:
                rayon = st.selectbox(f"Zal #{i + 1} - Yerləşdiyi rayon/şəhər *", RAYONLAR, key=f"rayon_{i}")
                zal_adi = st.text_input(f"Zal #{i + 1} - Zalın adı (ümumi) *", key=f"zal_{i}")
                baslama_tarixi = st.date_input(f"{i + 1}-ci zalda cüdo fəaliyyətinin başlama tarixi *",
                                               format="DD.MM.YYYY", key=f"baslama_tarixi_{i}")
                sahe = st.number_input(f"Zal #{i + 1} - Sahə (m²) *", min_value=1.0, step=1.0, key=f"sahe_{i}")
                unvan = st.text_input(f"Zal #{i + 1} - Zalın dəqiq ünvanı *", key=f"unvan_{i}")
            with z_col2:
                qiz = st.number_input(f"Zal #{i + 1} - Qız idmançı sayı *", min_value=0, step=1, key=f"qiz_{i}")
                oglan = st.number_input(f"Zal #{i + 1} - Oğlan idmançı sayı *", min_value=0, step=1, key=f"oglan_{i}")
                elave_not = st.text_area(f"Zal #{i + 1} - Əlavə not (zalın şəraiti, ehtiyaclar)", key=f"not_{i}")

            zallar_melumat.append({
                "rayon": rayon, "zal_adi": zal_adi, "sahe": sahe,
                "unvan": unvan, "qiz": qiz, "oglan": oglan, "elave_not": elave_not,
                "Zalda fəaliyyətin başlama tarixi": baslama_tarixi.strftime("%d.%m.%Y"),
            })
            st.divider()

        gonder = st.form_submit_button("✅ Məlumatları Federasiya Bazasına Göndər", use_container_width=True,
                                       type="primary")

        if gonder:
            xeta_var = False
            if not muellim_adi or not elaqe or len(fin_kod) != 7:
                xeta_var = True

        for z in zallar_melumat:
            if not z["zal_adi"] or not z["unvan"]:
                xeta_var = True
        if xeta_var:
            st.error("⚠️ Zəhmət olmasa bütün vacib (*) xanaları doldurun və FİN kodun 7 simvol olduğuna əmin olun!")
        else:
            api_key_form = st.secrets.get("GEMINI_API_KEY", "")
            yeni_setirler = []
            for z in zallar_melumat:
                cemi_idmanci, potensial, doluluq_str, netice = hesabla_netice(z["sahe"], z["qiz"], z["oglan"])
                son_not = z["elave_not"]

                if api_key_form and str(son_not).strip() != "":
                    try:
                        c_ai = genai.Client(api_key=api_key_form)
                        r_ai = c_ai.models.generate_content(
                            model="gemini-3.8-flash",
                            contents=f"Aşağıdakı idman zalı qeydini Azərbaycan dilində çox qısa, rəsmi və səliqəli bir cümləyə çevir (yalnız düzəldilmiş mətni yaz): {son_not}"
                        )
                        son_not = r_ai.text.strip()
                    except Exception:
                        pass

                yeni_setirler.append([
                    z["rayon"], z["zal_adi"], "", "", "", z["sahe"], z["unvan"], elaqe,
                    muellim_adi, muellim_sayi, muellim_yasi, fin_kod,
                    z["qiz"], z["oglan"], cemi_idmanci, potensial, doluluq_str,
                    netice, son_not, ""
                ])
                movcud_bulud_df = buluddan_oxu()
                yekun_bulud_df = pd.concat([movcud_bulud_df, yeni_df], ignore_index=True)
                buluda_yaz(yekun_bulud_df)
                st.success(f"🎉 Təşəkkürlər, {muellim_adi}! {len(yeni_setirler)} zal üzrə məlumatlar avtomatik olaraq müvafiq nüsxəyə (Bakı / Sumqayıt / Region) əlavə edildi.")
                st.markdown("""
                                <div class="info-card" style="border-left: 6px solid #22C55E; background: rgba(34, 197, 94, 0.12); margin-top: 10px;">
                                    <h4 style="color: #22C55E !important; margin: 0 0 6px 0;">✅ Elektron Qeydiyyat Təsdiqləndi</h4>
                                    <p style="margin: 0; font-size: 14px;">Məlumatlarınız Azərbaycan Cüdo Federasiyasının 2026-cı il vahid elektron bazasına uğurla əlavə edildi.</p>
                                </div>
                                """, unsafe_allow_html=True)

        st.error("❌ Şifrə yanlışdır!")
    st.divider()
    st.markdown("""
        <div class="info-card" style="border-left: 5px solid #38BDF8;">
            <h4 style="color: #38BDF8 !important; margin: 0 0 6px 0;">📸 Tatami, zal və məşqçilərin fotoşəkilləri bölməsi </h4>
            <p style="margin: 0; font-size: 14px;">Zalın tatami örtüyünü və ümumi görünüşünü əks etdirən <b>aydın və işıqlı</b> şəkilləri buradan göndərin (bulanıq şəkillər sistem tərəfindən avtomatik geri qaytarılır):</p>
        </div>
        """, unsafe_allow_html=True)

    with st.form("telegram_sekil_formu", clear_on_submit=True):
        c_s1, c_s2, c_s3 = st.columns(3)
        with c_s1:
            s_muellim = st.text_input("Müəllimin Adı və Soyadı *")
        with c_s2:
            s_rayon = st.text_input("Rayon / Şəhər *")
        with c_s3:
            s_zal = st.text_input("Zalın Adı *")

        yuklenen_sekiller = st.file_uploader(
            "Zalın şəkillərini seçin (JPG, PNG - bir neçə şəkil seçə bilərsiniz)",
            type=["jpg", "jpeg", "png"],
            accept_multiple_files=True
        )
        sekil_btn = st.form_submit_button("📤 Şəkilləri Göndər")

        if sekil_btn:
            if not s_muellim or not s_rayon or not s_zal or not yuklenen_sekiller:
                st.warning("Zəhmət olmasa bütün xanaları doldurun və ən azı 1 şəkil seçin.")
            else:
                import cv2
                import numpy as np
                import requests

                import re
                bot_token = re.sub(r"\s+", "", str(st.secrets.get("TELEGRAM_BOT_TOKEN", "")))
                chat_id = re.sub(r"\s+", "", str(st.secrets.get("TELEGRAM_CHAT_ID", "")))

                bulanik_siyahisi = []
                temiz_sekiller = []

                # 1. Bulanıqlıq yoxlaması (Laplacian keskinlik testi)
                for sekil in yuklenen_sekiller:
                    fayl_bayt = np.asarray(bytearray(sekil.read()), dtype=np.uint8)
                    sekil.seek(0)
                    img = cv2.imdecode(fayl_bayt, cv2.IMREAD_GRAYSCALE)
                    if img is not None:
                        keskinlik = cv2.Laplacian(img, cv2.CV_64F).var()
                        # 65-dən aşağı göstərici şəklin bulanıq olduğunu bildirir
                        if keskinlik < 65:
                            bulanik_siyahisi.append(sekil.name)
                        else:
                            temiz_sekiller.append(sekil)

                if bulanik_siyahisi:
                    st.error(
                        f"⚠️ **Diqqət, hörmətli {s_muellim}!** Yüklədiyiniz aşağıdakı şəkillər **aydın düşməyib (bulanıqdır)**: "
                        f"**{', '.join(bulanik_siyahisi)}**. Zəhmət olmasa kameranın obyektivini təmizləyib, daha işıqlı və aydın şəkillər çəkərək yenidən yoxlayın."
                    )
                elif not bot_token or not chat_id:
                    st.error("Sistemdə Telegram bağlantısı hələ aktivləşdirilməyib (Secrets bölməsini yoxlayın).")
                else:
                    with st.spinner("Aydınlıq təsdiqləndi! Şəkillər Federasiyanın bazasına yönləndirilir..."):
                        ugurlu_say = 0
                        for idx, sekil in enumerate(temiz_sekiller, 1):
                            basliq = (
                                f"🥋 **YENİ ZAL FOTOSU ({idx}/{len(temiz_sekiller)})**\n"
                                f"📍 **Rayon/Şəhər:** {s_rayon}\n"
                                f"🏛 **Zalın adı:** {s_zal}\n"
                                f"👨‍🏫 **Müəllim:** {s_muellim}"
                            )
                            temiz_token = bot_token.removeprefix("bot").strip()
                            baza_url = "https://" + "api.telegram.org" + "/bot"
                            url = baza_url + temiz_token + "/sendPhoto"
                            files = {"photo": (sekil.name, sekil.getvalue(), sekil.type)}
                            data = {"chat_id": chat_id, "caption": basliq, "parse_mode": "Markdown"}
                            try:
                                resp = requests.post(url, data=data, files=files, timeout=15)
                                if resp.status_code == 200:
                                    ugurlu_say += 1
                                else:
                                    st.error(f"Telegram cavabı: {resp.text}")
                            except Exception as e:
                                st.error(f"Göndərmə xətası: {e}")

                        if ugurlu_say == len(temiz_sekiller):
                            st.success(
                                f"✅ Təşəkkür edirik, {s_muellim}! {ugurlu_say} ədəd aydın zal şəkli birbaşa Federasiyanın arxivinə göndərildi.")
                        else:
                            st.warning(
                                f"⚠️ {ugurlu_say}/{len(temiz_sekiller)} şəkil göndərildi. Zəhmət olmasa internet bağlantısını yoxlayıb yenidən cəhd edin.")
if tab2 is not None:
    with tab2:
        sifre = st.text_input("İdarəetmə paneli şifrəsini daxil edin:", type="password")

        if sifre == "judo2026":
            # 1. KÖHNƏ EXCEL BAZASINI SİSTEMƏ YÜKLƏMƏ (İMPORT - V9.2 TAM UYĞUN)
            with st.expander("📂 Mövcud Vahid Excel Bazasını (V9.2) Sistemə Yüklə", expanded=True):
                st.info(
                    "V9.2 Excel faylını seçin. Sistem 'Regionlar nüsxəsi', 'Bakı nüsxəsi' və 'Sumqayıt nüsxəsi' vərəqlərini eyni anda oxuyub birləşdirilmiş xanaları avtomatik dolduracaq.")
                yuklenen_fayl = st.file_uploader("V9.2 Excel faylını (.xlsx) seçin:", type=["xlsx"])

                if yuklenen_fayl is not None:
                    if st.button("🚀 Bütün Vərəqləri (Region + Bakı + Sumqayıt) Avtomatik İnteqrasiya Et", type="primary"):
                        try:
                            excel_fayl = pd.ExcelFile(yuklenen_fayl)
                            butun_vereqler = []

                            sutun_lugeti = {
                                "Şəhər/rayon": "Klubun yerləşdiyi rayon",
                                "Rayon": "Klubun yerləşdiyi rayon",
                                "Zalın adı (detallı)": "Zalın adı (ümumi)",
                                "Zalın adı": "Zalın adı (ümumi)",
                                "Klubun lisenziya kodu": "Klubun Lisenziya kodu",
                                "Zalın ölçüləri kvm ilə": "Sahə (m²)",
                                "Sahə": "Sahə (m²)",
                                "Zalın Ünvanı": "Zalın ünvanı",
                                "Ünvan": "Zalın ünvanı",
                                "Əlaqə Nömrəsi": "Əlaqə nömrəsi",
                                "Müəllim yaşı": "Müəllimin yaşı",
                                "Müəllimin Şəxsiyyət vəsiqəsinin FİN kodu": "Şəxsiyyət vəsiqəsinin FİN kodu",
                                "QIZ": "Qız",
                                "OĞLAN": "Oğlan",
                                "Potensial": "Potensial idmançı sayı",
                                "Əlavə qeyd": "Əlavə not",
                                "ƏLAVƏ NOT": "Əlavə not"
                            }

                            for v_adi in excel_fayl.sheet_names:
                                v_df = pd.read_excel(yuklenen_fayl, sheet_name=v_adi)
                                # Sütun adlarındakı sətir keçidlərini və artıq boşluqları təmizləyirik
                                v_df.columns = [" ".join(str(c).split()) for c in v_df.columns]
                                v_df = v_df.rename(columns=sutun_lugeti)

                                # Bakı nüsxəsində Rayon sütunu sadəcə rayon adıdırsa, əvvəlinə "Bakı - " artırırıq
                                if "Bakı" in v_adi and "Klubun yerləşdiyi rayon" in v_df.columns:
                                    v_df["Klubun yerləşdiyi rayon"] = v_df["Klubun yerləşdiyi rayon"].ffill()
                                    v_df["Klubun yerləşdiyi rayon"] = v_df["Klubun yerləşdiyi rayon"].apply(
                                        lambda x: f"Bakı - {str(x).strip()}" if pd.notna(x) and str(
                                            x).strip() != "" and not str(x).strip().startswith("Bakı") else x
                                    )

                                # Birləşdirilmiş (Merged) xanaların aşağıya doğru doldurulması
                                doldurulacaq_sutunlar = [
                                    "Klubun yerləşdiyi rayon", "Zalın adı (ümumi)",
                                    "Klubun Judo Managerdə adı", "Klubun Judo Managerdə kodu",
                                    "Klubun Lisenziya kodu", "Sahə (m²)", "Zalın ünvanı", "Zalın fəaəliyyətə başlama tarixi"
                                ]
                                for col_name in doldurulacaq_sutunlar:
                                    if col_name in v_df.columns:
                                        v_df[col_name] = v_df[col_name].ffill()

                                # Yekun cəm sətirlərini və boş sətirləri təmizləyirik
                                if "Müəllimlərin adı" in v_df.columns:
                                    v_df = v_df[v_df["Müəllimlərin adı"].notna() & (
                                                v_df["Müəllimlərin adı"].astype(str).str.strip() != "")]

                                hazir_v = pd.DataFrame(columns=SUTUNLAR)
                                for sutun in SUTUNLAR:
                                    if sutun in v_df.columns:
                                        hazir_v[sutun] = v_df[sutun].fillna("")
                                    else:
                                        hazir_v[sutun] = ""

                                butun_vereqler.append(hazir_v)

                            yekun_df = pd.concat(butun_vereqler, ignore_index=True)

                            df = buluddan_oxu()
                            st.success(
                                f"🎉 Bütün vərəqlər uğurla oxundu! Cəmi {len(yekun_df)} məşqçi/zal qeydi tam dolu şəkildə sistemə inteqrasiya edildi.")
                            st.rerun()
                        except Exception as e:
                            st.error(f"İnteqrasiya zamanı xəta: {e}")

            # 2. SÜNİ İNTELLEKT (AI) RƏQƏMSAL KOORDİNATOR
            with st.expander("🤖 Süni İntellekt (AI) Rəqəmsal Koordinator (Mesaj Çevirici & Rəhbərlik Analizi)", expanded=True):
                api_key = st.secrets.get("GEMINI_API_KEY", "")
                if not api_key:
                    api_key = st.text_input("Google Gemini API Açarını daxil edin:", type="password")
                else:
                    st.success("🔑 AI açarı sistem yaddaşından avtomatik qoşuldu.")

                ai_col1, ai_col2 = st.columns(2)
                with ai_col1:
                    st.markdown("#### 📲 WhatsApp Mesajını Avtomatik Bazaya Sal")
                    wp_mesaj = st.text_area("Məşqçinin WhatsApp mesajını bura yapışdırın:", placeholder="Məs: Salam, mən Əli Vəliyev, yaş 58, FİN 1A2B3C4, tel 0501234567. Gəncə şəhəri OİK zalı, sahə 200 kv, 30 oğlan, 12 qız məşq edir.")
                    if st.button("✨ AI ilə Məlumatı Çıxar və Bazaya Əlavə Et"):
                        if not api_key or not wp_mesaj:
                            st.warning("Zəhmət olmasa həm API açarını, həm də mesaj mətnini daxil edin.")
                        else:
                            try:
                                client = genai.Client(api_key=api_key)
                                prompt = f"""
                                Aşağıdakı Azərbaycan dilindəki mətndən cüdo zalı məlumatlarını çıxar və yalnız JSON formatında qaytar (əlavə heç bir mətn yazma):
                                Mətn: {wp_mesaj}
                                JSON açarları:
                                "rayon" (siyahıdan ən uyğunu: {RAYONLAR}),
                                "zal_adi" (mətn),
                                "sahe" (rəqəm, məsələn 150),
                                "unvan" (mətn),
                                "elaqe" (mətn),
                                "muellim_adi" (mətn),
                                "muellim_sayi" (rəqəm, default 1),
                                "muellim_yasi" (mətn),
                                "fin_kod" (7 simvol böyük hərflə, yoxdursa "0000000"),
                                "qiz" (rəqəm, default 0),
                                "oglan" (rəqəm, default 0),
                                "elave_not" (mətn)
                                """
                                response = client.models.generate_content(model="gemini-3.8-flash", contents=prompt)
                                temiz_json = response.text.replace("```json", "").replace("```", "").strip()
                                data = json.loads(temiz_json)

                                c_id, pot, dol, net = hesabla_netice(data["sahe"], data["qiz"], data["oglan"])
                                yeni_ai_df = pd.DataFrame([[
                                    data["rayon"], data["zal_adi"], "", "", "", float(data["sahe"]), data["unvan"], data["elaqe"],
                                    data["muellim_adi"], int(data["muellim_sayi"]), str(data["muellim_yasi"]), str(data["fin_kod"]).upper(),
                                    int(data["qiz"]), int(data["oglan"]), c_id, pot, dol, net, data["elave_not"], "AI ilə əlavə edildi"
                                ]], columns=SUTUNLAR)

                                if os.path.exists(FAYL_ADI):
                                    movcud_baza = pd.read_excel(FAYL_ADI, sheet_name="Ümumi Baza")
                                    yenilenmis_baza = pd.concat([movcud_baza, yeni_ai_df], ignore_index=True)
                                else:
                                    yenilenmis_baza = yeni_ai_df

                                excele_pesekar_yaz(yenilenmis_baza)
                                st.success(f"✅ AI mesajı uğurla emal etdi və '{data['muellim_adi']}' bazaya əlavə olundu!")
                                st.rerun()
                            except Exception as e:
                                st.error(f"AI emalı zamanı xəta: {e}")

                with ai_col2:
                    st.markdown("#### 📊 Rəhbərlik Üçün AI Analitika və Təsnifat")
                    hesabat_btn = False
                    problem_btn = st.button("🔍 Dublikat və Problemləri Tap", use_container_width=True)

                    sual = st.text_input("Və ya bazaya özəl sual verin:",
                                         placeholder="Məs: Hansı rayonlarda qız idmançı sayı azdır?")
                    sual_btn = st.button("💬 Sualı Cavablandır")

                    if hesabat_btn or problem_btn or sual_btn:
                        with st.spinner("AI Python/Pandas kodu yazaraq bazadan dəqiq nəticəni hesablayır..."):
                            df_umumi = buluddan_oxu()
                            if df_umumi.empty:
                                st.warning("Bulud bazasında hələ məlumat yoxdur.")
                            else:
                                df_umumi = df_umumi[
                                    ~df_umumi["Klubun yerləşdiyi rayon"].str.lower().str.contains("cəmi|yekun|ümumi|total",
                                                                                                  na=False)]
                                df_umumi = df_umumi.drop_duplicates(
                                    subset=["Klubun yerləşdiyi rayon", "Zalın adı (ümumi)", "Müəllimlərin adı"],
                                    keep="last")

                                for col in ["Qız", "Oğlan", "Cəmi idmançı", "Potensial idmançı sayı", "Zalın sahəsi (m²)"]:
                                    if col in df_umumi.columns:
                                        df_umumi[col] = pd.to_numeric(df_umumi[col], errors="coerce").fillna(0)

                                if hesabat_btn:
                                    tapshiriq = "Bütün respublika, Bakı, Sumqayıt və Regionlar üzrə ümumi zal sayı, qız, oğlan, cəmi idmançı və potensial tutum göstəricilərini hesabla."
                                elif problem_btn:
                                    tapshiriq = "Qeyri-qənaətbəxş nəticəli və ya potensial tutumundan çox aşağı işləyən zalların sayını və rayonlarını tap."
                                else:
                                    tapshiriq = sual

                                api_key = st.secrets.get("GEMINI_API_KEY", "")
                                client = None
                                aktif_model = "gemini-3.8-flash"

                                for v_rejim in [False]:
                                    try:
                                        test_c = genai.Client(vertexai=v_rejim, api_key=api_key)
                                        client = test_c
                                        break
                                    except Exception:
                                        continue

                                if client:
                                    code_prompt = f"""
                                                                Sən Python və Pandas mütəxəssisisən. 'df' adlı DataFrame obyektin var.
                                                                QEYDLƏR:
                                                                - Bakı rayonları 'Klubun yerləşdiyi rayon' sütununda 'Bakı' sözü ilə başlayır (məs: 'Bakı - Yasamal').
                                                                - Sumqayıt 'Klubun yerləşdiyi rayon' == 'Sumqayıt' kimi yazılıb.
                                                                - Regionlar isə Bakı və Sumqayıt olmayan bütün digər sətirlərdir.
                                                                İstifadəçinin sualına cavab vermək üçün YALNIZ tək bir Python/Pandas ifadəsi qaytar.
                                                                Heç bir izahat, print(), və ya ``` işarəsi yazma.
                                                                Əgər sualda "cəmi", "sayını", "neçədir" kimi ümumi rəqəm soruşulursa, mütləq axırına .sum() və ya .count() əlavə et ki, siyahı deyil, tək bir yekun rəqəm çıxsın!
                                                                Sütunlar və tiplər:
                                                                {df_umumi.dtypes.to_string()}
    
                                                                İlk 3 sətir:
                                                                {df_umumi.head(3).to_string()}
    
                                                                Sual: {tapshiriq}
                                                                """
                                    modellar = ["gemini-3.5-flash-lite", "gemini-2.5-flash", "gemini-3.8-flash"]
                                    expr = ""
                                    son_xeta = ""

                                    for m_adi in modellar:
                                        try:
                                            code_resp = client.models.generate_content(model=m_adi, contents=code_prompt)
                                            expr = code_resp.text.strip().strip("`").strip()
                                            if expr.startswith("python"):
                                                expr = expr[6:].strip()
                                            aktif_model = m_adi
                                            break
                                        except Exception as e:
                                            son_xeta = str(e)
                                            continue

                                    if not expr:
                                        st.warning(
                                            f"⏳ Bütün AI modellərində müvəqqəti sıxlıq var. 5 saniyə sonra yenidən basın. ({son_xeta})")
                                    else:
                                        try:
                                            qadagan = ["import ", "exec(", "eval(", "open(", "os.", "sys.", "subprocess",
                                                       "to_csv", "to_excel", "drop(", "__"]
                                            if any(bad in expr.lower() for bad in qadagan):
                                                st.error("Təhlükəsizlik qaydasına görə sorğu bloklandı.")
                                            else:
                                                netice = eval(expr, {"__builtins__": {}}, {"df": df_umumi, "pd": pd})
                                                netice_str = netice.head(25).to_string() if isinstance(netice,
                                                                                                       (pd.DataFrame,
                                                                                                        pd.Series)) else str(
                                                    netice)

                                                answer_prompt = f"""
                                                                            İstifadəçinin sualı: {tapshiriq}
                                                                            Python ilə cədvəldən alınan 100% dəqiq nəticə:
                                                                            {netice_str}
    
                                                                            Bu dəqiq nəticəyə əsasən Azərbaycan dilində aydın, rəsmi və peşəkar cavab yaz. Rəqəmləri qətiyyən dəyişmə.
                                                                            """
                                                ans_text = ""
                                                for m_adi2 in [aktif_model, "gemini-3.5-flash-lite", "gemini-2.5-flash"]:
                                                    try:
                                                        ans_resp = client.models.generate_content(model=m_adi2,
                                                                                                  contents=answer_prompt)
                                                        ans_text = ans_resp.text
                                                        break
                                                    except Exception:
                                                        continue

                                                st.markdown(ans_text if ans_text else f"**Dəqiq nəticə:** {netice_str}")
                                                with st.expander("🔍 AI-nin işlətdiyi riyazi düsturu gör"):
                                                    st.code(expr, language="python")
                                        except Exception as e:
                                            st.error(f"Hesablama xətası: {e}")
                    if os.path.exists(FAYL_ADI):
                        with open(FAYL_ADI, "rb") as file:
                            st.download_button(
                                label="📥 Vahid Excel Bazasını Yüklə (Ümumi + Bakı + Sumqayıt + Region)",
                                data=file,
                                file_name="Cudo_Klublar_Bazasi.xlsx",
                                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                use_container_width=True
                            )

# --- 3-CÜ BÖLMƏ: TƏLİMAT VƏ DƏSTƏK ---
with tab3:
    st.markdown("### 📋 Məlumatların Daxil Edilməsi Qaydası")
    st.markdown("""
    * **1. Bir neçə zalı olan məşqçilər:** Formanın yuxarısında **"Ümumi zal / filial sayı"** xanasına 2 və ya 3 yazın, hər zal üçün ayrıca bölmə açılacaq.
    * **2. FİN Kod:** Şəxsiyyət vəsiqəsinin aşağı sağ küncündəki kodun **axırdan 1-ci simvolu çıxılmaqla əvvəlki 7 simvolu** (hərf və rəqəmlər) FİN koddur.
    * **3. Zalın sahəsi (m²):** Məşq sahəsini kvadrat metr ilə yazın, doluluq faizi avtomatik hesablanacaq.
    """)
# --- 4-CÜ BÖLMƏ: UNİVERSAL AI SÖHBƏT PƏNCƏRƏSİ ---
with tab4:
    st.markdown("### 💬 Azərbaycan Cüdo Federasiyası — Universal AI Köməkçi")
    st.info("Portaldan istifadə qaydaları, FİN kod, zal ölçüləri, cüdo qaydaları və ya ümumi suallarınızı aşağıdakı söhbət qutusuna yazın.")

    if "ai_mesajlar" not in st.session_state:
        st.session_state.ai_mesajlar = [
            {"rol": "assistant", "metn": "Salam! Mən Azərbaycan Cüdo Federasiyasının rəqəmsal AI köməkçisiyəm. Sizə necə kömək edə bilərəm?"}
        ]

    for m in st.session_state.ai_mesajlar:
        with st.chat_message(m["rol"]):
            st.markdown(m["metn"])

    istifadeci_suali = st.chat_input("Sualınızı bura yazın və Enter sıxın...")

    if istifadeci_suali:
        st.session_state.ai_mesajlar.append({"rol": "user", "metn": istifadeci_suali})
        with st.chat_message("user"):
            st.markdown(istifadeci_suali)

        with st.chat_message("assistant"):
            api_key_chat = st.secrets.get("GEMINI_API_KEY", "")
            baza_xulase_chat = ""
            if os.path.exists(FAYL_ADI):
                try:
                    df_c = pd.read_excel(FAYL_ADI, sheet_name="Ümumi Baza").fillna("")
                    baza_xulase_chat = f"Bazada hazırda {len(df_c)} zal qeydiyyatdadır."
                except Exception:
                    pass

            chat_prompt = f"""
            Sən Azərbaycan Cüdo Federasiyasının rəsmi universal AI köməkçisisən.
            Vəzifən: Məşqçilərə və istifadəçilərə Azərbaycan dilində səmimi, aydın və peşəkar cavab verməkdir.
            Portal haqqında məlumat:
            - Məşqçilər 'Müəllim Qeydiyyat Portalı' bölməsindən zal sayını seçib məlumatları daxil edirlər.
            - FİN kod şəxsiyyət vəsiqəsinin aşağı sağ küncündəki axırdan 1-ci simvol çıxılmaqla əvvəlki 7 simvoldur.
            - Bir neçə zalı olanlar zal sayını artırmaqla bütün filialları eyni anda yaza bilərlər.
            - Həmçinin cüdo qaydaları, məşq metodikası və ümumi suallara da universal cavab ver.
            {baza_xulase_chat}

            İstifadəçinin sualı: {istifadeci_suali}
            """

            cavab_metni = ""
            xeta_detali = ""
            if api_key_chat:
                for vertex_rejim in [True, False]:
                    if cavab_metni:
                        break
                    try:
                        c_chat = genai.Client(vertexai=vertex_rejim, api_key=api_key_chat)
                        for m_adi in ["gemini-3.8-flash", "gemini-3.5-flash-lite"]:
                            try:
                                r_chat = c_chat.models.generate_content(model=m_adi, contents=chat_prompt)
                                cavab_metni = r_chat.text
                                break
                            except Exception as e:
                                xeta_detali = str(e)
                                continue
                    except Exception as e:
                        xeta_detali = str(e)

            if not cavab_metni:
                cavab_metni = f"⚠️ AI bağlantısı alınmadı (Texniki səbəb: {xeta_detali}). Zəhmət olmasa yuxarıdakı 'Təlimat və Dəstək' bölməsinə baxın."

            st.markdown(cavab_metni)
            st.session_state.ai_mesajlar.append({"rol": "assistant", "metn": cavab_metni})