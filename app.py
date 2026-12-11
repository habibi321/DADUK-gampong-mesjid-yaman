import os
import io
import base64
import sqlite3
import hashlib
import tempfile
from datetime import date, datetime
import pandas as pd
import streamlit as st
import folium
from streamlit_folium import st_folium
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ==========================================
# KONFIGURASI HALAMAN & TEMA BARU (ROYAL NAVY & GOLD)
# ==========================================
st.set_page_config(
    page_title="Data Penduduk & Aset Gampong Mesjid Yaman",
    page_icon="🕌",
    layout="wide",
    initial_sidebar_state="auto",
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_EXCEL = os.path.join(BASE_DIR, "data_warga_mesjidyaman.xlsx")
HEADER_IMAGE_CANDIDATES = [
    os.path.join(BASE_DIR, "header_gampong.jpg"),
    os.path.join(BASE_DIR, "header_gampong.jpeg"),
    os.path.join(BASE_DIR, "header_gampong.png"),
    os.path.join(BASE_DIR, "IMG_20231101_114248.jpg"),
]


def get_header_image_data_uri() -> str:
    for path in HEADER_IMAGE_CANDIDATES:
        if os.path.exists(path):
            ext = os.path.splitext(path)[1].lower().replace(".", "")
            mime = "jpeg" if ext in ("jpg", "jpeg") else ext
            with open(path, "rb") as f:
                encoded = base64.b64encode(f.read()).decode("utf-8")
            return f"data:image/{mime};base64,{encoded}"
    return ""


def inject_custom_css():
    st.markdown("""
    <style>
        .block-container {
            padding-top: 1.3rem;
            padding-bottom: 2.5rem;
            max-width: 1340px;
        }
        /* Hero Banner Royal Navy & Gold */
        .hero-banner {
            background-size: cover;
            background-position: center 35%;
            padding: 2.15rem 1.85rem;
            border-radius: 16px;
            color: #ffffff;
            margin-bottom: 1.25rem;
            box-shadow: 0 10px 28px rgba(30, 58, 138, 0.24);
            border: 1px solid rgba(255, 255, 255, 0.2);
            border-bottom: 4px solid #f59e0b;
            position: relative;
            overflow: hidden;
        }
        .hero-badge {
            display: inline-block;
            background: rgba(245, 158, 11, 0.92);
            color: #0f172a;
            padding: 0.3rem 0.85rem;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 800;
            letter-spacing: 0.4px;
            margin-bottom: 0.65rem;
        }
        .hero-title {
            font-size: 1.7rem;
            font-weight: 800;
            margin: 0 0 0.35rem 0;
            line-height: 1.25;
            color: #ffffff;
            text-shadow: 0 2px 8px rgba(0, 0, 0, 0.55);
        }
        .hero-subtitle {
            font-size: 0.95rem;
            margin: 0;
            color: #e2e8f0;
            font-weight: 500;
            text-shadow: 0 1px 6px rgba(0, 0, 0, 0.55);
        }
        /* Kartu Statistik Navy & Amber */
        .stat-grid {
            display: grid;
            grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
            gap: 0.85rem;
            margin-bottom: 1.2rem;
        }
        .stat-card {
            background: linear-gradient(180deg, #ffffff 0%, #f8fafc 100%);
            border: 1px solid #dbeafe;
            border-left: 5px solid #1d4ed8;
            border-radius: 12px;
            padding: 0.95rem 1.15rem;
            box-shadow: 0 2px 10px rgba(30, 58, 138, 0.06);
        }
        .stat-label {
            font-size: 0.8rem;
            color: #475569;
            font-weight: 600;
            margin-bottom: 0.2rem;
        }
        .stat-value {
            font-size: 1.45rem;
            font-weight: 800;
            color: #1e3a8a;
            line-height: 1.2;
        }
        .stat-desc {
            font-size: 0.75rem;
            color: #64748b;
            margin-top: 0.2rem;
        }
        /* Legenda Peta */
        .legend-bar {
            display: flex;
            flex-wrap: wrap;
            gap: 0.6rem;
            background: #eff6ff;
            border: 1px solid #bfdbfe;
            padding: 0.65rem 1rem;
            border-radius: 12px;
            margin-bottom: 0.85rem;
            font-size: 0.84rem;
            color: #1e293b;
        }
        .legend-item {
            display: inline-flex;
            align-items: center;
            gap: 0.35rem;
            background: #ffffff;
            padding: 0.25rem 0.65rem;
            border-radius: 8px;
            border: 1px solid #dbeafe;
            font-weight: 500;
        }
        /* Tombol Utama Biru Navy */
        div.stButton > button[kind="primary"],
        div.stFormSubmitButton > button[kind="primary"],
        div.stDownloadButton > button[kind="primary"] {
            background-color: #1d4ed8;
            border-color: #1d4ed8;
            color: #ffffff;
            border-radius: 10px;
            font-weight: 600;
        }
        div.stButton > button[kind="primary"]:hover,
        div.stFormSubmitButton > button[kind="primary"]:hover,
        div.stDownloadButton > button[kind="primary"]:hover {
            background-color: #1e3a8a;
            border-color: #1e3a8a;
        }
        div.stButton > button {
            border-radius: 10px;
            font-weight: 600;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 6px;
            flex-wrap: wrap;
        }
        .stTabs [data-baseweb="tab"] {
            border-radius: 10px 10px 0 0;
            padding: 0.55rem 1rem;
            font-weight: 600;
        }
        @media (max-width: 768px) {
            .block-container {
                padding-top: 0.85rem;
                padding-left: 0.8rem;
                padding-right: 0.8rem;
            }
            .hero-banner {
                padding: 1.35rem 1.15rem;
                border-radius: 12px;
            }
            .hero-title {
                font-size: 1.25rem;
            }
            .hero-subtitle {
                font-size: 0.83rem;
            }
            .stat-grid {
                grid-template-columns: repeat(2, 1fr);
                gap: 0.65rem;
            }
            .stat-value {
                font-size: 1.2rem;
            }
        }
    </style>
    """, unsafe_allow_html=True)


inject_custom_css()


def render_hero(badge: str, title: str, subtitle: str):
    img_uri = get_header_image_data_uri()
    if img_uri:
        bg_style = (
            f"background-image: linear-gradient(120deg, rgba(15, 23, 42, 0.84) 0%, "
            f"rgba(30, 58, 138, 0.72) 55%, rgba(29, 78, 216, 0.62) 100%), url('{img_uri}');"
        )
    else:
        bg_style = "background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 55%, #1d4ed8 100%);"

    html_banner = (
        f'<div class="hero-banner" style="{bg_style}">'
        f'<div class="hero-badge">{badge}</div>'
        f'<h1 class="hero-title">{title}</h1>'
        f'<p class="hero-subtitle">{subtitle}</p>'
        f'</div>'
    )
    st.markdown(html_banner, unsafe_allow_html=True)


def render_stat_cards(items: list):
    cards = []
    for label, value, desc in items:
        cards.append(
            f'<div class="stat-card">'
            f'<div class="stat-label">{label}</div>'
            f'<div class="stat-value">{value}</div>'
            f'<div class="stat-desc">{desc}</div>'
            f'</div>'
        )
    html_grid = '<div class="stat-grid">' + "".join(cards) + '</div>'
    st.markdown(html_grid, unsafe_allow_html=True)


# ==========================================
# KONFIGURASI DATABASE SQLITE
# ==========================================
def resolve_db_path() -> str:
    local_db = os.path.join(BASE_DIR, "gampong_mesjid_yaman.db")
    try:
        test_conn = sqlite3.connect(local_db, timeout=10)
        test_conn.execute("CREATE TABLE IF NOT EXISTS _write_test (id INTEGER)")
        test_conn.execute("DROP TABLE _write_test")
        test_conn.commit()
        test_conn.close()
        return local_db
    except Exception:
        return os.path.join(tempfile.gettempdir(), "gampong_mesjid_yaman.db")


DB_PATH = resolve_db_path()
DEFAULT_LAT = 5.281141
DEFAULT_LON = 95.978497


def get_conn():
    conn = sqlite3.connect(DB_PATH, timeout=30, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout = 30000")
    return conn


def hash_pw(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def parse_nik_dob(nik: str):
    digits = "".join(ch for ch in str(nik) if ch.isdigit())
    if len(digits) >= 12:
        try:
            dd = int(digits[6:8])
            mm = int(digits[8:10])
            yy = int(digits[10:12])
            if dd > 40:
                dd -= 40
            current_yy = datetime.now().year % 100
            year = 2000 + yy if yy <= current_yy else 1900 + yy
            if 1 <= dd <= 31 and 1 <= mm <= 12:
                return date(year, mm, dd)
        except Exception:
            pass
    return None


def sanitize_coord(lat_val, lon_val):
    """Memastikan koordinat berada pada rentang derajat GPS yang valid (menghindari salah ketik koma/titik)."""
    try:
        lat = float(lat_val)
        lon = float(lon_val)
        if abs(lat) > 90 or abs(lon) > 180:
            return DEFAULT_LAT, DEFAULT_LON
        return lat, lon
    except Exception:
        return DEFAULT_LAT, DEFAULT_LON


def format_tgl_indo(tgl_str) -> str:
    if tgl_str is None or pd.isna(tgl_str) or str(tgl_str).strip() == "":
        return "-"
    try:
        dt = datetime.strptime(str(tgl_str)[:10], "%Y-%m-%d")
        return dt.strftime("%d-%m-%Y")
    except Exception:
        return str(tgl_str)


def get_tahun(tgl_str) -> str:
    if tgl_str is None or pd.isna(tgl_str) or str(tgl_str).strip() == "":
        return "-"
    s = str(tgl_str).strip()
    if len(s) >= 4 and s[:4].isdigit():
        return s[:4]
    try:
        dt = datetime.strptime(s[:10], "%d-%m-%Y")
        return str(dt.year)
    except Exception:
        return "-"


def ensure_column(cur, table_name: str, col_name: str, col_def: str):
    cur.execute(f"PRAGMA table_info({table_name})")
    existing_cols = [row[1] for row in cur.fetchall()]
    if col_name not in existing_cols:
        cur.execute(f"ALTER TABLE {table_name} ADD COLUMN {col_name} {col_def}")


def init_db():
    conn = get_conn()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            nama_lengkap TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('super_admin', 'admin', 'user')),
            nik TEXT,
            no_kk TEXT,
            is_active INTEGER DEFAULT 1
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS penduduk (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nik TEXT UNIQUE NOT NULL,
            no_kk TEXT NOT NULL,
            nama TEXT NOT NULL,
            tanggal_lahir TEXT,
            status_keluarga TEXT NOT NULL,
            alamat TEXT DEFAULT 'MESJID YAMAN',
            kecamatan TEXT DEFAULT 'Mutiara',
            kabupaten TEXT DEFAULT 'Pidie',
            provinsi TEXT DEFAULT 'Aceh',
            status_hidup TEXT DEFAULT 'Hidup' CHECK(status_hidup IN ('Hidup', 'Meninggal')),
            latitude REAL,
            longitude REAL
        )
    """)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS kematian (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            penduduk_id INTEGER,
            nik TEXT NOT NULL,
            nama TEXT NOT NULL,
            tanggal_lahir TEXT,
            tahun_lahir TEXT,
            no_kk TEXT,
            keluarga_almarhum TEXT,
            tanggal_meninggal TEXT NOT NULL,
            tahun_meninggal TEXT,
            penyebab TEXT,
            nama_tpu TEXT DEFAULT 'TPU Gampong Mesjid Yaman',
            blok_makam TEXT,
            keterangan_makam TEXT,
            latitude REAL,
            longitude REAL,
            created_by TEXT,
            FOREIGN KEY (penduduk_id) REFERENCES penduduk(id)
        )
    """)

    ensure_column(cur, "penduduk", "tanggal_lahir", "TEXT")
    ensure_column(cur, "kematian", "tanggal_lahir", "TEXT")
    ensure_column(cur, "kematian", "tahun_lahir", "TEXT")
    ensure_column(cur, "kematian", "keluarga_almarhum", "TEXT")
    ensure_column(cur, "kematian", "tahun_meninggal", "TEXT")

    cur.execute("""
        CREATE TABLE IF NOT EXISTS aset_desa (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nama_aset TEXT NOT NULL,
            kategori TEXT NOT NULL,
            deskripsi TEXT,
            latitude REAL NOT NULL,
            longitude REAL NOT NULL
        )
    """)

    cur.execute("SELECT COUNT(*) FROM users WHERE role IN ('super_admin', 'admin')")
    if cur.fetchone()[0] == 0:
        default_users = [
            ("superadmin", hash_pw("super123"), "Keuchik / Super Admin", "super_admin", None, None),
            ("admin", hash_pw("admin123"), "Operator Gampong", "admin", None, None),
        ]
        cur.executemany(
            "INSERT OR IGNORE INTO users (username, password_hash, nama_lengkap, role, nik, no_kk) VALUES (?, ?, ?, ?, ?, ?)",
            default_users,
        )

    cur.execute("SELECT COUNT(*) FROM aset_desa")
    if cur.fetchone()[0] == 0:
        default_aset = [
            ("Kantor Keuchik Gampong Mesjid Yaman", "Kantor Desa", "Pusat administrasi pemerintahan Gampong Mesjid Yaman", 5.281350, 95.978720),
            ("Meunasah Gampong Mesjid Yaman", "Meunasah / Ibadah", "Sarana ibadah dan musyawarah masyarakat gampong", 5.281520, 95.978310),
            ("Kantor PKK & Posyandu", "Kantor PKK", "Sekretariat PKK dan pelayanan kesehatan ibu & anak", 5.281010, 95.978850),
            ("Balai Pengajian & Taman Pendidikan Al-Qur'an", "Pendidikan / Sosial", "Fasilitas pendidikan keagamaan gampong", 5.280890, 95.978210),
        ]
        cur.executemany(
            "INSERT INTO aset_desa (nama_aset, kategori, deskripsi, latitude, longitude) VALUES (?, ?, ?, ?, ?)",
            default_aset,
        )

    conn.commit()
    conn.close()


def import_excel_to_db(file_source):
    df_raw = pd.read_excel(file_source, sheet_name=0, header=5)
    if len(df_raw) > 0 and str(df_raw.iloc[0]["NAMA"]).strip() == "2":
        df_clean = df_raw.iloc[1:].copy()
    else:
        df_clean = df_raw.copy()

    df_clean = df_clean[df_clean["NAMA"].notna() & df_clean["NIK"].notna()].copy()

    for col in ["NOMOR KK", "ALAMAT", "KECAMATAN", "KABUPATEN", "PROVINSI"]:
        if col in df_clean.columns:
            df_clean[col] = df_clean[col].ffill()

    status_map = {
        "CUCU": "Cucu",
        "Famili Lain": "Famili lain",
        "Family Lain": "Famili lain",
        "nan": "Anggota Keluarga",
    }
    df_clean["STATUS"] = df_clean["STATUS"].astype(str).str.strip().replace(status_map)
    df_clean["NIK"] = df_clean["NIK"].astype(str).str.replace(".0", "", regex=False).str.strip()
    df_clean["NOMOR KK"] = df_clean["NOMOR KK"].astype(str).str.replace(".0", "", regex=False).str.strip()

    conn = get_conn()
    cur = conn.cursor()

    existing_map = {
        row["nik"]: (row["latitude"], row["longitude"])
        for row in cur.execute("SELECT nik, latitude, longitude FROM penduduk").fetchall()
    }

    to_insert = []
    to_update = []

    for _, row in df_clean.iterrows():
        nik = row["NIK"]
        no_kk = row["NOMOR KK"]
        nama = str(row["NAMA"]).strip()
        status = row["STATUS"]
        dob_obj = parse_nik_dob(nik)
        tgl_lahir = dob_obj.strftime("%Y-%m-%d") if dob_obj else None
        alamat = str(row["ALAMAT"]).strip() if pd.notna(row["ALAMAT"]) else "MESJID YAMAN"
        kec = str(row["KECAMATAN"]).strip() if pd.notna(row["KECAMATAN"]) else "Mutiara"
        kab = str(row["KABUPATEN"]).strip() if pd.notna(row["KABUPATEN"]) else "Pidie"
        prov = str(row["PROVINSI"]).strip() if pd.notna(row["PROVINSI"]) else "Aceh"
        lat = float(row["latitude"]) if "latitude" in row and pd.notna(row["latitude"]) else None
        lon = float(row["longitude"]) if "longitude" in row and pd.notna(row["longitude"]) else None

        if nik in existing_map:
            old_lat, old_lon = existing_map[nik]
            new_lat = lat if lat is not None else old_lat
            new_lon = lon if lon is not None else old_lon
            to_update.append((no_kk, nama, tgl_lahir, status, alamat, kec, kab, prov, new_lat, new_lon, nik))
        else:
            to_insert.append((nik, no_kk, nama, tgl_lahir, status, alamat, kec, kab, prov, lat, lon))
            existing_map[nik] = (lat, lon)

    if to_insert:
        cur.executemany("""
            INSERT OR IGNORE INTO penduduk (
                nik, no_kk, nama, tanggal_lahir, status_keluarga,
                alamat, kecamatan, kabupaten, provinsi, status_hidup, latitude, longitude
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'Hidup', ?, ?)
        """, to_insert)

    if to_update:
        cur.executemany("""
            UPDATE penduduk
            SET no_kk=?, nama=?, tanggal_lahir=?, status_keluarga=?,
                alamat=?, kecamatan=?, kabupaten=?, provinsi=?, latitude=?, longitude=?
            WHERE nik=?
        """, to_update)

    conn.commit()
    conn.close()
    return len(to_insert), len(to_update)


def ensure_seeded():
    init_db()
    conn = get_conn()
    count = conn.execute("SELECT COUNT(*) FROM penduduk").fetchone()[0]
    conn.close()
    if count == 0 and os.path.exists(DEFAULT_EXCEL):
        import_excel_to_db(DEFAULT_EXCEL)


ensure_seeded()


# ==========================================
# FUNGSI EXPORT EXCEL TERFORMAT (.XLSX)
# ==========================================
def generate_excel_bytes(sheets_dict: dict, title_banner: str) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df_in in sheets_dict.items():
            safe_sheet = str(sheet_name)[:31]
            df = df_in.copy()
            df.to_excel(writer, sheet_name=safe_sheet, index=False, startrow=3)
            ws = writer.sheets[safe_sheet]

            num_cols = max(int(df.shape[1]), 1)
            end_col_letter = get_column_letter(num_cols)

            ws.merge_cells(f"A1:{end_col_letter}1")
            ws["A1"] = f"{title_banner} — {sheet_name.upper()}"
            ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1E3A8A")
            ws["A1"].alignment = Alignment(horizontal="left", vertical="center")

            ws.merge_cells(f"A2:{end_col_letter}2")
            ws["A2"] = f"Gampong Mesjid Yaman, Kec. Mutiara, Kab. Pidie | Dicetak pada: {datetime.now().strftime('%d-%m-%Y %H:%M WIB')}"
            ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="4A5568")

            header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            zebra_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
            thin_side = Side(style="thin", color="CBD5E0")
            cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

            ws.row_dimensions[1].height = 24
            ws.row_dimensions[4].height = 22

            for col_idx in range(1, num_cols + 1):
                cell = ws.cell(row=4, column=col_idx)
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = cell_border

            total_rows = int(df.shape[0])
            for row_idx in range(5, 5 + total_rows):
                ws.row_dimensions[row_idx].height = 20
                for col_idx in range(1, num_cols + 1):
                    c = ws.cell(row=row_idx, column=col_idx)
                    c.font = Font(name="Calibri", size=10)
                    c.border = cell_border
                    c.alignment = Alignment(vertical="center", wrap_text=True)
                    if (row_idx - 5) % 2 == 1:
                        c.fill = zebra_fill

            for col_idx in range(1, num_cols + 1):
                col_letter = get_column_letter(col_idx)
                col_series = df.iloc[:, col_idx - 1]
                header_text = str(df.columns[col_idx - 1])
                longest = len(header_text)
                for item in col_series.tolist():
                    item_str = "" if item is None or (isinstance(item, float) and pd.isna(item)) else str(item)
                    if len(item_str) > longest:
                        longest = min(len(item_str), 48)
                ws.column_dimensions[col_letter].width = longest + 5

            ws.freeze_panes = "A5"

    return output.getvalue()


def get_family_summary(conn, no_kk: str, exclude_nik: str = None) -> str:
    if not no_kk:
        return "-"
    rows = conn.execute("""
        SELECT nama, status_keluarga, nik
        FROM penduduk
        WHERE no_kk = ?
        ORDER BY CASE status_keluarga
            WHEN 'Kepala Keluarga' THEN 1
            WHEN 'Istri' THEN 2
            WHEN 'Anak' THEN 3
            WHEN 'Cucu' THEN 4
            ELSE 5 END, nama
    """, (no_kk,)).fetchall()
    anggota = []
    for r in rows:
        if exclude_nik and r["nik"] == exclude_nik:
            continue
        anggota.append(f"{r['nama']} ({r['status_keluarga']})")
    return "; ".join(anggota) if anggota else "-"


# ==========================================
# KOMPONEN PETA PEMILIH KOORDINAT (KLIK PETA)
# ==========================================
def render_coordinate_picker_map(init_lat: float, init_lon: float, key_prefix: str):
    """Menampilkan peta interaktif untuk mengambil koordinat Latitude & Longitude dengan satu klik."""
    safe_lat, safe_lon = sanitize_coord(init_lat, init_lon)
    state_lat_key = f"{key_prefix}_picked_lat"
    state_lon_key = f"{key_prefix}_picked_lon"

    if state_lat_key not in st.session_state:
        st.session_state[state_lat_key] = safe_lat
    if state_lon_key not in st.session_state:
        st.session_state[state_lon_key] = safe_lon

    cur_lat = st.session_state[state_lat_key]
    cur_lon = st.session_state[state_lon_key]

    st.info("🗺️ **Ambil Titik Koordinat dari Peta:** Klik langsung pada titik lokasi rumah di peta di bawah ini untuk mengisi Latitude & Longitude secara otomatis.")
    m_pick = folium.Map(location=[cur_lat, cur_lon], zoom_start=17, tiles="OpenStreetMap")
    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery",
        name="Citra Satelit",
        overlay=False,
        control=True,
    ).add_to(m_pick)

    folium.Marker(
        location=[cur_lat, cur_lon],
        tooltip=f"Titik Terpilih ({cur_lat:.6f}, {cur_lon:.6f})",
        icon=folium.Icon(color="red", icon="crosshairs", prefix="fa"),
    ).add_to(m_pick)
    folium.LayerControl().add_to(m_pick)

    map_res = st_folium(m_pick, width=None, height=340, key=f"{key_prefix}_map")
    if map_res and map_res.get("last_clicked"):
        clicked_lat = round(float(map_res["last_clicked"]["lat"]), 6)
        clicked_lon = round(float(map_res["last_clicked"]["lng"]), 6)
        if clicked_lat != cur_lat or clicked_lon != cur_lon:
            st.session_state[state_lat_key] = clicked_lat
            st.session_state[state_lon_key] = clicked_lon
            st.rerun()

    st.success(f"📍 Koordinat Aktif: **Latitude = `{st.session_state[state_lat_key]:.6f}`** | **Longitude = `{st.session_state[state_lon_key]:.6f}`**")
    return st.session_state[state_lat_key], st.session_state[state_lon_key]


# ==========================================
# STATE SESI PENGGUNA (DEFAULT: USER PUBLIK TANPA LOGIN)
# ==========================================
if "auth_user" not in st.session_state:
    st.session_state.auth_user = None
if "show_admin_login" not in st.session_state:
    st.session_state.show_admin_login = False


def render_admin_login_form():
    render_hero(
        "🔐 PORTAL PERANGKAT GAMPONG",
        "Login Admin & Super Admin",
        "Halaman khusus Keuchik dan Operator Gampong Mesjid Yaman untuk pengelolaan data kependudukan, kematian, dan aset.",
    )

    col1, col2 = st.columns([1.1, 1])
    with col1:
        with st.form("admin_login_form"):
            username = st.text_input("Username")
            password = st.text_input("Password", type="password")
            c_btn1, c_btn2 = st.columns(2)
            submitted = c_btn1.form_submit_button("Masuk ke Sistem", use_container_width=True, type="primary")
            cancel = c_btn2.form_submit_button("Kembali ke Halaman Utama", use_container_width=True)

            if cancel:
                st.session_state.show_admin_login = False
                st.rerun()

            if submitted:
                conn = get_conn()
                user = conn.execute(
                    "SELECT * FROM users WHERE username = ? AND password_hash = ? AND is_active = 1 AND role IN ('super_admin', 'admin')",
                    (username.strip(), hash_pw(password)),
                ).fetchone()
                conn.close()
                if user:
                    st.session_state.auth_user = dict(user)
                    st.session_state.show_admin_login = False
                    st.rerun()
                else:
                    st.error("Username atau password Admin / Super Admin salah.")

    with col2:
        st.info(
            "**Kredensial Default Perangkat Gampong:**\n"
            "- **Super Admin (Keuchik):** `superadmin` / `super123`\n"
            "- **Admin (Operator):** `admin` / `admin123`\n\n"
            "*Masyarakat umum (User) dapat langsung mengakses data penduduk & aset desa tanpa perlu akun ataupun login.*"
        )


# ==========================================
# FUNGSI PEMBUATAN PETA INTERAKTIF (KK, PENDUDUK, ASET, MAKAM)
# ==========================================
def build_map(role: str, selected_no_kk: str = None, show_kk=True, show_penduduk=True, show_aset=True, show_makam=True):
    conn = get_conn()
    center_lat, center_lon, zoom_lvl = DEFAULT_LAT, DEFAULT_LON, 16

    if role == "user" and selected_no_kk:
        own = conn.execute(
            "SELECT latitude, longitude FROM penduduk WHERE no_kk = ? AND status_hidup = 'Hidup' AND latitude IS NOT NULL AND longitude IS NOT NULL LIMIT 1",
            (selected_no_kk,),
        ).fetchone()
        if own:
            s_lat, s_lon = sanitize_coord(own["latitude"], own["longitude"])
            center_lat, center_lon, zoom_lvl = s_lat, s_lon, 18

    m = folium.Map(location=[center_lat, center_lon], zoom_start=zoom_lvl, tiles="OpenStreetMap")

    folium.TileLayer(
        tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}",
        attr="Esri World Imagery",
        name="Citra Satelit",
        overlay=False,
        control=True,
    ).add_to(m)

    # 1. Layer Rumah Kepala Keluarga
    if show_kk:
        fg_kk = folium.FeatureGroup(name="🏠 Rumah Kepala Keluarga", show=True)
        kk_rows = conn.execute("""
            SELECT p.*,
                   (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') as jml_jiwa
            FROM penduduk p
            WHERE p.status_keluarga = 'Kepala Keluarga'
              AND p.status_hidup = 'Hidup'
              AND p.latitude IS NOT NULL
              AND p.longitude IS NOT NULL
        """).fetchall()

        for r in kk_rows:
            lat_v, lon_v = sanitize_coord(r["latitude"], r["longitude"])
            is_own_house = (role == "user" and selected_no_kk and r["no_kk"] == selected_no_kk)
            color = "orange" if is_own_house else "blue"
            icon_name = "star" if is_own_house else "home"
            label_prefix = "⭐ RUMAH ANDA: " if is_own_house else "🏠 Rumah KK: "

            if role == "user":
                popup_html = (
                    f'<div style="width:235px;font-family:sans-serif;">'
                    f'<b>{label_prefix}{r["nama"]}</b><br>'
                    f'Alamat: {r["alamat"]}<br>'
                    f'Jumlah Anggota: <b>{r["jml_jiwa"]} Jiwa</b><br>'
                    f'Koordinat: {lat_v:.6f}, {lon_v:.6f}</div>'
                )
            else:
                popup_html = (
                    f'<div style="width:255px;font-family:sans-serif;">'
                    f'<b>{label_prefix}{r["nama"]}</b><br>'
                    f'No. KK: {r["no_kk"]}<br>'
                    f'NIK KK: {r["nik"]}<br>'
                    f'Alamat: {r["alamat"]}<br>'
                    f'Jumlah Jiwa Hidup: <b>{r["jml_jiwa"]} Jiwa</b><br>'
                    f'Koordinat: {lat_v:.6f}, {lon_v:.6f}</div>'
                )

            folium.Marker(
                location=[lat_v, lon_v],
                popup=folium.Popup(popup_html, max_width=270),
                tooltip=f"{label_prefix}{r['nama']} ({r['jml_jiwa']} Jiwa)",
                icon=folium.Icon(color=color, icon=icon_name, prefix="fa"),
            ).add_to(fg_kk)
        fg_kk.add_to(m)

    # 2. Layer Marker Lokasi Penduduk (Anggota Keluarga / Individu Terpetakan)
    if show_penduduk:
        fg_penduduk = folium.FeatureGroup(name="👤 Lokasi Penduduk (Individu)", show=True)
        p_rows = conn.execute("""
            SELECT p.*,
                   (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') as jml_jiwa
            FROM penduduk p
            WHERE p.status_keluarga != 'Kepala Keluarga'
              AND p.status_hidup = 'Hidup'
              AND p.latitude IS NOT NULL
              AND p.longitude IS NOT NULL
        """).fetchall()

        for pr in p_rows:
            lat_v, lon_v = sanitize_coord(pr["latitude"], pr["longitude"])
            if role == "user":
                popup_html = (
                    f'<div style="width:230px;font-family:sans-serif;">'
                    f'<b>👤 Penduduk: {pr["nama"]}</b><br>'
                    f'Status: {pr["status_keluarga"]}<br>'
                    f'Alamat: {pr["alamat"]}<br>'
                    f'Anggota 1 KK: {pr["jml_jiwa"]} Jiwa<br>'
                    f'Koordinat: {lat_v:.6f}, {lon_v:.6f}</div>'
                )
            else:
                popup_html = (
                    f'<div style="width:250px;font-family:sans-serif;">'
                    f'<b>👤 Penduduk: {pr["nama"]}</b><br>'
                    f'NIK: {pr["nik"]}<br>'
                    f'No. KK: {pr["no_kk"]}<br>'
                    f'Status: {pr["status_keluarga"]}<br>'
                    f'Alamat: {pr["alamat"]}<br>'
                    f'Anggota 1 KK: {pr["jml_jiwa"]} Jiwa<br>'
                    f'Koordinat: {lat_v:.6f}, {lon_v:.6f}</div>'
                )

            folium.Marker(
                location=[lat_v, lon_v],
                popup=folium.Popup(popup_html, max_width=270),
                tooltip=f"👤 {pr['nama']} ({pr['status_keluarga']})",
                icon=folium.Icon(color="purple", icon="user", prefix="fa"),
            ).add_to(fg_penduduk)
        fg_penduduk.add_to(m)

    # 3. Layer Aset Desa
    if show_aset:
        fg_aset = folium.FeatureGroup(name="🏛️ Aset & Fasilitas Desa", show=True)
        aset_rows = conn.execute("SELECT * FROM aset_desa").fetchall()
        for a in aset_rows:
            lat_v, lon_v = sanitize_coord(a["latitude"], a["longitude"])
            popup_html = (
                f'<div style="width:235px;font-family:sans-serif;">'
                f'<b>🏛️ {a["nama_aset"]}</b><br>'
                f'Kategori: <i>{a["kategori"]}</i><br>'
                f'Keterangan: {a["deskripsi"] or "-"}<br>'
                f'Koordinat: {lat_v:.6f}, {lon_v:.6f}</div>'
            )
            folium.Marker(
                location=[lat_v, lon_v],
                popup=folium.Popup(popup_html, max_width=260),
                tooltip=f"🏛️ {a['nama_aset']} ({a['kategori']})",
                icon=folium.Icon(color="green", icon="building", prefix="fa"),
            ).add_to(fg_aset)
        fg_aset.add_to(m)

    # 4. Layer Lokasi Kuburan / Makam (KHUSUS Super Admin & Admin)
    if role in ("super_admin", "admin") and show_makam:
        fg_makam = folium.FeatureGroup(name="🪦 Lokasi Kuburan Warga Meninggal", show=True)
        makam_rows = conn.execute("""
            SELECT * FROM kematian WHERE latitude IS NOT NULL AND longitude IS NOT NULL
        """).fetchall()
        for mk in makam_rows:
            lat_v, lon_v = sanitize_coord(mk["latitude"], mk["longitude"])
            tgl_lhr = format_tgl_indo(mk["tanggal_lahir"])
            thn_lhr = mk["tahun_lahir"] or get_tahun(mk["tanggal_lahir"])
            tgl_mng = format_tgl_indo(mk["tanggal_meninggal"])
            thn_mng = mk["tahun_meninggal"] or get_tahun(mk["tanggal_meninggal"])
            popup_html = (
                f'<div style="width:265px;font-family:sans-serif;">'
                f'<b>🪦 Alm/Almh. {mk["nama"]}</b><br>'
                f'NIK: {mk["nik"]}<br>'
                f'Lahir: {tgl_lhr} (Tahun {thn_lhr})<br>'
                f'Meninggal: {tgl_mng} (Tahun {thn_mng})<br>'
                f'Keluarga: {mk["keluarga_almarhum"] or "-"}<br>'
                f'Lokasi TPU: {mk["nama_tpu"]}<br>'
                f'Blok/Patokan: {mk["blok_makam"] or "-"} ({mk["keterangan_makam"] or "-"})<br>'
                f'Koordinat: {lat_v:.6f}, {lon_v:.6f}</div>'
            )
            folium.Marker(
                location=[lat_v, lon_v],
                popup=folium.Popup(popup_html, max_width=285),
                tooltip=f"🪦 Makam: {mk['nama']} ({tgl_mng})",
                icon=folium.Icon(color="darkred", icon="map-pin", prefix="fa"),
            ).add_to(fg_makam)
        fg_makam.add_to(m)

    folium.LayerControl().add_to(m)
    conn.close()
    return m


# ==========================================
# HALAMAN UTAMA WARGA (PUBLIK TANPA LOGIN)
# ==========================================
def page_publik_warga():
    conn = get_conn()
    total_penduduk = conn.execute("SELECT COUNT(*) FROM penduduk WHERE status_hidup='Hidup'").fetchone()[0]
    total_kk = conn.execute("SELECT COUNT(*) FROM penduduk WHERE status_keluarga='Kepala Keluarga' AND status_hidup='Hidup'").fetchone()[0]
    kk_terpetakan = conn.execute("SELECT COUNT(*) FROM penduduk WHERE status_keluarga='Kepala Keluarga' AND status_hidup='Hidup' AND latitude IS NOT NULL").fetchone()[0]
    total_aset = conn.execute("SELECT COUNT(*) FROM aset_desa").fetchone()[0]

    kk_list = conn.execute("""
        SELECT p.no_kk, p.nama, p.alamat, p.latitude, p.longitude,
               (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') AS jml_jiwa
        FROM penduduk p
        WHERE p.status_keluarga='Kepala Keluarga' AND p.status_hidup='Hidup'
        ORDER BY p.nama
    """).fetchall()
    conn.close()

    render_hero(
        "🌐 LAYANAN INFORMASI PUBLIK (TANPA LOGIN)",
        "🕌 Data Penduduk & Aset Gampong Mesjid Yaman",
        "Kecamatan Mutiara, Kabupaten Pidie, Provinsi Aceh — Akses terbuka untuk masyarakat gampong.",
    )

    render_stat_cards([
        ("Total Penduduk", f"{total_penduduk} Jiwa", "Warga gampong aktif"),
        ("Total Kepala Keluarga", f"{total_kk} KK", "Data KK terdaftar"),
        ("Rumah Terpetakan GPS", f"{kk_terpetakan} Titik", "Lokasi rumah kepala keluarga"),
        ("Fasilitas & Aset Desa", f"{total_aset} Lokasi", "Kantor Keuchik, Meunasah, PKK, dll."),
    ])

    pilihan_rumah = {"-- Tampilkan Semua Rumah Warga, Penduduk & Aset Desa --": None}
    for r in kk_list:
        status_titik = "📍 Ada Titik" if r["latitude"] is not None else "⏳ Belum Dipetakan"
        pilihan_rumah[f"{r['nama']} ({r['jml_jiwa']} Jiwa) — {r['alamat']} ({status_titik})"] = dict(r)

    col_sel, col_chk1, col_chk2, col_chk3 = st.columns([2.1, 0.9, 1, 0.9])
    selected_label = col_sel.selectbox(
        "🔍 Cari & Tandai Rumah Anda (Pilih Nama Kepala Keluarga):",
        list(pilihan_rumah.keys()),
    )
    selected_kk = pilihan_rumah.get(selected_label)
    selected_no_kk = selected_kk["no_kk"] if selected_kk else None

    show_kk = col_chk1.checkbox("🏠 Rumah KK", value=True)
    show_penduduk = col_chk2.checkbox("👤 Lokasi Penduduk", value=True)
    show_aset = col_chk3.checkbox("🏛️ Aset Desa", value=True)

    legend_html = (
        '<div class="legend-bar">'
        '<span class="legend-item">⭐ <b>Oranye:</b> Rumah Anda (Terpilih)</span>'
        '<span class="legend-item">🏠 <b>Biru:</b> Rumah Kepala Keluarga</span>'
        '<span class="legend-item">👤 <b>Ungu:</b> Lokasi Penduduk Terpetakan</span>'
        '<span class="legend-item">🏛️ <b>Hijau:</b> Aset & Fasilitas Desa</span>'
        '</div>'
    )
    st.markdown(legend_html, unsafe_allow_html=True)

    if selected_kk and selected_kk["latitude"] is None:
        st.warning(f"Titik koordinat GPS rumah **{selected_kk['nama']}** belum diinput oleh Admin Gampong.")

    m = build_map(
        role="user",
        selected_no_kk=selected_no_kk,
        show_kk=show_kk,
        show_penduduk=show_penduduk,
        show_aset=show_aset,
        show_makam=False,
    )
    st_folium(m, width=None, height=540, returned_objects=[])

    conn = get_conn()
    if selected_kk:
        st.markdown(f"### 🏠 Informasi Keluarga & Titik Rumah: **{selected_kk['nama']}** ({selected_kk['jml_jiwa']} Jiwa)")
        my_fam = pd.read_sql_query(
            """
            SELECT nama AS 'Nama Anggota Keluarga',
                   status_keluarga AS 'Status Hubungan',
                   alamat AS 'Alamat',
                   latitude AS 'Latitude',
                   longitude AS 'Longitude'
            FROM penduduk
            WHERE no_kk = ? AND status_hidup = 'Hidup'
            ORDER BY CASE status_keluarga
                WHEN 'Kepala Keluarga' THEN 1
                WHEN 'Istri' THEN 2
                WHEN 'Anak' THEN 3
                ELSE 4 END
            """,
            conn,
            params=(selected_no_kk,),
        )
        st.dataframe(my_fam, use_container_width=True, hide_index=True)

    st.markdown("### 👨‍👩‍👧‍👦 Rekapitulasi Data Keluarga & Jumlah Jiwa Gampong")
    cari_publik = st.text_input("Cari Nama Kepala Keluarga / Anggota / Alamat:")
    q_pub = """
        SELECT p.nama AS 'Nama Kepala Keluarga',
               p.alamat AS 'Alamat / Dusun',
               (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') AS 'Jumlah Jiwa',
               p.latitude AS 'Latitude',
               p.longitude AS 'Longitude',
               CASE WHEN p.latitude IS NOT NULL THEN 'Sudah Terpetakan' ELSE 'Belum Dipetakan' END AS 'Status Peta'
        FROM penduduk p
        WHERE p.status_keluarga = 'Kepala Keluarga' AND p.status_hidup = 'Hidup'
    """
    p_params = []
    if cari_publik:
        q_pub += " AND (p.nama LIKE ? OR p.alamat LIKE ? OR p.no_kk IN (SELECT no_kk FROM penduduk WHERE nama LIKE ?))"
        p_params.extend([f"%{cari_publik}%", f"%{cari_publik}%", f"%{cari_publik}%"])
    q_pub += " ORDER BY p.nama"
    df_kk_pub = pd.read_sql_query(q_pub, conn, params=p_params)
    st.dataframe(df_kk_pub, use_container_width=True, hide_index=True)

    st.markdown("### 🏛️ Daftar Lokasi Aset & Fasilitas Gampong")
    df_aset = pd.read_sql_query(
        """
        SELECT nama_aset AS 'Nama Aset / Fasilitas',
               kategori AS 'Kategori',
               deskripsi AS 'Keterangan',
               latitude AS 'Latitude',
               longitude AS 'Longitude'
        FROM aset_desa
        """,
        conn,
    )
    st.dataframe(df_aset, use_container_width=True, hide_index=True)
    conn.close()


# ==========================================
# HALAMAN DASHBOARD & PETA (ADMIN & SUPER ADMIN)
# ==========================================
def page_peta_admin(user):
    role = user["role"]
    conn = get_conn()

    total_penduduk = conn.execute("SELECT COUNT(*) FROM penduduk WHERE status_hidup='Hidup'").fetchone()[0]
    total_kk = conn.execute("SELECT COUNT(*) FROM penduduk WHERE status_keluarga='Kepala Keluarga' AND status_hidup='Hidup'").fetchone()[0]
    kk_terpetakan = conn.execute("SELECT COUNT(*) FROM penduduk WHERE status_keluarga='Kepala Keluarga' AND status_hidup='Hidup' AND latitude IS NOT NULL").fetchone()[0]
    total_aset = conn.execute("SELECT COUNT(*) FROM aset_desa").fetchone()[0]
    total_meninggal = conn.execute("SELECT COUNT(*) FROM kematian").fetchone()[0]
    conn.close()

    role_title = "Super Admin (Keuchik)" if role == "super_admin" else "Admin Gampong"
    render_hero(
        f"🛡️ PANEL KENDALI {role_title.upper()}",
        "🕌 Data Penduduk & Aset Gampong Mesjid Yaman",
        "Pantau sebaran rumah kepala keluarga, titik lokasi penduduk, aset gampong, serta lokasi pemakaman warga.",
    )

    render_stat_cards([
        ("Penduduk Hidup", f"{total_penduduk} Jiwa", "Total warga aktif"),
        ("Kepala Keluarga", f"{total_kk} KK", "Total kepala keluarga"),
        ("Rumah Terpetakan", f"{kk_terpetakan} Titik", "Memiliki koordinat GPS"),
        ("Data Kematian", f"{total_meninggal} Jiwa", "Tercatat & terpetakan"),
        ("Aset & Fasilitas", f"{total_aset} Lokasi", "Fasilitas umum gampong"),
    ])

    col_f1, col_f2, col_f3, col_f4 = st.columns(4)
    show_kk = col_f1.checkbox("🏠 Rumah KK (Biru)", value=True)
    show_penduduk = col_f2.checkbox("👤 Lokasi Penduduk (Ungu)", value=True)
    show_aset = col_f3.checkbox("🏛️ Aset Desa (Hijau)", value=True)
    show_makam = col_f4.checkbox("🪦 Kuburan (Merah Tua)", value=True)

    st.info("💡 **Tips:** Klik titik mana saja pada peta di bawah ini untuk melihat koordinat Latitude & Longitude secara otomatis.")
    m = build_map(role=role, show_kk=show_kk, show_penduduk=show_penduduk, show_aset=show_aset, show_makam=show_makam)
    map_data = st_folium(m, width=None, height=540)

    if map_data and map_data.get("last_clicked"):
        clat = map_data["last_clicked"]["lat"]
        clon = map_data["last_clicked"]["lng"]
        st.success(f"📍 Koordinat Titik Terklik: **Latitude = `{clat:.6f}`** | **Longitude = `{clon:.6f}`**")


# ==========================================
# HALAMAN MANAJEMEN DATA PENDUDUK (TAMBAH, EDIT, HAPUS, PETA KOORDINAT, EXCEL)
# ==========================================
def page_data_penduduk(user):
    render_hero(
        "👨‍👩‍👧‍👦 ADMINISTRASI KEPENDUDUKAN",
        "Manajemen Data Penduduk & Titik Rumah KK",
        "Kelola tambah, ubah (edit), hapus data penduduk, ambil titik koordinat langsung dari peta, serta cetak laporan Excel.",
    )

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "📋 Daftar Penduduk",
        "➕ Tambah Penduduk",
        "✏️ Edit & Hapus Penduduk",
        "📍 Set Koordinat Rumah KK",
        "📥 Import / Cetak Excel",
    ])

    conn = get_conn()

    # TAB 1: DAFTAR PENDUDUK (DENGAN KOLOM JUMLAH JIWA)
    with tab1:
        col_s1, col_s2, col_s3 = st.columns([2, 1, 1])
        search = col_s1.text_input("🔍 Cari Nama / NIK / Nomor KK:")
        filter_status = col_s2.selectbox("Status Keluarga:", ["Semua", "Kepala Keluarga", "Istri", "Anak", "Cucu", "Famili lain"])
        filter_hidup = col_s3.selectbox("Status Hidup:", ["Semua", "Hidup", "Meninggal"])

        query = """
            SELECT p.id AS ID,
                   p.no_kk AS 'Nomor KK',
                   p.nik AS 'NIK',
                   p.nama AS 'Nama Lengkap',
                   p.tanggal_lahir AS 'Tanggal Lahir',
                   p.status_keluarga AS 'Status Keluarga',
                   (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') AS 'Jumlah Jiwa (1 KK)',
                   p.alamat AS 'Alamat',
                   p.status_hidup AS 'Status Hidup',
                   p.latitude AS 'Latitude',
                   p.longitude AS 'Longitude'
            FROM penduduk p
            WHERE 1=1
        """
        params = []
        if search:
            query += " AND (p.nama LIKE ? OR p.nik LIKE ? OR p.no_kk LIKE ?)"
            params.extend([f"%{search}%", f"%{search}%", f"%{search}%"])
        if filter_status != "Semua":
            query += " AND p.status_keluarga = ?"
            params.append(filter_status)
        if filter_hidup != "Semua":
            query += " AND p.status_hidup = ?"
            params.append(filter_hidup)
        query += " ORDER BY p.no_kk, CASE p.status_keluarga WHEN 'Kepala Keluarga' THEN 1 WHEN 'Istri' THEN 2 WHEN 'Anak' THEN 3 ELSE 4 END"

        df_p = pd.read_sql_query(query, conn, params=params)
        if not df_p.empty:
            df_p["Tanggal Lahir"] = df_p["Tanggal Lahir"].apply(format_tgl_indo)
        st.caption(f"Menampilkan **{len(df_p)}** data penduduk beserta jumlah jiwa per Nomor KK.")
        st.dataframe(df_p, use_container_width=True, hide_index=True)

    # TAB 2: TAMBAH PENDUDUK BARU (DENGAN PETA KLIK KOORDINAT)
    with tab2:
        st.markdown("#### ➕ Tambah Anggota / Kepala Keluarga Baru")
        picked_add_lat, picked_add_lon = render_coordinate_picker_map(DEFAULT_LAT, DEFAULT_LON, key_prefix="add_penduduk")

        with st.form("form_tambah_penduduk"):
            c1, c2 = st.columns(2)
            nik_baru = c1.text_input("NIK (16 Digit)*")
            kk_baru = c2.text_input("Nomor KK (16 Digit)*")
            nama_baru = c1.text_input("Nama Lengkap*")
            tgl_lahir_baru = c2.date_input("Tanggal Lahir", value=date(1990, 1, 1), min_value=date(1900, 1, 1), max_value=date.today())
            status_baru = c1.selectbox("Status dalam Keluarga", ["Kepala Keluarga", "Istri", "Anak", "Cucu", "Famili lain"])
            alamat_baru = c2.text_input("Alamat / Dusun", value="MESJID YAMAN")
            kec_baru = c1.text_input("Kecamatan", value="Mutiara")
            kab_baru = c2.text_input("Kabupaten", value="Pidie")
            lat_baru = c1.number_input("Latitude Lokasi (Terisi otomatis dari klik peta)", value=float(picked_add_lat), format="%.6f")
            lon_baru = c2.number_input("Longitude Lokasi (Terisi otomatis dari klik peta)", value=float(picked_add_lon), format="%.6f")
            apply_kk_add = st.checkbox("Terapkan koordinat ini ke seluruh anggota dalam 1 Nomor KK yang sama", value=True)

            submit_p = st.form_submit_button("💾 Simpan Data Penduduk Baru", type="primary")
            if submit_p:
                if not nik_baru or not kk_baru or not nama_baru:
                    st.error("NIK, Nomor KK, dan Nama Lengkap wajib diisi.")
                else:
                    clean_lat, clean_lon = sanitize_coord(lat_baru, lon_baru)
                    try:
                        conn.execute("""
                            INSERT INTO penduduk (
                                nik, no_kk, nama, tanggal_lahir, status_keluarga,
                                alamat, kecamatan, kabupaten, provinsi, status_hidup, latitude, longitude
                            )
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'Aceh', 'Hidup', ?, ?)
                        """, (
                            nik_baru.strip(),
                            kk_baru.strip(),
                            nama_baru.strip().upper(),
                            str(tgl_lahir_baru),
                            status_baru,
                            alamat_baru.strip(),
                            kec_baru.strip(),
                            kab_baru.strip(),
                            clean_lat,
                            clean_lon,
                        ))
                        if apply_kk_add:
                            conn.execute(
                                "UPDATE penduduk SET latitude = ?, longitude = ? WHERE no_kk = ?",
                                (clean_lat, clean_lon, kk_baru.strip()),
                            )
                        conn.commit()
                        st.success(f"Data **{nama_baru.upper()}** berhasil ditambahkan dengan koordinat ({clean_lat:.6f}, {clean_lon:.6f})!")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("NIK sudah terdaftar di dalam database.")

    # TAB 3: EDIT & HAPUS PENDUDUK (DENGAN PETA KLIK KOORDINAT)
    with tab3:
        st.markdown("#### ✏️ Edit & 🗑️ Hapus Data Penduduk")
        all_penduduk = conn.execute("""
            SELECT p.id, p.nik, p.no_kk, p.nama, p.tanggal_lahir, p.status_keluarga, p.alamat,
                   p.kecamatan, p.kabupaten, p.provinsi, p.status_hidup, p.latitude, p.longitude,
                   (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') AS jml_jiwa
            FROM penduduk p
            ORDER BY p.nama
        """).fetchall()

        if not all_penduduk:
            st.warning("Belum ada data penduduk di database.")
        else:
            pilihan_edit = {
                f"{r['nama']} — NIK: {r['nik']} ({r['status_keluarga']} | {r['jml_jiwa']} Jiwa | {r['status_hidup']})": dict(r)
                for r in all_penduduk
            }
            pilih_label = st.selectbox("Pilih Penduduk yang Akan Diedit atau Dihapus:", list(pilihan_edit.keys()))
            target_p = pilihan_edit.get(pilih_label)

            if target_p:
                # Sinkronkan koordinat peta saat memilih penduduk berbeda
                if st.session_state.get("edit_last_target_id") != target_p["id"]:
                    st.session_state["edit_last_target_id"] = target_p["id"]
                    init_lat, init_lon = sanitize_coord(target_p["latitude"], target_p["longitude"])
                    st.session_state["edit_penduduk_picked_lat"] = init_lat
                    st.session_state["edit_penduduk_picked_lon"] = init_lon

                picked_edit_lat, picked_edit_lon = render_coordinate_picker_map(
                    st.session_state["edit_penduduk_picked_lat"],
                    st.session_state["edit_penduduk_picked_lon"],
                    key_prefix="edit_penduduk",
                )

                default_tgl = date(1990, 1, 1)
                if target_p.get("tanggal_lahir"):
                    try:
                        default_tgl = datetime.strptime(str(target_p["tanggal_lahir"])[:10], "%Y-%m-%d").date()
                    except Exception:
                        parsed = parse_nik_dob(target_p["nik"])
                        if parsed:
                            default_tgl = parsed
                else:
                    parsed = parse_nik_dob(target_p["nik"])
                    if parsed:
                        default_tgl = parsed

                status_list = ["Kepala Keluarga", "Istri", "Anak", "Cucu", "Famili lain", "Anggota Keluarga"]
                cur_status = target_p["status_keluarga"] if target_p["status_keluarga"] in status_list else "Anggota Keluarga"

                hidup_list = ["Hidup", "Meninggal"]
                cur_hidup = target_p["status_hidup"] if target_p["status_hidup"] in hidup_list else "Hidup"

                with st.form("form_edit_penduduk"):
                    st.markdown(f"**Mengubah Data ID #{target_p['id']} — {target_p['nama']} (Jumlah Jiwa 1 KK: {target_p['jml_jiwa']} Jiwa)**")
                    ec1, ec2 = st.columns(2)
                    edit_nik = ec1.text_input("NIK*", value=target_p["nik"])
                    edit_kk = ec2.text_input("Nomor KK*", value=target_p["no_kk"])
                    edit_nama = ec1.text_input("Nama Lengkap*", value=target_p["nama"])
                    edit_tgl = ec2.date_input("Tanggal Lahir", value=default_tgl, min_value=date(1900, 1, 1), max_value=date.today())
                    edit_status = ec1.selectbox("Status dalam Keluarga", status_list, index=status_list.index(cur_status))
                    edit_hidup = ec2.selectbox("Status Hidup", hidup_list, index=hidup_list.index(cur_hidup))
                    edit_alamat = ec1.text_input("Alamat / Dusun", value=target_p["alamat"] or "MESJID YAMAN")
                    edit_kec = ec2.text_input("Kecamatan", value=target_p["kecamatan"] or "Mutiara")
                    edit_lat = ec1.number_input("Latitude (Terisi otomatis dari klik peta)", value=float(picked_edit_lat), format="%.6f")
                    edit_lon = ec2.number_input("Longitude (Terisi otomatis dari klik peta)", value=float(picked_edit_lon), format="%.6f")
                    apply_kk_edit = st.checkbox("Terapkan titik koordinat ini ke seluruh anggota keluarga (1 Nomor KK)", value=True)

                    save_edit = st.form_submit_button("💾 Simpan Perubahan Data", type="primary")
                    if save_edit:
                        if not edit_nik.strip() or not edit_kk.strip() or not edit_nama.strip():
                            st.error("NIK, Nomor KK, dan Nama Lengkap wajib diisi.")
                        else:
                            clean_lat, clean_lon = sanitize_coord(edit_lat, edit_lon)
                            try:
                                conn.execute("""
                                    UPDATE penduduk
                                    SET nik=?, no_kk=?, nama=?, tanggal_lahir=?, status_keluarga=?,
                                        status_hidup=?, alamat=?, kecamatan=?, latitude=?, longitude=?
                                    WHERE id=?
                                """, (
                                    edit_nik.strip(),
                                    edit_kk.strip(),
                                    edit_nama.strip().upper(),
                                    str(edit_tgl),
                                    edit_status,
                                    edit_hidup,
                                    edit_alamat.strip(),
                                    edit_kec.strip(),
                                    clean_lat,
                                    clean_lon,
                                    target_p["id"],
                                ))
                                if apply_kk_edit:
                                    conn.execute(
                                        "UPDATE penduduk SET latitude = ?, longitude = ?, alamat = ? WHERE no_kk = ?",
                                        (clean_lat, clean_lon, edit_alamat.strip(), edit_kk.strip()),
                                    )
                                conn.commit()
                                st.success(f"Perubahan data & koordinat ({clean_lat:.6f}, {clean_lon:.6f}) untuk **{edit_nama.strip().upper()}** berhasil disimpan!")
                                st.rerun()
                            except sqlite3.IntegrityError:
                                st.error("NIK baru tersebut sudah digunakan oleh penduduk lain.")

                st.divider()
                st.markdown("#### 🗑️ Zona Hapus Data Penduduk")
                st.warning(f"Menghapus data **{target_p['nama']} (NIK: {target_p['nik']})** bersifat permanen.")
                konfirmasi_hapus = st.checkbox(f"Saya yakin ingin menghapus permanen data {target_p['nama']}")
                if st.button("🗑️ Hapus Penduduk Ini Permanen", disabled=not konfirmasi_hapus):
                    conn.execute("DELETE FROM kematian WHERE penduduk_id = ? OR nik = ?", (target_p["id"], target_p["nik"]))
                    conn.execute("DELETE FROM penduduk WHERE id = ?", (target_p["id"],))
                    conn.commit()
                    st.success(f"Data penduduk **{target_p['nama']}** berhasil dihapus permanen.")
                    st.rerun()

    # TAB 4: SET KOORDINAT RUMAH KK (DENGAN PETA KLIK KOORDINAT)
    with tab4:
        st.markdown("#### 📍 Pemetaan Koordinat Rumah Kepala Keluarga")
        kk_list = conn.execute("""
            SELECT p.id, p.no_kk, p.nik, p.nama, p.alamat, p.latitude, p.longitude,
                   (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') AS jml_jiwa
            FROM penduduk p
            WHERE p.status_keluarga = 'Kepala Keluarga' AND p.status_hidup = 'Hidup'
            ORDER BY p.nama
        """).fetchall()

        if not kk_list:
            st.warning("Belum ada data Kepala Keluarga di database.")
        else:
            kk_options = {
                f"{r['nama']} ({r['jml_jiwa']} Jiwa | KK: {r['no_kk']}) — {'✅ Sudah ada titik' if r['latitude'] is not None else '⚠️ Belum ada titik'}": dict(r)
                for r in kk_list
            }
            selected_label = st.selectbox("Pilih Kepala Keluarga:", list(kk_options.keys()))
            selected_kk = kk_options.get(selected_label)

            if selected_kk:
                if st.session_state.get("kk_last_target_id") != selected_kk["id"]:
                    st.session_state["kk_last_target_id"] = selected_kk["id"]
                    init_lat, init_lon = sanitize_coord(selected_kk["latitude"], selected_kk["longitude"])
                    st.session_state["kk_picker_picked_lat"] = init_lat
                    st.session_state["kk_picker_picked_lon"] = init_lon

                picked_kk_lat, picked_kk_lon = render_coordinate_picker_map(
                    st.session_state["kk_picker_picked_lat"],
                    st.session_state["kk_picker_picked_lon"],
                    key_prefix="kk_picker",
                )

                with st.form("form_koordinat_kk"):
                    c1, c2 = st.columns(2)
                    lat_val = c1.number_input("Latitude Rumah", value=float(picked_kk_lat), format="%.6f")
                    lon_val = c2.number_input("Longitude Rumah", value=float(picked_kk_lon), format="%.6f")
                    alamat_val = st.text_input("Alamat / Dusun", value=selected_kk["alamat"] or "MESJID YAMAN")
                    save_coord = st.form_submit_button("📍 Simpan Koordinat Rumah KK", type="primary")

                    if save_coord:
                        clean_lat, clean_lon = sanitize_coord(lat_val, lon_val)
                        conn.execute(
                            "UPDATE penduduk SET latitude = ?, longitude = ?, alamat = ? WHERE no_kk = ?",
                            (clean_lat, clean_lon, alamat_val, selected_kk["no_kk"]),
                        )
                        conn.commit()
                        st.success(f"Koordinat rumah untuk KK **{selected_kk['nama']}** ({selected_kk['jml_jiwa']} Jiwa) berhasil diperbarui!")
                        st.rerun()

    # TAB 5: IMPORT & CETAK EXCEL
    with tab5:
        st.markdown("#### 🖨️ Cetak / Export Data Penduduk ke Format Excel (.xlsx)")
        df_export = pd.read_sql_query("""
            SELECT p.no_kk AS 'Nomor KK',
                   p.nik AS 'NIK',
                   p.nama AS 'Nama Lengkap',
                   p.tanggal_lahir AS 'Tanggal Lahir',
                   p.status_keluarga AS 'Status Keluarga',
                   (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') AS 'Jumlah Jiwa (1 KK)',
                   p.alamat AS 'Alamat',
                   p.kecamatan AS 'Kecamatan',
                   p.kabupaten AS 'Kabupaten',
                   p.provinsi AS 'Provinsi',
                   p.status_hidup AS 'Status Hidup',
                   p.latitude AS 'Latitude',
                   p.longitude AS 'Longitude'
            FROM penduduk p
            ORDER BY p.no_kk, CASE p.status_keluarga WHEN 'Kepala Keluarga' THEN 1 WHEN 'Istri' THEN 2 WHEN 'Anak' THEN 3 ELSE 4 END
        """, conn)
        if not df_export.empty:
            df_export.insert(0, "No", range(1, len(df_export) + 1))
            df_export["Tahun Lahir"] = df_export["Tanggal Lahir"].apply(get_tahun)
            df_export["Tanggal Lahir"] = df_export["Tanggal Lahir"].apply(format_tgl_indo)
            cols = [
                "No", "Nomor KK", "NIK", "Nama Lengkap", "Tanggal Lahir", "Tahun Lahir",
                "Status Keluarga", "Jumlah Jiwa (1 KK)", "Alamat", "Kecamatan",
                "Kabupaten", "Provinsi", "Status Hidup", "Latitude", "Longitude"
            ]
            df_export = df_export[cols]

        excel_penduduk = generate_excel_bytes(
            {"Data Penduduk": df_export},
            "LAPORAN DATA KEPENDUDUKAN GAMPONG MESJID YAMAN"
        )
        st.download_button(
            label="🖨️ Cetak / Download Data Penduduk (Excel .xlsx)",
            data=excel_penduduk,
            file_name=f"data_penduduk_mesjid_yaman_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        st.divider()
        st.markdown("#### 📥 Upload & Sinkronisasi File Excel Data Warga")
        if os.path.exists(DEFAULT_EXCEL):
            if st.button("🔄 Sinkronkan Ulang dari data_warga_mesjidyaman.xlsx"):
                ins, upd = import_excel_to_db(DEFAULT_EXCEL)
                st.success(f"Sinkronisasi selesai: **{ins}** data baru ditambahkan, **{upd}** data diperbarui.")
                st.rerun()

        uploaded = st.file_uploader("Atau unggah file Excel baru (.xlsx):", type=["xlsx"])
        if uploaded and st.button("Proses Import File Excel"):
            ins, upd = import_excel_to_db(uploaded)
            st.success(f"Import selesai: **{ins}** data baru ditambahkan, **{upd}** data diperbarui.")
            st.rerun()

    conn.close()


# ==========================================
# HALAMAN DATA KEMATIAN & LOKASI KUBURAN
# ==========================================
def page_data_kematian(user):
    render_hero(
        "🪦 PENCATATAN KEMATIAN & PEMAKAMAN",
        "Data Kematian & Pemetaan Lokasi Kuburan",
        "Catat data almarhum lengkap beserta tanggal/tahun lahir, keluarga, tanggal/tahun meninggal, dan titik koordinat TPU.",
    )
    conn = get_conn()

    tab1, tab2 = st.tabs(["➕ Catat Kematian & Titik Kuburan", "📋 Daftar Warga Meninggal & Cetak Excel"])

    with tab1:
        warga_hidup = conn.execute("""
            SELECT id, nik, no_kk, nama, tanggal_lahir, status_keluarga
            FROM penduduk
            WHERE status_hidup = 'Hidup'
            ORDER BY nama
        """).fetchall()

        pilihan_warga = {"-- Input Manual (Tidak ada di daftar penduduk) --": None}
        for w in warga_hidup:
            pilihan_warga[f"{w['nama']} (NIK: {w['nik']} | {w['status_keluarga']})"] = dict(w)

        selected_warga_label = st.selectbox("Pilih Penduduk Terdaftar:", list(pilihan_warga.keys()))
        selected_warga = pilihan_warga.get(selected_warga_label)

        picked_makam_lat, picked_makam_lon = render_coordinate_picker_map(5.282100, 95.979100, key_prefix="makam_picker")

        default_dob = date(1960, 1, 1)
        default_keluarga = ""
        if selected_warga:
            if selected_warga.get("tanggal_lahir"):
                try:
                    default_dob = datetime.strptime(selected_warga["tanggal_lahir"][:10], "%Y-%m-%d").date()
                except Exception:
                    parsed = parse_nik_dob(selected_warga["nik"])
                    if parsed:
                        default_dob = parsed
            else:
                parsed = parse_nik_dob(selected_warga["nik"])
                if parsed:
                    default_dob = parsed
            default_keluarga = get_family_summary(conn, selected_warga["no_kk"], exclude_nik=selected_warga["nik"])

        with st.form("form_kematian"):
            c1, c2 = st.columns(2)
            nama_alm = c1.text_input("Nama Almarhum/Almarhumah*", value=selected_warga["nama"] if selected_warga else "")
            nik_alm = c2.text_input("NIK*", value=selected_warga["nik"] if selected_warga else "")

            tgl_lahir_alm = c1.date_input(
                "Tanggal Lahir Almarhum*",
                value=default_dob,
                min_value=date(1900, 1, 1),
                max_value=date.today(),
            )
            tahun_lahir_alm = c2.text_input(
                "Tahun Lahir Almarhum*",
                value=str(tgl_lahir_alm.year),
            )

            no_kk_alm = c1.text_input("Nomor KK", value=selected_warga["no_kk"] if selected_warga else "")
            tgl_meninggal = c2.date_input("Tanggal Meninggal*", value=date.today(), min_value=date(1950, 1, 1), max_value=date.today())

            tahun_meninggal = c1.text_input(
                "Tahun Meninggal*",
                value=str(tgl_meninggal.year),
            )
            penyebab = c2.text_input("Penyebab Kematian / Keterangan", value="Sakit / Usia")

            keluarga_alm = st.text_area(
                "Keluarga Almarhum (Ahli Waris / Anggota 1 KK)*",
                value=default_keluarga,
                placeholder="Contoh: RUMADAH (Istri); NIRA FITRIANA (Anak); MUKSAL MINA (Anak)",
            )

            c3, c4 = st.columns(2)
            nama_tpu = c3.text_input("Nama Lokasi Pemakaman (TPU)", value="TPU Gampong Mesjid Yaman")
            blok_makam = c4.text_input("Blok / Sektor Kuburan", placeholder="Contoh: Blok A - Baris 3")
            ket_makam = c3.text_input("Patokan / Ciri Nisan", placeholder="Contoh: Dekat pohon ketapang / batu nisan putih")
            lat_makam = c4.number_input("Latitude Lokasi Kuburan*", value=float(picked_makam_lat), format="%.6f")
            lon_makam = c3.number_input("Longitude Lokasi Kuburan*", value=float(picked_makam_lon), format="%.6f")

            submit_kematian = st.form_submit_button("💾 Simpan Data Kematian & Titik Kuburan", type="primary")
            if submit_kematian:
                if not nama_alm or not nik_alm:
                    st.error("Nama Almarhum dan NIK wajib diisi.")
                else:
                    clean_lat, clean_lon = sanitize_coord(lat_makam, lon_makam)
                    penduduk_id = selected_warga["id"] if selected_warga else None
                    thn_lhr_final = tahun_lahir_alm.strip() or str(tgl_lahir_alm.year)
                    thn_mng_final = tahun_meninggal.strip() or str(tgl_meninggal.year)
                    kel_final = keluarga_alm.strip() if keluarga_alm.strip() else get_family_summary(conn, no_kk_alm.strip(), exclude_nik=nik_alm.strip())

                    conn.execute("""
                        INSERT INTO kematian (
                            penduduk_id, nik, nama, tanggal_lahir, tahun_lahir, no_kk,
                            keluarga_almarhum, tanggal_meninggal, tahun_meninggal, penyebab,
                            nama_tpu, blok_makam, keterangan_makam, latitude, longitude, created_by
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        penduduk_id,
                        nik_alm.strip(),
                        nama_alm.strip().upper(),
                        str(tgl_lahir_alm),
                        thn_lhr_final,
                        no_kk_alm.strip(),
                        kel_final,
                        str(tgl_meninggal),
                        thn_mng_final,
                        penyebab,
                        nama_tpu,
                        blok_makam,
                        ket_makam,
                        clean_lat,
                        clean_lon,
                        user["username"],
                    ))
                    if penduduk_id:
                        conn.execute("UPDATE penduduk SET status_hidup = 'Meninggal' WHERE id = ?", (penduduk_id,))
                    else:
                        conn.execute("UPDATE penduduk SET status_hidup = 'Meninggal' WHERE nik = ?", (nik_alm.strip(),))
                    conn.commit()
                    st.success(f"Data kematian **{nama_alm.upper()}** beserta lokasi kuburan berhasil disimpan!")
                    st.rerun()

    with tab2:
        raw_k = conn.execute("""
            SELECT id, nama, nik, tanggal_lahir, tahun_lahir, no_kk, keluarga_almarhum,
                   tanggal_meninggal, tahun_meninggal, penyebab, nama_tpu, blok_makam,
                   keterangan_makam, latitude, longitude
            FROM kematian
            ORDER BY tanggal_meninggal DESC
        """).fetchall()

        records = []
        for idx, r in enumerate(raw_k, start=1):
            kel_text = r["keluarga_almarhum"]
            if not kel_text and r["no_kk"]:
                kel_text = get_family_summary(conn, r["no_kk"], exclude_nik=r["nik"])
            records.append({
                "No": idx,
                "ID": r["id"],
                "Nama Almarhum": r["nama"],
                "NIK": r["nik"],
                "Tanggal Lahir": format_tgl_indo(r["tanggal_lahir"]),
                "Tahun Lahir": r["tahun_lahir"] or get_tahun(r["tanggal_lahir"]),
                "Keluarga Almarhum": kel_text or "-",
                "Tanggal Meninggal": format_tgl_indo(r["tanggal_meninggal"]),
                "Tahun Meninggal": r["tahun_meninggal"] or get_tahun(r["tanggal_meninggal"]),
                "Penyebab": r["penyebab"] or "-",
                "Lokasi TPU": r["nama_tpu"] or "-",
                "Blok Makam": r["blok_makam"] or "-",
                "Patokan Nisan": r["keterangan_makam"] or "-",
                "Latitude": r["latitude"],
                "Longitude": r["longitude"],
            })

        df_k = pd.DataFrame(records)
        if df_k.empty:
            df_k = pd.DataFrame(columns=[
                "No", "ID", "Nama Almarhum", "NIK", "Tanggal Lahir", "Tahun Lahir",
                "Keluarga Almarhum", "Tanggal Meninggal", "Tahun Meninggal",
                "Penyebab", "Lokasi TPU", "Blok Makam", "Patokan Nisan", "Latitude", "Longitude"
            ])

        st.dataframe(df_k, use_container_width=True, hide_index=True)

        df_k_excel = df_k.drop(columns=["ID"], errors="ignore")
        excel_kematian = generate_excel_bytes(
            {"Data Kematian & Makam": df_k_excel},
            "LAPORAN DATA KEMATIAN & LOKASI KUBURAN GAMPONG MESJID YAMAN"
        )
        st.download_button(
            label="🖨️ Cetak / Download Data Kematian (Excel .xlsx)",
            data=excel_kematian,
            file_name=f"data_kematian_mesjid_yaman_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
        )

        if not df_k.empty:
            st.divider()
            del_id = st.number_input("Hapus Data Kematian berdasarkan ID (status penduduk dikembalikan ke Hidup):", min_value=1, step=1)
            if st.button("Hapus Record Kematian"):
                rec = conn.execute("SELECT penduduk_id, nik FROM kematian WHERE id = ?", (del_id,)).fetchone()
                if rec:
                    conn.execute("DELETE FROM kematian WHERE id = ?", (del_id,))
                    if rec["penduduk_id"]:
                        conn.execute("UPDATE penduduk SET status_hidup = 'Hidup' WHERE id = ?", (rec["penduduk_id"],))
                    conn.commit()
                    st.warning("Data kematian dihapus dan status penduduk dikembalikan menjadi Hidup.")
                    st.rerun()

    conn.close()


# ==========================================
# HALAMAN MANAJEMEN ASET & FASILITAS DESA
# ==========================================
def page_aset_desa():
    render_hero(
        "🏛️ INVENTARIS SARANA & PRASARANA",
        "Manajemen Aset & Fasilitas Gampong",
        "Kelola titik koordinat Kantor Keuchik, Meunasah, Kantor PKK, Posyandu, dan fasilitas publik lainnya.",
    )

    conn = get_conn()
    c1, c2 = st.columns([1.2, 1])

    with c1:
        st.markdown("#### Daftar Aset Desa Terdaftar")
        df_a = pd.read_sql_query("SELECT id AS ID, nama_aset AS 'Nama Aset', kategori AS Kategori, deskripsi AS Keterangan, latitude AS Latitude, longitude AS Longitude FROM aset_desa", conn)
        st.dataframe(df_a, use_container_width=True, hide_index=True)

        df_a_excel = df_a.drop(columns=["ID"], errors="ignore").copy()
        df_a_excel.insert(0, "No", range(1, len(df_a_excel) + 1))
        excel_aset = generate_excel_bytes(
            {"Aset & Fasilitas Desa": df_a_excel},
            "DAFTAR ASET & FASILITAS GAMPONG MESJID YAMAN"
        )
        st.download_button(
            label="🖨️ Cetak / Download Data Aset Desa (Excel .xlsx)",
            data=excel_aset,
            file_name=f"data_aset_desa_mesjid_yaman_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

        if not df_a.empty:
            id_hapus = st.number_input("ID Aset yang akan dihapus:", min_value=1, step=1)
            if st.button("Hapus Aset Desa"):
                conn.execute("DELETE FROM aset_desa WHERE id = ?", (id_hapus,))
                conn.commit()
                st.warning("Aset desa telah dihapus.")
                st.rerun()

    with c2:
        st.markdown("#### Tambah Aset Desa Baru")
        picked_aset_lat, picked_aset_lon = render_coordinate_picker_map(DEFAULT_LAT, DEFAULT_LON, key_prefix="aset_picker")
        with st.form("form_aset"):
            nama_aset = st.text_input("Nama Aset / Fasilitas*", placeholder="Contoh: Kantor PKK Gampong")
            kategori = st.selectbox("Kategori", ["Kantor Desa", "Meunasah / Ibadah", "Kantor PKK", "Posyandu / Kesehatan", "Pendidikan / Sosial", "Infrastruktur / Lainnya"])
            deskripsi = st.text_area("Deskripsi Singkat", placeholder="Keterangan fungsi atau alamat bangunan")
            lat_a = st.number_input("Latitude*", value=float(picked_aset_lat), format="%.6f")
            lon_a = st.number_input("Longitude*", value=float(picked_aset_lon), format="%.6f")
            if st.form_submit_button("💾 Simpan Aset Desa", type="primary"):
                if not nama_aset:
                    st.error("Nama aset wajib diisi.")
                else:
                    clean_lat, clean_lon = sanitize_coord(lat_a, lon_a)
                    conn.execute(
                        "INSERT INTO aset_desa (nama_aset, kategori, deskripsi, latitude, longitude) VALUES (?, ?, ?, ?, ?)",
                        (nama_aset.strip(), kategori, deskripsi.strip(), clean_lat, clean_lon),
                    )
                    conn.commit()
                    st.success(f"Aset **{nama_aset}** berhasil ditambahkan ke peta!")
                    st.rerun()

    conn.close()


# ==========================================
# HALAMAN CETAK REKAP LENGKAP EXCEL (ADMIN & SUPER ADMIN)
# ==========================================
def page_cetak_laporan_excel():
    render_hero(
        "🖨️ EKSPOR & LAPORAN ADMINISTRASI",
        "Pusat Cetak Laporan Excel (.xlsx)",
        "Unduh buku induk kependudukan, rekap kematian & pemakaman, serta inventaris aset gampong dalam format Excel.",
    )

    conn = get_conn()

    df_penduduk = pd.read_sql_query("""
        SELECT p.no_kk AS 'Nomor KK',
               p.nik AS 'NIK',
               p.nama AS 'Nama Lengkap',
               p.tanggal_lahir AS 'Tanggal Lahir',
               p.status_keluarga AS 'Status Keluarga',
               (SELECT COUNT(*) FROM penduduk p2 WHERE p2.no_kk = p.no_kk AND p2.status_hidup = 'Hidup') AS 'Jumlah Jiwa (1 KK)',
               p.alamat AS 'Alamat',
               p.kecamatan AS 'Kecamatan',
               p.kabupaten AS 'Kabupaten',
               p.provinsi AS 'Provinsi',
               p.status_hidup AS 'Status Hidup',
               p.latitude AS 'Latitude',
               p.longitude AS 'Longitude'
        FROM penduduk p
        ORDER BY p.no_kk, CASE p.status_keluarga WHEN 'Kepala Keluarga' THEN 1 WHEN 'Istri' THEN 2 WHEN 'Anak' THEN 3 ELSE 4 END
    """, conn)
    if not df_penduduk.empty:
        df_penduduk.insert(0, "No", range(1, len(df_penduduk) + 1))
        df_penduduk["Tahun Lahir"] = df_penduduk["Tanggal Lahir"].apply(get_tahun)
        df_penduduk["Tanggal Lahir"] = df_penduduk["Tanggal Lahir"].apply(format_tgl_indo)
        df_penduduk = df_penduduk[[
            "No", "Nomor KK", "NIK", "Nama Lengkap", "Tanggal Lahir", "Tahun Lahir",
            "Status Keluarga", "Jumlah Jiwa (1 KK)", "Alamat", "Kecamatan",
            "Kabupaten", "Provinsi", "Status Hidup", "Latitude", "Longitude"
        ]]

    raw_k = conn.execute("""
        SELECT nama, nik, tanggal_lahir, tahun_lahir, no_kk, keluarga_almarhum,
               tanggal_meninggal, tahun_meninggal, penyebab, nama_tpu, blok_makam,
               keterangan_makam, latitude, longitude
        FROM kematian
        ORDER BY tanggal_meninggal DESC
    """).fetchall()
    kematian_rows = []
    for idx, r in enumerate(raw_k, start=1):
        kel_text = r["keluarga_almarhum"] or get_family_summary(conn, r["no_kk"], exclude_nik=r["nik"])
        kematian_rows.append({
            "No": idx,
            "Nama Almarhum": r["nama"],
            "NIK": r["nik"],
            "Tanggal Lahir": format_tgl_indo(r["tanggal_lahir"]),
            "Tahun Lahir": r["tahun_lahir"] or get_tahun(r["tanggal_lahir"]),
            "Keluarga Almarhum": kel_text or "-",
            "Tanggal Meninggal": format_tgl_indo(r["tanggal_meninggal"]),
            "Tahun Meninggal": r["tahun_meninggal"] or get_tahun(r["tanggal_meninggal"]),
            "Penyebab": r["penyebab"] or "-",
            "Lokasi TPU": r["nama_tpu"] or "-",
            "Blok Makam": r["blok_makam"] or "-",
            "Patokan Nisan": r["keterangan_makam"] or "-",
            "Latitude": r["latitude"],
            "Longitude": r["longitude"],
        })
    df_kematian = pd.DataFrame(kematian_rows)
    if df_kematian.empty:
        df_kematian = pd.DataFrame(columns=[
            "No", "Nama Almarhum", "NIK", "Tanggal Lahir", "Tahun Lahir",
            "Keluarga Almarhum", "Tanggal Meninggal", "Tahun Meninggal",
            "Penyebab", "Lokasi TPU", "Blok Makam", "Patokan Nisan", "Latitude", "Longitude"
        ])

    df_aset = pd.read_sql_query("""
        SELECT nama_aset AS 'Nama Aset', kategori AS 'Kategori', deskripsi AS 'Keterangan',
               latitude AS 'Latitude', longitude AS 'Longitude'
        FROM aset_desa
    """, conn)
    if not df_aset.empty:
        df_aset.insert(0, "No", range(1, len(df_aset) + 1))

    conn.close()

    c1, c2 = st.columns(2)
    with c1:
        st.info(
            "**Rekapitulasi Data Siap Cetak:**\n"
            f"- Total Data Penduduk: **{len(df_penduduk)}** jiwa\n"
            f"- Total Data Kematian: **{len(df_kematian)}** jiwa\n"
            f"- Total Aset & Fasilitas Desa: **{len(df_aset)}** lokasi"
        )
        excel_all = generate_excel_bytes(
            {
                "Data Penduduk": df_penduduk,
                "Data Kematian": df_kematian,
                "Aset & Fasilitas Desa": df_aset,
            },
            "BUKU INDUK KEPENDUDUKAN, KEMATIAN & ASET GAMPONG MESJID YAMAN"
        )
        st.download_button(
            label="📥 Download Laporan Lengkap (3 Sheet dalam 1 File Excel)",
            data=excel_all,
            file_name=f"laporan_lengkap_gampong_mesjid_yaman_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True,
        )

    with c2:
        st.markdown("#### Unduh Per Kategori")
        excel_k = generate_excel_bytes(
            {"Data Kematian": df_kematian},
            "LAPORAN DATA KEMATIAN GAMPONG MESJID YAMAN"
        )
        st.download_button(
            label="🪦 Download Khusus Data Kematian (.xlsx)",
            data=excel_k,
            file_name=f"data_kematian_mesjid_yaman_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

        excel_p = generate_excel_bytes(
            {"Data Penduduk": df_penduduk},
            "LAPORAN DATA PENDUDUK GAMPONG MESJID YAMAN"
        )
        st.download_button(
            label="👨‍👩‍👧‍👦 Download Khusus Data Penduduk (.xlsx)",
            data=excel_p,
            file_name=f"data_penduduk_mesjid_yaman_{date.today().strftime('%Y%m%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


# ==========================================
# HALAMAN MANAJEMEN AKUN ADMIN (KHUSUS SUPER ADMIN)
# ==========================================
def page_manajemen_admin():
    render_hero(
        "🔐 KONTROL AKSES SUPER ADMIN",
        "Manajemen Akun Perangkat Gampong",
        "Tambah, aktifkan, nonaktifkan, atau atur ulang kata sandi akun Admin dan Super Admin.",
    )
    conn = get_conn()

    tab1, tab2 = st.tabs(["👥 Daftar Akun Terdaftar", "➕ Tambah Akun Admin / Super Admin"])

    with tab1:
        df_u = pd.read_sql_query("""
            SELECT id AS ID, username AS Username, nama_lengkap AS 'Nama Lengkap',
                   role AS Role,
                   CASE is_active WHEN 1 THEN 'Aktif' ELSE 'Nonaktif' END AS Status
            FROM users
            WHERE role IN ('super_admin', 'admin')
            ORDER BY CASE role WHEN 'super_admin' THEN 1 ELSE 2 END, nama_lengkap
        """, conn)
        st.dataframe(df_u, use_container_width=True, hide_index=True)

        st.markdown("#### Ubah Status / Reset Password Akun")
        c1, c2, c3 = st.columns(3)
        target_user = c1.text_input("Username Target:")
        aksi = c2.selectbox("Aksi:", ["Reset Password ke 123456", "Aktifkan Akun", "Nonaktifkan Akun"])
        if c3.button("Terapkan Aksi"):
            if target_user == "superadmin":
                st.error("Akun utama superadmin tidak dapat dinonaktifkan.")
            else:
                if aksi == "Reset Password ke 123456":
                    conn.execute("UPDATE users SET password_hash = ? WHERE username = ?", (hash_pw("123456"), target_user.strip()))
                elif aksi == "Aktifkan Akun":
                    conn.execute("UPDATE users SET is_active = 1 WHERE username = ?", (target_user.strip(),))
                elif aksi == "Nonaktifkan Akun":
                    conn.execute("UPDATE users SET is_active = 0 WHERE username = ?", (target_user.strip(),))
                conn.commit()
                st.success(f"Aksi '{aksi}' berhasil diterapkan pada **{target_user}**.")
                st.rerun()

    with tab2:
        with st.form("form_user_baru"):
            c1, c2 = st.columns(2)
            u_name = c1.text_input("Username*")
            u_pass = c2.text_input("Password*", type="password")
            u_nama = c1.text_input("Nama Lengkap*")
            u_role = c2.selectbox("Entitas / Role*", ["admin", "super_admin"])
            if st.form_submit_button("Buat Akun", type="primary"):
                if not u_name or not u_pass or not u_nama:
                    st.error("Username, Password, dan Nama Lengkap wajib diisi.")
                else:
                    try:
                        conn.execute(
                            "INSERT INTO users (username, password_hash, nama_lengkap, role) VALUES (?, ?, ?, ?)",
                            (u_name.strip(), hash_pw(u_pass), u_nama.strip(), u_role),
                        )
                        conn.commit()
                        st.success(f"Akun **{u_name}** ({u_role}) berhasil dibuat.")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("Username sudah digunakan.")

    conn.close()


# ==========================================
# ROUTING UTAMA APLIKASI
# ==========================================
auth_user = st.session_state.auth_user

if auth_user is None:
    with st.sidebar:
        st.markdown("### 🕌 Data Penduduk & Aset Gampong Mesjid Yaman")
        st.info("👤 **Mode Publik (Warga)**\n\nAkses langsung data penduduk, peta rumah, dan aset desa tanpa perlu login.")
        if st.session_state.show_admin_login:
            if st.button("🏠 Kembali ke Halaman Utama", use_container_width=True):
                st.session_state.show_admin_login = False
                st.rerun()
        else:
            if st.button("🔐 Login Admin / Super Admin", use_container_width=True, type="primary"):
                st.session_state.show_admin_login = True
                st.rerun()

    if st.session_state.show_admin_login:
        render_admin_login_form()
    else:
        page_publik_warga()

else:
    role = auth_user["role"]

    with st.sidebar:
        st.markdown("### 🕌 Data Penduduk & Aset Gampong Mesjid Yaman")
        role_badge = {"super_admin": "👑 Super Admin", "admin": "🛡️ Admin Gampong"}
        st.success(f"**{auth_user['nama_lengkap']}**\n\n{role_badge.get(role, role)}")

        if role == "super_admin":
            menu = st.radio(
                "Menu Navigasi:",
                [
                    "🗺️ Peta Terintegrasi & Dashboard",
                    "👨‍👩‍👧‍👦 Data Penduduk & Rumah KK",
                    "🪦 Data Kematian & Lokasi Kuburan",
                    "🏛️ Aset & Fasilitas Desa",
                    "🖨️ Cetak Laporan Excel",
                    "🔐 Manajemen Akun Admin",
                ],
            )
        else:
            menu = st.radio(
                "Menu Navigasi:",
                [
                    "🗺️ Peta Terintegrasi & Dashboard",
                    "👨‍👩‍👧‍👦 Data Penduduk & Rumah KK",
                    "🪦 Data Kematian & Lokasi Kuburan",
                    "🏛️ Aset & Fasilitas Desa",
                    "🖨️ Cetak Laporan Excel",
                ],
            )

        st.divider()
        if st.button("🚪 Logout (Mode Publik)", use_container_width=True):
            st.session_state.auth_user = None
            st.session_state.show_admin_login = False
            st.rerun()

    if menu == "🗺️ Peta Terintegrasi & Dashboard":
        page_peta_admin(auth_user)
    elif menu == "👨‍👩‍👧‍👦 Data Penduduk & Rumah KK":
        page_data_penduduk(auth_user)
    elif menu == "🪦 Data Kematian & Lokasi Kuburan":
        page_data_kematian(auth_user)
    elif menu == "🏛️ Aset & Fasilitas Desa":
        page_aset_desa()
    elif menu == "🖨️ Cetak Laporan Excel":
        page_cetak_laporan_excel()
    elif menu == "🔐 Manajemen Akun Admin":
        page_manajemen_admin()
