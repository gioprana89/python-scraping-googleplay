import re
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Dict, Optional, Tuple
from urllib.parse import parse_qs, urlparse

import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st
from google_play_scraper import Sort, app, reviews
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# =====================================================
# PAGE CONFIGURATION
# =====================================================

st.set_page_config(
    page_title="STATCAL ONLINE - Google Play Review Scraper",
    page_icon="💬",
    layout="wide",
)


# =====================================================
# APPLICATION CONSTANTS
# =====================================================

APP_NAME = "STATCAL ONLINE"
APP_TITLE = "Google Play Review Scraper"
APP_UPDATED = "Last updated on July 14, 2026"
WEBSITE_URL = "https://statcal.com/"
LOGO_PATH = Path("logo_statcal.png")
BRAND_COLOR = "1F4E79"
CURRENT_YEAR = datetime.now().year

DEFAULT_URL = "https://play.google.com/store/apps/details?id=com.tokopedia.tkpd&gl=ID"
EXAMPLE_URLS = [
    "https://play.google.com/store/apps/details?id=com.tokopedia.tkpd&gl=ID",
    "https://play.google.com/store/apps/details?id=com.icon.pln123&hl=en-US",
    "https://play.google.com/store/apps/details?id=com.lazada.android&hl=id",
]

DISPLAY_COLUMNS = [
    "row_number",
    "reviewId",
    "userName",
    "score",
    "at",
    "year",
    "content",
    "thumbsUpCount",
    "reviewCreatedVersion",
    "replyContent",
    "repliedAt",
]


# =====================================================
# VISUAL STYLE
# =====================================================

st.markdown(
    """
    <style>
        .block-container {padding-top: 1.4rem; padding-bottom: 2.5rem;}
        .statcal-card {
            border: 1px solid #D9E2F3;
            border-radius: 12px;
            padding: 1rem 1.1rem;
            background: #F8FBFF;
            margin-bottom: 0.8rem;
        }
        .small-note {font-size: 0.88rem; color: #4D5B6A;}
    </style>
    """,
    unsafe_allow_html=True,
)


# =====================================================
# GENERAL HELPERS
# =====================================================

def safe_streamlit_image(image_path: Path, width: int = 210) -> None:
    try:
        st.image(str(image_path), width=width)
    except Exception:
        st.markdown("### STATCAL")


def normalize_language_code(value: Optional[str], default: str = "id") -> str:
    """Convert values such as en-US or id_ID to a two-letter language code."""
    if not value:
        return default
    match = re.match(r"^[A-Za-z]{2}", str(value).strip())
    return match.group(0).lower() if match else default


def normalize_country_code(value: Optional[str], default: str = "id") -> str:
    """Return a two-letter lower-case country code accepted by the scraper."""
    if not value:
        return default
    match = re.match(r"^[A-Za-z]{2}$", str(value).strip())
    return match.group(0).lower() if match else default


def parse_google_play_input(value: str) -> Dict[str, str]:
    """
    Extract package ID, language, and country from a Google Play URL.
    A direct Android package ID is also accepted.
    """
    value = str(value or "").strip()
    if not value:
        raise ValueError("URL Google Play atau package ID belum diisi.")

    default_lang = "id"
    default_country = "id"

    if value.startswith("http://") or value.startswith("https://"):
        parsed = urlparse(value)
        if "play.google.com" not in parsed.netloc.lower():
            raise ValueError("URL harus berasal dari domain play.google.com.")

        query = parse_qs(parsed.query)
        app_id = query.get("id", [""])[0].strip()
        lang = normalize_language_code(query.get("hl", [default_lang])[0], default_lang)
        country = normalize_country_code(query.get("gl", [default_country])[0], default_country)
    else:
        app_id = value
        lang = default_lang
        country = default_country

    if not re.fullmatch(r"[A-Za-z0-9_]+(?:\.[A-Za-z0-9_]+)+", app_id):
        raise ValueError(
            "Package ID tidak valid. Contoh yang benar: com.tokopedia.tkpd atau id.go.pajak.djp."
        )

    canonical_url = f"https://play.google.com/store/apps/details?id={app_id}"
    return {
        "app_id": app_id,
        "lang": lang,
        "country": country,
        "canonical_url": canonical_url,
    }


def make_arrow_safe_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    safe_df = df.copy()
    for col in safe_df.columns:
        if pd.api.types.is_datetime64_any_dtype(safe_df[col]):
            safe_df[col] = safe_df[col].dt.strftime("%Y-%m-%d %H:%M:%S")
        elif safe_df[col].dtype == "object":
            safe_df[col] = safe_df[col].fillna("").astype(str)
    return safe_df


def sanitize_excel_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Remove control characters that are rejected by openpyxl."""
    cleaned = df.copy()
    illegal_chars = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F]")
    for col in cleaned.select_dtypes(include=["object"]).columns:
        cleaned[col] = cleaned[col].map(
            lambda value: illegal_chars.sub("", value) if isinstance(value, str) else value
        )
    return cleaned


def reorder_review_columns(df: pd.DataFrame) -> pd.DataFrame:
    preferred = [col for col in DISPLAY_COLUMNS if col in df.columns]
    remaining = [col for col in df.columns if col not in preferred]
    return df[preferred + remaining]


# =====================================================
# GOOGLE PLAY SCRAPING
# =====================================================

@st.cache_data(ttl=3600, max_entries=30, show_spinner=False)
def fetch_app_metadata(app_id: str, lang: str, country: str) -> Dict:
    result = app(app_id, lang=lang, country=country)
    return {
        "App ID": app_id,
        "App Name": result.get("title", ""),
        "Developer": result.get("developer", ""),
        "Overall Score": result.get("score", ""),
        "Ratings": result.get("ratings", ""),
        "Reviews on Store": result.get("reviews", ""),
        "Installs": result.get("installs", ""),
        "Genre": result.get("genre", ""),
        "Last Updated": result.get("updated", ""),
        "Google Play URL": result.get(
            "url", f"https://play.google.com/store/apps/details?id={app_id}"
        ),
        "Icon URL": result.get("icon", ""),
    }


@st.cache_data(ttl=3600, max_entries=20, show_spinner=False)
def scrape_reviews_cached(
    app_id: str,
    lang: str,
    country: str,
    sort_name: str,
    target_count: int,
    use_year_filter: bool,
    start_year: int,
    end_year: int,
    scan_limit: int,
) -> Tuple[pd.DataFrame, Dict]:
    """
    Scrape reviews in batches and, when requested, retain only reviews in the
    selected year interval. The requested count is the target number after the
    year filter has been applied.
    """
    sort_value = Sort.MOST_RELEVANT if sort_name == "MOST_RELEVANT" else Sort.NEWEST
    continuation_token = None
    collected_frames = []
    scanned_count = 0
    batch_number = 0
    stop_reason = "Target jumlah data telah tercapai."

    # A moderate page size is more stable and allows year-filter early stopping.
    batch_size = 200

    while scanned_count < scan_limit:
        fetch_count = min(batch_size, scan_limit - scanned_count)
        if fetch_count <= 0:
            stop_reason = "Batas maksimum pemindaian telah tercapai."
            break

        batch, continuation_token = reviews(
            app_id,
            lang=lang,
            country=country,
            sort=sort_value,
            count=fetch_count,
            filter_score_with=None,
            continuation_token=continuation_token,
        )
        batch_number += 1

        if not batch:
            stop_reason = "Google Play tidak mengembalikan ulasan tambahan."
            break

        batch_df = pd.DataFrame(batch)
        scanned_count += len(batch_df)

        if "at" not in batch_df.columns:
            batch_df["at"] = pd.NaT
        batch_df["at"] = pd.to_datetime(batch_df["at"], errors="coerce")
        batch_df["year"] = batch_df["at"].dt.year.astype("Int64")

        if "repliedAt" in batch_df.columns:
            batch_df["repliedAt"] = pd.to_datetime(batch_df["repliedAt"], errors="coerce")

        if use_year_filter:
            selected_batch = batch_df[
                batch_df["year"].between(start_year, end_year, inclusive="both")
            ].copy()
        else:
            selected_batch = batch_df.copy()

        if not selected_batch.empty:
            collected_frames.append(selected_batch)

        selected_count = sum(len(frame) for frame in collected_frames)
        if selected_count >= target_count:
            stop_reason = "Target jumlah data setelah filter telah tercapai."
            break

        if continuation_token is None:
            stop_reason = "Tidak ada continuation token; seluruh data yang tersedia telah dipindai."
            break

        # NEWEST is chronological. Once the oldest date in the current batch is
        # before the selected starting year, later pages will be even older.
        if use_year_filter and sort_name == "NEWEST":
            valid_dates = batch_df["at"].dropna()
            if not valid_dates.empty and valid_dates.min().year < start_year:
                stop_reason = (
                    "Pemindaian dihentikan karena urutan NEWEST telah melewati "
                    "batas awal tahun yang dipilih."
                )
                break

    if collected_frames:
        result_df = pd.concat(collected_frames, ignore_index=True)
    else:
        result_df = pd.DataFrame()

    if not result_df.empty:
        if "reviewId" in result_df.columns:
            result_df = result_df.drop_duplicates(subset=["reviewId"], keep="first")
        else:
            dedup_cols = [col for col in ["userName", "at", "content"] if col in result_df.columns]
            if dedup_cols:
                result_df = result_df.drop_duplicates(subset=dedup_cols, keep="first")

        result_df = result_df.head(target_count).reset_index(drop=True)
        result_df.insert(0, "row_number", range(1, len(result_df) + 1))
        result_df = reorder_review_columns(result_df)

    diagnostics = {
        "Target Reviews": int(target_count),
        "Reviews Scanned": int(scanned_count),
        "Reviews Retained": int(len(result_df)),
        "Batches Requested": int(batch_number),
        "Scan Limit": int(scan_limit),
        "Stop Reason": stop_reason,
    }
    return result_df, diagnostics


# =====================================================
# DISTRIBUTION TABLES
# =====================================================

@st.cache_data(ttl=3600, max_entries=30)
def build_distribution_tables(df: pd.DataFrame) -> Dict[str, pd.DataFrame]:
    total = len(df)
    if total == 0:
        empty = pd.DataFrame(columns=["Category", "Frequency", "Percentage (%)"])
        return {"year": empty, "score": empty, "reply": empty}

    year_dist = (
        df["year"]
        .dropna()
        .astype(int)
        .value_counts()
        .sort_index()
        .rename_axis("Year")
        .reset_index(name="Frequency")
    )
    year_dist["Percentage (%)"] = (year_dist["Frequency"] / total * 100).round(2)

    score_series = pd.to_numeric(df.get("score"), errors="coerce")
    score_dist = (
        score_series.value_counts()
        .reindex([1, 2, 3, 4, 5], fill_value=0)
        .rename_axis("Score")
        .reset_index(name="Frequency")
    )
    score_dist["Percentage (%)"] = (score_dist["Frequency"] / total * 100).round(2)

    reply_content = df.get("replyContent", pd.Series(index=df.index, dtype="object"))
    reply_status = reply_content.fillna("").astype(str).str.strip().ne("").map(
        {True: "With Developer Reply", False: "Without Developer Reply"}
    )
    reply_dist = (
        reply_status.value_counts()
        .reindex(["With Developer Reply", "Without Developer Reply"], fill_value=0)
        .rename_axis("Reply Status")
        .reset_index(name="Frequency")
    )
    reply_dist["Percentage (%)"] = (reply_dist["Frequency"] / total * 100).round(2)

    return {"year": year_dist, "score": score_dist, "reply": reply_dist}


def create_bar_chart(
    table: pd.DataFrame,
    category_col: str,
    title: str,
    x_label: str,
) -> plt.Figure:
    fig, ax = plt.subplots(figsize=(10, 5.5))
    x_labels = table[category_col].astype(str).tolist()
    values = table["Frequency"].tolist()
    bars = ax.bar(x_labels, values, color="#1F4E79", edgecolor="white")

    ax.set_title(title, fontsize=14, fontweight="bold", pad=14)
    ax.set_xlabel(x_label)
    ax.set_ylabel("Frequency")
    ax.grid(axis="y", linestyle="--", alpha=0.35)
    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    for bar, value in zip(bars, values):
        ax.text(
            bar.get_x() + bar.get_width() / 2,
            bar.get_height(),
            f"{int(value):,}",
            ha="center",
            va="bottom",
            fontsize=9,
        )

    fig.tight_layout()
    return fig


# =====================================================
# EXCEL EXPORT
# =====================================================

def style_excel_workbook(workbook) -> None:
    header_fill = PatternFill(start_color=BRAND_COLOR, end_color=BRAND_COLOR, fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    thin_border = Border(
        left=Side(style="thin", color="D9E2F3"),
        right=Side(style="thin", color="D9E2F3"),
        top=Side(style="thin", color="D9E2F3"),
        bottom=Side(style="thin", color="D9E2F3"),
    )

    for sheet_name in workbook.sheetnames:
        ws = workbook[sheet_name]
        ws.freeze_panes = "A2"
        if ws.max_row >= 1 and ws.max_column >= 1:
            ws.auto_filter.ref = ws.dimensions

        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = thin_border

        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = thin_border

        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            max_length = 0
            for cell in ws[col_letter]:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_length + 2, 12), 55)


def create_excel_bytes(
    review_df: pd.DataFrame,
    metadata: Dict,
    settings: Dict,
    diagnostics: Dict,
    distributions: Dict[str, pd.DataFrame],
) -> bytes:
    output = BytesIO()

    metadata_rows = []
    for key, value in metadata.items():
        if key != "Icon URL":
            metadata_rows.append({"Item": key, "Value": value})
    for key, value in settings.items():
        metadata_rows.append({"Item": key, "Value": value})
    for key, value in diagnostics.items():
        metadata_rows.append({"Item": key, "Value": value})

    metadata_df = pd.DataFrame(metadata_rows)
    export_df = sanitize_excel_dataframe(review_df)

    with pd.ExcelWriter(output, engine="openpyxl", datetime_format="yyyy-mm-dd hh:mm:ss") as writer:
        metadata_df.to_excel(writer, sheet_name="Metadata", index=False)
        export_df.to_excel(writer, sheet_name="Review Data", index=False)
        distributions["year"].to_excel(writer, sheet_name="Distribution by Year", index=False)
        distributions["score"].to_excel(writer, sheet_name="Distribution by Score", index=False)
        distributions["reply"].to_excel(writer, sheet_name="Developer Reply Status", index=False)
        style_excel_workbook(writer.book)

    output.seek(0)
    return output.getvalue()


# =====================================================
# SESSION STATE
# =====================================================

if "review_df" not in st.session_state:
    st.session_state.review_df = pd.DataFrame()
if "app_metadata" not in st.session_state:
    st.session_state.app_metadata = {}
if "scrape_settings" not in st.session_state:
    st.session_state.scrape_settings = {}
if "scrape_diagnostics" not in st.session_state:
    st.session_state.scrape_diagnostics = {}


# =====================================================
# HEADER
# =====================================================

with st.container():
    header_left, header_right = st.columns([1, 4])
    with header_left:
        if LOGO_PATH.exists():
            safe_streamlit_image(LOGO_PATH)
        else:
            st.markdown("### STATCAL")
    with header_right:
        st.title(APP_NAME)
        st.subheader(APP_TITLE)
        st.caption(
            "Aplikasi Python Streamlit untuk mengambil ulasan pengguna dan balasan pengembang "
            "dari Google Play secara fleksibel berdasarkan URL aplikasi, jumlah data, metode "
            "pengurutan, serta interval tahun."
        )

st.markdown(
    f"""
    **Website:** [{WEBSITE_URL}]({WEBSITE_URL})  
    **{APP_UPDATED}**

    ---
    """
)


# =====================================================
# TABS
# =====================================================

tab_scrape, tab_preview, tab_distribution, tab_download, tab_guide = st.tabs(
    [
        "1. Scraping Settings",
        "2. Dataset Preview",
        "3. Frequency Distribution",
        "4. Download Excel",
        "5. User Guide",
    ]
)


# =====================================================
# TAB 1: SCRAPING SETTINGS
# =====================================================

with tab_scrape:
    st.subheader("Google Play Review Scraping Settings")
    st.markdown(
        '<div class="statcal-card">Masukkan URL Google Play. Aplikasi akan mengekstrak '
        'package ID secara otomatis. URL yang memiliki parameter <b>hl</b> dan <b>gl</b> '
        'juga akan digunakan sebagai nilai awal bahasa dan negara.</div>',
        unsafe_allow_html=True,
    )

    with st.form("google_play_scraping_form"):
        google_play_url = st.text_input(
            "Google Play URL or Android Package ID",
            value=DEFAULT_URL,
            help="Contoh: https://play.google.com/store/apps/details?id=com.tokopedia.tkpd&gl=ID",
        )

        try:
            parsed_default = parse_google_play_input(google_play_url)
        except Exception:
            parsed_default = {"lang": "id", "country": "id"}

        col_1, col_2, col_3 = st.columns(3)
        with col_1:
            target_count = st.number_input(
                "Target number of reviews after filtering",
                min_value=1,
                max_value=100_000,
                value=1_000,
                step=100,
            )
        with col_2:
            sort_name = st.selectbox(
                "Review sorting method",
                options=["MOST_RELEVANT", "NEWEST"],
                format_func=lambda x: "Most Relevant" if x == "MOST_RELEVANT" else "Newest",
            )
        with col_3:
            use_year_filter = st.checkbox("Use year interval filter", value=True)

        col_4, col_5, col_6, col_7 = st.columns(4)
        with col_4:
            start_year = st.number_input(
                "Start year",
                min_value=2008,
                max_value=CURRENT_YEAR,
                value=max(2008, CURRENT_YEAR - 5),
                step=1,
                disabled=not use_year_filter,
            )
        with col_5:
            end_year = st.number_input(
                "End year",
                min_value=2008,
                max_value=CURRENT_YEAR,
                value=CURRENT_YEAR,
                step=1,
                disabled=not use_year_filter,
            )
        with col_6:
            lang = st.text_input(
                "Language code (ISO 639-1)",
                value=parsed_default.get("lang", "id"),
                max_chars=5,
                help="Contoh: id atau en. Nilai en-US akan dinormalisasi menjadi en.",
            )
        with col_7:
            country = st.text_input(
                "Country code (ISO 3166-1 alpha-2)",
                value=parsed_default.get("country", "id"),
                max_chars=2,
                help="Contoh: id, us, sg, atau my.",
            )

        suggested_scan_limit = min(max(int(target_count) * 10, 2_000), 200_000)
        with st.expander("Advanced scanning settings", expanded=False):
            scan_limit = st.number_input(
                "Maximum number of reviews to scan",
                min_value=int(target_count),
                max_value=200_000,
                value=max(int(target_count), suggested_scan_limit),
                step=500,
                help=(
                    "Google Play tidak menyediakan filter tahun langsung. Aplikasi perlu memindai "
                    "ulasan lalu menerapkan filter tahun. Naikkan batas ini jika target data belum tercapai."
                ),
            )

        submitted = st.form_submit_button("🚀 Start Scraping", use_container_width=True)

    action_col_1, action_col_2 = st.columns([1, 4])
    with action_col_1:
        clear_data = st.button("Clear Current Data", use_container_width=True)

    if clear_data:
        st.session_state.review_df = pd.DataFrame()
        st.session_state.app_metadata = {}
        st.session_state.scrape_settings = {}
        st.session_state.scrape_diagnostics = {}
        st.success("Data pada sesi aplikasi telah dibersihkan.")

    if submitted:
        try:
            parsed = parse_google_play_input(google_play_url)
            normalized_lang = normalize_language_code(lang, parsed["lang"])
            normalized_country = normalize_country_code(country, parsed["country"])

            if use_year_filter and int(start_year) > int(end_year):
                raise ValueError("Start year tidak boleh lebih besar daripada end year.")

            with st.spinner("Mengambil informasi aplikasi dan ulasan dari Google Play..."):
                metadata = fetch_app_metadata(
                    parsed["app_id"], normalized_lang, normalized_country
                )
                review_df, diagnostics = scrape_reviews_cached(
                    app_id=parsed["app_id"],
                    lang=normalized_lang,
                    country=normalized_country,
                    sort_name=sort_name,
                    target_count=int(target_count),
                    use_year_filter=bool(use_year_filter),
                    start_year=int(start_year),
                    end_year=int(end_year),
                    scan_limit=int(scan_limit),
                )

            settings = {
                "Input URL": google_play_url,
                "Canonical URL": parsed["canonical_url"],
                "Language": normalized_lang,
                "Country": normalized_country,
                "Sort": sort_name,
                "Year Filter Used": bool(use_year_filter),
                "Start Year": int(start_year) if use_year_filter else "Not used",
                "End Year": int(end_year) if use_year_filter else "Not used",
                "Scraped At": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            }

            st.session_state.review_df = review_df
            st.session_state.app_metadata = metadata
            st.session_state.scrape_settings = settings
            st.session_state.scrape_diagnostics = diagnostics

            if review_df.empty:
                st.warning(
                    "Scraping selesai, tetapi tidak ada ulasan yang memenuhi pengaturan dan interval tahun. "
                    "Coba perluas rentang tahun atau tingkatkan batas maksimum pemindaian."
                )
            else:
                st.success(f"Scraping selesai. {len(review_df):,} ulasan berhasil disimpan.")

        except Exception as exc:
            st.error(f"Scraping gagal: {exc}")

    if st.session_state.app_metadata:
        metadata = st.session_state.app_metadata
        st.markdown("---")
        st.subheader("Application Information")

        info_left, info_right = st.columns([1, 4])
        with info_left:
            icon_url = metadata.get("Icon URL", "")
            if icon_url:
                st.image(icon_url, width=150)
        with info_right:
            st.markdown(f"### {metadata.get('App Name', metadata.get('App ID', 'Application'))}")
            st.write(f"**Package ID:** {metadata.get('App ID', '')}")
            st.write(f"**Developer:** {metadata.get('Developer', '')}")
            st.write(f"**Genre:** {metadata.get('Genre', '')}")

        metric_cols = st.columns(4)
        metric_cols[0].metric("Retained Reviews", f"{len(st.session_state.review_df):,}")
        metric_cols[1].metric(
            "Reviews Scanned",
            f"{st.session_state.scrape_diagnostics.get('Reviews Scanned', 0):,}",
        )
        metric_cols[2].metric("Overall Score", metadata.get("Overall Score", "-"))
        ratings_value = metadata.get("Ratings", 0)
        try:
            ratings_display = f"{int(ratings_value):,}"
        except (TypeError, ValueError):
            ratings_display = str(ratings_value or "-")
        metric_cols[3].metric("Store Ratings", ratings_display)

        st.info(st.session_state.scrape_diagnostics.get("Stop Reason", ""))


# =====================================================
# TAB 2: DATASET PREVIEW
# =====================================================

with tab_preview:
    st.subheader("Scraped Review Dataset")
    review_df = st.session_state.review_df

    if review_df.empty:
        st.info("Belum ada data. Jalankan scraping pada tab pertama.")
    else:
        metric_1, metric_2, metric_3, metric_4 = st.columns(4)
        metric_1.metric("Number of Reviews", f"{len(review_df):,}")

        score_mean = pd.to_numeric(review_df.get("score"), errors="coerce").mean()
        metric_2.metric("Average Score", f"{score_mean:.2f}" if pd.notna(score_mean) else "-")

        earliest = pd.to_datetime(review_df.get("at"), errors="coerce").min()
        latest = pd.to_datetime(review_df.get("at"), errors="coerce").max()
        metric_3.metric("Earliest Review", earliest.strftime("%Y-%m-%d") if pd.notna(earliest) else "-")
        metric_4.metric("Latest Review", latest.strftime("%Y-%m-%d") if pd.notna(latest) else "-")

        if len(review_df) >= 10:
            preview_rows = st.slider(
                "Number of rows displayed",
                min_value=10,
                max_value=min(1_000, len(review_df)),
                value=min(100, len(review_df)),
                step=10,
            )
        else:
            preview_rows = len(review_df)
        st.dataframe(
            make_arrow_safe_dataframe(review_df.head(preview_rows)),
            use_container_width=True,
            height=600,
        )

        with st.expander("Column information", expanded=False):
            column_info = pd.DataFrame(
                {
                    "Column": review_df.columns,
                    "Data Type": [str(review_df[col].dtype) for col in review_df.columns],
                    "Missing Values": [int(review_df[col].isna().sum()) for col in review_df.columns],
                }
            )
            st.dataframe(column_info, use_container_width=True)


# =====================================================
# TAB 3: FREQUENCY DISTRIBUTION
# =====================================================

with tab_distribution:
    st.subheader("Frequency and Percentage Distribution")
    review_df = st.session_state.review_df

    if review_df.empty:
        st.info("Belum ada data. Jalankan scraping pada tab pertama.")
    else:
        distributions = build_distribution_tables(review_df)

        dist_year_tab, dist_score_tab, dist_reply_tab = st.tabs(
            ["Distribution by Year", "Distribution by Score", "Developer Reply Status"]
        )

        with dist_year_tab:
            left, right = st.columns([1, 1.4])
            with left:
                st.dataframe(distributions["year"], use_container_width=True)
            with right:
                year_fig = create_bar_chart(
                    distributions["year"],
                    category_col="Year",
                    title="Frequency Distribution of Google Play Reviews by Year",
                    x_label="Year",
                )
                st.pyplot(year_fig)
                plt.close(year_fig)

        with dist_score_tab:
            left, right = st.columns([1, 1.4])
            with left:
                st.dataframe(distributions["score"], use_container_width=True)
            with right:
                score_fig = create_bar_chart(
                    distributions["score"],
                    category_col="Score",
                    title="Frequency Distribution of Google Play Reviews by Score",
                    x_label="Review Score",
                )
                st.pyplot(score_fig)
                plt.close(score_fig)

        with dist_reply_tab:
            left, right = st.columns([1, 1.4])
            with left:
                st.dataframe(distributions["reply"], use_container_width=True)
            with right:
                reply_fig = create_bar_chart(
                    distributions["reply"],
                    category_col="Reply Status",
                    title="Distribution of Developer Reply Status",
                    x_label="Reply Status",
                )
                st.pyplot(reply_fig)
                plt.close(reply_fig)


# =====================================================
# TAB 4: DOWNLOAD EXCEL
# =====================================================

with tab_download:
    st.subheader("Download Scraped Data to Excel")
    review_df = st.session_state.review_df

    if review_df.empty:
        st.info("Belum ada data untuk diunduh. Jalankan scraping pada tab pertama.")
    else:
        distributions = build_distribution_tables(review_df)
        excel_bytes = create_excel_bytes(
            review_df=review_df,
            metadata=st.session_state.app_metadata,
            settings=st.session_state.scrape_settings,
            diagnostics=st.session_state.scrape_diagnostics,
            distributions=distributions,
        )

        app_id = st.session_state.app_metadata.get("App ID", "google_play_app")
        filename = f"google_play_reviews_{app_id.replace('.', '_')}.xlsx"

        st.markdown(
            """
            File Excel berisi lima worksheet:

            1. **Metadata** — informasi aplikasi dan parameter scraping.
            2. **Review Data** — data ulasan lengkap, termasuk balasan pengembang jika tersedia.
            3. **Distribution by Year** — frekuensi dan persentase berdasarkan tahun.
            4. **Distribution by Score** — frekuensi dan persentase berdasarkan skor 1–5.
            5. **Developer Reply Status** — distribusi ulasan dengan dan tanpa balasan pengembang.
            """
        )

        st.download_button(
            label="⬇️ Download Google Play Review Data (.xlsx)",
            data=excel_bytes,
            file_name=filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )


# =====================================================
# TAB 5: USER GUIDE
# =====================================================

with tab_guide:
    st.subheader("User Guide")
    st.markdown(
        """
        ### How to use the application

        1. Copy the Google Play application URL and paste it into the first tab.
        2. Specify the target number of reviews. This target is applied **after** the year filter.
        3. Select **Most Relevant** or **Newest** as the review sorting method.
        4. Activate the year filter and specify the start and end years when needed.
        5. Run the scraping process, inspect the data and distribution tables, then download the Excel file.

        ### Important notes

        - Google Play does not provide a direct year-filter parameter. Therefore, the application first scans reviews and then filters them by year.
        - With **Newest**, the application can stop efficiently after it passes the selected starting year.
        - With **Most Relevant**, reviews are not chronological. Increase the maximum scanning limit when the requested year interval produces too few observations.
        - The number of reviews available may differ by language and country settings.
        - Large scraping requests generate many network requests and may require more memory and processing time.
        """
    )

    st.markdown("### Example URLs")
    for example_url in EXAMPLE_URLS:
        st.code(example_url, language=None)

    st.markdown(
        """
        ### Running the application locally

        ```bash
        pip install -r requirements.txt
        streamlit run main.py
        ```
        """
    )
