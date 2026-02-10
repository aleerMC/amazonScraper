import re
import os
import json
import time
import uuid
import random
from io import BytesIO
from datetime import datetime, timezone
from urllib.parse import urljoin
from typing import Optional, List, Dict

import pandas as pd
import requests
from bs4 import BeautifulSoup
import streamlit as st

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage
from PIL import Image as PILImage

from urllib3.util.retry import Retry
from requests.adapters import HTTPAdapter

# ========================= Basic config =========================

st.set_page_config(
    page_title="Amazon Top-20 Scraper",
    layout="wide",
)

USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/118.0.0.0 Safari/537.36",
]

SAVED_DIR = ".saved_searches"
os.makedirs(SAVED_DIR, exist_ok=True)

# Excel layout tuning
ITEMS_PER_ROW = 5
BLOCK_ROWS = 11           # rows per item block in Top 20 sheet
EXCEL_COL_WIDTH = 24
EXCEL_IMG_MAX_PX = 220
EXCEL_IMG_ROW_HEIGHT = 90
RANK_BG_COLOR = "C45500"  # Amazon orange
RANK_FONT_COLOR = "FFFFFF"

# Data sheet image behavior
DATA_SHEET_THUMB_MAX_PX = 110
DATA_SHEET_IMG_COL_WIDTH = 16
DATA_SHEET_IMG_ROW_HEIGHT = 70

# ========================= Small helpers =========================

def utc_now_str() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")


def _session() -> requests.Session:
    """
    One hardened session for everything:
    - retry/backoff for flaky responses (429/5xx)
    - keep-alive
    """
    s = requests.Session()

    retries = Retry(
        total=6,
        connect=6,
        read=6,
        backoff_factor=0.6,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "HEAD"],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retries, pool_connections=20, pool_maxsize=20)
    s.mount("https://", adapter)
    s.mount("http://", adapter)

    s.headers.update({
        "Accept-Language": "en-US,en;q=0.9",
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8",
        "Connection": "keep-alive",
    })
    return s


def polite_get(
    session: requests.Session,
    url: str,
    headers: Optional[dict] = None,
    timeout: int = 20,
    stream: bool = False,
):
    """
    Adds jitter + user agent rotation and uses the hardened session.
    """
    # Small jitter to avoid bursts (especially during Streamlit reruns)
    time.sleep(random.uniform(0.15, 0.65))

    h = {"User-Agent": random.choice(USER_AGENTS)}
    if headers:
        h.update(headers)

    r = session.get(url, headers=h, timeout=timeout, stream=stream)
    r.raise_for_status()
    return r


def get_soup(url: str, session: Optional[requests.Session] = None, timeout: int = 20):
    session = session or _session()
    r = polite_get(session, url, timeout=timeout, stream=False)
    txt = (r.text or "").lower()

    # Light bot-check detection: if this triggers, retries/backoff helps,
    # but you may still get blocked if running too hard.
    if "captcha" in txt or "automated access" in txt:
        raise RuntimeError("Amazon bot-check/captcha page detected")

    return BeautifulSoup(r.text, "html.parser"), r.url


# ========================= Amazon scraping =========================

ASIN_REGEXES = [
    re.compile(r"/dp/([A-Z0-9]{10})(?:[/?]|$)"),
    re.compile(r"/gp/product/([A-Z0-9]{10})(?:[/?]|$)"),
    re.compile(r"[?&]ASIN=([A-Z0-9]{10})(?:&|$)", re.IGNORECASE),
]


def extract_asin_from_url(url: str) -> Optional[str]:
    for rx in ASIN_REGEXES:
        m = rx.search(url)
        if m:
            return m.group(1)
    return None


def parse_top20_from_category_page(url: str, session: Optional[requests.Session] = None) -> List[Dict]:
    """Parse the first 20 unique ASINs from a Best Sellers page."""
    session = session or _session()
    soup, final_url = get_soup(url, session=session)
    anchors = soup.find_all("a", href=True)
    seen_asins, items = set(), []

    for a in anchors:
        href = a.get("href", "")
        asin = extract_asin_from_url(href)
        if not asin or asin in seen_asins:
            continue

        title = (a.get_text(strip=True) or "").strip()
        if not title:
            img = a.find("img", alt=True)
            if img and img.get("alt"):
                title = img["alt"].strip()
        if not title and a.get("title"):
            title = a["title"].strip()

        item_url = urljoin(final_url, href) if href.startswith("/") else href
        seen_asins.add(asin)
        items.append({"ASIN": asin, "Title": title or "", "URL": item_url})

        if len(items) >= 20:
            break

    return items


def extract_price_from_soup_amzn(soup: BeautifulSoup) -> str:
    candidate_ids = [
        "priceblock_ourprice", "priceblock_dealprice", "priceblock_saleprice",
        "priceblock_pospromoprice", "sns-base-price", "corePrice_feature_div",
        "apex_desktop", "priceToPay"
    ]
    for cid in candidate_ids:
        el = soup.find(id=cid)
        if el:
            off = el.find("span", class_="a-offscreen")
            if off and off.get_text(strip=True):
                return off.get_text(strip=True)
            txt = el.get_text(" ", strip=True)
            m = re.search(r"\$\s*\d[\d,]*(?:\.\d{2})?", txt or "")
            if m:
                return m.group(0).replace(" ", "")

    for off in soup.select("span.a-offscreen"):
        val = off.get_text(strip=True)
        if re.match(r"^\$\s*\d", val):
            return val.replace(" ", "")

    meta = soup.find("meta", attrs={"itemprop": "price"})
    if meta and meta.get("content"):
        c = meta.get("content")
        return c if c.startswith("$") else f"${c}"

    og = soup.find("meta", attrs={"property": "og:price:amount"})
    if og and og.get("content"):
        c = og.get("content")
        return c if c.startswith("$") else f"${c}"

    return ""


def extract_image_from_soup_amzn(soup: BeautifulSoup) -> str:
    og = soup.find("meta", attrs={"property": "og:image"})
    if og and og.get("content"):
        return og["content"]

    link_img = soup.find("link", rel=lambda v: v and "image_src" in v)
    if link_img and link_img.get("href"):
        return link_img.get("href")

    landing = soup.find("img", id="landingImage")
    if landing:
        for attr in ("data-old-hires", "src", "data-a-dynamic-image"):
            val = landing.get(attr)
            if val and isinstance(val, str) and val.strip():
                if attr == "data-a-dynamic-image":
                    m = re.search(r'"(https:[^"]+)"\s*:', val)
                    if m:
                        return m.group(1)
                else:
                    return val

    img = soup.select_one("#imgTagWrapperId img")
    if img:
        for attr in ("data-old-hires", "src"):
            if img.get(attr):
                return img.get(attr)

    return ""


def extract_sellthrough_from_soup_amzn(soup: BeautifulSoup) -> str:
    """Try to read the '500+ bought in past month' style text from the product page."""
    for span in soup.find_all("span"):
        txt = span.get_text(" ", strip=True)
        if not txt:
            continue
        if "bought" in txt.lower() and "past" in txt.lower():
            return " ".join(txt.split())

    for span in soup.find_all("span"):
        txt = span.get_text(" ", strip=True)
        if not txt:
            continue
        if "purchased" in txt.lower():
            return " ".join(txt.split())

    return ""


def fetch_item_details_amzn(
    item_url: str,
    session: Optional[requests.Session] = None,
    retries: int = 2,
    delay_range=(1.0, 2.2)
):
    session = session or _session()
    for attempt in range(retries + 1):
        try:
            soup, _ = get_soup(item_url, session=session, timeout=20)
            price = extract_price_from_soup_amzn(soup)
            img = extract_image_from_soup_amzn(soup)
            sell = extract_sellthrough_from_soup_amzn(soup)
            return price, img, sell
        except Exception:
            if attempt >= retries:
                return "", "", ""
            time.sleep(random.uniform(*delay_range))
    return "", "", ""


# ========================= Persistence helpers =========================

def _run_path(run_id: str) -> str:
    return os.path.join(SAVED_DIR, run_id)


def _meta_path(run_id: str) -> str:
    return os.path.join(_run_path(run_id), "meta.json")


def _data_path(run_id: str) -> str:
    return os.path.join(_run_path(run_id), "data.csv")


def list_saved_runs() -> List[Dict]:
    runs = []
    for rid in os.listdir(SAVED_DIR):
        rp = _run_path(rid)
        mp = _meta_path(rid)
        dp = _data_path(rid)
        if os.path.isdir(rp) and os.path.exists(mp) and os.path.exists(dp):
            try:
                with open(mp, "r", encoding="utf-8") as f:
                    meta = json.load(f)
                runs.append({"id": rid, **meta})
            except Exception:
                continue
    runs.sort(key=lambda r: r.get("updated_at", ""), reverse=True)
    return runs


def save_run(run_id: str, df: pd.DataFrame, meta: Dict):
    os.makedirs(_run_path(run_id), exist_ok=True)
    df.to_csv(_data_path(run_id), index=False, encoding="utf-8")
    meta["updated_at"] = utc_now_str()
    with open(_meta_path(run_id), "w", encoding="utf-8") as f:
        json.dump(meta, f, indent=2)


def load_run(run_id: str):
    df = pd.read_csv(_data_path(run_id), dtype=str).fillna("")
    with open(_meta_path(run_id), "r", encoding="utf-8") as f:
        meta = json.load(f)
    if "Rank" in df.columns:
        with pd.option_context("mode.chained_assignment", None):
            df["Rank"] = pd.to_numeric(df["Rank"], errors="coerce").fillna(0).astype(int)
    return df, meta


# ========================= Session state init =========================

if "results" not in st.session_state:
    st.session_state.results = None
if "current_run_id" not in st.session_state:
    st.session_state.current_run_id = None
if "current_meta" not in st.session_state:
    st.session_state.current_meta = None
if "autosave" not in st.session_state:
    st.session_state.autosave = True
if "view_mode" not in st.session_state:
    st.session_state.view_mode = "Grid"  # Grid | List | Compact


def maybe_autosave():
    if st.session_state.autosave and st.session_state.current_run_id and st.session_state.results is not None:
        save_run(st.session_state.current_run_id, st.session_state.results, st.session_state.current_meta)


# ========================= Cached image fetch =========================

@st.cache_data(show_spinner=False, ttl=60 * 60)
def fetch_image_bytes(url: str, referer: str = "") -> Optional[bytes]:
    """
    Fetch image bytes with retries/backoff and mild jitter.
    Cached so Streamlit reruns don't re-download everything.
    """
    if not url:
        return None
    s = _session()
    extra = {}
    if referer:
        extra["Referer"] = referer

    try:
        r = polite_get(s, url, headers=extra, timeout=15, stream=True)
        ctype = (r.headers.get("Content-Type") or "").lower()
        if "image" not in ctype:
            return None
        data = r.content
        if not data or len(data) < 2000:
            return None
        return data
    except Exception:
        return None


@st.cache_data(show_spinner=False, ttl=60 * 60 * 6)
def make_thumbnail_png_bytes(url: str, referer: str = "", max_px: int = 220) -> Optional[bytes]:
    """
    Fetch image and convert to PNG thumbnail bytes.
    """
    raw = fetch_image_bytes(url, referer=referer)
    if not raw:
        return None
    try:
        img = PILImage.open(BytesIO(raw)).convert("RGBA")
        img.thumbnail((max_px, max_px), PILImage.LANCZOS)
        buff = BytesIO()
        img.save(buff, format="PNG")
        return buff.getvalue()
    except Exception:
        return None


# ========================= Sidebar: Saved searches + settings =========================

with st.sidebar:
    st.header("Saved Searches")

    saved_runs = list_saved_runs()
    if saved_runs:
        labels = [f"{r['name']}  —  {r.get('updated_at','')}" for r in saved_runs]
        idx = st.selectbox(
            "Select saved search",
            options=list(range(len(saved_runs))),
            format_func=lambda i: labels[i],
        )
        sel = saved_runs[idx]

        c1, c2, c3 = st.columns([1, 1, 1])
        with c1:
            if st.button("Load"):
                df, meta = load_run(sel["id"])
                st.session_state.results = df
                st.session_state.current_run_id = sel["id"]
                st.session_state.current_meta = meta
                st.success(f"Loaded: {meta.get('name')}")
        with c2:
            if st.button("Save", disabled=(st.session_state.results is None)):
                if st.session_state.current_run_id and st.session_state.results is not None:
                    save_run(st.session_state.current_run_id, st.session_state.results, st.session_state.current_meta)
                    st.success("Saved.")
        with c3:
            if st.button("Delete"):
                import shutil
                try:
                    shutil.rmtree(_run_path(sel["id"]), ignore_errors=True)
                    st.warning("Deleted. Refreshing list…")
                    st.experimental_rerun()
                except Exception as e:
                    st.error(f"Delete failed: {e}")
    else:
        st.caption("No saved searches yet.")

    st.markdown("---")
    st.subheader("Settings")
    st.session_state.autosave = st.checkbox("Autosave edits", value=st.session_state.autosave)

    st.markdown("---")
    st.subheader("Web View")
    load_images_in_web = st.checkbox("Load images in web view", value=False)


# ========================= Top bar controls =========================

st.title("Amazon Top-20 Scraper → Excel (with MC columns)")

tb1, tb2, tb3, tb4 = st.columns([1.2, 1.2, 2, 1.8])
with tb1:
    fetch_btn = st.button("Fetch Top 20", type="primary")
with tb2:
    export_placeholder = st.empty()
with tb3:
    st.session_state.view_mode = st.radio(
        "View",
        options=["Grid", "List", "Compact"],
        horizontal=True,
    )
with tb4:
    st.caption("Grid/List views are Amazon-only; MC fields live in Excel export.")

# Inputs (below bar)
c_in1, c_in2 = st.columns([3, 2])
with c_in1:
    amz_url = st.text_input(
        "Amazon Best Sellers URL",
        placeholder="https://www.amazon.com/gp/bestsellers/pc/17441247011/…",
    )
with c_in2:
    category_desc = st.text_input(
        "Category name (for your reference)",
        placeholder="e.g., Single Board Computers",
    )

# ========================= Fetch handler =========================

if fetch_btn:
    if not amz_url.strip():
        st.error("Please enter a valid Amazon Best Sellers URL.")
    else:
        session = _session()
        st.info("Fetching top 20 items from Amazon...")
        try:
            items = parse_top20_from_category_page(amz_url.strip(), session=session)
        except Exception as e:
            st.error(f"Failed to fetch category page: {e}")
            items = []

        out_rows = []
        ts = utc_now_str()
        total = len(items)
        progress = st.progress(0) if total else None
        status = st.empty()

        for idx, it in enumerate(items):
            rank = idx + 1
            status.write(f"Scraping {rank} of {total}…")
            price, img, sell = fetch_item_details_amzn(it.get("URL", ""), session=session)

            out_rows.append({
                "ImageURL": img,
                "Rank": rank,
                "Title": it.get("Title", ""),
                "SellThrough": sell,
                "ASIN": it.get("ASIN", ""),
                "AmazonURL": it.get("URL", ""),
                "AmazonPrice": price,

                # MC / internal fields
                "MCSKU": "",
                "MCTitle": "",
                "MCRetail": "",
                "FileRetail": "",
                "TempPrice": "",
                "TempPriceEnd": "",
                "MCCost": "",
                "Avg1_4": "",
                "AttrMatch": "",
                "Notes": "",

                "FetchedAt": ts,
                "CategoryDesc": category_desc.strip(),
                "AmazonBestURL": amz_url.strip(),
            })

            if progress:
                progress.progress(int(((idx + 1) / max(total, 1)) * 100))

            # main throttle (HTML scrape)
            time.sleep(random.uniform(1.0, 2.2))

        if progress:
            progress.empty()
        status.success(f"Top 20 fetched!")

        cols = [
            "ImageURL", "Rank", "Title", "SellThrough", "ASIN", "AmazonURL", "AmazonPrice",
            "MCSKU", "MCTitle", "MCRetail", "FileRetail", "TempPrice", "TempPriceEnd",
            "MCCost", "Avg1_4", "AttrMatch", "Notes",
            "FetchedAt", "CategoryDesc", "AmazonBestURL",
        ]
        st.session_state.results = pd.DataFrame(out_rows, columns=cols)
        st.session_state.current_run_id = None
        st.session_state.current_meta = None

# ========================= Web view =========================

if st.session_state.results is not None and not st.session_state.results.empty:
    df = st.session_state.results.copy()
    meta = st.session_state.current_meta or {
        "name": df.iloc[0].get("CategoryDesc") or "Top 20",
        "fetched_at": df.iloc[0].get("FetchedAt"),
        "amazon_url": df.iloc[0].get("AmazonBestURL"),
    }

    head_cols = st.columns([3, 2, 2])
    with head_cols[0]:
        st.subheader(meta.get("name", "Top 20"))
    with head_cols[1]:
        st.caption(f"Pulled at: {meta.get('fetched_at', '')}")
    with head_cols[2]:
        if meta.get("amazon_url"):
            st.caption(f"[Source Best Sellers page]({meta['amazon_url']})")

    st.markdown("""
        <style>
        .tight p { margin: 0.1rem 0 !important; }
        .tiny { font-size: 0.85rem; color: #6b7280; }
        .price { font-weight: 600; }
        .card {
            background-color: #ffffff;
            border-radius: 0.5rem;
            padding: 0.6rem;
            border: 1px solid #e5e7eb;
        }
        </style>
    """, unsafe_allow_html=True)

    mode = st.session_state.view_mode

    if mode == "List":
        for _, row in df.iterrows():
            c1, c2 = st.columns([1, 4])
            with c1:
                if load_images_in_web and row.get("ImageURL"):
                    img_bytes = fetch_image_bytes(row["ImageURL"], referer=row.get("AmazonURL", ""))
                    if img_bytes:
                        st.image(img_bytes, width=90)
                    else:
                        st.write("—")
                else:
                    st.write("—")
            with c2:
                st.markdown(
                    f"<div class='card'>"
                    f"<b>#{int(row['Rank'])}</b> — {row['Title'] or '(no title)'}<br>"
                    f"<span class='price'>{row['AmazonPrice'] or ''}</span>"
                    f"{('<br><span class=\"tiny\">' + row['SellThrough'] + '</span>') if row.get('SellThrough') else ''}<br>"
                    f"<span class='tiny'>ASIN: {row['ASIN']}</span>"
                    f"</div>",
                    unsafe_allow_html=True,
                )
                if row.get("AmazonURL"):
                    st.markdown(f"[Amazon link]({row['AmazonURL']})")
            st.markdown("---")

    elif mode == "Compact":
        st.dataframe(
            df[["Rank", "Title", "SellThrough", "AmazonPrice", "ASIN", "AmazonURL"]],
            use_container_width=True,
        )

    else:  # Grid
        cols_per_row = 4
        rows = []
        for i in range(0, len(df), cols_per_row):
            rows.append(df.iloc[i:i + cols_per_row])

        for chunk in rows:
            c_list = st.columns(cols_per_row)
            for col_idx, (_, row) in enumerate(chunk.iterrows()):
                with c_list[col_idx]:
                    st.markdown("<div class='card'>", unsafe_allow_html=True)
                    if load_images_in_web and row.get("ImageURL"):
                        img_bytes = fetch_image_bytes(row["ImageURL"], referer=row.get("AmazonURL", ""))
                        if img_bytes:
                            st.image(img_bytes, width=120)
                        else:
                            st.write("—")
                    else:
                        st.write("—")

                    st.markdown(
                        f"<div class='tight'><b>#{int(row['Rank'])}</b><br>"
                        f"{row['Title'] or '(no title)'}<br>"
                        f"<span class='price'>{row['AmazonPrice'] or ''}</span>"
                        f"{('<br><span class=\"tiny\">' + row['SellThrough'] + '</span>') if row.get('SellThrough') else ''}<br>"
                        f"<span class='tiny'>ASIN: {row['ASIN']}</span></div>",
                        unsafe_allow_html=True,
                    )
                    if row.get("AmazonURL"):
                        st.markdown(f"[Amazon link]({row['AmazonURL']})")
                    st.markdown("</div>", unsafe_allow_html=True)

    # ========================= Excel export builder =========================

    def _set_image_edit_as_onecell(xl_img: XLImage):
        """
        Best-effort: make image behave like it is 'in the cell':
        - move/size with cells (editAs='oneCell' or 'twoCell' depending on openpyxl internals)
        This is not Excel's native "Image in Cell" feature (not supported by openpyxl),
        but it gets the practical behavior you want.
        """
        try:
            # openpyxl keeps drawing settings on internal objects
            if hasattr(xl_img, "_drawing") and hasattr(xl_img._drawing, "editAs"):
                xl_img._drawing.editAs = "oneCell"
        except Exception:
            pass

    def build_xlsx_two_sheets(df_in: pd.DataFrame) -> bytes:
        wb = Workbook()
        ws_top = wb.active
        ws_top.title = "Top 20"
        ws_data = wb.create_sheet("Data")

        # ---- Data sheet columns (MC-first, plus your new columns) ----
        cols = [
            "Image",  # embedded thumbnail (not a URL)
            "MCSKU", "MCTitle",
            "MCRetail", "FileRetail", "TempPrice", "TempPriceEnd",
            "MCCost", "Avg1_4",
            "AttrMatch", "Notes",
            "Rank", "Title", "SellThrough", "ASIN", "AmazonURL",
            "ImageURL", "AmazonPrice",
            "FetchedAt", "CategoryDesc", "AmazonBestURL",
        ]

        col_index = {name: i + 1 for i, name in enumerate(cols)}  # 1-based

        # header row
        for j, c in enumerate(cols, start=1):
            ws_data.cell(row=1, column=j, value=c)

        top20 = df_in.head(20).reset_index(drop=True)

        # Write Data rows (values first)
        for i, r in top20.iterrows():
            data_row = 2 + i
            values_map = {
                "MCSKU": r.get("MCSKU", ""),
                "MCTitle": r.get("MCTitle", ""),
                "MCRetail": r.get("MCRetail", ""),
                "FileRetail": r.get("FileRetail", ""),
                "TempPrice": r.get("TempPrice", ""),
                "TempPriceEnd": r.get("TempPriceEnd", ""),
                "MCCost": r.get("MCCost", ""),
                "Avg1_4": r.get("Avg1_4", ""),
                "AttrMatch": r.get("AttrMatch", ""),
                "Notes": r.get("Notes", ""),
                "Rank": int(r.get("Rank", i + 1)),
                "Title": r.get("Title", ""),
                "SellThrough": r.get("SellThrough", ""),
                "ASIN": r.get("ASIN", ""),
                "AmazonURL": r.get("AmazonURL", ""),
                "ImageURL": r.get("ImageURL", ""),
                "AmazonPrice": r.get("AmazonPrice", ""),
                "FetchedAt": r.get("FetchedAt", ""),
                "CategoryDesc": r.get("CategoryDesc", ""),
                "AmazonBestURL": r.get("AmazonBestURL", ""),
            }

            # Leave "Image" blank for now; we'll embed thumbnail after row sizing
            for key, val in values_map.items():
                ws_data.cell(row=data_row, column=col_index[key], value=val)

        # ---- Data sheet widths ----
        ws_data.column_dimensions[get_column_letter(col_index["Image"])].width = DATA_SHEET_IMG_COL_WIDTH

        widths = {
            "MCSKU": 14,
            "MCTitle": 40,
            "MCRetail": 12,
            "FileRetail": 12,
            "TempPrice": 12,
            "TempPriceEnd": 14,
            "MCCost": 12,
            "Avg1_4": 12,
            "AttrMatch": 24,
            "Notes": 24,
            "Rank": 6,
            "Title": 40,
            "SellThrough": 18,
            "ASIN": 14,
            "AmazonURL": 30,
            "ImageURL": 30,
            "AmazonPrice": 12,
            "FetchedAt": 20,
            "CategoryDesc": 24,
            "AmazonBestURL": 32,
        }
        for k, w in widths.items():
            ws_data.column_dimensions[get_column_letter(col_index[k])].width = w

        ws_data.freeze_panes = "A2"

        # Set row heights for image thumbnails in Data sheet
        for i in range(len(top20)):
            r = 2 + i
            ws_data.row_dimensions[r].height = DATA_SHEET_IMG_ROW_HEIGHT

        # Embed thumbnails into Data sheet "Image" column
        for i in range(len(top20)):
            data_row = 2 + i
            img_url = ws_data.cell(row=data_row, column=col_index["ImageURL"]).value or ""
            amazon_url = ws_data.cell(row=data_row, column=col_index["AmazonURL"]).value or ""

            thumb_bytes = make_thumbnail_png_bytes(img_url, referer=amazon_url, max_px=DATA_SHEET_THUMB_MAX_PX)
            if not thumb_bytes:
                continue

            xl_img = XLImage(BytesIO(thumb_bytes))
            cell_addr = f"{get_column_letter(col_index['Image'])}{data_row}"
            xl_img.anchor = cell_addr
            _set_image_edit_as_onecell(xl_img)
            ws_data.add_image(xl_img)

        # ---- Top 20 layout ----
        left_wrap = Alignment(horizontal="left", vertical="top", wrap_text=True)
        left_mid = Alignment(horizontal="left", vertical="center", wrap_text=True)
        center_mid = Alignment(horizontal="center", vertical="center", wrap_text=True)
        bold = Font(bold=True)
        thin = Side(style="thin", color="DDDDDD")
        box = Border(left=thin, right=thin, top=thin, bottom=thin)

        rank_fill = PatternFill("solid", fgColor=RANK_BG_COLOR)
        rank_font = Font(bold=True, color=RANK_FONT_COLOR)

        for c in range(1, ITEMS_PER_ROW + 1):
            ws_top.column_dimensions[get_column_letter(c)].width = EXCEL_COL_WIDTH

        # Helper to reference Data sheet cells by column name
        def DREF(col_name: str, data_row: int) -> str:
            col_idx = col_index[col_name]
            return f"Data!{get_column_letter(col_idx)}{data_row}"

        # Place the 20 cards
        for idx in range(len(top20)):
            group = idx // ITEMS_PER_ROW
            col = 1 + (idx % ITEMS_PER_ROW)
            base = 1 + group * BLOCK_ROWS
            data_row = 2 + idx

            img_url = ws_data.cell(row=data_row, column=col_index["ImageURL"]).value or ""
            amazon_url = ws_data.cell(row=data_row, column=col_index["AmazonURL"]).value or ""

            # image bytes
            img_bytes = make_thumbnail_png_bytes(img_url, referer=amazon_url, max_px=EXCEL_IMG_MAX_PX)
            if img_bytes:
                xl_img = XLImage(BytesIO(img_bytes))
                xl_img.anchor = f"{get_column_letter(col)}{base}"
                _set_image_edit_as_onecell(xl_img)
                ws_top.add_image(xl_img)

            # image row "cell" (hyperlink on the cell)
            cell = ws_top.cell(row=base, column=col, value="")
            if amazon_url:
                cell.hyperlink = amazon_url
            cell.alignment = center_mid
            cell.border = box
            ws_top.row_dimensions[base].height = EXCEL_IMG_ROW_HEIGHT

            # Rank row
            c = ws_top.cell(
                row=base + 1,
                column=col,
                value=f'= "Rank: #" & {DREF("Rank", data_row)}',
            )
            c.alignment = center_mid
            c.font = rank_font
            c.border = box
            c.fill = rank_fill

            # Title
            c = ws_top.cell(
                row=base + 2,
                column=col,
                value=f"= {DREF('Title', data_row)}",
            )
            c.alignment = left_wrap
            c.border = box

            # Amazon price
            c = ws_top.cell(
                row=base + 3,
                column=col,
                value=f'= "Price: " & {DREF("AmazonPrice", data_row)}',
            )
            c.alignment = left_mid
            c.font = bold
            c.border = box

            # Sell-through
            c = ws_top.cell(
                row=base + 4,
                column=col,
                value=f'= "Sold: " & {DREF("SellThrough", data_row)}',
            )
            c.alignment = left_mid
            c.border = box

            # MC SKU
            c = ws_top.cell(
                row=base + 5,
                column=col,
                value=f'= "MC SKU: " & {DREF("MCSKU", data_row)}',
            )
            c.alignment = left_mid
            c.border = box

            # MC Retail
            c = ws_top.cell(
                row=base + 6,
                column=col,
                value=f'= "MC Retail: " & {DREF("MCRetail", data_row)}',
            )
            c.alignment = left_mid
            c.border = box

            # MC Cost
            c = ws_top.cell(
                row=base + 7,
                column=col,
                value=f'= "MC Cost: " & {DREF("MCCost", data_row)}',
            )
            c.alignment = left_mid
            c.border = box

            # 1-4 Avg
            c = ws_top.cell(
                row=base + 8,
                column=col,
                value=f'= "1-4 Avg: " & {DREF("Avg1_4", data_row)}',
            )
            c.alignment = left_mid
            c.border = box

            # Attributes
            c = ws_top.cell(
                row=base + 9,
                column=col,
                value=f'= "Attributes: " & {DREF("AttrMatch", data_row)}',
            )
            c.alignment = left_wrap
            c.border = box

            # Notes
            c = ws_top.cell(
                row=base + 10,
                column=col,
                value=f'= "Notes: " & {DREF("Notes", data_row)}',
            )
            c.alignment = left_wrap
            c.border = box

        ws_top.freeze_panes = None

        bio = BytesIO()
        wb.save(bio)
        bio.seek(0)
        return bio.read()

    # ---- Export button ----
    export_placeholder.download_button(
        "Download Excel",
        data=build_xlsx_two_sheets(df),
        file_name=f"{(meta.get('name') or 'Top20').replace(' ', '_')}_Top20.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

    maybe_autosave()
else:
    st.info("Enter a Best Sellers URL, click **Fetch Top 20**, then you can download Excel.")
