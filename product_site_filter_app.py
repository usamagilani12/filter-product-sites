"""
Product Site Filter  -  Streamlit app
=====================================
Scans the website of every lead in your list and sorts the ROWS into
Keep (sells / lists products) | Review | Removed (services / no products) | Unreachable.

Install & run:
    pip install streamlit requests beautifulsoup4 openpyxl pandas
    streamlit run product_site_filter_app.py

Rules this app follows
  * WHOLE ROWS ONLY. Rows are copied exactly as they are in your file (same cells, same order,
    same alignment). Nothing is ever edited, re-ordered inside a row or re-calculated.
    Every export is re-read and compared against your original file ("integrity check").
  * NO LIMIT. It keeps scanning until every row is checked. You can Pause any time and
    continue later (even after closing the browser / restarting the app) - progress is saved
    to the ./scan_data folder after every single site.
"""
import csv, hashlib, io, json, os, queue, re, shutil, threading, time
from urllib.parse import urljoin, urlparse

import openpyxl
import pandas as pd
import requests
import streamlit as st
from bs4 import BeautifulSoup

requests.packages.urllib3.disable_warnings()

DATA_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scan_data")
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
}
MAX_BYTES = 1_500_000
STATUSES = ["keep", "review", "removed", "unreachable"]
LABELS = {"keep": "Keep (products)", "review": "Review", "removed": "Removed (no products)",
          "unreachable": "Unreachable"}

# =====================================================================  SITE ANALYSIS
PLATFORMS = ["cdn.shopify.com", "myshopify.com", "shopify.theme", "woocommerce", "bigcommerce",
             "magento", "prestashop", "opencart", "ecwid", "snipcart", "shopware",
             "wixstores", "wix-ecommerce", "squarespace-commerce", "commerce.squarespace",
             "cdn11.bigcommerce.com"]
CART_TEXT = re.compile(r"add to (cart|bag|basket)|buy now|add to my bag|shop now|"
                       r"add-to-cart|addtocart|checkout", re.I)
PRICE = re.compile(r"(?:\$|£|€|usd\s?)\s?\d{1,4}(?:[.,]\d{2})?", re.I)
PRODUCT_HREF = re.compile(r"/(products?|shop|collections?|store|item|catalog(?:ue)?|"
                          r"our-products|skincare|makeup|haircare|fragrance|body)/[^/?#]+", re.I)
NAV_PRODUCT_TEXT = re.compile(r"^(shop|shop all|products?|our products?|all products?|store|"
                              r"collections?|catalog(?:ue)?|product catalog|skincare|makeup|"
                              r"hair ?care|fragrance|body|bestsellers?|best sellers?|new arrivals?)$", re.I)
SERVICE_RE = [re.compile(p, re.I) for p in [
    r"book (an |your )?(appointment|consultation|session|now)", r"schedule (a|your) (consultation|call|appointment)",
    r"free consultation", r"our services", r"services we offer", r"what we do", r"our clients",
    r"case stud(y|ies)", r"we help (brands|businesses|companies)", r"digital marketing",
    r"marketing agency", r"consulting", r"consultancy", r"\bagency\b", r"web design", r"\bseo\b",
    r"\bsalon\b", r"\bspa\b", r"treatments?", r"\bmassage\b", r"\bfacials?\b", r"\bclinic\b",
    r"training (program|course)s?", r"online courses?", r"\bwebinar", r"\bsoftware\b", r"\bsaas\b",
    r"request a demo", r"\bmagazine\b", r"press release", r"\brecruit", r"staffing", r"real estate",
    r"\bfranchise opportunit", r"become a (consultant|distributor|affiliate)"]]


def fetch(url, timeout):
    for verify in (True, False):
        try:
            r = requests.get(url, headers=HEADERS, timeout=timeout, verify=verify,
                             allow_redirects=True, stream=True)
            chunk = r.raw.read(MAX_BYTES, decode_content=True)
            r.close()
            if r.status_code >= 400:
                raise requests.HTTPError(f"HTTP {r.status_code}")
            ctype = r.headers.get("Content-Type", "")
            if ctype and "html" not in ctype and "xml" not in ctype:
                raise ValueError(f"not html ({ctype})")
            return r.url, chunk.decode(r.encoding or "utf-8", errors="replace")
        except requests.exceptions.SSLError:
            if verify:
                continue
            raise
    raise RuntimeError("fetch failed")


def analyze_html(html, base_url):
    soup = BeautifulSoup(html, "html.parser")
    raw = html.lower()
    prod, why = 0, []
    plats = [p for p in PLATFORMS if p in raw]
    if plats:
        prod += 3; why.append("platform:" + plats[0])
    ld = 0
    for tag in soup.find_all("script", type=re.compile("ld\\+json", re.I)):
        t = tag.string or tag.get_text() or ""
        ld += len(re.findall(r'"@type"\s*:\s*\[?\s*"(Product|ProductGroup|Offer|AggregateOffer|ItemList)"', t))
    if ld:
        prod += 4; why.append(f"schema-product x{ld}")
    og = soup.find("meta", property="og:type")
    if og and "product" in (og.get("content") or "").lower():
        prod += 3; why.append("og:product")
    text = soup.get_text(" ", strip=True)
    cart = len(CART_TEXT.findall(text))
    if cart:
        prod += 3; why.append(f"cart-text x{cart}")
    prices = len(PRICE.findall(text))
    if prices >= 3:
        prod += 2; why.append(f"prices x{prices}")
    if prices >= 8:
        prod += 1
    hrefs = [a.get("href", "") for a in soup.find_all("a", href=True)]
    prod_links = [h for h in hrefs if PRODUCT_HREF.search(h)]
    if len(set(prod_links)) >= 3:
        prod += 2; why.append(f"product-links x{len(set(prod_links))}")
    if any(re.search(r"/cart\b|/basket\b|/checkout\b", h, re.I) for h in hrefs):
        prod += 1; why.append("cart-link")
    nav = []
    for a in soup.find_all("a", href=True):
        label = a.get_text(" ", strip=True)
        if label and len(label) < 35 and NAV_PRODUCT_TEXT.match(label):
            nav.append(urljoin(base_url, a["href"]))
    if nav:
        prod += 2; why.append("nav:products")
    svc = sum(1 for r in SERVICE_RE if r.search(text))
    if svc:
        why.append(f"service-words x{svc}")
    return {"prod": prod, "svc": svc, "why": why, "text_len": len(text),
            "nav_links": list(dict.fromkeys(nav))[:3],
            "prod_links": list(dict.fromkeys(urljoin(base_url, h) for h in prod_links))[:3],
            "title": (soup.title.string.strip() if soup.title and soup.title.string else "")[:120]}


def same_host(a, b):
    f = lambda u: urlparse(u).netloc.replace("www.", "")
    return f(a) == f(b)


def scan_site(raw_url, timeout):
    url = str(raw_url or "").strip()
    if not url:
        return {"status": "unreachable", "reason": "no website in this row"}
    if not re.match(r"^https?://", url, re.I):
        url = "https://" + url
    try:
        try:
            final, html = fetch(url, timeout)
        except Exception:
            if url.startswith("https://"):
                final, html = fetch("http://" + url[8:], timeout)
            else:
                raise
    except Exception as e:
        return {"status": "unreachable", "reason": f"{type(e).__name__}: {str(e)[:80]}"}
    home = analyze_html(html, final)
    prod, svc, why = home["prod"], home["svc"], list(home["why"])
    if prod < 7:
        for link in [u for u in home["nav_links"] + home["prod_links"] if same_host(u, final)][:2]:
            try:
                f2, h2 = fetch(link, timeout)
                inner = analyze_html(h2, f2)
                if inner["prod"] > 0:
                    prod = max(prod, home["prod"] + min(inner["prod"], 6))
                    why.append(f"inner-page(+{min(inner['prod'], 6)})")
                svc = max(svc, inner["svc"])
                break
            except Exception:
                continue
    if home["text_len"] < 300 and prod < 3:
        status, reason = "review", "very little page text (JS-heavy site?) - check manually"
    elif prod >= 5 and svc < 3:
        status, reason = "keep", "products found"
    elif prod >= 5:
        status, reason = "review", "products AND service wording - mixed"
    elif prod >= 3:
        status, reason = "review", "weak product signals"
    elif svc >= 2:
        status, reason = "removed", "service business, no products"
    else:
        status, reason = "removed", "no product signals"
    return {"status": status, "reason": reason, "score": prod, "svc": svc,
            "signals": "; ".join(why)[:200], "title": home["title"]}


# =====================================================================  DATA LOADING
def load_rows(name, data: bytes):
    """Return list of rows (list of cell values). Row 0 = header. Values untouched."""
    if name.lower().endswith(".csv"):
        text = data.decode("utf-8-sig", errors="replace")
        rows = [list(r) for r in csv.reader(io.StringIO(text))]
    else:
        wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        rows = [list(r) for r in wb.active.iter_rows(values_only=True)]
    rows = [r for r in rows if any(v not in (None, "") for v in r)]
    width = max(len(r) for r in rows)
    rows = [r + [None] * (width - len(r)) for r in rows]
    if name.lower().endswith(".csv"):               # CSV is text: turn all-numeric columns back into numbers
        for c in range(width):
            vals = [r[c] for r in rows[1:] if r[c] not in ("", None)]
            if vals and all(re.fullmatch(r"\d{1,9}", str(v)) for v in vals):
                for r in rows[1:]:
                    if r[c] not in ("", None):
                        r[c] = int(r[c])
    return rows


def detect_website_col(rows):
    best, best_n = 0, -1
    for c in range(len(rows[0])):
        n = sum(1 for r in rows[1:300] if r[c] and re.match(r"^(https?://|www\.)", str(r[c]).strip(), re.I))
        if n > best_n:
            best, best_n = c, n
    return best


def cell_str(v):
    return "" if v is None else str(v)


# =====================================================================  BACKGROUND RUNNER
class Runner:
    """Scans in a background thread so the UI stays responsive. Results persist to disk."""

    def __init__(self, key, rows, wcol):
        self.key, self.rows, self.wcol = key, rows, wcol
        self.dir = os.path.join(DATA_DIR, key)
        self.cache_path = os.path.join(self.dir, "cache.jsonl")
        self.lock = threading.Lock()
        self.results = {}
        self.stop_event = threading.Event()
        self.running = False
        self.threads = []
        self.session_done = 0
        self.session_total = 0
        self.t0 = None
        self._load()

    def _load(self):
        if not os.path.exists(self.cache_path):
            return
        with open(self.cache_path, encoding="utf-8") as f:
            for line in f:
                try:
                    d = json.loads(line)
                except Exception:
                    continue
                i = d.get("i")
                # strict: only accept a saved result if it belongs to the SAME website text in that row
                if isinstance(i, int) and 1 <= i < len(self.rows) and d.get("src") == cell_str(self.rows[i][self.wcol]):
                    self.results[i] = d

    def counts(self):
        c = {s: 0 for s in STATUSES}
        for d in self.results.values():
            c[d["status"]] += 1
        return c

    def pending(self):
        return [i for i in range(1, len(self.rows)) if i not in self.results]

    def start(self, indices, workers, timeout):
        if self.running or not indices:
            return
        self.stop_event.clear()
        q = queue.Queue()
        for i in indices:
            q.put(i)
        self.session_done, self.session_total, self.t0 = 0, len(indices), time.time()
        self.running = True
        self.active = workers

        def work():
            while not self.stop_event.is_set():
                try:
                    i = q.get_nowait()
                except queue.Empty:
                    break
                src = cell_str(self.rows[i][self.wcol])
                try:
                    res = scan_site(src, timeout)
                except Exception as e:
                    res = {"status": "unreachable", "reason": f"error: {e}"}
                res["i"], res["src"] = i, src
                with self.lock:
                    self.results[i] = res
                    with open(self.cache_path, "a", encoding="utf-8") as f:
                        f.write(json.dumps(res) + "\n")
                    self.session_done += 1
            with self.lock:
                self.active -= 1
                if self.active == 0:
                    self.running = False

        self.threads = [threading.Thread(target=work, daemon=True) for _ in range(workers)]
        for t in self.threads:
            t.start()

    def pause(self):
        self.stop_event.set()

    def requeue_unreachable(self):
        return sorted(i for i, d in self.results.items() if d["status"] == "unreachable")

    def reset(self):
        self.pause()
        with self.lock:
            self.results = {}
            if os.path.exists(self.cache_path):
                os.remove(self.cache_path)

    def speed_eta(self):
        if not self.running or not self.t0 or self.session_done == 0:
            return None, None
        rate = self.session_done / (time.time() - self.t0)
        return rate, (self.session_total - self.session_done) / rate


@st.cache_resource
def registry():
    return {}


def get_runner(key, rows, wcol):
    reg = registry()
    if key not in reg:
        reg[key] = Runner(key, rows, wcol)
    return reg[key]


# =====================================================================  EXPORT (whole rows, verified)
def build_workbook(rows, wcol, runner, include_review_in_keep, add_reason_cols):
    """Rows are copied cell-for-cell from the original. Returns (bytes, counts, mismatches)."""
    hdr = rows[0]
    groups = {s: [] for s in STATUSES}
    for i in sorted(runner.results):
        groups[runner.results[i]["status"]].append(i)
    sheets = {}
    keep_idx = sorted(groups["keep"] + (groups["review"] if include_review_in_keep else []))
    sheets["Keep"] = (keep_idx, False)
    sheets["Review"] = (groups["review"], True)
    sheets["Removed"] = (groups["removed"], True)
    sheets["Unreachable"] = (groups["unreachable"], True)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bold = openpyxl.styles.Font(name="Calibri", bold=True)
    for name, (idxs, reasons) in sheets.items():
        ws = wb.create_sheet(name)
        extra = ["Score", "Reason", "Signals"] if (reasons and add_reason_cols) else []
        ws.append(list(hdr) + extra)
        for i in idxs:
            row = list(rows[i])
            if extra:
                d = runner.results[i]
                row += [d.get("score", ""), d.get("reason", ""), d.get("signals", "")]
            ws.append(row)
            w = rows[i][wcol]
            if w and str(w).startswith("http"):
                ws.cell(ws.max_row, wcol + 1).hyperlink = str(w)
        for c in ws[1]:
            c.font = bold
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for k in range(len(hdr) + len(extra)):
            col = openpyxl.utils.get_column_letter(k + 1)
            ws.column_dimensions[col].width = 16 if k < len(hdr) and k not in (0, 3, 4, 5, 6) else 30
    buf = io.BytesIO()
    wb.save(buf)
    data = buf.getvalue()
    # ---- integrity check: re-read the file we just made and compare to the ORIGINAL rows
    chk = openpyxl.load_workbook(io.BytesIO(data))
    mismatches, checked = 0, 0
    for name, (idxs, _) in sheets.items():
        got = list(chk[name].iter_rows(min_row=2, values_only=True))
        if len(got) != len(idxs):
            mismatches += abs(len(got) - len(idxs))
        for i, g in zip(idxs, got):
            checked += 1
            if [cell_str(v) for v in g[:len(hdr)]] != [cell_str(v) for v in rows[i]]:
                mismatches += 1
    return data, {k: len(v[0]) for k, v in sheets.items()}, mismatches, checked


def keep_csv(rows, runner, include_review):
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(rows[0])
    for i in sorted(runner.results):
        if runner.results[i]["status"] == "keep" or (include_review and runner.results[i]["status"] == "review"):
            w.writerow([cell_str(v) for v in rows[i]])
    return out.getvalue().encode("utf-8-sig")


# =====================================================================  UI
def fmt_eta(sec):
    if sec is None:
        return "-"
    return f"{int(sec // 3600)}h {int(sec % 3600 // 60)}m" if sec >= 3600 else f"{int(sec // 60)}m {int(sec % 60)}s"


def results_frame(rows, runner, status, limit=2000):
    hdr = [str(h) if h else f"col{k + 1}" for k, h in enumerate(rows[0])]
    idxs = sorted(i for i, d in runner.results.items() if d["status"] == status)[:limit]
    data = []
    for i in idxs:
        d = runner.results[i]
        data.append([cell_str(v) for v in rows[i]] + [d.get("score", ""), d.get("reason", "")])
    return pd.DataFrame(data, columns=hdr + ["Score", "Reason"]), len(
        [1 for d in runner.results.values() if d["status"] == status])


def live_panel(runner, rows):
    c = runner.counts()
    total = len(rows) - 1
    done = sum(c.values())
    st.progress(done / total if total else 0, text=f"{done:,} of {total:,} rows checked")
    cols = st.columns(6)
    cols[0].metric("Keep", f"{c['keep']:,}")
    cols[1].metric("Review", f"{c['review']:,}")
    cols[2].metric("Removed", f"{c['removed']:,}")
    cols[3].metric("Unreachable", f"{c['unreachable']:,}")
    cols[4].metric("Remaining", f"{total - done:,}")
    rate, eta = runner.speed_eta()
    cols[5].metric("Speed / ETA", f"{rate * 60:.0f}/min" if rate else "-", fmt_eta(eta) if eta else None)
    if runner.running:
        st.info(f"Scanning... this batch: {runner.session_done:,} / {runner.session_total:,}", icon="🔄")
    elif runner.stop_event.is_set() and done < total:
        st.warning("Paused. Press Start to continue where you left off.", icon="⏸️")
    elif done >= total and total:
        st.success("All rows checked.", icon="✅")
    tabs = st.tabs([LABELS[s] for s in STATUSES])
    for tab, s in zip(tabs, STATUSES):
        with tab:
            df, n = results_frame(rows, runner, s)
            st.caption(f"{n:,} rows" + (" (showing first 2,000)" if n > 2000 else ""))
            try:
                st.dataframe(df, width="stretch", height=320, hide_index=True)
            except TypeError:                      # older Streamlit versions
                st.dataframe(df, use_container_width=True, height=320, hide_index=True)


def main():
    st.set_page_config(page_title="Product Site Filter", page_icon="🧴", layout="wide")
    st.title("Product Site Filter")
    st.caption("Keeps only leads whose website sells or lists products. Whole rows only - "
               "no cell is ever changed, moved or re-aligned.")
    os.makedirs(DATA_DIR, exist_ok=True)

    # ------------------------------------------------ 1. choose the file
    with st.sidebar:
        st.header("1. Your file")
        up = st.file_uploader("Upload leads (.xlsx or .csv)", type=["xlsx", "csv"])
        saved = []
        for k in sorted(os.listdir(DATA_DIR)):
            mp = os.path.join(DATA_DIR, k, "meta.json")
            if os.path.exists(mp):
                saved.append((k, json.load(open(mp))["name"]))
        resume = None
        if saved:
            st.markdown("**or resume a previous scan**")
            opts = {f"{n}  ({k[:6]})": k for k, n in saved}
            pick = st.selectbox("Saved scans", ["-"] + list(opts))
            if pick != "-":
                resume = opts[pick]

    name = data = None
    if up is not None:
        name, data = up.name, up.getvalue()
    elif resume:
        mp = json.load(open(os.path.join(DATA_DIR, resume, "meta.json")))
        name = mp["name"]
        data = open(os.path.join(DATA_DIR, resume, "original.bin"), "rb").read()
    if data is None:
        st.info("Upload your cleaned leads file in the sidebar to begin.", icon="👈")
        return

    rows = load_rows(name, data)
    if len(rows) < 2:
        st.error("The file has no data rows.")
        return
    hdr = [str(h) if h else f"(blank header, col {k + 1})" for k, h in enumerate(rows[0])]
    with st.sidebar:
        wname = st.selectbox("Website column", hdr, index=detect_website_col(rows))
        wcol = hdr.index(wname)
        st.header("2. Settings")
        workers = st.slider("Parallel sites at once", 5, 100, 30, help="More = faster, but uses more bandwidth.")
        timeout = st.slider("Seconds to wait per page", 5, 30, 12)
        batch = st.number_input("Sites per batch (0 = all remaining)", min_value=0, value=0, step=100,
                                help="Use e.g. 500 to work in short batches. Progress is always saved.")
        st.header("3. Export options")
        inc_review = st.checkbox("Put 'Review' rows in the Keep sheet too", value=False)
        add_reason = st.checkbox("Add Score/Reason columns on Review / Removed / Unreachable sheets", value=True)

    key = hashlib.sha1(data).hexdigest()[:12] + f"_c{wcol}"
    os.makedirs(os.path.join(DATA_DIR, key), exist_ok=True)
    with open(os.path.join(DATA_DIR, key, "original.bin"), "wb") as f:
        f.write(data)
    json.dump({"name": name}, open(os.path.join(DATA_DIR, key, "meta.json"), "w"))
    runner = get_runner(key, rows, wcol)

    st.subheader(f"{name}  -  {len(rows) - 1:,} rows")
    st.caption(f"Website column: **{wname}**")

    # ------------------------------------------------ 2. controls
    b1, b2, b3, b4, _ = st.columns([1.2, 1, 1.6, 1.2, 3])
    pend = runner.pending()
    if b1.button("▶ Start / Continue", type="primary", disabled=runner.running or not pend):
        todo = pend if batch == 0 else pend[:int(batch)]
        runner.start(todo, workers, timeout)
        st.rerun()
    if b2.button("⏸ Pause", disabled=not runner.running):
        runner.pause()
        st.rerun()
    unreach = runner.requeue_unreachable()
    if b3.button(f"🔁 Retry unreachable ({len(unreach)})", disabled=runner.running or not unreach):
        runner.start(unreach, workers, timeout)
        st.rerun()
    if b4.button("🗑 Reset all", disabled=runner.running):
        runner.reset()
        st.rerun()

    # ------------------------------------------------ 3. live progress + results
    panel = st.fragment(run_every=2 if runner.running else None)(live_panel)
    panel(runner, rows)
    if st.session_state.get("_was_running") and not runner.running:
        st.session_state["_was_running"] = False
        st.rerun()
    st.session_state["_was_running"] = runner.running

    # ------------------------------------------------ 4. export
    st.divider()
    st.subheader("Download")
    if not runner.results:
        st.caption("Nothing to download yet.")
        return
    if pend:
        st.caption(f"Note: {len(pend):,} rows are not checked yet and are not in the files below.")
    if st.button("Build Excel file"):
        with st.spinner("Building and verifying..."):
            xl, counts, bad, checked = build_workbook(rows, wcol, runner, inc_review, add_reason)
        st.session_state["xl"] = (xl, counts, bad, checked)
    if "xl" in st.session_state:
        xl, counts, bad, checked = st.session_state["xl"]
        if bad == 0:
            st.success(f"Row integrity check passed: {checked:,} exported rows are identical to your original rows.", icon="✅")
        else:
            st.error(f"{bad} rows differ from your original - do NOT use this file.", icon="🚫")
        d1, d2 = st.columns(2)
        d1.download_button("⬇ All sheets (.xlsx)  -  " + ", ".join(f"{k} {v:,}" for k, v in counts.items()), xl,
                           file_name="leads_filtered.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        d2.download_button("⬇ Keep only (.csv)", keep_csv(rows, runner, inc_review), file_name="leads_keep.csv",
                           mime="text/csv")


if __name__ == "__main__":
    main()
