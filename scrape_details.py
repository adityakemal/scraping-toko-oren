"""
Shopee Product Detail Scraper — Dynamic Input/Output
======================================================
Struktur folder:
  input/   ← Taruh file CSV atau Excel (.xlsx) di sini
  output/  ← Hasil scraping otomatis di sini

Contoh:
  input/shopee.csv      → output/shopee_output.csv
  input/produk.xlsx     → output/produk_output.xlsx
  input/alat_tukang.csv → output/alat_tukang_output.csv

Script otomatis detect semua file di input/, cari kolom yang berisi URL Shopee,
lalu scrape detail satu-satu dan tulis hasilnya.

Fitur:
  - Support CSV dan Excel (.xlsx)
  - Login flow: buka browser → minta user login → tunggu max 2 menit
  - Resume: skip URL yang sudah berhasil di output sebelumnya
  - Tulis langsung setiap 1 produk selesai → aman kalau crash
  - Harga fallback dari source file
  - Retry per-URL max 2x

Usage:
  uv run python scrape_details.py              # proses semua file di input/
  uv run python scrape_details.py shopee.csv   # proses 1 file saja
"""
from __future__ import annotations

import asyncio
import csv
import re
import sys
from pathlib import Path

from patchright.async_api import async_playwright, BrowserContext, Page
from rich.console import Console

# ──────────────────────────── CONFIG ──────────────────────────────
INPUT_DIR   = Path(__file__).parent / "input"
OUTPUT_DIR  = Path(__file__).parent / "output"
PROFILE_DIR = Path(__file__).parent / ".shopee_profile"
LOGIN_WAIT  = 120
PAGE_TIMEOUT = 45_000
RETRY_COUNT  = 2
DELAY_BETWEEN = 2.0

SUPPORTED_EXT = {".csv", ".xlsx"}

console = Console()

# ──────────────────────────── COLUMNS ──────────────────────────────
OUT_COLS = [
    "Nama Produk", "Kategori", "Deskripsi", "Harga", "Stok", "Berat",
    "Jasa Pengiriman", "URL Foto", "SKU", "Kondisi", "Dimensi", "URL Asli",
]


# ═══════════════════════════════════════════════════════════════════
# FILE I/O — CSV & EXCEL
# ═══════════════════════════════════════════════════════════════════
def _find_url_col(headers: list[str]) -> int:
    """Cari index kolom yang kemungkinan berisi URL (url, link, contents href, dll)."""
    for i, h in enumerate(headers):
        h_lower = h.lower().strip()
        if "href" in h_lower or "url" in h_lower or "link" in h_lower:
            return i
    return 0  # default kolom pertama


def _find_col(headers: list[str], *candidates: str) -> int | None:
    """Cari index kolom berdasarkan nama (case-insensitive partial match)."""
    for i, h in enumerate(headers):
        h_lower = h.lower().strip()
        for c in candidates:
            if c.lower() in h_lower:
                return i
    return None


def read_source_file(path: Path) -> tuple[list[str], list[dict]]:
    """Baca file input (CSV/XLSX), return (headers, list of row dicts).

    Row dict berisi: url, nama, harga_csv, foto_utama, lokasi, terjual
    """
    ext = path.suffix.lower()

    if ext == ".csv":
        return _read_csv(path)
    elif ext == ".xlsx":
        return _read_xlsx(path)
    else:
        raise ValueError(f"Format tidak didukung: {ext}")


def _read_csv(path: Path) -> tuple[list[str], list[dict]]:
    rows = []
    with path.open(encoding="utf-8") as f:
        reader = csv.reader(f)
        headers = next(reader, [])
        url_col = _find_url_col(headers)

        # Cari kolom fallback data
        nama_col = _find_col(headers, "whitespace-normal", "nama", "name", "judul", "title")
        harga_col = _find_col(headers, "font-medium 2", "harga", "price")
        foto_col = _find_col(headers, "_image_yazkc_11 src", "image", "foto", "gambar")
        lokasi_col = _find_col(headers, "ml-[3px]", "lokasi", "location", "kota")
        terjual_col = _find_col(headers, "truncate", "terjual", "sold")

        for row in reader:
            if not row:
                continue
            url = row[url_col].strip() if url_col < len(row) else ""
            if not url.startswith("http"):
                continue

            rows.append({
                "url": url,
                "nama": _safe_get(row, nama_col),
                "harga_csv": _safe_get(row, harga_col),
                "foto_utama": _safe_get(row, foto_col),
                "lokasi": _safe_get(row, lokasi_col),
                "terjual": _safe_get(row, terjual_col),
            })
    return headers, rows


def _read_xlsx(path: Path) -> tuple[list[str], list[dict]]:
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    all_rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not all_rows:
        return [], []

    headers = [str(h or "") for h in all_rows[0]]
    url_col = _find_url_col(headers)
    nama_col = _find_col(headers, "whitespace-normal", "nama", "name", "judul", "title")
    harga_col = _find_col(headers, "font-medium 2", "harga", "price")
    foto_col = _find_col(headers, "_image_yazkc_11 src", "image", "foto", "gambar")
    lokasi_col = _find_col(headers, "ml-[3px]", "lokasi", "location", "kota")
    terjual_col = _find_col(headers, "truncate", "terjual", "sold")

    rows = []
    for row in all_rows[1:]:
        vals = [str(v or "") for v in row]
        url = vals[url_col].strip() if url_col < len(vals) else ""
        if not url.startswith("http"):
            continue
        rows.append({
            "url": url,
            "nama": _safe_get(vals, nama_col),
            "harga_csv": _safe_get(vals, harga_col),
            "foto_utama": _safe_get(vals, foto_col),
            "lokasi": _safe_get(vals, lokasi_col),
            "terjual": _safe_get(vals, terjual_col),
        })
    return headers, rows


def _safe_get(row, idx) -> str:
    if idx is None or idx >= len(row):
        return ""
    return str(row[idx] or "").strip()


# ──── OUTPUT WRITERS ────

class CsvWriter:
    """Tulis output ke CSV (append mode, flush per row)."""
    def __init__(self, path: Path, columns: list[str]):
        self.path = path
        is_new = not path.exists() or path.stat().st_size == 0
        self._file = path.open("a", newline="", encoding="utf-8")
        self._writer = csv.DictWriter(self._file, fieldnames=columns)
        if is_new:
            self._writer.writeheader()
            self._file.flush()

    def write(self, row: dict):
        self._writer.writerow(row)
        self._file.flush()

    def close(self):
        self._file.close()


class XlsxWriter:
    """Tulis output ke Excel (keep in memory, save per row)."""
    def __init__(self, path: Path, columns: list[str]):
        from openpyxl import Workbook, load_workbook
        self.path = path
        self.columns = columns
        if path.exists() and path.stat().st_size > 0:
            self.wb = load_workbook(path)
            self.ws = self.wb.active
        else:
            self.wb = Workbook()
            self.ws = self.wb.active
            self.ws.append(columns)
            self.wb.save(path)

    def write(self, row: dict):
        self.ws.append([row.get(c, "") for c in self.columns])
        self.wb.save(self.path)

    def close(self):
        try:
            self.wb.close()
        except Exception:
            pass


def make_writer(path: Path, columns: list[str]):
    ext = path.suffix.lower()
    if ext == ".xlsx":
        return XlsxWriter(path, columns)
    return CsvWriter(path, columns)


def load_done_urls(out_path: Path) -> set[str]:
    """Baca output file, ambil URL Asli yang sudah berhasil."""
    done: set[str] = set()
    if not out_path.exists():
        return done
    ext = out_path.suffix.lower()
    try:
        if ext == ".csv":
            with out_path.open(encoding="utf-8") as f:
                for row in csv.DictReader(f):
                    url = (row.get("URL Asli") or "").strip()
                    nama = (row.get("Nama Produk") or "").strip()
                    if url and nama:
                        done.add(url)
        elif ext == ".xlsx":
            from openpyxl import load_workbook
            wb = load_workbook(out_path, read_only=True)
            ws = wb.active
            rows = list(ws.iter_rows(values_only=True))
            wb.close()
            if rows:
                headers = [str(h or "") for h in rows[0]]
                url_i = headers.index("URL Asli") if "URL Asli" in headers else -1
                nama_i = headers.index("Nama Produk") if "Nama Produk" in headers else -1
                if url_i >= 0 and nama_i >= 0:
                    for row in rows[1:]:
                        vals = [str(v or "") for v in row]
                        url = vals[url_i].strip() if url_i < len(vals) else ""
                        nama = vals[nama_i].strip() if nama_i < len(vals) else ""
                        if url and nama:
                            done.add(url)
    except Exception:
        pass
    return done


# ═══════════════════════════════════════════════════════════════════
# DOM EXTRACTION (dari browser)
# ═══════════════════════════════════════════════════════════════════

# JavaScript: cek apakah harga sudah muncul di DOM
PRICE_READY_JS = """
() => {
    // Cari elemen harga utama (class IZPeQz, font besar ~30px, warna orange)
    const priceEls = document.querySelectorAll('.IZPeQz');
    for (const el of priceEls) {
        const text = el.textContent.trim();
        if (/\\d/.test(text)) return true;
    }
    // Fallback: cari elemen apapun yang match "RpXX.XXX" dengan font besar
    const allEls = document.querySelectorAll('div, span, section');
    for (const el of allEls) {
        if (el.children.length > 3) continue;
        const text = el.textContent.trim();
        if (!/^Rp[\\d.,\\s-]+$/.test(text)) continue;
        if (text.length < 5 || text.length > 60) continue;
        const style = window.getComputedStyle(el);
        const size = parseFloat(style.fontSize);
        if (size >= 24) return true;
    }
    return false;
}
"""

EXTRACT_JS = """
() => {
    const result = {};

    // ld+json schemas
    const ldJsons = Array.from(
        document.querySelectorAll('script[type="application/ld+json"]')
    ).map(s => {
        try { return JSON.parse(s.textContent); }
        catch { return null; }
    }).filter(Boolean);

    const product = ldJsons.find(d => d['@type'] === 'Product') || {};
    result.name = product.name || '';
    result.description = product.description || '';
    result.productID = product.productID || '';
    result.mainImage = product.image || '';

    const offers = product.offers || {};
    result.priceLow = offers.lowPrice || '';
    result.priceHigh = offers.highPrice || '';

    const cond = offers.itemCondition || '';
    if (cond.includes('New')) result.condition = 'Baru';
    else if (cond.includes('Used')) result.condition = 'Bekas';
    else result.condition = '';

    // ── HARGA DARI DOM (prioritas utama) ──
    // Strategi: cari elemen harga utama (font besar 30px, warna orange)
    // Skip: harga coret (line-through), voucher ongkir (font kecil), harga di rekomendasi
    result.priceFromDOM = '';
    const priceCandidates = [];
    document.querySelectorAll('div, span, section').forEach(el => {
        if (el.children.length > 5) return;
        const text = el.textContent.trim();
        // Match: "Rp40.000", "Rp40.000 - Rp98.975", "Rp1.260.000"
        // Regex allows Rp prefix in range: Rp<digits> or Rp<digits> - Rp<digits>
        if (!/^Rp[\\d.]+(?:\\s*-\\s*Rp[\\d.]+)?$/.test(text)) return;
        if (text.length < 5 || text.length > 60) return;

        const style = window.getComputedStyle(el);
        const fontSize = parseFloat(style.fontSize);
        const isStrikethrough = style.textDecoration.includes('line-through');
        const isHidden = style.display === 'none' || style.visibility === 'hidden';

        // Skip harga coret, elemen hidden, dan font kecil (voucher/rekomendasi)
        if (isStrikethrough || isHidden) return;
        if (fontSize < 20) return;  // Harga utama selalu >= 24px (biasanya 30px)

        priceCandidates.push({
            text: text,
            fontSize: fontSize,
            isOrange: style.color.includes('238') || style.color.includes('ee4d'),
            class: el.className,
        });
    });

    // Sort: ambil yang font terbesar + warna orange (itu harga utama)
    priceCandidates.sort((a, b) => {
        // Prioritas 1: font size besar
        if (b.fontSize !== a.fontSize) return b.fontSize - a.fontSize;
        // Prioritas 2: warna orange (harga promo biasanya orange)
        return (b.isOrange ? 1 : 0) - (a.isOrange ? 1 : 0);
    });

    if (priceCandidates.length > 0) {
        result.priceFromDOM = priceCandidates[0].text;
    }

    // Breadcrumb
    const breadcrumb = ldJsons.find(d => d['@type'] === 'BreadcrumbList') || {};
    const items = (breadcrumb.itemListElement || [])
        .sort((a, b) => a.position - b.position)
        .map(i => (i.item || {}).name || '')
        .filter(n => n && n !== 'Shopee');
    if (items.length > 0 && items[items.length - 1] === result.name) items.pop();
    result.categories = items;

    // Specs from DOM
    const infoRows = document.querySelectorAll('.ybxj32');
    result.specRows = {};
    infoRows.forEach(row => {
        const children = row.children;
        if (children.length >= 2) {
            const label = children[0].textContent.trim();
            const value = children[1].textContent.trim();
            result.specRows[label] = value;
        }
    });

    // Product images
    const thumbImgs = document.querySelectorAll('img.uXN1L5');
    const imgUrls = [];
    thumbImgs.forEach(img => {
        let src = img.src || img.dataset.src || '';
        if (src.includes('_cover') || !src.includes('susercontent')) return;
        src = src.replace(/_tn$/, '');
        if (!imgUrls.includes(src)) imgUrls.push(src);
    });
    const mainImg = document.querySelector('img.rWN4DK');
    if (mainImg) {
        let mainSrc = (mainImg.src || '').replace(/_tn$/, '');
        if (mainSrc && mainSrc.includes('susercontent') && !imgUrls.includes(mainSrc)) {
            imgUrls.unshift(mainSrc);
        }
    }
    result.imageUrls = imgUrls;

    // Shipping
    const shippingNames = [];
    document.querySelectorAll('div').forEach(div => {
        const text = div.textContent.trim();
        const couriers = ['JNE', 'J&T', 'SiCepat', 'AnterAja', 'Ninja', 'Pos Indonesia',
                          'GoSend', 'GrabExpress', 'SPX', 'Shopee Express', 'ID Express',
                          'Standard Express', 'Hemat', 'Reguler', 'Kargo', 'Instant',
                          'Same Day', 'Next Day', 'JNT', 'Standar', 'Express'];
        if (text.length < 100 && text.length > 2) {
            for (const c of couriers) {
                if (text.includes(c) && !shippingNames.includes(text) && text.length < 50) {
                    shippingNames.push(text);
                }
            }
        }
    });
    result.shippingNames = shippingNames;

    // Fallback h1
    if (!result.name) {
        const h1 = document.querySelector('h1');
        if (h1) result.name = h1.textContent.trim();
    }

    return result;
}
"""


def build_row(data: dict, src_data: dict) -> dict:
    """Konversi extracted data ke format kolom output CSV.
    
    Prioritas harga:
      1. DOM price (dari halaman detail, font besar, bukan coret)
      2. ld+json lowPrice/highPrice  
      3. shopee.csv (fallback terakhir)
    """
    dom_price = data.get("priceFromDOM", "")
    harga_csv = src_data.get("harga_csv", "")
    price_low = data.get("priceLow", "")
    price_high = data.get("priceHigh", "")

    if dom_price:
        # Harga dari DOM sudah format "Rp40.000 - Rp98.975" atau "Rp60.795"
        harga = dom_price
    elif price_low and price_high and price_low != price_high:
        harga = f"Rp{int(float(price_low)):,} - Rp{int(float(price_high)):,}".replace(",", ".")
    elif price_low:
        harga = f"Rp{int(float(price_low)):,}".replace(",", ".")
    elif harga_csv:
        harga = harga_csv
    else:
        harga = ""

    spec = data.get("specRows", {})
    stok = spec.get("Stok", "")
    if not stok:
        stok = "Tersedia" if data.get("name") else ""

    berat = spec.get("Berat Paket", "") or spec.get("Berat", "")

    shipping = data.get("shippingNames", [])
    jasa_pengiriman = ", ".join(shipping) if shipping else ""
    dikirim_dari = spec.get("Dikirim Dari", "") or src_data.get("lokasi", "")
    if dikirim_dari and not jasa_pengiriman:
        jasa_pengiriman = f"Dikirim dari {dikirim_dari}"
    elif dikirim_dari and jasa_pengiriman:
        jasa_pengiriman = f"{jasa_pengiriman} (dari {dikirim_dari})"

    images = data.get("imageUrls", [])
    if not images and data.get("mainImage"):
        images = [data["mainImage"]]
    if not images and src_data.get("foto_utama"):
        images = [src_data["foto_utama"]]
    url_foto = " | ".join(images)

    sku = data.get("productID", "")
    kondisi = data.get("condition", "")
    categories = data.get("categories", [])
    kategori = " > ".join(categories)
    dimensi = spec.get("Dimensi Paket", "") or spec.get("Dimensi", "")
    nama = data.get("name", "") or src_data.get("nama", "")

    return {
        "Nama Produk": nama,
        "Kategori": kategori,
        "Deskripsi": (data.get("description", "") or "")[:8000],
        "Harga": harga,
        "Stok": stok,
        "Berat": berat,
        "Jasa Pengiriman": jasa_pengiriman,
        "URL Foto": url_foto,
        "SKU": sku,
        "Kondisi": kondisi,
        "Dimensi": dimensi,
        "URL Asli": src_data.get("url", ""),
    }


def make_fallback_row(src_data: dict) -> dict:
    """Buat row dari data shopee.csv saja (kalau DOM scraping gagal)."""
    return {
        "Nama Produk": src_data.get("nama", ""),
        "Kategori": "",
        "Deskripsi": "",
        "Harga": src_data.get("harga_csv", ""),
        "Stok": "",
        "Berat": "",
        "Jasa Pengiriman": f"Dikirim dari {src_data['lokasi']}" if src_data.get("lokasi") else "",
        "URL Foto": src_data.get("foto_utama", ""),
        "SKU": "",
        "Kondisi": "",
        "Dimensi": "",
        "URL Asli": src_data.get("url", ""),
    }


# ═══════════════════════════════════════════════════════════════════
# BROWSER SCRAPING
# ═══════════════════════════════════════════════════════════════════
async def scrape_one(page: Page, url: str) -> dict | None:
    """Buka 1 halaman produk, extract data dari DOM + ld+json.
    
    Wait sampe harga muncul (max 10 detik) baru extract semua data.
    """
    clean_url = url.split("?")[0]
    await page.goto(clean_url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)

    # Tunggu initial content (nama produk, breadcrumb)
    await asyncio.sleep(3)

    # Tunggu harga muncul (harga biasanya load terakhir)
    price_appeared = False
    for _ in range(10):
        try:
            price_appeared = await page.evaluate(PRICE_READY_JS)
            if price_appeared:
                break
        except Exception:
            pass
        await asyncio.sleep(1)

    # Kasih extra 1 detik setelah harga muncul (biar stabil)
    if price_appeared:
        await asyncio.sleep(1)

    # Extract data
    data = await page.evaluate(EXTRACT_JS)
    if not data or not data.get("name"):
        # Retry: tunggu lebih lama
        await asyncio.sleep(4)
        data = await page.evaluate(EXTRACT_JS)

    if not data or not data.get("name"):
        return None
    return data


async def wait_for_login(ctx: BrowserContext, page: Page) -> bool:
    """Buka shopee.co.id, tampilkan browser, minta user login."""
    console.print("\n[bold yellow]═══ STEP 1: LOGIN SHOPEE ═══[/bold yellow]")
    console.print("[cyan]Browser Chrome akan terbuka.[/cyan]")
    console.print("[cyan]Silakan login ke akun Shopee Anda.[/cyan]")
    console.print(f"[cyan]Waktu tunggu maksimal: {LOGIN_WAIT} detik.[/cyan]")
    console.print("[dim]Kalau sudah login sebelumnya, tunggu saja...[/dim]\n")

    await page.goto("https://shopee.co.id", wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await page.bring_to_front()

    for i in range(LOGIN_WAIT):
        await asyncio.sleep(1)
        try:
            cookies = await ctx.cookies()
            names = {c["name"] for c in cookies}
            if "SPC_U" in names or "SPC_F" in names:
                console.print(f"\n[bold green]✓ Login terdeteksi! ({len(cookies)} cookies)[/bold green]")
                return True
        except Exception:
            pass
        remaining = LOGIN_WAIT - i
        if remaining % 15 == 0 and remaining > 0:
            console.print(f"[dim]  ⏳ Menunggu login... {remaining}s tersisa[/dim]")

    console.print("\n[yellow]⚠ Timeout. Cookie login belum terdeteksi.[/yellow]")
    answer = input("Lanjutkan scraping? (y/n): ").strip().lower()
    return answer in ("y", "yes", "ya")


# ═══════════════════════════════════════════════════════════════════
# PROCESS SATU FILE
# ═══════════════════════════════════════════════════════════════════
async def process_file(
    page: Page,
    ctx: BrowserContext,
    input_path: Path,
    output_path: Path,
):
    """Scrape semua URL dari satu file source → tulis ke output file."""
    console.print(f"\n[bold cyan]📂 Processing: {input_path.name}[/bold cyan]")

    # Baca source
    _, source_rows = read_source_file(input_path)
    console.print(f"   Total URL: {len(source_rows)}")

    # Cek resume
    done_urls = load_done_urls(output_path)
    if done_urls:
        console.print(f"   [green]✓ Sudah di-scrape: {len(done_urls)}[/green]")

    pending = [r for r in source_rows if r["url"] not in done_urls]
    console.print(f"   [cyan]🔄 Perlu di-scrape: {len(pending)}[/cyan]")

    if not pending:
        console.print(f"   [bold green]Semua selesai! 🎉[/bold green]")
        return 0, 0

    # Siapkan writer
    output_path.parent.mkdir(parents=True, exist_ok=True)
    writer = make_writer(output_path, OUT_COLS)

    success = 0
    fail = 0
    total = len(pending)

    try:
        for idx, src_data in enumerate(pending, 1):
            url = src_data["url"]

            raw_data = None
            for attempt in range(1, RETRY_COUNT + 1):
                try:
                    raw_data = await scrape_one(page, url)
                    if raw_data and raw_data.get("name"):
                        break
                    raw_data = None
                except Exception as e:
                    err_msg = str(e)[:80]
                    if attempt < RETRY_COUNT:
                        console.print(f"  [{idx}/{total}] [yellow]Retry...[/yellow] {err_msg}")
                        await asyncio.sleep(3)
                        try:
                            if not ctx.pages:
                                raise KeyboardInterrupt
                            page = ctx.pages[0]
                        except Exception:
                            raise KeyboardInterrupt
                    else:
                        console.print(f"  [{idx}/{total}] [red]ERROR[/red] {err_msg}")

            if raw_data:
                row = build_row(raw_data, src_data)
                writer.write(row)
                success += 1
                nama = row["Nama Produk"][:45]
                harga = row["Harga"]
                console.print(f"[{idx}/{total}] [green]OK[/green] {harga} — {nama}")
            else:
                row = make_fallback_row(src_data)
                writer.write(row)
                fail += 1
                console.print(
                    f"[{idx}/{total}] [yellow]PARTIAL[/yellow] — {src_data.get('nama', '')[:40]}"
                )

            await asyncio.sleep(DELAY_BETWEEN)

    except KeyboardInterrupt:
        console.print("\n[yellow]⚠ Dihentikan.[/yellow]")
        console.print("[cyan]Progress tersimpan. Jalankan ulang untuk melanjutkan.[/cyan]")
    finally:
        writer.close()

    return success, fail


# ═══════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════
def get_output_path(input_path: Path) -> Path:
    """input/shopee.csv → output/shopee_output.csv"""
    stem = input_path.stem
    ext = input_path.suffix
    return OUTPUT_DIR / f"{stem}_output{ext}"


def discover_input_files(specific: str | None = None) -> list[Path]:
    """Cari semua file CSV/XLSX di folder input/."""
    INPUT_DIR.mkdir(parents=True, exist_ok=True)

    if specific:
        # User spesifik minta 1 file
        p = INPUT_DIR / specific
        if not p.exists():
            # Coba cari tanpa path
            p = Path(specific)
            if not p.exists():
                console.print(f"[red]File tidak ditemukan: {specific}[/red]")
                return []
        return [p]

    files = sorted(
        f for f in INPUT_DIR.iterdir()
        if f.is_file() and f.suffix.lower() in SUPPORTED_EXT
    )
    return files


async def main():
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    # Cek argument (optional: nama file spesifik)
    specific = sys.argv[1] if len(sys.argv) > 1 else None
    files = discover_input_files(specific)

    if not files:
        console.print(f"\n[red]Tidak ada file di folder input/[/red]")
        console.print(f"[cyan]Taruh file CSV atau Excel (.xlsx) di:[/cyan]")
        console.print(f"[cyan]  {INPUT_DIR.absolute()}[/cyan]")
        console.print(f"\n[dim]Format yang didukung: .csv, .xlsx[/dim]")
        return

    console.print(f"\n[bold]═══ SHOPEE DETAIL SCRAPER ═══[/bold]")
    console.print(f"[cyan]File ditemukan di input/:[/cyan]")
    for f in files:
        out = get_output_path(f)
        console.print(f"  📄 {f.name} → {out.name}")

    # Launch browser
    async with async_playwright() as p:
        ctx = await p.chromium.launch_persistent_context(
            user_data_dir=str(PROFILE_DIR),
            channel="chrome",
            headless=False,
            no_viewport=True,
        )
        page = ctx.pages[0] if ctx.pages else await ctx.new_page()

        # Login flow (sekali untuk semua file)
        login_ok = await wait_for_login(ctx, page)
        if not login_ok:
            console.print("[red]Dibatalkan.[/red]")
            await ctx.close()
            return

        # Process setiap file
        total_success = 0
        total_fail = 0

        for input_file in files:
            output_file = get_output_path(input_file)
            s, f = await process_file(page, ctx, input_file, output_file)
            total_success += s
            total_fail += f

        try:
            await ctx.close()
        except Exception:
            pass

    # Summary
    console.print(f"\n[bold]═══ SUMMARY ═══[/bold]")
    console.print(f"[green]✓ Total berhasil : {total_success}[/green]")
    console.print(f"[yellow]⚠ Total partial  : {total_fail}[/yellow]")
    console.print(f"[cyan]📁 Output folder : {OUTPUT_DIR.absolute()}[/cyan]")
    for f in files:
        out = get_output_path(f)
        if out.exists():
            console.print(f"   → {out.name}")


if __name__ == "__main__":
    asyncio.run(main())
