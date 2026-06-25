"""
Shopee Link Scraper — Ambil link produk dari halaman listing/search
===================================================================
Usage:
  uv run python scrape_links.py -s "iphone 17"
  uv run python scrape_links.py -s "mata bor" --pages 3
  uv run python scrape_links.py "https://shopee.co.id/search?keyword=mac+mini+m4&filter=..." --pages 3

Output → input/{name}.csv
"""
from __future__ import annotations

import argparse
import asyncio
import csv
import re
import sys
from pathlib import Path
from urllib.parse import (
    urlparse, parse_qs, unquote, quote, quote_plus, urlencode, urlunparse,
)

from patchright.async_api import async_playwright, BrowserContext, Page
from rich.console import Console

# ──────────────────────────── CONFIG ──────────────────────────────
INPUT_DIR      = Path(__file__).parent / "input"
PROFILE_DIR    = Path(__file__).parent / ".shopee_profile"
LOGIN_WAIT     = 120       # detik tunggu login
PAGE_TIMEOUT   = 45_000    # ms timeout per navigasi
ITEMS_PER_PAGE = 60        # Shopee max 60 produk per halaman search

console = Console()

OUT_COLS = ["url", "nama", "harga", "foto", "lokasi", "terjual"]


# ═══════════════════════════════════════════════════════════════════
# URL HELPERS
# ═══════════════════════════════════════════════════════════════════
def _build_search_url(keyword: str) -> str:
    return f"https://shopee.co.id/search?keyword={quote_plus(keyword)}"


def _set_page_param(url: str, page_num: int) -> str:
    """Set/replace parameter `page` di URL, preserve semua filter lain."""
    parsed = urlparse(url)
    params = parse_qs(parsed.query, keep_blank_values=True)
    params["page"] = [str(page_num)]
    new_query = urlencode(params, doseq=True, quote_via=quote)
    return urlunparse(parsed._replace(query=new_query))


def _guess_name(url: str) -> str:
    """Tebak nama output dari URL."""
    parsed = urlparse(url)
    qs = parse_qs(parsed.query)
    path = parsed.path.strip("/")

    if "keyword" in qs:
        kw = unquote(qs["keyword"][0]).replace("+", " ")
        return re.sub(r"[^\w]+", "_", kw.lower()).strip("_")[:40]
    if "-cat." in path:
        name = path.split("-cat.")[0].split("/")[-1]
        return re.sub(r"[^\w]", "_", name.lower())[:40]
    return "shopee"


def _resolve_target(args) -> tuple[str, str]:
    """Resolve argparse args → (url, output_name)."""
    # Prioritas 1: positional link
    if args.link:
        # Bersihkan backslash dari URL (zsh sering tambah \ saat paste URL)
        url = args.link.strip().replace("\\", "")
        return url, _guess_name(url)

    # Prioritas 2: --search
    if args.search:
        keyword = args.search.strip()
        url = _build_search_url(keyword)
        name = re.sub(r"[^\w]+", "_", keyword.lower()).strip("_")[:40]
        return url, name

    # Tidak ada sumber
    console.print("[red]Error: Harus pakai keyword atau link![/red]\n")
    console.print("[bold]Contoh:[/bold]")
    console.print('  uv run python scrape_links.py -s "iphone 17"')
    console.print('  uv run python scrape_links.py -s "mata bor" --pages 3')
    console.print('  uv run python scrape_links.py "https://shopee.co.id/search?keyword=..." --pages 3')
    sys.exit(1)


# ═══════════════════════════════════════════════════════════════════
# EXTRACT PRODUCT LINKS (JavaScript)
# ═══════════════════════════════════════════════════════════════════
EXTRACT_LINKS_JS = """
() => {
    const products = [];
    const seen = new Set();

    document.querySelectorAll('a[href*="-i."]').forEach(a => {
        const href = a.href || '';
        if (!href.includes('shopee.co.id')) return;
        if (href.includes('find_similar')) return;

        const match = href.match(/-i\\.\\d+\\.\\d+/);
        if (!match) return;
        const itemKey = match[0];
        if (seen.has(itemKey)) return;
        seen.add(itemKey);

        const card = a.closest('[data-sqe]') || a;

        // Nama
        let name = '';
        const nameEl = card.querySelector('[class*="line-clamp"], [class*="whitespace-normal"]');
        if (nameEl) name = nameEl.textContent.trim();
        if (!name) {
            for (const d of card.querySelectorAll('div')) {
                const t = d.textContent.trim();
                if (t.length > 15 && t.length < 200 && !t.includes('Rp') && d.children.length === 0) {
                    name = t; break;
                }
            }
        }

        // Harga
        let price = '';
        for (const el of card.querySelectorAll('span, div')) {
            const t = el.textContent.trim();
            if (/^\\d{1,3}(\\.\\d{3})+$/.test(t) && el.children.length === 0) {
                price = t; break;
            }
        }

        // Foto
        let image = '';
        const img = card.querySelector('img[src*="susercontent"]');
        if (img) image = img.src.replace(/_tn$/, '');

        // Lokasi
        let location = '';
        const allEls = card.querySelectorAll('span, div');
        for (const el of allEls) {
            const t = el.textContent.trim();
            if (t.length > 3 && t.length < 30 && el.children.length === 0 &&
                !t.includes('Rp') && !t.includes('Terjual') && !t.includes('%') &&
                /^[A-Z]/.test(t) && !/^\\d/.test(t) && !t.includes('http')) {
                const cities = ['Jakarta','Tangerang','Bandung','Surabaya','Kab.','Kota',
                    'Bogor','Bekasi','Semarang','Yogyakarta','Malang','Medan','Makassar',
                    'Cimahi','Depok','Palembang','Denpasar','Solo','Sidoarjo','Batam',
                    'Manado','Padang','Kudus','Cikarang','Surakarta','Cirebon'];
                for (const c of cities) {
                    if (t.includes(c)) { location = t; break; }
                }
                if (location) break;
            }
        }

        // Terjual
        let sold = '';
        for (const el of allEls) {
            const t = el.textContent.trim();
            if (t.includes('Terjual') || /^\\d+RB/.test(t)) { sold = t; break; }
        }

        products.push({
            url: href.split('?')[0],
            name, price, image, location, sold,
        });
    });

    return products;
}
"""


# ═══════════════════════════════════════════════════════════════════
# SCROLL & COLLECT
# ═══════════════════════════════════════════════════════════════════
async def scroll_and_collect(page: Page, max_scrolls: int = 20) -> list[dict]:
    """Scroll halaman pelan-pelan per viewport, kumpulkan produk."""
    all_products: list[dict] = []
    prev_count = 0
    no_change = 0

    for i in range(max_scrolls):
        await page.evaluate("() => window.scrollBy(0, window.innerHeight * 0.8)")
        await asyncio.sleep(2.5)

        products = await page.evaluate(EXTRACT_LINKS_JS)
        count = len(products)
        console.print(f"  [dim]Scroll {i+1}: {count} produk[/dim]")

        if count == prev_count:
            no_change += 1
            if no_change >= 3:
                await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
                await asyncio.sleep(3)
                products = await page.evaluate(EXTRACT_LINKS_JS)
                if len(products) == count:
                    break
                no_change = 0
                count = len(products)
        else:
            no_change = 0

        prev_count = count
        all_products = products
        await asyncio.sleep(1)

    return all_products


# ═══════════════════════════════════════════════════════════════════
# LOGIN
# ═══════════════════════════════════════════════════════════════════
async def wait_for_login(ctx: BrowserContext, page: Page) -> bool:
    console.print("\n[bold yellow]═══ CEK LOGIN ═══[/bold yellow]")
    await page.goto("https://shopee.co.id", wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
    await asyncio.sleep(2)

    cookies = await ctx.cookies()
    if any(c["name"] in ("SPC_U", "SPC_F") for c in cookies):
        console.print("[bold green]✓ Sudah login![/bold green]")
        return True

    console.print("[cyan]Belum login. Silakan login di browser yang terbuka.[/cyan]")
    console.print(f"[cyan]Waktu tunggu: {LOGIN_WAIT} detik.[/cyan]\n")
    await page.bring_to_front()

    for i in range(LOGIN_WAIT):
        await asyncio.sleep(1)
        try:
            cookies = await ctx.cookies()
            if any(c["name"] in ("SPC_U", "SPC_F") for c in cookies):
                console.print("\n[bold green]✓ Login terdeteksi![/bold green]")
                return True
        except Exception:
            pass
        remaining = LOGIN_WAIT - i
        if remaining % 15 == 0 and remaining > 0:
            console.print(f"[dim]  ⏳ {remaining}s tersisa...[/dim]")

    console.print("\n[yellow]⚠ Timeout login.[/yellow]")
    answer = input("Lanjutkan tanpa login? (y/n): ").strip().lower()
    return answer in ("y", "yes", "ya")


# ═══════════════════════════════════════════════════════════════════
# MAIN
# ═══════════════════════════════════════════════════════════════════
async def main():
    parser = argparse.ArgumentParser(
        description="🍊 Scrape link produk dari Shopee",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Contoh:
  %(prog)s -s "iphone 17"
  %(prog)s -s "mata bor" --pages 3
  %(prog)s "https://shopee.co.id/search?keyword=mac+mini+m4&filter=..." --pages 2
        """,
    )

    parser.add_argument("link", nargs="?", default=None,
                       help="URL Shopee langsung (bisa dengan filter)")
    parser.add_argument("--search", "-s", metavar="KEYWORD",
                       help='Cari keyword, contoh: -s "iphone 17"')
    parser.add_argument("--pages", "-p", type=int, default=1,
                       help="Jumlah halaman (default: 1, max 60 produk/page)")

    args = parser.parse_args()
    target_url, output_name = _resolve_target(args)
    output_path = INPUT_DIR / f"{output_name}.csv"
    max_pages = args.pages

    INPUT_DIR.mkdir(parents=True, exist_ok=True)

    console.print(f"\n[bold]═══ 🍊 SHOPEE LINK SCRAPER ═══[/bold]")
    console.print(f"[cyan]🔍 Target : {target_url[:80]}{'...' if len(target_url) > 80 else ''}[/cyan]")
    console.print(f"[cyan]📁 Output : input/{output_name}.csv[/cyan]")
    console.print(f"[cyan]📄 Pages  : {max_pages}[/cyan]")

    async with async_playwright() as p:
        ctx = await p.chromium.launch_persistent_context(
            user_data_dir=str(PROFILE_DIR),
            channel="chrome",
            headless=False,
            no_viewport=True,
        )
        page = ctx.pages[0] if ctx.pages else await ctx.new_page()

        if not await wait_for_login(ctx, page):
            await ctx.close()
            return

        all_products: list[dict] = []

        for pg in range(max_pages):
            page_url = _set_page_param(target_url, pg)

            console.print(f"\n[bold yellow]═══ PAGE {pg + 1}/{max_pages} ═══[/bold yellow]")

            await page.goto(page_url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
            await asyncio.sleep(4)

            products = await scroll_and_collect(page, max_scrolls=20)

            # Hapus "Toko Berkaitan": Shopee max 60/page, sisanya dari section toko
            if len(products) > ITEMS_PER_PAGE:
                extra = len(products) - ITEMS_PER_PAGE
                console.print(f"[yellow]  ✂ Hapus {extra} produk 'Toko Berkaitan' dari atas[/yellow]")
                products = products[extra:]

            console.print(f"[green]✓ {len(products)} produk dari page {pg + 1}[/green]")

            existing_urls = {p["url"] for p in all_products}
            new_products = [p for p in products if p["url"] not in existing_urls]
            all_products.extend(new_products)

            if len(new_products) == 0 and pg > 0:
                console.print("[yellow]Tidak ada produk baru, stop pagination.[/yellow]")
                break

            await asyncio.sleep(2)

        await ctx.close()

    if not all_products:
        console.print("[red]Tidak ada produk ditemukan![/red]")
        return

    with output_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=OUT_COLS)
        writer.writeheader()
        for prod in all_products:
            writer.writerow({
                "url": prod["url"],
                "nama": prod["name"],
                "harga": prod["price"],
                "foto": prod["image"],
                "lokasi": prod["location"],
                "terjual": prod["sold"],
            })

    console.print(f"\n[bold]═══ LINK SCRAPING SELESAI ═══[/bold]")
    console.print(f"[green]✓ Total produk : {len(all_products)}[/green]")
    console.print(f"[cyan]📁 Output Link : {output_path}[/cyan]")

    # ── OTOMATIS LANJUT SCRAPE DETAIL ──
    console.print("\n" + "=" * 50)
    console.print("📦 OTOMATIS LANJUT: Scrape detail produk...")
    console.print("=" * 50)

    import subprocess
    cmd = [sys.executable, str(Path(__file__).parent / "scrape_details.py"), output_path.name]
    subprocess.run(cmd)


if __name__ == "__main__":
    asyncio.run(main())
