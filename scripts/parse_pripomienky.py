#!/usr/bin/env python3
# Render slov-lex pripomienky pages with a headless browser (Playwright), extract rows and write CSV.
# Iterates pages until no more results (or max-pages reached).

import sys
import csv
import argparse
from pathlib import Path
from urllib.parse import urlencode, urlparse, urlunparse, parse_qs
from bs4 import BeautifulSoup
import time
import re
from typing import List, Dict
from copy import deepcopy

def parse_rows_from_iframe(html):
    soup = BeautifulSoup(html, "lxml")
    rows = soup.select("div.pripomienky-list > div.pripomienka-row")
    results = []
    for row in rows:
        heading_el = row.select_one("div.idsk-grid-row:nth-of-type(1) > div:nth-of-type(1)")
        heading = heading_el.get_text(" ", strip=True) if heading_el else ""
        date_el = row.select_one("div.idsk-grid-row:nth-of-type(2) > div:nth-of-type(1) > div:nth-of-type(1) > div:nth-of-type(2)")
        date = date_el.get_text(" ", strip=True) if date_el else ""
        prip_el = row.select_one("div.idsk-grid-row:nth-of-type(2) > div:nth-of-type(1) > div:nth-of-type(2) > div:nth-of-type(2)")
        pripomienka_k = prip_el.get_text(" ", strip=True) if prip_el else ""
        typ_el = row.select_one("div.idsk-grid-row:nth-of-type(2) > div:nth-of-type(1) > div:nth-of-type(3) > div:nth-of-type(2)")
        typ = typ_el.get_text(" ", strip=True) if typ_el else ""
        text_el = row.select_one("div.idsk-grid-row:nth-of-type(2) > div:nth-of-type(2) > div:nth-of-type(1)")
        text = text_el.get_text(" ", strip=True) if text_el else ""
        detail_a = row.select_one("div.idsk-grid-row:nth-of-type(2) > div:nth-of-type(3) > div:nth-of-type(1) a")
        detail_href = detail_a.get("href") if detail_a else ""
        results.append({
            "heading": heading,
            "date": date,
            "pripomienka": pripomienka_k,
            "typ": typ,
            "text": text,
            "detail": detail_href,
        })
    return results

def build_url(base, params):
    # merge params into base URL query
    parsed = urlparse(base)
    qs = parse_qs(parsed.query)
    # override with provided params (None values ignored)
    for k, v in params.items():
        if v is None:
            continue
        qs[k] = [str(v)]
    new = parsed._replace(query=urlencode(qs, doseq=True))
    return urlunparse(new)

def render_and_extract(page_obj, url, target_selector, total_timeout=30.0, poll_interval=0.5, stable_checks=4):
    """Navigate page_obj to url and wait for stable number of target_selector elements.
    Returns rendered HTML (string) or None."""
    page_obj.goto(url, timeout=60000)
    def _count_in_context(ctx, selector):
        try:
            return ctx.evaluate("s => document.querySelectorAll(s).length", selector)
        except Exception:
            return 0

    start = time.time()
    counts_window = []
    found_context = None
    html = None

    while time.time() - start < total_timeout:
        # check frames first
        found_context = None
        cnt = 0
        for fr in page_obj.frames:
            cnt = _count_in_context(fr, target_selector)
            if cnt:
                found_context = fr
                break
        if found_context is None:
            cnt = _count_in_context(page_obj, target_selector)
            if cnt:
                found_context = page_obj
            else:
                cnt = 0

        counts_window.append(cnt)
        if len(counts_window) > stable_checks:
            counts_window.pop(0)

        if len(counts_window) == stable_checks and all(x == counts_window[0] for x in counts_window) and counts_window[0] > 0:
            try:
                html = found_context.content() if found_context is not None else page_obj.content()
            except Exception:
                html = page_obj.content()
            return html

        time.sleep(poll_interval)

    # fallback short wait_for_selector then capture
    try:
        page_obj.wait_for_selector(target_selector, timeout=8000)
        # try frames first
        for fr in page_obj.frames:
            try:
                el = fr.query_selector(target_selector)
                if el:
                    return fr.content()
            except Exception:
                continue
        return page_obj.content()
    except Exception:
        return None

# DOCX output will be created on demand (python-docx)
def write_docx(rows: List[Dict[str, str]], path: str, fieldnames: List[str], template_path: str = None):
    """
    Write rows to a Word (.docx) using a template that contains placeholders.

    Template rules (updated):
    - If the template contains any table with {{...}} placeholders, the ENTIRE table
      (not only a single row) is treated as the table template.
    - That whole table will be duplicated for every item in `rows`. Placeholders in the
      duplicated tables will be replaced with actual values.
    - Placeholders outside the repeated table (paragraphs, other tables) will be replaced
      using the first row's values (or left as-is if no matching key).
    - If no template_path is provided or no table with placeholders found, a simple table
      will be created and filled (single table with header + rows).
    - When replacing text the code tries to preserve the template font/style by copying
      formatting from the original runs where possible.
    """
    try:
        from docx import Document
        from docx.shared import Pt, RGBColor
    except ImportError:
        print("python-docx is required for DOCX output. Install with: pip install python-docx", file=sys.stderr)
        return

    def replace_placeholders_in_text(text: str, values: Dict[str, str]) -> str:
        if not text:
            return text
        out = text
        for k, v in values.items():
            out = out.replace("{{" + k + "}}", str(v))
        return out

    def copy_run_format(src_run, dst_run):
        # copy common formatting attributes (best-effort)
        try:
            dst_run.bold = src_run.bold
            dst_run.italic = src_run.italic
            dst_run.underline = src_run.underline
        except Exception:
            pass
        try:
            src_font = src_run.font
            dst_font = dst_run.font
            dst_font.name = src_font.name
            dst_font.size = src_font.size
            # color
            if src_font.color and src_font.color.rgb:
                dst_font.color.rgb = src_font.color.rgb
        except Exception:
            pass

    def replace_placeholders_in_paragraph(par, values: Dict[str, str]):
        orig_text = par.text
        new_text = replace_placeholders_in_text(orig_text, values)
        if new_text == orig_text:
            return
        # preserve formatting by using the first run as template (best-effort)
        first_run = par.runs[0] if par.runs else None
        # remove existing runs
        for r in list(par.runs):
            try:
                par._p.remove(r._r)
            except Exception:
                pass
        # add single run with new text and copy formatting from first run
        new_run = par.add_run(new_text)
        if first_run:
            try:
                copy_run_format(first_run, new_run)
            except Exception:
                pass

    def set_paragraph_text_with_template(par, new_text):
        # preserve formatting from the paragraph's first run when possible
        first_run = par.runs[0] if par.runs else None
        # remove existing runs
        for r in list(par.runs):
            try:
                par._p.remove(r._r)
            except Exception:
                pass
        new_run = par.add_run(new_text)
        if first_run:
            try:
                copy_run_format(first_run, new_run)
            except Exception:
                pass

    def replace_placeholders_in_cell(cell, values: Dict[str, str]):
        for p in cell.paragraphs:
            replace_placeholders_in_paragraph(p, values)

    def replace_placeholders_in_cell_for_item(cell, item):
        for p in cell.paragraphs:
            orig = p.text
            new = replace_placeholders_in_text(orig, item)
            if new != orig:
                set_paragraph_text_with_template(p, new)

    # open template or new document
    use_template_table = False
    if template_path:
        tpl = Path(template_path)
        if not tpl.exists():
            print(f"Template DOCX not found: {template_path}. Falling back to new document.", file=sys.stderr)
            doc = Document()
        else:
            doc = Document(template_path)
            use_template_table = True
    else:
        doc = Document()

    template_table = None

    # find a table that contains any placeholder; treat entire table as repeatable template
    if use_template_table and doc.tables:
        for t in doc.tables:
            found = False
            for row in t.rows:
                for cell in row.cells:
                    if "{{" in cell.text and "}}" in cell.text:
                        found = True
                        break
                if found:
                    break
            if found:
                template_table = t
                break

    # If no template table, create a single table with header + placeholder row (not repeated table-mode)
    if template_table is None:
        template_table = doc.add_table(rows=1, cols=len(fieldnames))
        try:
            template_table.style = "Table Grid"
        except Exception:
            pass
        for i, h in enumerate(fieldnames):
            template_table.rows[0].cells[i].text = h
        # add data rows directly (no whole-table repetition)
        for item in rows:
            r = template_table.add_row()
            for i, h in enumerate(fieldnames):
                # write plain text (no template formatting available)
                r.cells[i].text = str(item.get(h, "") or "")

        # save and exit
        doc.save(path)
        print(f"Wrote DOCX {path}")
        return

    # NOTE: Do NOT replace placeholders outside the repeated template table.
    # The template table will be duplicated as-is for each row and placeholders
    # inside duplicated tables will be replaced per-item. Paragraphs and other
    # tables are left untouched.

    # Duplicate the whole template_table for each data row
    body_elm = doc._body._element
    tbl_elm = template_table._tbl

    # For each data row: append a deep-copied table and replace placeholders inside that copy
    for item in rows:
        new_tbl_elm = deepcopy(tbl_elm)
        body_elm.append(new_tbl_elm)
        # newly appended table becomes last in doc.tables
        new_table = doc.tables[-1]
        # replace placeholders per-cell using the cell's own runs/paragraphs so formatting is preserved
        for r in new_table.rows:
            for c in r.cells:
                try:
                    replace_placeholders_in_cell_for_item(c, item)
                except Exception:
                    # best-effort: if anything fails, fall back to setting plain text for the whole cell
                    try:
                        full = c.text
                        c.text = replace_placeholders_in_text(full, item)
                    except Exception:
                        pass

    # Remove the original template table from document body
    try:
        body_elm.remove(tbl_elm)
    except Exception:
        # fallback: clear its cells
        try:
            for r in template_table.rows:
                for c in r.cells:
                    c.text = ""
        except Exception:
            pass

    doc.save(path)
    print(f"Wrote DOCX {path}")

def main():
    p = argparse.ArgumentParser(description="Fetch pripomienky pages with Playwright and save CSV (iterates pages).")
    p.add_argument("url", help="base page URL (include other query params if desired)")
    p.add_argument("--from", dest="from_date", help="filter from date (YYYY-MM-DD)")
    p.add_argument("--to", dest="to_date", help="filter to date (YYYY-MM-DD)")
    p.add_argument("--page", dest="start_page", type=int, default=1, help="start page number (default 1)")
    p.add_argument("--perPage", dest="per_page", type=int, help="items per page")
    p.add_argument("--max-pages", dest="max_pages", type=int, default=0, help="maximum pages to fetch (0 = no limit)")
    p.add_argument("-o", "--output", default="pripomienky.csv")
    p.add_argument("--insecure", action="store_true", help="accept any TLS/SSL certificate (like curl -k)")
    p.add_argument("--headless", action="store_true", default=True, help="run headless (default true)")
    p.add_argument("--docx", dest="docx", help="path to write Word (.docx) table output")
    p.add_argument("--docx-template", dest="docx_template", help="optional DOCX template to use for formatting")
    args = p.parse_args()

    # build base params without page (we'll vary page in loop)
    base_params = {}
    if args.from_date: base_params["from"] = args.from_date
    if args.to_date: base_params["to"] = args.to_date
    if args.per_page is not None: base_params["perPage"] = args.per_page

    try:
        from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
    except Exception:
        print("Playwright is required. Install with: pip install playwright && playwright install chromium", file=sys.stderr)
        sys.exit(1)

    all_rows = []
    target_selector = "#main-content > div.pripomienky-list > div.pripomienka-row"

    try:
        with sync_playwright() as pw:
            browser = pw.chromium.launch(headless=args.headless)
            context = browser.new_context(ignore_https_errors=args.insecure,
                                          user_agent="Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
            page = context.new_page()

            page_number = args.start_page
            fetched_pages = 0
            while True:
                params = dict(base_params)
                params["page"] = page_number
                page_url = build_url(args.url, params)
                print(f"Fetching page {page_number}: {page_url}", file=sys.stderr)

                html = render_and_extract(page, page_url, target_selector)
                if not html:
                    print(f"No rendered content for page {page_number}; stopping.", file=sys.stderr)
                    break

                rows = parse_rows_from_iframe(html)
                if not rows:
                    print(f"No rows on page {page_number}; stopping.", file=sys.stderr)
                    break

                all_rows.extend(rows)
                fetched_pages += 1

                # --- new: read pagination info and stop when we've fetched all items ---
                try:
                    pag_soup = BeautifulSoup(html, "lxml")
                    info_el = pag_soup.select_one("div.pripomienky-list div.pripomienky-list__pagination nav span.pagination--info")
                    if info_el:
                        txt = info_el.get_text(" ", strip=True)
                        m = re.search(r"Zobrazených\s+(\d+)\s*-\s*(\d+)\s*z\s*([\d\s]+)", txt)
                        if m:
                            start_idx = int(m.group(1))
                            end_idx = int(m.group(2))
                            total_cnt = int(m.group(3).replace(" ", ""))
                            # if we've reached or passed total, stop paging
                            if end_idx >= total_cnt:
                                print(f"Reached last page (items {start_idx}-{end_idx} of {total_cnt}); stopping.", file=sys.stderr)
                                break
                except Exception:
                    # ignore pagination parse errors and continue with default behavior
                    pass
                # --- end new pagination handling ---

                page_number += 1

                if args.max_pages and fetched_pages >= args.max_pages:
                    print(f"Reached max-pages {args.max_pages}; stopping.", file=sys.stderr)
                    break

                # small polite pause
                time.sleep(0.25)

            context.close()
            browser.close()
    except Exception as e:
        print("Playwright error:", e, file=sys.stderr)
        sys.exit(1)

    if not all_rows:
        print("No rows extracted from any page.", file=sys.stderr)
        sys.exit(1)

    fieldnames = ["heading", "date", "pripomienka", "typ", "text", "detail"]
    out_path = Path(args.output)
    with out_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        for r in all_rows:
            writer.writerow({k: r.get(k, "") for k in fieldnames})

    print(f"Wrote {out_path} rows: {len(all_rows)}")

    # optionally write DOCX
    if getattr(args, "docx", None):
        write_docx(all_rows, args.docx, fieldnames, template_path=getattr(args, "docx_template", None))

if __name__ == "__main__":
    main()