#!/usr/bin/env -S uv run --script
# /// script
# requires-python = ">=3.11"
# dependencies = [
#     "requests>=2.31",
# ]
# ///
"""
OneNote to Markdown Converter (Microsoft Graph API)

Usage:
  uv run onenote_to_markdown.py --token YOUR_ACCESS_TOKEN --output ./markdown
  uv run onenote_to_markdown.py --token TOKEN --notebook "My Notebook"
  uv run onenote_to_markdown.py --token TOKEN --section "My Section"
  uv run onenote_to_markdown.py --token TOKEN --page "My Page"
"""

import argparse
import base64
import re
import sys
import time
from pathlib import Path
from html.parser import HTMLParser

import requests
from requests.exceptions import ConnectionError, ReadTimeout, Timeout

# =========================================================================
#  HTTP retry helper
# =========================================================================

RETRY_EXCEPTIONS = (ReadTimeout, Timeout, ConnectionError)
MAX_RETRIES = 5
BASE_BACKOFF = 2.0  # seconds; doubled each attempt
REQUEST_TIMEOUT = 60  # seconds per attempt


def request_with_retry(method: str, url: str, **kwargs) -> requests.Response:
    """GET/POST with exponential backoff on transient network errors and 5xx / 429."""
    kwargs.setdefault("timeout", REQUEST_TIMEOUT)
    last_exc: Exception | None = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            r = requests.request(method, url, **kwargs)
            if r.status_code in (429, 500, 502, 503, 504) and attempt < MAX_RETRIES:
                retry_after = r.headers.get("Retry-After")
                delay = float(retry_after) if retry_after else BASE_BACKOFF * (2 ** (attempt - 1))
                print(f"    ⚠ HTTP {r.status_code} on {url} — retry {attempt}/{MAX_RETRIES - 1} in {delay:.1f}s",
                      file=sys.stderr)
                time.sleep(delay)
                continue
            r.raise_for_status()
            return r
        except RETRY_EXCEPTIONS as e:
            last_exc = e
            if attempt >= MAX_RETRIES:
                break
            delay = BASE_BACKOFF * (2 ** (attempt - 1))
            print(f"    ⚠ {type(e).__name__} on {url} — retry {attempt}/{MAX_RETRIES - 1} in {delay:.1f}s",
                  file=sys.stderr)
            time.sleep(delay)
    assert last_exc is not None
    raise last_exc

# =========================================================================
#  HTML ➜ Markdown converter tailored for OneNote's HTML dialect
# =========================================================================

class OneNoteHTMLToMarkdown(HTMLParser):
    """
    A streaming HTML→Markdown converter tuned for OneNote's output.
    Handles headings, lists, tables, images, links, code blocks,
    checkboxes (to-do tags), and nested formatting.
    """

    BLOCK_TAGS = {
        "p", "div", "h1", "h2", "h3", "h4", "h5", "h6",
        "ul", "ol", "li", "table", "tr", "blockquote", "pre",
        "br", "hr",
    }

    def __init__(self, auth_token: str | None = None):
        super().__init__()
        self.auth_token = auth_token

        # State ----------------------------------------------------------
        self._md_parts: list[str] = []
        self._tag_stack: list[str] = []
        self._attrs_stack: list[dict] = []
        self._list_stack: list[str] = []       # "ul" | "ol"
        self._ol_counters: list[int] = []
        self._inline_buf: list[str] = []

        # Table state
        self._in_table = False
        self._table_rows: list[list[str]] = []
        self._current_row: list[str] = []
        self._current_cell: list[str] = []
        self._header_row_done = False

        # Pre / code
        self._in_pre = False
        self._pre_buf: list[str] = []

        # Checkbox / to-do
        self._todo_checked: bool | None = None

    # ----- helpers ------------------------------------------------------

    def _current_tag(self) -> str | None:
        return self._tag_stack[-1] if self._tag_stack else None

    def _indent(self) -> str:
        depth = max(0, len(self._list_stack) - 1)
        return "  " * depth

    def _flush_inline(self):
        text = "".join(self._inline_buf).strip()
        if text:
            self._md_parts.append(text)
        self._inline_buf.clear()

    def _emit(self, text: str):
        self._md_parts.append(text)

    def _attrs_dict(self, attrs) -> dict:
        return {k: v for k, v in attrs}

    # ----- parser callbacks ---------------------------------------------

    def handle_starttag(self, tag: str, attrs):
        tag = tag.lower()
        ad = self._attrs_dict(attrs)
        self._tag_stack.append(tag)
        self._attrs_stack.append(ad)

        # ---- OneNote to-do checkbox ------------------------------------
        if tag == "input" and ad.get("type") == "checkbox":
            checked = "checked" in ad
            self._todo_checked = checked
            return

        if tag in ("p", "div"):
            data_tag = ad.get("data-tag", "")
            if "to-do" in data_tag:
                checked = "to-do:completed" in data_tag
                self._todo_checked = checked

        # ---- Headings --------------------------------------------------
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            level = int(tag[1])
            self._flush_inline()
            self._emit("\n" + "#" * level + " ")

        # ---- Lists -----------------------------------------------------
        elif tag in ("ul", "ol"):
            self._list_stack.append(tag)
            if tag == "ol":
                self._ol_counters.append(0)

        elif tag == "li":
            self._flush_inline()
            prefix = ""
            if self._list_stack:
                kind = self._list_stack[-1]
                if kind == "ul":
                    prefix = f"{self._indent()}- "
                else:
                    self._ol_counters[-1] += 1
                    n = self._ol_counters[-1]
                    prefix = f"{self._indent()}{n}. "
            self._emit("\n" + prefix)

        # ---- Table -----------------------------------------------------
        elif tag == "table":
            self._in_table = True
            self._table_rows = []
            self._header_row_done = False

        elif tag == "tr":
            self._current_row = []

        elif tag in ("td", "th"):
            self._current_cell = []

        # ---- Formatting ------------------------------------------------
        elif tag in ("b", "strong"):
            self._inline_buf.append("**")

        elif tag in ("i", "em"):
            self._inline_buf.append("*")

        elif tag in ("u",):
            self._inline_buf.append("<u>")

        elif tag in ("s", "strike", "del"):
            self._inline_buf.append("~~")

        elif tag == "code" and not self._in_pre:
            self._inline_buf.append("`")

        elif tag == "pre":
            self._in_pre = True
            self._pre_buf = []
            self._flush_inline()

        elif tag == "br":
            if self._in_pre:
                self._pre_buf.append("\n")
            elif self._in_table:
                self._current_cell.append(" ")
            else:
                self._inline_buf.append("\n")

        elif tag == "hr":
            self._flush_inline()
            self._emit("\n---\n")

        elif tag == "blockquote":
            self._flush_inline()
            self._emit("\n> ")

        # ---- Links & images --------------------------------------------
        elif tag == "a":
            self._inline_buf.append("[")

        elif tag == "img":
            src = ad.get("data-fullres-src") or ad.get("src", "")
            alt = ad.get("alt", "image")
            img_md = self._process_image(src, alt)
            if self._in_table:
                self._current_cell.append(img_md)
            else:
                self._inline_buf.append(img_md)

    def handle_endtag(self, tag: str):
        tag = tag.lower()

        if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._flush_inline()
            self._emit("\n")

        elif tag in ("p", "div"):
            if self._todo_checked is not None:
                box = "[x]" if self._todo_checked else "[ ]"
                self._emit(f"\n- {box} ")
                self._todo_checked = None
            self._flush_inline()
            if not self._in_table:
                self._emit("\n")

        elif tag in ("ul", "ol"):
            if self._list_stack:
                popped = self._list_stack.pop()
                if popped == "ol" and self._ol_counters:
                    self._ol_counters.pop()
            self._emit("\n")

        elif tag == "li":
            self._flush_inline()

        elif tag in ("b", "strong"):
            self._inline_buf.append("**")

        elif tag in ("i", "em"):
            self._inline_buf.append("*")

        elif tag in ("u",):
            self._inline_buf.append("</u>")

        elif tag in ("s", "strike", "del"):
            self._inline_buf.append("~~")

        elif tag == "code" and not self._in_pre:
            self._inline_buf.append("`")

        elif tag == "pre":
            code = "".join(self._pre_buf)
            self._emit(f"\n```\n{code}\n```\n")
            self._in_pre = False

        elif tag == "blockquote":
            self._flush_inline()
            self._emit("\n")

        elif tag == "a":
            href = ""
            if self._attrs_stack:
                href = self._attrs_stack[-1].get("href", "")
            self._inline_buf.append(f"]({href})")

        # ---- Table end -------------------------------------------------
        elif tag in ("td", "th"):
            self._current_row.append("".join(self._current_cell).strip())
            self._current_cell = []

        elif tag == "tr":
            self._table_rows.append(self._current_row)
            self._current_row = []

        elif tag == "table":
            self._flush_table()
            self._in_table = False

        # Pop stacks
        if self._tag_stack and self._tag_stack[-1] == tag:
            self._tag_stack.pop()
        if self._attrs_stack:
            self._attrs_stack.pop()

    def handle_data(self, data: str):
        if self._in_pre:
            self._pre_buf.append(data)
        elif self._in_table:
            self._current_cell.append(data)
        else:
            self._inline_buf.append(data)

    def handle_entityref(self, name: str):
        char = {"amp": "&", "lt": "<", "gt": ">", "quot": '"', "nbsp": " "}.get(name, f"&{name};")
        self.handle_data(char)

    def handle_charref(self, name: str):
        try:
            if name.startswith("x"):
                char = chr(int(name[1:], 16))
            else:
                char = chr(int(name))
        except ValueError:
            char = f"&#{name};"
        self.handle_data(char)

    # ----- table flushing -----------------------------------------------

    def _flush_table(self):
        if not self._table_rows:
            return
        # Determine column count
        col_count = max(len(row) for row in self._table_rows)
        # Pad rows
        for row in self._table_rows:
            while len(row) < col_count:
                row.append("")

        lines = []
        for i, row in enumerate(self._table_rows):
            line = "| " + " | ".join(cell.replace("|", "\\|") for cell in row) + " |"
            lines.append(line)
            if i == 0:
                sep = "| " + " | ".join("---" for _ in row) + " |"
                lines.append(sep)

        self._emit("\n" + "\n".join(lines) + "\n")

    # ----- image handling -----------------------------------------------

    def _process_image(self, src: str, alt: str) -> str:
        if not src:
            return ""

        # Already a data: URI — pass through.
        if src.startswith("data:"):
            return f"![{alt}]({src})"

        # Remote URL — fetch with the Graph token and inline as base64.
        if self.auth_token:
            try:
                r = request_with_retry(
                    "GET",
                    src,
                    headers={"Authorization": f"Bearer {self.auth_token}"},
                )
                mime = r.headers.get("Content-Type", "image/png").split(";")[0].strip()
                b64 = base64.b64encode(r.content).decode("ascii")
                return f"![{alt}](data:{mime};base64,{b64})"
            except Exception as e:
                print(f"    ⚠ image fetch failed for {src}: {e}", file=sys.stderr)

        return f"![{alt}]({src})"

    # ----- public API ---------------------------------------------------

    def convert(self, html: str) -> str:
        self.feed(html)
        self._flush_inline()
        md = "".join(self._md_parts)
        # Clean up excessive blank lines
        md = re.sub(r"\n{3,}", "\n\n", md).strip() + "\n"
        return md


# =========================================================================
#  Microsoft Graph API helpers
# =========================================================================

GRAPH_BASE = "https://graph.microsoft.com/v1.0"


def graph_get(endpoint: str, token: str, params: dict | None = None) -> dict | str:
    headers = {"Authorization": f"Bearer {token}"}
    r = request_with_retry("GET", f"{GRAPH_BASE}{endpoint}", headers=headers, params=params)
    ct = r.headers.get("Content-Type", "")
    if "json" in ct:
        return r.json()
    return r.text


def list_notebooks(token: str) -> list[dict]:
    data = graph_get("/me/onenote/notebooks", token)
    return data.get("value", [])


def list_sections(token: str, notebook_id: str) -> list[dict]:
    data = graph_get(f"/me/onenote/notebooks/{notebook_id}/sections", token)
    return data.get("value", [])


def list_pages(token: str, section_id: str) -> list[dict]:
    data = graph_get(f"/me/onenote/sections/{section_id}/pages", token)
    return data.get("value", [])


def get_page_content(token: str, page_id: str) -> str:
    return graph_get(f"/me/onenote/pages/{page_id}/content", token)


def sanitize_filename(name: str) -> str:
    name = re.sub(r'[<>:"/\\|?*]', "_", name)
    name = re.sub(r"\s+", "_", name).strip("_")
    return name or "untitled"


# =========================================================================
#  Conversion driver
# =========================================================================

def convert_html_string(html: str, auth_token: str | None = None) -> str:
    converter = OneNoteHTMLToMarkdown(auth_token=auth_token)
    return converter.convert(html)


def _matches(name: str, needle: str | None) -> bool:
    return needle is None or name.lower() == needle.lower()


def convert_from_api(
    token: str,
    output_dir: str,
    notebook_name: str | None = None,
    section_name: str | None = None,
    page_name: str | None = None,
):
    """Pull pages from Microsoft Graph and convert each to Markdown.

    Filters by display name are case-insensitive exact matches.
    """
    out = Path(output_dir)
    out.mkdir(parents=True, exist_ok=True)

    notebooks = list_notebooks(token)
    if not notebooks:
        print("No notebooks found for this account.", file=sys.stderr)
        sys.exit(1)

    notebooks = [nb for nb in notebooks if _matches(nb["displayName"], notebook_name)]
    if not notebooks:
        print(f"Notebook '{notebook_name}' not found.", file=sys.stderr)
        sys.exit(1)

    total = 0
    for nb in notebooks:
        nb_name = sanitize_filename(nb["displayName"])
        print(f"\n📓 Notebook: {nb['displayName']}")
        sections = list_sections(token, nb["id"])
        sections = [s for s in sections if _matches(s["displayName"], section_name)]

        for sec in sections:
            sec_name_safe = sanitize_filename(sec["displayName"])
            print(f"  📂 Section: {sec['displayName']}")
            pages = list_pages(token, sec["id"])
            pages = [p for p in pages if _matches(p.get("title", "Untitled"), page_name)]

            for page in pages:
                page_title = page.get("title", "Untitled")
                page_fn = sanitize_filename(page_title)
                md_dir = out / nb_name / sec_name_safe
                md_dir.mkdir(parents=True, exist_ok=True)
                md_path = md_dir / f"{page_fn}.md"

                html = get_page_content(token, page["id"])
                md = convert_html_string(html, auth_token=token)

                # Prepend a YAML front-matter header
                front = (
                    f"---\n"
                    f"title: \"{page_title}\"\n"
                    f"notebook: \"{nb['displayName']}\"\n"
                    f"section: \"{sec['displayName']}\"\n"
                    f"created: \"{page.get('createdDateTime', '')}\"\n"
                    f"modified: \"{page.get('lastModifiedDateTime', '')}\"\n"
                    f"---\n\n"
                )
                md_path.write_text(front + md, encoding="utf-8")
                print(f"    ✓ {page_title}  →  {md_path}")
                total += 1

    print(f"\nDone. {total} page(s) converted to {out}/")


# =========================================================================
#  CLI
# =========================================================================

def main():
    parser = argparse.ArgumentParser(
        description="Convert OneNote pages to Markdown via Microsoft Graph API.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--token", "-t", required=True,
                        help="Microsoft Graph API access token")
    parser.add_argument("--output", "-o", default="./markdown_output",
                        help="Output directory for Markdown files")
    parser.add_argument("--notebook", "-n", default=None,
                        help="Only convert notebooks with this display name")
    parser.add_argument("--section", "-s", default=None,
                        help="Only convert sections with this display name")
    parser.add_argument("--page", "-p", default=None,
                        help="Only convert pages with this display name (title)")

    args = parser.parse_args()
    convert_from_api(args.token, args.output, args.notebook, args.section, args.page)


if __name__ == "__main__":
    main()
