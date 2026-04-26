# OneNote → Markdown

A single-file Python script that pulls OneNote pages from Microsoft Graph and
converts them to Markdown. Images are fetched with your access token and
embedded inline as base64 `data:` URIs, so each `.md` file is self-contained
(no sidecar image folders).

## Requirements

- [`uv`](https://docs.astral.sh/uv/) (the script uses an inline PEP-723
  dependency block, so `uv` handles the Python version and `requests` for you)
- A Microsoft account with OneNote notebooks
- A Microsoft Graph access token with the `Notes.Read` scope (see below)

## Get an access token via Graph Explorer

The fastest way to get a token for personal use:

1. Open <https://developer.microsoft.com/graph/graph-explorer>.
2. Click **Sign in** (top-left) and authenticate with the Microsoft account
   that owns the notebooks you want to export.
3. Click the **Modify permissions** tab and consent to **`Notes.Read`** (or
   `Notes.Read.All` if you also need shared notebooks). You may need to click
   **Consent** next to the row.
4. Run any sample query, e.g. `GET https://graph.microsoft.com/v1.0/me`, to
   make sure the session is live.
5. Click the **Access token** tab and copy the token. It is a long JWT string
   starting with `eyJ...`.

> Tokens from Graph Explorer are short-lived (~1 hour). For a long export
> grab a fresh token right before running the script.

## Usage

Export everything:

```sh
uv run onenote_to_markdown.py --token "$TOKEN" --output ./markdown_output
```

Filter by notebook / section / page (case-insensitive exact match on display
name; filters compose):

```sh
# A single notebook
uv run onenote_to_markdown.py --token "$TOKEN" --notebook "Personal Notes"

# A specific section inside a notebook
uv run onenote_to_markdown.py --token "$TOKEN" \
    --notebook "Personal Notes" --section "Recipes"

# A single page by title
uv run onenote_to_markdown.py --token "$TOKEN" --page "Vývoz popelnic"
```

It is convenient to put the token in an env var so it does not land in shell
history:

```sh
read -s TOKEN   # paste the token, press enter
export TOKEN
uv run onenote_to_markdown.py --token "$TOKEN" --output ./markdown_output
```

## CLI reference

| Flag | Description |
| --- | --- |
| `--token`, `-t` | Microsoft Graph access token (**required**) |
| `--output`, `-o` | Output directory (default `./markdown_output`) |
| `--notebook`, `-n` | Only convert notebooks with this display name |
| `--section`, `-s` | Only convert sections with this display name |
| `--page`, `-p` | Only convert pages with this title |

## Output layout

```
<output>/
  <Notebook Name>/
    <Section Name>/
      <Page Title>.md
```

Each `.md` starts with a YAML front-matter block (`title`, `notebook`,
`section`, `created`, `modified`) and embeds images inline as base64. Spaces
in folder/file names are replaced with underscores; characters illegal on
common filesystems are replaced with `_`.

## What gets converted

- Headings, paragraphs, lists (incl. nested ordered/unordered)
- Tables (with header separator)
- Inline formatting: bold, italic, underline (`<u>`), strikethrough, inline code
- Code blocks (`<pre>`)
- Links
- OneNote to-do tags → `- [ ]` / `- [x]` checkboxes
- Images: prefers `data-fullres-src` over `src`, fetches with the Bearer
  token, inlines as `data:image/<type>;base64,...`. If a fetch fails the
  original URL is left in the Markdown so the breakage is visible.

## Troubleshooting

- **`401 Unauthorized`** — token expired or missing the `Notes.Read` scope.
  Grab a fresh one from Graph Explorer.
- **Image links look like raw `https://graph.microsoft.com/...` URLs** — the
  image fetch failed (usually expired token mid-run). Re-export that page
  with a fresh token.
- **Notebook/section/page not found** — filters are exact (case-insensitive)
  matches on the display name. Run without filters once to see the exact
  names the API returns.
