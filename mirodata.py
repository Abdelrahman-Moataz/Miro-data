"""
miro_export_with_tokens.py

Single-file Tkinter GUI that:
- Uses embedded ACCESS_TOKEN and REFRESH_TOKEN + CLIENT_ID/CLIENT_SECRET
- Auto-refreshes access token when expired
- Fetches all widgets from a Miro board (pagination)
- Extracts ALL text inside SHAPES (and other items too)
- Displays results in a table
- Exports to Excel

Usage:
1) pip install requests pandas openpyxl
2) python miro_export_with_tokens.py
3) Enter board id when prompted in the GUI (e.g. uXjVL6AzO3Q)
"""

import json
import time
import threading
from datetime import datetime
import re
from html import unescape

import pandas as pd
import requests
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

# ---------------------------
# EMBEDDED CREDENTIALS
# ---------------------------
CLIENT_ID = "Your-Data-Here"
CLIENT_SECRET = "Your-Data-Here"

# If you already saved tokens via this app once, you can leave these as-is.
# Otherwise paste your current tokens here the first time you run.
ACCESS_TOKEN = "Your-Data-Here"
REFRESH_TOKEN = "Your-Data-Here"

# Token runtime bookkeeping file
TOKEN_STORE_FILE = "embedded_token_store.json"
# ---------------------------

def save_tokens_to_store(access_token, refresh_token, expires_in=3600):
    data = {
        "access_token": access_token,
        "refresh_token": refresh_token,
        "expires_in": expires_in,
        "_saved_at": int(time.time())
    }
    with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f)

def load_tokens_from_store():
    try:
        with open(TOKEN_STORE_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return None

# initialize token store with embedded tokens (if not present)
if not load_tokens_from_store() and (ACCESS_TOKEN and REFRESH_TOKEN and "PASTE_" not in ACCESS_TOKEN):
    save_tokens_to_store(ACCESS_TOKEN, REFRESH_TOKEN, expires_in=3600)

def token_is_expired(token_info):
    if not token_info:
        return True
    saved_at = token_info.get("_saved_at", 0)
    expires_in = token_info.get("expires_in", 0)
    # treat as expired if within 60s of expiry
    return (time.time() - saved_at) > max(0, expires_in - 60)

def refresh_access_token():
    """
    Use the stored refresh token to get a fresh access token.
    Updates the token store file.
    """
    token_info = load_tokens_from_store()
    if not token_info:
        # last resort: try embedded refresh token
        if not REFRESH_TOKEN or "PASTE_" in REFRESH_TOKEN:
            raise RuntimeError("No refresh token available. Paste tokens at the top and try again.")
        token_info = {"refresh_token": REFRESH_TOKEN}
    refresh_tok = token_info.get("refresh_token", REFRESH_TOKEN)

    url = "https://api.miro.com/v2/oauth/token"
    payload = {
        "grant_type": "refresh_token",
        "refresh_token": refresh_tok,
        "client_id": CLIENT_ID,
        "client_secret": CLIENT_SECRET
    }
    r = requests.post(url, data=payload)
    if r.status_code != 200:
        raise RuntimeError(f"Failed to refresh token: {r.status_code} - {r.text}")
    data = r.json()
    # Ensure refresh_token preserved if not returned
    if "refresh_token" not in data:
        data["refresh_token"] = refresh_tok
    # Save with timestamp
    data["_saved_at"] = int(time.time())
    with open(TOKEN_STORE_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return data["access_token"]

def get_valid_access_token():
    toks = load_tokens_from_store()
    if toks and not token_is_expired(toks):
        return toks["access_token"]
    # else refresh (or use embedded if first run)
    if toks:
        return refresh_access_token()
    if ACCESS_TOKEN and "PASTE_" not in ACCESS_TOKEN:
        return ACCESS_TOKEN
    raise RuntimeError("No access token available. Paste tokens at the top and try again.")

# ---------------------------
# Helpers to extract plain text from HTML-ish content
# ---------------------------
_BR_TAG_RE = re.compile(r"(?i)<br\s*/?>")
_BLOCK_CLOSE_RE = re.compile(r"(?i)</(p|div|li|h[1-6]|tr)>")
_TAG_RE = re.compile(r"<[^>]+>")

def htmlish_to_text(s: str) -> str:
    """Convert Miro shape 'content' (often HTML-ish) to plain text."""
    if not isinstance(s, str):
        return ""
    # normalize line breaks for readability
    s = _BR_TAG_RE.sub("\n", s)
    s = _BLOCK_CLOSE_RE.sub("\n", s)
    s = _TAG_RE.sub("", s)
    s = unescape(s)
    # collapse excessive blank lines
    lines = [ln.strip() for ln in s.splitlines()]
    return "\n".join([ln for ln in lines if ln != ""]).strip()

# ---------------------------
# Miro data fetch (widgets)
# ---------------------------
def fetch_board_widgets(board_id, progress_callback=None):
    """
    Fetch all widgets from the board using /v2/boards/{board_id}/widgets with pagination.
    Returns list of widget dicts.
    """
    base_url = f"https://api.miro.com/v2/boards/{board_id}/widgets"
    url = base_url
    params = {"limit": 50}
    all_items = []

    while url:
        access_token = get_valid_access_token()
        headers = {"Authorization": f"Bearer {access_token}", "Accept": "application/json"}
        r = requests.get(url, headers=headers, params=params)
        if r.status_code == 401:
            # try refresh once then retry
            access_token = refresh_access_token()
            headers["Authorization"] = f"Bearer {access_token}"
            r = requests.get(url, headers=headers, params=params)
        if r.status_code == 404 and url.endswith("/widgets"):
            # Fallback for accounts that only support /items
            url = f"https://api.miro.com/v2/boards/{board_id}/items"
            params = {"limit": 50}
            continue
        if r.status_code != 200:
            raise RuntimeError(f"Failed to fetch widgets: {r.status_code} - {r.text}")

        data = r.json()
        items = data.get("data", [])
        all_items.extend(items)
        if progress_callback:
            progress_callback(len(all_items))
        next_link = data.get("links", {}).get("next")
        url = next_link

    return all_items

def get_text_from_item(item: dict) -> str:
    """
    Robust text extraction for many widget types, with special care for SHAPE content.
    - For SHAPE: often in item['data']['content'] as HTML; we strip tags to plain text.
    - For TEXT/STICKY_NOTE: item['text'] or item['content'].
    - For CARD: title/description.
    - Also checks nested dicts with 'content'/'text' fields.
    Returns a single plain-text string.
    """
    if not isinstance(item, dict):
        return ""

    # Gather possible text sources in priority order
    candidates = []

    # Common direct fields
    for k in ("text", "plainText", "title", "description"):
        v = item.get(k)
        if isinstance(v, str) and v.strip():
            candidates.append(("plain", v))

    # Miro SHAPE typical storage
    data_dict = item.get("data") or {}
    if isinstance(data_dict, dict):
        content = data_dict.get("content")
        if isinstance(content, str) and content.strip():
            candidates.append(("html", content))
        elif isinstance(content, dict):
            # sometimes nested dict with 'text'/'plainText'
            for k in ("text", "plainText", "content"):
                v = content.get(k)
                if isinstance(v, str) and v.strip():
                    # not sure if html or plain; treat as html to be safe
                    candidates.append(("html", v))

    # Some items expose 'content' at top level
    top_content = item.get("content")
    if isinstance(top_content, str) and top_content.strip():
        candidates.append(("html", top_content))
    elif isinstance(top_content, dict):
        for k in ("text", "plainText", "content"):
            v = top_content.get(k)
            if isinstance(v, str) and v.strip():
                candidates.append(("html", v))

    # Decide best candidate
    for kind, val in candidates:
        if kind == "plain":
            t = val.strip()
        else:
            t = htmlish_to_text(val)
        if t:
            return t

    return ""

def normalize_widget(item):
    row = {}
    row["id"] = item.get("id")
    row["type"] = (item.get("type") or "").upper()

    # === Key improvement: get ALL text from shapes (and others) ===
    row["text"] = get_text_from_item(item)

    # Metadata
    creator = item.get("createdBy") or {}
    row["createdBy"] = creator.get("id", "")
    row["createdAt"] = item.get("createdAt", "")
    row["modifiedAt"] = item.get("modifiedAt", "")

    # Position/bounds
    pos = item.get("position") or item.get("bounds") or {}
    if isinstance(pos, dict):
        row["x"] = pos.get("x", "")
        row["y"] = pos.get("y", "")
        row["width"] = pos.get("width", "")
        row["height"] = pos.get("height", "")
    else:
        row["x"] = row["y"] = row["width"] = row["height"] = ""
    return row

# ---------------------------
# Tkinter GUI
# ---------------------------
class App:
    def __init__(self, root):
        self.root = root
        root.title("Miro Board Exporter (Shape Text Included)")
        root.geometry("1100x650")

        topbar = tk.Frame(root)
        topbar.pack(fill=tk.X, padx=8, pady=6)

        # Token status
        self.login_lbl = tk.Label(topbar, text="Tokens: ready" if load_tokens_from_store() else "Tokens: using embedded")
        self.login_lbl.pack(side=tk.LEFT, padx=6)

        # Controls
        self.fetch_btn = tk.Button(topbar, text="Fetch Board Widgets", command=self.prompt_and_fetch)
        self.fetch_btn.pack(side=tk.LEFT, padx=6)

        self.export_btn = tk.Button(topbar, text="Export to Excel", command=self.export_excel, state=tk.DISABLED)
        self.export_btn.pack(side=tk.LEFT, padx=6)

        self.clear_btn = tk.Button(topbar, text="Clear", command=self.clear_table)
        self.clear_btn.pack(side=tk.LEFT, padx=6)

        self.only_shapes_var = tk.BooleanVar(value=False)
        self.only_shapes_chk = tk.Checkbutton(topbar, text="Show only SHAPE items", variable=self.only_shapes_var, command=self.filter_table_view)
        self.only_shapes_chk.pack(side=tk.LEFT, padx=8)

        self.progress_var = tk.StringVar(value="")
        self.progress_lbl = tk.Label(topbar, textvariable=self.progress_var)
        self.progress_lbl.pack(side=tk.RIGHT, padx=6)

        cols = ("id","type","text","createdBy","createdAt","modifiedAt","x","y","width","height")
        self.tree = ttk.Treeview(root, columns=cols, show="headings")
        for c in cols:
            self.tree.heading(c, text=c)
            width = 140
            if c == "text":
                width = 520
            self.tree.column(c, width=width, anchor=tk.W)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)

        vsb = ttk.Scrollbar(self.tree, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")

        self._last_rows = []  # full dataset for filtering

        # show current token expiry estimate
        toks = load_tokens_from_store()
        if toks:
            exp_info = toks.get("expires_in")
            saved = toks.get("_saved_at", 0)
            if exp_info:
                exp_dt = datetime.utcfromtimestamp(saved + exp_info)
                self.login_lbl.config(text=f"Token expires ~{exp_dt.isoformat()} UTC")

    def update_progress(self, text):
        self.progress_var.set(text)
        self.root.update_idletasks()

    def prompt_and_fetch(self):
        board_id = simpledialog.askstring("Board ID", "Enter Miro board ID (from board URL):", parent=self.root)
        if not board_id:
            return
        # sanitize board_id (remove trailing '=' or params)
        board_id = board_id.split("?")[0].strip()
        while board_id.endswith("="):
            board_id = board_id[:-1]
        thread = threading.Thread(target=self.fetch_and_display, args=(board_id,), daemon=True)
        thread.start()

    def fetch_and_display(self, board_id):
        try:
            self.update_progress("Fetching...")
            def cb(count):
                self.update_progress(f"Fetched {count} items...")
            items = fetch_board_widgets(board_id, progress_callback=cb)

            rows = [normalize_widget(it) for it in items]
            self._last_rows = rows

            self.refresh_table()
            self.export_btn.config(state=tk.NORMAL if rows else tk.DISABLED)
            self.update_progress(f"Done — {len(rows)} items.")
        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.update_progress("Error")

    def refresh_table(self):
        """Apply current filter and display rows."""
        self.clear_table(keep_data=True)
        only_shapes = self.only_shapes_var.get()
        for r in self._last_rows:
            if only_shapes and (r.get("type","").upper() != "SHAPE"):
                continue
            self.tree.insert("", tk.END, values=(
                r.get("id",""),
                r.get("type",""),
                (r.get("text","")[:4000] if r.get("text") else ""),
                r.get("createdBy",""),
                r.get("createdAt",""),
                r.get("modifiedAt",""),
                r.get("x",""),
                r.get("y",""),
                r.get("width",""),
                r.get("height",""),
            ))

    def filter_table_view(self):
        self.refresh_table()

    def export_excel(self):
        if not self._last_rows:
            messagebox.showwarning("No data", "No data to export.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel","*.xlsx")])
        if not path:
            return
        # Respect filter choice
        rows = self._last_rows
        if self.only_shapes_var.get():
            rows = [r for r in rows if (r.get("type","").upper() == "SHAPE")]
        df = pd.DataFrame(rows)
        df.to_excel(path, index=False)
        messagebox.showinfo("Saved", f"Saved {len(df)} rows to {path}")

    def clear_table(self, keep_data=False):
        for i in self.tree.get_children():
            self.tree.delete(i)
        if not keep_data:
            self._last_rows = []
            self.export_btn.config(state=tk.DISABLED)

def main():
    root = tk.Tk()
    app = App(root)
    root.mainloop()

if __name__ == "__main__":
    main()
