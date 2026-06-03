"""
Outlook Follow-Up Tool
Scans Sent Items for TO emails → checks for replies → sends follow-up to non-repliers
"""

import win32com.client
import pythoncom
import tkinter as tk
from tkinter import scrolledtext, filedialog, messagebox, ttk
import threading
import time
import os
import re
import random
import json
from datetime import datetime, date, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
import urllib.request
import urllib.error

# ── Config file ───────────────────────────────────────────────────────────────
CONFIG_FILE = os.path.join(os.path.expanduser("~"), ".outlook_followup_config.json")
DONE_FILE   = os.path.join(os.path.expanduser("~"), "followup_already_sent.txt")

EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}")

EXCLUDED_ACCOUNTS = {
    "tdavid.magnum@gmail.com",
    "chrisjones.magnum@gmail.com",
}

# ── Groq API ──────────────────────────────────────────────────────────────────
GROQ_API_URL = "https://api.groq.com/openai/v1/chat/completions"
GROQ_MODELS_DEFAULT = [
    "llama-3.1-8b-instant",
    "llama3-8b-8192",
    "llama3-70b-8192",
    "gemma2-9b-it",
    "mixtral-8x7b-32768",
    "meta-llama/llama-4-scout-17b-16e-instruct",
    "meta-llama/llama-4-maverick-17b-16e-instruct",
    "llama-3.3-70b-versatile",
    "llama-3.1-70b-versatile",
    "deepseek-r1-distill-llama-70b",
]
GROQ_MODEL = GROQ_MODELS_DEFAULT[0]   # default

def groq_fetch_models(api_key):
    """Fetch live model list from Groq API. Returns list of model IDs or empty list."""
    headers = {"Authorization": f"Bearer {api_key}"}
    try:
        import requests as _req
        r = _req.get("https://api.groq.com/openai/v1/models",
                     headers=headers, timeout=10)
        if r.status_code == 200:
            data = r.json()
            ids = sorted([m["id"] for m in data.get("data", [])
                          if m.get("object") == "model"])
            return ids if ids else []
    except ImportError:
        pass
    except Exception:
        pass
    try:
        req = urllib.request.Request(
            "https://api.groq.com/openai/v1/models",
            headers=headers, method="GET")
        with urllib.request.urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            ids = sorted([m["id"] for m in data.get("data", [])
                          if m.get("object") == "model"])
            return ids if ids else []
    except Exception:
        return []
_groq_cache  = {}   # {orig_subject: generated_body}  — avoid re-calling for same email

def groq_call_raw(api_key, prompt, model=None):
    """
    Low-level Groq HTTP call. Returns (body_text, error_string).
    Uses requests if available, falls back to urllib.
    """
    use_model = model or GROQ_MODEL
    payload = json.dumps({
        "model":       use_model,
        "max_tokens":  150,
        "temperature": 0.4,
        "messages":    [{"role": "user", "content": prompt}]
    }).encode("utf-8")

    headers = {
        "Content-Type":  "application/json",
        "Authorization": f"Bearer {api_key}",
    }

    # Try requests first (better SSL on Windows)
    try:
        import requests as _req
        r = _req.post(GROQ_API_URL, data=payload, headers=headers, timeout=20)
        if r.status_code != 200:
            try:
                err_msg = r.json().get("error", {}).get("message", r.text[:150])
            except Exception:
                err_msg = r.text[:150]
            return None, f"HTTP {r.status_code} [{use_model}]: {err_msg}"
        data = r.json()
        return data["choices"][0]["message"]["content"].strip(), None
    except ImportError:
        pass   # requests not installed — fall through to urllib
    except Exception as e:
        return None, f"requests error: {e}"

    # Fallback: urllib
    try:
        req = urllib.request.Request(
            GROQ_API_URL, data=payload, headers=headers, method="POST")
        with urllib.request.urlopen(req, timeout=20) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            return data["choices"][0]["message"]["content"].strip(), None
    except urllib.error.HTTPError as e:
        body = e.read().decode("utf-8", errors="replace")[:150]
        try:
            err_msg = json.loads(body).get("error", {}).get("message", body)
        except Exception:
            err_msg = body
        return None, f"HTTP {e.code} [{use_model}]: {err_msg}"
    except Exception as e:
        return None, f"urllib error: {e}"


def groq_generate_followup(api_key, orig_subject, orig_body, log_fn=None, model=None):
    """
    Call Groq to analyse the original email and write a SHORT targeted follow-up.
    Returns (body_text, error_string).  body_text is None on failure.
    """
    if not api_key:
        return None, "No API key"
    cache_key = orig_subject.strip().lower()
    if cache_key in _groq_cache:
        return _groq_cache[cache_key], None

    # Strip quoted/forwarded sections to keep prompt small
    clean_body = re.split(r'----+\s*Original', orig_body, flags=re.IGNORECASE)[0].strip()
    clean_body = clean_body[:800]

    # Pick a varied opening line so each email feels different
    _OPENING_LINES = [
        "Just circling back on my previous email.",
        "Wanted to check in on my last note.",
        "Reaching out again in case my previous email got buried.",
        "Following up briefly — I wanted to make sure this reached you.",
        "I wanted to touch base one more time.",
        "Checking back in on the email I sent recently.",
        "I know inboxes get busy — just wanted to resurface this.",
        "Dropping a quick follow-up on my earlier message.",
        "Coming back to you one more time on this.",
        "I sent this over recently and wanted to make sure it didn't slip through.",
        "Circling back on what I sent — just wanted to make sure it reached you.",
        "Popping back into your inbox briefly.",
        "Quick follow-up on the note I sent your way.",
        "I wanted to resurface my previous email in case the timing was off.",
        "Getting back in touch about what I shared earlier.",
    ]
    import hashlib as _hashlib
    _opener_idx = int(_hashlib.md5(cache_key.encode()).hexdigest(), 16) % len(_OPENING_LINES)
    chosen_opener = _OPENING_LINES[_opener_idx]

    prompt = (
        "You are writing a short B2B sales follow-up email.\n"
        "Read the original email below carefully and extract:\n"
        "  A. The RECIPIENT'S business/industry (what they do — e.g. accounting firm serving cannabis businesses)\n"
        "  B. The TARGET AUDIENCE of the contact list (who the list contains — e.g. cannabis business owners, CFOs)\n"
        "\n"
        "CRITICAL RULES about what we sell:\n"
        "  - We ONLY sell verified B2B contact lists / lead databases.\n"
        "  - NEVER describe the recipient's service (accounting, tax, healthcare, etc.) as our product.\n"
        "  - ALWAYS use 'a verified contact list OF [job titles]' — use 'of', NOT 'for'.\n"
        "  - CORRECT:   'We have a verified contact list of cannabis business owners, CFOs, and Financial Directors.'\n"
        "  - INCORRECT: 'We have a verified contact list for cannabis businesses.'\n"
        "\n"
        "Write the follow-up body using EXACTLY this structure:\n"
        "\n"
        f"Sentence 1 — Use EXACTLY this opener (do not change it): {chosen_opener}\n"
        "Sentence 2 — One natural sentence connecting the recipient's business to our list. Examples:\n"
        "  'Since your firm serves the cannabis and CBD/hemp industry, our verified contact list of cannabis business owners and finance executives may be relevant to your outreach.'\n"
        "  'Given that your team provides accounting services to dental practices, our verified contact list of dental office owners and practice managers may be a strong fit.'\n"
        "  'We maintain a verified contact list of [job titles from the original email] that may support your business development efforts.'\n"
        "Sentence 3 — Ask: 'Would it be okay if I shared a sample and pricing for your review?'\n"
        "Sentence 4 — End with exactly: 'Happy to answer any questions.'\n"
        "\n"
        "FORMAT RULES:\n"
        "- Each sentence on its own line, with a blank line between each sentence.\n"
        "- NO greeting, NO bullet points, NO subject line, plain text only.\n"
        "- Total: exactly 4 sentences.\n"
        "\n"
        f"ORIGINAL SUBJECT: {orig_subject}\n"
        f"ORIGINAL BODY:\n{clean_body}\n"
        "\n"
        "Output ONLY the 4-sentence follow-up body. Nothing else."
    )

    text, err = groq_call_raw(api_key, prompt, model=model)
    if err:
        if log_fn:
            log_fn(f"  ❌ Groq error: {err}")
        return None, err

    # Safety net: if Groq ignored the opener, inject it
    first_line = text.split("\n")[0].strip().lower()
    if not any(first_line.startswith(w) for w in
               ["just ", "wanted ", "reaching ", "following ", "i wanted", "checking",
                "i know", "dropping", "coming ", "i sent", "circling", "popping",
                "quick ", "getting "]):
        text = chosen_opener + "\n\n" + text

    # Safety net: if Groq returned all sentences on one line, split them
    if "\n\n" not in text:
        sentences = re.split(r'(?<=[.!?])\s+(?=[A-Z])', text.strip())
        text = "\n\n".join(s.strip() for s in sentences if s.strip())

    _groq_cache[cache_key] = text
    return text, None


# ── Follow-up subject/body pools ──────────────────────────────────────────────
# Subject is always: "Following up — {original subject}"
_FOLLOWUP_SUBJECT_TEMPLATE = "Following up — {orig_subject}"

_FOLLOWUP_BODIES = [
    "Hi,\n\nFollowing up on my previous email. Would this be relevant for your team?\n\nWould it be okay if I shared a sample and pricing for your review?\n\nHappy to answer any questions.",
    "Hi,\n\nFollowing up in case my last note got lost in your inbox. Is this something your team could benefit from?\n\nWould it be okay if I sent over a sample and pricing?\n\nHappy to answer any questions.",
    "Hi,\n\nFollowing up on my earlier message. I wanted to make sure it reached you.\n\nWould it be okay if I shared a quick sample and pricing?",
    "Hi,\n\nFollowing up briefly — I reached out a little while ago and did not hear back.\n\nWould this be a good fit for your team?\n\nCan I share a sample and pricing for your review?",
    "Hi,\n\nFollowing up on what I sent over. Just wanted to check if you had a moment to take a look.\n\nCan I share a sample and pricing to give you a better idea?\n\nHappy to answer any questions.",
    "Hi,\n\nFollowing up to see if my previous message was helpful. If the timing is not right, no worries at all.\n\nWhen you are ready, can I share a sample and pricing?",
    "Hi,\n\nFollowing up on my note from a few days ago. I believe what I shared could genuinely add value for your team.\n\nCan I share a sample and pricing for your consideration?",
    "Hi,\n\nFollowing up — I know inboxes get busy, so I wanted to make sure my previous email did not get overlooked.\n\nI would be happy to share a sample and pricing at your convenience.",
    "Hi,\n\nFollowing up on my earlier outreach. Even a quick yes or no would be very helpful.\n\nCan I share a sample and pricing for your review?\n\nThank you for your time.",
    "Hi,\n\nFollowing up to touch base. I sent something over recently that I think could be relevant to what your team is working on.\n\nCan I share a sample and pricing for your review?",
    "Hi,\n\nFollowing up on my previous note. Just wanted to check if you had a chance to review it.\n\nI would be happy to share a sample and pricing at a time that suits you.",
    "Hi,\n\nFollowing up on the email I sent. I would love the opportunity to connect.\n\nCan I share a sample and pricing to help you decide?\n\nPlease feel free to reach out.",
    "Hi,\n\nFollowing up quickly — I wanted to make sure my previous message did not slip through the cracks.\n\nCan I share a sample and pricing for your review?\n\nHappy to answer any questions.",
    "Hi,\n\nFollowing up on my recent outreach. If this is not relevant, no problem at all — just let me know.\n\nIf it is, can I share a sample and pricing?",
    "Hi,\n\nFollowing up on what I sent over last time. I think there could be a good fit here for your team.\n\nWould it be okay if I shared a sample and pricing for your review?",
    "Hi,\n\nFollowing up on my previous email. I wanted to circle back in case you had any questions.\n\nI am happy to share a sample and pricing at your convenience.",
    "Hi,\n\nFollowing up to see if my last email was useful.\n\nCan I share a sample and pricing to give you a clearer picture?\n\nJust say the word.",
    "Hi,\n\nFollowing up briefly on my earlier message. Does this sound like something worth exploring?\n\nCan I share a sample and pricing for your consideration?\n\nHappy to answer any questions.",
    "Hi,\n\nFollowing up on my previous outreach. I wanted to check in one more time.\n\nWould this be relevant for your business?\n\nCan I share a sample and pricing for your review?",
    "Hi,\n\nFollowing up on the email I sent a while back. If the timing was off before, perhaps now is a better moment.\n\nCan I share a sample and pricing to help you evaluate?\n\nHappy to answer any questions.",
]

_UNSUB_LINES = [
    "To opt out of future messages, reply with Remove.",
    "If not relevant, reply with Unsubscribe.",
    "To stop receiving these, reply with No Thanks.",
    "Not interested? Reply with Remove Me.",
]

# ── Subjects that identify THIS tool's own follow-up emails ──────────────────
_OWN_FOLLOWUP_MARKERS = {
    "following up —",
    "following up",
}


def is_own_followup(subject):
    """Returns True if this email was sent by this tool (skip it to avoid looping)."""
    s = (subject or "").lower().strip()
    return any(marker in s for marker in _OWN_FOLLOWUP_MARKERS)

def _pick(pool, seed=""):
    import hashlib
    h = int(hashlib.md5((seed + str(len(pool))).encode()).hexdigest(), 16)
    return pool[h % len(pool)]

def email_to_name(email):
    return email.split("@")[0].replace(".", " ").title()

def load_done_list():
    if not os.path.exists(DONE_FILE):
        return set()
    with open(DONE_FILE, "r", encoding="utf-8") as f:
        return set(line.strip().lower() for line in f if line.strip())

def save_done(email_addr, orig_email):
    """Save email+original_subject combo so we don't follow up twice."""
    key = f"{email_addr.lower()}||{orig_email.lower()}"
    with open(DONE_FILE, "a", encoding="utf-8") as f:
        f.write(key + "\n")

def is_done(done_set, recipient, orig_subject):
    key = f"{recipient.lower()}||{orig_subject.lower()}"
    return key in done_set


# ═══════════════════════════════════════════════════════════════════════════════
class FollowUpApp:
    def __init__(self, root):
        self.root = root
        self.root.title("📬 Outlook Follow-Up Tool — Worldwidelead")
        self.root.geometry("1100x800")
        self.root.configure(bg="#1A252F")

        self.running      = False
        self.stop_flag    = False
        self.outlook_lock = threading.Lock()

        # Settings vars
        self.days_threshold   = tk.IntVar(value=0)
        self.max_followups    = tk.IntVar(value=500)
        self.delay_min        = tk.DoubleVar(value=5.0)
        self.delay_max        = tk.DoubleVar(value=12.0)
        self.custom_subject   = tk.StringVar(value="")
        self.custom_body_text = ""
        self.send_mode        = tk.StringVar(value="MANUAL")
        self.skip_undelivered = tk.BooleanVar(value=True)
        self.use_custom       = tk.BooleanVar(value=False)
        self.use_groq         = tk.BooleanVar(value=False)
        self.groq_key         = tk.StringVar(value="")
        self.groq_model       = tk.StringVar(value=GROQ_MODELS_DEFAULT[0])

        # Account checkboxes
        self.account_vars = {}   # {email: IntVar}

        # Date selection (populated after scan)
        self.date_vars      = {}   # {date_str: BooleanVar}
        self.eligible_cache = []   # full eligible list from last scan

        self.create_ui()
        self.load_config()
        self.root.after(1000, self.load_accounts)
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    # ── UI ────────────────────────────────────────────────────────────────────
    def create_ui(self):
        # ── Header ──
        hdr = tk.Frame(self.root, bg="#117A65", height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="📬  OUTLOOK FOLLOW-UP TOOL",
                 font=("Segoe UI", 16, "bold"), bg="#117A65", fg="white"
                 ).pack(side="left", padx=16, pady=10)
        tk.Label(hdr, text="Scans Sent Items → finds no-reply TO emails → sends follow-up",
                 font=("Segoe UI", 9), bg="#117A65", fg="#A9DFBF"
                 ).pack(side="left")

        # ── Main layout ──
        body = tk.Frame(self.root, bg="#1A252F")
        body.pack(fill="both", expand=True, padx=10, pady=8)

        left  = tk.Frame(body, bg="#1A252F", width=400)
        left.pack(side="left", fill="y", padx=(0, 8))
        left.pack_propagate(False)

        right = tk.Frame(body, bg="#1A252F")
        right.pack(side="left", fill="both", expand=True)

        # ── LEFT: Accounts ──
        acc_lf = tk.LabelFrame(left, text=" Select Sending Accounts ",
                               bg="#1A252F", fg="#A9DFBF", font=("Arial", 8, "bold"))
        acc_lf.pack(fill="x", pady=(0, 8))

        acc_canvas = tk.Canvas(acc_lf, height=130, bg="#212F3C", highlightthickness=0)
        acc_scroll = tk.Scrollbar(acc_lf, orient="vertical", command=acc_canvas.yview)
        self.accounts_inner = tk.Frame(acc_canvas, bg="#212F3C")
        self.accounts_inner.bind("<Configure>",
            lambda e: acc_canvas.configure(scrollregion=acc_canvas.bbox("all")))
        acc_canvas.create_window((0, 0), window=self.accounts_inner, anchor="nw")
        acc_canvas.configure(yscrollcommand=acc_scroll.set)
        acc_canvas.pack(side="left", fill="both", expand=True)
        acc_scroll.pack(side="right", fill="y")

        # ── LEFT: Settings ──
        sett_lf = tk.LabelFrame(left, text=" Follow-Up Settings ",
                                bg="#1A252F", fg="#A9DFBF", font=("Arial", 8, "bold"))
        sett_lf.pack(fill="x", pady=(0, 8))

        def row(parent, r, label, widget_fn):
            tk.Label(parent, text=label, bg="#1A252F", fg="#D5D8DC",
                     font=("Arial", 8), anchor="w", width=22).grid(
                     row=r, column=0, sticky="w", padx=8, pady=3)
            widget_fn(parent, r)

        row(sett_lf, 0, "Follow up after (days):", lambda p, r:
            tk.Entry(p, textvariable=self.days_threshold, width=6,
                     font=("Arial", 10, "bold")).grid(row=r, column=1, sticky="w", pady=3))

        row(sett_lf, 1, "Max follow-ups this run:", lambda p, r:
            tk.Entry(p, textvariable=self.max_followups, width=6,
                     font=("Arial", 10, "bold")).grid(row=r, column=1, sticky="w", pady=3))

        row(sett_lf, 2, "Delay Min (sec):", lambda p, r:
            tk.Entry(p, textvariable=self.delay_min, width=6,
                     font=("Arial", 10, "bold")).grid(row=r, column=1, sticky="w", pady=3))

        row(sett_lf, 3, "Delay Max (sec):", lambda p, r:
            tk.Entry(p, textvariable=self.delay_max, width=6,
                     font=("Arial", 10, "bold")).grid(row=r, column=1, sticky="w", pady=3))

        tk.Checkbutton(sett_lf, text="Skip Undelivered emails",
                       variable=self.skip_undelivered,
                       bg="#1A252F", fg="#D5D8DC", selectcolor="#1A252F",
                       font=("Arial", 8)
                       ).grid(row=4, column=0, columnspan=2, sticky="w", padx=8, pady=3)

        # ── LEFT: Custom template ──
        tmpl_lf = tk.LabelFrame(left, text=" Follow-Up Template (optional) ",
                                bg="#1A252F", fg="#A9DFBF", font=("Arial", 8, "bold"))
        tmpl_lf.pack(fill="x", pady=(0, 8))

        tk.Checkbutton(tmpl_lf, text="Use custom template (else auto-rotate)",
                       variable=self.use_custom,
                       bg="#1A252F", fg="#D5D8DC", selectcolor="#1A252F",
                       font=("Arial", 8)
                       ).pack(anchor="w", padx=6, pady=(4, 0))

        tk.Label(tmpl_lf, text="Subject:", bg="#1A252F", fg="#D5D8DC",
                 font=("Arial", 8)).pack(anchor="w", padx=6)
        tk.Entry(tmpl_lf, textvariable=self.custom_subject, width=46,
                 font=("Arial", 8)).pack(padx=6, pady=(0, 4), fill="x")

        tk.Label(tmpl_lf, text="Body:", bg="#1A252F", fg="#D5D8DC",
                 font=("Arial", 8)).pack(anchor="w", padx=6)
        self.body_text = tk.Text(tmpl_lf, height=6, width=46,
                                 font=("Consolas", 8), bg="#212F3C", fg="white",
                                 insertbackground="white")
        self.body_text.pack(padx=6, pady=(0, 6), fill="x")
        self.body_text.insert("1.0",
            "Hi,\n\nFollowing up on my previous email. "
            "Would this be relevant for your team?\n\nHappy to answer any questions.")


        # ── LEFT: Groq AI follow-up ──
        groq_lf = tk.LabelFrame(left, text=" 🤖 Groq AI Follow-Up (optional) ",
                                bg="#1A252F", fg="#F39C12", font=("Arial", 8, "bold"))
        groq_lf.pack(fill="x", pady=(0, 8))

        tk.Checkbutton(groq_lf, text="Use Groq AI to write targeted follow-up",
                       variable=self.use_groq,
                       bg="#1A252F", fg="#F8C471", selectcolor="#1A252F",
                       font=("Arial", 8)
                       ).pack(anchor="w", padx=6, pady=(4, 0))

        tk.Label(groq_lf, text="Groq API Key:", bg="#1A252F", fg="#D5D8DC",
                 font=("Arial", 8)).pack(anchor="w", padx=6)

        key_row = tk.Frame(groq_lf, bg="#1A252F")
        key_row.pack(fill="x", padx=6, pady=(0, 4))
        tk.Entry(key_row, textvariable=self.groq_key, show="*",
                 font=("Consolas", 8), bg="#212F3C", fg="#F8C471",
                 insertbackground="white").pack(side="left", fill="x", expand=True)
        tk.Button(key_row, text="🧪 Test", bg="#784212", fg="white",
                  font=("Arial", 8, "bold"), relief="flat", cursor="hand2",
                  command=self._test_groq_key).pack(side="left", padx=(4, 0))

        self.groq_status_lbl = tk.Label(groq_lf, text="", bg="#1A252F",
                                        font=("Arial", 7, "italic"))
        self.groq_status_lbl.pack(anchor="w", padx=6, pady=(0, 2))

        model_row = tk.Frame(groq_lf, bg="#1A252F")
        model_row.pack(fill="x", padx=6, pady=(0, 4))
        tk.Label(model_row, text="Model:", bg="#1A252F", fg="#D5D8DC",
                 font=("Arial", 8), width=7, anchor="w").pack(side="left")
        self.model_menu = ttk.Combobox(model_row, textvariable=self.groq_model,
                                  values=GROQ_MODELS_DEFAULT, state="readonly",
                                  font=("Consolas", 7), width=28)
        self.model_menu.pack(side="left", fill="x", expand=True)
        tk.Button(model_row, text="🔄", bg="#1A252F", fg="#A9DFBF",
                  font=("Arial", 9), relief="flat", cursor="hand2",
                  command=self._fetch_groq_models).pack(side="left", padx=(2,0))

        # ── LEFT: Scan Stats ──
        stat_lf = tk.LabelFrame(left, text=" Scan Results ",
                                bg="#1A252F", fg="#A9DFBF", font=("Arial", 8, "bold"))
        stat_lf.pack(fill="x", pady=(0, 8))

        stat_grid = tk.Frame(stat_lf, bg="#1A252F")
        stat_grid.pack(fill="x", padx=8, pady=6)

        def stat_box(parent, col, label, color):
            f = tk.Frame(parent, bg="#212F3C", relief="solid", bd=1)
            f.grid(row=0, column=col, padx=4, pady=2, sticky="ew")
            parent.columnconfigure(col, weight=1)
            tk.Label(f, text=label, bg="#212F3C", fg="#ABB2B9",
                     font=("Arial", 7, "bold")).pack(pady=(4,0))
            lbl = tk.Label(f, text="0", bg="#212F3C", fg=color,
                           font=("Arial", 18, "bold"))
            lbl.pack(pady=(0,4))
            return lbl

        self.stat_scanned   = stat_box(stat_grid, 0, "SCANNED",    "#3498DB")
        self.stat_eligible  = stat_box(stat_grid, 1, "ELIGIBLE",   "#F39C12")
        self.stat_sent      = stat_box(stat_grid, 2, "SENT",       "#2ECC71")
        self.stat_skipped   = stat_box(stat_grid, 3, "SKIPPED",    "#E74C3C")

        # ── LEFT: Buttons ──
        btn_frame = tk.Frame(left, bg="#1A252F")
        btn_frame.pack(fill="x")

        tk.Button(btn_frame, text="🔍  SCAN DATES",
                  bg="#1F618D", fg="white", font=("Arial", 10, "bold"),
                  height=2, relief="flat", cursor="hand2",
                  command=self.start_scan_only
                  ).pack(fill="x", pady=(0, 4))

        tk.Button(btn_frame, text="🗑  CLEAR DONE LIST (re-follow-up all)",
                  bg="#784212", fg="white", font=("Arial", 8, "bold"),
                  relief="flat", cursor="hand2",
                  command=self.clear_done_list
                  ).pack(fill="x", pady=(0, 4))

        tk.Button(btn_frame, text="⛔  STOP",
                  bg="#922B21", fg="white", font=("Arial", 10, "bold"),
                  height=2, relief="flat", cursor="hand2",
                  command=self.stop
                  ).pack(fill="x")

        self.status_lbl = tk.Label(left, text="Ready", bg="#1A252F",
                                   fg="#A9DFBF", font=("Arial", 8, "italic"))
        self.status_lbl.pack(pady=4)

        # ── RIGHT top: Date selector ──
        date_hdr = tk.Frame(right, bg="#1A252F")
        date_hdr.pack(fill="x", pady=(0, 4))
        tk.Label(date_hdr, text="📅  SELECT DATES TO FOLLOW UP",
                 bg="#1A252F", fg="#A9DFBF", font=("Segoe UI", 9, "bold")
                 ).pack(side="left")

        date_btn_frame = tk.Frame(date_hdr, bg="#1A252F")
        date_btn_frame.pack(side="right")
        tk.Button(date_btn_frame, text="☑ All", bg="#1E5F74", fg="white",
                  font=("Arial", 7, "bold"), relief="flat", cursor="hand2",
                  command=self._select_all_dates).pack(side="left", padx=2)
        tk.Button(date_btn_frame, text="☐ None", bg="#4A235A", fg="white",
                  font=("Arial", 7, "bold"), relief="flat", cursor="hand2",
                  command=self._deselect_all_dates).pack(side="left", padx=2)
        tk.Button(date_btn_frame, text="🔍 SCAN ONLY", bg="#1F618D", fg="white",
                  font=("Arial", 8, "bold"), relief="flat", cursor="hand2",
                  command=self.start_scan_only).pack(side="left", padx=(8,2))
        tk.Button(date_btn_frame, text="📨 SEND SELECTED", bg="#117A65", fg="white",
                  font=("Arial", 8, "bold"), relief="flat", cursor="hand2",
                  command=self.send_selected_dates).pack(side="left", padx=2)

        # Date table with scrollbar
        date_outer = tk.Frame(right, bg="#1A252F")
        date_outer.pack(fill="x", pady=(0, 6))

        date_canvas = tk.Canvas(date_outer, height=200, bg="#0D1B2A", highlightthickness=0)
        date_scroll = tk.Scrollbar(date_outer, orient="vertical", command=date_canvas.yview)
        self.dates_inner = tk.Frame(date_canvas, bg="#0D1B2A")
        self.dates_inner.bind("<Configure>",
            lambda e: date_canvas.configure(scrollregion=date_canvas.bbox("all")))
        date_canvas.create_window((0, 0), window=self.dates_inner, anchor="nw")
        date_canvas.configure(yscrollcommand=date_scroll.set)
        date_canvas.pack(side="left", fill="both", expand=True)
        date_scroll.pack(side="right", fill="y")

        # Table header
        hrow = tk.Frame(self.dates_inner, bg="#17202A")
        hrow.pack(fill="x", padx=2, pady=(2,0))
        tk.Label(hrow, text="  ✓", bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=4).pack(side="left")
        tk.Label(hrow, text="DATE SENT", bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=14, anchor="w").pack(side="left")
        tk.Label(hrow, text="EMAILS", bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=8).pack(side="left")
        tk.Label(hrow, text="RECIPIENTS", bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=10).pack(side="left")
        tk.Label(hrow, text="SAMPLE SUBJECTS", bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), anchor="w").pack(side="left", fill="x", expand=True)

        self._date_placeholder = tk.Label(self.dates_inner,
            text="  Click  🔍 SCAN ONLY  to load dates from Sent Items",
            bg="#0D1B2A", fg="#566573", font=("Arial", 9, "italic"))
        self._date_placeholder.pack(pady=20)

        # ── RIGHT bottom: Log ──
        tk.Label(right, text="📋  ACTIVITY LOG", bg="#1A252F", fg="#A9DFBF",
                 font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(0, 4))

        self.log_box = scrolledtext.ScrolledText(
            right, font=("Consolas", 9), bg="#0D1117", fg="#58D68D",
            insertbackground="white"
        )
        self.log_box.pack(fill="both", expand=True)

        self.log("📬 Follow-Up Tool Ready")
        self.log("→ Scans Sent Items for TO emails with no reply")
        self.log("→ Sends follow-up to non-repliers after your set days threshold")
        self.log("→ Skips already-followed-up recipients (tracks in followup_already_sent.txt)\n")

    def _test_groq_key(self):
        """Try ALL models until one works — sets the dropdown to the working model."""
        key = self.groq_key.get().strip()
        if not key:
            self.groq_status_lbl.config(text="⚠ Enter an API key first", fg="#E74C3C")
            return
        self.groq_status_lbl.config(text="Testing all models...", fg="#F39C12")
        self.root.update_idletasks()

        def worker():
            models = list(self.model_menu["values"])
            if not models:
                models = GROQ_MODELS_DEFAULT
            test_prompt = "Reply with exactly one word: OK"
            for m in models:
                self.root.after(0, lambda mm=m: self.groq_status_lbl.config(
                    text=f"Trying {mm.split('/')[-1]}...", fg="#F39C12"))
                text, err = groq_call_raw(key, test_prompt, model=m)
                if text:
                    self.root.after(0, lambda mm=m: (
                        self.groq_model.set(mm),
                        self.groq_status_lbl.config(
                            text=f"✅ Working: {mm.split('/')[-1]}", fg="#2ECC71")
                    ))
                    return
            self.root.after(0, lambda: self.groq_status_lbl.config(
                text="❌ No working model found — check your API key", fg="#E74C3C"))

        threading.Thread(target=worker, daemon=True).start()

    def _fetch_groq_models(self):
        """Fetch live model list from Groq and populate dropdown."""
        key = self.groq_key.get().strip()
        if not key:
            self.groq_status_lbl.config(text="⚠ Enter API key first", fg="#E74C3C")
            return
        self.groq_status_lbl.config(text="Fetching models...", fg="#F39C12")
        def worker():
            models = groq_fetch_models(key)
            if models:
                self.root.after(0, lambda: (
                    self.model_menu.config(values=models),
                    self.groq_model.set(models[0]),
                    self.groq_status_lbl.config(
                        text=f"✅ {len(models)} models loaded — click 🧪 Test to find working one",
                        fg="#2ECC71")
                ))
            else:
                self.root.after(0, lambda: self.groq_status_lbl.config(
                    text="⚠ Could not fetch models — using defaults", fg="#F39C12"))
        threading.Thread(target=worker, daemon=True).start()

    # ── Persist settings across sessions ─────────────────────────────────────
    def save_config(self):
        try:
            cfg = {
                "days_threshold":   self.days_threshold.get(),
                "max_followups":    self.max_followups.get(),
                "delay_min":        self.delay_min.get(),
                "delay_max":        self.delay_max.get(),
                "skip_undelivered": self.skip_undelivered.get(),
                "use_custom":       self.use_custom.get(),
                "custom_subject":   self.custom_subject.get(),
                "custom_body":      self.body_text.get("1.0", tk.END).rstrip("\n"),
                "use_groq":         self.use_groq.get(),
                "groq_key":         self.groq_key.get(),
                "groq_model":       self.groq_model.get(),
            }
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(cfg, f, indent=2)
        except Exception as ex:
            print(f"[save_config] {ex}")

    def load_config(self):
        if not os.path.exists(CONFIG_FILE):
            return
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            self.days_threshold.set(cfg.get("days_threshold",   0))
            self.max_followups.set(cfg.get("max_followups",     500))
            self.delay_min.set(cfg.get("delay_min",             5.0))
            self.delay_max.set(cfg.get("delay_max",             12.0))
            self.skip_undelivered.set(cfg.get("skip_undelivered", True))
            self.use_custom.set(cfg.get("use_custom",           False))
            self.custom_subject.set(cfg.get("custom_subject",   ""))
            self.use_groq.set(cfg.get("use_groq",               False))
            self.groq_key.set(cfg.get("groq_key",               ""))
            self.groq_model.set(cfg.get("groq_model",           GROQ_MODELS_DEFAULT[0]))
            saved_body = cfg.get("custom_body", "")
            if saved_body:
                self.body_text.delete("1.0", tk.END)
                self.body_text.insert("1.0", saved_body)
        except Exception as ex:
            print(f"[load_config] {ex}")

    def _on_close(self):
        self.save_config()
        self.root.destroy()

    # ── Load Outlook accounts ─────────────────────────────────────────────────
    def load_accounts(self):
        def worker():
            pythoncom.CoInitialize()
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                for acc in outlook.Session.Accounts:
                    email = acc.SmtpAddress
                    if not email or email.lower() in EXCLUDED_ACCOUNTS:
                        continue
                    v = tk.IntVar(value=1)
                    self.account_vars[email] = v
                    self.root.after(0, lambda e=email, var=v: self._add_acc_row(e, var))
                self.root.after(0, lambda: self.log(f"✅ {len(self.account_vars)} accounts loaded"))
            except Exception as ex:
                self.root.after(0, lambda: self.log(f"❌ Outlook error: {ex}"))
            finally:
                pythoncom.CoUninitialize()
        threading.Thread(target=worker, daemon=True).start()

    def _add_acc_row(self, email, var):
        row = tk.Frame(self.accounts_inner, bg="#212F3C")
        row.pack(anchor="w", fill="x", pady=1)
        tk.Checkbutton(row, text=email, variable=var,
                       bg="#212F3C", fg="white", selectcolor="#212F3C",
                       font=("Consolas", 8), anchor="w"
                       ).pack(side="left", padx=4)

    # ── Log ───────────────────────────────────────────────────────────────────
    def log(self, msg):
        ts  = datetime.now().strftime("%H:%M:%S")
        self.log_box.insert(tk.END, f"[{ts}] {msg}\n")
        self.log_box.see(tk.END)
        self.root.update_idletasks()

    def set_status(self, msg, color="#A9DFBF"):
        self.root.after(0, lambda: self.status_lbl.config(text=msg, fg=color))

    def update_stat(self, lbl, val):
        self.root.after(0, lambda: lbl.config(text=str(val)))

    # ── Start / Stop ──────────────────────────────────────────────────────────
    # ── Date selector helpers ────────────────────────────────────────────────
    def _select_all_dates(self):
        bg_on = "#0B3D2E"
        for d in list(self.date_vars.keys()):
            self.date_vars[d] = True
            if hasattr(self, "_date_row_widgets") and d in self._date_row_widgets:
                chk_lbl, row_f, bg_off = self._date_row_widgets[d]
                chk_lbl.config(text=" ☑ ", fg="#2ECC71", bg=bg_on)
                row_f.config(bg=bg_on)
                for child in row_f.winfo_children():
                    try: child.config(bg=bg_on)
                    except: pass

    def _deselect_all_dates(self):
        for d in list(self.date_vars.keys()):
            self.date_vars[d] = False
            if hasattr(self, "_date_row_widgets") and d in self._date_row_widgets:
                chk_lbl, row_f, bg_off = self._date_row_widgets[d]
                chk_lbl.config(text=" ☐ ", fg="#566573", bg=bg_off)
                row_f.config(bg=bg_off)
                for child in row_f.winfo_children():
                    try: child.config(bg=bg_off)
                    except: pass

    def _populate_date_table(self, eligible):
        """Group eligible list by sent date and render toggle rows."""
        for widget in self.dates_inner.winfo_children():
            widget.destroy()
        self.date_vars.clear()
        # _date_row_widgets: {date_str: (check_lbl, row_frame, bg)}
        if not hasattr(self, "_date_row_widgets"):
            self._date_row_widgets = {}
        self._date_row_widgets.clear()

        if not eligible:
            tk.Label(self.dates_inner, text="  No eligible emails found.",
                     bg="#0D1B2A", fg="#E74C3C", font=("Arial", 9, "italic")).pack(pady=20)
            return

        # Table header
        hrow = tk.Frame(self.dates_inner, bg="#17202A")
        hrow.pack(fill="x", padx=2, pady=(2,0))
        tk.Label(hrow, text=" SEL",        bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=5).pack(side="left")
        tk.Label(hrow, text="DATE SENT",   bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=16, anchor="w").pack(side="left")
        tk.Label(hrow, text="EMAILS",      bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=8).pack(side="left")
        tk.Label(hrow, text="RECIPIENTS",  bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), width=10).pack(side="left")
        tk.Label(hrow, text="SAMPLE SUBJECTS", bg="#17202A", fg="#85C1E9", font=("Arial", 8, "bold"), anchor="w").pack(side="left", fill="x", expand=True)

        from collections import defaultdict
        by_date = defaultdict(list)
        for item in eligible:
            d = item["sent_on"].strftime("%Y-%m-%d")
            by_date[d].append(item)

        row_colors   = ["#0D1B2A", "#112233"]
        today_str     = datetime.now().strftime("%Y-%m-%d")
        yesterday_str = (datetime.now() - timedelta(days=1)).strftime("%Y-%m-%d")

        def make_toggle(d, chk_lbl, row_f, bg_off):
            """Return a click handler that toggles this row on/off."""
            bg_on = "#0B3D2E"   # green tint when selected
            def toggle(event=None):
                cur = self.date_vars[d]
                if cur:
                    self.date_vars[d] = False
                    chk_lbl.config(text=" ☐ ", fg="#566573", bg=bg_off)
                    row_f.config(bg=bg_off)
                    for child in row_f.winfo_children():
                        try: child.config(bg=bg_off)
                        except: pass
                else:
                    self.date_vars[d] = True
                    chk_lbl.config(text=" ☑ ", fg="#2ECC71", bg=bg_on)
                    row_f.config(bg=bg_on)
                    for child in row_f.winfo_children():
                        try: child.config(bg=bg_on)
                        except: pass
            return toggle

        for idx, d in enumerate(sorted(by_date.keys(), reverse=True)):
            items    = by_date[d]
            recips   = {i["to"] for i in items}
            subjects = list({i["subject"] for i in items})[:3]
            sample   = " · ".join(subjects)
            bg       = row_colors[idx % 2]
            bg_on    = "#0B3D2E"

            if d == today_str:
                display = f"Today  {d}"
            elif d == yesterday_str:
                display = f"Yesterday  {d}"
            else:
                try:
                    display = datetime.strptime(d, "%Y-%m-%d").strftime("%d %b %Y")
                except:
                    display = d

            # Store as plain bool — no BooleanVar needed
            self.date_vars[d] = True

            row_f = tk.Frame(self.dates_inner, bg=bg_on, cursor="hand2")
            row_f.pack(fill="x", padx=2, pady=1)

            chk_lbl = tk.Label(row_f, text=" ☑ ", bg=bg_on, fg="#2ECC71",
                                font=("Arial", 10, "bold"), width=4, cursor="hand2")
            chk_lbl.pack(side="left")

            tk.Label(row_f, text=display,          bg=bg_on, fg="#D5D8DC", font=("Consolas", 8), width=18, anchor="w", cursor="hand2").pack(side="left")
            tk.Label(row_f, text=str(len(items)),  bg=bg_on, fg="#F39C12", font=("Arial", 8, "bold"), width=6, cursor="hand2").pack(side="left")
            tk.Label(row_f, text=str(len(recips)), bg=bg_on, fg="#2ECC71", font=("Arial", 8, "bold"), width=8, cursor="hand2").pack(side="left")
            tk.Label(row_f, text=sample,           bg=bg_on, fg="#85C1E9", font=("Consolas", 7), anchor="w", cursor="hand2").pack(side="left", fill="x", expand=True)

            handler = make_toggle(d, chk_lbl, row_f, bg)
            row_f.bind("<Button-1>", handler)
            for child in row_f.winfo_children():
                child.bind("<Button-1>", handler)

            self._date_row_widgets[d] = (chk_lbl, row_f, bg)

    # ── Scan-only (populate date table, do NOT send) ──────────────────────────
    def start_scan_only(self):
        if self.running:
            return
        self.running   = True
        self.stop_flag = False
        threading.Thread(target=self._scan_only_worker, daemon=True).start()

    def _scan_only_worker(self):
        pythoncom.CoInitialize()
        try:
            eligible = self._scan_eligible()
            self.eligible_cache = eligible
            self.root.after(0, lambda: self._populate_date_table(eligible))
            total_recips = len({i["to"] for i in eligible})
            self.log(f"\n✅ Scan complete — {len(eligible)} eligible entries across {total_recips} recipients")
            self.log("👆 Check the dates above you want to send, then click  📨 SEND SELECTED")
        except Exception as ex:
            self.log(f"❌ Scan error: {ex}")
        finally:
            self.running = False
            pythoncom.CoUninitialize()
            self.set_status("Scan done — pick dates & send", "#3498DB")

    # ── Send only the checked dates ───────────────────────────────────────────
    def send_selected_dates(self):
        if self.running:
            self.log("⚠ Still running — please wait.")
            return
        if not self.eligible_cache:
            self.log("⚠ No scan data — click  🔍 SCAN DATES  first.")
            return
        selected_dates = {d for d, v in self.date_vars.items() if v}
        if not selected_dates:
            self.log("⚠ No dates selected — tick at least one date row.")
            return
        filtered = [i for i in self.eligible_cache
                    if i["sent_on"].strftime("%Y-%m-%d") in selected_dates]
        self.log(f"\n📨 Sending to {len(filtered)} recipients from {len(selected_dates)} selected date(s)...")
        self.running   = True
        self.stop_flag = False
        threading.Thread(target=self._send_worker, args=(filtered,), daemon=True).start()

    def _send_worker(self, eligible):
        pythoncom.CoInitialize()
        try:
            self._send_followups(eligible)
        except Exception as ex:
            self.log(f"❌ Send error: {ex}")
        finally:
            self.running = False
            pythoncom.CoUninitialize()
            self.set_status("Done", "#2ECC71")

    def start(self):
        if self.running:
            return
        self.running   = True
        self.stop_flag = False
        threading.Thread(target=self._worker, daemon=True).start()

    def stop(self):
        self.stop_flag = True
        self.log("⛔ Stop requested...")

    def clear_done_list(self):
        if os.path.exists(DONE_FILE):
            os.remove(DONE_FILE)
        self.log("🗑 Done-list cleared — all recipients eligible again")

    # ── Main worker ───────────────────────────────────────────────────────────
    def _worker(self):
        pythoncom.CoInitialize()
        try:
            self._run()
        except Exception as ex:
            self.log(f"❌ Fatal error: {ex}")
        finally:
            self.running = False
            pythoncom.CoUninitialize()
            self.set_status("Done", "#2ECC71")

    def _run(self):
        """Legacy: scan + send immediately (used by old start() path)."""
        eligible = self._scan_eligible()
        if eligible:
            self._send_followups(eligible)

    def _scan_eligible(self):
        """Scan Sent Items and return list of eligible follow-up items."""
        selected = [e for e, v in self.account_vars.items() if v.get() == 1]
        if not selected:
            self.log("❌ No accounts selected")
            return []

        days   = self.days_threshold.get()
        cutoff = datetime.now() - timedelta(days=days) if days > 0 else None
        done_set = load_done_list()

        self.log(f"🔍 Scanning {len(selected)} accounts | threshold: {days} days")
        self.set_status("Scanning Sent Items...", "#F39C12")

        scanned  = 0
        eligible = []

        outlook = win32com.client.Dispatch("Outlook.Application")
        ns      = outlook.GetNamespace("MAPI")

        for acc_email in selected:
            if self.stop_flag:
                break
            self.log(f"\n📁 Scanning Sent Items: {acc_email}")
            try:
                sent_folder = self._get_folder(ns, acc_email, folder_type="sent")
                if sent_folder is None:
                    self.log(f"  ⚠ Could not locate Sent folder for {acc_email} — skipping")
                    continue
                items = sent_folder.Items
                items.Sort("[SentOn]", True)

                reply_from = self._get_inbox_reply_senders(ns, acc_email)

                for i in range(1, min(items.Count + 1, 5001)):
                    try:
                        m = items.Item(i)
                        if getattr(m, "Class", 0) != 43:
                            continue

                        sent_on = m.SentOn
                        try:
                            sent_dt = datetime(
                                sent_on.year, sent_on.month, sent_on.day,
                                sent_on.hour, sent_on.minute, sent_on.second
                            )
                        except:
                            continue

                        if cutoff is not None and sent_dt > cutoff:
                            continue

                        to_field  = getattr(m, "To",  "") or ""
                        bcc_field = getattr(m, "BCC", "") or ""
                        if bcc_field.strip() or not to_field.strip():
                            continue

                        subj       = (m.Subject or "").strip()
                        subj_lower = subj.lower()
                        if self.skip_undelivered.get():
                            if any(k in subj_lower for k in [
                                "undeliverable", "delivery failed", "failure notice",
                                "mail delivery", "non-delivery"
                            ]):
                                continue

                        if is_own_followup(subj):
                            continue

                        if re.match(r'^(RE|FW|FWD|AW|TR)\s*:', subj.strip(), re.IGNORECASE):
                            continue

                        # Capture original mail references for threading
                        try:
                            orig_entry_id = m.EntryID
                            orig_store_id = m.Parent.StoreID
                        except Exception:
                            orig_entry_id = None
                            orig_store_id = None

                        # Grab Message-ID for In-Reply-To header (proper threading)
                        try:
                            pa = m.PropertyAccessor
                            orig_msg_id = pa.GetProperty(
                                "http://schemas.microsoft.com/mapi/proptag/0x1035001E")
                        except Exception:
                            orig_msg_id = None

                        # Grab plain-text body for quoting
                        try:
                            orig_plain_body = m.Body or ""
                        except Exception:
                            orig_plain_body = ""

                        to_emails = EMAIL_REGEX.findall(to_field)
                        for recip in to_emails:
                            recip = recip.lower()
                            scanned += 1
                            if is_done(done_set, recip, subj):
                                continue
                            if recip in reply_from:
                                continue
                            eligible.append({
                                "account":         acc_email,
                                "to":              recip,
                                "subject":         subj,
                                "sent_on":         sent_dt,
                                "days_ago":        (datetime.now() - sent_dt).days,
                                "entry_id":        orig_entry_id,
                                "store_id":        orig_store_id,
                                "orig_msg_id":     orig_msg_id,
                                "orig_plain_body": orig_plain_body,
                            })

                    except Exception:
                        continue

            except Exception as ex:
                self.log(f"  ⚠ Could not scan {acc_email}: {ex}")

        # Deduplicate per account — each account keeps only unique recipients for itself
        from collections import defaultdict
        acc_seen    = defaultdict(set)
        acc_buckets = defaultdict(list)
        for item in eligible:
            key = f"{item['to']}||{item['subject']}"
            if key not in acc_seen[item["account"]]:
                acc_seen[item["account"]].add(key)
                acc_buckets[item["account"]].append(item)

        # Log per-account counts (actual interleaving happens at send time)
        total = sum(len(b) for b in acc_buckets.values())
        self.log(f"  🔄 Round-robin across {len(acc_buckets)} account(s) — {total} total")

        # Flatten in account order for the cache (send path will re-interleave)
        unique_fu = []
        for bucket in acc_buckets.values():
            unique_fu.extend(bucket)

        self.update_stat(self.stat_scanned,  scanned)
        self.update_stat(self.stat_eligible, len(unique_fu))
        self.log(f"\n📊 Scanned {scanned} TO-recipients | Eligible: {len(unique_fu)}")
        return unique_fu

    def _send_followups(self, eligible):
        """Send follow-ups for the given list of eligible items."""
        # ── Round-robin interleave by account ────────────────────────────────
        # Account 1: email1, email2, email3 ...
        # Account 2: email1, email2, email3 ...
        # Result: acc1[0] → acc2[0] → acc3[0] → acc1[1] → acc2[1] → acc3[1] ...
        from collections import defaultdict
        acc_buckets = defaultdict(list)
        seen_keys   = set()
        for item in eligible:
            key = f"{item['to']}||{item['subject']}"
            if key not in seen_keys:
                seen_keys.add(key)
                acc_buckets[item["account"]].append(item)

        bucket_lists = list(acc_buckets.values())
        unique_fu    = []
        for i in range(max((len(b) for b in bucket_lists), default=0)):
            for bucket in bucket_lists:
                if i < len(bucket):
                    unique_fu.append(bucket[i])

        acc_names = list(acc_buckets.keys())
        self.log(f"  🔄 Round-robin: {len(acc_names)} account(s) → {len(unique_fu)} total")
        for name in acc_names:
            self.log(f"     • {name}: {len(acc_buckets[name])} emails")

        max_fu        = self.max_followups.get()
        done_set      = load_done_list()
        unique_fu     = unique_fu[:max_fu]
        sent_count    = 0
        skipped_count = 0

        self.log(f"📨 Sending follow-ups to {len(unique_fu)} recipients...\n")
        self.set_status("Sending follow-ups...", "#27AE60")

        for item in unique_fu:
            if self.stop_flag:
                self.log("⛔ Stopped.")
                break

            recip    = item["to"]
            orig_sub = item["subject"]
            acc      = item["account"]
            days_ago = item["days_ago"]

            if self.use_custom.get() and self.custom_subject.get().strip():
                fu_subject = self.custom_subject.get().strip()
            else:
                # Always: "Following up — <original subject>"
                # Strip any RE:/FW: from the original subject first
                clean_orig_sub = re.sub(r'^(RE|FW|FWD|AW|TR)\s*:\s*', '', orig_sub, flags=re.IGNORECASE).strip()
                fu_subject = _FOLLOWUP_SUBJECT_TEMPLATE.replace("{orig_subject}", clean_orig_sub)

            if self.use_custom.get():
                fu_body = self.body_text.get("1.0", tk.END).strip()
            elif self.use_groq.get() and self.groq_key.get().strip():
                # Ask Groq to analyse original email and write targeted follow-up
                orig_plain = item.get("orig_plain_body") or ""
                ai_body, groq_err = groq_generate_followup(
                    self.groq_key.get().strip(), orig_sub, orig_plain,
                    log_fn=self.log, model=self.groq_model.get().strip())
                if ai_body:
                    fu_body = ai_body
                    self.log(f"  🤖 Groq ✅ body for {recip}")
                else:
                    fu_body = _pick(_FOLLOWUP_BODIES, recip)
                    self.log(f"  ⚠ Groq failed ({groq_err}) — using fallback template")
            else:
                fu_body = _pick(_FOLLOWUP_BODIES, recip)

            sender_name = email_to_name(acc)
            unsub       = _pick(_UNSUB_LINES, recip)
            full_body   = fu_body + f"\n\nBest regards\n{sender_name}\n\n{unsub}"

            self.log(f"[{recip}] Follow-up | orig sent {days_ago}d ago | subj: {fu_subject}")

            try:
                with self.outlook_lock:
                    ol      = win32com.client.Dispatch("Outlook.Application")
                    ns      = ol.GetNamespace("MAPI")
                    acc_obj = None
                    for a in ol.Session.Accounts:
                        if a.SmtpAddress == acc:
                            acc_obj = a
                            break
                    if not acc_obj:
                        self.log(f"  ⚠ Account not found: {acc}")
                        skipped_count += 1
                        self.update_stat(self.stat_skipped, skipped_count)
                        continue

                    orig_entry_id   = item.get("entry_id")
                    orig_store_id   = item.get("store_id")
                    orig_msg_id     = item.get("orig_msg_id") or ""
                    orig_plain_body = item.get("orig_plain_body") or ""
                    sent_date_str   = item["sent_on"].strftime("%A, %B %d, %Y %I:%M %p")

                    # ── Fetch original HTML body ────────────────────────────
                    orig_html_body = ""
                    if orig_entry_id:
                        try:
                            orig_mail      = ns.GetItemFromID(orig_entry_id, orig_store_id)
                            orig_html_body = getattr(orig_mail, "HTMLBody", "") or ""
                        except Exception:
                            pass

                    # ── Create a NEW mail item (always — Reply() on sent goes back to self) ──
                    mail    = ol.CreateItem(0)
                    mail.To = recip
                    mail.CC = ""

                    # Set sending account
                    mail._oleobj_.Invoke(*(64209, 0, 8, 0, acc_obj))
                    mail.Subject = fu_subject

                    # ── Set In-Reply-To + References so email clients thread it ──
                    # This makes it appear as a REPLY in recipient's inbox thread
                    if orig_msg_id:
                        try:
                            pa = mail.PropertyAccessor
                            # PR_IN_REPLY_TO_ID  (0x1042001E) — threads the email
                            pa.SetProperty(
                                "http://schemas.microsoft.com/mapi/proptag/0x1042001E",
                                orig_msg_id)
                            # PR_INTERNET_REFERENCES (0x1039001E)
                            pa.SetProperty(
                                "http://schemas.microsoft.com/mapi/proptag/0x1039001E",
                                orig_msg_id)
                        except Exception:
                            pass

                    # ── Build HTML: follow-up on top, original quoted below ──
                    def _text_to_html(txt):
                        txt = (txt
                               .replace("&", "&amp;")
                               .replace("<", "&lt;")
                               .replace(">", "&gt;"))
                        paragraphs = re.split(r'\n{2,}', txt.strip())
                        html_parts = []
                        for para in paragraphs:
                            para_html = para.replace("\n", "<br>")
                            html_parts.append(
                                f"<p style='margin:0 0 12px 0;'>{para_html}</p>"
                            )
                        return "\n".join(html_parts)

                    safe_body = _text_to_html(full_body)

                    # Quote original email below (Outlook/Gmail style)
                    if orig_html_body:
                        # Strip outer <html><body> tags from orig so we can embed it
                        inner = re.sub(r'(?i)</?html[^>]*>|</?body[^>]*>|</?head[^>]*>.*?</head>', '', orig_html_body, flags=re.DOTALL).strip()
                        quoted_block = (
                            f"<br><br>"
                            f"<div style='border-left:3px solid #ccc;padding-left:12px;"
                            f"margin-left:0;color:#555;font-size:13px;font-family:Arial,sans-serif;'>"
                            f"<p style='margin:0 0 6px 0;'>"
                            f"<b>From:</b> {acc}<br>"
                            f"<b>Sent:</b> {sent_date_str}<br>"
                            f"<b>To:</b> {recip}<br>"
                            f"<b>Subject:</b> {orig_sub}"
                            f"</p>"
                            + inner +
                            f"</div>"
                        )
                    else:
                        # Fallback: quote plain text
                        quoted_lines = "\n".join(
                            f"&gt; {ln}" for ln in orig_plain_body.splitlines()
                        )
                        quoted_block = (
                            f"<br><br>"
                            f"<hr style='border:none;border-top:1px solid #ccc;margin:8px 0;'>"
                            f"<div style='color:#555;font-size:13px;font-family:Arial,sans-serif;'>"
                            f"<b>From:</b> {acc}<br>"
                            f"<b>Sent:</b> {sent_date_str}<br>"
                            f"<b>To:</b> {recip}<br>"
                            f"<b>Subject:</b> {orig_sub}<br><br>"
                            f"<pre style='font-size:12px;color:#666;white-space:pre-wrap;'>{quoted_lines}</pre>"
                            f"</div>"
                        )

                    clean_html = (
                        "<!DOCTYPE html><html><head>"
                        "<meta http-equiv='Content-Type' content='text/html; charset=UTF-8'>"
                        "</head><body style='font-family:Arial,sans-serif;font-size:14px;'>"
                        + safe_body
                        + quoted_block
                        + "</body></html>"
                    )

                    mail.Save()
                    mail.HTMLBody = clean_html
                    mail.Body     = full_body + f"\n\n-------- Original Message --------\nFrom: {acc}\nSent: {sent_date_str}\nTo: {recip}\nSubject: {orig_sub}\n\n{orig_plain_body}"

                    mail.Send()

                save_done(recip, orig_sub)
                done_set.add(f"{recip.lower()}||{orig_sub.lower()}")
                sent_count += 1
                self.update_stat(self.stat_sent, sent_count)
                self.log(f"  ✅ SENT → {recip} from {acc}")

            except Exception as send_err:
                self.log(f"  ❌ Send error: {str(send_err)[:100]}")
                skipped_count += 1
                self.update_stat(self.stat_skipped, skipped_count)

            d_min = self.delay_min.get()
            d_max = max(self.delay_max.get(), d_min)
            delay = round(random.uniform(d_min, d_max), 2)
            self.log(f"  ⏱ {delay}s before next...")
            time.sleep(delay)

        self.log(f"\n{'='*60}")
        self.log(f"✅ DONE — Sent: {sent_count}  Skipped: {skipped_count}")
        self.log(f"{'='*60}\n")

    # ── Locale-safe folder lookup ─────────────────────────────────────────────
    def _get_folder(self, ns, acc_email, folder_type="sent"):
        """
        Find Sent Items or Inbox without relying on locale-specific folder names.
        Strategy 1: GetDefaultFolder via each store matched to the account.
        Strategy 2: Walk ns.Folders[acc_email] sub-folders by name variants.
        Strategy 3: Scan all stores for a matching display/root name.
        """
        ol_sent  = 5   # olFolderSentMail
        ol_inbox = 6   # olFolderInbox
        ol_const = ol_sent if folder_type == "sent" else ol_inbox

        sent_names  = {"sent items", "sent", "gesendete elemente", "elements envoyes",
                       "elementos enviados", "posta inviata", "[gmail]/sent mail"}
        inbox_names = {"inbox", "posteingang", "boite de reception", "bandeja de entrada",
                       "posta in arrivo", "[gmail]/inbox"}
        name_variants = sent_names if folder_type == "sent" else inbox_names

        # Strategy 1: use each store's GetDefaultFolder
        try:
            for store in ns.Stores:
                try:
                    disp = (store.DisplayName or "").lower()
                    if acc_email.lower() not in disp:
                        continue
                    folder = store.GetDefaultFolder(ol_const)
                    if folder is not None:
                        return folder
                except Exception:
                    continue
        except Exception:
            pass

        # Strategy 2: walk ns.Folders[acc_email] sub-folders by name
        try:
            root_folder = ns.Folders[acc_email]
            sub = root_folder.Folders
            for i in range(1, sub.Count + 1):
                try:
                    f = sub.Item(i)
                    if f.Name.lower() in name_variants:
                        return f
                except Exception:
                    continue
        except Exception:
            pass

        # Strategy 3: scan all stores for a matching root/display name
        try:
            for store in ns.Stores:
                try:
                    root       = store.GetRootFolder()
                    root_name  = (root.Name or "").lower()
                    store_name = (store.DisplayName or "").lower()
                    if acc_email.lower() not in root_name and acc_email.lower() not in store_name:
                        continue
                    sub = root.Folders
                    for i in range(1, sub.Count + 1):
                        try:
                            f = sub.Item(i)
                            if f.Name.lower() in name_variants:
                                return f
                        except Exception:
                            continue
                except Exception:
                    continue
        except Exception:
            pass

        return None

    # ── Get all sender addresses that replied to this account ────────────────
    def _get_inbox_reply_senders(self, ns, acc_email):
        """
        Returns a set of lowercased email addresses that sent a message
        to this account's inbox — these are people who replied.
        """
        senders = set()
        try:
            inbox = self._get_folder(ns, acc_email, folder_type="inbox")
            if inbox is None:
                self.log(f"  ⚠ Could not locate Inbox for {acc_email}")
                return senders
            items = inbox.Items
            for i in range(1, min(items.Count + 1, 3001)):
                try:
                    m = items.Item(i)
                    if getattr(m, "Class", 0) != 43:
                        continue
                    sender = getattr(m, "SenderEmailAddress", "") or ""
                    sender = sender.strip().lower()
                    if sender and "@" in sender:
                        senders.add(sender)
                except:
                    continue
        except Exception as ex:
            self.log(f"  ⚠ Inbox scan error {acc_email}: {ex}")
        return senders


# ═══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    root = tk.Tk()
    app  = FollowUpApp(root)
    root.mainloop()
