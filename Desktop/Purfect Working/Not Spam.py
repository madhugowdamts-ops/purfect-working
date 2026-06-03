"""
Outlook Master - Comprehensive Email Management System (PARALLEL + AUTO WORKFLOW)
Combines: Email Cleaner, Undeliverable Finder, Auto-Organizer, BCC Sender
All accounts processed simultaneously + Automated workflow
"""

import win32com.client
import pythoncom
import tkinter as tk
import random
from tkinter import scrolledtext, filedialog, messagebox, ttk
import threading
import time
import os
import re
import math
import urllib.request
import urllib.error
import urllib.parse
from html.parser import HTMLParser
from datetime import datetime, date, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed

# ── Spam-safe phrase rotation pools ──────────────────────────────────────────
_NOTICED_ALTS = [
    "We came across",
    "We were looking at",
    "We recently reviewed",
    "We looked at",
    "We checked out",
    "While researching",
    "We explored",
    "After reviewing",
    "We found",
    "Looking into",
    "We had a chance to review",
    "We took a look at",
    "We were browsing",
    "We stumbled upon",
    "We spent some time on",
]

_VERIFIED_LIST_ALTS = [
    "We maintain a contact database of",
    "We have an updated directory of",
    "We carry a targeted list of",
    "We provide a business contact list of",
    "We hold a current database of",
    "We keep a ready-to-use list of",
    "We supply a direct contact list of",
    "We manage a contact database of",
    "We have a curated list of",
    "We maintain an active database of",
    "We offer a targeted directory of",
    "We hold contact records for",
    "We carry an outreach list covering",
    "We have sourced a contact list of",
    "We maintain business records for",
]

_FILTERABLE_ALTS = [
    "Each record is sortable by job title, company size, and location.",
    "All contacts are filterable by title, industry, company size, and state.",
    "Records can be filtered by role, geography, revenue, and sector.",
    "Every contact is segmented by title, location, company size, and industry.",
    "Data is organised by job function, company size, state, and sector.",
    "Each entry can be narrowed by title, region, employee count, and industry.",
    "Contacts are filterable by designation, company size, location, and field.",
    "All records are segmented by role, state, revenue range, and sector.",
    "You can filter by job title, geography, business size, and industry type.",
    "Records are tagged by title, company size, location, and business sector.",
    "Each contact is categorised by role, industry, region, and company size.",
    "Filterable by title, state, company size, revenue, and business category.",
    "Data is segmented by designation, location, employee size, and sector.",
    "All entries are tagged by title, geography, company revenue, and industry.",
    "You can narrow by job role, company size, location, and business sector.",
]

_CTA_ALTS = [
    "Would this be useful for your outreach? Just reply.",
    "Does this sound relevant? A quick reply would be great.",
    "Would this support your current campaigns? Let us know.",
    "Interested in learning more? Just reply to this email.",
    "Would your team find this useful? Feel free to reply.",
    "Does this fit your needs? We would love to hear from you.",
    "Would this help your outreach efforts? Reply and let us know.",
    "Is this something your team is looking for? Just drop us a reply.",
    "Would this contact data support your goals? Reply and we can share details.",
    "Does this align with what you are looking for? A reply would be appreciated.",
    "Would this be a fit for your team? We would be glad to hear back.",
    "Interested in more details? Feel free to write back.",
    "Would this work for your outreach? Let us know with a quick reply.",
    "Does this match what your team needs? We would love to connect.",
    "Would this data help your campaigns? Just reply and we can discuss.",
]

def _pick(pool, seed_str=""):
    """Pick a rotation item deterministically per recipient to ensure variety."""
    import hashlib
    h = int(hashlib.md5((seed_str + str(len(pool))).encode()).hexdigest(), 16)
    return pool[h % len(pool)]


# ================= GLOBAL CONSTANTS =================
EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")

# ── Accounts permanently excluded from sending ────────────────────────────────
EXCLUDED_ACCOUNTS = {
    "tdavid.magnum@gmail.com",
    "chrisjones.magnum@gmail.com",
}

UNDELIVERABLE_ERROR = (
    "This message couldn't be delivered because the sending email address was not "
    "recognized as a valid sender. The most common reason for this error is that the "
    "email address is, or was, suspected of sending spam. Contact the organization's "
    "email admin for help and give them this error message."
)

EMAIL_FOOTER = """

Best regards
{sender_name}

{unsub}
"""

# ── Greeting rotation — 6 natural professional greetings ─────────────────────
_GREETINGS = [
    "Hi,",
    "Hello,",
    "Hey,",
    "Hi there,",
    "Hello there,",
    "Hey there,",
]

def _pick_greeting(seed=""):
    import hashlib
    h = int(hashlib.md5((seed + "greeting").encode()).hexdigest(), 16)
    return _GREETINGS[h % len(_GREETINGS)]

def _clean_bullet_title(title):
    """Strip trailing qualifiers from a job title to keep it short.
    e.g. 'Operations managers at beauty' -> 'Operations managers'
         'State program managers at child care agencies' -> 'State program managers'
    """
    import re as _re
    title = title.strip()
    # Remove trailing 'at X', 'in X', 'for X', 'within X', 'across X'
    title = _re.sub(r'\s+(at|in|for|within|across|of|with|from)\b.*$', '', title, flags=_re.IGNORECASE)
    # Capitalize first word only
    return title[:1].upper() + title[1:] if title else title

def _build_bullets(raw_list_str, max_bullets=5):
    """Split a comma/and list into clean short bullet lines."""
    import re as _re
    parts = [p.strip() for p in _re.split(r',\s*(?:and\s+)?', raw_list_str) if p.strip()]
    parts = [_clean_bullet_title(p) for p in parts]
    # Deduplicate preserving order
    seen = set(); unique = []
    for p in parts:
        key = p.lower()
        if key not in seen:
            seen.add(key); unique.append(p)
    return "\n".join(f"• {p}" for p in unique[:max_bullets])


# ── Subject line rotation — company name always used, no spam triggers ─────────
_SUBJECT_POOL = [
    "B2B contacts for {c}'s target buyers",
    "Decision makers at {c}'s buyer companies",
    "{c} — reaching your ideal clients",
    "Contact data for {c}'s outreach",
    "{c} — your next buyer database",
    "Reaching {c}'s target audience",
    "B2B data for {c}'s sales team",
    "{c} — direct contacts to your buyers",
    "Outreach list for {c}",
    "Contact records for {c}'s campaigns",
    "{c} — connecting you to decision makers",
    "B2B prospects for {c}",
    "{c} — targeted contact data ready",
    "Decision maker data for {c}",
    "{c}'s buyer contacts — available now",
    "Industry contacts for {c}",
    "{c} — outreach data for your team",
    "Business contacts for {c}",
    "{c} — direct access to your buyers",
    "Prospect data for {c}'s pipeline",
    "{c} — contact database for outreach",
    "Reaching buyers for {c}",
    "{c} — B2B contact list ready",
    "Sales contacts for {c}",
    "{c} — targeted buyer data",
    "Contact list for {c}'s market",
    "{c} — decision maker contacts",
    "Industry database for {c}",
    "{c} — outreach contact list",
    "B2B records for {c}'s sector",
]

def _build_subject(company_name, domain=""):
    import hashlib
    seed = (company_name + domain).encode()
    h = int(hashlib.md5(seed).hexdigest(), 16)
    tmpl = _SUBJECT_POOL[h % len(_SUBJECT_POOL)]
    return tmpl.format(c=company_name)

# ── Opening line rotation — no "Would you be interested" repeat ───────────────
_OPENER_ALTS = [
    "Would you be interested in reaching key contacts within your target market?",
    "Are you looking to connect with decision-makers in your industry?",
    "Would it help to have direct access to your ideal buyers?",
    "Are you open to reaching verified contacts across your target sectors?",
    "Would your team benefit from a ready list of key decision-makers?",
    "Are you looking to grow your outreach with targeted industry contacts?",
    "Would access to a direct contact list support your sales goals?",
    "Are you interested in connecting with the right buyers for your business?",
    "Would a targeted contact list help your team reach more decision-makers?",
    "Are you looking for a faster way to reach key contacts in your market?",
    "Would your outreach improve with a verified list of industry decision-makers?",
    "Are you open to receiving a contact list tailored to your target buyers?",
    "Would it be useful to have direct contacts across your key industries?",
    "Are you interested in reaching the exact decision-makers your business needs?",
    "Would a ready-to-use contact database support your current outreach efforts?",
]

def _pick_opener(seed=""):
    import hashlib
    h = int(hashlib.md5(seed.encode()).hexdigest(), 16)
    return _OPENER_ALTS[h % len(_OPENER_ALTS)]

# ── Unsubscribe line rotation — 20 different lines ───────────────────────────
_UNSUB_LINES = [
    "If you prefer not to receive these emails, reply with Remove.",
    "To opt out of future messages, simply reply with Stop.",
    "Not relevant? Reply with Unsubscribe and we will update our records.",
    "If this is not a fit, reply with No Thanks and we will not contact you again.",
    "To be removed from our list, reply with Remove Me.",
    "Prefer not to hear from us? Reply with Opt Out.",
    "Not interested? Reply with Pass and we will not reach out again.",
    "To stop receiving these messages, reply with Not Interested.",
    "If you would like to be removed, reply with Remove and we will action it.",
    "No longer want these updates? Reply with Stop Emails.",
    "To unsubscribe, simply reply with Remove from List.",
    "If this is not relevant, reply with Do Not Contact.",
    "Want to opt out? Reply with Exclude Me and we will update our records.",
    "To be taken off our list, reply with No More Emails.",
    "Not the right contact? Reply with Wrong Person and we will update our records.",
    "Prefer not to be contacted? Reply with Remove and we will take care of it.",
    "To stop future emails, reply with Opt Me Out.",
    "If you do not wish to receive these, reply with Unsubscribe.",
    "Not a fit right now? Reply with Not Now and we will not follow up.",
    "To be removed from future outreach, reply with Take Me Off.",
]

def _pick_unsub(seed=""):
    import hashlib
    h = int(hashlib.md5(seed.encode()).hexdigest(), 16)
    return _UNSUB_LINES[h % len(_UNSUB_LINES)]


# ── Config file for auto-saving/loading keys and settings ────────────────────
import json as _json_cfg
import os as _os_cfg
CONFIG_FILE = _os_cfg.path.join(_os_cfg.path.expanduser("~"), ".outlookmaster_config.json")

READ_KEYWORDS = ["Read:", "Not read:"]
DELETE_KEYWORDS = ["Undeliverable:", "Failure Notice"]

# ── Multilingual read-receipt & undeliverable subject prefixes ───────────────
DM_READ_PREFIXES = (
    "read:",          # English
    "not read:",      # English
    "gelezen:",       # Dutch
    "niet gelezen:",  # Dutch
    "gelesen:",       # German
    "nicht gelesen:", # German
    "lu :",           # French
    "non lu :",       # French
    "leído:",         # Spanish
    "no leído:",      # Spanish
    "letto:",         # Italian
    "non letto:",     # Italian
)
DM_UNDEL_PREFIXES = (
    "undeliverable",         # English
    "failure notice",        # English
    "delivery failed",       # Outlook Online
    "delivery has failed",
    "mail delivery failed",
    "non-delivery report",
    "unzustellbar",          # German
    "niet bezorgd",          # Dutch
    "échec de remise",       # French
    "non recapitabile",      # Italian
    "error de entrega",      # Spanish
)

REFRESH_INTERVAL = 300000  # 5 minutes
MAX_WORKERS = 20  # Maximum parallel threads

# ================= HELPER FUNCTIONS =================
def email_to_name(email):
    """Convert email to display name"""
    return email.split("@")[0].replace(".", " ").title()

def is_valid_email(email):
    """Validate email format strictly"""
    # Remove any whitespace
    email = email.strip()
    
    # Must contain @ and .
    if "@" not in email or "." not in email:
        return False
    
    # Split into local and domain parts
    try:
        local, domain = email.rsplit("@", 1)
    except:
        return False
    
    # Check local part (before @)
    if not local or len(local) > 64:
        return False
    
    # Check domain part (after @)
    if not domain or "." not in domain:
        return False
    
    # Domain must have valid TLD
    parts = domain.split(".")
    if len(parts) < 2 or not parts[-1]:
        return False
    
    # Check for invalid characters
    if any(char in email for char in [" ", ",", ";", "<", ">", "[", "]", "(", ")", "'"]):
        return False
    
    # Must match basic email regex
    if not EMAIL_REGEX.match(email):
        return False
    
    return True

def load_recipients(path):
    """Load email recipients from file with strict validation"""
    if not path or not os.path.exists(path):
        return []
    
    valid_emails = []
    invalid_emails = []
    
    with open(path, "r", encoding="utf-8-sig") as f:
        for line_num, line in enumerate(f, 1):
            for p in line.replace(",", ";").split(";"):
                p = p.strip().lower()
                
                if not p:  # Skip empty
                    continue
                
                if is_valid_email(p):
                    valid_emails.append(p)
                else:
                    invalid_emails.append((line_num, p))
    
    # Log invalid emails if any
    if invalid_emails:
        print(f"⚠ WARNING: Found {len(invalid_emails)} invalid email(s):")
        for line_num, email in invalid_emails[:10]:  # Show first 10
            print(f"  Line {line_num}: {email}")
        if len(invalid_emails) > 10:
            print(f"  ... and {len(invalid_emails) - 10} more")
    
    return list(dict.fromkeys(valid_emails))

def load_lines(path):
    """Load lines from file"""
    if not path or not os.path.exists(path):
        return []
    with open(path, "r", encoding="utf-8-sig") as f:
        return [x.strip() for x in f if x.strip()]

def load_templates(path):
    """Load email templates (separated by triple newlines)"""
    if not path or not os.path.exists(path):
        return []
    with open(path, "r", encoding="utf-8-sig") as f:
        return [t.strip() for t in f.read().split("\n\n\n") if t.strip()]

def save_remaining(path, remaining):
    """Save remaining recipients to file"""
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(remaining))

def get_or_create_folder(parent, name):
    """Get or create a folder in Outlook"""
    for f in parent.Folders:
        if f.Name.lower() == name.lower():
            return f
    return parent.Folders.Add(name)

# ================= MAIN APPLICATION CLASS =================
class OutlookMasterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Outlook Master - OPENER ROTATION + DUPE FIX - 2026-05-17")
        # Open maximized / full-screen on any resolution
        try:
            self.root.state("zoomed")          # Windows – true maximize
        except Exception:
            sw = self.root.winfo_screenwidth()
            sh = self.root.winfo_screenheight()
            self.root.geometry(f"{sw}x{sh}+0+0")
        self.root.configure(bg="#ECF0F1")
        
        # CRITICAL: Lock to prevent multiple threads from accessing Outlook COM simultaneously
        self.outlook_lock = threading.Lock()
        
        # Variables for BCC Sender
        self.recipients_file = tk.StringVar()
        self.subjects_file = tk.StringVar()
        self.templates_file = tk.StringVar()
        self.bcc_batch_min = tk.IntVar(value=400)
        self.bcc_batch_max = tk.IntVar(value=499)
        self.delay_min = tk.IntVar(value=60)
        self.delay_max = tk.IntVar(value=180)
        self.delay_between_emails_min = tk.DoubleVar(value=0.2)
        self.delay_between_emails_max = tk.DoubleVar(value=1.5)
        self.send_mode = tk.StringVar(value="MANUAL")
        self.running = False
        self.stop_auto = False
        self.subject_index = 0
        self.template_index = 0
        self.account_vars = {}
        
        # Per-account daily send limit
        self.daily_limit = tk.IntVar(value=500)
        self.account_sent_today = {}    # {email: int} – live count for this session
        self.account_limit_labels = {}  # {email: tk.Label} – live display widgets
        
        # Countdown timer variables
        self.next_batch_time = None
        self.countdown_active = False
        
        # Campaign stats variables
        self.batches_sent = 0
        self.total_emails_sent = 0
        
        # Schedule variables
        self.schedule_pending = False
        self.schedule_after_id = None
        
        # Variables for Auto Organizer
        self.organizer_running = False
        
        # Auto clean running flag
        self.auto_clean_running = False
        
        # Delivery Monitor variables
        self.delivery_monitor_data = {}
        self.delivery_auto_scan = False
        self.delivery_scan_after_id = None
        
        # Variables for TO Mail Sender (AI-powered, individual per-recipient)
        self.to_recipients_file = tk.StringVar()
        self.to_subjects_file = tk.StringVar()
        self.to_templates_file = tk.StringVar()
        self.to_delay_min = tk.DoubleVar(value=5.0)
        self.to_delay_max = tk.DoubleVar(value=15.0)
        self.to_send_mode = tk.StringVar(value="MANUAL")
        self.to_running = False
        self.to_stop = False
        self.to_subject_index = 0
        self.to_template_index = 0
        self.to_account_vars = {}
        self.to_daily_limit = tk.IntVar(value=500)
        self.to_account_sent_today = {}
        self.to_account_limit_labels = {}
        # Occasional pause (spam-safe cool-down)
        self.to_pause_every_min = tk.IntVar(value=17)
        self.to_pause_every_max = tk.IntVar(value=25)
        self.to_pause_min      = tk.IntVar(value=5)
        self.to_pause_max      = tk.IntVar(value=10)
        self.to_pause_enabled  = tk.BooleanVar(value=True)
        self._pause_resume_event = threading.Event()
        self._pause_resume_event.set()   # start unblocked
        # Smart sender extras
        self.to_sender_company = tk.StringVar(value="Worldwidelead")
        self.to_groq_api_key   = tk.StringVar(value="")  # free key from console.groq.com
        # 10 rotating API keys
        self.to_groq_keys = [tk.StringVar(value="") for _ in range(50)]
        self._groq_key_index = 0  # rotation tracker
        self.to_sender_offer = tk.StringVar(
            value="B2B industry contact data – we supply verified email lists for any sector"
        )
        self.to_ai_preview_text = None
        # Approved template from preview window (None = auto-generate per recipient)
        self._preview_approved_subject = None
        self._preview_approved_body    = None

        self.create_ui()
        self.root.after(1000, self.load_outlook_accounts)
        self.root.after(2500, self._to_load_accounts)
        self.root.after(2000, self.refresh_daily_report)
        self.root.after(3000, self.load_config)  # load saved keys after UI ready
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
    

    # ================= CONFIG SAVE / LOAD =================
    def _test_groq_connection(self):
        """Test first filled Groq key and show result in the keys panel."""
        active_keys = [k.get().strip() for k in self.to_groq_keys if k.get().strip()]
        if not active_keys:
            if hasattr(self, 'groq_test_label'):
                self.groq_test_label.config(text="No key entered.", fg="#E74C3C")
            return
        key = active_keys[0]
        if hasattr(self, 'groq_test_label'):
            self.groq_test_label.config(text="Testing...", fg="#E67E22")
        self.root.update_idletasks()

        def _run():
            import urllib.request, urllib.error, json as _j
            try:
                payload = _j.dumps({
                    "model": "llama-3.3-70b-versatile",
                    "messages": [{"role": "user", "content": "Reply with just: OK"}],
                    "max_tokens": 5,
                }).encode("utf-8")
                req = urllib.request.Request(
                    "https://api.groq.com/openai/v1/chat/completions",
                    data=payload,
                    headers={
                        "Authorization": f"Bearer {key}",
                        "Content-Type": "application/json",
                        "User-Agent": "Mozilla/5.0",
                    },
                    method="POST"
                )
                with urllib.request.urlopen(req, timeout=15) as resp:
                    result = _j.loads(resp.read().decode("utf-8"))
                reply = result["choices"][0]["message"]["content"].strip()
                msg = f"Connected — {len(active_keys)} key(s) loaded"
                if hasattr(self, 'groq_test_label'):
                    self.root.after(0, lambda m=msg: self.groq_test_label.config(text=m, fg="#27AE60"))
            except urllib.error.HTTPError as e:
                code = e.code
                if code == 403:
                    msg = "403 — Key invalid. Create new key at console.groq.com"
                elif code == 401:
                    msg = "401 — Wrong key. Re-copy and paste."
                elif code == 429:
                    msg = "429 — Rate limit. Add more keys."
                else:
                    msg = f"HTTP {code} error"
                if hasattr(self, 'groq_test_label'):
                    self.root.after(0, lambda m=msg: self.groq_test_label.config(text=m, fg="#E74C3C"))
            except Exception as ex:
                msg = str(ex)[:60]
                if hasattr(self, 'groq_test_label'):
                    self.root.after(0, lambda m=msg: self.groq_test_label.config(text=m, fg="#E74C3C"))

        threading.Thread(target=_run, daemon=True).start()

    def _on_close(self):
        """Save config then close the window."""
        self.save_config()
        self.root.destroy()

    def save_config(self):
        """Save Groq keys and settings to disk — called on window close."""
        try:
            cfg = {
                "groq_keys": [k.get().strip() for k in self.to_groq_keys],
                "delay_min": self.to_delay_min.get(),
                "delay_max": self.to_delay_max.get(),
                "daily_limit": self.to_daily_limit.get(),
                "company_name": self.to_sender_company.get() if hasattr(self, "to_sender_company") else "",
                "sender_name": self.to_sender_name.get() if hasattr(self, "to_sender_name") else "",
            }
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                _json_cfg.dump(cfg, f, indent=2)
        except Exception as e:
            print(f"Config save error: {e}")

    def load_config(self):
        """Load saved Groq keys and settings from disk on startup."""
        try:
            if not _os_cfg.path.exists(CONFIG_FILE):
                return
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg = _json_cfg.load(f)
            # Load keys
            keys = cfg.get("groq_keys", [])
            for i, key in enumerate(keys):
                if i < len(self.to_groq_keys) and key:
                    self.to_groq_keys[i].set(key)
            # Load settings
            if cfg.get("delay_min"):
                self.to_delay_min.set(cfg["delay_min"])
            if cfg.get("delay_max"):
                self.to_delay_max.set(cfg["delay_max"])
            if cfg.get("daily_limit"):
                self.to_daily_limit.set(cfg["daily_limit"])
            if cfg.get("company_name") and hasattr(self, "to_sender_company"):
                self.to_sender_company.set(cfg["company_name"])
            if cfg.get("sender_name") and hasattr(self, "to_sender_name"):
                self.to_sender_name.set(cfg["sender_name"])
            filled = sum(1 for k in self.to_groq_keys if k.get().strip())
            if filled:
                print(f"Config loaded — {filled} Groq key(s) restored")
        except Exception as e:
            print(f"Config load error: {e}")

    # ================= UI CREATION =================
    def create_ui(self):
        """Create the main user interface with tabs"""
        # Create notebook for tabs
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=5, pady=5)
        
        # Tab 1: Email Cleaner
        self.tab_cleaner = tk.Frame(self.notebook, bg="#ECF0F1")
        self.notebook.add(self.tab_cleaner, text="📧 Email Cleaner")
        self.create_cleaner_tab()
        
        # Tab 2: Undeliverable Finder
        self.tab_finder = tk.Frame(self.notebook, bg="#ECF0F1")
        self.notebook.add(self.tab_finder, text="🔍 Undeliverable Finder")
        self.create_finder_tab()
        
        # Tab 3: Auto Organizer
        self.tab_organizer = tk.Frame(self.notebook, bg="#ECF0F1")
        self.notebook.add(self.tab_organizer, text="📂 Auto Organizer")
        self.create_organizer_tab()
        
        # Tab 4: BCC Mail Sender
        self.tab_sender = tk.Frame(self.notebook, bg="#ECF0F1")
        self.notebook.add(self.tab_sender, text="📨 BCC Mail Sender")
        self.create_sender_tab()
        
        # Tab 5: Undeliverable List Extractor
        self.tab_extractor = tk.Frame(self.notebook, bg="#ECF0F1")
        self.notebook.add(self.tab_extractor, text="📋 Extract Undeliverables")
        self.create_extractor_tab()
        
        # Tab 6: Delivery Monitor
        self.tab_delivery = tk.Frame(self.notebook, bg="#1A252F")
        self.notebook.add(self.tab_delivery, text="📊 Delivery Monitor")
        self.create_delivery_monitor_tab()

        # Tab 7: TO Mail Sender
        self.tab_to_sender = tk.Frame(self.notebook, bg="#ECF0F1")
        self.notebook.add(self.tab_to_sender, text="✉️ TO Mail Sender")
        self.create_to_sender_tab()
    
    # ================= TAB 1: EMAIL CLEANER =================
    def create_cleaner_tab(self):
        """Create Email Cleaner interface"""
        # Create main container with two-column layout
        main_container = tk.Frame(self.tab_cleaner, bg="#ECF0F1")
        main_container.pack(fill="both", expand=True)
        
        # Left Panel - Controls (60% width)
        left_panel = tk.Frame(main_container, bg="#ECF0F1")
        left_panel.pack(side="left", fill="both", expand=True, padx=(10, 5), pady=10)
        
        # Right Panel - Logs (40% width)
        right_panel = tk.Frame(main_container, bg="#ECF0F1")
        right_panel.pack(side="right", fill="both", expand=True, padx=(5, 10), pady=10)
        
        # ========== LEFT PANEL CONTENT ==========
        
        # Header Section
        header_frame = tk.Frame(left_panel, bg="#2C3E50", height=70)
        header_frame.pack(fill="x")
        header_frame.pack_propagate(False)
        
        tk.Label(
            header_frame,
            text="📧 EMAIL CLEANER",
            font=("Segoe UI", 16, "bold"),
            bg="#2C3E50",
            fg="white"
        ).pack(pady=8)
        
        tk.Label(
            header_frame,
            text="Intelligent Email Management - Parallel Processing",
            font=("Segoe UI", 9),
            bg="#2C3E50",
            fg="#BDC3C7"
        ).pack()
        
        # AUTO WORKFLOW Card
        auto_card = tk.Frame(left_panel, bg="white", relief="solid", borderwidth=1)
        auto_card.pack(fill="x", pady=15)
        
        # Card header
        card_header = tk.Frame(auto_card, bg="#27AE60", height=50)
        card_header.pack(fill="x")
        card_header.pack_propagate(False)
        
        tk.Label(
            card_header,
            text="⚡ AUTOMATED WORKFLOW",
            font=("Segoe UI", 13, "bold"),
            bg="#27AE60",
            fg="white"
        ).pack(pady=5)
        
        tk.Label(
            card_header,
            text="Complete 5-Step Email Cleanup",
            font=("Segoe UI", 8),
            bg="#27AE60",
            fg="#E8F8F5"
        ).pack()
        
        # Card body
        card_body = tk.Frame(auto_card, bg="white")
        card_body.pack(fill="x", padx=15, pady=12)
        
        # Steps in compact row
        steps_frame = tk.Frame(card_body, bg="white")
        steps_frame.pack(pady=8)
        
        steps = [
            ("1", "Extract", "#3498DB"),
            ("2", "Mark", "#9B59B6"),
            ("3", "Move Read", "#E74C3C"),
            ("4", "Move Sent", "#F39C12"),
            ("5", "Delete", "#E67E22")
        ]
        
        for num, text, color in steps:
            step_box = tk.Frame(steps_frame, bg="white")
            step_box.pack(side="left", padx=5)
            
            # Number circle
            circle = tk.Frame(step_box, bg=color, width=35, height=35)
            circle.pack()
            circle.pack_propagate(False)
            
            tk.Label(
                circle,
                text=num,
                font=("Segoe UI", 12, "bold"),
                bg=color,
                fg="white"
            ).place(relx=0.5, rely=0.5, anchor="center")
            
            tk.Label(
                step_box,
                text=text,
                font=("Segoe UI", 7),
                bg="white",
                fg="#34495E"
            ).pack()
            
            # Arrow
            if num != "5":
                tk.Label(
                    steps_frame,
                    text="→",
                    font=("Segoe UI", 12),
                    bg="white",
                    fg="#BDC3C7"
                ).pack(side="left")
        
        # Main button
        self.auto_btn = tk.Button(
            card_body,
            text="🚀 START AUTO CLEAN",
            font=("Segoe UI", 12, "bold"),
            bg="#27AE60",
            fg="white",
            activebackground="#229954",
            relief="flat",
            cursor="hand2",
            height=2,
            command=self.auto_clean_all
        )
        self.auto_btn.pack(fill="x", pady=10)
        
        self.auto_btn.bind("<Enter>", lambda e: self.auto_btn.config(bg="#229954"))
        self.auto_btn.bind("<Leave>", lambda e: self.auto_btn.config(bg="#27AE60"))
        
        tk.Label(
            card_body,
            text="✓ All accounts processed simultaneously",
            font=("Segoe UI", 8, "italic"),
            bg="white",
            fg="#7F8C8D"
        ).pack()
        
        # Separator
        tk.Frame(left_panel, bg="#BDC3C7", height=1).pack(fill="x", pady=12)
        
        # Manual Operations
        tk.Label(
            left_panel,
            text="MANUAL OPERATIONS",
            font=("Segoe UI", 11, "bold"),
            bg="#ECF0F1",
            fg="#2C3E50"
        ).pack(pady=5)
        
        tk.Label(
            left_panel,
            text="Run individual operations with parallel processing",
            font=("Segoe UI", 8),
            bg="#ECF0F1",
            fg="#7F8C8D"
        ).pack(pady=2)
        
        # Compact operation cards in 2x2 grid
        ops_container = tk.Frame(left_panel, bg="#ECF0F1")
        ops_container.pack(pady=10, fill="x")
        
        operations = [
            ("📖", "MARK READ", "Read Subfolder", "#3498DB", self.mark_read_folder),
            ("🗑️", "MOVE READ", "Inbox → Deleted", "#E74C3C", self.delete_read),
            ("📨", "MOVE SENT", "To Deleted", "#9B59B6", self.clear_sent),
            ("🧹", "DELETE ALL", "Permanent", "#F39C12", self.clear_deleted)
        ]
        
        for i, (icon, title, desc, color, cmd) in enumerate(operations):
            row = i // 2
            col = i % 2
            
            card = tk.Frame(ops_container, bg="white", relief="solid", borderwidth=1)
            card.grid(row=row, column=col, padx=5, pady=5, sticky="nsew")
            
            ops_container.grid_rowconfigure(row, weight=1)
            ops_container.grid_columnconfigure(col, weight=1)
            
            # Icon and text
            content_frame = tk.Frame(card, bg="white")
            content_frame.pack(expand=True, fill="both", padx=12, pady=10)
            
            tk.Label(
                content_frame,
                text=icon,
                font=("Segoe UI", 20),
                bg="white"
            ).pack(side="left", padx=(0, 10))
            
            text_frame = tk.Frame(content_frame, bg="white")
            text_frame.pack(side="left", fill="both", expand=True)
            
            tk.Label(
                text_frame,
                text=title,
                font=("Segoe UI", 9, "bold"),
                bg="white",
                fg=color,
                anchor="w"
            ).pack(anchor="w")
            
            tk.Label(
                text_frame,
                text=desc,
                font=("Segoe UI", 7),
                bg="white",
                fg="#7F8C8D",
                anchor="w"
            ).pack(anchor="w")
            
            # Run button
            btn = tk.Button(
                card,
                text="RUN",
                font=("Segoe UI", 8, "bold"),
                bg=color,
                fg="white",
                relief="flat",
                cursor="hand2",
                command=cmd
            )
            btn.pack(fill="x", padx=10, pady=(0, 10))
            
            btn.bind("<Enter>", lambda e, b=btn, c=color: b.config(bg=self._darken_color(c)))
            btn.bind("<Leave>", lambda e, b=btn, c=color: b.config(bg=c))
        
        # ========== RIGHT PANEL - ACTIVITY LOG ==========
        
        log_header = tk.Frame(right_panel, bg="#34495E", height=50)
        log_header.pack(fill="x")
        log_header.pack_propagate(False)
        
        tk.Label(
            log_header,
            text="📊 ACTIVITY LOG",
            font=("Segoe UI", 13, "bold"),
            bg="#34495E",
            fg="white"
        ).pack(pady=12)
        
        log_container = tk.Frame(right_panel, bg="#2C3E50", relief="solid", borderwidth=1)
        log_container.pack(fill="both", expand=True)
        
        self.cleaner_log = scrolledtext.ScrolledText(
            log_container,
            font=("Consolas", 9),
            bg="#1E1E1E",
            fg="#00FF00",
            insertbackground="white",
            relief="flat",
            padx=10,
            pady=10,
            wrap="word"
        )
        self.cleaner_log.pack(fill="both", expand=True, padx=2, pady=2)
        
        # Initial log
        self.log_cleaner("=" * 60)
        self.log_cleaner("EMAIL CLEANER - SYSTEM READY")
        self.log_cleaner("=" * 60)
        self.log_cleaner("")
        self.log_cleaner("✓ Parallel processing enabled")
        self.log_cleaner("✓ All accounts processed simultaneously")
        self.log_cleaner("✓ Ready for automated workflow")
        self.log_cleaner("")
        self.log_cleaner("=" * 60)
        self.log_cleaner("")
    
    def _darken_color(self, hex_color):
        """Darken a hex color by 20% for hover effect"""
        hex_color = hex_color.lstrip('#')
        rgb = tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
        darkened = tuple(int(c * 0.8) for c in rgb)
        return f'#{darkened[0]:02x}{darkened[1]:02x}{darkened[2]:02x}'
    
    def log_cleaner(self, msg):
        """Log message to cleaner tab"""
        self.cleaner_log.insert(tk.END, msg + "\n")
        self.cleaner_log.see(tk.END)
        self.root.update_idletasks()
    
    # ================= AUTO CLEAN ALL WORKFLOW =================
    def auto_clean_all(self):
        """Run all 5 cleaning operations automatically in sequence"""
        if self.auto_clean_running:
            messagebox.showwarning("Already Running", "Auto clean is already in progress!")
            return
        
        response = messagebox.askyesno(
            "Confirm Auto Clean",
            "This will run all 5 operations automatically:\n\n" +
            "1. Extract Undeliverables (Save to Desktop with timestamp)\n" +
            "2. Mark emails in Read subfolder as read\n" +
            "3. Move read emails from Inbox to Deleted Items\n" +
            "4. Move all Sent Items to Deleted Items\n" +
            "5. Permanently delete all from Deleted Items\n\n" +
            "ALL ACCOUNTS will be processed in parallel.\n\n" +
            "Continue?"
        )
        
        if response:
            threading.Thread(target=self._auto_clean_all_worker, daemon=True).start()
    
    def _auto_clean_all_worker(self):
        """Worker thread for automated cleaning workflow"""
        self.auto_clean_running = True
        
        self.log_cleaner("\n" + "="*80)
        self.log_cleaner("🚀 STARTING AUTO CLEAN WORKFLOW (5 STEPS)")
        self.log_cleaner("="*80 + "\n")
        
        try:
            # STEP 1: Extract Undeliverables
            self.log_cleaner("📋 STEP 1/5: Extracting Undeliverables from Deleted Items...")
            self._run_extraction_for_auto_clean()
            self.log_cleaner("✅ STEP 1/5 COMPLETED\n")
            time.sleep(2)
            
            # STEP 2: Mark Read Folder
            self.log_cleaner("📖 STEP 2/5: Marking emails in Read subfolder as read...")
            self._mark_read_folder_worker()
            self.log_cleaner("✅ STEP 2/5 COMPLETED\n")
            time.sleep(2)
            
            # STEP 3: Move Read Emails
            self.log_cleaner("🗑 STEP 3/5: Moving read emails from Inbox to Deleted Items...")
            self._delete_read_worker()
            self.log_cleaner("✅ STEP 3/5 COMPLETED\n")
            time.sleep(2)
            
            # STEP 4: Clear Sent Items
            self.log_cleaner("📨 STEP 4/5: Moving Sent Items to Deleted Items...")
            self._clear_sent_worker()
            self.log_cleaner("✅ STEP 4/5 COMPLETED\n")
            time.sleep(2)
            
            # STEP 5: Permanently Delete
            self.log_cleaner("🧹 STEP 5/5: Permanently deleting all from Deleted Items...")
            self._clear_deleted_worker()
            self.log_cleaner("✅ STEP 5/5 COMPLETED\n")
            
            self.log_cleaner("\n" + "="*80)
            self.log_cleaner("✅ AUTO CLEAN WORKFLOW COMPLETED SUCCESSFULLY!")
            self.log_cleaner("="*80 + "\n")
            
            messagebox.showinfo(
                "Auto Clean Complete",
                "All 5 operations completed successfully!\n\n" +
                "✅ Extract Undeliverables\n" +
                "✅ Mark Read\n" +
                "✅ Move Read Emails\n" +
                "✅ Move Sent Items\n" +
                "✅ Permanent Delete\n\n" +
                "Check the log for details."
            )
            
        except Exception as e:
            self.log_cleaner(f"\n❌ ERROR in auto clean workflow: {str(e)}")
            messagebox.showerror("Error", f"Auto clean failed: {str(e)}")
        finally:
            self.auto_clean_running = False
    
    def _run_extraction_for_auto_clean(self):
        """Run extraction once for auto clean workflow with timestamp in filename"""
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        store_names = [store.DisplayName for store in outlook.Stores]
        pythoncom.CoUninitialize()
        
        all_emails = set()
        total_scanned = 0
        
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {executor.submit(self._extract_from_store, store): store for store in store_names}
            
            for future in as_completed(futures):
                store = futures[future]
                emails, scanned = future.result()
                all_emails.update(emails)
                total_scanned += scanned
                
                self.log_cleaner(f"   ✅ {store}: Scanned {scanned}, Found {len(emails)} undeliverables")
        
        # Generate filename with timestamp
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_file = os.path.join(
            os.path.expanduser("~"),
            "Desktop",
            f"undeliverables_all_accounts_{timestamp}.txt"
        )
        
        with open(out_file, "w", encoding="utf-8") as f:
            for email in sorted(all_emails):
                f.write(email + "\n")
        
        self.log_cleaner(f"   📊 Total: Scanned {total_scanned}, Found {len(all_emails)} undeliverables")
        self.log_cleaner(f"   💾 Saved to: {out_file}")
    
    def mark_read_folder(self):
        """Mark emails in Read subfolder as read"""
        threading.Thread(target=self._mark_read_folder_worker, daemon=True).start()
    
    def _process_account_mark_read(self, acc):
        """Process single account for marking read (parallel worker)"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            account = None
            for a in outlook.Folders:
                if a.Name == acc:
                    account = a
                    break
            
            if not account:
                return 0, f"⚠️ Account not found: {acc}"
            
            total = 0
            try:
                inbox = account.Folders["Inbox"]
                read_folder = inbox.Folders["Read"]
                
                for mail in list(read_folder.Items):
                    try:
                        if mail.UnRead:
                            mail.UnRead = False
                            total += 1
                    except:
                        pass
                
                return total, f"✅ {account.Name}: {total} emails marked as read"
            except:
                return 0, f"⚠️ Read subfolder not found in Inbox: {account.Name}"
        finally:
            pythoncom.CoUninitialize()
    
    def _mark_read_folder_worker(self):
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        
        # Get all account names
        account_names = [acc.Name for acc in outlook.Folders]
        pythoncom.CoUninitialize()
        
        self.log_cleaner(f"\n📖 MARKING EMAILS AS READ (PARALLEL - {len(account_names)} ACCOUNTS)")
        self.log_cleaner(f"⚡ Processing all accounts simultaneously...\n")
        
        total = 0
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {executor.submit(self._process_account_mark_read, acc): acc for acc in account_names}
            
            for future in as_completed(futures):
                count, msg = future.result()
                total += count
                self.log_cleaner(msg)
        
        self.log_cleaner(f"\n✅ DONE | Total emails marked as Read: {total}\n")
    
    def delete_read(self):
        """Move read emails from inbox to deleted items"""
        threading.Thread(target=self._delete_read_worker, daemon=True).start()
    
    def _process_account_delete_read(self, acc):
        """Process single account for deleting read emails (parallel worker)"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            account = None
            for a in outlook.Folders:
                if a.Name == acc:
                    account = a
                    break
            
            if not account:
                return 0, f"⚠️ Account not found: {acc}"
            
            total = 0
            try:
                inbox = account.Folders["Inbox"]
                deleted = account.Folders["Deleted Items"]
                
                for mail in list(inbox.Items):
                    try:
                        if mail.UnRead is False:
                            mail.Move(deleted)
                            total += 1
                    except:
                        pass
                
                return total, f"✅ {account.Name}: {total} read emails moved to Deleted"
            except:
                return 0, f"⚠️ Inbox error: {account.Name}"
        finally:
            pythoncom.CoUninitialize()
    
    def _delete_read_worker(self):
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        account_names = [acc.Name for acc in outlook.Folders]
        pythoncom.CoUninitialize()
        
        self.log_cleaner(f"\n🗑 MOVING READ EMAILS FROM INBOX TO DELETED ITEMS (PARALLEL)")
        self.log_cleaner(f"⚡ Processing {len(account_names)} accounts simultaneously...\n")
        
        total = 0
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {executor.submit(self._process_account_delete_read, acc): acc for acc in account_names}
            
            for future in as_completed(futures):
                count, msg = future.result()
                total += count
                self.log_cleaner(msg)
        
        self.log_cleaner(f"\n✅ DONE | Total read emails moved to Deleted Items: {total}\n")
    
    def clear_sent(self):
        """Move sent items to deleted items"""
        threading.Thread(target=self._clear_sent_worker, daemon=True).start()
    
    def _process_account_clear_sent(self, acc):
        """Process single account for clearing sent items (parallel worker)"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            account = None
            for a in outlook.Folders:
                if a.Name == acc:
                    account = a
                    break
            
            if not account:
                return 0, f"⚠️ Account not found: {acc}"
            
            total = 0
            try:
                sent = account.Folders["Sent Items"]
                deleted = account.Folders["Deleted Items"]
                
                for i in range(sent.Items.Count, 0, -1):
                    try:
                        mail = sent.Items.Item(i)
                        mail.Move(deleted)
                        total += 1
                    except:
                        pass
                
                return total, f"✅ {account.Name}: {total} sent items moved to Deleted"
            except:
                return 0, f"⚠️ Sent Items error: {account.Name}"
        finally:
            pythoncom.CoUninitialize()
    
    def _clear_sent_worker(self):
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        account_names = [acc.Name for acc in outlook.Folders]
        pythoncom.CoUninitialize()
        
        self.log_cleaner(f"\n📨 MOVING SENT ITEMS TO DELETED ITEMS (PARALLEL)")
        self.log_cleaner(f"⚡ Processing {len(account_names)} accounts simultaneously...\n")
        
        total = 0
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {executor.submit(self._process_account_clear_sent, acc): acc for acc in account_names}
            
            for future in as_completed(futures):
                count, msg = future.result()
                total += count
                self.log_cleaner(msg)
        
        self.log_cleaner(f"\n✅ DONE | Total sent emails moved to Deleted Items: {total}\n")
    
    def clear_deleted(self):
        """Permanently clear deleted items"""
        threading.Thread(target=self._clear_deleted_worker, daemon=True).start()
    
    def _process_account_clear_deleted(self, acc):
        """Process single account for clearing deleted items (parallel worker)"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            account = None
            for a in outlook.Folders:
                if a.Name == acc:
                    account = a
                    break
            
            if not account:
                return 0, f"⚠️ Account not found: {acc}"
            
            total = 0
            try:
                deleted = account.Folders["Deleted Items"]
                
                for i in range(deleted.Items.Count, 0, -1):
                    try:
                        mail = deleted.Items.Item(i)
                        mail.Delete()
                        total += 1
                    except:
                        pass
                
                return total, f"✅ {account.Name}: {total} emails permanently deleted"
            except:
                return 0, f"⚠️ Deleted Items error: {account.Name}"
        finally:
            pythoncom.CoUninitialize()
    
    def _clear_deleted_worker(self):
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        account_names = [acc.Name for acc in outlook.Folders]
        pythoncom.CoUninitialize()
        
        self.log_cleaner(f"\n🧹 PERMANENTLY CLEARING DELETED ITEMS (PARALLEL)")
        self.log_cleaner(f"⚡ Processing {len(account_names)} accounts simultaneously...\n")
        
        total = 0
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {executor.submit(self._process_account_clear_deleted, acc): acc for acc in account_names}
            
            for future in as_completed(futures):
                count, msg = future.result()
                total += count
                self.log_cleaner(msg)
        
        self.log_cleaner(f"\n✅ DONE | Total permanently deleted emails: {total}\n")
    
    # ================= TAB 2: UNDELIVERABLE FINDER =================
    def create_finder_tab(self):
        """Create Undeliverable Finder interface"""
        tk.Label(
            self.tab_finder,
            text="Find Invalid Sender Errors - Scan All Inboxes (PARALLEL MODE)",
            font=("Arial", 14, "bold")
        ).pack(pady=10)
        
        tk.Button(
            self.tab_finder,
            text="🔍 SCAN FOR INVALID SENDER ERRORS",
            width=40,
            height=2,
            bg="green",
            fg="white",
            font=("Arial", 11, "bold"),
            command=self.scan_invalid_sender
        ).pack(pady=10)
        
        self.finder_log = scrolledtext.ScrolledText(
            self.tab_finder,
            font=("Consolas", 10),
            bg="black",
            fg="lime",
            height=35
        )
        self.finder_log.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.log_finder("📬 Undeliverable Finder Ready (PARALLEL MODE)")
        self.log_finder("➡ Click SCAN to find which Outlook ID received invalid sender errors")
        self.log_finder("➡ ⚡ All accounts scanned simultaneously for maximum speed!\n")
    
    def log_finder(self, msg):
        """Log message to finder tab"""
        self.finder_log.insert(tk.END, msg + "\n")
        self.finder_log.see(tk.END)
        self.root.update_idletasks()
    
    def scan_invalid_sender(self):
        """Scan for invalid sender errors"""
        threading.Thread(target=self._scan_invalid_sender_worker, daemon=True).start()
    
    def _scan_account_invalid_sender(self, acc):
        """Scan single account for invalid sender errors (parallel worker)"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            account = None
            for a in outlook.Folders:
                if a.Name == acc:
                    account = a
                    break
            
            if not account:
                return []
            
            results = []
            try:
                inbox = account.Folders["Inbox"]
                items = inbox.Items
                items.Sort("[ReceivedTime]", True)
                
                for mail in items:
                    try:
                        if UNDELIVERABLE_ERROR in str(mail.Body):
                            results.append({
                                'account': account.Name,
                                'subject': mail.Subject,
                                'received': mail.ReceivedTime
                            })
                    except:
                        pass
            except:
                pass
            
            return results
        finally:
            pythoncom.CoUninitialize()
    
    def _scan_invalid_sender_worker(self):
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        account_names = [acc.Name for acc in outlook.Folders]
        pythoncom.CoUninitialize()
        
        start_time = datetime.now()
        self.log_finder(f"\n🔍 Scanning {len(account_names)} Outlook Inboxes (PARALLEL)...")
        self.log_finder(f"⏱ Scan started at: {start_time.strftime('%Y-%m-%d %H:%M:%S')}")
        self.log_finder(f"⚡ Processing all accounts simultaneously...\n")
        
        all_results = []
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {executor.submit(self._scan_account_invalid_sender, acc): acc for acc in account_names}
            
            for future in as_completed(futures):
                results = future.result()
                all_results.extend(results)
        
        # Display results
        for result in all_results:
            self.log_finder("🚨 INVALID SENDER ERROR FOUND")
            self.log_finder(f"📧 Outlook ID (Mailbox): {result['account']}")
            self.log_finder(f"📨 Subject: {result['subject']}")
            self.log_finder(f"🕒 Received Time: {result['received']}")
            self.log_finder("-" * 60)
        
        end_time = datetime.now()
        self.log_finder(f"\n✅ Scan completed")
        self.log_finder(f"📊 Total found: {len(all_results)}")
        self.log_finder(f"⏱ Scan finished at: {end_time.strftime('%Y-%m-%d %H:%M:%S')}")
        self.log_finder(f"⌛ Duration: {str(end_time - start_time)}")
        self.log_finder(f"⚡ Speed: {len(account_names)} accounts scanned in parallel!\n")
    
    # ================= TAB 3: AUTO ORGANIZER =================
    def create_organizer_tab(self):
        """Create Auto Organizer interface"""
        tk.Label(
            self.tab_organizer,
            text="Auto Organizer - Move Junk and Organize Inbox (PARALLEL MODE)",
            font=("Arial", 14, "bold")
        ).pack(pady=10)
        
        btn_frame = tk.Frame(self.tab_organizer)
        btn_frame.pack(pady=10)
        
        tk.Button(
            btn_frame,
            text="▶ START (Run Once - All Accounts)",
            width=30,
            height=2,
            bg="green",
            fg="white",
            font=("Arial", 11, "bold"),
            command=self.start_organizer
        ).pack(side=tk.LEFT, padx=10)
        
        tk.Button(
            btn_frame,
            text="⏸ STOP",
            width=15,
            height=2,
            bg="grey",
            fg="white",
            font=("Arial", 11, "bold"),
            command=self.stop_organizer
        ).pack(side=tk.LEFT, padx=10)
        
        self.organizer_log = scrolledtext.ScrolledText(
            self.tab_organizer,
            font=("Consolas", 10),
            bg="black",
            fg="lime",
            height=35
        )
        self.organizer_log.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.log_organizer("📬 Auto Organizer Ready (PARALLEL MODE)")
        self.log_organizer("➡ Click START to run ONE cycle on all accounts")
        self.log_organizer("➡ Moves: Junk → Inbox, Read emails → Read folder, Bounces → Deleted")
        self.log_organizer("➡ ⚡ All accounts processed simultaneously!\n")
    
    def log_organizer(self, msg):
        """Log message to organizer tab"""
        self.organizer_log.insert(tk.END, msg + "\n")
        self.organizer_log.see(tk.END)
        self.root.update_idletasks()
    
    def start_organizer(self):
        """Start the auto organizer"""
        if not self.organizer_running:
            threading.Thread(target=self._organizer_worker, daemon=True).start()
            self.log_organizer("▶ START pressed")
    
    def stop_organizer(self):
        """Stop the auto organizer"""
        self.log_organizer("ℹ️ Stop not required (single-cycle mode)")
    
    def _process_account_organizer(self, acc):
        """Process single account for organization (parallel worker)"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            account = None
            for a in outlook.Folders:
                if a.Name == acc:
                    account = a
                    break
            
            if not account:
                return 0, 0, 0
            
            junk_moved = 0
            read_moved = 0
            deleted_moved = 0
            
            # Junk sync
            try:
                inbox = account.Folders["Inbox"]
                junk = account.Folders["Junk Email"]
                
                for i in range(junk.Items.Count, 0, -1):
                    try:
                        mail = junk.Items.Item(i)
                        mail.Move(inbox)
                        junk_moved += 1
                    except:
                        pass
            except:
                pass
            
            # Process inbox
            try:
                inbox = account.Folders["Inbox"]
                deleted = account.Folders["Deleted Items"]
                read_folder = get_or_create_folder(inbox, "Read")
                
                items = inbox.Items
                items.Sort("[ReceivedTime]", True)
                
                for mail in list(items):
                    try:
                        subject = str(mail.Subject)
                        
                        if any(subject.startswith(k) for k in DELETE_KEYWORDS):
                            mail.Move(deleted)
                            deleted_moved += 1
                        elif any(subject.startswith(k) for k in READ_KEYWORDS):
                            mail.Move(read_folder)
                            read_moved += 1
                    except:
                        pass
            except:
                pass
            
            return junk_moved, read_moved, deleted_moved
        finally:
            pythoncom.CoUninitialize()
    
    def _organizer_worker(self):
        self.organizer_running = True
        
        pythoncom.CoInitialize()
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        account_names = [acc.Name for acc in outlook.Folders]
        pythoncom.CoUninitialize()
        
        self.log_organizer(f"\n🔄 ===== RUNNING ONE CYCLE (PARALLEL - {len(account_names)} ACCOUNTS) =====")
        self.log_organizer(f"⚡ Processing all accounts simultaneously...\n")
        
        total_junk = 0
        total_read = 0
        total_deleted = 0
        
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = {executor.submit(self._process_account_organizer, acc): acc for acc in account_names}
            
            for future in as_completed(futures):
                acc = futures[future]
                junk, read, deleted = future.result()
                total_junk += junk
                total_read += read
                total_deleted += deleted
                
                self.log_organizer(f"✅ {acc}: Junk={junk}, Read={read}, Deleted={deleted}")
        
        self.log_organizer("\n📦 FINAL SUMMARY")
        self.log_organizer(f"🟡 Junk → Inbox: {total_junk}")
        self.log_organizer(f"🟢 Read → Read folder: {total_read}")
        self.log_organizer(f"🔴 Deleted (bounces): {total_deleted}")
        self.log_organizer(f"⚡ {len(account_names)} accounts processed in parallel!")
        
        self.organizer_running = False
        self.log_organizer("\n✅ Cycle completed. Click START again to run manually.")
    
    # ================= TAB 4: BCC MAIL SENDER =================
    def create_sender_tab(self):
        """Create BCC Mail Sender interface"""
        # Top frame
        top_frame = tk.Frame(self.tab_sender)
        top_frame.pack(fill="x", padx=10, pady=5)
        
        # Control buttons (top right)
        btn_frame = tk.Frame(top_frame)
        btn_frame.pack(side="right")

        # ── Delay Between Emails (shown above Send Now) ──
        delay_email_frame = tk.Frame(btn_frame, bg="#FEF9E7", relief="solid", bd=1)
        delay_email_frame.pack(fill="x", pady=(0, 6))

        tk.Label(
            delay_email_frame,
            text="⏱ Delay Between Emails (random)",
            font=("Arial", 8, "bold"),
            bg="#FEF9E7",
            fg="#7D6608"
        ).pack(anchor="w", padx=6, pady=(4, 0))

        delay_row = tk.Frame(delay_email_frame, bg="#FEF9E7")
        delay_row.pack(fill="x", padx=6, pady=(2, 4))

        tk.Label(delay_row, text="Min:", font=("Arial", 8), bg="#FEF9E7", fg="#7D6608").pack(side="left")
        tk.Entry(
            delay_row,
            textvariable=self.delay_between_emails_min,
            width=5,
            font=("Arial", 10, "bold")
        ).pack(side="left", padx=(2, 4))

        tk.Label(delay_row, text="Max:", font=("Arial", 8), bg="#FEF9E7", fg="#7D6608").pack(side="left")
        tk.Entry(
            delay_row,
            textvariable=self.delay_between_emails_max,
            width=5,
            font=("Arial", 10, "bold")
        ).pack(side="left", padx=(2, 4))

        tk.Label(
            delay_row,
            text="sec",
            font=("Arial", 8),
            bg="#FEF9E7",
            fg="#7D6608"
        ).pack(side="left")

        # ── Send Now ──
        tk.Button(
            btn_frame,
            text="📤 SEND NOW",
            bg="#27AE60",
            fg="white",
            width=18,
            height=2,
            font=("Arial", 10, "bold"),
            command=self.send_now
        ).pack(pady=(0, 4))

        # ── Schedule Time ──
        tk.Button(
            btn_frame,
            text="⏰ SCHEDULE TIME",
            bg="#2980B9",
            fg="white",
            width=18,
            height=2,
            font=("Arial", 10, "bold"),
            command=self.toggle_schedule_panel
        ).pack(pady=(0, 4))

        # ── Schedule panel (hidden until button clicked) ──
        self.schedule_panel = tk.Frame(btn_frame, bg="#EAF4FC", relief="solid", bd=1)
        # Not packed yet – shown on demand

        tk.Label(self.schedule_panel, text="Start campaign at:", bg="#EAF4FC",
                 font=("Arial", 8, "bold")).grid(row=0, column=0, columnspan=3, sticky="w", padx=4, pady=(4,0))

        self.sched_hour = tk.StringVar(value=datetime.now().strftime("%I"))
        self.sched_min  = tk.StringVar(value=datetime.now().strftime("%M"))
        self.sched_ampm = tk.StringVar(value=datetime.now().strftime("%p"))

        tk.Spinbox(self.schedule_panel, from_=1, to=12, textvariable=self.sched_hour,
                   width=3, font=("Arial", 10, "bold"), format="%02.0f").grid(row=1, column=0, padx=(4,1), pady=4)
        tk.Label(self.schedule_panel, text=":", bg="#EAF4FC", font=("Arial", 12, "bold")).grid(row=1, column=1)
        tk.Spinbox(self.schedule_panel, from_=0, to=59, textvariable=self.sched_min,
                   width=3, font=("Arial", 10, "bold"), format="%02.0f").grid(row=1, column=2, padx=(1,4))
        tk.OptionMenu(self.schedule_panel, self.sched_ampm, "AM", "PM").grid(row=1, column=3, padx=(0,4))

        tk.Button(self.schedule_panel, text="✅ CONFIRM SCHEDULE", bg="#2980B9", fg="white",
                  font=("Arial", 8, "bold"), command=self.confirm_schedule).grid(
                  row=2, column=0, columnspan=4, sticky="ew", padx=4, pady=(0,4))

        self.schedule_status_label = tk.Label(btn_frame, text="", fg="#2980B9",
                                              font=("Arial", 8, "bold"), wraplength=150)
        self.schedule_status_label.pack()

        # ── Stop ──
        tk.Button(
            btn_frame,
            text="⛔ STOP",
            bg="#C0392B",
            fg="white",
            width=18,
            height=2,
            font=("Arial", 10, "bold"),
            command=self.stop_sending
        ).pack()
        
        # Left side - Account selection
        left_frame = tk.Frame(top_frame)
        left_frame.pack(side="left")
        
        account_frame = tk.LabelFrame(left_frame, text="Select Outlook Sending Accounts")
        account_frame.pack()
        
        canvas = tk.Canvas(account_frame, height=160, width=420)
        scroll = tk.Scrollbar(account_frame, orient="vertical", command=canvas.yview)
        self.accounts_inner = tk.Frame(canvas)
        
        self.accounts_inner.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.accounts_inner, anchor="nw")
        canvas.configure(yscrollcommand=scroll.set)
        
        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        
        # File inputs
        file_frame = tk.Frame(top_frame)
        file_frame.pack(side="left", padx=30)

        # -- Count labels stored for live update --
        self.count_recipients  = tk.StringVar(value="0 emails")
        self.count_subjects    = tk.StringVar(value="0 lines")
        self.count_pitches     = tk.StringVar(value="0 pitches")

        def make_row(row, label, var, count_var, color="#27AE60"):
            tk.Label(file_frame, text=label, anchor="w", width=20).grid(row=row, column=0, sticky="w", pady=2)
            tk.Entry(file_frame, textvariable=var, width=44).grid(row=row, column=1, pady=2)
            tk.Button(
                file_frame, text="Browse",
                command=lambda v=var: self.browse_file_and_count(v)
            ).grid(row=row, column=2, padx=4)
            tk.Label(file_frame, textvariable=count_var, fg=color,
                     font=("Arial", 9, "bold"), width=12, anchor="w").grid(row=row, column=3, sticky="w")

        make_row(0, "Recipients File",    self.recipients_file,  self.count_recipients,  "#27AE60")
        make_row(1, "Subjects File",      self.subjects_file,    self.count_subjects,    "#2980B9")
        make_row(2, "Templates/Pitches",  self.templates_file,   self.count_pitches,     "#8E44AD")

        # Live summary bar
        summary_frame = tk.Frame(file_frame, bg="#2C3E50", relief="flat")
        summary_frame.grid(row=3, column=0, columnspan=4, sticky="ew", pady=(8, 0))

        tk.Label(summary_frame, text="📊 LOADED:", bg="#2C3E50", fg="white",
                 font=("Consolas", 9, "bold")).pack(side="left", padx=(8,4))

        for label_text, var, color in [
            ("Recipients",  self.count_recipients,  "#2ECC71"),
            ("Subjects",    self.count_subjects,    "#3498DB"),
            ("Pitches",     self.count_pitches,     "#9B59B6"),
        ]:
            tk.Label(summary_frame, text=f"{label_text}:", bg="#2C3E50",
                     fg="#BDC3C7", font=("Consolas", 9)).pack(side="left", padx=(6,1))
            tk.Label(summary_frame, textvariable=var, bg="#2C3E50",
                     fg=color, font=("Consolas", 9, "bold")).pack(side="left", padx=(0,8))

        # Trace vars so counts update when path is typed manually too
        for var, fn in [
            (self.recipients_file,  lambda *a: self._refresh_count(self.recipients_file,  self.count_recipients,  "emails",  load_recipients)),
            (self.subjects_file,    lambda *a: self._refresh_count(self.subjects_file,    self.count_subjects,    "lines",   load_lines)),
            (self.templates_file,   lambda *a: self._refresh_count(self.templates_file,   self.count_pitches,     "pitches", load_templates)),
        ]:
            var.trace_add("write", fn)
        
        # Options
        opt_frame = tk.Frame(self.tab_sender)
        opt_frame.pack(anchor="w", padx=15)
        
        tk.Label(opt_frame, text="BCC Batch Size Min").grid(row=0, column=0, sticky="w")
        tk.Entry(opt_frame, textvariable=self.bcc_batch_min, width=8).grid(row=0, column=1, sticky="w")
        tk.Label(opt_frame, text="Max").grid(row=0, column=2, sticky="w", padx=(12, 0))
        tk.Entry(opt_frame, textvariable=self.bcc_batch_max, width=8).grid(row=0, column=3, sticky="w")
        tk.Label(opt_frame, text="⟵ random batch size", fg="#7F8C8D",
                 font=("Arial", 8, "italic")).grid(row=0, column=4, sticky="w", padx=6)
        
        # Randomized delay row
        tk.Label(opt_frame, text="Delay Min (sec)").grid(row=1, column=0, sticky="w")
        tk.Entry(opt_frame, textvariable=self.delay_min, width=8).grid(row=1, column=1, sticky="w")
        tk.Label(opt_frame, text="Delay Max (sec)").grid(row=1, column=2, sticky="w", padx=(12,0))
        tk.Entry(opt_frame, textvariable=self.delay_max, width=8).grid(row=1, column=3, sticky="w")
        tk.Label(opt_frame, text="⟵ random between these", fg="#7F8C8D",
                 font=("Arial", 8, "italic")).grid(row=1, column=4, sticky="w", padx=6)
        
        # Daily limit per account
        tk.Label(opt_frame, text="Daily Limit/Account:").grid(row=2, column=0, sticky="w")
        tk.Entry(opt_frame, textvariable=self.daily_limit, width=8).grid(row=2, column=1, sticky="w")
        tk.Label(opt_frame, text="⟵ max emails sent per account per day (0 = unlimited)",
                 fg="#C0392B", font=("Arial", 8, "italic")).grid(row=2, column=2, columnspan=3, sticky="w", padx=6)

        # Countdown timer display
        tk.Label(opt_frame, text="Next Batch In:").grid(row=3, column=0, sticky="w")
        self.countdown_label = tk.Label(
            opt_frame, 
            text="--:--:--", 
            font=("Arial", 11, "bold"),
            fg="blue"
        )
        self.countdown_label.grid(row=3, column=1, sticky="w")
        
        # System time for next batch
        tk.Label(opt_frame, text="Next Batch At:").grid(row=4, column=0, sticky="w")
        self.next_batch_time_label = tk.Label(
            opt_frame, 
            text="--:--:-- --", 
            font=("Arial", 11, "bold"),
            fg="green"
        )
        self.next_batch_time_label.grid(row=4, column=1, sticky="w")

        # Actual randomized delay chosen label
        tk.Label(opt_frame, text="Chosen Delay:").grid(row=5, column=0, sticky="w")
        self.chosen_delay_label = tk.Label(
            opt_frame,
            text="--",
            font=("Arial", 10, "bold"),
            fg="#8E44AD"
        )
        self.chosen_delay_label.grid(row=5, column=1, sticky="w")
        
        # Mode selection
        mode_frame = tk.LabelFrame(self.tab_sender, text="Sending Mode")
        mode_frame.pack(anchor="w", padx=15, pady=5)
        
        tk.Radiobutton(
            mode_frame,
            text="MANUAL (One Round)",
            variable=self.send_mode,
            value="MANUAL"
        ).pack(side="left", padx=10)
        
        tk.Radiobutton(
            mode_frame,
            text="AUTO (Loop)",
            variable=self.send_mode,
            value="AUTO"
        ).pack(side="left", padx=10)
        
        # ═══════════════════════════════════════════════════
        # BIG CAMPAIGN STATS PANEL
        # ═══════════════════════════════════════════════════
        stats_panel = tk.Frame(self.tab_sender, bg="#1A252F", relief="solid", bd=2)
        stats_panel.pack(fill="x", padx=10, pady=(6, 2))

        tk.Label(
            stats_panel, text="📊 LIVE CAMPAIGN STATS",
            font=("Segoe UI", 9, "bold"),
            bg="#1A252F", fg="#BDC3C7"
        ).pack(anchor="w", padx=12, pady=(6, 2))

        stats_row = tk.Frame(stats_panel, bg="#1A252F")
        stats_row.pack(fill="x", padx=10, pady=(0, 10))

        # ── Box 1: Batches Sent ──────────────────────────
        box1 = tk.Frame(stats_row, bg="#2C3E50", relief="solid", bd=1)
        box1.pack(side="left", fill="both", expand=True, padx=(0, 6))

        tk.Label(
            box1, text="📦 BATCHES SENT",
            font=("Segoe UI", 9, "bold"),
            bg="#2C3E50", fg="#BDC3C7"
        ).pack(pady=(8, 0))

        self.batches_sent_label = tk.Label(
            box1, text="0",
            font=("Arial", 42, "bold"),
            bg="#2C3E50", fg="#F1C40F"
        )
        self.batches_sent_label.pack(pady=(0, 8))

        # ── Box 2: Last BCC Batch Size ──────────────────
        box2 = tk.Frame(stats_row, bg="#2C3E50", relief="solid", bd=1)
        box2.pack(side="left", fill="both", expand=True, padx=(0, 6))

        tk.Label(
            box2, text="📬 TOTAL EMAILS SENT",
            font=("Segoe UI", 9, "bold"),
            bg="#2C3E50", fg="#BDC3C7"
        ).pack(pady=(8, 0))

        self.last_bcc_label = tk.Label(
            box2, text="--",
            font=("Arial", 42, "bold"),
            bg="#2C3E50", fg="#2ECC71"
        )
        self.last_bcc_label.pack(pady=(0, 2))

        tk.Label(
            box2, text="emails sent this campaign",
            font=("Segoe UI", 8),
            bg="#2C3E50", fg="#7F8C8D"
        ).pack(pady=(0, 8))

        # ── Box 3: Estimated Campaign Close ─────────────
        box3 = tk.Frame(stats_row, bg="#17202A", relief="solid", bd=2)
        box3.pack(side="left", fill="both", expand=True)

        tk.Label(
            box3, text="⏰ EST. CAMPAIGN CLOSE",
            font=("Segoe UI", 9, "bold"),
            bg="#17202A", fg="#BDC3C7"
        ).pack(pady=(8, 0))

        self.est_close_label = tk.Label(
            box3, text="--:-- --",
            font=("Arial", 36, "bold"),
            bg="#17202A", fg="#E74C3C"
        )
        self.est_close_label.pack(pady=(2, 0))

        self.est_close_remaining_label = tk.Label(
            box3, text="waiting to start...",
            font=("Segoe UI", 9),
            bg="#17202A", fg="#95A5A6"
        )
        self.est_close_remaining_label.pack(pady=(0, 8))

        # ═══════════════════════════════════════════════════

        # Log
        self.sender_log = scrolledtext.ScrolledText(
            self.tab_sender,
            font=("Consolas", 9),
            bg="black",
            fg="lime",
            height=10
        )
        self.sender_log.pack(fill="x", padx=10, pady=5)
        
        # Daily report
        daily_frame = tk.LabelFrame(self.tab_sender, text="Daily BCC Report")
        daily_frame.pack(fill="both", expand=True, padx=10, pady=5)
        
        self.daily_report = scrolledtext.ScrolledText(
            daily_frame,
            font=("Courier New", 9),
            bg="white",
            height=10,
            state="disabled"
        )
        self.daily_report.pack(fill="both", expand=True)
        
        self.log_sender("📬 BCC Mail Sender Ready")
    
    # ── Send Now ──────────────────────────────────────────────
    def send_now(self):
        """Cancel any pending schedule and start sending immediately."""
        self._cancel_schedule()
        self.start_sending()

    # ── Schedule panel toggle ─────────────────────────────────
    def toggle_schedule_panel(self):
        """Show / hide the schedule time-picker panel."""
        if self.schedule_panel.winfo_ismapped():
            self.schedule_panel.pack_forget()
        else:
            self.schedule_panel.pack(pady=(0, 4))

    # ── Confirm schedule ──────────────────────────────────────
    def confirm_schedule(self):
        """Parse the chosen time and queue the campaign to start then."""
        try:
            hour   = int(self.sched_hour.get())
            minute = int(self.sched_min.get())
            ampm   = self.sched_ampm.get().strip().upper()
        except ValueError:
            messagebox.showerror("Invalid Time", "Please enter a valid hour and minute.")
            return

        # Build target datetime (today)
        if ampm == "PM" and hour != 12:
            hour += 12
        elif ampm == "AM" and hour == 12:
            hour = 0

        now = datetime.now()
        target = now.replace(hour=hour, minute=minute, second=0, microsecond=0)

        if target <= now:
            messagebox.showerror(
                "Time Already Passed",
                f"The time {self.sched_hour.get()}:{self.sched_min.get()} {ampm} has already passed today.\n"
                "Please choose a future time."
            )
            return

        delay_ms = int((target - now).total_seconds() * 1000)
        time_str = target.strftime("%I:%M %p")

        # Cancel any previous schedule
        self._cancel_schedule()

        self.schedule_pending = True
        self.schedule_after_id = self.root.after(delay_ms, self._scheduled_start)

        self.schedule_status_label.config(
            text=f"⏰ Scheduled for {time_str}"
        )
        self.log_sender(f"⏰ Campaign scheduled to START at {time_str}")
        self.schedule_panel.pack_forget()   # hide the picker

    def _scheduled_start(self):
        """Called by root.after() at the scheduled time."""
        self.schedule_pending = False
        self.schedule_after_id = None
        self.schedule_status_label.config(text="")
        self.log_sender("⏰ Scheduled time reached — starting campaign now!")
        self.start_sending()

    def _cancel_schedule(self):
        """Cancel a pending scheduled start, if any."""
        if self.schedule_after_id is not None:
            self.root.after_cancel(self.schedule_after_id)
            self.schedule_after_id = None
        if self.schedule_pending:
            self.schedule_pending = False
            self.schedule_status_label.config(text="")
            self.log_sender("❌ Scheduled campaign cancelled.")

    # ─────────────────────────────────────────────────────────
    def update_countdown_timer(self):
        """Update countdown timer display"""
        if not self.countdown_active or self.next_batch_time is None:
            self.countdown_label.config(text="--:--:--", fg="blue")
            self.next_batch_time_label.config(text="--:--:-- --", fg="green")
            return
        
        remaining = self.next_batch_time - time.time()
        
        if remaining <= 0:
            self.countdown_label.config(text="Sending now...", fg="green")
            self.next_batch_time_label.config(text="Sending now...", fg="green")
            self.countdown_active = False
            return
        
        # Calculate countdown time
        hours = int(remaining // 3600)
        minutes = int((remaining % 3600) // 60)
        seconds = int(remaining % 60)
        time_str = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
        
        # Calculate system time for next batch
        next_time = datetime.fromtimestamp(self.next_batch_time)
        system_time_str = next_time.strftime("%I:%M:%S %p")
        
        # Update both labels
        self.countdown_label.config(text=time_str, fg="red")
        self.next_batch_time_label.config(text=system_time_str, fg="orange")
        
        # Schedule next update in 1 second
        if self.countdown_active:
            self.root.after(1000, self.update_countdown_timer)
    
    def log_sender(self, msg):
        """Log message to sender tab"""
        self.sender_log.insert(tk.END, msg + "\n")
        self.sender_log.see(tk.END)
        self.root.update_idletasks()
    
    def browse_file(self, var):
        """Browse for file (legacy, kept for other tabs)"""
        f = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
        if f:
            var.set(f)
    
    def browse_file_and_count(self, var):
        """Browse for file and refresh counts"""
        f = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
        if f:
            var.set(f)
    
    def _refresh_count(self, path_var, count_var, unit, loader_fn):
        """Update the live count label for a file"""
        path = path_var.get()
        if not path or not os.path.exists(path):
            count_var.set(f"0 {unit}")
            return
        try:
            items = loader_fn(path)
            count_var.set(f"{len(items):,} {unit}")
        except Exception:
            count_var.set("err")
    
    def load_outlook_accounts(self):
        """Load Outlook accounts for BCC sender and initialise today's sent counts"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            
            # Clear existing widgets and state
            for widget in self.accounts_inner.winfo_children():
                widget.destroy()
            
            self.account_vars.clear()
            self.account_sent_today.clear()
            self.account_limit_labels.clear()
            
            today = date.today()
            ns = outlook.GetNamespace("MAPI")

            for acc in outlook.Session.Accounts:
                if not acc.SmtpAddress:
                    continue

                email = acc.SmtpAddress

                # Skip permanently excluded accounts
                if email.lower() in EXCLUDED_ACCOUNTS:
                    continue

                # Count BCC emails sent from this account today
                sent_count = 0
                try:
                    sent_folder = ns.Folders[email].Folders["Sent Items"].Items
                    sent_folder.Sort("[SentOn]", True)
                    for m in list(sent_folder)[:500]:
                        try:
                            if m.SentOn.date() == today and m.BCC:
                                sent_count += len([r for r in m.BCC.split(";") if r.strip()])
                        except:
                            pass
                except:
                    pass

                self.account_sent_today[email] = sent_count

                # Row frame: [checkbox]  [sent/limit label]
                row_frame = tk.Frame(self.accounts_inner, bg="white")
                row_frame.pack(anchor="w", fill="x", pady=1)

                v = tk.IntVar(value=1)
                tk.Checkbutton(
                    row_frame,
                    text=email,
                    variable=v,
                    bg="white",
                    anchor="w"
                ).pack(side="left")

                lbl = tk.Label(
                    row_frame,
                    text=f"  Sent: {sent_count}",
                    font=("Consolas", 8, "bold"),
                    fg="#27AE60" if sent_count == 0 else "#E67E22",
                    bg="white"
                )
                lbl.pack(side="left")

                self.account_vars[email] = v
                self.account_limit_labels[email] = lbl

        finally:
            pythoncom.CoUninitialize()

    def _update_account_label(self, email):
        """Refresh the sent/limit label for one account (call from main thread)"""
        lbl = self.account_limit_labels.get(email)
        if not lbl:
            return
        sent  = self.account_sent_today.get(email, 0)
        limit = self.daily_limit.get()
        if limit > 0 and sent >= limit:
            lbl.config(text=f"  Sent: {sent} / {limit}  🚫 LIMIT", fg="#C0392B")
        elif sent > 0:
            lbl.config(text=f"  Sent: {sent}{f' / {limit}' if limit > 0 else ''}", fg="#E67E22")
        else:
            lbl.config(text=f"  Sent: 0{f' / {limit}' if limit > 0 else ''}", fg="#27AE60")
    
    def refresh_daily_report(self):
        """Refresh daily BCC report"""
        def worker():
            pythoncom.CoInitialize()
            try:
                outlook = win32com.client.Dispatch("Outlook.Application")
                ns = outlook.GetNamespace("MAPI")
                today = date.today()
                
                lines = [
                    f"{'Account':40} {'BCC Sent Today':>15}",
                    "-" * 60
                ]
                total = 0
                
                for acc in outlook.Session.Accounts:
                    try:
                        sent = ns.Folders[acc.SmtpAddress].Folders["Sent Items"].Items
                        sent.Sort("[SentOn]", True)
                        cnt = 0
                        
                        for m in list(sent)[:500]:
                            if m.SentOn.date() == today and m.BCC:
                                cnt += len([r for r in m.BCC.split(";") if r.strip()])
                        
                        total += cnt
                        lines.append(f"{acc.SmtpAddress:40} {cnt:>15}")
                    except:
                        lines.append(f"{acc.SmtpAddress:40} {'ERR':>15}")
                
                lines += [
                    "-" * 60,
                    f"{'TOTAL':40} {total:>15}",
                    f"Updated: {datetime.now():%Y-%m-%d %H:%M:%S}"
                ]
                
                # Update UI
                self.daily_report.config(state="normal")
                self.daily_report.delete("1.0", tk.END)
                for line in lines:
                    self.daily_report.insert(tk.END, line + "\n")
                self.daily_report.config(state="disabled")
                
            finally:
                pythoncom.CoUninitialize()
        
        threading.Thread(target=worker, daemon=True).start()
        self.root.after(REFRESH_INTERVAL, self.refresh_daily_report)
    
    def start_sending(self):
        """Start BCC sending"""
        if self.running:
            return
        self.running = True
        self.stop_auto = False
        threading.Thread(
            target=self._send_worker,
            args=(self.send_mode.get() == "AUTO",),
            daemon=True
        ).start()
    
    def stop_sending(self):
        """Stop auto sending and cancel any pending schedule"""
        self._cancel_schedule()
        self.stop_auto = True
        # Reset countdown timer
        self.countdown_active = False
        self.next_batch_time = None
        self.countdown_label.config(text="--:--:--", fg="blue")
        self.next_batch_time_label.config(text="--:--:-- --", fg="green")
        # Reset campaign stats
        self.est_close_label.config(text="--:-- --")
        self.est_close_remaining_label.config(text="Stopped", fg="#E74C3C")
        self.log_sender("⛔ Stopped")
    
    def _send_worker(self, auto_mode):
        """Worker thread for sending emails"""
        pythoncom.CoInitialize()
        try:
            recipients = load_recipients(self.recipients_file.get())
            subjects = load_lines(self.subjects_file.get())
            bodies = load_templates(self.templates_file.get())
            
            if not recipients:
                self.log_sender("❌ No recipients loaded")
                return
            if not subjects or not bodies:
                self.log_sender("❌ Missing subjects or templates file")
                return
            
            self.log_sender(f"📋 Recipients: {len(recipients):,}")
            self.log_sender(f"⏱ Delay between emails: {self.delay_between_emails_min.get()}–{self.delay_between_emails_max.get()}s (random) | Batch-to-batch: {self.delay_min.get()}–{self.delay_max.get()}s | Batch size: {self.bcc_batch_min.get()}–{self.bcc_batch_max.get()} (random)")
            
            # Reset campaign stats display
            self.batches_sent = 0
            self.total_emails_sent = 0
            self.root.after(0, lambda: self.batches_sent_label.config(text="0"))
            self.root.after(0, lambda: self.last_bcc_label.config(text="0"))
            self.root.after(0, lambda: self.est_close_label.config(text="--:-- --"))
            self.root.after(0, lambda: self.est_close_remaining_label.config(text="Calculating..."))
            
            # Get selected account addresses first (with lock protection)
            with self.outlook_lock:
                outlook_temp = win32com.client.Dispatch("Outlook.Application")
                selected_accounts = [
                    a.SmtpAddress for a in outlook_temp.Session.Accounts
                    if self.account_vars.get(a.SmtpAddress, tk.IntVar()).get() == 1
                    and a.SmtpAddress.lower() not in EXCLUDED_ACCOUNTS
                ]
                outlook_temp = None
            
            if not selected_accounts:
                self.log_sender("❌ No account selected")
                return
            
            while recipients and (auto_mode and not self.stop_auto or not auto_mode):
                # CRITICAL: Lock protects ALL Outlook COM operations from concurrent access
                with self.outlook_lock:
                    max_retries = 3
                    retry_count = 0
                    success = False
                    
                    while retry_count < max_retries and not success:
                        try:
                            # Create fresh Outlook instance for each batch
                            outlook = win32com.client.Dispatch("Outlook.Application")
                            time.sleep(0.5)  # Give Outlook time to initialize
                            
                            for acc_address in selected_accounts:
                                if not recipients or self.stop_auto:
                                    break
                                
                                # Get the account object
                                acc = None
                                for a in outlook.Session.Accounts:
                                    if a.SmtpAddress == acc_address:
                                        acc = a
                                        break
                                
                                if not acc:
                                    continue
                                
                                batch_size = random.randint(
                                    self.bcc_batch_min.get(),
                                    max(self.bcc_batch_max.get(), self.bcc_batch_min.get())
                                )
                                
                                # Cap batch to remaining daily allowance
                                daily_lim = self.daily_limit.get()
                                already_sent = self.account_sent_today.get(acc_address, 0)
                                if daily_lim > 0:
                                    remaining_allowance = daily_lim - already_sent
                                    if remaining_allowance <= 0:
                                        self.log_sender(
                                            f"🚫 LIMIT REACHED — {acc_address} | "
                                            f"Sent {already_sent}/{daily_lim} today. Skipping."
                                        )
                                        self.root.after(0, lambda e=acc_address: self._update_account_label(e))
                                        continue
                                    batch_size = min(batch_size, remaining_allowance)
                                
                                batch = recipients[:batch_size]
                                recipients = recipients[batch_size:]
                                
                                # Create mail item with retry
                                mail_created = False
                                for attempt in range(3):
                                    try:
                                        mail = outlook.CreateItem(0)
                                        mail_created = True
                                        break
                                    except Exception as e:
                                        if attempt < 2:
                                            time.sleep(1)
                                            self.log_sender(f"⚠ Retry creating mail item (attempt {attempt + 2}/3)")
                                        else:
                                            raise
                                
                                if not mail_created:
                                    continue
                                
                                # Double-check batch for valid emails only
                                validated_batch = [email for email in batch if is_valid_email(email)]
                                
                                if not validated_batch:
                                    self.log_sender(f"⚠ Skipping batch - no valid emails")
                                    continue
                                
                                if len(validated_batch) < len(batch):
                                    removed = len(batch) - len(validated_batch)
                                    self.log_sender(f"⚠ Removed {removed} invalid email(s) from batch")
                                
                                mail._oleobj_.Invoke(*(64209, 0, 8, 0, acc))
                                mail.Subject = subjects[self.subject_index % len(subjects)]
                                mail.Body = bodies[self.template_index % len(bodies)] + EMAIL_FOOTER.format(sender_name=email_to_name(acc.SmtpAddress), unsub=_pick_unsub(acc.SmtpAddress))
                                mail.BCC = ";".join(validated_batch)
                                
                                # Send with retry
                                for attempt in range(3):
                                    try:
                                        mail.Send()
                                        break
                                    except Exception as e:
                                        if attempt < 2:
                                            time.sleep(1)
                                            self.log_sender(f"⚠ Retry sending (attempt {attempt + 2}/3): {str(e)[:100]}")
                                        else:
                                            raise
                                
                                self.subject_index += 1
                                self.template_index += 1
                                
                                # ── Update daily sent counter ──────────────────────────
                                self.account_sent_today[acc_address] = (
                                    self.account_sent_today.get(acc_address, 0) + len(validated_batch)
                                )
                                self.root.after(0, lambda e=acc_address: self._update_account_label(e))
                                # ───────────────────────────────────────────────────────
                                
                                today_total = self.account_sent_today.get(acc_address, 0)
                                lim_str = f"/{daily_lim}" if daily_lim > 0 else ""
                                self.log_sender(
                                    f"{acc.SmtpAddress} → Sent {len(validated_batch)} (batch={batch_size}) | "
                                    f"Today: {today_total}{lim_str} | Remaining {len(recipients)}"
                                )
                                
                                # ── Update live campaign stats ─────────────────────────
                                self.total_emails_sent += len(validated_batch)
                                _total_sent  = self.total_emails_sent
                                _rem         = len(recipients)
                                _avg_batch   = (self.bcc_batch_min.get() + self.bcc_batch_max.get()) / 2.0
                                _n_accs      = max(1, len(selected_accounts))
                                _avg_bd      = (self.delay_min.get() + self.delay_max.get()) / 2.0
                                _avg_ed      = (self.delay_between_emails_min.get() + self.delay_between_emails_max.get()) / 2.0
                                if _avg_batch > 0 and _rem > 0:
                                    _rounds_rem  = math.ceil(_rem / (_avg_batch * _n_accs))
                                    _secs_rem    = _rounds_rem * (_avg_bd + _avg_ed * _n_accs)
                                    _est_close   = datetime.now() + timedelta(seconds=_secs_rem)
                                    _est_str     = _est_close.strftime("%I:%M %p")
                                    _h = int(_secs_rem // 3600)
                                    _m = int((_secs_rem % 3600) // 60)
                                    _remain_str  = f"~{_h}h {_m}m remaining" if _h > 0 else f"~{_m}m remaining"
                                elif _rem == 0:
                                    _est_str    = "Done!"
                                    _remain_str = "All recipients sent ✅"
                                else:
                                    _est_str    = "--:-- --"
                                    _remain_str = "Calculating..."
                                self.root.after(0, lambda t=_total_sent: self.last_bcc_label.config(text=f"{t:,}"))
                                self.root.after(0, lambda e=_est_str:    self.est_close_label.config(text=e))
                                self.root.after(0, lambda r=_remain_str: self.est_close_remaining_label.config(text=r))
                                # ───────────────────────────────────────────────────────
                                
                                _d_min = self.delay_between_emails_min.get()
                                _d_max = max(self.delay_between_emails_max.get(), _d_min)
                                _email_delay = round(random.uniform(_d_min, _d_max), 2)
                                self.log_sender(f"   ⏱ Waiting {_email_delay}s before next email...")
                                time.sleep(max(0.0, _email_delay))
                            
                            success = True
                            
                        except Exception as e:
                            retry_count += 1
                            self.log_sender(f"❌ Error (attempt {retry_count}/{max_retries}): {str(e)}")
                            
                            if retry_count < max_retries:
                                wait_time = retry_count * 2
                                self.log_sender(f"⏳ Waiting {wait_time}s before retry...")
                                time.sleep(wait_time)
                            else:
                                self.log_sender(f"❌ Failed after {max_retries} attempts. Moving to next batch.")
                        
                        finally:
                            # Clean up Outlook instance
                            try:
                                outlook = None
                            except:
                                pass
                
                save_remaining(self.recipients_file.get(), recipients)
                self.root.after(0, self.refresh_daily_report)
                
                # ── Increment cycle counter once per full round ──
                self.batches_sent += 1
                _cycle = self.batches_sent
                self.root.after(0, lambda c=_cycle: self.batches_sent_label.config(text=str(c)))
                
                if not auto_mode:
                    self.log_sender("✅ MANUAL ROUND COMPLETED")
                    # Reset countdown display
                    self.countdown_active = False
                    self.root.after(0, lambda: self.countdown_label.config(text="--:--:--", fg="blue"))
                    self.root.after(0, lambda: self.next_batch_time_label.config(text="--:--:-- --", fg="green"))
                    break
                
                # Start countdown timer for next batch
                d_min = self.delay_min.get()
                d_max = max(self.delay_max.get(), d_min)
                delay_seconds = random.randint(d_min, d_max)
                self.next_batch_time = time.time() + delay_seconds
                self.countdown_active = True
                
                # Show chosen random delay
                self.root.after(0, lambda ds=delay_seconds: self.chosen_delay_label.config(
                    text=f"{ds}s (random {d_min}–{d_max})", fg="#8E44AD"
                ))
                
                # Calculate next batch time
                next_time = datetime.fromtimestamp(self.next_batch_time)
                next_time_str = next_time.strftime("%I:%M:%S %p")
                
                # Start updating the countdown display
                self.root.after(0, self.update_countdown_timer)
                
                self.log_sender(f"⏳ Waiting {delay_seconds} seconds before next batch...")
                self.log_sender(f"🕐 Next batch will be sent at: {next_time_str}")
                time.sleep(delay_seconds)
                
                # Reset countdown after sleep
                self.countdown_active = False
        finally:
            self.running = False
            # Reset countdown timer when done
            self.countdown_active = False
            self.next_batch_time = None
            self.root.after(0, lambda: self.countdown_label.config(text="--:--:--", fg="blue"))
            self.root.after(0, lambda: self.next_batch_time_label.config(text="--:--:-- --", fg="green"))
            self.root.after(0, lambda: self.chosen_delay_label.config(text="--", fg="#8E44AD"))
            # Update est. close label to "Done" if all sent
            self.root.after(0, lambda: self.est_close_remaining_label.config(text="Campaign finished ✅", fg="#2ECC71"))
            pythoncom.CoUninitialize()
    
    # ================= TAB 5: UNDELIVERABLE LIST EXTRACTOR =================
    def create_extractor_tab(self):
        """Create Undeliverable List Extractor interface"""
        tk.Label(
            self.tab_extractor,
            text="Extract Undeliverable Emails from All Accounts → Deleted Items (PARALLEL)",
            font=("Arial", 14, "bold")
        ).pack(pady=20)
        
        tk.Button(
            self.tab_extractor,
            text="📋 START EXTRACTION (PARALLEL)",
            font=("Arial", 11, "bold"),
            width=30,
            height=2,
            bg="blue",
            fg="white",
            command=self.start_extraction
        ).pack(pady=10)
        
        self.extract_status = tk.Label(
            self.tab_extractor,
            text="Waiting...",
            font=("Arial", 10)
        )
        self.extract_status.pack(pady=15)
        
        self.extractor_log = scrolledtext.ScrolledText(
            self.tab_extractor,
            font=("Consolas", 10),
            bg="black",
            fg="lime",
            height=30
        )
        self.extractor_log.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.log_extractor("📬 Undeliverable Extractor Ready (PARALLEL MODE)")
        self.log_extractor("➡ Scans all Deleted Items folders for undeliverable emails")
        self.log_extractor("➡ Saves results to Desktop as 'undeliverables_all_accounts.txt'")
        self.log_extractor("➡ ⚡ All accounts processed simultaneously!\n")
    
    def log_extractor(self, msg):
        """Log message to extractor tab"""
        self.extractor_log.insert(tk.END, msg + "\n")
        self.extractor_log.see(tk.END)
        self.root.update_idletasks()
    
    def start_extraction(self):
        """Start extraction process"""
        threading.Thread(target=self._extraction_worker, daemon=True).start()
    
    def _extract_from_store(self, store_name):
        """Extract undeliverables from a single store (parallel worker)"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            
            emails = set()
            scanned = 0
            
            for store in outlook.Stores:
                if store.DisplayName == store_name:
                    try:
                        root = store.GetRootFolder()
                        
                        deleted = None
                        for folder in root.Folders:
                            if folder.Name.lower() == "deleted items":
                                deleted = folder
                                break
                        
                        if not deleted:
                            return emails, scanned
                        
                        items = deleted.Items
                        
                        for msg in items:
                            scanned += 1
                            try:
                                subject = (msg.Subject or "").lower()
                                
                                if subject.startswith("undeliverable"):
                                    body = ""
                                    if hasattr(msg, "HTMLBody") and msg.HTMLBody:
                                        body = msg.HTMLBody
                                    elif hasattr(msg, "Body") and msg.Body:
                                        body = msg.Body
                                    
                                    found = EMAIL_REGEX.findall(body)
                                    emails.update(found)
                            except:
                                pass
                    except:
                        pass
                    break
            
            return emails, scanned
        finally:
            pythoncom.CoUninitialize()
    
    def _extraction_worker(self):
        """Worker thread for extraction"""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
            store_names = [store.DisplayName for store in outlook.Stores]
            pythoncom.CoUninitialize()
            
            start = time.time()
            
            self.extract_status.config(text="Scanning all accounts in parallel...")
            self.log_extractor(f"\n🔍 Starting parallel scan of {len(store_names)} accounts...")
            self.log_extractor(f"⚡ Processing all Deleted Items folders simultaneously...\n")
            
            all_emails = set()
            total_scanned = 0
            
            with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
                futures = {executor.submit(self._extract_from_store, store): store for store in store_names}
                
                for future in as_completed(futures):
                    store = futures[future]
                    emails, scanned = future.result()
                    all_emails.update(emails)
                    total_scanned += scanned
                    
                    self.log_extractor(f"✅ {store}: Scanned {scanned} items, found {len(emails)} undeliverables")
                    self.extract_status.config(
                        text=f"Scanned: {total_scanned} | Found: {len(all_emails)}"
                    )
            
            # Save to file with timestamp
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_file = os.path.join(
                os.path.expanduser("~"),
                "Desktop",
                f"undeliverables_all_accounts_{timestamp}.txt"
            )
            
            with open(out_file, "w", encoding="utf-8") as f:
                for email in sorted(all_emails):
                    f.write(email + "\n")
            
            elapsed = time.time() - start
            
            self.log_extractor(f"\n✅ Extraction completed!")
            self.log_extractor(f"📊 Total scanned: {total_scanned}")
            self.log_extractor(f"📧 Undeliverable emails found: {len(all_emails)}")
            self.log_extractor(f"⏱ Time taken: {elapsed:.1f}s")
            self.log_extractor(f"⚡ {len(store_names)} accounts processed in parallel!")
            self.log_extractor(f"💾 Saved to: {out_file}\n")
            
            messagebox.showinfo(
                "Extraction Complete",
                f"Scan finished!\n\n"
                f"Scanned: {total_scanned}\n"
                f"Undeliverables: {len(all_emails)}\n"
                f"Time: {elapsed:.1f}s\n"
                f"Accounts: {len(store_names)} (parallel)\n\n"
                f"Saved to Desktop"
            )
            
            self.extract_status.config(text="Completed")
        
        except Exception as e:
            messagebox.showerror("Error", str(e))
            self.log_extractor(f"\n❌ Error: {str(e)}")
        finally:
            pass
    
    # ================= TAB 6: DELIVERY MONITOR =================
    def create_delivery_monitor_tab(self):
        """Delivery Monitor — per-account stats scanned from Inbox only"""
        BG   = "#1A252F"
        CARD = "#2C3E50"
        HDR  = "#117A65"

        # ── Header ───────────────────────────────────────────────
        hdr = tk.Frame(self.tab_delivery, bg=HDR, height=60)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        tk.Label(
            hdr, text="📊  DELIVERY MONITOR",
            font=("Segoe UI", 16, "bold"), bg=HDR, fg="white"
        ).pack(side="left", padx=20, pady=10)

        self.dm_last_scan_label = tk.Label(
            hdr, text="Last scan: never",
            font=("Segoe UI", 9), bg=HDR, fg="#A2D9CE"
        )
        self.dm_last_scan_label.pack(side="right", padx=20)

        # ── Controls ─────────────────────────────────────────────
        ctrl = tk.Frame(self.tab_delivery, bg=BG)
        ctrl.pack(fill="x", padx=15, pady=10)

        self.dm_scan_btn = tk.Button(
            ctrl, text="🔄  SCAN NOW",
            font=("Segoe UI", 11, "bold"),
            bg="#1ABC9C", fg="white", activebackground="#17A589",
            relief="flat", cursor="hand2", padx=18, pady=6,
            command=self.scan_delivery_stats
        )
        self.dm_scan_btn.pack(side="left", padx=(0, 10))

        self.dm_auto_btn = tk.Button(
            ctrl, text="⏰  AUTO SCAN OFF",
            font=("Segoe UI", 11, "bold"),
            bg="#5D6D7E", fg="white", activebackground="#4D5D6E",
            relief="flat", cursor="hand2", padx=18, pady=6,
            command=self.toggle_delivery_auto_scan
        )
        self.dm_auto_btn.pack(side="left")

        self.dm_status_label = tk.Label(
            ctrl, text="Click SCAN NOW to load stats  |  ℹ Undeliverable & Read counted from Inbox only",
            font=("Segoe UI", 9, "italic"), bg=BG, fg="#ABB2B9"
        )
        self.dm_status_label.pack(side="left", padx=20)

        # ── Summary boxes ─────────────────────────────────────────
        summary_row = tk.Frame(self.tab_delivery, bg=BG)
        summary_row.pack(fill="x", padx=15, pady=(0, 8))

        def make_box(parent, title, color, attr):
            b = tk.Frame(parent, bg=CARD, relief="flat")
            b.pack(side="left", fill="both", expand=True, padx=4)
            tk.Label(b, text=title, font=("Segoe UI", 8, "bold"),
                     bg=CARD, fg="#BDC3C7").pack(pady=(8, 0))
            lbl = tk.Label(b, text="--", font=("Arial", 28, "bold"), bg=CARD, fg=color)
            lbl.pack(pady=(0, 8))
            setattr(self, attr, lbl)

        make_box(summary_row, "📤 TOTAL SENT",    "#2ECC71", "dm_total_sent_lbl")
        make_box(summary_row, "❌ UNDELIVERABLE", "#E74C3C", "dm_total_undel_lbl")
        make_box(summary_row, "👁 READ",          "#3498DB", "dm_total_read_lbl")
        make_box(summary_row, "✅ DELIVERED",     "#F1C40F", "dm_total_del_lbl")
        make_box(summary_row, "📈 DELIVERY %",   "#1ABC9C", "dm_pct_lbl")
        make_box(summary_row, "👁 OPEN RATE %",  "#9B59B6", "dm_open_rate_lbl")

        # ── Treeview ─────────────────────────────────────────────
        tbl_frame = tk.Frame(self.tab_delivery, bg=BG)
        tbl_frame.pack(fill="both", expand=True, padx=15, pady=(0, 10))

        style = ttk.Style()
        style.theme_use("default")
        style.configure("DM.Treeview",
            background="#2C3E50", foreground="white",
            fieldbackground="#2C3E50", rowheight=28,
            font=("Consolas", 10))
        style.configure("DM.Treeview.Heading",
            background="#117A65", foreground="white",
            font=("Segoe UI", 10, "bold"), relief="flat")
        style.map("DM.Treeview", background=[("selected", "#1ABC9C")])

        cols = ("account", "sent", "undeliverable", "read", "delivered", "pct", "open_rate")
        self.dm_tree = ttk.Treeview(tbl_frame, columns=cols,
                                    show="headings", style="DM.Treeview")

        for cid, htext, w, anc in [
            ("account",       "📧 Account / Email ID",   300, "w"),
            ("sent",          "📤 Sent Today",            100, "center"),
            ("undeliverable", "❌ Undeliverable (Inbox)", 130, "center"),
            ("read",          "👁 Read (Inbox)",          100, "center"),
            ("delivered",     "✅ Delivered",             100, "center"),
            ("pct",           "📈 Delivery %",            100, "center"),
            ("open_rate",     "👁 Open Rate %",           110, "center"),
        ]:
            self.dm_tree.heading(cid, text=htext)
            self.dm_tree.column(cid, width=w, anchor=anc, minwidth=60)

        self.dm_tree.tag_configure("good",   background="#1A6645", foreground="white")
        self.dm_tree.tag_configure("warn",   background="#7D6608", foreground="white")
        self.dm_tree.tag_configure("bad",    background="#641E16", foreground="white")
        self.dm_tree.tag_configure("total",  background="#117A65", foreground="white",
                                             font=("Consolas", 10, "bold"))
        self.dm_tree.tag_configure("nodata", background="#2C3E50", foreground="#7F8C8D")

        vsb = ttk.Scrollbar(tbl_frame, orient="vertical",   command=self.dm_tree.yview)
        hsb = ttk.Scrollbar(tbl_frame, orient="horizontal", command=self.dm_tree.xview)
        self.dm_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right",  fill="y")
        hsb.pack(side="bottom", fill="x")
        self.dm_tree.pack(fill="both", expand=True)

        # ── Log ──────────────────────────────────────────────────
        self.dm_log = scrolledtext.ScrolledText(
            self.tab_delivery,
            font=("Consolas", 9), bg="#0D1117", fg="#00FF88",
            height=6, state="disabled"
        )
        self.dm_log.pack(fill="x", padx=15, pady=(0, 10))

        self._dm_log("📊 Delivery Monitor ready.  Click SCAN NOW or enable AUTO SCAN.")
        self._dm_log("ℹ  Undeliverable & Read are scanned from INBOX only.")
        self._dm_log("ℹ  Delivered = Total Sent − Undeliverable  |  Auto-scan: every 5 min")

    # ── Helpers ───────────────────────────────────────────────────
    def _dm_log(self, msg):
        self.dm_log.config(state="normal")
        self.dm_log.insert(tk.END, f"[{datetime.now():%H:%M:%S}]  {msg}\n")
        self.dm_log.see(tk.END)
        self.dm_log.config(state="disabled")

    def toggle_delivery_auto_scan(self):
        if self.delivery_auto_scan:
            self.delivery_auto_scan = False
            if self.delivery_scan_after_id:
                self.root.after_cancel(self.delivery_scan_after_id)
                self.delivery_scan_after_id = None
            self.dm_auto_btn.config(text="⏰  AUTO SCAN OFF", bg="#5D6D7E")
            self._dm_log("⏸ Auto-scan disabled.")
        else:
            self.delivery_auto_scan = True
            self.dm_auto_btn.config(text="⏰  AUTO SCAN ON ✅", bg="#1ABC9C")
            self._dm_log("▶ Auto-scan enabled — scanning every 5 minutes.")
            self.scan_delivery_stats()

    def _schedule_next_auto_scan(self):
        if self.delivery_auto_scan:
            self.delivery_scan_after_id = self.root.after(
                REFRESH_INTERVAL, self._auto_scan_tick)

    def _auto_scan_tick(self):
        if self.delivery_auto_scan:
            self.scan_delivery_stats()

    def scan_delivery_stats(self):
        self.dm_scan_btn.config(state="disabled", text="⏳  Scanning…")
        self.dm_status_label.config(text="Scanning all accounts in parallel…", fg="#F1C40F")
        self._dm_log("🔍 Starting delivery stats scan (Inbox only)…")
        threading.Thread(target=self._delivery_scan_worker, daemon=True).start()

    def _scan_account_delivery(self, email):
        """
        Per-account parallel worker — ALL dates, no date filter.
        Sent    = every MailItem in Sent Items, counting all recipients
                  (BCC + To + CC) across ALL dates Outlook holds.
        Undeliverable = Inbox messages with multilingual NDR subject prefixes.
        Read          = Inbox messages with multilingual read-receipt prefixes.
        Both inbox counters use INBOX ONLY — no Deleted Items, no subfolders.
        """
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")

            sent_count  = 0
            undel_count = 0
            read_count  = 0

            # ── ALL Sent Items — every date, every recipient field ───────
            try:
                sent_folder = outlook.Folders[email].Folders["Sent Items"]
                items = sent_folder.Items
                total = items.Count
                for i in range(1, total + 1):
                    try:
                        m = items.Item(i)
                        if getattr(m, "Class", 0) != 43:   # 43 = olMail
                            continue
                        # Prefer Recipients collection (most accurate)
                        try:
                            sent_count += m.Recipients.Count
                        except:
                            # Fallback: count semicolon-separated addresses in all fields
                            for attr in ("To", "CC", "BCC"):
                                try:
                                    v = getattr(m, attr, "") or ""
                                    sent_count += len([x for x in v.split(";") if x.strip()])
                                except:
                                    pass
                    except:
                        pass
            except:
                pass

            # ── Inbox scan (undeliverable + read — INBOX ONLY) ───────────
            try:
                inbox_folder = outlook.Folders[email].Folders["Inbox"]
                items = inbox_folder.Items
                total = items.Count
                for i in range(1, total + 1):
                    try:
                        m    = items.Item(i)
                        subj = (m.Subject or "")
                        sl   = subj.lower().strip()
                        # Multilingual undeliverable prefixes
                        if any(sl.startswith(p) for p in DM_UNDEL_PREFIXES):
                            undel_count += 1
                        # Multilingual read-receipt prefixes
                        elif any(sl.startswith(p) for p in DM_READ_PREFIXES):
                            read_count += 1
                    except:
                        pass
            except:
                pass

            return {"sent": sent_count, "undeliverable": undel_count, "read": read_count}
        finally:
            pythoncom.CoUninitialize()

    def _delivery_scan_worker(self):
        pythoncom.CoInitialize()
        try:
            outlook_temp = win32com.client.Dispatch("Outlook.Application")
            email_list   = [a.SmtpAddress for a in outlook_temp.Session.Accounts
                            if a.SmtpAddress]
            pythoncom.CoUninitialize()
        except:
            pythoncom.CoUninitialize()
            self.root.after(0, lambda: self.dm_status_label.config(
                text="❌ Could not connect to Outlook", fg="#E74C3C"))
            self.root.after(0, lambda: self.dm_scan_btn.config(
                state="normal", text="🔄  SCAN NOW"))
            return

        results = {}
        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
            futures = {ex.submit(self._scan_account_delivery, em): em for em in email_list}
            for future in as_completed(futures):
                em = futures[future]
                try:
                    results[em] = future.result()
                except Exception:
                    results[em] = {"sent": 0, "undeliverable": 0, "read": 0}
                self.root.after(0, lambda e=em: self.dm_status_label.config(
                    text=f"Scanned: {e}", fg="#ABB2B9"))

        for em, d in results.items():
            d["delivered"]  = max(0, d["sent"] - d["undeliverable"])
            d["pct"]        = round(d["delivered"] / d["sent"] * 100, 1) if d["sent"] > 0 else 0.0
            d["open_rate"]  = round(d["read"] / d["delivered"] * 100, 1) if d["delivered"] > 0 else 0.0

        self.delivery_monitor_data = results
        self.root.after(0, lambda: self._update_delivery_table(results))
        self._schedule_next_auto_scan()

    def _update_delivery_table(self, results):
        for row in self.dm_tree.get_children():
            self.dm_tree.delete(row)

        tot_sent = tot_undel = tot_read = tot_del = 0

        for em, d in sorted(results.items()):
            sent      = d["sent"]
            undel     = d["undeliverable"]
            read      = d["read"]
            deliv     = d["delivered"]
            pct       = d["pct"]
            open_rate = d["open_rate"]

            tot_sent  += sent
            tot_undel += undel
            tot_read  += read
            tot_del   += deliv

            if sent == 0:
                tag = "nodata"
            elif pct >= 85:
                tag = "good"
            elif pct >= 60:
                tag = "warn"
            else:
                tag = "bad"

            self.dm_tree.insert("", tk.END,
                values=(
                    em, sent, undel, read, deliv,
                    f"{pct:.1f}%"       if sent  > 0 else "N/A",
                    f"{open_rate:.1f}%" if deliv > 0 else "N/A",
                ),
                tags=(tag,))

        tot_pct       = round(tot_del  / tot_sent * 100, 1) if tot_sent > 0 else 0.0
        tot_open_rate = round(tot_read / tot_del  * 100, 1) if tot_del  > 0 else 0.0

        self.dm_tree.insert("", tk.END,
            values=(
                "── TOTAL ──",
                tot_sent, tot_undel, tot_read, tot_del,
                f"{tot_pct:.1f}%",
                f"{tot_open_rate:.1f}%",
            ),
            tags=("total",))

        # Summary boxes
        self.dm_total_sent_lbl.config(text=f"{tot_sent:,}")
        self.dm_total_undel_lbl.config(text=f"{tot_undel:,}")
        self.dm_total_read_lbl.config(text=f"{tot_read:,}")
        self.dm_total_del_lbl.config(text=f"{tot_del:,}")
        self.dm_pct_lbl.config(
            text=f"{tot_pct:.1f}%",
            fg="#2ECC71" if tot_pct >= 85 else "#F39C12" if tot_pct >= 60 else "#E74C3C"
        )
        self.dm_open_rate_lbl.config(
            text=f"{tot_open_rate:.1f}%",
            fg="#2ECC71" if tot_open_rate >= 30 else "#F39C12" if tot_open_rate >= 15 else "#E74C3C"
        )

        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.dm_last_scan_label.config(text=f"Last scan: {now_str}")
        self.dm_status_label.config(
            text=f"✅ Scan complete — {len(results)} accounts | {tot_sent:,} sent | "
                 f"{tot_undel:,} undeliverable | {tot_pct:.1f}% delivered | "
                 f"{tot_open_rate:.1f}% open rate",
            fg="#A2D9CE"
        )
        self.dm_scan_btn.config(state="normal", text="🔄  SCAN NOW")
        self._dm_log(
            f"✅ Done — Accounts: {len(results)} | Sent: {tot_sent} | "
            f"Undeliverable: {tot_undel} | Read: {tot_read} | "
            f"Delivered: {tot_del} ({tot_pct:.1f}%) | Open Rate: {tot_open_rate:.1f}%"
        )

    # ================= TAB 7: TO MAIL SENDER (SMART – NO API KEY) =================
    def create_to_sender_tab(self):
        """Smart TO Mail Sender – scrapes website, detects industry, sends personalised email (no API key)"""

        outer = tk.Frame(self.tab_to_sender, bg="#ECF0F1")
        outer.pack(fill="both", expand=True)

        # ── Left column (controls) ─────────────────────────────
        left = tk.Frame(outer, bg="#ECF0F1", width=480)
        left.pack(side="left", fill="y", padx=(8, 4), pady=6)
        left.pack_propagate(False)

        # ── Keys column (50 Groq keys) ─────────────────────────
        keys_col = tk.Frame(outer, bg="#ECF0F1", width=260)
        keys_col.pack(side="left", fill="y", padx=(0, 4), pady=6)
        keys_col.pack_propagate(False)

        # ── Right column (log) ────────────────────────────────
        right = tk.Frame(outer, bg="#ECF0F1")
        right.pack(side="left", fill="both", expand=True, padx=(4, 8), pady=6)

        # ══════════════ HEADER ══════════════
        hdr = tk.Frame(left, bg="#1A5276", height=62)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="🧠  SMART SENDER", font=("Segoe UI", 14, "bold"),
                 bg="#1A5276", fg="white").pack(side="left", padx=12, pady=8)
        tk.Label(hdr, text="Website research → Industry detection → Personalised email",
                 font=("Segoe UI", 8), bg="#1A5276", fg="#AED6F1").pack(side="left")

        # ══════════════ ACCOUNTS ══════════════
        acc_frame = tk.LabelFrame(left, text=" Sending Account(s) ",
                                  bg="#ECF0F1", font=("Arial", 8, "bold"))
        acc_frame.pack(fill="x", pady=(6, 2))
        canvas2 = tk.Canvas(acc_frame, height=90, bg="white", highlightthickness=0)
        scroll2 = tk.Scrollbar(acc_frame, orient="vertical", command=canvas2.yview)
        self.to_accounts_inner = tk.Frame(canvas2, bg="white")
        self.to_accounts_inner.bind(
            "<Configure>",
            lambda e: canvas2.configure(scrollregion=canvas2.bbox("all"))
        )
        canvas2.create_window((0, 0), window=self.to_accounts_inner, anchor="nw")
        canvas2.configure(yscrollcommand=scroll2.set)
        canvas2.pack(side="left", fill="both", expand=True)
        scroll2.pack(side="right", fill="y")

        # ══════════════ RECIPIENTS FILE (only input needed) ══════════════
        rf = tk.LabelFrame(left, text=" Recipients (emails only – one per line) ",
                           bg="#ECF0F1", font=("Arial", 8, "bold"))
        rf.pack(fill="x", pady=4)
        self.to_count_recipients = tk.StringVar(value="0 emails")
        row_r = tk.Frame(rf, bg="#ECF0F1")
        row_r.pack(fill="x", padx=6, pady=4)
        tk.Entry(row_r, textvariable=self.to_recipients_file, width=38).pack(side="left")
        tk.Button(row_r, text="Browse", bg="#2980B9", fg="white", relief="flat",
                  command=lambda: self._to_browse(self.to_recipients_file)
                  ).pack(side="left", padx=4)
        tk.Label(row_r, textvariable=self.to_count_recipients, fg="#27AE60",
                 font=("Arial", 8, "bold"), bg="#ECF0F1").pack(side="left")
        self.to_recipients_file.trace_add("write",
            lambda *a: self._refresh_count(self.to_recipients_file,
                                           self.to_count_recipients, "emails", load_recipients))

        # ══════════════ 50-KEY PANEL (keys_col) ══════════════
        kp_hdr = tk.Frame(keys_col, bg="#1A5276", height=36)
        kp_hdr.pack(fill="x")
        kp_hdr.pack_propagate(False)
        tk.Label(kp_hdr, text="⚡ Groq API Keys (50)",
                 font=("Segoe UI", 8, "bold"), bg="#1A5276", fg="white"
                 ).pack(side="left", padx=8, pady=6)

        kp_btn_row = tk.Frame(keys_col, bg="#ECF0F1")
        kp_btn_row.pack(fill="x", padx=4, pady=3)
        tk.Button(kp_btn_row, text="+ Get Free Keys",
                  bg="#27AE60", fg="white", font=("Segoe UI", 7, "bold"),
                  relief="flat", cursor="hand2",
                  command=lambda: __import__("webbrowser").open("https://console.groq.com/keys")
                  ).pack(side="left")
        self.groq_test_label = tk.Label(kp_btn_row, text="",
                  font=("Segoe UI", 7, "bold"), fg="#27AE60", bg="#ECF0F1")
        self.groq_test_label.pack(side="left", padx=6)
        tk.Button(kp_btn_row, text="Test Key 1",
                  bg="#E67E22", fg="white", font=("Segoe UI", 7, "bold"),
                  relief="flat", command=self._test_groq_connection
                  ).pack(side="right")

        # Scrollable canvas for 50 keys
        kp_canvas = tk.Canvas(keys_col, bg="#ECF0F1", highlightthickness=0)
        kp_scroll = tk.Scrollbar(keys_col, orient="vertical", command=kp_canvas.yview)
        kp_inner  = tk.Frame(kp_canvas, bg="#ECF0F1")
        kp_inner.bind("<Configure>",
            lambda e: kp_canvas.configure(scrollregion=kp_canvas.bbox("all")))
        kp_canvas.create_window((0, 0), window=kp_inner, anchor="nw")
        kp_canvas.configure(yscrollcommand=kp_scroll.set)
        kp_scroll.pack(side="right", fill="y")
        kp_canvas.pack(side="left", fill="both", expand=True)
        kp_canvas.bind("<Enter>",
            lambda e: kp_canvas.bind_all("<MouseWheel>",
                lambda ev: kp_canvas.yview_scroll(int(-1*(ev.delta/120)), "units")))
        kp_canvas.bind("<Leave>",
            lambda e: kp_canvas.unbind_all("<MouseWheel>"))

        for i in range(50):
            row_f = tk.Frame(kp_inner, bg="#ECF0F1")
            row_f.pack(fill="x", pady=1, padx=4)
            tk.Label(row_f, text=f"{i+1}:", bg="#ECF0F1",
                     font=("Consolas", 7), width=3, anchor="e").pack(side="left")
            tk.Entry(row_f, textvariable=self.to_groq_keys[i],
                     show="*", font=("Consolas", 7), width=24
                     ).pack(side="left", padx=2, fill="x", expand=True)

        tk.Label(keys_col,
                 text="  50 keys × ~100 emails = ~5,000 emails/day",
                 font=("Segoe UI", 7, "italic"), fg="#27AE60", bg="#ECF0F1"
                 ).pack(anchor="w", padx=4, pady=2)

        # ══════════════ OPTIONS ══════════════
        opt2 = tk.Frame(left, bg="#ECF0F1")
        opt2.pack(anchor="w", padx=8, pady=3)
        tk.Label(opt2, text="Delay Min (sec):", bg="#ECF0F1", font=("Arial", 8)).grid(row=0, column=0, sticky="w")
        tk.Entry(opt2, textvariable=self.to_delay_min, width=6).grid(row=0, column=1, padx=4)
        tk.Label(opt2, text="Max:", bg="#ECF0F1", font=("Arial", 8)).grid(row=0, column=2, sticky="w")
        tk.Entry(opt2, textvariable=self.to_delay_max, width=6).grid(row=0, column=3, padx=4)
        tk.Label(opt2, text="Daily Limit/Acc:", bg="#ECF0F1", font=("Arial", 8)).grid(row=1, column=0, sticky="w")
        tk.Entry(opt2, textvariable=self.to_daily_limit, width=6).grid(row=1, column=1, padx=4)
        tk.Label(opt2, text="(0=unlimited)", fg="#C0392B",
                 font=("Arial", 7, "italic"), bg="#ECF0F1").grid(row=1, column=2, columnspan=2, sticky="w")

        # ── Pause-after-batch row ─────────────────────────────────────────────
        pause_frame = tk.Frame(left, bg="#FEF9E7", relief="groove", bd=1)
        pause_frame.pack(fill="x", padx=8, pady=4)
        pause_hdr = tk.Frame(pause_frame, bg="#F39C12")
        pause_hdr.pack(fill="x")
        tk.Label(pause_hdr, text="⏸  OCCASIONAL PAUSE (spam-safe cool-down)",
                 font=("Segoe UI", 8, "bold"), bg="#F39C12", fg="white").pack(side="left", padx=6, pady=2)
        tk.Checkbutton(pause_hdr, text="Enable", variable=self.to_pause_enabled,
                       bg="#F39C12", fg="white", selectcolor="#E67E22",
                       font=("Arial", 8, "bold"), activebackground="#F39C12").pack(side="right", padx=6)
        pause_row = tk.Frame(pause_frame, bg="#FEF9E7")
        pause_row.pack(anchor="w", padx=8, pady=4)
        tk.Label(pause_row, text="Pause after every", bg="#FEF9E7", font=("Arial", 8)).grid(row=0, column=0, sticky="w")
        tk.Entry(pause_row, textvariable=self.to_pause_every_min, width=4).grid(row=0, column=1, padx=3)
        tk.Label(pause_row, text="–", bg="#FEF9E7", font=("Arial", 8, "bold")).grid(row=0, column=2)
        tk.Entry(pause_row, textvariable=self.to_pause_every_max, width=4).grid(row=0, column=3, padx=3)
        tk.Label(pause_row, text="emails   for", bg="#FEF9E7", font=("Arial", 8)).grid(row=0, column=4, sticky="w", padx=(2,0))
        tk.Entry(pause_row, textvariable=self.to_pause_min, width=4).grid(row=0, column=5, padx=2)
        tk.Label(pause_row, text="–", bg="#FEF9E7", font=("Arial", 8)).grid(row=0, column=6)
        tk.Entry(pause_row, textvariable=self.to_pause_max, width=4).grid(row=0, column=7, padx=2)
        tk.Label(pause_row, text="minutes", bg="#FEF9E7", font=("Arial", 8)).grid(row=0, column=8, sticky="w")
        tk.Label(pause_row,
                 text="(each batch size is randomly chosen between the two values — harder to detect)",
                 fg="#7F8C8D", font=("Arial", 7, "italic"), bg="#FEF9E7"
                 ).grid(row=1, column=0, columnspan=9, sticky="w", pady=(2, 0))

        # ══════════════ PREVIEW BUTTON ══════════════
        prev_frame = tk.Frame(left, bg="#ECF0F1")
        prev_frame.pack(fill="x", padx=8, pady=3)
        tk.Button(prev_frame, text="🔍  PREVIEW EMAIL (any recipient)",
                  bg="#8E44AD", fg="white", font=("Arial", 9, "bold"), relief="flat",
                  command=self._to_open_preview_window).pack(side="left")
        tk.Label(prev_frame,
                 text="← preview, edit & approve before sending",
                 font=("Arial", 8, "italic"), fg="#7F8C8D", bg="#ECF0F1").pack(side="left", padx=6)

        # ══════════════ CONTROL BUTTONS ══════════════
        btn2 = tk.Frame(left, bg="#ECF0F1")
        btn2.pack(anchor="w", padx=8, pady=5)
        tk.Button(btn2, text="🚀  SEND SMART EMAILS",
                  bg="#1A5276", fg="white", width=20, height=2,
                  font=("Arial", 10, "bold"),
                  command=self.to_send_now).pack(side="left", padx=(0, 8))
        tk.Button(btn2, text="⛔  STOP",
                  bg="#C0392B", fg="white", width=12, height=2,
                  font=("Arial", 10, "bold"),
                  command=self.to_stop_sending).pack(side="left")

        # ══════════════ LIVE STATS ══════════════
        stats2 = tk.Frame(left, bg="#1A252F", relief="solid", bd=2)
        stats2.pack(fill="x", padx=8, pady=4)
        tk.Label(stats2, text="📊 LIVE STATS",
                 font=("Segoe UI", 8, "bold"), bg="#1A252F", fg="#BDC3C7"
                 ).pack(anchor="w", padx=10, pady=(4, 1))
        sr2 = tk.Frame(stats2, bg="#1A252F")
        sr2.pack(fill="x", padx=8, pady=(0, 6))

        def stat_box(parent, title, color):
            b = tk.Frame(parent, bg="#2C3E50", relief="solid", bd=1)
            b.pack(side="left", fill="both", expand=True, padx=2)
            tk.Label(b, text=title, font=("Segoe UI", 7, "bold"),
                     bg="#2C3E50", fg="#BDC3C7").pack(pady=(4, 0))
            lbl = tk.Label(b, text="0", font=("Arial", 20, "bold"),
                           bg="#2C3E50", fg=color)
            lbl.pack(pady=(0, 4))
            return lbl

        self.to_sent_label      = stat_box(sr2, "✉️ SENT",      "#2ECC71")
        self.to_skipped_label   = stat_box(sr2, "⚠️ SKIPPED",   "#E74C3C")
        self.to_remaining_label = stat_box(sr2, "📋 REMAINING",  "#F1C40F")

        self.to_status_label = tk.Label(left,
                                        text="Ready — attach recipients file and press SEND SMART EMAILS",
                                        fg="#1A5276", font=("Arial", 8, "bold"), bg="#ECF0F1",
                                        wraplength=460, justify="left")
        self.to_status_label.pack(anchor="w", padx=8)

        self.to_pause_status_label = tk.Label(left, text="",
                                              fg="#E67E22", font=("Arial", 8, "bold"), bg="#ECF0F1",
                                              wraplength=460, justify="left")
        self.to_pause_status_label.pack(anchor="w", padx=8)

        # ══════════════ RIGHT: ACTIVITY LOG ══════════════
        log_hdr = tk.Frame(right, bg="#34495E", height=40)
        log_hdr.pack(fill="x")
        log_hdr.pack_propagate(False)
        tk.Label(log_hdr, text="📋 SMART SENDER LOG", font=("Segoe UI", 11, "bold"),
                 bg="#34495E", fg="white").pack(pady=8)

        self.to_log = scrolledtext.ScrolledText(
            right, font=("Consolas", 9),
            bg="#0D1117", fg="#58D68D", relief="flat", wrap="word"
        )
        self.to_log.pack(fill="both", expand=True)

        self._to_log("🤖 Smart Sender ready — Groq AI powered (FREE).")
        self._to_log("CODE VERSION: 2026-05-17-OPENER-ROTATION-DUPE-FIX")
        self._to_log("=" * 54)
        self._to_log("   HOW IT WORKS:")
        self._to_log("   1. Get a FREE Groq key → console.groq.com/keys")
        self._to_log("   2. Paste key in the 'Groq Free API Key' field")
        self._to_log("   3. Attach your recipients .txt file")
        self._to_log("   4. Press PREVIEW to test, then SEND SMART EMAILS")
        self._to_log("")
        self._to_log("   ✅ WITH GROQ KEY (recommended):")
        self._to_log("      → AI reads the full website like a human")
        self._to_log("      → Identifies EXACT target audience & job titles")
        self._to_log("      → Writes a unique, precise email per recipient")
        self._to_log("      → Never confuses engineering firms with contractors")
        self._to_log("")
        self._to_log("   ⚠  WITHOUT KEY (fallback):")
        self._to_log("      → Rule-based keyword detection (less accurate)")
        self._to_log("=" * 54)
        self._to_log("")
        self._to_log("   📨 10 ROTATING OPENERS (auto-assigned per recipient):")
        self._to_log("   ─" * 27)
        _opener_preview = [
            " 1. Hi,           → Are you looking for a direct contact database of decision-makers?",
            " 2. Hello,        → Would your team benefit from reaching the exact buyers you need?",
            " 3. Good day,     → Do you need a B2B database filtered by job title and industry?",
            " 4. Greetings,    → Are you open to connecting with decision-makers without manual research?",
            " 5. Hello there,  → Would it help to have a ready list matching your ideal customer profile?",
            " 6. Good morning, → Are you searching for a contact list of C-suite and department heads?",
            " 7. Hey,          → Could your team use a targeted B2B contact list for outreach?",
            " 8. A quick note, → Are you looking to reach decision-makers without the prospecting effort?",
            " 9. Reaching out, → Would a filtered B2B email list improve your outreach response rates?",
            "10. Dear Sir/Ma,  → Is your team sourcing contact data for an upcoming campaign?",
        ]
        for line in _opener_preview:
            self._to_log(f"   {line}")
        self._to_log("   ─" * 27)
        self._to_log("   Each recipient is assigned one opener from their email address hash.")
        self._to_log("=" * 54)

    # ── TO sender helpers ──────────────────────────────────────────────────────
    def _to_log(self, msg):
        self.to_log.insert(tk.END, msg + "\n")
        self.to_log.see(tk.END)
        self.root.update_idletasks()

    def _to_browse(self, var):
        f = filedialog.askopenfilename(filetypes=[("Text files", "*.txt")])
        if f:
            var.set(f)

    def to_send_now(self):
        if self.to_running:
            return
        self.to_running = True
        self.to_stop = False
        threading.Thread(target=self._to_send_worker, daemon=True).start()

    def to_stop_sending(self):
        self.to_stop = True
        self._to_log("⛔ Stop requested…")

    # ── Website scraper ───────────────────────────────────────────────────────
    @staticmethod
    def _scrape_website(domain):
        """
        Structured deep scraper — extracts title, meta, h1/h2/h3, paragraphs
        separately from nav/footer. Never mixes menu text with content.
        Returns a structured dict (not raw text).
        """
        HEADERS = {
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/124.0 Safari/537.36"
            ),
            "Accept-Language": "en-US,en;q=0.9",
            "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        }
        HIGH_VALUE_PATHS = [
            "/","/about","/about-us","/who-we-are","/services","/our-services",
            "/what-we-do","/solutions","/industries","/industry","/sectors",
            "/sector","/markets","/products","/platform","/capabilities",
            "/offerings","/k-12","/healthcare","/government","/medical",
            "/education","/financial-planning","/professional-services","/business-services",
        ]
        SKIP_SLUGS = {
            "blog","news","press","events","careers","jobs","contact","privacy",
            "terms","cookie","legal","sitemap","faq","login","signup","register",
            "cart","checkout","404","search","gallery","downloads","podcast",
            "webinar","testimonial","case-stud","partner","refer",
        }

        def _fetch(url, timeout=12):
            try:
                req = urllib.request.Request(url, headers=HEADERS)
                with urllib.request.urlopen(req, timeout=timeout) as resp:
                    ct = resp.headers.get("Content-Type","")
                    if ct and "html" not in ct:
                        return resp.geturl(), ""
                    return resp.geturl(), resp.read().decode("utf-8", errors="ignore")
            except Exception:
                return url, ""

        class _StructuredParser(HTMLParser):
            """Extracts title/meta/headings/paragraphs — fully ignores nav/footer/aside."""
            def __init__(self):
                super().__init__()
                self.title      = ""
                self.meta_desc  = ""
                self.headings   = []
                self.paragraphs = []
                self.links      = []
                self._cur_tag   = ""
                self._buf       = ""
                self._skip_tags = {"script","style","noscript","svg","iframe",
                                   "nav","header","footer","aside","form",
                                   "button","select","option","menu"}
                self._skip_depth = 0
                self._in_title   = False
                self._in_body    = False
                self._body_tags  = {"h1","h2","h3","p","li","td","th","dt","dd","blockquote","figcaption"}

            def handle_starttag(self, tag, attrs):
                ad = dict(attrs)
                if tag in self._skip_tags:
                    self._skip_depth += 1
                    return
                if self._skip_depth:
                    return
                if tag == "title":
                    self._in_title = True; self._buf = ""
                elif tag == "meta":
                    name = ad.get("name","").lower()
                    prop = ad.get("property","").lower()
                    cont = ad.get("content","")
                    if name == "description" and cont:
                        self.meta_desc = cont.strip()
                    elif prop in ("og:description","og:title") and cont and not self.meta_desc:
                        self.meta_desc = cont.strip()
                elif tag in self._body_tags:
                    self._in_body = True; self._cur_tag = tag; self._buf = ""
                elif tag == "a":
                    href = ad.get("href","")
                    if href and not href.startswith(("#","mailto:","tel:","javascript:")):
                        self.links.append(href)

            def handle_endtag(self, tag):
                if tag in self._skip_tags:
                    self._skip_depth = max(0, self._skip_depth - 1); return
                if self._skip_depth: return
                if tag == "title" and self._in_title:
                    self.title = self._buf.strip(); self._in_title = False; self._buf = ""
                elif tag in self._body_tags and self._in_body:
                    text = self._buf.strip()
                    if text and len(text) > 2:
                        if self._cur_tag in ("h1","h2","h3"):
                            self.headings.append((self._cur_tag, text))
                        elif len(text) > 15:
                            self.paragraphs.append(text)
                    self._in_body = False; self._buf = ""; self._cur_tag = ""

            def handle_data(self, data):
                if self._skip_depth: return
                t = data.strip()
                if t and (self._in_title or self._in_body):
                    self._buf += (" " if self._buf else "") + t

        def _parse(html):
            p = _StructuredParser()
            try: p.feed(html)
            except Exception: pass
            return p

        def _slug_ok(url):
            path = url.lower().split("?")[0].rstrip("/")
            return not any(s in path for s in SKIP_SLUGS)

        def _norm(href, base):
            href = href.strip()
            if href.startswith("http"):   return href
            if href.startswith("//"):     return base.split("://")[0] + ":" + href
            if href.startswith("/"):
                p = base.split("/"); return p[0] + "//" + p[2] + href
            return base.rsplit("/",1)[0] + "/" + href

        # Find live base URL
        base_url = ""; home_html = ""
        for cand in [f"https://{domain}/",f"https://www.{domain}/",
                     f"http://www.{domain}/",f"http://{domain}/"]:
            final, html = _fetch(cand)
            if html:
                base_url = final.rstrip("/"); home_html = html; break
        if not home_html:
            return {}

        home_p = _parse(home_html)

        # ── WORDPRESS DETECTION & FALLBACK ────────────────────────────────────
        # WP sites serve JS-rendered content — regular HTML is often empty.
        # Strategy: try WP REST API → RSS feed → meta tags → page source text nodes
        def _is_wordpress(html):
            hl = html.lower()
            return any(x in hl for x in [
                "wp-content/", "wp-includes/", "wordpress", "wp-json",
                "woocommerce", "/wp-", "generator\" content=\"wordpress"
            ])

        def _is_blocked(html):
            """Detect Cloudflare / WAF / JS-challenge pages with no real content."""
            hl = html.lower()
            if len(html) < 3000:
                return True
            if any(x in hl for x in [
                "cloudflare", "cf-ray", "just a moment",
                "enable javascript", "checking your browser",
                "ddos-guard", "sucuri website firewall",
                "__cf_bm", "ray id:"
            ]):
                return True
            return False

        def _scrape_wordpress(base_url, domain):
            """
            For WordPress sites: pull content from REST API → RSS → sitemap → text nodes.
            Returns a dict with headings and paragraphs filled in.
            """
            import json as _j
            result_wp = {"headings": [], "paragraphs": [], "title": "", "meta_desc": ""}

            # Rotate through different User-Agents to bypass basic blocks
            UA_POOL = [
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/17.0 Safari/605.1.15",
                "Mozilla/5.0 (compatible; Googlebot/2.1; +http://www.google.com/bot.html)",
                "Mozilla/5.0 (compatible; bingbot/2.0; +http://www.bing.com/bingbot.htm)",
            ]

            def _wp_fetch(url, ua_idx=0):
                h = dict(HEADERS)
                h["User-Agent"] = UA_POOL[ua_idx % len(UA_POOL)]
                h["Referer"] = "https://www.google.com/"
                try:
                    req = urllib.request.Request(url, headers=h)
                    with urllib.request.urlopen(req, timeout=12) as r:
                        return r.read().decode("utf-8", errors="ignore")
                except Exception:
                    return ""

            # 1) WP REST API — try with Googlebot UA (often bypasses Cloudflare)
            for ua_idx in range(len(UA_POOL)):
                api_url = f"{base_url}/wp-json/wp/v2/pages?per_page=20&_fields=title,content,excerpt,slug"
                h = dict(HEADERS)
                h["User-Agent"] = UA_POOL[ua_idx]
                try:
                    req = urllib.request.Request(api_url, headers=h)
                    with urllib.request.urlopen(req, timeout=12) as r:
                        items = _j.loads(r.read().decode())
                    if isinstance(items, list) and items:
                        for item in items:
                            slug = item.get("slug","")
                            if any(s in slug for s in SKIP_SLUGS):
                                continue
                            title_rendered = ""
                            if isinstance(item.get("title"), dict):
                                title_rendered = item["title"].get("rendered","")
                            raw_html = ""
                            if isinstance(item.get("content"), dict):
                                raw_html = item["content"].get("rendered","")
                            elif isinstance(item.get("excerpt"), dict):
                                raw_html = item["excerpt"].get("rendered","")
                            clean = re.sub(r'<[^>]+>', ' ', raw_html)
                            clean = re.sub(r'\s+', ' ', clean).strip()
                            if title_rendered:
                                result_wp["headings"].append(("h2", title_rendered.strip()))
                            if clean and len(clean) > 30:
                                result_wp["paragraphs"].append(clean[:600])
                        if result_wp["paragraphs"]:
                            break
                except Exception:
                    pass

            # 2) RSS feed
            if not result_wp["paragraphs"]:
                for ua_idx in range(len(UA_POOL)):
                    for rss_path in ["/feed/", "/rss/", "/feed.xml"]:
                        rss_text = _wp_fetch(f"{base_url}{rss_path}", ua_idx)
                        if not rss_text:
                            continue
                        titles  = re.findall(r'<title><!\[CDATA\[(.+?)\]\]></title>', rss_text)
                        titles += re.findall(r'<title>([^<]{5,120})</title>', rss_text)
                        descs   = re.findall(r'<description><!\[CDATA\[(.+?)\]\]></description>', rss_text, re.DOTALL)
                        descs  += re.findall(r'<description>([^<]{10,600})</description>', rss_text)
                        for t in titles[:3]:
                            t = re.sub(r'<[^>]+>',' ',t).strip()
                            if t and len(t) > 5 and not result_wp["title"]:
                                result_wp["title"] = t
                        for d in descs[:6]:
                            d = re.sub(r'<[^>]+>',' ',d)
                            d = re.sub(r'\s+',' ',d).strip()
                            if d and len(d) > 30:
                                result_wp["paragraphs"].append(d[:500])
                        if result_wp["paragraphs"]:
                            break
                    if result_wp["paragraphs"]:
                        break

            # 3) Sitemap discovery
            if not result_wp["paragraphs"]:
                for sm_path in ["/sitemap.xml", "/sitemap_index.xml", "/page-sitemap.xml"]:
                    sm_text = _wp_fetch(f"{base_url}{sm_path}")
                    if not sm_text:
                        continue
                    urls = re.findall(r'<loc>([^<]+)</loc>', sm_text)
                    for url in urls[:8]:
                        if any(s in url.lower() for s in SKIP_SLUGS):
                            continue
                        page_html = _wp_fetch(url)
                        if page_html and not _is_blocked(page_html):
                            scripts_removed = re.sub(r'<script[^>]*>.*?</script>', ' ', page_html, flags=re.DOTALL)
                            scripts_removed = re.sub(r'<style[^>]*>.*?</style>', ' ', scripts_removed, flags=re.DOTALL)
                            nodes = re.findall(r'>([^<]{50,400})<', scripts_removed)
                            for t in nodes:
                                t = t.strip()
                                if t and not any(skip in t.lower() for skip in [
                                    "function(","var ","jquery","cookie","©","privacy","terms",".css",".js"
                                ]):
                                    result_wp["paragraphs"].append(t)
                                if len(result_wp["paragraphs"]) >= 12:
                                    break
                    if result_wp["paragraphs"]:
                        break

            # 4) Text nodes from home page source (always available even if blocked)
            if not result_wp["paragraphs"]:
                scripts_removed = re.sub(r'<script[^>]*>.*?</script>', ' ', home_html, flags=re.DOTALL)
                scripts_removed = re.sub(r'<style[^>]*>.*?</style>', ' ', scripts_removed, flags=re.DOTALL)
                all_text_nodes = re.findall(r'>([^<]{40,400})<', scripts_removed)
                for t in all_text_nodes:
                    t = t.strip()
                    if t and not any(skip in t.lower() for skip in [
                        "function(","var ","jquery","cookie","script","/*","*/",
                        "http://","https://",".css",".js","©","privacy","terms"
                    ]):
                        result_wp["paragraphs"].append(t)
                    if len(result_wp["paragraphs"]) >= 15:
                        break

            return result_wp

        # Apply WordPress fix if detected OR if page appears blocked/empty
        content_length = len(home_p.headings) + len(home_p.paragraphs)
        if _is_wordpress(home_html) or (content_length < 3 and _is_blocked(home_html)):
            wp_data = _scrape_wordpress(base_url, domain)
            if wp_data["paragraphs"] or wp_data["headings"]:
                home_p.headings   = wp_data["headings"]   + home_p.headings
                home_p.paragraphs = wp_data["paragraphs"] + home_p.paragraphs
                if not home_p.title and wp_data["title"]:
                    home_p.title = wp_data["title"]
        # ── END WORDPRESS / BLOCKED SITE FIX ─────────────────────────────────
        seen  = {base_url, base_url+"/"}
        queue = []
        for href in home_p.links:
            try:    full = _norm(href, base_url)
            except: continue
            if domain not in full: continue
            clean = full.split("?")[0].split("#")[0].rstrip("/")
            if clean in seen or not _slug_ok(clean): continue
            seen.add(clean)
            path = clean.lower()
            pri  = 3 if any(k in path for k in ("industr","sector","market","solution","service","about","what-we")) else 1
            queue.append((pri, clean))

        for path in HIGH_VALUE_PATHS[1:]:
            for pfx in [base_url, f"https://www.{domain}", f"https://{domain}"]:
                url = (pfx + path).rstrip("/")
                if url not in seen:
                    seen.add(url)
                    pri = 3 if any(k in path for k in ("industr","sector","solution","service","about")) else 1
                    queue.append((pri, url)); break

        queue.sort(key=lambda x: -x[0])

        all_parsed = [home_p]
        for _, url in queue[:10]:
            _, html = _fetch(url, timeout=10)
            if html and len(html) > 200:
                p = _parse(html)
                if p.headings or p.paragraphs:
                    all_parsed.append(p)
            if len(all_parsed) >= 9: break

        result = {
            "title":      home_p.title,
            "meta_desc":  home_p.meta_desc or "",
            "headings":   [],
            "paragraphs": [],
            "all_links":  home_p.links,
        }
        for p in all_parsed:
            result["headings"]   += p.headings
            result["paragraphs"] += p.paragraphs
            if not result["meta_desc"] and p.meta_desc:
                result["meta_desc"] = p.meta_desc
        return result


    @staticmethod
    def _analyse_website(website_text_or_struct, domain):
        """
        Accepts structured dict from _scrape_website OR legacy flat string.
        Extracts: company name, what they do, sectors they serve,
        industry, role, all states.
        """
        import re

        if isinstance(website_text_or_struct, dict):
            struct     = website_text_or_struct
            title      = struct.get("title","")
            meta_desc  = struct.get("meta_desc","")
            headings   = struct.get("headings",[])
            paragraphs = struct.get("paragraphs",[])
            h_texts    = [t for _,t in headings]
            all_text   = "\n".join([title, meta_desc] + h_texts + paragraphs)
            all_links  = struct.get("all_links",[])
        else:
            all_text   = website_text_or_struct or ""
            title      = ""; meta_desc = ""; headings = []; paragraphs = []
            h_texts    = []; all_links = []
            paragraphs = [l.strip() for l in all_text.splitlines() if len(l.strip()) > 20]

        tl = all_text.lower()

        # ── 1. COMPANY NAME ───────────────────────────────────────────────────
        company_name = ""
        if title:
            parts = re.split(r'[|\u2013\u2014]', title)
            parts = [p.strip() for p in parts if 3 < len(p.strip()) < 70]
            if parts:
                co_words = {"inc","llc","ltd","group","co","corp","solutions","services",
                            "financial","construction","medical","technologies","systems",
                            "agency","studio","clinic","academy","institute","building",
                            "cloud","labs","consulting","associates","partners","digital"}
                scored = sorted(parts, key=lambda p: (
                    any(w in p.lower() for w in co_words), len(p)
                ), reverse=True)
                company_name = scored[0]
        if not company_name:
            raw = domain.split(".")[0]
            company_name = raw.replace("-"," ").replace("_"," ").title()

        # ── 2. WHAT THEY DO ───────────────────────────────────────────────────
        what_they_do = ""
        if meta_desc and len(meta_desc) > 20:
            what_they_do = meta_desc.strip().rstrip(".")
        if not what_they_do:
            for para in paragraphs[:8]:
                pl = para.lower()
                if any(kw in pl for kw in ["we provide","we offer","we help","we specialize",
                                            "we deliver","our platform","our solution",
                                            "document","cloud","software","service",
                                            "management","automation","technology"]):
                    if 30 < len(para) < 250:
                        what_they_do = para.strip().rstrip("."); break

        # ── 3. SECTORS ────────────────────────────────────────────────────────
        SECTOR_MAP = [
            ("K-12 Education",             ["k-12","k12","k 12","kindergarten","elementary","middle school","high school","school district","public school","private school"]),
            ("Higher Education",           ["higher education","university","universities","college","colleges","campus","academic institution"]),
            ("Healthcare",                 ["healthcare","health care","hospital","hospitals","clinic","clinics","medical","health system","patient","physician","nursing","hipaa"]),
            ("Human Services",             ["human services","social services","child welfare","nonprofit","non-profit","community services","foster care"]),
            ("Public Safety",              ["public safety","law enforcement","police","fire department","emergency services","first responder","sheriff","corrections","911"]),
            ("State & Local Government",   ["government","state government","local government","municipality","municipal","county","city hall","public sector","federal agency","department of"]),
            ("Construction & Homebuilding",["construction","homebuilder","homebuilding","home builder","builder","contractor","building","renovation","real estate developer"]),
            ("Food Service",               ["food service","foodservice","restaurant","restaurants","food and beverage","cafeteria","catering","food industry"]),
            ("Financial Services",         ["financial","banking","bank","insurance","accounting","finance","wealth","investment","mortgage","credit union","fintech"]),
            ("Manufacturing",              ["manufacturing","factory","production","industrial","fabrication","assembly","plant","warehouse"]),
            ("Commercial Office",          ["commercial office","commercial real estate","office building","corporate office","headquarters","facility management","property management"]),
            ("Retail",                     ["retail","retailer","store","shop","e-commerce","ecommerce","merchant"]),
            ("Legal",                      ["law firm","legal","attorney","lawyer","compliance","regulatory"]),
            ("Logistics",                  ["logistics","freight","supply chain","shipping","transportation","distribution"]),
            ("Staffing & HR",              ["staffing","recruiting","recruitment","human resources","hr","talent","workforce"]),
            ("Technology",                 ["technology company","tech company","software company","it company","saas","startup","vendor"]),
            ("Utility & Energy",           ["utility","utilities","energy","power company","electric","gas company","water authority"]),
            ("Insurance",                  ["insurance","insurer","underwriting","claims","policyholder","broker"]),
        ]

        found_sectors = []; seen_sl = set()
        def _add(label):
            if label not in seen_sl:
                seen_sl.add(label); found_sectors.append(label)

        # Pass A: H2/H3 headings
        for level, htext in headings:
            hl = htext.lower().strip()
            if any(bad in hl for bad in ["contact us","get started","learn more","read more",
                                          "click here","sign up","log in","request a",
                                          "home","about us","who we are","what we do"]): continue
            for label, triggers in SECTOR_MAP:
                if any(t in hl for t in triggers):
                    _add(label); break

        # Pass B: URL slugs
        links_text = " ".join(all_links).lower()
        for label, triggers in SECTOR_MAP:
            for t in triggers:
                if "/" + t.replace(" ","-") in links_text or "/" + t.replace(" ","_") in links_text:
                    _add(label); break

        # Pass C: "we serve / industries" context in paragraphs
        ctx_pat = re.compile(
            r'(?:we serve|serving|we work with|our clients|our customers|industries (?:we serve|served|include)|sectors (?:we serve|include)|markets (?:we serve|include))[:\s,]+([^.]{10,300})',
            re.IGNORECASE
        )
        for para in paragraphs:
            m = ctx_pat.search(para)
            if m:
                chunk = m.group(1).lower()
                for label, triggers in SECTOR_MAP:
                    if any(t in chunk for t in triggers): _add(label)

        # Pass D: broad keyword scan (fallback)
        if len(found_sectors) < 2:
            for label, triggers in SECTOR_MAP:
                if label not in seen_sl:
                    if any(t in tl for t in triggers): _add(label)

        # ── 4. INDUSTRY ───────────────────────────────────────────────────────
        INDUSTRIES = [
            ("technology",    ["software","saas","cloud","platform","app","tech","digital","developer","api","cybersecurity","it solutions","data analytics","artificial intelligence","machine learning","automation","devops","hosting","erp","crm","mobile app","web development","programming","database","network","it support","managed services","data center","iot","blockchain"]),
            ("ecommerce",     ["shop","store","cart","checkout","buy now","order","shipping","marketplace","retail","wholesale","e-commerce","ecommerce","online store","dropshipping","fulfillment","inventory","payment gateway","shopify","woocommerce","magento"]),
            ("healthcare",    ["hospital","clinic","patient","medical","health","doctor","pharmacy","pharmaceutical","wellness","diagnostics","therapy","nurse","surgery","physician","dentist","dental","optometry","radiology","healthcare provider","ehr","emr","telehealth","telemedicine","mental health","chiropractic","physiotherapy","rehabilitation","home care","long-term care","senior care","assisted living","medical device","biotech","clinical trial","life sciences","health insurance","medicaid","medicare"]),
            ("finance",       ["bank","investment","finance","insurance","loan","accounting","trading","wealth","fintech","credit","mortgage","tax","financial","broker","brokerage","financial planning","retirement","annuit","ira","401k","403b","pension","mutual fund","stocks","bonds","equity","portfolio","asset management","hedge fund","private equity","venture capital","financial advisor","wealth management","financial group","financial services","cfp","cfa","fiduciary","securities","finra","sipc","roth","college savings","529","estate planning","life insurance","term life","index fund","etf"]),
            ("real_estate",   ["property","real estate","realty","homes for sale","rent","lease","landlord","agent","broker","commercial property","residential","apartment","condo","house","villa","plot","land","development","developer","property management","letting","conveyancing","surveyor","estate agent","mls","listing","open house","mortgage broker","home loan","foreclosure","reit","rental yield","tenancy"]),
            ("manufacturing", ["manufacturing","factory","production","machinery","industrial","fabrication","assembly","machining","cnc","tooling","casting","welding","injection moulding","stamping","forging","extrusion","quality control","iso","lean","six sigma","oem","contract manufacturing","bill of materials","raw materials","components","supplier","packaging","bottling","chemical plant","refinery","metal","steel","aluminium","plastics","rubber","textile","garment"]),
            ("education",     ["school","university","college","course","learning","training","education","student","academy","certification","tutoring","e-learning","lms","curriculum","teacher","instructor","professor","principal","campus","degree","diploma","vocational","edtech","online course","corporate training","l&d","learning and development","upskilling","bootcamp","workshop","seminar","childcare","nursery","kindergarten"]),
            ("hospitality",   ["hotel","restaurant","food","catering","hospitality","travel","tourism","resort","booking","accommodation","cuisine","bar","pub","cafe","coffee","menu","chef","kitchen","banquet","event venue","wedding venue","motel","bed and breakfast","airbnb","guest house","concierge","food service","beverage","brewery","winery","distillery","nightclub","cruise","tour operator"]),
            ("legal",         ["law firm","attorney","lawyer","legal","litigation","compliance","contracts","intellectual property","counsel","notary","solicitor","barrister","advocate","paralegal","legal services","corporate law","criminal law","family law","employment law","immigration","conveyancing","dispute resolution","arbitration","mediation","patent","trademark","copyright","gdpr","regulatory","court","law office","chambers","legal advice"]),
            ("marketing",     ["marketing","advertising","branding","agency","seo","social media","content","campaign","pr agency","media","creative agency","digital marketing","performance marketing","paid ads","google ads","facebook ads","influencer","email marketing","lead generation","growth hacking","conversion","funnel","copywriting","design agency","video production","photography","web design","ux","ui","brand strategy","market research","analytics","hubspot","salesforce","mailchimp","media buying"]),
            ("construction",  ["construction","building","contractor","architect","civil","engineering","infrastructure","renovation","project management","builder","developer","quantity surveyor","structural engineer","mechanical engineer","electrical","plumbing","hvac","roofing","flooring","interior design","fit-out","brickwork","concrete","steel structure","foundation","scaffolding","site manager","planning permission","bim","highways","bridges","tunnels","utilities","water treatment","power plant"]),
            ("logistics",     ["logistics","freight","shipping","courier","transport","delivery","supply chain","fleet","warehouse","distribution","3pl","last mile","customs","import","export","forwarding","air freight","sea freight","road haulage","cold chain","refrigerated","parcel","tracking","dispatch","fulfilment","inventory management","container","port","cargo","express delivery","returns management"]),
            ("recruitment",   ["recruitment","staffing","hiring","hr","human resources","talent","jobs","career","headhunting","placement","recruiter","executive search","rpo","temporary staffing","permanent placement","contract staffing","payroll","onboarding","applicant tracking","ats","workforce","employee","employer","cv","resume","job board","interview","background check","employer branding","people operations","hr consulting","talent acquisition","succession planning"]),
            ("consulting",    ["consulting","advisory","strategy","management consulting","business solutions","transformation","outsourcing","business consulting","it consulting","change management","process improvement","due diligence","feasibility","business analysis","project consulting","turnaround","restructuring","interim management","board advisory","governance","risk management","audit"]),
        ]
        scores = {}
        for key, keywords in INDUSTRIES:
            score = sum(1 for kw in keywords if kw in tl)
            if score: scores[key] = score
        if scores:
            best = max(scores, key=scores.get)
            labels = {
                "technology":"Technology / Software","ecommerce":"E-Commerce / Retail",
                "healthcare":"Healthcare / Medical","finance":"Finance / Financial Services",
                "real_estate":"Real Estate","manufacturing":"Manufacturing / Industrial",
                "education":"Education / Training","hospitality":"Hospitality / Food & Beverage",
                "legal":"Legal Services","marketing":"Marketing / Advertising",
                "construction":"Construction / Engineering","logistics":"Logistics / Supply Chain",
                "recruitment":"Recruitment / HR","consulting":"Consulting / Advisory",
            }
            industry_label = labels.get(best, best.title()); industry_key = best
        else:
            industry_label = "Business Services"; industry_key = "generic"

        # ── 5. ROLE ───────────────────────────────────────────────────────────
        op_sigs  = ["our projects","we build","we construct","we install","we manage","our portfolio","years of experience","founded in","family owned","locally owned","serving the","community","our team of","licensed","insured","certified contractor","general contractor","we are a","we specialize in","we have completed","our work","local","reputation","since 19","since 20","established in","we are proud","we take pride"]
        sel_sigs = ["our software","our platform","our product","subscribe","pricing","free trial","book a demo","request a quote","our solution","contact us today","get started","schedule a demo","sign up","try for free","our tool","our app","saas","per month","per user","enterprise plan","starter plan","our api"]
        is_operator = sum(1 for s in op_sigs if s in tl) >= sum(1 for s in sel_sigs if s in tl)

        # ── 6. STATES ─────────────────────────────────────────────────────────
        US_ABBREVS = {
            "AL":"Alabama","AK":"Alaska","AZ":"Arizona","AR":"Arkansas","CA":"California",
            "CO":"Colorado","CT":"Connecticut","DE":"Delaware","FL":"Florida","GA":"Georgia",
            "HI":"Hawaii","ID":"Idaho","IL":"Illinois","IN":"Indiana","IA":"Iowa",
            "KS":"Kansas","KY":"Kentucky","LA":"Louisiana","ME":"Maine","MD":"Maryland",
            "MA":"Massachusetts","MI":"Michigan","MN":"Minnesota","MS":"Mississippi",
            "MO":"Missouri","MT":"Montana","NE":"Nebraska","NV":"Nevada","NH":"New Hampshire",
            "NJ":"New Jersey","NM":"New Mexico","NY":"New York","NC":"North Carolina",
            "ND":"North Dakota","OH":"Ohio","OK":"Oklahoma","OR":"Oregon","PA":"Pennsylvania",
            "RI":"Rhode Island","SC":"South Carolina","SD":"South Dakota","TN":"Tennessee",
            "TX":"Texas","UT":"Utah","VT":"Vermont","VA":"Virginia","WA":"Washington",
            "WV":"West Virginia","WI":"Wisconsin","WY":"Wyoming","DC":"Washington D.C.",
        }
        US_FULL = {
            "alabama","alaska","arizona","arkansas","california","colorado","connecticut",
            "delaware","florida","georgia","hawaii","idaho","illinois","indiana","iowa",
            "kansas","kentucky","louisiana","maine","maryland","massachusetts","michigan",
            "minnesota","mississippi","missouri","montana","nebraska","nevada",
            "new hampshire","new jersey","new mexico","new york","north carolina",
            "north dakota","ohio","oklahoma","oregon","pennsylvania","rhode island",
            "south carolina","south dakota","tennessee","texas","utah","vermont",
            "virginia","washington","west virginia","wisconsin","wyoming",
        }
        FALSE_POS  = {"OR","IN","ME","OK","HI","ID","CO","IA","OH","SO","IT","IS","AT","AN","BY","TO","OF","ON","DO","AS","MA","PA","LA","MS"}
        AMBIGUOUS  = {"iowa","utah","ohio","maine","oregon","indiana","hawaii","idaho","alaska","kansas","nevada","montana"}

        found_states = set(); city_found = ""; country_found = ""

        for m in re.finditer(r'\b([A-Z][a-zA-Z ]{1,25}),\s*([A-Z]{2})\b', all_text):
            abbr = m.group(2)
            if abbr in US_ABBREVS and abbr not in FALSE_POS:
                found_states.add(US_ABBREVS[abbr])
                if not city_found: city_found = m.group(1).strip()

        for name in US_FULL:
            if name in AMBIGUOUS:
                if re.search(r'\b' + re.escape(name) + r'\b', tl): found_states.add(name.title())
            elif len(name) >= 6 and name in tl: found_states.add(name.title())

        for m in re.finditer(r'\b([A-Z]{2})(?:\s*,\s*[A-Z]{2})+', all_text):
            for abbr in re.findall(r'\b[A-Z]{2}\b', m.group(0)):
                if abbr in US_ABBREVS and abbr not in FALSE_POS: found_states.add(US_ABBREVS[abbr])

        for m in re.finditer(r'(?:serving|available in|licensed in|operating in|residents of)\s+([A-Za-z,\s&and]{5,120})', tl):
            chunk = m.group(1)
            for name in US_FULL:
                if name in chunk: found_states.add(name.title())

        UK_CHECK = ["england","scotland","wales","northern ireland","united kingdom","london","manchester","birmingham","glasgow","edinburgh"]
        OTHER    = ["australia","canada","india","germany","france","spain","italy","netherlands","singapore","dubai","uae","south africa","nigeria"]
        if not found_states:
            for kw in UK_CHECK:
                if kw in tl: country_found = "United Kingdom"; break
            if not country_found:
                for c in OTHER:
                    if c in tl: country_found = c.title(); break

        all_states_list = sorted(found_states)
        primary_state   = ""
        if all_states_list:
            primary_state = all_states_list[0]
            if city_found:
                for m in re.finditer(r'\b' + re.escape(city_found) + r',\s*([A-Z]{2})\b', all_text):
                    if m.group(1) in US_ABBREVS: primary_state = US_ABBREVS[m.group(1)]; break

        return {
            "company_name":   company_name,
            "industry_label": industry_label,
            "industry_key":   industry_key,
            "is_operator":    is_operator,
            "what_they_do":   what_they_do,
            "sectors":        found_sectors,
            "clients":        found_sectors,
            "services":       [what_they_do] if what_they_do else [],
            "all_states":     all_states_list,
            "primary_state":  primary_state,
            "city":           city_found,
            "country":        country_found,
            "raw_text":       all_text,
        }

    @staticmethod
    def _detect_industry(text, domain):
        result = OutlookMasterApp._analyse_website(text, domain)
        return result["industry_label"], result["industry_key"]

    # ── Groq AI email generator — free, human-level reasoning ────────────────
    def _generate_smart_email(self, recipient_email, website_text):
        """
        Converts scrape dict → rich plain text, then calls Groq AI.
        Falls back to rule-based if no key or API error.
        """
        domain         = recipient_email.split("@")[1]
        sender_company = self.to_sender_company.get().strip() or "Our Company"
        # ── Get next available rotating API key ──────────────────────────────
        groq_key = ""
        if hasattr(self, "to_groq_keys"):
            active_keys = [k.get().strip() for k in self.to_groq_keys if k.get().strip()]
            if not active_keys and hasattr(self, "to_groq_api_key"):
                active_keys = [self.to_groq_api_key.get().strip()]
            if active_keys:
                groq_key = active_keys[self._groq_key_index % len(active_keys)]
                self._groq_key_index += 1
        elif hasattr(self, "to_groq_api_key"):
            groq_key = self.to_groq_api_key.get().strip()

        # ── Convert dict (from structured scraper) → flat readable text ──────
        flat_text = self._flatten_scrape(website_text)
        char_count = len(flat_text)
        self._to_log(f"  📄 Usable text extracted: {char_count:,} chars")

        # ── Use Groq AI if key is available — ALWAYS call even if scrape failed
        # Groq uses its pre-trained knowledge when website text is thin
        if groq_key:
            try:
                subject, body = self._groq_generate_email(
                    recipient_email, domain, sender_company, flat_text, groq_key
                )
                if subject and body:
                    return subject, body
            except Exception as e:
                self._to_log(f"  ⚠ Groq AI failed ({e}) — falling back to rule-based engine.")

        # ── Fallback: rule-based analysis ─────────────────────────────────────
        return self._rule_based_email(recipient_email, website_text, domain, sender_company)

    @staticmethod
    def _flatten_scrape(website_text):
        """
        Converts structured dict from _scrape_website into rich plain text
        that can be fed to Groq. Handles both dict and legacy string input.
        """
        if not website_text:
            return ""
        # Already a plain string (legacy path)
        if isinstance(website_text, str):
            return website_text
        # Structured dict from new scraper
        if isinstance(website_text, dict):
            parts = []
            title = website_text.get("title", "")
            meta  = website_text.get("meta_desc", "")
            if title:   parts.append(f"PAGE TITLE: {title}")
            if meta:    parts.append(f"META DESCRIPTION: {meta}")
            headings = website_text.get("headings", [])
            if headings:
                parts.append("HEADINGS:")
                for level, text in headings:
                    parts.append(f"  [{level.upper()}] {text}")
            paras = website_text.get("paragraphs", [])
            if paras:
                parts.append("CONTENT:")
                for p in paras:
                    parts.append(f"  {p}")
            return "\n".join(parts)
        return str(website_text)

    def _groq_generate_email(self, recipient_email, domain, sender_company, website_text, groq_key):
        """
        Dual-intelligence engine:
          1. INSTANT KNOWLEDGE  — Groq already knows millions of companies from training data.
                                  It uses that knowledge immediately, without waiting for scrape.
          2. WEBSITE EVIDENCE   — Scraped content is fed as additional evidence to confirm/enrich.
          3. ANY INDUSTRY       — The prompt covers every possible business type with correct
                                  buyer logic (never confuses the seller with the buyer).
        """
        import urllib.request, urllib.error, json as _json

        # ── SMART CONTENT EXTRACTION ─────────────────────────────────────────
        # Instead of blindly truncating to 3,500 chars, extract the highest-value
        # signals first: title, meta, headings, industry keywords, then paragraphs.
        # This gives Groq the most useful context in the fewest tokens.
        def _smart_extract(raw, max_chars=4500):
            if not raw:
                return ""
            if isinstance(raw, str):
                return raw[:max_chars]
            if not isinstance(raw, dict):
                return str(raw)[:max_chars]

            parts = []
            budget = max_chars

            # 1. Title + meta — highest value, always include
            title = raw.get("title","")
            meta  = raw.get("meta_desc","")
            if title:
                line = f"TITLE: {title}\n"
                parts.append(line); budget -= len(line)
            if meta:
                line = f"META: {meta}\n"
                parts.append(line); budget -= len(line)

            # 2. All headings — super high value (company's own words about what they do)
            headings = raw.get("headings", [])
            if headings and budget > 200:
                parts.append("HEADINGS:\n")
                budget -= 10
                for level, text in headings:
                    line = f"  {text}\n"
                    if budget - len(line) < 500: break
                    parts.append(line); budget -= len(line)

            # 3. Industry/service keyword sentences — scan paragraphs for high-value ones
            paras = raw.get("paragraphs", [])
            INDUSTRY_KEYWORDS = [
                "speciali","industr","sector","client","customer","serve",
                "solution","service","provide","offer","help","expertise",
                "dental","medical","legal","construction","manufactur",
                "school","hospital","retail","restaurant","nonprofit",
                "accounti","financ","insur","real estate","technolog",
                "transport","logistics","wholesale","staffing","recruit",
            ]
            priority_paras = []
            normal_paras   = []
            for p in paras:
                pl = p.lower()
                if any(kw in pl for kw in INDUSTRY_KEYWORDS):
                    priority_paras.append(p)
                else:
                    normal_paras.append(p)

            # Add priority paragraphs first
            parts.append("CONTENT:\n"); budget -= 9
            for p in priority_paras:
                line = f"  {p}\n"
                if budget - len(line) < 300: break
                parts.append(line); budget -= len(line)

            # Then fill remaining budget with normal paragraphs
            for p in normal_paras:
                line = f"  {p}\n"
                if budget - len(line) < 100: break
                parts.append(line); budget -= len(line)

            return "".join(parts)

        text_sample = _smart_extract(website_text, max_chars=4500)

        # Buyer strategy must happen before outreach. The model first builds the
        # audience database recommendation, then writes the email from that report.
        # 10 rotating greeting openers — cycles per recipient email
        import hashlib as _hashlib
        _openers = [
            _pick_greeting(recipient_email + "1") + "\n\n" + _pick_opener(recipient_email + "o1"),
            _pick_greeting(recipient_email + "2") + "\n\n" + _pick_opener(recipient_email + "o2"),
            _pick_greeting(recipient_email + "3") + "\n\n" + _pick_opener(recipient_email + "o3"),
            _pick_greeting(recipient_email + "4") + "\n\n" + _pick_opener(recipient_email + "o4"),
            _pick_greeting(recipient_email + "5") + "\n\n" + _pick_opener(recipient_email + "o5"),
            _pick_greeting(recipient_email + "6") + "\n\n" + _pick_opener(recipient_email + "o6"),
            _pick_greeting(recipient_email + "7") + "\n\n" + _pick_opener(recipient_email + "o7"),
            _pick_greeting(recipient_email + "8") + "\n\n" + _pick_opener(recipient_email + "o8"),
            _pick_greeting(recipient_email + "9") + "\n\n" + _pick_opener(recipient_email + "o9"),
            _pick_greeting(recipient_email + "10") + "\n\n" + _pick_opener(recipient_email + "o10"),
        ]
        _opener_idx = int(_hashlib.md5(recipient_email.encode()).hexdigest(), 16) % len(_openers)
        _chosen_opener = _openers[_opener_idx]

        system_prompt = """You are a sharp B2B sales copywriter for a verified email database company.
Your job: read the recipient company website, identify what they sell, find their exact buyers, then write a punchy cold email offering them that verified contact list.

ANALYSIS RULES:
- Never sell the recipient their own service back to them.
- Find who BUYS from this company (the buyers of their product/service).
- Be hyper-specific: "Orthopedic Surgeons at hospitals with 200+ beds" beats "healthcare professionals".
- Use NAICS buyer logic: 23=Construction, 31-33=Manufacturing, 42=Wholesale, 52=Finance, 54=Professional Services, 61=Education, 62=Healthcare, 92=Government.

SERVICE -> BUYER EXAMPLES:
Law Firm -> CFOs, GCs, HR directors, managing directors at mid-market companies.
Staffing/Recruitment -> HR Directors, Talent Acquisition Managers, CHROs at growing companies.
Medical Equipment -> Hospital Procurement, Surgery Center Admins, Practice Managers.
Cybersecurity -> CISOs, IT Directors, CTOs at finance, healthcare, manufacturing firms.
Construction -> Property Developers, Facility Managers, General Contractors.
Marketing Agency -> CMOs, Brand Directors, Founders at funded startups and mid-market firms.
SaaS -> Operational roles and department heads that use that specific software type.
Forensic Accounting -> Attorneys, CFOs, Financial Directors at law firms and large businesses.

EMAIL WRITING RULES — CRITICAL:
- The body MUST start with the exact opener provided in the user prompt — copy it word for word.
- After the opener, output EXACTLY this structure and nothing else:
  'Would you be interested in reaching key contacts within your target market?\n\nWe provide access to:\n\n• [Title 1]\n• [Title 2]\n• [Title 3]\n• [Title 4]\n\nHappy to share updated counts, sample records, and pricing information.'
- Use 4-6 bullet points max. Each bullet is a job title only — no description or extra text.
- NEVER add other sentences, company descriptions, process details, or closing questions.
- NEVER repeat the company name twice in the same sentence.

OUTPUT FORMAT — use exactly these labels:
Company:
Services:
What they sell:
Target audience:
Departments:
Decision makers:
Industries:
Company size:
Suggested email list:
Buyer NAICS targets:
Reason:
Subject:
Body:"""

        website_block = text_sample if text_sample else "[No website content scraped - use the domain and general business knowledge]"
        user_prompt = (
            f"RECIPIENT EMAIL: {recipient_email}\n"
            f"DOMAIN: {domain}\n"
            f"SENDER COMPANY: {sender_company} (verified B2B email database supplier)\n\n"
            f"WEBSITE EVIDENCE:\n---\n{website_block}\n---\n\n"
            "First produce the buyer-intelligence report. Do not write the email until the report is complete.\n"
            "Use this exact sequence and labels:\n\n"
            "Company: [exact company name]\n"
            "Services: [specific services/products found on the website]\n"
            "What they sell: [one clear sentence describing what this company sells]\n"
            "Target audience: [who pays for those services/products]\n"
            "Departments: [departments that usually own the budget]\n"
            "Decision makers: [3-6 exact job titles]\n"
            "Industries: [industries most likely to buy from them]\n"
            "Company size: [best-fit company sizes, e.g. schools, SMB, mid-market, enterprise]\n"
            "Suggested email list: [the exact B2B audience database they would likely request from us]\n"
            "Buyer NAICS targets: [likely buyer industries using NAICS-style sectors/codes where possible]\n"
            "Reason: [why this list matches what they sell]\n\n"
            "Now write the email.\n"
            f"START the body with this exact opener — copy it word for word:\n\n{_chosen_opener}\n\n"
            "Then output EXACTLY this structure — nothing else:\n"
            "[Industry line: one sentence — e.g. These are verified contacts within the Beauty & Personal Care industry and related sectors.]\n\n"
            "We provide access to:\n\n"
            "• [Short job title only — 1-4 words max, NO qualifiers like 'at X' or 'in X']\n"
            "• [Short job title]\n"
            "• [Short job title]\n"
            "• [Short job title]\n"
            "• [Short job title — optional 5th]\n\n"
            "[Location line: if city/state/country found on website write: We can filter these contacts specifically for [LOCATION] or expand nationwide. Else write: We can filter these contacts by state, region, or nationwide.]\n\n"
            "Happy to share updated counts, sample records, and pricing information.\n\n"
            "STRICT RULES: Bullet = job title only (e.g. 'Salon owners', 'IT Directors', 'Principals'). NEVER add 'at X', 'in X', 'for X' after a title. No descriptions. No company name in bullets.\n\n"
            "Subject: [company name — short subject line]\n"
            "Body: [opener + bullet list + location line + closing line]"
        )
        model_candidates = [
            "meta-llama/llama-4-scout-17b-16e-instruct",  # 80% cheaper, fast, great quality
            "llama-3.3-70b-versatile",                     # fallback: high quality
            "openai/gpt-oss-120b",                         # fallback: allowed in project
        ]
        last_error = ""
        raw = ""
        for model_name in model_candidates:
            payload = _json.dumps({
                "model": model_name,
                "messages": [
                    {"role": "system", "content": system_prompt},
                    {"role": "user",   "content": user_prompt}
                ],
                "temperature": 0.35,
                "max_tokens":  1600
            }).encode("utf-8")

            req = urllib.request.Request(
                "https://api.groq.com/openai/v1/chat/completions",
                data    = payload,
                headers = {
                    "Content-Type":  "application/json",
                    "Accept": "application/json",
                    "User-Agent": (
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/124.0 Safari/537.36"
                    ),
                    "Authorization": f"Bearer {groq_key}"
                },
                method = "POST"
            )
            try:
                self._to_log(f"  Groq AI: trying model {model_name}...")
                with urllib.request.urlopen(req, timeout=35) as resp:
                    result  = _json.loads(resp.read().decode("utf-8"))
                    raw     = result["choices"][0]["message"]["content"].strip()
                self._to_log(f"  Groq AI: success with {model_name}")
                break
            except urllib.error.HTTPError as http_exc:
                try:
                    err_body = http_exc.read().decode("utf-8", errors="ignore")
                except Exception:
                    err_body = ""
                last_error = f"HTTP {http_exc.code}: {err_body or http_exc.reason}"
                self._to_log(f"  Groq AI blocked on {model_name}: {last_error[:220]}")
                if http_exc.code in (401, 403):
                    break
                if http_exc.code == 429:
                    # Rate limited — rotate to next key and retry this model
                    if hasattr(self, "to_groq_keys"):
                        active_keys = [k.get().strip() for k in self.to_groq_keys if k.get().strip()]
                        if len(active_keys) > 1:
                            self._groq_key_index += 1
                            groq_key = active_keys[self._groq_key_index % len(active_keys)]
                            self._to_log(f"  🔄 Rotating to key #{(self._groq_key_index % len(active_keys)) + 1}...")
                            # Update auth header and retry same model
                            req.add_unredirected_header("Authorization", f"Bearer {groq_key}")
                continue
            except Exception as exc:
                last_error = str(exc)
                self._to_log(f"  Groq AI failed on {model_name}: {last_error[:220]}")
                continue

        if not raw:
            raise RuntimeError("Groq AI failed after trying available models. " + last_error)

        # ── Parse structured output ───────────────────────────────────────────
        def _extract(label, text):
            import re
            pat = r'^' + re.escape(label) + r':\s*(.+?)(?=\n[A-Za-z][A-Za-z _-]{1,40}:|$)'
            m = re.search(pat, text, re.MULTILINE | re.DOTALL)
            if m: return m.group(1).strip()
            pat2 = r'^' + re.escape(label) + r':\s*(.+)'
            m2 = re.search(pat2, text, re.MULTILINE | re.DOTALL)
            return m2.group(1).strip() if m2 else ""

        def _extract_body(text):
            import re
            m = re.search(r'^Body:\s*(.+)', text, re.MULTILINE | re.DOTALL)
            if m: return m.group(1).strip()
            m2 = re.search(r'^BODY:\s*(.+)', text, re.MULTILINE | re.DOTALL)
            return m2.group(1).strip() if m2 else ""

        company_name   = _extract("Company",              raw) or _extract("COMPANY", raw) or domain
        services       = _extract("Services",             raw)
        what_they_sell = _extract("What they sell",       raw) or _extract("WHAT_THEY_DO", raw)
        target_aud     = _extract("Target audience",      raw) or _extract("TARGET_BUYERS", raw)
        departments    = _extract("Departments",          raw)
        decision_mkrs  = _extract("Decision makers",      raw) or target_aud
        industries     = _extract("Industries",           raw) or _extract("SECTORS_SERVED", raw)
        company_size   = _extract("Company size",         raw)
        suggested_lst  = _extract("Suggested email list", raw) or target_aud or decision_mkrs
        buyer_naics    = _extract("Buyer NAICS targets",  raw)
        reason         = _extract("Reason",               raw) or _extract("KEY_FACT", raw)
        location       = _extract("Location",             raw) or _extract("LOCATION", raw)
        subject        = _extract("Subject",              raw) or _extract("SUBJECT", raw)
        body_raw       = _extract_body(raw)

        # ── BLANK FIELDS → retry with simpler focused prompt ──────────────────
        key_fields_blank = not any([services, what_they_sell, target_aud, decision_mkrs])
        if key_fields_blank and groq_key:
            self._to_log(f"  ⚠ Fields blank — retrying with simplified prompt...")
            simple_prompt = (
                f"Domain: {domain}\n"
                f"Website text:\n{(website_text or '')[:2000]}\n\n"
                f"Fill every field — no blanks allowed:\n\n"
                f"Company: [name]\n"
                f"What they sell: [one sentence]\n"
                f"Decision makers: [3-5 job titles of their buyers]\n"
                f"Subject: [subject line]\n"
                f"Body: {_chosen_opener}\n\n"
                f"[2-3 lines about their business and the contacts we offer]\n\n"
                f"Would you like us to send you a sample list?"
            )
            for model_name in model_candidates[:2]:
                try:
                    retry_payload = _json.dumps({
                        "model": model_name,
                        "messages": [{"role": "user", "content": simple_prompt}],
                        "temperature": 0.3,
                        "max_tokens": 700
                    }).encode("utf-8")
                    retry_req = urllib.request.Request(
                        "https://api.groq.com/openai/v1/chat/completions",
                        data=retry_payload,
                        headers={"Content-Type": "application/json",
                                 "Authorization": f"Bearer {groq_key}"},
                        method="POST"
                    )
                    with urllib.request.urlopen(retry_req, timeout=30) as resp2:
                        raw2 = _json.loads(resp2.read().decode())["choices"][0]["message"]["content"].strip()
                    if raw2:
                        raw            = raw2
                        company_name   = _extract("Company",         raw) or domain
                        what_they_sell = _extract("What they sell",  raw)
                        decision_mkrs  = _extract("Decision makers", raw)
                        subject        = _extract("Subject",         raw)
                        body_raw       = _extract_body(raw)
                        self._to_log(f"  ✅ Retry successful — fields populated")
                        break
                except Exception as e:
                    self._to_log(f"  ⚠ Retry failed ({model_name}): {str(e)[:80]}")
                    continue

        self._to_log(f"  AI Buyer Intelligence Report:")
        self._to_log(f"     Company             : {company_name}")
        self._to_log(f"     Services            : {(services or '')[:110]}")
        self._to_log(f"     What they sell      : {(what_they_sell or '')[:110]}")
        self._to_log(f"     Target audience     : {(target_aud or '')[:110]}")
        self._to_log(f"     Departments         : {(departments or '')[:110]}")
        self._to_log(f"     Decision makers     : {(decision_mkrs or '')[:110]}")
        self._to_log(f"     Industries          : {(industries or '')[:110]}")
        self._to_log(f"     Company size        : {(company_size or '')[:110]}")
        self._to_log(f"     Suggested email list: {(suggested_lst or '')[:110]}")
        self._to_log(f"     Buyer NAICS targets : {(buyer_naics or '')[:110]}")
        self._to_log(f"     Reason              : {(reason or '')[:110]}")
        # ── Return email — clean up newlines from Groq output ──────────────
        if subject and body_raw:
            cleaned = body_raw.strip()
            cleaned = cleaned.replace("\\n\\n", "\n\n").replace("\\n", "\n")
            import re as _re

            # ── FORCE OPENER ROTATION ─────────────────────────────────────────
            # Strip the AI's greeting/opener, inject _chosen_opener exactly.
            paragraphs = [p.strip() for p in _re.split(r'\n\n+', cleaned) if p.strip()]
            body_paras = []
            skip_mode  = True
            _all_openers_lower = {o.strip().lower() for o in _OPENER_ALTS}
            for para in paragraphs:
                if skip_mode:
                    p_lower = para.strip().lower()
                    if _re.match(r'^(hi|hello|hey)\b', para, _re.IGNORECASE):
                        continue
                    if p_lower in _all_openers_lower:
                        continue
                    if any(p_lower.endswith(op) for op in _all_openers_lower):
                        continue
                    if 'would you be interested' in p_lower or 'would you like' in p_lower:
                        continue
                    skip_mode = False
                body_paras.append(para)
            cleaned = (_chosen_opener + "\n\n" + "\n\n".join(body_paras)) if body_paras else _chosen_opener

            # ── CLEAN DUPLICATE COMPANY NAME ──────────────────────────────────
            if company_name and company_name != domain:
                cn_esc = _re.escape(company_name)
                cleaned = _re.sub(
                    cn_esc + r'\s+(?:provides?|offers?|delivers?|supplies?|gives?|sells?)\s+' + cn_esc + r'\s+',
                    company_name + ' ', cleaned, flags=_re.IGNORECASE
                )
                cleaned = _re.sub(
                    r'(' + cn_esc + r')\s+\w+\s+(' + cn_esc + r')\s+',
                    r'\2 ', cleaned, flags=_re.IGNORECASE
                )

            cleaned = _re.sub(r'\n{3,}', '\n\n', cleaned)
            words     = _re.findall(r"\w+", cleaned)
            cleaned_l = cleaned.lower()
            has_pitch = (
                len(words) >= 20 and
                ("provide access to" in cleaned_l or "we provide" in cleaned_l) and
                ("happy to share" in cleaned_l or "sample" in cleaned_l or "pricing" in cleaned_l)
            )
            if has_pitch:
                if not any(x in (subject or "").lower() for x in ("contact", "list", "lead", "buyer", "reach")):
                    subject = _build_subject(company_name, domain)
                return subject, cleaned
            self._to_log("  AI email body was incomplete - building pitch from buyer report.")

        # Safety fallback — also uses _chosen_opener for consistent rotation
        try:
            location = location or ""
        except UnboundLocalError:
            location = ""
        loc_str  = f"across {location}" if location and location.lower() not in ("","global","worldwide","not specified","unknown","n/a") else "nationwide"
        subject  = _build_subject(company_name, domain)
        sell_str = (what_they_sell or '').strip()
        if company_name:
            # Strip leading "CompanyName <verb> " regardless of special chars (parentheses, etc.)
            sell_str = re.sub(
                r'^' + re.escape(company_name) + r'\s+\w+\s+',
                '', sell_str, flags=re.IGNORECASE
            )
            # Also strip if company name appears anywhere at the very start before a verb
            sell_str = re.sub(
                r'^\s*' + re.escape(re.split(r'\s*[\(\[]', company_name)[0].strip()) + r'[^,\.]*?\s+\w+\s+',
                '', sell_str, flags=re.IGNORECASE
            )
        # Strip any leading list-descriptor prefix the AI may have prepended
        # e.g. "A list of ...", "Verified contacts of ...", "A verified list of ..."
        lst_raw = (suggested_lst or decision_mkrs or 'key decision-makers').strip()
        lst_raw = re.sub(
            r'^(?:(?:a\s+)?(?:verified\s+)?(?:contacts?\s+of|list\s+of)\s+)+',
            '', lst_raw, flags=re.IGNORECASE
        )

        _seed = company_name + lst_raw
        _noticed   = _pick(_NOTICED_ALTS,    _seed + "noticed")
        _vlist     = _pick(_VERIFIED_LIST_ALTS, _seed + "vlist")
        _filter    = _pick(_FILTERABLE_ALTS, _seed + "filter")
        _cta       = _pick(_CTA_ALTS,        _seed + "cta")
        _sell_desc = ('sells ' + sell_str.lstrip()) if sell_str else 'provides specialised solutions'

        # ── Build bullet list from lst_raw ─────────────────────────────────
        _bullet_lines = _build_bullets(lst_raw)

        # ── Industry context line ─────────────────────────────────────────
        _industry_ctx = ""
        if industries and industries.lower() not in ("", "not specified", "unknown", "n/a", "various"):
            _industry_ctx = f"These are verified contacts within the {industries.split(",")[0].strip()} industry and related sectors.\n\n"
        elif target_aud:
            _industry_ctx = f"These contacts are sourced from companies that buy {(what_they_sell or 'your type of service').lower().rstrip('.')}.\n\n"

        # ── Location line ─────────────────────────────────────────────────────
        if location and location.lower() not in ("", "global", "worldwide", "not specified", "unknown", "n/a"):
            _loc_line = f"We can filter these contacts specifically for {location} or expand nationwide."
        else:
            _loc_line = "We can filter these contacts by state, region, or nationwide."

        body = (
            f"{_chosen_opener}\n\n"
            f"{_industry_ctx}"
            f"We provide access to:\n\n"
            f"{_bullet_lines}\n\n"
            f"{_loc_line}\n\n"
            f"Happy to share updated counts, sample records, and pricing information."
        )
        return subject, body

    def _rule_based_email(self, recipient_email, website_text, domain, sender_company):
        """
        Original rule-based fallback — used when Groq key is absent or API fails.
        """
        # ── Opener rotation (same pool as _groq_generate_email) ──────────────
        import hashlib as _hashlib
        _rb_openers = [
            _pick_greeting(recipient_email + "r1") + "\n\n" + _pick_opener(recipient_email + "r1"),
            _pick_greeting(recipient_email + "r2") + "\n\n" + _pick_opener(recipient_email + "r2"),
            _pick_greeting(recipient_email + "r3") + "\n\n" + _pick_opener(recipient_email + "r3"),
            _pick_greeting(recipient_email + "r4") + "\n\n" + _pick_opener(recipient_email + "r4"),
            _pick_greeting(recipient_email + "r5") + "\n\n" + _pick_opener(recipient_email + "r5"),
            _pick_greeting(recipient_email + "r6") + "\n\n" + _pick_opener(recipient_email + "r6"),
            _pick_greeting(recipient_email + "r7") + "\n\n" + _pick_opener(recipient_email + "r7"),
            _pick_greeting(recipient_email + "r8") + "\n\n" + _pick_opener(recipient_email + "r8"),
            _pick_greeting(recipient_email + "r9") + "\n\n" + _pick_opener(recipient_email + "r9"),
            _pick_greeting(recipient_email + "r10") + "\n\n" + _pick_opener(recipient_email + "r10"),
        ]
        _rb_idx = int(_hashlib.md5(recipient_email.encode()).hexdigest(), 16) % len(_rb_openers)
        _rb_opener = _rb_openers[_rb_idx]

        facts          = self._analyse_website(website_text, domain)
        company_name   = facts["company_name"]
        industry_label = facts["industry_label"]
        industry_key   = facts["industry_key"]
        is_operator    = facts["is_operator"]
        sectors        = facts["sectors"]
        all_states     = facts["all_states"]
        primary_state  = facts["primary_state"]
        city           = facts["city"]
        country        = facts["country"]
        what_they_do   = facts.get("what_they_do","") or industry_label

        def _join(items):
            items = [i for i in items if i]
            if not items:       return ""
            if len(items) == 1: return items[0]
            if len(items) == 2: return f"{items[0]} and {items[1]}"
            return ", ".join(items[:-1]) + f", and {items[-1]}"

        raw_for_buyers = (facts.get("raw_text", "") + " " + what_they_do).lower()
        buyer_profile = None
        SERVICE_BUYER_MAP = [
            {
                "keys": ["billiards", "pool tables", "pool table", "game room", "game room furnishings", "darts", "foosball", "shuffleboard", "arcade games", "recreation room", "billiard accessories"],
                "audience": "bar owners, restaurant operators, hotel general managers, entertainment venue owners, recreation center directors, hospitality amenity managers, university operations directors, office/facility managers, interior designers, and commercial property managers",
                "departments": "Operations, hospitality management, facilities, amenities, procurement, recreation, student life, interior design, and ownership",
                "industries": "Bars and restaurants, hotels, entertainment venues, apartment communities, country clubs, recreation centers, universities, corporate offices, interior design firms, and luxury hospitality buyers",
                "company_size": "Independent hospitality venues, regional entertainment operators, hotels, apartment/property groups, campuses, corporate offices, and corporate and hospitality markets",
                "list": "bar owners, restaurant operators, hotel general managers, entertainment venue owners, recreation center directors, hospitality amenity managers, university operations directors, office/facility managers, interior designers, and commercial property managers",
                "naics": "NAICS 713 entertainment/recreation, 722 restaurants and bars, 721 hotels, 531 property managers, 611 universities, 541410 interior design, 44-45 retail",
            },
            {
                "keys": ["printing services", "commercial printing", "print shop", "offset printing", "digital printing", "large format printing", "direct mail printing", "brochure printing", "catalog printing", "business cards", "flyer printing", "signage", "banners", "print materials", "graphic printing", "mailing services", "print marketing"],
                "audience": "marketing directors, brand managers, print procurement managers, creative directors, office managers, operations managers, agency owners, nonprofit development teams, school administrators, and local business decision makers",
                "departments": "Marketing, brand, creative, procurement, communications, administration, operations, fundraising, and business development",
                "industries": "Advertising agencies, retail, real estate, education, healthcare, nonprofits, hospitality, professional services, events, local business accounts, and corporate offices",
                "company_size": "Local business accounts, nonprofits, schools, agencies, SMBs, mid-market companies, and multi-location brands with recurring print needs",
                "list": "marketing directors, brand managers, print procurement managers, creative directors, office managers, agency owners, nonprofit development directors, school administrators, real estate marketing teams, and local business decision makers",
                "naics": "NAICS 323 printing, 541810 advertising agencies, 541430 graphic design, 611 education, 62 healthcare, 531 real estate, 813 nonprofits, 44-45 retail",
            },
            {
                "keys": ["mechanical contractor", "mechanical contractors", "mechanical engineering", "hvac contractor", "hvac systems", "hvac service", "mep contractor", "mep engineering", "design/build", "design build", "value engineering", "plumbing contractor", "sheet metal", "air conditioning", "mechanical solutions"],
                "audience": "government agencies, school districts, healthcare facilities, hospitality groups, commercial real estate owners, retail developers, project owners, general contractors, and facility directors",
                "departments": "Facilities, capital projects, construction, public works, procurement, operations, and real estate development",
                "industries": "Government and public sector, education, healthcare, hospitality, commercial real estate, retail, general contractors, and property developers",
                "company_size": "Public agencies, school districts, hospitals, mid-market commercial owners, enterprise retailers, hotels, and large general contractors",
                "list": "facility directors, capital project managers, public works directors, school district operations leaders, hospital facility managers, hotel operations directors, commercial real estate developers, retail construction managers, general contractors, and procurement managers",
                "naics": "NAICS 23 construction, 238220 plumbing/HVAC contractors, 236 commercial building construction, 61 education, 62 healthcare, 72 hospitality, 53 real estate, 92 public administration",
            },
            {
                "keys": ["security system", "security systems", "cctv", "video surveillance", "access control", "alarm system", "fire alarm", "school security", "campus security", "intrusion detection"],
                "audience": "school administrators, facility directors, security directors, property managers, operations managers, public safety leaders, and procurement teams",
                "departments": "Security, facilities, operations, IT, public safety, administration, and procurement",
                "industries": "K-12 schools, universities, commercial real estate, healthcare facilities, municipalities, retail chains, warehouses, and multi-site businesses",
                "company_size": "Schools, campuses, mid-market organizations, public agencies, multi-location retailers, healthcare groups, and large facilities",
                "list": "school principals, district operations directors, facility managers, security directors, property managers, public safety directors, IT directors, and procurement managers",
                "naics": "NAICS 61 education, 62 healthcare, 53 real estate, 44-45 retail, 48-49 warehousing, 92 public administration, 561621 security systems services",
            },
            {
                "keys": ["engineering firm", "civil engineering", "structural engineering", "architectural engineering", "consulting engineers", "infrastructure engineering", "mep design", "building design", "land development", "site development"],
                "audience": "property developers, municipalities, public works directors, architects, general contractors, facility owners, real estate operators, and capital project managers",
                "departments": "Capital projects, public works, real estate development, construction, facilities, planning, and procurement",
                "industries": "Government agencies, real estate developers, construction firms, education, healthcare, utilities, transportation, and commercial real estate firms",
                "company_size": "Public agencies, mid-market developers, enterprise owners, universities, hospitals, and large contractors",
                "list": "property developers, public works directors, capital project managers, architects, general contractors, facility directors, real estate owners, and procurement managers",
                "naics": "NAICS 541330 engineering services, 541310 architecture, 23 construction, 53 real estate, 92 public administration, 61 education, 62 healthcare",
            },
            {
                "keys": ["managed it", "it support", "it services", "cloud services", "network support", "help desk", "msp", "managed service provider", "backup and disaster recovery", "voip", "microsoft 365"],
                "audience": "CIOs, IT directors, operations directors, office managers, CFOs, compliance managers, and business decision makers at organizations that outsource IT",
                "departments": "IT, operations, finance, compliance, administration, and executive leadership",
                "industries": "Healthcare, finance, legal, manufacturing, education, professional services, nonprofits, and SMBs",
                "company_size": "SMBs, mid-market firms, multi-location companies, clinics, schools, law firms, and regulated businesses",
                "list": "CIOs, IT directors, operations directors, office managers, CFOs, compliance managers, and business decision makers at SMB and mid-market companies",
                "naics": "NAICS 541513 computer facilities management, 541512 systems design, 52 finance, 62 healthcare, 54 professional services, 61 education",
            },
            {
                "keys": ["environmental consulting", "environmental services", "waste management", "recycling", "water treatment", "sustainability", "remediation", "hazardous waste", "compliance testing"],
                "audience": "facility managers, EHS directors, sustainability directors, operations leaders, plant managers, municipal officials, and compliance officers",
                "departments": "EHS, facilities, operations, sustainability, compliance, public works, and procurement",
                "industries": "Manufacturing, utilities, construction, municipalities, healthcare, education, real estate, and industrial facilities",
                "company_size": "Mid-market and enterprise facilities, industrial plants, municipalities, campuses, hospitals, and property management companies",
                "list": "EHS directors, facility managers, sustainability directors, operations directors, plant managers, public works directors, and compliance officers",
                "naics": "NAICS 56 administrative/waste services, 562 waste management, 541620 environmental consulting, 22 utilities, 31-33 manufacturing, 92 public administration",
            },
            {
                "keys": ["software", "saas", "platform", "crm", "erp", "workflow automation", "business intelligence", "analytics", "dashboard", "mobile app", "cloud platform"],
                "audience": "department heads, operations directors, IT directors, finance leaders, sales leaders, marketing leaders, and executives in the exact business function the software improves",
                "departments": "IT, operations, finance, sales, marketing, customer success, analytics, and executive leadership",
                "industries": "The vertical industries named on the website, plus SMB, mid-market, and enterprise teams with that workflow need",
                "company_size": "SMB, mid-market, and enterprise companies depending on pricing, implementation depth, and use case complexity",
                "list": "IT directors, operations directors, department heads, VP-level leaders, and executives at companies matching the software's target verticals",
                "naics": "NAICS buyer targets should follow the software use case, commonly 51 information, 54 professional services, 52 finance, 62 healthcare, 31-33 manufacturing, 44-45 retail, or 56 business services",
            },
            {
                "keys": ["durable medical equipment", "hospital equipment", "surgical appliance", "surgical appliances", "therapeutic device", "electro-medical", "biomedical equipment", "x-ray apparatus", "laboratory equipment", "lab equipment", "medical supplies", "surgical supplies"],
                "audience": "hospital administrators, purchasing executives, biomedical engineering managers, clinical operations directors, surgeons, specialty clinic managers, and medical distributors",
                "departments": "Procurement, biomedical engineering, clinical operations, surgery, supply chain, and administration",
                "industries": "Hospitals, clinics, specialty practices, surgery centers, diagnostic labs, medical distributors, and healthcare purchasing groups",
                "company_size": "Independent clinics, specialty centers, regional hospitals, large health systems, and medical distribution companies",
                "list": "hospital administrators, healthcare purchasing executives, biomedical engineering managers, clinical operations directors, surgeons, specialty clinic managers, and medical distributors",
                "naics": "NAICS 62 Health Care, 622 hospitals, 621 clinics, 423450 medical equipment wholesalers",
            },
            {
                "keys": ["pharmaceutical", "pharma", "medicine manufacturer", "drug manufacturer", "biotech", "clinical trial", "life sciences"],
                "audience": "hospital formulary managers, clinical research directors, healthcare procurement teams, pharma distributors, and medical affairs directors",
                "departments": "Clinical, pharmacy, procurement, research, medical affairs, and supply chain",
                "industries": "Hospitals, clinics, pharmacies, clinical research organizations, life sciences firms, and healthcare distributors",
                "company_size": "Specialty clinics through enterprise health systems and national pharmacy groups",
                "list": "hospital formulary managers, pharmacists, hospital pharmacy directors, clinical research directors, healthcare procurement managers, and pharma distributors",
            },
            {
                "keys": ["healthcare it", "ehr", "emr", "patient management software", "practice management software", "medical software", "hospital software", "telehealth", "telemedicine"],
                "audience": "hospital CIOs, healthcare IT directors, clinic administrators, practice managers, compliance officers, and operations leaders",
                "departments": "IT, clinical operations, compliance, administration, and practice management",
                "industries": "Hospitals, clinics, physician groups, specialty practices, health systems, and healthcare networks",
                "company_size": "Multi-provider clinics, physician groups, hospitals, and enterprise health systems",
                "list": "hospital CIOs, healthcare IT directors, clinic administrators, practice managers, compliance officers, and healthcare operations leaders",
            },
            {
                "keys": ["industrial machinery", "machine tools", "manufacturing equipment", "automation equipment", "factory equipment", "cnc machinery", "fabrication equipment", "packaging equipment"],
                "audience": "plant managers, manufacturing directors, operations directors, procurement managers, industrial engineers, maintenance managers, and OEM purchasing teams",
                "departments": "Operations, manufacturing, engineering, maintenance, procurement, and supply chain",
                "industries": "Manufacturing, industrial production, OEMs, automotive, metal fabrication, packaging, electronics, and machinery companies",
                "company_size": "Mid-market manufacturers, large plants, OEMs, and multi-site industrial companies",
                "list": "plant managers, manufacturing directors, operations directors, procurement managers, industrial engineers, maintenance managers, and OEM purchasing teams",
                "naics": "NAICS 31-33 manufacturing, industrial production, OEMs, machinery, automotive, and fabricated metals",
            },
            {
                "keys": ["construction", "building materials", "contractor", "roofing", "hvac", "plumbing", "flooring", "architectural", "civil engineering", "building products"],
                "audience": "general contractors, builders, architects, construction project managers, property developers, facility managers, and purchasing executives",
                "departments": "Construction, project management, facilities, procurement, architecture, and development",
                "industries": "Construction companies, real estate developers, architecture firms, facility management companies, and commercial real estate firms",
                "company_size": "Local contractors, regional builders, mid-market construction firms, and enterprise developers",
                "list": "general contractors, builders, architects, construction project managers, property developers, facility managers, and purchasing executives",
                "naics": "NAICS 23 construction, 236 builders, 237 heavy/civil, 238 specialty contractors, 53 real estate",
            },
            {
                "keys": ["real estate", "property management", "commercial property", "property developer", "realtor", "brokerage", "landlord"],
                "audience": "real estate developers, property managers, brokers, investors, asset managers, and facilities directors",
                "departments": "Real estate, asset management, property management, facilities, and executive leadership",
                "industries": "Commercial real estate, residential real estate, property management, investment firms, and development companies",
                "company_size": "Independent brokerages, property management firms, developers, and real estate investment groups",
                "list": "real estate developers, property managers, brokers, investors, asset managers, and facilities directors",
            },
            {
                "keys": ["logistics", "freight", "transportation", "warehouse", "warehousing", "3pl", "supply chain", "shipping", "distribution", "fulfillment"],
                "audience": "supply chain executives, logistics directors, warehouse managers, operations directors, procurement heads, importers, exporters, and distribution managers",
                "departments": "Supply chain, logistics, operations, warehouse management, procurement, and distribution",
                "industries": "Manufacturing, retail, wholesale, e-commerce, food and beverage, automotive, and distribution companies",
                "company_size": "SMB shippers, mid-market distributors, enterprise manufacturers, and multi-location retailers",
                "list": "supply chain executives, logistics directors, warehouse managers, operations directors, procurement heads, importers, exporters, and distribution managers",
                "naics": "NAICS 48-49 transportation and warehousing, 42 wholesale trade, 31-33 manufacturing, 44-45 retail",
            },
            {
                "keys": ["accounting", "bookkeeping", "tax", "audit", "payroll", "financial planning", "wealth management", "banking", "finance solution", "payment solution"],
                "audience": "CFOs, controllers, finance directors, accounting managers, payroll managers, business decision makers, and managing directors",
                "departments": "Finance, accounting, payroll, executive leadership, and operations",
                "industries": "SMBs, mid-market companies, professional services, manufacturing, healthcare, retail, and nonprofit organizations",
                "company_size": "Small businesses, mid-market firms, and enterprise finance teams",
                "list": "CFOs, controllers, finance directors, accounting managers, payroll managers, business decision makers, and managing directors",
                "naics": "NAICS 52 finance and insurance, plus finance leaders across SMB, mid-market, healthcare, manufacturing, retail, and services",
            },
            {
                "keys": ["education", "training", "elearning", "e-learning", "lms", "curriculum", "school software", "student", "teacher", "learning platform"],
                "audience": "superintendents, curriculum directors, L&D directors, school administrators, district procurement managers, and corporate training managers",
                "departments": "Administration, curriculum, learning and development, IT, procurement, and operations",
                "industries": "K-12 schools, school districts, universities, colleges, corporate training teams, and education companies",
                "company_size": "Single schools, districts, universities, and mid-market to enterprise employers with training teams",
                "list": "principals, superintendents, curriculum directors, training managers, L&D leaders, school administrators, and education procurement managers",
                "naics": "NAICS 61 educational services, 611110 schools, 611310 colleges, corporate training departments",
            },
            {
                "keys": ["retail", "wholesale", "distributor", "ecommerce", "e-commerce", "commercial goods", "food and beverage", "restaurant", "hotel", "hospitality"],
                "audience": "wholesale buyers, purchasing managers, category managers, operations directors, restaurant owners, hotel general managers, and distribution partners",
                "departments": "Purchasing, merchandising, operations, category management, procurement, and executive leadership",
                "industries": "Retail, wholesale, e-commerce, food and beverage, restaurants, hospitality, and distribution companies",
                "company_size": "Independent operators, regional chains, mid-market retailers, distributors, and national groups",
                "list": "wholesale buyers, purchasing managers, category managers, operations directors, restaurant owners, hotel general managers, and distribution partners",
            },
            {
                "keys": ["legal", "law firm", "compliance", "attorney", "contract management", "regulatory"],
                "audience": "general counsel, legal operations managers, compliance directors, HR directors, CFOs, business decision makers, and managing partners",
                "departments": "Legal, compliance, HR, finance, operations, and executive leadership",
                "industries": "Corporate legal teams, regulated industries, professional services, finance, healthcare, and mid-market businesses",
                "company_size": "SMBs, mid-market firms, enterprise legal teams, and regulated organizations",
                "list": "general counsel, legal operations managers, compliance directors, HR directors, CFOs, business decision makers, and managing partners",
            },
            {
                "keys": ["orthopedic implant", "orthopaedic implant", "orthopedic implants", "orthopaedic implants", "orthopedic instruments", "orthopaedic instruments", "trauma implant", "spine implant", "joint implant", "surgical implants", "bone plate", "locking plate", "intramedullary nail", "external fixator", "spine surgery solution", "trauma and joint"],
                "audience": "orthopedic surgeons, hospital procurement directors, surgery center administrators, orthopedic department heads, biomedical purchasing managers, and medical device distributors",
                "departments": "Orthopedics, surgery, procurement, biomedical engineering, supply chain, and hospital administration",
                "industries": "Hospitals, orthopedic clinics, ambulatory surgery centers, trauma centers, medical device distributors, and healthcare purchasing groups",
                "company_size": "Specialty clinics, surgery centers, regional hospitals, large hospital systems, and medical distributors",
                "list": "orthopedic surgeons, orthopedic department heads, hospital procurement directors, surgery center administrators, biomedical purchasing managers, and medical device distributors",
                "naics": "NAICS 621111/621493 physician and surgical centers, 622110 hospitals, 423450 medical equipment wholesalers",
            },
            {
                "keys": ["dental equipment", "dental supplies", "dental product", "dental products", "dental instruments", "dental chairs", "dental cabinet", "dental cabinets", "dental delivery", "dental operatory", "dental practice equipment"],
                "audience": "DSO operations directors, dental clinic administrators, procurement managers, group practice directors, and dental supply chain managers",
                "departments": "Practice ownership, operations, office administration, procurement, and clinical purchasing",
                "industries": "Dental practices, dental clinics, orthodontic practices, oral surgery centers, and dental service organizations",
                "company_size": "Independent practices, multi-location dental groups, DSOs, and specialty dental clinics",
                "list": "DSO operations directors, dental clinic administrators, group practice directors, procurement managers, and dental supply chain managers",
                "naics": "NAICS 621210 dental offices, dental clinics, DSOs, and dental service organizations",
            },
            {
                "keys": ["school furniture", "classroom furniture", "education furniture", "library furniture", "student desks", "school desks"],
                "audience": "principals, superintendents, facility managers, operations directors, and procurement managers at K-12 schools and school districts",
                "departments": "Facilities, operations, administration, and procurement",
                "industries": "K-12 education, private schools, public school districts, charter schools",
                "company_size": "Single schools, multi-campus schools, and district-level education organizations",
                "list": "K-12 school principals, district superintendents, facility directors, and education procurement managers",
                "naics": "NAICS 611110 elementary and secondary schools, school districts, private schools, and charter schools",
            },
            {
                "keys": ["sports flooring", "athletic flooring", "gym flooring", "court flooring", "sports surface"],
                "audience": "athletic directors, facility managers, campus operations leaders, and procurement teams at schools, universities, and sports facilities",
                "departments": "Athletics, facilities, campus operations, and procurement",
                "industries": "Schools, universities, recreation centers, sports clubs, and municipal facilities",
                "company_size": "Mid-size schools through large universities and multi-site recreation operators",
                "list": "athletic directors, facility managers, campus operations directors, and education procurement contacts",
            },
            {
                "keys": ["cybersecurity", "cyber security", "managed security", "endpoint security", "security compliance", "penetration testing"],
                "audience": "CIOs, CISOs, IT directors, compliance heads, and MSP leaders at security-conscious organizations",
                "departments": "IT, information security, compliance, and risk",
                "industries": "Healthcare, finance, legal, SaaS, government contractors, and MSPs",
                "company_size": "SMB, mid-market, and enterprise organizations with regulated data or distributed IT",
                "list": "CIOs, CISOs, IT directors, compliance directors, healthcare IT leaders, finance IT leaders, and MSP owners",
                "naics": "NAICS 52 finance, 62 healthcare, 54 professional services, 51 information, and regulated mid-market companies",
            },
            {
                "keys": ["medical equipment", "medical device", "hospital equipment", "clinical equipment", "diagnostic equipment"],
                "audience": "hospital procurement teams, clinic administrators, practice managers, biomedical engineering heads, and healthcare purchasing leaders",
                "departments": "Procurement, clinical operations, biomedical engineering, and practice administration",
                "industries": "Hospitals, clinics, specialty practices, surgery centers, and healthcare groups",
                "company_size": "Independent clinics through large hospital networks",
                "list": "hospital procurement directors, clinic administrators, practice managers, biomedical engineering managers, and healthcare purchasing teams",
            },
            {
                "keys": ["recruitment", "staffing", "talent acquisition", "executive search", "headhunting"],
                "audience": "HR directors, talent acquisition heads, hiring managers, CHROs, and operations leaders at companies that are actively hiring",
                "departments": "Human resources, talent acquisition, operations, and executive leadership",
                "industries": "Growing companies across technology, healthcare, manufacturing, finance, logistics, and professional services",
                "company_size": "SMB, mid-market, and enterprise companies with recurring hiring needs",
                "list": "HR directors, heads of talent acquisition, hiring managers, CHROs, and operations directors at growing companies",
            },
            {
                "keys": ["marketing agency", "digital marketing", "seo", "advertising agency", "branding agency", "lead generation"],
                "audience": "CMOs, marketing directors, brand managers, founders, and growth leaders at companies with active marketing budgets",
                "departments": "Marketing, growth, brand, and executive leadership",
                "industries": "E-commerce, SaaS, professional services, healthcare, finance, hospitality, and retail",
                "company_size": "Funded startups, SMBs, mid-market firms, and enterprise teams with marketing spend",
                "list": "CMOs, marketing directors, brand managers, growth heads, and founders at companies with marketing budgets",
            },
        ]
        best_score = 0
        clinical_terms = ["orthopedic", "orthopaedic", "spine", "trauma", "joint", "surgical", "implant", "hospital", "clinic", "medical"]
        for profile in SERVICE_BUYER_MAP:
            matched_keys = [key for key in profile["keys"] if key in raw_for_buyers]
            if not matched_keys:
                continue
            # Prefer precise multi-word service matches over broad words like manufacturing.
            score = sum(len(key.split()) * 10 + len(key) for key in matched_keys)
            profile_text = " ".join(profile["keys"] + [profile["audience"], profile["industries"]]).lower()
            if any(term in raw_for_buyers for term in clinical_terms) and any(term in profile_text for term in clinical_terms):
                score += 500
            if any(term in raw_for_buyers for term in ["orthopedic", "orthopaedic", "spine", "trauma", "joint", "implant"]):
                if any(term in profile_text for term in ["orthopedic", "orthopaedic", "surgeon", "surgery", "implant"]):
                    score += 1000
                if any(term in profile_text for term in ["plant manager", "industrial engineer", "factory", "oem purchasing"]):
                    score -= 500
            if any(term in raw_for_buyers for term in ["printing", "print shop", "offset printing", "digital printing", "brochure", "business cards", "banners"]):
                if any(term in profile_text for term in ["printing", "print procurement", "marketing directors", "brand managers"]):
                    score += 1000
                if any(term in profile_text for term in ["logistics director", "warehouse", "importers", "exporters", "distribution managers"]):
                    score -= 700
            if any(term in raw_for_buyers for term in ["billiards", "pool table", "game room", "foosball", "shuffleboard", "darts", "arcade games"]):
                if any(term in profile_text for term in ["billiards", "game room", "bar owners", "hotel general managers", "entertainment venue"]):
                    score += 1000
                if any(term in profile_text for term in ["logistics director", "warehouse", "importers", "exporters", "distribution managers"]):
                    score -= 700
            if score > best_score:
                best_score = score
                buyer_profile = profile

        if buyer_profile:
            who_to_reach = buyer_profile["list"]
            self._to_log("  Rule-based Buyer Intelligence Report:")
            self._to_log(f"     Company             : {company_name}")
            self._to_log(f"     Services            : {what_they_do[:110]}")
            self._to_log(f"     What they sell      : {what_they_do[:110]}")
            self._to_log(f"     Target audience     : {buyer_profile['audience'][:110]}")
            self._to_log(f"     Departments         : {buyer_profile['departments'][:110]}")
            self._to_log(f"     Decision makers     : {buyer_profile['list'][:110]}")
            self._to_log(f"     Industries          : {buyer_profile['industries'][:110]}")
            self._to_log(f"     Company size        : {buyer_profile['company_size'][:110]}")
            self._to_log(f"     Suggested email list: {buyer_profile['list'][:110]}")
            self._to_log(f"     Buyer NAICS targets : {buyer_profile.get('naics', 'Not mapped')[:110]}")
            self._to_log("     Reason              : This audience matches the people most likely to buy what the company sells.")
        elif sectors:
            sectors_str  = _join(sectors)
            who_to_reach = f"department heads, procurement leaders, operations managers, and specialist buyers at companies in {sectors_str} that would purchase {what_they_do}"
        else:
            OPERATOR_CONTACTS = {
                "construction":  "property developers, facility managers, housing associations, local councils, and commercial property management firms",
                "technology":    "IT directors, CIOs, and technology procurement heads at companies that buy software and IT services",
                "healthcare":    "hospital group procurement directors, private clinic owners, and care home operators",
                "finance":       "CFOs, finance directors, HR directors, and operations managers",
                "real_estate":   "property investors, real estate developers, housing firms, and commercial property companies",
                "manufacturing": "procurement managers and supply chain directors at companies that source manufactured goods",
                "education":     "school district administrators, university procurement officers, and corporate L&D managers",
                "hospitality":   "hotel procurement managers, restaurant group buyers, and event venue operators",
                "legal":         "HR directors, company secretaries, and managing directors at SMEs and corporates needing legal services",
                "marketing":     "marketing directors, CMOs, and brand managers at companies with active marketing budgets",
                "logistics":     "supply chain managers, operations directors, and procurement heads at companies that ship goods",
                "recruitment":   "HR directors, talent acquisition managers, and CHROs at growing companies actively hiring",
                "ecommerce":     "wholesale buyers, retail chain procurement managers, and B2B purchasing heads",
                "consulting":    "CEOs, COOs, and managing directors at companies going through growth or operational challenges",
                "generic":       "decision-makers and procurement managers at companies most likely to need your services",
            }
            SELLER_CONTACTS = {
                "technology":    "IT directors, CIOs, CTOs, and digital transformation heads at mid-to-enterprise companies",
                "ecommerce":     "e-commerce managers, digital buyers, and online retail procurement heads",
                "healthcare":    "hospital procurement heads, clinic purchasing managers, and healthcare supply chain directors",
                "finance":       "CFOs, finance directors, heads of accounting, and treasury managers across all industries",
                "real_estate":   "property developers, commercial investors, and real estate fund directors",
                "manufacturing": "plant managers, operations directors, and procurement heads inside manufacturing firms",
                "education":     "school principals, university department procurement officers, and edtech purchasing managers",
                "hospitality":   "hotel GMs, F&B directors, catering procurement managers, and restaurant group operations heads",
                "legal":         "law firm managing partners, general counsel offices, and legal operations managers",
                "marketing":     "CMOs, heads of marketing, brand directors, and marketing procurement managers",
                "logistics":     "logistics directors, freight procurement heads, and supply chain operations managers",
                "recruitment":   "HR directors, heads of talent, and workforce planning managers across all industries",
                "consulting":    "heads of strategy, transformation directors, and C-suite at companies buying consulting",
                "generic":       "senior decision-makers, procurement managers, and C-suite contacts in your target market",
            }
            who_to_reach = (OPERATOR_CONTACTS if is_operator else SELLER_CONTACTS).get(
                industry_key, OPERATOR_CONTACTS["generic"])

        def _join_states(states):
            if not states:       return ""
            if len(states) == 1: return states[0]
            if len(states) == 2: return f"{states[0]} and {states[1]}"
            return ", ".join(states[:-1]) + f", and {states[-1]}"

        if all_states:
            states_str = _join_states(all_states)
            n = len(all_states)
            if n == 1 and city:
                local_line       = f"We provide contacts in {city}, {primary_state} and nationwide across the United States."
                subject_location = f"{city}, {primary_state}"
            elif n == 1:
                local_line       = f"We provide contacts across {primary_state} and nationwide across the United States."
                subject_location = primary_state
            else:
                local_line       = f"We provide contacts across {states_str} and nationwide across the United States."
                subject_location = states_str if n <= 3 else f"{n} States + Nationwide"
        elif country and country.lower() not in ("united states","usa","us"):
            local_line       = f"We provide contacts across {country} and internationally."
            subject_location = country
        else:
            local_line       = "We provide contacts in your state and nationwide across the United States — just tell us which state or region to focus on."
            subject_location = "Nationwide"

        subject      = f"B2B contacts for {company_name} - {subject_location}"
        service_line = f"We looked at {company_name}'s website and can see you provide {what_they_do.rstrip('.')}"
        if buyer_profile:
            sectors_line = (
                f"Companies like yours usually need to reach {buyer_profile['audience']}. "
                f"We can provide a verified list of {buyer_profile['list']}, "
                f"filterable by job title, company size, location, and NAICS/SIC industry. "
                f"Recommended NAICS focus: {buyer_profile.get('naics', 'the buyer industries most likely to purchase from you')}."
            )
        elif sectors:
            sectors_line = (f"Based on what you sell, we can provide a verified audience list of {who_to_reach}, "
                            f"filterable by job title, company size, location, and NAICS/SIC industry.")
        else:
            sectors_line = (f"We have a verified, up-to-date email list of {who_to_reach}, "
                            f"filterable by job title, company size, location, and NAICS/SIC industry.")
        # ── Build bullet list ─────────────────────────────────────────────────
        if buyer_profile:
            _contacts_raw = buyer_profile['list']
        else:
            _contacts_raw = who_to_reach
        # ── Clean bullets using shared helper ────────────────────────────
        _bullet_lines = _build_bullets(_contacts_raw)

        # ── Industry context line ─────────────────────────────────────────
        if buyer_profile:
            _industry_ctx = f"These are verified contacts within the {buyer_profile['industries'].split(",")[0].strip()} industry and related sectors.\n\n"
        elif industry_label and industry_label.lower() not in ("business services", "generic", ""):
            _industry_ctx = f"These are verified contacts within the {industry_label} industry and related sectors.\n\n"
        else:
            _industry_ctx = ""

        # ── Location line ─────────────────────────────────────────────────────
        if city and primary_state:
            _loc_line = f"We can filter these contacts specifically for {city}, {primary_state} or expand to nationwide."
        elif primary_state:
            _loc_line = f"We can filter these contacts specifically for {primary_state} or expand to nationwide."
        elif all_states:
            _loc_line = f"We can filter these contacts across {_join_states(all_states)} or nationwide."
        elif country and country.lower() not in ("united states", "usa", "us", ""):
            _loc_line = f"We can filter these contacts across {country} or internationally."
        else:
            _loc_line = "We can filter these contacts by state, region, or nationwide."

        body = (
            f"{_rb_opener}\n\n"
            f"{_industry_ctx}"
            f"We provide access to:\n\n"
            f"{_bullet_lines}\n\n"
            f"{_loc_line}\n\n"
            f"Happy to share updated counts, sample records, and pricing information."
        )
        return subject, body

    # ── Preview popup window ──────────────────────────────────────────────────
    def _to_open_preview_window(self):
        """Open a dialog to pick any recipient and show full editable preview."""
        recip_path = self.to_recipients_file.get()
        recipients = load_recipients(recip_path)
        if not recipients:
            messagebox.showerror("No Recipients", "Please load a recipients file first.")
            return

        # ── Popup: pick which recipient to preview ────────────────────────────
        pick_win = tk.Toplevel(self.root)
        pick_win.title("Preview — Pick Recipient")
        pick_win.configure(bg="#ECF0F1")
        pick_win.geometry("500x200")
        pick_win.grab_set()

        tk.Label(pick_win, text="Select recipient to preview:",
                 font=("Arial", 10, "bold"), bg="#ECF0F1").pack(pady=(14, 4))

        pick_var = tk.StringVar(value=recipients[0])
        combo = ttk.Combobox(pick_win, textvariable=pick_var,
                             values=recipients[:200], width=50, state="readonly")
        combo.pack(pady=4)

        status_lbl = tk.Label(pick_win, text="", font=("Arial", 8, "italic"),
                              fg="#E67E22", bg="#ECF0F1")
        status_lbl.pack()

        def _do_preview():
            chosen = pick_var.get().strip()
            if not chosen:
                return
            status_lbl.config(text=f"Scraping {chosen.split('@')[1]}  — please wait...")
            pick_win.update_idletasks()

            def _run():
                try:
                    domain   = chosen.split("@")[1]
                    web_text = self._scrape_website(domain)
                    subj, body = self._generate_smart_email(chosen, web_text)
                    _, ind_key = self._detect_industry(web_text, domain)
                    self.root.after(0, lambda: (
                        pick_win.destroy(),
                        self._show_preview_window(chosen, subj, body, web_text)
                    ))
                except Exception as exc:
                    self.root.after(0, lambda: status_lbl.config(
                        text=f"Error: {exc}", fg="#E74C3C"))

            threading.Thread(target=_run, daemon=True).start()

        tk.Button(pick_win, text="🔍  Generate Preview",
                  bg="#8E44AD", fg="white", font=("Arial", 10, "bold"),
                  relief="flat", command=_do_preview).pack(pady=10)

    def _show_preview_window(self, recipient, subject, body, web_text):
        """Full editable preview popup — shows subject + body, allows edits, then send or discard."""
        domain        = recipient.split("@")[1]
        ind_label, _  = self._detect_industry(web_text, domain)

        win = tk.Toplevel(self.root)
        win.title(f"Email Preview — {recipient}")
        win.configure(bg="#1A252F")
        win.geometry("780x640")
        win.grab_set()

        # ── Header bar ───────────────────────────────────────────────────────
        hdr = tk.Frame(win, bg="#1A5276", height=52)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="📧  EMAIL PREVIEW & EDITOR",
                 font=("Segoe UI", 13, "bold"), bg="#1A5276", fg="white").pack(side="left", padx=14, pady=10)
        tk.Label(hdr, text="Edit subject or body before approving",
                 font=("Segoe UI", 8), bg="#1A5276", fg="#AED6F1").pack(side="left")

        # ── Info strip ───────────────────────────────────────────────────────
        facts       = self._analyse_website(web_text, domain)
        all_states  = facts.get("all_states", [])
        sectors     = facts.get("sectors", [])
        loc_display = ", ".join(all_states) if all_states else facts.get("country","") or "Not detected"
        sec_display = ", ".join(sectors) if sectors else "Not detected"
        info = tk.Frame(win, bg="#2C3E50")
        info.pack(fill="x")
        tk.Label(info, text=f"  TO: {recipient}",
                 font=("Consolas", 9), bg="#2C3E50", fg="#2ECC71").pack(side="left", padx=6, pady=5)
        tk.Label(info, text=f"|  Industry: {ind_label}",
                 font=("Consolas", 9), bg="#2C3E50", fg="#F1C40F").pack(side="left", padx=6)
        tk.Label(info, text=f"|  Sectors: {sec_display}",
                 font=("Consolas", 9), bg="#2C3E50", fg="#2ECC71").pack(side="left", padx=6)
        tk.Label(info, text=f"|  States: {loc_display}",
                 font=("Consolas", 9), bg="#2C3E50", fg="#E67E22").pack(side="left", padx=6)
        scraped_chars = len(self._flatten_scrape(web_text)) if isinstance(web_text, dict) else len(web_text or "")
        tk.Label(info, text=f"|  {scraped_chars:,} chars scraped",
                 font=("Consolas", 9), bg="#2C3E50", fg="#AED6F1").pack(side="left", padx=6)

        content = tk.Frame(win, bg="#1A252F")
        content.pack(fill="both", expand=True, padx=14, pady=10)

        # ── Subject line (editable) ───────────────────────────────────────────
        tk.Label(content, text="SUBJECT LINE  (click to edit):",
                 font=("Arial", 8, "bold"), bg="#1A252F", fg="#BDC3C7").pack(anchor="w")

        subj_var = tk.StringVar(value=subject)
        subj_entry = tk.Entry(content, textvariable=subj_var,
                              font=("Segoe UI", 11, "bold"),
                              bg="#2C3E50", fg="#F1C40F",
                              insertbackground="white",
                              relief="flat", bd=6)
        subj_entry.pack(fill="x", pady=(2, 10))

        # ── Body (editable) ───────────────────────────────────────────────────
        tk.Label(content, text="EMAIL BODY  (click to edit):",
                 font=("Arial", 8, "bold"), bg="#1A252F", fg="#BDC3C7").pack(anchor="w")

        body_box = scrolledtext.ScrolledText(
            content, font=("Segoe UI", 10),
            bg="#2C3E50", fg="#ECF0F1",
            insertbackground="white",
            relief="flat", wrap="word", height=16
        )
        body_box.pack(fill="both", expand=True, pady=(2, 10))
        body_box.insert("1.0", body)

        # ── Footer with signature preview ─────────────────────────────────────
        sender_name = self.to_sender_company.get().strip() or "Your Name"
        footer_preview = f"\n\nBest regards\n{sender_name}"
        tk.Label(content, text="FOOTER (auto-added, not editable):",
                 font=("Arial", 8, "bold"), bg="#1A252F", fg="#7F8C8D").pack(anchor="w")
        tk.Label(content, text=footer_preview,
                 font=("Consolas", 8), bg="#1A252F", fg="#7F8C8D",
                 justify="left", anchor="w").pack(anchor="w", pady=(0, 8))

        # ── Action buttons ────────────────────────────────────────────────────
        btn_row = tk.Frame(win, bg="#1A252F")
        btn_row.pack(fill="x", padx=14, pady=(0, 14))

        def _regenerate():
            """Regenerate subject+body for same recipient."""
            status_strip.config(text="⏳ Regenerating...", fg="#F1C40F")
            win.update_idletasks()
            def _run():
                try:
                    wt    = self._scrape_website(domain)
                    s, b  = self._generate_smart_email(recipient, wt)
                    self.root.after(0, lambda: (
                        subj_var.set(s),
                        body_box.delete("1.0", tk.END),
                        body_box.insert("1.0", b),
                        status_strip.config(text="✅ Regenerated.", fg="#2ECC71")
                    ))
                except Exception as exc:
                    self.root.after(0, lambda: status_strip.config(
                        text=f"❌ {exc}", fg="#E74C3C"))
            threading.Thread(target=_run, daemon=True).start()

        def _send_this_one():
            """Send only this email right now using the edited subject+body."""
            final_subj = subj_var.get().strip()
            final_body = body_box.get("1.0", tk.END).strip()
            if not final_subj or not final_body:
                messagebox.showerror("Empty", "Subject and body cannot be empty.")
                return
            if not messagebox.askyesno("Confirm Send",
                f"Send this email to:\n{recipient}\n\nSubject: {final_subj}\n\nProceed?"):
                return
            win.destroy()
            threading.Thread(
                target=self._send_single_preview_email,
                args=(recipient, final_subj, final_body),
                daemon=True
            ).start()

        def _approve_template():
            """Store edited subject+body as the approved template for this send run."""
            self._preview_approved_subject = subj_var.get().strip()
            self._preview_approved_body    = body_box.get("1.0", tk.END).strip()
            status_strip.config(
                text="✅ Template approved — SEND SMART EMAILS will use this template as base.",
                fg="#2ECC71")
            messagebox.showinfo("Approved",
                "Template approved!\n\nNow press SEND SMART EMAILS.\n"
                "The approved subject & body will be used as the base template "
                "for all recipients (industry detection still personalises each one).")
            win.destroy()

        tk.Button(btn_row, text="🔄  Regenerate",
                  bg="#E67E22", fg="white", font=("Arial", 9, "bold"),
                  relief="flat", width=14, command=_regenerate).pack(side="left", padx=(0, 6))

        tk.Button(btn_row, text="✅  Approve Template",
                  bg="#27AE60", fg="white", font=("Arial", 9, "bold"),
                  relief="flat", width=18, command=_approve_template).pack(side="left", padx=(0, 6))

        tk.Button(btn_row, text="📤  Send THIS Email Now",
                  bg="#1A5276", fg="white", font=("Arial", 9, "bold"),
                  relief="flat", width=20, command=_send_this_one).pack(side="left", padx=(0, 6))

        tk.Button(btn_row, text="✖  Close",
                  bg="#7F8C8D", fg="white", font=("Arial", 9, "bold"),
                  relief="flat", width=10, command=win.destroy).pack(side="right")

        status_strip = tk.Label(win, text="Edit subject or body freely — changes only apply when you Approve or Send.",
                                font=("Arial", 8, "italic"), fg="#AED6F1", bg="#1A252F")
        status_strip.pack(pady=(0, 6))

    def _send_single_preview_email(self, recipient, subject, body):
        """Send one specific email (called from preview window Send button)."""
        pythoncom.CoInitialize()
        try:
            if not self.to_account_vars:
                self.root.after(0, self._to_load_accounts)
                time.sleep(2)

            with self.outlook_lock:
                outlook_tmp = win32com.client.Dispatch("Outlook.Application")
                selected = [
                    a.SmtpAddress for a in outlook_tmp.Session.Accounts
                    if self.to_account_vars.get(a.SmtpAddress, tk.IntVar()).get() == 1
                    and a.SmtpAddress.lower() not in EXCLUDED_ACCOUNTS
                ]

            if not selected:
                messagebox.showerror("No Account", "No sending account selected.")
                return

            acc_address = selected[0]
            sender_name = email_to_name(acc_address)
            full_body   = body + EMAIL_FOOTER.format(sender_name=sender_name, unsub=_pick_unsub(sender_name))

            with self.outlook_lock:
                outlook = win32com.client.Dispatch("Outlook.Application")
                acc_obj = None
                for a in outlook.Session.Accounts:
                    if a.SmtpAddress == acc_address:
                        acc_obj = a
                        break
                if not acc_obj:
                    messagebox.showerror("Account Error", f"Account not found: {acc_address}")
                    return
                mail = outlook.CreateItem(0)
                mail._oleobj_.Invoke(*(64209, 0, 8, 0, acc_obj))
                mail.Subject = subject
                mail.Body    = full_body
                mail.To      = recipient
                mail.Send()

            self._to_log(f"✅ Preview-send: {acc_address} → {recipient}")
            messagebox.showinfo("Sent", f"Email sent to {recipient}")
        except Exception as e:
            messagebox.showerror("Send Error", str(e))
        finally:
            pythoncom.CoUninitialize()

    def _to_preview_ai_email(self):
        """Legacy - redirects to new preview window."""
        self._to_open_preview_window()

    def _show_preview(self, text):
        pass  # replaced by popup window

    # ── Account loader ────────────────────────────────────────────────────────
    def _to_load_accounts(self):
        """Populate the TO sender account checkboxes."""
        pythoncom.CoInitialize()
        try:
            outlook = win32com.client.Dispatch("Outlook.Application")
            for widget in self.to_accounts_inner.winfo_children():
                widget.destroy()
            self.to_account_vars.clear()
            self.to_account_sent_today.clear()
            self.to_account_limit_labels.clear()

            today = date.today()
            ns = outlook.GetNamespace("MAPI")

            for acc in outlook.Session.Accounts:
                if not acc.SmtpAddress:
                    continue
                email = acc.SmtpAddress
                if email.lower() in EXCLUDED_ACCOUNTS:
                    continue

                sent_count = 0
                try:
                    sent_items = ns.Folders[email].Folders["Sent Items"].Items
                    sent_items.Sort("[SentOn]", True)
                    for m in list(sent_items)[:300]:
                        try:
                            if m.SentOn.date() == today and m.To and not m.BCC:
                                sent_count += 1
                        except:
                            pass
                except:
                    pass

                self.to_account_sent_today[email] = sent_count

                row = tk.Frame(self.to_accounts_inner, bg="white")
                row.pack(anchor="w", fill="x", pady=1)
                v = tk.IntVar(value=1)
                tk.Checkbutton(row, text=email, variable=v, bg="white", anchor="w").pack(side="left")
                lbl = tk.Label(row, text=f"  Sent today: {sent_count}",
                               font=("Consolas", 8, "bold"),
                               fg="#27AE60" if sent_count == 0 else "#E67E22", bg="white")
                lbl.pack(side="left")
                self.to_account_vars[email]         = v
                self.to_account_limit_labels[email]  = lbl
        finally:
            pythoncom.CoUninitialize()

    # ── Pause dialog ─────────────────────────────────────────────────────────
    def _to_show_pause_dialog(self, pause_secs, sent_so_far):
        """Show a modal pause dialog on the main thread. Worker blocks on event."""
        self._pause_resume_event.clear()

        dialog = tk.Toplevel(self.root)
        dialog.title("⏸  Cool-Down Pause")
        dialog.configure(bg="#1A252F")
        dialog.geometry("420x260")
        dialog.resizable(False, False)
        dialog.grab_set()
        dialog.lift()

        tk.Label(dialog, text="⏸  COOL-DOWN PAUSE",
                 font=("Segoe UI", 14, "bold"), bg="#1A252F", fg="#F39C12").pack(pady=(18, 4))
        tk.Label(dialog, text=f"{sent_so_far} emails sent so far.",
                 font=("Segoe UI", 9), bg="#1A252F", fg="#BDC3C7").pack()

        mins_remaining = [pause_secs]
        countdown_lbl = tk.Label(dialog,
                                 text=f"Resuming in  {pause_secs // 60}m {pause_secs % 60:02d}s",
                                 font=("Courier", 18, "bold"), bg="#1A252F", fg="#2ECC71")
        countdown_lbl.pack(pady=10)

        tk.Label(dialog, text="You can Resume early or Stop the campaign.",
                 font=("Segoe UI", 8, "italic"), bg="#1A252F", fg="#7F8C8D").pack()

        def _tick():
            if not dialog.winfo_exists():
                return
            mins_remaining[0] -= 1
            if mins_remaining[0] <= 0:
                _resume()
                return
            m, s = divmod(mins_remaining[0], 60)
            countdown_lbl.config(text=f"Resuming in  {m}m {s:02d}s")
            dialog.after(1000, _tick)

        def _resume():
            if dialog.winfo_exists():
                dialog.destroy()
            self._pause_resume_event.set()
            self.root.after(0, lambda: self.to_pause_status_label.config(text=""))
            self.root.after(0, lambda: self.to_status_label.config(
                text="Resuming — sending in progress...", fg="#27AE60"))

        def _stop():
            self.to_stop = True
            if dialog.winfo_exists():
                dialog.destroy()
            self._pause_resume_event.set()

        btn_row = tk.Frame(dialog, bg="#1A252F")
        btn_row.pack(pady=16)
        tk.Button(btn_row, text="▶  Resume Now", bg="#27AE60", fg="white",
                  font=("Arial", 10, "bold"), relief="flat", width=14,
                  command=_resume).pack(side="left", padx=8)
        tk.Button(btn_row, text="⛔  Stop Campaign", bg="#C0392B", fg="white",
                  font=("Arial", 10, "bold"), relief="flat", width=14,
                  command=_stop).pack(side="left", padx=8)

        email_frame = tk.Frame(dialog, bg="#1A252F")
        email_frame.pack(pady=4)
        tk.Label(email_frame, text="Optional — send a quick email during pause:",
                 font=("Segoe UI", 7, "italic"), bg="#1A252F", fg="#95A5A6").pack()
        email_entry = tk.Entry(email_frame, width=36, font=("Consolas", 9))
        email_entry.pack(pady=2)
        tk.Label(email_frame, text="(type an address and open Outlook manually)",
                 font=("Segoe UI", 7, "italic"), bg="#1A252F", fg="#636E72").pack()

        dialog.after(1000, _tick)

    # ── Main send worker ──────────────────────────────────────────────────────
    def _to_send_worker(self):
        """Background thread: research website -> smart email -> send via Outlook To field."""
        pythoncom.CoInitialize()
        try:
            self._pause_resume_event.set()   # ensure not stuck from a previous run
            recipients = load_recipients(self.to_recipients_file.get())
            if not recipients:
                self._to_log("No recipients loaded — please select a recipients file.")
                return

            if not self.to_account_vars:
                self.root.after(0, self._to_load_accounts)
                time.sleep(2)

            with self.outlook_lock:
                outlook_tmp = win32com.client.Dispatch("Outlook.Application")
                selected_accounts = [
                    a.SmtpAddress for a in outlook_tmp.Session.Accounts
                    if self.to_account_vars.get(a.SmtpAddress, tk.IntVar()).get() == 1
                    and a.SmtpAddress.lower() not in EXCLUDED_ACCOUNTS
                ]
                outlook_tmp = None

            if not selected_accounts:
                self._to_log("No account selected.")
                return

            total      = len(recipients)
            sent_count = 0
            skip_count = 0
            daily_lim  = self.to_daily_limit.get()
            acc_index  = 0

            self._to_log(f"Starting: {total:,} recipients | {len(selected_accounts)} accounts")
            self._to_log("Smart engine will research each domain and craft a personalised email.\n")
            self.root.after(0, lambda: self.to_status_label.config(
                text="Researching & sending...", fg="#27AE60"))

            remaining = list(recipients)
            emails_since_last_pause = 0

            def _next_pause_threshold():
                lo = max(1, self.to_pause_every_min.get())
                hi = max(lo, self.to_pause_every_max.get())
                t = random.randint(lo, hi)
                self._to_log(f"  [Pause] Next batch threshold set to {t} emails.")
                return t

            current_pause_threshold = _next_pause_threshold()

            while remaining:
                if self.to_stop:
                    self._to_log("Stopped by user.")
                    break

                recipient = remaining[0]
                domain    = recipient.split("@")[-1]

                acc_address = selected_accounts[acc_index % len(selected_accounts)]
                acc_index  += 1

                already_sent = self.to_account_sent_today.get(acc_address, 0)
                if daily_lim > 0 and already_sent >= daily_lim:
                    self._to_log(f"Daily limit reached for {acc_address} ({already_sent}/{daily_lim}) - skipping.")
                    remaining.pop(0)
                    skip_count += 1
                    self.root.after(0, lambda s=skip_count: self.to_skipped_label.config(text=str(s)))
                    continue

                try:
                    self._to_log(f"[{recipient}] Scraping {domain}...")
                    web_text = self._scrape_website(domain)
                    if web_text:
                        facts          = self._analyse_website(web_text, domain)
                        industry_label = facts["industry_label"]
                        all_states     = facts.get("all_states", [])
                        sectors        = facts.get("sectors", [])
                        states_display = ", ".join(all_states) if all_states else "not detected"
                        sectors_display= ", ".join(sectors) if sectors else "not detected"
                        self._to_log(f"  Industry: {industry_label} | Sectors: {sectors_display} | States: {states_display}")
                    else:
                        self._to_log(f"  Could not scrape {domain} — sending generic template.")

                    # Use approved template if set, otherwise auto-generate
                    if self._preview_approved_subject and self._preview_approved_body:
                        subject = self._preview_approved_subject
                        body    = self._preview_approved_body
                        self._to_log(f"  Using approved template | Subject: {subject}")
                    else:
                        subject, body = self._generate_smart_email(recipient, web_text)
                        self._to_log(f"  Subject: {subject}")

                    sender_name = email_to_name(acc_address)
                    full_body   = body + EMAIL_FOOTER.format(sender_name=sender_name, unsub=_pick_unsub(sender_name))

                    with self.outlook_lock:
                        outlook = win32com.client.Dispatch("Outlook.Application")
                        acc_obj = None
                        for a in outlook.Session.Accounts:
                            if a.SmtpAddress == acc_address:
                                acc_obj = a
                                break
                        if not acc_obj:
                            self._to_log(f"Account not found: {acc_address}")
                            remaining.pop(0)
                            skip_count += 1
                            continue

                        mail = outlook.CreateItem(0)
                        mail._oleobj_.Invoke(*(64209, 0, 8, 0, acc_obj))
                        mail.Subject = subject
                        mail.Body    = full_body
                        mail.To      = recipient
                        mail.Send()

                    remaining.pop(0)
                    self.to_account_sent_today[acc_address] = already_sent + 1
                    sent_count += 1
                    emails_since_last_pause += 1
                    rem_count  = len(remaining)

                    self._to_log(f"SENT: {acc_address} -> {recipient}  |  sent={sent_count}  remaining={rem_count}\n")
                    self.root.after(0, lambda s=sent_count:  self.to_sent_label.config(text=str(s)))
                    self.root.after(0, lambda r=rem_count:   self.to_remaining_label.config(text=str(r)))

                    lbl = self.to_account_limit_labels.get(acc_address)
                    if lbl:
                        new_sent = self.to_account_sent_today[acc_address]
                        self.root.after(0, lambda l=lbl, v=new_sent: l.config(
                            text=f"  Sent today: {v}", fg="#E67E22"))

                    # ── Occasional pause check ────────────────────────────────
                    if (self.to_pause_enabled.get()
                            and current_pause_threshold > 0
                            and emails_since_last_pause >= current_pause_threshold
                            and remaining):
                        p_min = self.to_pause_min.get()
                        p_max = max(self.to_pause_max.get(), p_min)
                        pause_secs = random.randint(p_min * 60, p_max * 60)
                        pause_mins = round(pause_secs / 60, 1)
                        self._to_log(
                            f"\n⏸  BATCH PAUSE — {emails_since_last_pause} emails sent "
                            f"(batch of {current_pause_threshold}). "
                            f"Pausing ~{pause_mins} min before next batch...\n"
                        )
                        self.root.after(0, lambda ps=pause_secs, sc=sent_count:
                            self.to_pause_status_label.config(
                                text=f"⏸ Pausing ~{round(ps/60,1)} min after {sc} emails sent…"))
                        self.root.after(0, lambda ps=pause_secs, sc=sent_count:
                            self._to_show_pause_dialog(ps, sc))
                        emails_since_last_pause = 0
                        current_pause_threshold = _next_pause_threshold()
                        self._pause_resume_event.wait()
                        if self.to_stop:
                            break

                except Exception as e:
                    self._to_log(f"Error for {recipient}: {str(e)[:150]}")
                    remaining.pop(0)
                    skip_count += 1
                    self.root.after(0, lambda s=skip_count: self.to_skipped_label.config(text=str(s)))

                d_min  = self.to_delay_min.get()
                d_max  = max(self.to_delay_max.get(), d_min)
                delay  = round(random.uniform(d_min, d_max), 2)
                self._to_log(f"Waiting {delay}s before next email...")
                time.sleep(delay)

            if remaining and self.to_recipients_file.get():
                save_remaining(self.to_recipients_file.get(), remaining)
                self._to_log(f"Saved {len(remaining)} unsent recipients back to file.")

            self._to_log(f"\n{'='*60}")
            self._to_log(f"SMART SENDER DONE -- Sent: {sent_count}  Skipped/Errors: {skip_count}")
            self._to_log(f"{'='*60}\n")
            self.root.after(0, lambda: self.to_status_label.config(
                text=f"Done   Sent: {sent_count}  Skipped: {skip_count}", fg="#1A5276"))

        finally:
            self.to_running = False
            pythoncom.CoUninitialize()


# ================= MAIN EXECUTION =================
if __name__ == "__main__":
    root = tk.Tk()
    app = OutlookMasterApp(root)
    root.mainloop()
