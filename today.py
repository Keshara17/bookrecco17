
# install once:  python -m pip install flask flask-login pandas

from pathlib import Path
from collections import Counter
from hashlib import md5
import json
import re
import pandas as pd

from flask import Flask, render_template, request, redirect, url_for, make_response, flash
from flask_login import (
    LoginManager, UserMixin, current_user, login_user, logout_user, login_required
)

# =============================
# App + Login bootstrap
# =============================
app = Flask(__name__, template_folder="templates", static_folder="static")
app.secret_key = "dev-secret-change-me"  # for sessions & flash

login_manager = LoginManager(app)
login_manager.login_view = "login"

# Simple in-memory users (prototype only)
USERS = {
    "admin":  {"password": "admin123",  "role": "admin"},
    "author": {"password": "author123", "role": "author"},
    "user":   {"password": "user123",   "role": "user"},
}

class SimpleUser(UserMixin):
    def __init__(self, username, role):
        self.id = username
        self.username = username
        self.role = role

@login_manager.user_loader
def load_user(user_id: str):
    u = USERS.get(user_id)
    return SimpleUser(user_id, u["role"]) if u else None

# Make current_user usable in templates safely
@app.context_processor
def inject_current_user():
    return dict(current_user=current_user)

# Role guard
def roles_required(*roles):
    def deco(fn):
        def wrapper(*a, **kw):
            if not current_user.is_authenticated:
                return redirect(url_for("login", next=request.full_path))
            if current_user.role not in roles:
                flash("You do not have permission to view that page.", "error")
                return redirect(url_for("home"))
            return fn(*a, **kw)
        wrapper.__name__ = fn.__name__
        return wrapper
    return deco

# =============================
# Paths & robust dataset loader
# =============================
BASE_DIR = Path(__file__).resolve().parent
DESKTOP_DIR = Path.home() / "Desktop" / "kesharabook P"  # your desktop folder

def _read_any_table(p: Path) -> pd.DataFrame:
    if p.suffix.lower() in (".xlsx", ".xls"):
        return pd.read_excel(p)
    try:
        return pd.read_csv(p, encoding="utf-8", on_bad_lines="skip", engine="python")
    except Exception:
        return pd.read_excel(p)

def load_books_df() -> pd.DataFrame:
    candidates = [
        BASE_DIR / "data" / "books.csv",
        BASE_DIR / "data" / "Goodreadss_Books_CLEAN.csv",
        BASE_DIR / "data" / "Goodreadss Books.csv",
        DESKTOP_DIR / "databooks.csv",
        DESKTOP_DIR / "Goodreadss Books.xlsx",
        DESKTOP_DIR / "Goodreadss Books.xls",
        DESKTOP_DIR / "Goodreadss Books.csv",
    ]
    for p in candidates:
        if p.exists():
            print(f"[data] Using: {p}")
            return _read_any_table(p)
    print("[data] WARNING: dataset not found; starting with empty table.")
    return pd.DataFrame(columns=["title","author","genres","description","avg_rating","num_ratings","num_pages"])

# =============================
# Helpers for genres & text
# =============================
def canonical(s: str) -> str:
    s = str(s).strip().lower().replace("'", "").replace("-", " ")
    s = " ".join(s.split())
    synonyms = {
        "science fiction": "sci fi",
        "sciencefiction": "sci fi",
        "ya": "young adult",
        "childrens": "children",
        "graphic novels": "graphic novel",
        "historical fiction": "historical",
        "self help": "self-help",
    }
    return synonyms.get(s, s)

def split_genres(genres: str):
    if pd.isna(genres): return []
    seen, out = set(), []
    for part in str(genres).split(","):
        t = canonical(part)
        if t and len(t) >= 3 and t not in seen:
            seen.add(t); out.append(t)
    return out

def shorten(s: str, n: int = 220) -> str:
    s = "" if s is None else str(s)
    return (s[: n-1] + "…") if len(s) > n else s

# =============================
# Load dataset & suggestions
# =============================
df = load_books_df().copy()
for col in ["title","author","genres","description","avg_rating","num_ratings","num_pages"]:
    if col not in df.columns: df[col] = ""

df["_tags"] = df["genres"].apply(split_genres)
df["_key"]  = (df["title"].fillna("") + "||" + df["author"].fillna("")).apply(
    lambda s: md5(s.encode("utf-8")).hexdigest()[:12]
)

tag_counter = Counter(tag for tags in df["_tags"] for tag in tags)
GENRE_SUGGESTIONS = [t for t, _ in tag_counter.most_common(1000)]
AUTHOR_SUGGESTIONS = (
    df["author"].dropna().astype(str).str.strip().value_counts().head(1000).index.tolist()
)

SHOW_COLS = [c for c in [
    "title","author","genres","avg_rating","num_ratings","num_pages","description"
] if c in df.columns]

# ---------- Upcoming / New & Noteworthy + Category links ----------
# Parse an optional release_date column
if "release_date" in df.columns:
    df["_release"] = pd.to_datetime(df["release_date"], errors="coerce")
else:
    df["_release"] = pd.NaT

today = pd.Timestamp("today").normalize()
upcoming_df = df[df["_release"].notna() & (df["_release"] >= today)] \
                .sort_values("_release", ascending=True).head(12)

if upcoming_df.empty:
    # Fallback to popular items if no future releases
    by_pop = [c for c in ["num_ratings", "avg_rating"] if c in df.columns]
    if by_pop:
        upcoming_df = df.sort_values(by_pop, ascending=[False]*len(by_pop)).head(12)
    else:
        upcoming_df = df.head(12)

# Convert to template-friendly dicts (string dates)
UPCOMING = []
for _, r in upcoming_df.iterrows():
    UPCOMING.append({
        "_key": r.get("_key", ""),
        "title": r.get("title", ""),
        "author": r.get("author", ""),
        "genres": r.get("genres", ""),
        "avg_rating": (float(r["avg_rating"]) if "avg_rating" in r and pd.notna(r["avg_rating"]) else None),
        "release_str": (r["_release"].strftime("%Y-%m-%d") if pd.notna(r.get("_release")) else None),
    })

FAVORITE_CATEGORIES = [
    {"label": "Readers' Favorite Fiction",             "g1": "fiction"},
    {"label": "Readers' Favorite Historical Fiction",  "g1": "historical"},
    {"label": "Readers' Favorite Mystery & Thriller",  "g1": "mystery"},
    {"label": "Readers' Favorite Romance",             "g1": "romance"},
    {"label": "Readers' Favorite Young Adult Fantasy", "g1": "young adult fantasy"},
    {"label": "Readers' Favorite Young Adult Fiction", "g1": "young adult"},
    {"label": "Readers' Favorite Nonfiction",          "g1": "nonfiction"},
    {"label": "Readers' Favorite Memoir",              "g1": "memoir"},
    {"label": "Readers' Favorite Science Fiction",     "g1": "sci fi"},
    {"label": "Readers' Favorite History & Biography", "g1": "history"},
    {"label": "Readers' Favorite Horror",              "g1": "horror"},
    {"label": "Readers' Favorite Fantasy",             "g1": "fantasy"},
]

# =============================
# Public pages
# =============================
@app.route("/")
def home():
    return render_template(
        "home.html",
        categories=FAVORITE_CATEGORIES,
        upcoming=UPCOMING,
        genre_suggestions=GENRE_SUGGESTIONS[:100],
        author_suggestions=AUTHOR_SUGGESTIONS[:100],
    )

@app.route("/about")
def about():
    return render_template("about.html")

@app.route("/contact", methods=["GET","POST"])
def contact():
    if request.method == "POST":
        out = BASE_DIR / "data" / "contact_messages.csv"
        out.parent.mkdir(parents=True, exist_ok=True)

        name = (request.form.get("name") or "").strip()
        email = (request.form.get("email") or "").strip()
        message = (request.form.get("message") or "").strip()

        row = {
            "created_at": pd.Timestamp.utcnow().strftime("%Y-%m-%d %H:%M:%S"),
            "name": name,
            "email": email,
            "message": message,
        }
        pd.DataFrame([row]).to_csv(
            out, mode="a", header=not out.exists(), index=False, encoding="utf-8"
        )
        return redirect(url_for("contact", sent="1"))
    return render_template("contact.html", sent=request.args.get("sent") == "1")

# Search with up to 3 genres (+ optional author) and "remember" cookie
@app.route("/search")
def search():
    g1 = (request.args.get("g1") or "").strip()
    g2 = (request.args.get("g2") or "").strip()
    g3 = (request.args.get("g3") or "").strip()
    author_q = (request.args.get("author") or "").strip()

    # If first load, try cookie
    if not request.args:
        try:
            prefs = json.loads(request.cookies.get("prefs","{}"))
            g1 = prefs.get("g1",""); g2 = prefs.get("g2",""); g3 = prefs.get("g3","")
            author_q = prefs.get("author","")
        except Exception:
            pass

    keywords = [canonical(k) for k in [g1,g2,g3] if k]
    columns = SHOW_COLS

    # render empty state
    if not request.args or not keywords:
        return render_template("search.html",
            rows=None if not request.args else [],
            columns=columns, total=None if not request.args else 0, shown=0,
            g1_val=g1, g2_val=g2, g3_val=g3, author_val=author_q,
            genre_suggestions=GENRE_SUGGESTIONS, author_suggestions=AUTHOR_SUGGESTIONS
        )

    filtered = df
    if author_q:
        filtered = filtered[filtered["author"].astype(str).str.contains(author_q, case=False, na=False)]

    def score(tags):
        s = set(tags)
        return sum(1 for k in keywords if k in s)

    filtered = filtered.copy()
    filtered["__score"] = filtered["_tags"].apply(score)

    need = len(keywords)
    subset = filtered[filtered["__score"] >= need]
    if subset.empty:
        subset = filtered[filtered["__score"] >= 1]

    sort_cols, ascending = ["__score"], [False]
    if "avg_rating" in subset.columns: sort_cols += ["avg_rating"]; ascending += [False]
    if "num_ratings" in subset.columns: sort_cols += ["num_ratings"]; ascending += [False]
    subset = subset.sort_values(sort_cols, ascending=ascending)

    out = subset[["_key"] + columns].head(200).copy()
    if "description" in out.columns:
        out["description"] = out["description"].map(shorten)

    rows = out.to_dict(orient="records")
    total = int(subset.shape[0])

    resp = make_response(render_template("search.html",
        rows=rows, columns=columns, total=total, shown=len(rows),
        g1_val=g1, g2_val=g2, g3_val=g3, author_val=author_q,
        genre_suggestions=GENRE_SUGGESTIONS, author_suggestions=AUTHOR_SUGGESTIONS,
        current_qs=request.query_string.decode()
    ))
    if request.args.get("remember") == "1":
        prefs = {"g1": g1, "g2": g2, "g3": g3, "author": author_q}
        resp.set_cookie("prefs", json.dumps(prefs), max_age=90*24*3600)  # 90 days
    return resp

# Book details + simple comments CSV
def load_comments() -> pd.DataFrame:
    p = BASE_DIR / "data" / "comments.csv"
    return pd.read_csv(p) if p.exists() else pd.DataFrame(columns=["book_key","name","comment"])

def save_comment(book_key: str, name: str, comment: str):
    p = BASE_DIR / "data" / "comments.csv"
    p.parent.mkdir(parents=True, exist_ok=True)
    pd.DataFrame([{"book_key": book_key, "name": name, "comment": comment}]
    ).to_csv(p, mode="a", header=not p.exists(), index=False, encoding="utf-8")

@app.route("/book/<key>", methods=["GET","POST"])
def book(key):
    rows = df[df["_key"] == key]
    if rows.empty:
        return render_template("book.html", not_found=True, book=None, comments=[], key=key)

    book_row = rows.iloc[0].to_dict()
    if request.method == "POST":
        name = (request.form.get("name") or "Anonymous").strip()
        comment = (request.form.get("comment") or "").strip()
        if comment: save_comment(key, name, comment)
        return redirect(url_for("book", key=key))

    comments_df = load_comments()
    comments = comments_df[comments_df["book_key"] == key].tail(100).to_dict(orient="records")
    return render_template("book.html", not_found=False, book=book_row, comments=comments, key=key,
                           origin_qs=request.args.get("from",""))

# =============================
# Feedback (contact messages) analysis for Admin
# =============================
def load_feedback_df() -> pd.DataFrame:
    p = BASE_DIR / "data" / "contact_messages.csv"
    if not p.exists():
        return pd.DataFrame(columns=["created_at", "name", "email", "message"])
    df_fb = pd.read_csv(p, dtype=str, encoding="utf-8")
    if "created_at" not in df_fb.columns:
        df_fb["created_at"] = ""
    df_fb["created_at_ts"] = pd.to_datetime(df_fb["created_at"], errors="coerce")
    return df_fb

_STOPWORDS = {
    "the","and","for","you","your","with","that","this","from","have","has","was","were","are",
    "not","but","about","just","like","would","could","should","can","will","our","we","i","me",
    "my","mine","it","its","to","in","on","of","as","by","or","at","an","a","be","is","am","so"
}

def _top_words(series: pd.Series, n=20):
    text = " ".join(series.fillna("").astype(str).str.lower().tolist())
    tokens = re.findall(r"[a-z']{3,}", text)
    tokens = [t for t in tokens if t not in _STOPWORDS]
    return Counter(tokens).most_common(n)

def _sentiment_breakdown(series: pd.Series):
    """Return (avg, pos, neu, neg). Uses VADER if available; else returns zeros."""
    msgs = series.fillna("").astype(str).tolist()
    try:
        from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
        an = SentimentIntensityAnalyzer()
        scores = [an.polarity_scores(s)["compound"] for s in msgs]
        if not scores:
            return (0.0, 0, 0, 0)
        avg = sum(scores) / len(scores)
        pos = int(sum(1 for x in scores if x > 0.2))
        neu = int(sum(1 for x in scores if -0.2 <= x <= 0.2))
        neg = int(sum(1 for x in scores if x < -0.2))
        return (avg, pos, neu, neg)
    except Exception:
        return (0.0, 0, 0, 0)

def analyze_feedback(df_fb: pd.DataFrame):
    stats = {"total": int(df_fb.shape[0])}
    # last 30 days
    recent_cut = pd.Timestamp.utcnow() - pd.Timedelta(days=30)
    last30 = df_fb[df_fb["created_at_ts"] >= recent_cut]
    stats["last30"] = int(last30.shape[0])

    # counts by day
    counts = (df_fb.dropna(subset=["created_at_ts"])
                .assign(day=lambda d: d["created_at_ts"].dt.date)
                .groupby("day")["message"].size()
                .sort_index())
    stats["counts"] = [{"day": str(k), "count": int(v)} for k, v in counts.items()]

    # top words
    stats["top_words"] = _top_words(df_fb["message"], n=20)

    # sentiment
    avg, pos, neu, neg = _sentiment_breakdown(df_fb["message"])
    stats["avg_sent"] = avg
    stats["sent_pos"] = pos
    stats["sent_neu"] = neu
    stats["sent_neg"] = neg
    return stats

@app.route("/admin/feedback")
@roles_required("admin")
def admin_feedback():
    df_fb = load_feedback_df()
    stats = analyze_feedback(df_fb)
    recent = (df_fb.sort_values("created_at_ts", ascending=False)
                    .head(200)
                    .fillna("")
                    .to_dict(orient="records"))
    return render_template("admin_feedback.html", stats=stats, messages=recent)

# =============================
# One login page → redirect by role + Register
# =============================
def post_login_redirect(u: SimpleUser):
    nxt = request.args.get("next")
    if nxt: return redirect(nxt)
    if u.role == "admin":  return redirect(url_for("admin_home"))
    if u.role == "author": return redirect(url_for("author_home"))
    return redirect(url_for("user_home"))

@app.route("/auth/login", methods=["GET","POST"])
def login():
    if request.method == "POST":
        username = request.form["username"].strip()
        password = request.form["password"]
        record = USERS.get(username)
        if record and record["password"] == password:
            user_obj = SimpleUser(username, record["role"])
            login_user(user_obj)
            return post_login_redirect(user_obj)
        flash("Invalid username or password", "error")
    return render_template("auth_login.html")

@app.route("/auth/logout")
@login_required
def logout():
    logout_user()
    return redirect(url_for("home"))

@app.route("/auth/register", methods=["GET","POST"])
def register():
    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        if len(username) < 3:
            flash("Username must be at least 3 characters.", "error")
            return render_template("auth_register.html")
        if len(password) < 6:
            flash("Password must be at least 6 characters.", "error")
            return render_template("auth_register.html")
        if username in USERS:
            flash("That username is already taken.", "error")
            return render_template("auth_register.html")
        USERS[username] = {"password": password, "role": "user"}
        user_obj = SimpleUser(username, "user")
        login_user(user_obj)
        flash("Account created. Welcome!", "info")
        return redirect(url_for("user_home"))
    return render_template("auth_register.html")

# Role homes
@app.route("/admin")
@roles_required("admin")
def admin_home():
    return render_template("admin_home.html", users=len(USERS), authors="—", books=len(df))

@app.route("/author")
@roles_required("author","admin")
def author_home():
    return render_template("author_home.html")

@app.route("/account")
@login_required
def user_home():
    return render_template("user_home.html")

# =============================
if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
