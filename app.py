# app.py (BookRecco) — search now requires login; api_chat present; author_* endpoints intact
from pathlib import Path
from collections import Counter
from hashlib import md5
from functools import wraps
from datetime import datetime, timedelta, date
import os, json, re, requests
import pandas as pd

from flask import (
    Flask, render_template, request, redirect, url_for,
    make_response, flash, jsonify, Blueprint
)
from flask_login import (
    LoginManager, UserMixin, current_user, login_user,
    logout_user, login_required
)
from werkzeug.security import generate_password_hash, check_password_hash
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import inspect, text

try:
    from dotenv import load_dotenv
    load_dotenv()
except Exception:
    pass

try:
    from flask_cors import CORS
except Exception:
    CORS = None

BASE_DIR = Path(__file__).resolve().parent
app = Flask(__name__, template_folder="templates", static_folder="static")
app.secret_key = os.getenv("SECRET_KEY", "dev-secret-change-me")

app.config["SQLALCHEMY_DATABASE_URI"] = os.getenv(
    "DATABASE_URL",
    f"sqlite:///{(BASE_DIR / 'bookrecco.db').as_posix()}",
)
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
db = SQLAlchemy(app)
if CORS:
    CORS(app, resources={r"/api/*": {"origins": "*"}})

# ---------------- Auth ----------------
login_manager = LoginManager(app)
login_manager.login_view = "login"

class User(db.Model, UserMixin):
    __tablename__ = "users"
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    role = db.Column(db.String(20), nullable=False, default="user")
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    def set_password(self, pw: str): self.password_hash = generate_password_hash(pw)
    def check_password(self, pw: str) -> bool: return check_password_hash(self.password_hash, pw)

# ---------------- Models ----------------
class Author(db.Model):
    __tablename__ = "authors"
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False, unique=True)
    website = db.Column(db.String(255))
    bio = db.Column(db.Text)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    # link to a user for self-management
    user_id = db.Column(db.Integer, db.ForeignKey("users.id"), unique=True, nullable=True)
    user = db.relationship("User", backref=db.backref("author_profile", uselist=False))

class Book(db.Model):
    __tablename__ = "books"
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(300), nullable=False)
    author_id = db.Column(db.Integer, db.ForeignKey("authors.id"), nullable=True)
    author_name = db.Column(db.String(200))
    isbn = db.Column(db.String(40))
    genres = db.Column(db.String(300))
    description = db.Column(db.Text)
    avg_rating = db.Column(db.Float)
    num_pages = db.Column(db.Integer)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)
    author = db.relationship("Author", lazy="joined")

class ContactMessage(db.Model):
    __tablename__ = "contact_messages"
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(255), nullable=False)
    message = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class Comment(db.Model):
    __tablename__ = "comments"
    id = db.Column(db.Integer, primary_key=True)
    book_key = db.Column(db.String(24), nullable=False, index=True)
    name = db.Column(db.String(100))
    comment = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

class SearchLog(db.Model):
    __tablename__ = "search_logs"
    log_id = db.Column(db.Integer, primary_key=True)
    searched_term = db.Column(db.String(255), index=True)
    user_id = db.Column(db.Integer, db.ForeignKey("users.id"), nullable=True)
    selected_book_id = db.Column(db.Integer, db.ForeignKey("books.id"), nullable=True)
    selected_book_title = db.Column(db.String(300))
    selected_book_isbn = db.Column(db.String(40))
    author_login = db.Column(db.String(80))
    client_ip = db.Column(db.String(64))
    user_agent = db.Column(db.String(400))
    created_at = db.Column(db.DateTime, nullable=False, default=datetime.utcnow)

@login_manager.user_loader
def load_user(user_id: str):
    try:
        return User.query.get(int(user_id))
    except Exception:
        return None

@app.context_processor
def inject_current_user():
    return dict(current_user=current_user)

def roles_required(*roles):
    def deco(fn):
        @wraps(fn)
        def wrapper(*a, **kw):
            if not current_user.is_authenticated:
                return redirect(url_for("login", next=request.full_path))
            if current_user.role not in roles:
                flash("You do not have permission to view that page.", "error")
                return redirect(url_for("home"))
            return fn(*a, **kw)
        return wrapper
    return deco

# API helper: JSON 401 for unauthenticated API calls
def api_auth_required(fn):
    @wraps(fn)
    def inner(*args, **kwargs):
        if not current_user.is_authenticated:
            return jsonify({
                "error": "auth-required",
                "login_url": url_for("login", next=request.full_path, _external=True)
            }), 401
        return fn(*args, **kwargs)
    return inner

# ---------------- Data load/search helpers ----------------
DATA_DIR = Path(os.getenv("BOOKRECCO_DATA_DIR", BASE_DIR / "data"))
DESKTOP_DIR = Path(os.getenv("BOOKRECCO_DESKTOP_DIR", Path.home() / "Desktop"))

def _read_any_table(p: Path) -> pd.DataFrame:
    if p.suffix.lower() in (".xlsx", ".xls"):
        return pd.read_excel(p)
    try:
        return pd.read_csv(p, encoding="utf-8", on_bad_lines="skip", engine="python")
    except Exception:
        return pd.read_excel(p)

def load_books_df() -> pd.DataFrame:
    candidates = [
        DATA_DIR / "books.csv",
        DATA_DIR / "Goodreadss_Books_CLEAN.csv",
        DATA_DIR / "Goodreadss Books.csv",
        DESKTOP_DIR / "Goodreadss Books.csv",
        DESKTOP_DIR / "Goodreadss Books.xlsx",
        DESKTOP_DIR / "Goodreadss Books.xls",
    ]
    for p in candidates:
        if p.exists():
            print(f"[data] Using: {p}")
            return _read_any_table(p)
    print("[data] WARNING: dataset not found; starting with empty table.")
    return pd.DataFrame(columns=["title","author","genres","description","avg_rating","num_ratings","num_pages"])

def canonical(s: str) -> str:
    s = str(s).strip().lower().replace("'", "").replace("-", " ")
    s = " ".join(s.split())
    synonyms = {
        "science fiction": "sci fi", "sciencefiction": "sci fi",
        "ya": "young adult", "childrens": "children",
        "graphic novels": "graphic novel",
        "historical fiction": "historical", "self help": "self-help",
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
SHOW_COLS = [c for c in ["title","author","genres","avg_rating","num_ratings","num_pages","description"] if c in df.columns]

def _db_books_as_df() -> pd.DataFrame:
    rows = Book.query.order_by(Book.id.desc()).all()
    if not rows:
        return pd.DataFrame(columns=["_key","title","author","genres","avg_rating","num_ratings","num_pages","description"])
    data = []
    for b in rows:
        a = b.author.name if b.author else (b.author_name or "")
        data.append({
            "_key": md5(f"{b.title}||{a}".encode("utf-8")).hexdigest()[:12],
            "title": b.title, "author": a,
            "genres": b.genres or "",
            "avg_rating": b.avg_rating or None,
            "num_ratings": None,
            "num_pages": b.num_pages or None,
            "description": b.description or ""
        })
    d = pd.DataFrame(data)
    d["_tags"] = d["genres"].apply(split_genres)
    return d

def _combined_df() -> pd.DataFrame:
    dbdf = _db_books_as_df()
    if dbdf.empty: return df
    common = sorted(set(df.columns) | set(dbdf.columns))
    return pd.concat([df.reindex(columns=common, fill_value=None),
                      dbdf.reindex(columns=common, fill_value=None)],
                     ignore_index=True)

def _search_books(g1: str, g2: str, g3: str, author_q: str, limit: int = 50):
    big = _combined_df()
    keywords = [canonical(k) for k in [g1, g2, g3] if k]
    filtered = big
    if author_q:
        filtered = filtered[filtered["author"].astype(str).str.contains(author_q, case=False, na=False)]

    def score(tags):
        s = set(tags)
        return sum(1 for k in keywords if k in s)

    if keywords:
        filtered = filtered.copy()
        if "_tags" not in filtered:
            filtered["_tags"] = filtered["genres"].apply(split_genres)
        filtered["__score"] = filtered["_tags"].apply(score)
        need = len(keywords)
        subset = filtered[filtered["__score"] >= need]
        if subset.empty:
            subset = filtered[filtered["__score"] >= 1]
    else:
        subset = filtered.copy()
        subset["__score"] = 0

    sort_cols, ascending = ["__score"], [False]
    if "avg_rating" in subset.columns: sort_cols += ["avg_rating"]; ascending += [False]
    if "num_ratings" in subset.columns: sort_cols += ["num_ratings"]; ascending += [False]
    subset = subset.sort_values(sort_cols, ascending=ascending)

    cols = ["_key","title","author","genres","avg_rating","num_ratings","num_pages","description"]
    cols = [c for c in cols if c in subset.columns]
    out = subset[cols].head(limit).copy()
    if "description" in out.columns:
        out["description"] = out["description"].map(shorten)
    return out

# ---------------- Upcoming ----------------
def _parse_pubdate(raw: str):
    if not raw: return None
    raw = str(raw).strip()
    for fmt in ("%Y-%m-%d", "%Y-%m", "%Y"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            continue
    return None

def _load_upcoming_overrides():
    p = DATA_DIR / "upcoming_overrides.csv"
    out = []
    if p.exists():
        dfov = pd.read_csv(p)
        for _, r in dfov.iterrows():
            d = _parse_pubdate(r.get("publishedDate", ""))
            if not d: continue
            out.append({
                "_key": md5(f"{r.get('title','')}||{r.get('author','')}".encode("utf-8")).hexdigest()[:12],
                "title": str(r.get("title","")).strip(),
                "author": str(r.get("author","")).strip(),
                "genres": str(r.get("genres","")).strip(),
                "avg_rating": float(r["avg_rating"]) if "avg_rating" in r and pd.notna(r["avg_rating"]) else None,
                "num_ratings": int(r["num_ratings"]) if "num_ratings" in r and pd.notna(r["num_ratings"]) else None,
                "release_date": d,
                "source_url": str(r.get("source_url","")).strip(),
                "_source": "override"
            })
    return out

_UPCOMING_CACHE = {"subjects": None, "items": [], "built_at": None}

def fetch_upcoming_from_google(subjects, lookahead_days=365, min_items=12, recent_days=180, lang="en"):
    key = os.getenv("GOOGLE_BOOKS_API_KEY")
    if not key:
        print("[upcoming] Missing GOOGLE_BOOKS_API_KEY")
        return []

    base_url = "https://www.googleapis.com/books/v1/volumes"
    today = date.today()
    future_cut = today + timedelta(days=lookahead_days)
    recent_cut = today - timedelta(days=recent_days)

    seen = set()
    future_items, recent_items = [], []

    def add_item(info, subj):
        title = str(info.get("title", "")).strip()
        authors = ", ".join(info.get("authors", [])).strip()
        if not title: return
        pub = _parse_pubdate(info.get("publishedDate", ""))
        if not pub: return
        key_ = md5(f"{title}||{authors}".encode("utf-8")).hexdigest()[:12]
        if key_ in seen: return
        seen.add(key_)
        avg = info.get("averageRating", None)
        cnt = info.get("ratingsCount", None)
        item = {
            "_key": key_,
            "title": title,
            "author": authors,
            "genres": subj,
            "avg_rating": float(avg) if isinstance(avg, (int,float)) else None,
            "num_ratings": int(cnt) if isinstance(cnt, (int,float)) else None,
            "release_date": pub,
            "source_url": (info.get("infoLink") or info.get("canonicalVolumeLink") or ""),
            "_source": "google"
        }
        if today <= pub <= future_cut:
            future_items.append(item)
        elif pub >= recent_cut:
            recent_items.append(item)

    for subj in subjects:
        params = {
            "q": f"subject:{subj}", "orderBy": "newest", "printType": "books",
            "projection": "lite", "maxResults": 40, "langRestrict": lang, "key": key
        }
        try:
            r = requests.get(base_url, params=params, timeout=12)
            print("[upcoming] GET", r.url, "->", r.status_code)
            if r.status_code != 200:
                print("[upcoming] body:", r.text[:300])
                continue
            for v in (r.json().get("items", []) or []):
                add_item(v.get("volumeInfo", {}), subj)
        except Exception as ex:
            print("[upcoming] request error:", ex)

    items = sorted(future_items, key=lambda x: x["release_date"])
    if len(items) < min_items:
        recent_sorted = sorted(recent_items, key=lambda x: x["release_date"], reverse=True)
        items.extend(recent_sorted[: max(0, min_items - len(items))])

    overrides = _load_upcoming_overrides()
    have = {i["_key"] for i in items}
    for o in overrides:
        if o["release_date"] and o["_key"] not in have and o["release_date"] >= date.today():
            items.append(o)

    items = sorted(items, key=lambda x: (x["release_date"] < date.today(), x["release_date"]))
    normalized = []
    for it in items:
        normalized.append({
            "_key": it["_key"],
            "title": it["title"],
            "author": it["author"],
            "genres": it["genres"],
            "avg_rating": it["avg_rating"],
            "num_ratings": it.get("num_ratings"),
            "release_str": it["release_date"].strftime("%Y-%m-%d") if it.get("release_date") else None,
            "source_url": it.get("source_url",""),
            "_source": it.get("_source","google")
        })
    return normalized

def _fallback_upcoming_from_df(n=12):
    today = date.today()
    pick = (df.copy()
              .dropna(subset=["title","author"])
              .sort_values(["avg_rating","num_ratings"], ascending=[False, False])
              .head(max(20, n)))
    out = []
    for i, r in enumerate(pick.itertuples(index=False)):
        d = today + timedelta(days=7*(i+1))
        out.append({
            "_key": getattr(r, "_key", md5((str(r.title)+"||"+str(r.author)).encode("utf-8")).hexdigest()[:12]),
            "title": str(getattr(r, "title", "")),
            "author": str(getattr(r, "author", "")),
            "genres": str(getattr(r, "genres", "")),
            "avg_rating": getattr(r, "avg_rating", None),
            "num_ratings": getattr(r, "num_ratings", None),
            "release_str": d.strftime("%Y-%m-%d"),
            "source_url": "",
            "_source": "local"
        })
    return out

def get_upcoming_default():
    subjects = ("fiction","young adult","fantasy","romance","mystery","thriller","science fiction")
    cache_ok = (
        _UPCOMING_CACHE["subjects"] == subjects and
        _UPCOMING_CACHE["items"] and
        (datetime.utcnow() - (_UPCOMING_CACHE["built_at"] or datetime.min)).seconds < 3600
    )
    if not cache_ok:
        items = fetch_upcoming_from_google(subjects, min_items=12)
        if not items:
            items = _fallback_upcoming_from_df(12)
        _UPCOMING_CACHE["subjects"] = subjects
        _UPCOMING_CACHE["items"] = items
        _UPCOMING_CACHE["built_at"] = datetime.utcnow()
    return _UPCOMING_CACHE["items"]

# ---------------- Public routes ----------------
@app.route("/")
def home():
    favorite_categories = [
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
    return render_template(
        "home.html",
        categories=favorite_categories,
        upcoming=get_upcoming_default(),
        genre_suggestions=GENRE_SUGGESTIONS[:100],
        author_suggestions=AUTHOR_SUGGESTIONS[:100],
    )

@app.route("/about")
def about():
    return render_template("about.html")

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

@app.route("/contact", methods=["GET","POST"])
def contact():
    if request.method == "POST":
        name = (request.form.get("name") or "").strip()
        email = (request.form.get("email") or "").strip()
        message = (request.form.get("message") or "").strip()
        if not (name and email and message):
            flash("All fields are required.", "error")
            return render_template("contact.html", sent=False)
        if not EMAIL_RE.match(email):
            flash("Enter a valid email.", "error")
            return render_template("contact.html", sent=False)
        cm = ContactMessage(name=name, email=email, message=message)
        db.session.add(cm)
        db.session.commit()
        return redirect(url_for("contact", sent="1", ref=cm.id))
    return render_template("contact.html", sent=request.args.get("sent") == "1")

# >>> SEARCH NOW REQUIRES LOGIN <<<
@app.route("/search")
@login_required
def search():
    g1 = (request.args.get("g1") or "").strip()
    g2 = (request.args.get("g2") or "").strip()
    g3 = (request.args.get("g3") or "").strip()
    author_q = (request.args.get("author") or "").strip()

    if not request.args:
        try:
            prefs = json.loads(request.cookies.get("prefs","{}"))
            g1 = prefs.get("g1",""); g2 = prefs.get("g2",""); g3 = prefs.get("g3","")
            author_q = prefs.get("author","")
        except Exception:
            pass

    keywords = [canonical(k) for k in [g1,g2,g3] if k]
    columns = SHOW_COLS

    if not request.args or not (keywords or author_q):
        return render_template("search.html",
            rows=None if not request.args else [],
            columns=columns, total=None if not request.args else 0, shown=0,
            g1_val=g1, g2_val=g2, g3_val=g3, author_val=author_q,
            genre_suggestions=GENRE_SUGGESTIONS, author_suggestions=AUTHOR_SUGGESTIONS
        )

    try:
        sl = SearchLog(
            searched_term=";".join([*keywords, author_q]).strip(";"),
            user_id=current_user.get_id() if current_user.is_authenticated else None,
            client_ip=request.headers.get("X-Forwarded-For", request.remote_addr),
            user_agent=request.headers.get("User-Agent","")[:390],
        )
        db.session.add(sl); db.session.commit()
    except Exception as ex:
        print("[search-log] warn:", ex)

    result_df = _search_books(g1, g2, g3, author_q, limit=200)
    rows_ = result_df.to_dict(orient="records")
    total = len(rows_)

    resp = make_response(render_template("search.html",
        rows=rows_, columns=columns, total=total, shown=len(rows_),
        g1_val=g1, g2_val=g2, g3_val=g3, author_val=author_q,
        genre_suggestions=GENRE_SUGGESTIONS, author_suggestions=AUTHOR_SUGGESTIONS,
        current_qs=request.query_string.decode()
    ))
    if request.args.get("remember") == "1":
        prefs = {"g1": g1, "g2": g2, "g3": g3, "author": author_q}
        resp.set_cookie("prefs", json.dumps(prefs), max_age=90*24*3600)
    return resp

@app.route("/book/<key>", methods=["GET","POST"])
def book(key):
    rows_ = _combined_df()
    rows_ = rows_[rows_["_key"] == key]
    if rows_.empty:
        return render_template("book.html", not_found=True, book=None, comments=[], key=key)

    book_row = rows_.iloc[0].to_dict()
    if request.method == "POST":
        name = (request.form.get("name") or "Anonymous").strip()[:100]
        body = (request.form.get("comment") or "").strip()
        if body:
            db.session.add(Comment(book_key=key, name=name, comment=body))
            db.session.commit()
        return redirect(url_for("book", key=key))

    q = (Comment.query
                .filter_by(book_key=key)
                .order_by(Comment.id.desc())
                .limit(100))
    comments = [{"name": c.name, "comment": c.comment} for c in q.all()]
    return render_template("book.html", not_found=False, book=book_row, comments=comments, key=key,
                           origin_qs=request.args.get("from",""))

# ---------------- Admin ----------------
@app.route("/admin")
@roles_required("admin")
def admin_home():
    total_users = db.session.query(User.id).count()
    total_books = _combined_df().shape[0]
    authors_count = db.session.query(Author.id).count()
    return render_template("admin_home.html", users=total_users, books=total_books, authors=authors_count)

@app.route("/admin/authors", endpoint="admin_authors_list")
@roles_required("admin")
def admin_authors_list():
    items = Author.query.order_by(Author.id.desc()).all()
    return render_template("admin_authors_list.html", items=items)

@app.route("/admin/authors/new", methods=["GET","POST"], endpoint="admin_authors_new")
@roles_required("admin")
def admin_authors_new():
    users = User.query.order_by(User.username.asc()).all()
    if request.method == "POST":
        name = (request.form.get("name") or "").strip()
        if not name:
            flash("Name is required.", "error")
            return render_template("admin_author_form.html", a=None, users=users)
        user_id = request.form.get("user_id")
        a = Author(
            name=name,
            website=(request.form.get("website") or "").strip()[:255],
            bio=(request.form.get("bio") or "").strip(),
            user_id=int(user_id) if user_id and user_id.isdigit() else None
        )
        db.session.add(a); db.session.commit()
        return redirect(url_for("admin_authors_list"))
    return render_template("admin_author_form.html", a=None, users=users)

@app.route("/admin/authors/<int:aid>/edit", methods=["GET","POST"], endpoint="admin_authors_edit")
@roles_required("admin")
def admin_authors_edit(aid):
    a = Author.query.get_or_404(aid)
    users = User.query.order_by(User.username.asc()).all()
    if request.method == "POST":
        a.name = (request.form.get("name") or "").strip()
        a.website = (request.form.get("website") or "").strip()[:255]
        a.bio = (request.form.get("bio") or "").strip()
        user_id = request.form.get("user_id")
        a.user_id = int(user_id) if user_id and user_id.isdigit() else None
        db.session.commit()
        return redirect(url_for("admin_authors_list"))
    return render_template("admin_author_form.html", a=a, users=users)

@app.post("/admin/authors/<int:aid>/delete")
@roles_required("admin")
def admin_authors_delete(aid):
    a = Author.query.get_or_404(aid)
    db.session.delete(a); db.session.commit()
    return redirect(url_for("admin_authors_list"))

@app.route("/admin/books", endpoint="admin_books_list")
@roles_required("admin")
def admin_books_list():
    items = (Book.query
                .outerjoin(Author, Book.author_id == Author.id)
                .add_entity(Author)
                .order_by(Book.id.desc())
                .all())
    rows = []
    for b, a in items:
        rows.append({
            "id": b.id,
            "title": b.title,
            "author": (a.name if a else (b.author_name or "")),
            "isbn": b.isbn or "",
            "genres": b.genres or ""
        })
    return render_template("admin_books_list.html", items=rows)

@app.route("/admin/books/new", methods=["GET","POST"], endpoint="admin_books_new")
@roles_required("admin")
def admin_books_new():
    authors = Author.query.order_by(Author.name.asc()).all()
    if request.method == "POST":
        title = (request.form.get("title") or "").strip()
        if not title:
            flash("Title is required.", "error")
            return render_template("admin_book_form.html", b=None, authors=authors)
        author_id = request.form.get("author_id")
        b = Book(
            title=title,
            author_id=int(author_id) if author_id and author_id.isdigit() else None,
            author_name=(request.form.get("author_name") or "").strip(),
            isbn=(request.form.get("isbn") or "").strip(),
            genres=(request.form.get("genres") or "").strip(),
            description=(request.form.get("description") or "").strip(),
            avg_rating=float(request.form.get("avg_rating") or 0) or None,
            num_pages=int(request.form.get("num_pages") or 0) or None
        )
        db.session.add(b); db.session.commit()
        return redirect(url_for("admin_books_list"))
    return render_template("admin_book_form.html", b=None, authors=authors)

@app.route("/admin/books/<int:bid>/edit", methods=["GET","POST"], endpoint="admin_books_edit")
@roles_required("admin")
def admin_books_edit(bid):
    b = Book.query.get_or_404(bid)
    authors = Author.query.order_by(Author.name.asc()).all()
    if request.method == "POST":
        b.title = (request.form.get("title") or "").strip()
        author_id = request.form.get("author_id")
        b.author_id = int(author_id) if author_id and author_id.isdigit() else None
        b.author_name = (request.form.get("author_name") or "").strip()
        b.isbn = (request.form.get("isbn") or "").strip()
        b.genres = (request.form.get("genres") or "").strip()
        b.description = (request.form.get("description") or "").strip()
        b.avg_rating = float(request.form.get("avg_rating") or 0) or None
        b.num_pages = int(request.form.get("num_pages") or 0) or None
        db.session.commit()
        return redirect(url_for("admin_books_list"))
    return render_template("admin_book_form.html", b=b, authors=authors)

@app.post("/admin/books/<int:bid>/delete")
@roles_required("admin")
def admin_books_delete(bid):
    b = Book.query.get_or_404(bid)
    db.session.delete(b); db.session.commit()
    return redirect(url_for("admin_books_list"))

@app.route("/admin/users", endpoint="admin_users_list")
@roles_required("admin")
def admin_users_list():
    items = User.query.order_by(User.id.desc()).all()
    return render_template("admin_users_list.html", items=items)

@app.route("/admin/users/new", methods=["GET","POST"], endpoint="admin_users_new")
@roles_required("admin")
def admin_users_new():
    if request.method == "POST":
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        role = (request.form.get("role") or "user").strip().lower()
        if not username or not password:
            flash("Username and password required.", "error")
            return render_template("admin_user_form.html", u=None)
        if User.query.filter_by(username=username).first():
            flash("Username already exists.", "error")
            return render_template("admin_user_form.html", u=None)
        u = User(username=username, role=role if role in ("user","author","admin") else "user")
        u.set_password(password)
        db.session.add(u); db.session.commit()
        return redirect(url_for("admin_users_list"))
    return render_template("admin_user_form.html", u=None)

@app.route("/admin/users/<int:uid>/edit", methods=["GET","POST"], endpoint="admin_users_edit")
@roles_required("admin")
def admin_users_edit(uid):
    u = User.query.get_or_404(uid)
    if request.method == "POST":
        u.username = (request.form.get("username") or "").strip()
        role = (request.form.get("role") or "user").strip().lower()
        u.role = role if role in ("user","author","admin") else "user"
        pw = request.form.get("password") or ""
        if pw:
            u.set_password(pw)
        db.session.commit()
        return redirect(url_for("admin_users_list"))
    return render_template("admin_user_form.html", u=u)

@app.post("/admin/users/<int:uid>/delete")
@roles_required("admin")
def admin_users_delete(uid):
    if current_user.id == uid:
        flash("You cannot delete your own account while logged in.", "error")
        return redirect(url_for("admin_users_list"))
    u = User.query.get_or_404(uid)
    db.session.delete(u); db.session.commit()
    return redirect(url_for("admin_users_list"))

@app.route("/admin/search-logs", endpoint="admin_search_logs")
@roles_required("admin")
def admin_search_logs():
    try:
        page = max(1, int(request.args.get("page", 1)))
    except Exception:
        page = 1
    page_size = 100
    q = SearchLog.query.order_by(SearchLog.log_id.desc())
    total = q.count()
    logs = (q.offset((page-1)*page_size).limit(page_size).all())
    pages = (total + page_size - 1) // page_size
    return render_template("admin_search_logs.html",
                           logs=logs, total=total, page=page, pages=pages, page_size=page_size)

# ---------------- Trends/feedback ----------------
def trending_terms_and_books(days=30, prev_days=30, top_k_terms=15, top_k_books=30):
    since = datetime.utcnow() - timedelta(days=days)
    prev_since = since - timedelta(days=prev_days)
    def collect_counts(q):
        counts = Counter()
        for l in q.all():
            for t in (l.searched_term or "").split(";"):
                t = canonical(t)
                if t: counts[t] += 1
        return counts
    q_recent = SearchLog.query.filter(SearchLog.created_at >= since)
    q_prev   = SearchLog.query.filter(SearchLog.created_at >= prev_since,
                                      SearchLog.created_at < since)
    c_recent = collect_counts(q_recent)
    c_prev   = collect_counts(q_prev)
    trend = {t: c_recent.get(t,0) - c_prev.get(t,0) for t in set(c_recent)|set(c_prev)}
    hot = sorted([(t,s) for t,s in trend.items() if s>0], key=lambda x: x[1], reverse=True)[:top_k_terms]
    big = _combined_df().copy()
    if big.empty: return hot, []
    big["_tags"] = big["genres"].apply(split_genres)
    tag2score = dict(hot)
    def book_score(tags): return sum(tag2score.get(t,0) for t in set(tags))
    big["__score"] = big["_tags"].apply(book_score)
    if "avg_rating" in big.columns:
        big["__score"] = big["__score"] + big["avg_rating"].fillna(0) * 0.25
    top = (big[big["__score"]>0]
            .sort_values(["__score"], ascending=[False])
            .head(top_k_books)
            .to_dict(orient="records"))
    return hot, top

@app.route("/admin/predictions", endpoint="admin_predictions")
@roles_required("admin")
def admin_predictions():
    hot_terms, suggested = trending_terms_and_books(days=30, prev_days=30, top_k_terms=15, top_k_books=30)
    return render_template("admin_predictions.html",
                           since_days=30, top_terms=hot_terms, recommendations=suggested)

def load_feedback_df() -> pd.DataFrame:
    msgs = ContactMessage.query.order_by(ContactMessage.created_at.desc()).all()
    if not msgs:
        return pd.DataFrame(columns=["created_at", "name", "email", "message"])
    data = [{"created_at": m.created_at, "name": m.name, "email": m.email, "message": m.message} for m in msgs]
    df_fb = pd.DataFrame(data)
    df_fb["created_at_ts"] = pd.to_datetime(df_fb["created_at"], errors="coerce")
    return df_fb

_STOPWORDS = {
    "the","and","for","you","your","with","that","this","from","have","has","was","were","are",
    "not","but","about","just","like","would","could","should","can","will","our","we","i","me",
    "my","mine","it","its","to","in","check","on","of","as","by","or","at","an","a","be","is","am","so"
}

def _top_words(series: pd.Series, n=20):
    text = " ".join(series.fillna("").astype(str).str.lower().tolist())
    tokens = re.findall(r"[a-z']{3,}", text)
    tokens = [t for t in tokens if t not in _STOPWORDS]
    return Counter(tokens).most_common(n)

def analyze_feedback(df_fb: pd.DataFrame):
    stats = {"total": int(df_fb.shape[0])}
    now = pd.Timestamp.now()
    recent_cut = now - pd.Timedelta(days=30)
    last30 = df_fb[df_fb["created_at_ts"] >= recent_cut]
    counts = (df_fb.dropna(subset=["created_at_ts"])
                .assign(day=lambda d: pd.to_datetime(d["created_at_ts"]).dt.date)
                .groupby("day")["message"].size()
                .sort_index())
    stats["counts"] = [{"day": str(k), "count": int(v)} for k, v in counts.items()]
    stats["last30"] = int(last30.shape[0])
    stats["top_words"] = _top_words(df_fb["message"], n=20)
    stats["avg_sent"] = 0.0; stats["sent_pos"] = 0; stats["sent_neu"] = stats["total"]; stats["sent_neg"] = 0
    return stats

@app.route("/admin/feedback", endpoint="admin_feedback")
@roles_required("admin")
def admin_feedback():
    df_fb = load_feedback_df()
    if df_fb.empty:
        stats = {"total": 0, "last30": 0, "avg_sent": 0, "sent_pos": 0, "sent_neu": 0, "sent_neg": 0, "top_words": [], "counts": []}
        recent = []
    else:
        stats = analyze_feedback(df_fb)
        recent = (df_fb.sort_values("created_at_ts", ascending=False)
                       .head(200).fillna("").to_dict(orient="records"))
    return render_template("admin_feedback.html", stats=stats, messages=recent)

@app.route("/admin/comments", endpoint="moderate_comments")
@roles_required("admin")
def moderate_comments():
    comments = Comment.query.order_by(Comment.id.desc()).limit(500).all()
    titles = {}
    big = _combined_df().set_index("_key") if not _combined_df().empty else pd.DataFrame()
    for c in comments:
        t = "(unknown)"
        if not big.empty and c.book_key in big.index:
            try:
                t = str(big.loc[c.book_key, "title"])
            except Exception:
                t = "(unknown)"
        titles[c.id] = t
    rows = [{
        "id": c.id, "book_key": c.book_key, "book_title": titles.get(c.id, "(unknown)"),
        "name": c.name, "comment": c.comment, "created_at": c.created_at
    } for c in comments]
    return render_template("admin_comments.html", rows=rows)

@app.post("/admin/comments/<int:cid>/delete", endpoint="moderate_comments_delete")
@roles_required("admin")
def moderate_comments_delete(cid):
    c = Comment.query.get_or_404(cid)
    db.session.delete(c); db.session.commit()
    return redirect(url_for("moderate_comments"))

# ---------------- Author portal ----------------
@app.route("/author", endpoint="author_home")
@roles_required("author","admin")
def author_home():
    return render_template("author_home.html")

def current_author_profile():
    if not current_user.is_authenticated:
        return None
    try:
        return Author.query.filter_by(user_id=current_user.id).first()
    except Exception:
        return None

@app.route("/author/profile", methods=["GET","POST"], endpoint="author_profile")
@roles_required("author","admin")
def author_profile():
    a = current_author_profile()
    if request.method == "POST":
        name = (request.form.get("name") or "").strip()
        website = (request.form.get("website") or "").strip()[:255]
        bio = (request.form.get("bio") or "").strip()
        if not name:
            flash("Name is required.", "error")
            return render_template("author_profile_form.html", a=a)
        if a is None:
            a = Author(name=name, website=website, bio=bio, user_id=current_user.id)
            db.session.add(a); db.session.commit()
            flash("Author profile created.", "info")
        else:
            a.name, a.website, a.bio = name, website, bio
            db.session.commit()
            flash("Author profile updated.", "info")
        return redirect(url_for("author_books_list_my"))
    return render_template("author_profile_form.html", a=a)

@app.route("/author/books", endpoint="author_books_list_my")
@roles_required("author","admin")
def author_books_list_my():
    a = current_author_profile()
    if not a:
        flash("Create your author profile first.", "error")
        return redirect(url_for("author_profile"))
    items = (Book.query
                .filter(Book.author_id == a.id)
                .order_by(Book.id.desc())
                .all())
    rows = [{
        "id": b.id,
        "title": b.title,
        "author": a.name,
        "isbn": b.isbn or "",
        "genres": b.genres or ""
    } for b in items]
    return render_template("author_books_list.html", items=rows, author=a)

@app.route("/author/books/new", methods=["GET","POST"], endpoint="author_books_new_my")
@roles_required("author","admin")
def author_books_new_my():
    a = current_author_profile()
    if not a:
        flash("Create your author profile first.", "error")
        return redirect(url_for("author_profile"))

    if request.method == "POST":
        title = (request.form.get("title") or "").strip()
        if not title:
            flash("Title is required.", "error")
            return render_template("author_book_form.html", b=None, author=a)
        b = Book(
            title=title,
            author_id=a.id,
            author_name=a.name,
            isbn=(request.form.get("isbn") or "").strip(),
            genres=(request.form.get("genres") or "").strip(),
            description=(request.form.get("description") or "").strip(),
            avg_rating=float(request.form.get("avg_rating") or 0) or None,
            num_pages=int(request.form.get("num_pages") or 0) or None
        )
        db.session.add(b); db.session.commit()
        flash("Book added.", "info")
        return redirect(url_for("author_books_list_my"))
    return render_template("author_book_form.html", b=None, author=a)

@app.route("/author/books/<int:bid>/edit", methods=["GET","POST"], endpoint="author_books_edit_my")
@roles_required("author","admin")
def author_books_edit_my(bid):
    a = current_author_profile()
    if not a:
        flash("Create your author profile first.", "error")
        return redirect(url_for("author_profile"))

    b = Book.query.get_or_404(bid)
    if b.author_id != a.id and current_user.role != "admin":
        flash("You can only edit your own books.", "error")
        return redirect(url_for("author_books_list_my"))

    if request.method == "POST":
        b.title = (request.form.get("title") or "").strip()
        b.isbn = (request.form.get("isbn") or "").strip()
        b.genres = (request.form.get("genres") or "").strip()
        b.description = (request.form.get("description") or "").strip()
        b.avg_rating = float(request.form.get("avg_rating") or 0) or None
        b.num_pages = int(request.form.get("num_pages") or 0) or None
        b.author_id = a.id
        b.author_name = a.name
        db.session.commit()
        flash("Book updated.", "info")
        return redirect(url_for("author_books_list_my"))
    return render_template("author_book_form.html", b=b, author=a)

@app.post("/author/books/<int:bid>/delete", endpoint="author_books_delete_my")
@roles_required("author","admin")
def author_books_delete_my(bid):
    a = current_author_profile()
    if not a:
        flash("Create your author profile first.", "error")
        return redirect(url_for("author_profile"))

    b = Book.query.get_or_404(bid)
    if b.author_id != a.id and current_user.role != "admin":
        flash("You can only delete your own books.", "error")
        return redirect(url_for("author_books_list_my"))
    db.session.delete(b); db.session.commit()
    flash("Book deleted.", "info")
    return redirect(url_for("author_books_list_my"))

# ---------------- Auth routes ----------------
def post_login_redirect(u: User):
    nxt = request.args.get("next")
    if nxt: return redirect(nxt)
    if u.role == "admin":  return redirect(url_for("admin_home"))
    if u.role == "author": return redirect(url_for("author_home"))
    return redirect(url_for("user_home"))

@app.route("/auth/login", methods=["GET","POST"], endpoint="login")
def login():
    if request.method == "POST":
        username = request.form["username"].strip()
        password = request.form["password"]
        remember = bool(request.form.get("remember"))
        u = User.query.filter_by(username=username).first()
        if u and u.check_password(password):
            login_user(u, remember=remember)
            return post_login_redirect(u)
        flash("Invalid username or password", "error")
    return render_template("auth_login.html")

@app.route("/auth/logout", endpoint="logout")
@login_required
def auth_logout():
    logout_user()
    return redirect(url_for("home"))

@app.route("/auth/register", methods=["GET","POST"], endpoint="register")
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
        if User.query.filter_by(username=username).first():
            flash("That username is already taken.", "error")
            return render_template("auth_register.html")
        u = User(username=username, role="user")
        u.set_password(password)
        db.session.add(u); db.session.commit()
        login_user(u)
        flash("Account created. Welcome!", "info")
        return redirect(url_for("user_home"))
    return render_template("auth_register.html")

@app.route("/account", endpoint="user_home")
@login_required
def user_home():
    return render_template("user_home.html")

@app.route("/csv-tools")
def csv_tools():
    return render_template("csv_tools.html")

# ---------------- API ----------------
api = Blueprint("api", __name__, url_prefix="/api/v1")

@api.get("/health")
def api_health():
    return jsonify({"status": "ok"})

# Small chat endpoint used by base.html (left open)
@api.route("/chat", methods=["GET", "POST"])
def api_chat():
    if request.method == "POST":
        data = request.get_json(silent=True) or {}
        msg = (data.get("message") or data.get("q") or "").strip()
        if not msg:
            return jsonify({"reply": "Send JSON like {'message': 'Hello'}"}), 200
        return jsonify({"reply": f"Thanks for your message: {msg}"})
    return jsonify({"ok": True, "usage": "POST JSON {'message': '...'}"})

@api.get("/genres/suggest")
def api_genres_suggest():
    q = (request.args.get("q") or "").strip().lower()
    items = GENRE_SUGGESTIONS
    if q:
        items = [g for g in items if q in g.lower()]
    return jsonify({"items": items[:100]})

@api.get("/authors/suggest")
def api_authors_suggest():
    q = (request.args.get("q") or "").strip().lower()
    items = AUTHOR_SUGGESTIONS
    if q:
        items = [a for a in items if q in a.lower()]
    return jsonify({"items": items[:100]})

# >>> API search & recommendations now require auth (401 JSON if not logged in)
@api.get("/books/search")
@api_auth_required
def api_books_search():
    g1 = (request.args.get("g1") or "").strip()
    g2 = (request.args.get("g2") or "").strip()
    g3 = (request.args.get("g3") or "").strip()
    author_q = (request.args.get("author") or "").strip()
    try:
        limit = max(1, min(200, int(request.args.get("limit", 50))))
    except Exception:
        limit = 50
    result_df = _search_books(g1, g2, g3, author_q, limit)
    rows_ = result_df.to_dict(orient="records")
    return jsonify({
        "query": {"g1": g1, "g2": g2, "g3": g3, "author": author_q, "limit": limit},
        "count": len(rows_),
        "items": rows_
    })

@api.get("/books/<key>")
def api_book_detail(key):
    row = _combined_df()
    row = row[row["_key"] == key]
    if row.empty:
        return jsonify({"error": "not-found"}), 404
    rec = row.iloc[0].to_dict()
    if rec.get("description"):
        rec["description"] = shorten(rec["description"], 1200)
    return jsonify(rec)

@api.get("/books/<key>/comments")
def api_book_comments(key):
    items = (Comment.query.filter_by(book_key=key)
                      .order_by(Comment.id.desc()).limit(200).all())
    rows = [{"name": c.name, "comment": c.comment,
             "created_at": c.created_at.isoformat()} for c in items]
    return jsonify({"book_key": key, "count": len(rows), "items": rows})

@api.post("/books/<key>/comments")
def api_add_comment(key):
    data = request.get_json(silent=True) or {}
    name = (data.get("name") or "Anonymous").strip()[:100]
    body = (data.get("comment") or "").strip()
    if not body:
        return jsonify({"error": "comment-required"}), 400
    if _combined_df()[_combined_df()["_key"] == key].empty:
        return jsonify({"error": "book-not-found"}), 404
    db.session.add(Comment(book_key=key, name=name, comment=body))
    db.session.commit()
    return jsonify({"ok": True})

@api.get("/upcoming")
def api_upcoming():
    subjects = request.args.get("subjects", "fiction,young adult,fantasy,romance").split(",")
    subjects = tuple(s.strip() for s in subjects if s.strip())
    min_items = int(request.args.get("min", 12))

    need_refresh = request.args.get("refresh") == "1"
    cache_ok = (
        _UPCOMING_CACHE["subjects"] == subjects and
        _UPCOMING_CACHE["items"] and
        (datetime.utcnow() - (_UPCOMING_CACHE["built_at"] or datetime.min)).seconds < 3600
    )
    if need_refresh or not cache_ok:
        items = fetch_upcoming_from_google(subjects, min_items=min_items)
        if not items:
            items = _fallback_upcoming_from_df(min_items)
        _UPCOMING_CACHE["subjects"] = subjects
        _UPCOMING_CACHE["items"] = items
        _UPCOMING_CACHE["built_at"] = datetime.utcnow()
    else:
        items = _UPCOMING_CACHE["items"]

    return jsonify({"count": len(items), "items": items})

@api.get("/feedback/summary")
@login_required
def api_feedback_summary():
    if getattr(current_user, "role", None) != "admin":
        return jsonify({"error": "forbidden"}), 403
    fb = load_feedback_df()
    stats = analyze_feedback(fb) if not fb.empty else {"total": 0, "last30": 0, "top_words": [], "counts": []}
    return jsonify(stats)

@api.get("/recs")
@api_auth_required
def api_recommendations():
    source = (request.args.get("source") or "openlibrary").lower().strip()
    limit = max(1, min(24, int(request.args.get("limit", 12))))
    items = []

    def _as_cards(df_like: pd.DataFrame, take=12):
        rows = []
        for r in df_like.head(take).to_dict(orient="records"):
            rows.append({
                "title": r.get("title") or "",
                "author": r.get("author") or "",
                "genres": r.get("genres") or "",
                "release_str": None,
                "cover_url": "",
                "source_url": "",
            })
        return rows

    try:
        if source == "openlibrary":
            subject = (request.args.get("subject") or "fiction").strip().lower().replace(" ", "_")
            try:
                r = requests.get(
                    f"https://openlibrary.org/subjects/{subject}.json",
                    params={"limit": limit},
                    timeout=10,
                )
                if r.ok:
                    data = r.json()
                    for w in (data.get("works") or [])[:limit]:
                        cover_id = w.get("cover_id")
                        cover_url = f"https://covers.openlibrary.org/b/id/{cover_id}-L.jpg" if cover_id else ""
                        items.append({
                            "title": w.get("title") or "",
                            "author": ", ".join([a.get("name","") for a in (w.get("authors") or []) if a.get("name")]),
                            "genres": subject.replace("_"," "),
                            "release_str": None,
                            "cover_url": cover_url,
                            "source_url": f"https://openlibrary.org{w.get('key','')}",
                        })
            except Exception as ex:
                print("[recs/openlibrary] error:", ex)

            if not items:
                big = _combined_df()
                mask = big["genres"].astype(str).str.contains(subject.replace("_"," "), case=False, na=False)
                picks = big[mask].sort_values(["avg_rating","num_ratings"], ascending=[False, False])
                items = _as_cards(picks, take=limit)

        elif source == "nyt":
            apikey = os.getenv("NYT_API_KEY", "")
            lst = (request.args.get("list") or "hardcover-fiction").strip()
            if apikey:
                try:
                    r = requests.get(
                        f"https://api.nytimes.com/svc/books/v3/lists/current/{lst}.json",
                        params={"api-key": apikey},
                        timeout=10,
                    )
                    if r.ok:
                        data = r.json().get("results", {}).get("books", [])[:limit]
                        for b in data:
                            items.append({
                                "title": b.get("title",""),
                                "author": b.get("author",""),
                                "genres": lst.replace("-"," "),
                                "release_str": None,
                                "cover_url": b.get("book_image",""),
                                "source_url": b.get("amazon_product_url","") or "",
                            })
                except Exception as ex:
                    print("[recs/nyt] error:", ex)

            if not items:
                items = _as_cards(_combined_df().sort_values(["avg_rating","num_ratings"], ascending=[False, False]), take=limit)

        elif source == "google":
            items = get_upcoming_default()[:limit]
        else:
            items = _as_cards(_combined_df().sort_values(["avg_rating","num_ratings"], ascending=[False, False]), take=limit)

    except Exception as ex:
        print("[recs] outer error:", ex)
        items = _as_cards(_combined_df().sort_values(["avg_rating","num_ratings"], ascending=[False, False]), take=limit)

    return jsonify({"count": len(items), "items": items})

app.register_blueprint(api)

# ---------------- Lightweight migration & seed ----------------
def _maybe_migrate_add_author_user_id():
    try:
        insp = inspect(db.engine)
        cols = {c['name'] for c in insp.get_columns('authors')}
        if 'user_id' not in cols:
            url = str(db.engine.url)
            if url.startswith("sqlite"):
                db.session.execute(text("ALTER TABLE authors ADD COLUMN user_id INTEGER"))
            else:
                db.session.execute(text("ALTER TABLE authors ADD COLUMN user_id INT NULL UNIQUE"))
            db.session.commit()
            print("[migrate] Added authors.user_id")
    except Exception as ex:
        print("[migrate] WARN:", ex)

def _maybe_seed_admin_from_env():
    u = os.getenv("ADMIN_USERNAME")
    p = os.getenv("ADMIN_PASSWORD")
    if not u or not p:
        return
    if not User.query.filter_by(username=u).first():
        nu = User(username=u, role="admin")
        nu.set_password(p)
        db.session.add(nu); db.session.commit()
        print(f"[seed] Created admin user '{u}' from env.")

# ---------------- Run ----------------
if __name__ == "__main__":
    with app.app_context():
        db.create_all()
        _maybe_migrate_add_author_user_id()
        _maybe_seed_admin_from_env()
    app.run(host="127.0.0.1", port=5000, debug=True)
