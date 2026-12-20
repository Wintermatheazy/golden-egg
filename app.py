#!/usr/bin/env python3
"""班级元旦「捡金蛋」活动网站原型。

Flask + SQLite，单文件。手机优先，红金配色。
运行： .venv/bin/python app.py   （默认 http://0.0.0.0:8000）
环境变量：
  ADMIN_PASSWORD  管理员口令（默认 egg2027，部署前务必修改）
  SECRET_KEY      会话与二维码签名密钥（部署前务必修改为随机长字符串）
  PORT            监听端口（默认 8000）
  BASE_URL        二维码里用的站点地址，如 http://1.2.3.4:8000；不填则按访问地址自动生成
"""
import hashlib
import hmac
import io
import os
import random
import re
import sqlite3
import base64
import zipfile
from datetime import datetime, date

from flask import Flask, request, session, redirect, url_for, abort, g, Response

try:
    import qrcode
except ImportError:  # pragma: no cover
    qrcode = None

try:
    import docx as _docx
except ImportError:  # pragma: no cover
    _docx = None

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "golden_egg.db")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "egg2027")
SECRET_KEY = os.environ.get("SECRET_KEY", "dev-secret-change-me")
BASE_URL = os.environ.get("BASE_URL", "").rstrip("/")
PORT = int(os.environ.get("PORT", "8000"))

TIERS = {
    "normal": {"name": "普通蛋", "points": 1, "emoji": "🥚", "color": "#b7791f"},
    "silver": {"name": "银蛋", "points": 3, "emoji": "🥈", "color": "#6b7280"},
    "gold":   {"name": "金蛋", "points": 5, "emoji": "🏆", "color": "#d97706"},
}
CRIT_RATE = 0.10          # 暴击概率
DEFAULT_QUOTA = 20        # 每码领取名额
DEFAULT_DAILY_LIMIT = 5   # 每人每天上限
DEFAULT_DEADLINE = "2026-12-30 23:59"

# 校园区域（地图页用，坐标为 SVG viewBox 0 0 520 600 内的位置）
# 轮廓照用户提供的高德卫星截图描（上北下南，比例约正方形略高）：
# 北临科创大道、东临墨轩湖大道、西侧学府路；墨轩湖北片上窄下宽、东岸较直，
# 南片更大、东北岸弯曲，两片之间东西向道路；教学楼群在北片湖东岸，
# 图书馆在其南，宿舍分湖西一排与东侧成排，综合馆+田径场在东南角。
# shape: poly(多边形点串) / ellipse(cx,cy,rx,ry)；marker 为金蛋标记中心点；
# map_name 为地图上显示的简称（缺省用 name），fs 为地图字号（缺省 13.5）。
# 顺序即后台下拉与区域面板的顺序。
ZONES = [
    {"key": "north_gate",   "name": "北门",           "shape": "poly", "geo": "328,32 376,32 376,60 328,60", "marker": (352, 46)},
    {"key": "admin_bldg",   "name": "行政办公楼",     "shape": "poly", "geo": "236,60 294,60 294,130 236,130", "marker": (265, 96)},
    {"key": "jingwei",      "name": "经纬楼",         "shape": "poly", "geo": "368,58 472,58 472,150 368,150", "marker": (420, 102)},
    {"key": "minxue",       "name": "敏学楼",         "shape": "poly", "geo": "226,230 284,230 284,308 226,308", "marker": (255, 270)},
    {"key": "boxue",        "name": "博学楼",         "shape": "poly", "geo": "304,230 358,230 358,308 304,308", "marker": (331, 270)},
    {"key": "library",      "name": "图书馆",         "shape": "poly", "geo": "280,336 340,336 340,426 280,426", "marker": (310, 382)},
    {"key": "canteen1",     "name": "1号食堂",        "shape": "poly", "geo": "464,174 508,174 508,226 464,226", "marker": (484, 201), "fs": 10.5, "sub_short": True},
    {"key": "canteen2",     "name": "2号食堂",        "shape": "poly", "geo": "50,148 120,148 120,198 50,198", "marker": (85, 174)},
    {"key": "dorm_west",    "name": "宿舍区（西片）", "map_name": "宿舍西片", "shape": "poly", "geo": "32,256 66,256 66,482 32,482", "marker": (49, 370), "fs": 11, "sub_short": True},
    {"key": "dorm_east",    "name": "宿舍区（东片）", "map_name": "宿舍东片", "shape": "poly", "geo": "370,230 444,230 444,406 370,406", "marker": (407, 318)},
    {"key": "basketball",   "name": "篮球场",         "shape": "poly", "geo": "370,454 464,454 464,490 370,490", "marker": (417, 473)},
    {"key": "gym",          "name": "一号综合馆",     "map_name": "综合馆", "shape": "poly", "geo": "412,494 454,494 454,568 412,568", "marker": (433, 532), "fs": 11, "sub_short": True},
    {"key": "field",        "name": "田径场",         "shape": "ellipse", "geo": (481, 540, 25, 52),  "marker": (481, 540), "fs": 11, "sub_short": True},
    {"key": "lake",         "name": "墨轩湖边",       "shape": "poly",
     "geo": "168,460 214,456 242,464 264,486 294,494 324,482 346,494 350,518 "
            "332,542 300,558 268,584 240,598 188,598 162,570 154,528 158,490",
     "marker": (238, 528)},
    {"key": "shuangchuang", "name": "双创楼",         "shape": "poly", "geo": "370,162 444,162 444,216 370,216", "marker": (407, 190)},
]
ZONE_NAMES = {z["key"]: z["name"] for z in ZONES}
# 旧版本区域键（已部署数据库里可能有）：不在新列表的蛋归入“位置保密/其他”
LEGACY_ZONE_NAMES = {"gate": "校门", "canteen": "食堂", "dorm": "学生宿舍区"}
MAP_W, MAP_H = 520, 600  # 地图 SVG viewBox 尺寸，x/y 坐标百分比按此换算


def parse_map_xy(form):
    """从表单读地图坐标百分比；没点地图/不合法时返回 (None, None)。"""
    try:
        x = float(form.get("x", ""))
        y = float(form.get("y", ""))
    except (TypeError, ValueError):
        return None, None
    if not (0 <= x <= 100 and 0 <= y <= 100):
        return None, None
    return round(x, 1), round(y, 1)

app = Flask(__name__)
app.secret_key = SECRET_KEY


# ---------------- 数据库 ----------------
def db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA journal_mode=WAL")
    return g.db


@app.teardown_appcontext
def close_db(exc):
    conn = g.pop("db", None)
    if conn is not None:
        conn.close()


def init_db():
    conn = sqlite3.connect(DB_PATH)
    conn.executescript(
        """
        CREATE TABLE IF NOT EXISTS players(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT UNIQUE NOT NULL,
            name TEXT NOT NULL,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS eggs(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code_no TEXT UNIQUE NOT NULL,
            tier TEXT NOT NULL,
            points INTEGER NOT NULL,
            quota INTEGER NOT NULL DEFAULT 20,
            claimed INTEGER NOT NULL DEFAULT 0,
            note TEXT DEFAULT '',
            zone TEXT DEFAULT '',
            clue TEXT DEFAULT '',
            x REAL,
            y REAL,
            created_at TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS claims(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            player_id INTEGER NOT NULL,
            egg_id INTEGER NOT NULL,
            points_awarded INTEGER NOT NULL,
            crit INTEGER NOT NULL DEFAULT 0,
            created_at TEXT NOT NULL,
            UNIQUE(player_id, egg_id)
        );
        CREATE TABLE IF NOT EXISTS settings(
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS whitelist(
            student_id TEXT PRIMARY KEY,
            name TEXT NOT NULL
        );
        """
    )
    # 旧库迁移：已部署的 eggs 表没有 zone/clue/x/y 列时自动补上，不丢数据。
    # x/y 为地图坐标百分比（0-100），NULL 表示未钉点、只按区域显示。
    cols = {r[1] for r in conn.execute("PRAGMA table_info(eggs)")}
    for col in ("zone", "clue"):
        if col not in cols:
            conn.execute(f"ALTER TABLE eggs ADD COLUMN {col} TEXT DEFAULT ''")
    for col in ("x", "y"):
        if col not in cols:
            conn.execute(f"ALTER TABLE eggs ADD COLUMN {col} REAL")
    defaults = {
        "activity_open": "1",
        "deadline": DEFAULT_DEADLINE,
        "daily_limit": str(DEFAULT_DAILY_LIMIT),
    }
    for k, v in defaults.items():
        conn.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)", (k, v))
    conn.commit()
    conn.close()


def get_setting(key, default=""):
    row = db().execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row else default


def set_setting(key, value):
    db().execute(
        "INSERT INTO settings(key,value) VALUES(?,?) "
        "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        (key, value),
    )
    db().commit()


# ---------------- 登录白名单 ----------------
# 名单只存数据库（后台导入），绝不写进代码——代码在公开仓库。
# 白名单为空 = 不限制（任何人可登录，避免导入前把自己锁死）；
# 非空时只有学号在名单内且姓名完全一致才能登录。
def whitelist_map():
    return {r["student_id"]: r["name"]
            for r in db().execute("SELECT student_id, name FROM whitelist")}


def parse_whitelist_text(text):
    """解析粘贴的名单，每行“姓名 学号”或“学号 姓名”。
    分隔符可为空格/逗号/制表符。返回 ({学号: 姓名}, [无法识别的行])。"""
    entries, bad = {}, []
    for raw in (text or "").splitlines():
        line = raw.strip()
        if not line:
            continue
        tokens = [t for t in re.split(r"[\s,，;；、]+", line) if t]
        # 学号 = 最长的纯数字串（至少 6 位，避免把序号当学号）
        id_tokens = [t for t in tokens if t.isdigit() and len(t) >= 6]
        name_tokens = [t for t in tokens if not t.isdigit()]
        if len(id_tokens) != 1 or not name_tokens:
            bad.append(line)
            continue
        entries[id_tokens[0]] = name_tokens[0]
    return entries, bad


# ---------------- 二维码 token（HMAC 签名，防伪造） ----------------
def make_token(egg_id: int) -> str:
    sig = hmac.new(SECRET_KEY.encode(), f"egg:{egg_id}".encode(),
                   hashlib.sha256).hexdigest()[:20]
    return f"{egg_id}.{sig}"


def parse_token(token: str):
    try:
        egg_id_s, sig = token.split(".", 1)
        egg_id = int(egg_id_s)
    except (ValueError, AttributeError):
        return None
    expected = hmac.new(SECRET_KEY.encode(), f"egg:{egg_id}".encode(),
                        hashlib.sha256).hexdigest()[:20]
    if not hmac.compare_digest(sig, expected):
        return None
    return egg_id


def egg_url(egg_id: int) -> str:
    base = BASE_URL or request.host_url.rstrip("/")
    return f"{base}/egg/{make_token(egg_id)}"


def qr_data_uri(text: str) -> str:
    if qrcode is None:
        return ""
    img = qrcode.make(text)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()


def egg_zone_name(egg) -> str:
    """蛋的区域显示名：新区域用全名，旧区域/未指定归入位置保密。"""
    if egg["zone"] in ZONE_NAMES:
        return ZONE_NAMES[egg["zone"]]
    if egg["zone"] in LEGACY_ZONE_NAMES:
        return f"位置保密/其他（旧区域：{LEGACY_ZONE_NAMES[egg['zone']]}）"
    return "未指定（位置保密）"


def eggs_for_export(zone_param):
    """按导出筛选取蛋：all=全部，none=未指定/旧区域，其余为区域 key。
    返回 (eggs, 显示名)。不认识的 zone 按全部处理。"""
    conn = db()
    if zone_param in ZONE_NAMES:
        eggs = conn.execute("SELECT * FROM eggs WHERE zone=? ORDER BY id",
                            (zone_param,)).fetchall()
        return eggs, ZONE_NAMES[zone_param]
    if zone_param == "none":
        keys = ",".join("?" * len(ZONE_NAMES))
        eggs = conn.execute(
            f"SELECT * FROM eggs WHERE zone NOT IN ({keys}) ORDER BY id",
            tuple(ZONE_NAMES)).fetchall()
        return eggs, "未指定（位置保密）"
    eggs = conn.execute("SELECT * FROM eggs ORDER BY id").fetchall()
    return eggs, "全部区域"


# ---------------- 工具 ----------------
def now_str():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def current_player():
    pid = session.get("player_id")
    if not pid:
        return None
    return db().execute("SELECT * FROM players WHERE id=?", (pid,)).fetchone()


def player_stats(player_id):
    row = db().execute(
        "SELECT COUNT(*) AS n, COALESCE(SUM(points_awarded),0) AS pts "
        "FROM claims WHERE player_id=?", (player_id,)).fetchone()
    return row["n"], row["pts"]


def leaderboard():
    rows = db().execute(
        """
        SELECT p.id, p.student_id, p.name,
               COUNT(c.id) AS eggs, COALESCE(SUM(c.points_awarded),0) AS pts
        FROM players p LEFT JOIN claims c ON c.player_id = p.id
        GROUP BY p.id
        ORDER BY pts DESC, eggs DESC, p.id ASC
        """).fetchall()
    return rows


def recent_feed(limit=20):
    return db().execute(
        """
        SELECT p.name, e.tier, c.points_awarded, c.crit, c.created_at
        FROM claims c
        JOIN players p ON p.id = c.player_id
        JOIN eggs e ON e.id = c.egg_id
        ORDER BY c.id DESC LIMIT ?
        """, (limit,)).fetchall()


def esc(s):
    return (str(s).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


# ---------------- 页面骨架（红金喜庆、手机优先） ----------------
CSS = """
*{box-sizing:border-box}
html{scroll-behavior:smooth}
body{margin:0;min-height:100vh;color:#f2e9d8;
font-family:-apple-system,BlinkMacSystemFont,'Helvetica Neue','PingFang SC','Microsoft YaHei',sans-serif;
background:
 radial-gradient(ellipse 80% 42% at 50% -8%,rgba(160,42,42,.34),transparent 62%),
 radial-gradient(ellipse 60% 34% at 50% 112%,rgba(120,26,26,.26),transparent 65%),
 linear-gradient(180deg,#1c0809 0%,#240b0c 46%,#180607 100%);
background-attachment:fixed;-webkit-font-smoothing:antialiased}
.wrap{max-width:560px;margin:0 auto;padding:8px 20px 104px;position:relative;z-index:2}
.wrap>*{animation:riseIn .6s cubic-bezier(.22,.8,.3,1) both}
.wrap>*:nth-child(2){animation-delay:.07s}.wrap>*:nth-child(3){animation-delay:.14s}
.wrap>*:nth-child(4){animation-delay:.21s}.wrap>*:nth-child(5){animation-delay:.28s}
@keyframes riseIn{from{opacity:0;transform:translateY(14px)}to{opacity:1;transform:none}}
.eyebrow{font-size:11px;letter-spacing:.42em;text-transform:uppercase;color:#c9a45c;
text-align:center;font-weight:600}
h1{font-size:24px;font-weight:600;letter-spacing:.14em;text-align:center;
margin:26px 0 6px;color:#f6eeda}
.sub{text-align:center;color:#a89a83;font-size:13px;letter-spacing:.08em;margin-bottom:16px}
.hairline{width:44px;height:1px;margin:14px auto;
background:linear-gradient(90deg,transparent,#c9a45c,transparent)}
/* ---- 首页头图 ---- */
.hero{position:relative;text-align:center;padding:34px 0 6px}
.hero-title{font-size:40px;font-weight:600;letter-spacing:.22em;text-indent:.22em;
margin:16px 0 8px;line-height:1.2;color:#f6eeda}
.hero-title .gold{color:#d8b36a}
.hero-sub{color:#a89a83;font-size:13px;letter-spacing:.34em;text-indent:.34em;margin:0}
.hero-meta{display:inline-block;margin-top:20px;padding:6px 18px;
border:1px solid rgba(201,164,92,.4);border-radius:999px;color:#d8c49a;
font-size:12px;letter-spacing:.12em;background:rgba(255,255,255,.03)}
.hero-egg{position:relative;width:150px;margin:26px auto 4px}
.hero-egg .egg-svg{width:100%;display:block;animation:breathe 4.6s ease-in-out infinite;
filter:drop-shadow(0 18px 34px rgba(0,0,0,.55)) drop-shadow(0 0 44px rgba(216,179,106,.28))}
.hero-egg::after{content:'';position:absolute;left:22%;right:22%;bottom:-12px;height:12px;border-radius:50%;
background:radial-gradient(ellipse,rgba(0,0,0,.55),transparent 70%);animation:shadowPulse 4.6s ease-in-out infinite}
@keyframes breathe{0%,100%{transform:translateY(0)}50%{transform:translateY(-9px)}}
@keyframes shadowPulse{0%,100%{transform:scaleX(1);opacity:.85}50%{transform:scaleX(.74);opacity:.45}}
/* ---- 金色微粒 ---- */
.dust{position:fixed;inset:0;pointer-events:none;overflow:hidden;z-index:1}
.dust i{position:absolute;top:-8px;border-radius:50%;
background:radial-gradient(circle,#e8cf96,rgba(201,164,92,0) 70%);
animation:dustFall linear infinite}
@keyframes dustFall{0%{transform:translate3d(0,-3vh,0)}100%{transform:translate3d(var(--drift,20px),104vh,0)}}
/* ---- 卡片与按钮：深色玻璃拟态 ---- */
.card{position:relative;background:rgba(255,248,235,.045);color:#f2e9d8;border-radius:20px;
padding:22px 20px;margin:16px 0;border:1px solid rgba(201,164,92,.22);
box-shadow:0 18px 40px rgba(0,0,0,.38);backdrop-filter:blur(10px)}
.card h2{margin:0 0 14px;font-size:15px;font-weight:600;letter-spacing:.24em;color:#e6d5ae;
display:flex;align-items:center;gap:12px}
.card h2::after{content:'';flex:1;height:1px;
background:linear-gradient(90deg,rgba(201,164,92,.45),transparent)}
label{display:block;font-size:13px;color:#a89a83;letter-spacing:.06em;margin-top:8px}
input,select,textarea{width:100%;padding:13px 14px;border:1px solid rgba(201,164,92,.3);border-radius:12px;
font-size:16px;margin:7px 0;background:rgba(0,0,0,.28);color:#f6eeda;outline:none;
transition:border-color .2s,box-shadow .2s}
input::placeholder{color:#7d705c}
input:focus,select:focus{border-color:rgba(216,179,106,.75);
box-shadow:0 0 0 3px rgba(201,164,92,.16)}
select option{color:#222}
.btn{display:block;width:100%;padding:14px;border:1px solid rgba(216,179,106,.85);border-radius:999px;
font-size:15px;font-weight:600;letter-spacing:.28em;text-indent:.28em;
background:linear-gradient(180deg,#dcb96f,#c9a45c);color:#2a1408;cursor:pointer;text-align:center;
text-decoration:none;margin:12px 0;transition:transform .12s,filter .2s,background .2s}
.btn:hover{filter:brightness(1.07)}
.btn:active{transform:scale(.985)}
.btn.gray{background:transparent;color:#d8c49a;border-color:rgba(201,164,92,.45)}
.btn.gray:hover{background:rgba(201,164,92,.08)}
table{width:100%;border-collapse:collapse;font-size:15px}
td,th{padding:11px 6px;border-bottom:1px solid rgba(201,164,92,.14);text-align:left;
color:#e9dec9;font-weight:400}
th{color:#a89a83;font-size:12px;letter-spacing:.18em}
tr:last-child td{border-bottom:0}
tr.me td{color:#f0d9a0;font-weight:600}
.feed{font-size:14px;line-height:1.6;color:#cbbd9f}
.feed div{padding:8px 2px;border-bottom:1px solid rgba(201,164,92,.1)}
.feed div:last-child{border-bottom:0}
.big{font-size:40px;text-align:center;margin:8px 0;font-weight:600;letter-spacing:.04em;color:#f6eeda}
.center{text-align:center}.muted{color:#a89a83;font-size:13px;letter-spacing:.04em}
.badge{display:inline-block;border:1px solid rgba(216,179,106,.6);color:#e8cf96;
border-radius:999px;padding:1px 10px;font-size:12px;letter-spacing:.1em}
/* ---- 底部导航 ---- */
.nav{position:fixed;left:0;right:0;bottom:0;z-index:9;display:flex;
background:rgba(22,7,8,.82);backdrop-filter:blur(14px);
border-top:1px solid rgba(201,164,92,.22);padding-bottom:env(safe-area-inset-bottom)}
.nav a{flex:1;text-align:center;color:#a89a83;text-decoration:none;padding:9px 0 10px;
font-size:12px;letter-spacing:.24em;text-indent:.24em;
display:flex;flex-direction:column;align-items:center;gap:3px;transition:color .2s}
.nav a:active{color:#e8cf96}
.nav svg{width:21px;height:21px}
/* ---- 成功页光晕与金屑 ---- */
.confetti{position:fixed;inset:0;pointer-events:none;overflow:hidden;z-index:20}
.confetti i{position:absolute;top:-12px;width:3px;height:11px;border-radius:2px;opacity:.9;
animation:fall 3.2s linear forwards}
@keyframes fall{to{transform:translateY(108vh) rotate(540deg)}}
@keyframes pop{0%{transform:scale(.6);opacity:0}60%{transform:scale(1.06)}100%{transform:scale(1);opacity:1}}
.pop{animation:pop .7s cubic-bezier(.22,.9,.3,1.15)}
.egg-stage{position:relative;width:176px;height:176px;margin:10px auto}
.halo{position:absolute;inset:-8px;border-radius:50%;
background:radial-gradient(circle,rgba(216,179,106,.34) 0%,rgba(216,179,106,.12) 46%,transparent 68%);
animation:haloPulse 2.6s ease-in-out infinite}
.halo::after{content:'';position:absolute;inset:16px;border-radius:50%;
border:1px solid rgba(216,179,106,.4)}
@keyframes haloPulse{0%,100%{transform:scale(1);opacity:.85}50%{transform:scale(1.09);opacity:1}}
.egg-stage .egg-svg{position:relative;width:100%;height:100%;
filter:drop-shadow(0 0 34px rgba(216,179,106,.5));animation:breathe 4.2s ease-in-out infinite}
.egg-stage.crit{width:196px;height:196px}
.egg-stage.crit .halo{background:radial-gradient(circle,rgba(232,207,150,.5) 0%,rgba(216,179,106,.18) 48%,transparent 70%);
animation-duration:1.5s}
.score-pop{font-size:36px;font-weight:600;letter-spacing:.06em;color:#e8cf96;margin:8px 0 2px;
animation:pop .7s .12s cubic-bezier(.22,.9,.3,1.15) both}
.crit-banner{display:inline-block;font-size:14px;font-weight:600;letter-spacing:.34em;text-indent:.34em;
margin:10px 0 2px;color:#f0d9a0;border-top:1px solid rgba(216,179,106,.65);
border-bottom:1px solid rgba(216,179,106,.65);padding:8px 22px;animation:pop .6s both}
.remain-bar{height:3px;border-radius:999px;background:rgba(201,164,92,.2);overflow:hidden;margin:16px 8px 8px}
.remain-bar i{display:block;height:100%;border-radius:999px;
background:linear-gradient(90deg,#a8843f,#e8cf96);transition:width .9s ease}
/* ---- 排行榜：简约列表 ---- */
.rank-row{display:flex;align-items:center;gap:14px;padding:13px 2px;
border-bottom:1px solid rgba(201,164,92,.14)}
.rank-row:last-child{border-bottom:0}
.rank-no{width:30px;height:30px;flex:none;border-radius:50%;display:flex;align-items:center;
justify-content:center;font-size:13px;color:#a89a83;border:1px solid rgba(201,164,92,.28)}
.rank-row.top1 .rank-no{background:linear-gradient(160deg,#ecd29a,#c9a45c);color:#2a1408;border:0;font-weight:700}
.rank-row.top2 .rank-no{background:linear-gradient(160deg,#e8e8ea,#a9adb5);color:#26262a;border:0;font-weight:700}
.rank-row.top3 .rank-no{background:linear-gradient(160deg,#e0aa7e,#b0713e);color:#2a1408;border:0;font-weight:700}
.rank-name{flex:1;min-width:0;font-size:16px;color:#f2e9d8;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.rank-row.me .rank-name{color:#f0d9a0;font-weight:600}
.rank-meta{font-size:13px;color:#a89a83;letter-spacing:.04em}
.rank-pts{font-size:17px;font-weight:600;color:#e8cf96;min-width:64px;text-align:right}
.rank-pts small{font-size:12px;color:#a89a83;font-weight:400}
.medal-note{font-size:12px;color:#7d705c;letter-spacing:.14em;margin-top:10px}
/* ---- 校园地图 ---- */
.map-wrap{margin:16px 0;border:1px solid rgba(201,164,92,.22);border-radius:20px;
background:rgba(255,248,235,.03);padding:10px 6px 2px;box-shadow:0 18px 40px rgba(0,0,0,.38)}
.campus-map{width:100%;height:auto;display:block}
.campus-map .zone{cursor:pointer}
.campus-map .zone-shape{fill:rgba(201,164,92,.07);stroke:rgba(201,164,92,.5);stroke-width:1.1;
transition:fill .25s,stroke .25s}
.campus-map .zone:hover .zone-shape,.campus-map .zone.active .zone-shape{
fill:rgba(201,164,92,.18);stroke:#d8b36a}
.campus-map .zone-name{fill:#e6d5ae;font-size:14px;letter-spacing:2px;text-anchor:middle;
pointer-events:none}
.campus-map .zone-sub{fill:#a89a83;font-size:10.5px;letter-spacing:1px;text-anchor:middle;
pointer-events:none}
.campus-map .road{stroke:rgba(201,164,92,.2);stroke-width:5;stroke-linecap:round;fill:none}
.campus-map .road-line{stroke:rgba(216,179,106,.35);stroke-width:1;stroke-dasharray:5 5;fill:none}
.campus-map .lake-shape{fill:rgba(96,128,150,.22);stroke:rgba(150,180,200,.45)}
.campus-map .marker-egg{fill:url(#markerEgg);stroke:rgba(216,179,106,.8);stroke-width:.8;
filter:drop-shadow(0 0 7px rgba(216,179,106,.65))}
.campus-map .marker-badge{fill:#c9a45c}
.campus-map .marker-num{fill:#2a1408;font-size:10.5px;font-weight:700;text-anchor:middle;
pointer-events:none}
.campus-map .zone.exhausted .marker-egg{fill:#5c5347;stroke:rgba(168,154,131,.5);filter:none}
.campus-map .zone.exhausted .marker-badge{fill:#5c5347}
.campus-map .zone.exhausted .marker-num{fill:#a89a83}
.campus-map .zone.empty .zone-shape{stroke:rgba(201,164,92,.28);fill:rgba(201,164,92,.03)}
.campus-map .egg-pin{cursor:pointer}
.campus-map .egg-pin .pin-halo{fill:rgba(216,179,106,.16);stroke:rgba(216,179,106,.75);
stroke-width:1.2;transition:fill .2s}
.campus-map .egg-pin:hover .pin-halo,.campus-map .egg-pin.active .pin-halo{
fill:rgba(216,179,106,.38);stroke:#f0d9a0}
.campus-map .egg-pin .pin-egg{stroke:rgba(42,20,8,.55);stroke-width:5;
filter:drop-shadow(0 0 5px rgba(216,179,106,.8))}
.campus-map .egg-pin.exhausted .pin-halo{fill:rgba(120,110,95,.12);stroke:rgba(168,154,131,.5)}
.campus-map .egg-pin.exhausted .pin-egg{fill:#5c5347;filter:none}
.map-picker{max-width:340px;margin:10px auto}
.map-picker .campus-map{cursor:crosshair;touch-action:manipulation;
-webkit-tap-highlight-color:transparent}
.map-picker .zone{cursor:crosshair}
.picker-status{text-align:center;color:#cbbd9f;font-size:13px;margin:8px 0 2px;letter-spacing:.04em}
.picker-clear{display:block;margin:6px auto 2px;background:none;border:1px solid rgba(201,164,92,.4);
color:#e8cf96;border-radius:999px;padding:6px 18px;font-size:13px;cursor:pointer}
.map-note{text-align:center;color:#7d705c;font-size:12px;letter-spacing:.14em;margin:4px 0 12px}
.zone-panel{display:none}
.zone-panel.show{display:block;animation:riseIn .45s cubic-bezier(.22,.8,.3,1) both}
.zone-egg{display:flex;align-items:center;gap:12px;padding:11px 2px;
border-bottom:1px solid rgba(201,164,92,.14)}
.zone-egg:last-child{border-bottom:0}
.zone-egg .tier-name{font-size:15px;color:#f2e9d8;min-width:52px}
.zone-egg .clue{flex:1;color:#cbbd9f;font-size:13.5px;line-height:1.5}
.zone-egg .left{font-size:13px;color:#e8cf96;white-space:nowrap}
.zone-egg.done{opacity:.45}
.zone-egg.done .left{color:#a89a83}
.map-entry{display:flex;align-items:center;gap:14px;text-decoration:none;color:#f2e9d8}
.map-entry .pin{flex:none;width:40px;height:40px;border-radius:50%;
border:1px solid rgba(216,179,106,.55);display:flex;align-items:center;justify-content:center;
color:#e8cf96}
.map-entry .pin svg{width:19px;height:19px}
.map-entry b{display:block;font-size:15.5px;font-weight:600;letter-spacing:.12em}
.map-entry span{display:block;font-size:12.5px;color:#a89a83;margin-top:3px;letter-spacing:.04em}
.map-entry .arrow{margin-left:auto;color:#c9a45c;font-size:18px}
@media (prefers-reduced-motion:reduce){
 .dust,.confetti{display:none}
 *{animation-duration:.01s !important;animation-iteration-count:1 !important}
}
"""


# ---------------- SVG 视觉元素（纯手绘，无外部资源） ----------------
_EGG_COLORS = {
    "normal": ("#f7ead2", "#e3c491", "#b98d4e"),
    "silver": ("#f4f4f6", "#c9ccd2", "#8b9099"),
    "gold":   ("#f9ecc8", "#e3c078", "#b98d4e"),
}


def egg_svg(tier="gold", cracked=False):
    """极简金蛋：细腻渐变蛋体 + 一道细金线环 + 柔光高光。"""
    c1, c2, c3 = _EGG_COLORS.get(tier, _EGG_COLORS["gold"])
    gid = f"eggGrad-{tier}"
    crack = ""
    if cracked:
        crack = ('<path d="M16 64 L31 55 L43 66 L55 53 L67 65 L79 56 L86 62" '
                 'fill="none" stroke="#8a6428" stroke-width="1.6" '
                 'stroke-linejoin="round" stroke-linecap="round" opacity=".85"/>')
    return f"""<svg class="egg-svg" viewBox="0 0 100 104" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">
<defs><radialGradient id="{gid}" cx="38%" cy="24%" r="88%">
<stop offset="0%" stop-color="{c1}"/><stop offset="55%" stop-color="{c2}"/>
<stop offset="100%" stop-color="{c3}"/></radialGradient></defs>
<path d="M50 4 C69 4 87 37 87 62 C87 85 70 99 50 99 C30 99 13 85 13 62 C13 37 31 4 50 4 Z"
 fill="{c2}"/>
<path d="M50 4 C69 4 87 37 87 62 C87 85 70 99 50 99 C30 99 13 85 13 62 C13 37 31 4 50 4 Z"
 fill="url(#{gid})"/>
<path d="M14.6 58 Q50 68 85.4 58" fill="none" stroke="#fff6de" stroke-width="1.1" opacity=".65"/>
<ellipse cx="36" cy="29" rx="8" ry="14" fill="#ffffff" opacity=".38" transform="rotate(-16 36 29)"/>
{crack}</svg>"""




_NAV_ICONS = {
    "home": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 11 12 3l9 8"/><path d="M5 10v10h14V10"/><path d="M10 20v-6h4v6"/></svg>',
    "trophy": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M7 4h10v5a5 5 0 0 1-10 0z"/><path d="M7 5H4a3 3 0 0 0 3 4M17 5h3a3 3 0 0 1-3 4"/><path d="M12 14v3M8 21h8M10 17h4l.6 4H9.4z"/></svg>',
    "egg": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3c3.4 0 6.5 5.2 6.5 10a6.5 6.5 0 1 1-13 0C5.5 8.2 8.6 3 12 3z"/></svg>',
    "map": '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 21s-6.5-5.4-6.5-10.2A6.5 6.5 0 0 1 12 4a6.5 6.5 0 0 1 6.5 6.8C18.5 15.6 12 21 12 21z"/><circle cx="12" cy="10.6" r="2.3"/></svg>',
}

_DUST_JS = """<script>
(function(){var box=document.createElement('div');box.className='dust';
for(var i=0;i<30;i++){var f=document.createElement('i');var sz=3+Math.random()*5;
f.style.width=f.style.height=sz.toFixed(1)+'px';f.style.left=(Math.random()*100)+'%';
f.style.opacity=(0.25+Math.random()*0.5).toFixed(2);
f.style.setProperty('--drift',(Math.random()*90-45).toFixed(0)+'px');
f.style.animationDuration=(11+Math.random()*10).toFixed(1)+'s';
f.style.animationDelay=(-Math.random()*16).toFixed(1)+'s';box.appendChild(f);}
document.body.appendChild(box);})();
</script>"""


def page(title, body, player=None):
    nav = (f'<div class="nav"><a href="/">{_NAV_ICONS["home"]}首页</a>'
           f'<a href="/map">{_NAV_ICONS["map"]}地图</a>'
           f'<a href="/#board">{_NAV_ICONS["trophy"]}排行榜</a>'
           f'<a href="/me">{_NAV_ICONS["egg"]}我的</a></div>')
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{esc(title)}</title><style>{CSS}</style></head>
<body><div class="wrap">{body}</div>{nav}{_DUST_JS}</body></html>"""


def confetti_html(count=90):
    colors = ["#c9a45c", "#e8cf96", "#a8843f", "#f2e3ba"]
    pieces = "".join(
        f'<i style="left:{random.randint(0,100)}%;background:{random.choice(colors)};'
        f'animation-delay:{random.uniform(0,0.8):.2f}s"></i>' for _ in range(count))
    return f'<div class="confetti">{pieces}</div>'


# ---------------- 玩家路由 ----------------
@app.route("/")
def index():
    player = current_player()
    board = leaderboard()
    feed = recent_feed()
    deadline = get_setting("deadline", DEFAULT_DEADLINE)
    is_open = get_setting("activity_open", "1") == "1"

    body = f"""<div class="hero">
    <div class="eyebrow">New Year Egg Hunt</div>
    <div class="hero-title">元旦<span class="gold">捡金蛋</span></div>
    <div class="hero-sub">全 班 一 起 找 蛋</div>
    <div class="hero-egg">{egg_svg('gold')}</div>
    <div><span class="hero-meta">{'活动进行中' if is_open else '活动暂未开放'}
    · 统计截止 {esc(deadline)}</span></div></div>"""

    body += f"""<div class="card"><a class="map-entry" href="/map">
    <span class="pin">{_NAV_ICONS['map']}</span>
    <span><b>校园藏蛋地图</b><span>看看每个区域还剩多少蛋，照着线索去现场找二维码</span></span>
    <span class="arrow">›</span></a></div>"""

    if player:
        n, pts = player_stats(player["id"])
        body += f"""<div class="card center"><div class="muted">你好，{esc(player['name'])}</div>
        <div class="big" style="font-size:34px">{n} 个蛋 · {pts} 分</div>
        <div class="muted">找到藏起来的二维码，扫一扫即可捡蛋</div>
        <a class="btn gray" href="/logout">退出登录</a></div>"""
    else:
        wl_on = bool(whitelist_map())
        name_hint = "姓名（必填，需与活动名单一致）" if wl_on else "姓名（首次登录填写，之后可不填）"
        login_hint = ("本活动仅限名单内同学参加，请填学号和姓名登录。" if wl_on
                      else "首次用学号+姓名自动注册，之后只填学号即可。")
        body += f"""<div class="card"><h2>登录</h2>
        <form method="post" action="/login">
        <input name="student_id" placeholder="学号" required inputmode="numeric">
        <input name="name" placeholder="{name_hint}">
        <button class="btn">登录 / 注册</button></form>
        <div class="muted">{login_hint}</div></div>"""

    medals = ["🥇", "🥈", "🥉"]
    if board:
        rows = ""
        for i, r in enumerate(board):
            top = f" top{i + 1}" if i < 3 else ""
            me = " me" if player and r["id"] == player["id"] else ""
            medal = medals[i] if i < 3 else ""
            rows += (f'<div class="rank-row{top}{me}"><div class="rank-no">{i + 1}</div>'
                     f'<div class="rank-name">{esc(r["name"])}'
                     f'<span style="display:none">{medal}</span></div>'
                     f'<div class="rank-meta">{r["eggs"]} 个蛋</div>'
                     f'<div class="rank-pts">{r["pts"]}<small> 分</small></div></div>')
        board_html = rows
    else:
        board_html = '<div class="muted">还没有人捡到蛋，快去找第一个。</div>'
    body += (f'<div class="card" id="board"><h2>排行榜</h2>'
             f'{board_html}</div>')

    feed_html = ""
    for f in feed:
        tier = TIERS[f["tier"]]
        crit = ' <span class="badge">暴击双倍</span>' if f["crit"] else ""
        feed_html += (f"<div>{esc(f['name'])} 捡到了{tier['name']} "
                      f"+{f['points_awarded']}分{crit} "
                      f"<span class='muted'>{esc(f['created_at'][5:16])}</span></div>")
    body += (f'<div class="card"><h2>实时动态</h2><div class="feed">'
             f'{feed_html or "暂无动态"}</div></div>')
    return page("元旦捡金蛋", body, player)


@app.route("/login", methods=["POST"])
def login():
    student_id = request.form.get("student_id", "").strip()
    name = request.form.get("name", "").strip()
    if not student_id:
        return page("登录", '<div class="card center">请填写学号。<a href="/">返回</a></div>')
    conn = db()
    wl = whitelist_map()
    if wl and wl.get(student_id) != name:
        return page("登录", '<div class="card center">不在活动名单内，请核对学号和姓名。'
                            '<a href="/">返回</a></div>')
    player = conn.execute("SELECT * FROM players WHERE student_id=?",
                          (student_id,)).fetchone()
    if player is None:
        if not name:
            return page("登录", '<div class="card center">第一次来请把姓名也填上哦。'
                                '<a href="/">返回</a></div>')
        cur = conn.execute(
            "INSERT INTO players(student_id,name,created_at) VALUES(?,?,?)",
            (student_id, name, now_str()))
        conn.commit()
        pid = cur.lastrowid
    else:
        pid = player["id"]
        if wl and player["name"] != wl[student_id]:
            conn.execute("UPDATE players SET name=? WHERE id=?",
                         (wl[student_id], pid))
            conn.commit()
    session["player_id"] = pid
    nxt = session.pop("next_url", None)
    return redirect(nxt or url_for("index"))


@app.route("/logout")
def logout():
    session.pop("player_id", None)
    return redirect(url_for("index"))


@app.route("/egg/<token>")
def claim_egg(token):
    egg_id = parse_token(token)
    if egg_id is None:
        abort(404)
    conn = db()
    egg = conn.execute("SELECT * FROM eggs WHERE id=?", (egg_id,)).fetchone()
    if egg is None:
        abort(404)
    tier = TIERS[egg["tier"]]
    player = current_player()
    if not player:
        session["next_url"] = request.path
        body = f"""<div class="eyebrow" style="margin-top:30px">You Found An Egg</div>
        <h1>发现一个{tier['name']}</h1><div class="hairline"></div>
        <div class="card center"><div class="egg-stage pop"><div class="halo"></div>{egg_svg(egg["tier"])}</div>
        <p class="muted">登录后即可捡走 · {tier['points']} 分</p>
        <form method="post" action="/login">
        <input name="student_id" placeholder="学号" required inputmode="numeric">
        <input name="name" placeholder="{'姓名（必填，需与活动名单一致）' if whitelist_map() else '姓名（首次登录填写）'}">
        <button class="btn">登录并捡蛋</button></form></div>"""
        return page("捡金蛋", body)

    # 活动开关与截止
    deadline = get_setting("deadline", DEFAULT_DEADLINE)
    if get_setting("activity_open", "1") != "1" or now_str()[:16] > deadline:
        return page("捡金蛋", f"""<div class="eyebrow" style="margin-top:30px">New Year Egg Hunt</div>
            <h1>元旦捡金蛋</h1><div class="hairline"></div><div class="card center">
            <p>活动尚未开始或已经截止。</p>
            <a class="btn" href="/">看排行榜</a></div>""", player)

    # 领取逻辑（事务内判断，防并发超抢）
    msg = None
    success = False
    crit = False
    awarded = 0
    try:
        conn.execute("BEGIN IMMEDIATE")
        egg = conn.execute("SELECT * FROM eggs WHERE id=?", (egg_id,)).fetchone()
        already = conn.execute(
            "SELECT 1 FROM claims WHERE player_id=? AND egg_id=?",
            (player["id"], egg_id)).fetchone()
        daily_limit = int(get_setting("daily_limit", str(DEFAULT_DAILY_LIMIT)))
        today_n = conn.execute(
            "SELECT COUNT(*) AS n FROM claims WHERE player_id=? AND date(created_at)=date('now','localtime')",
            (player["id"],)).fetchone()["n"]
        if already:
            msg = "这个蛋你已经捡过啦，去找下一个吧！"
        elif egg["claimed"] >= egg["quota"]:
            msg = "来晚一步，这个蛋的名额已经被抢完啦！"
        elif today_n >= daily_limit:
            msg = f"今天已经捡了 {today_n} 个，达到每日上限（{daily_limit} 个），明天再来！"
        else:
            crit = random.random() < CRIT_RATE
            awarded = egg["points"] * (2 if crit else 1)
            conn.execute(
                "INSERT INTO claims(player_id,egg_id,points_awarded,crit,created_at) "
                "VALUES(?,?,?,?,?)",
                (player["id"], egg_id, awarded, 1 if crit else 0, now_str()))
            conn.execute("UPDATE eggs SET claimed=claimed+1 WHERE id=?", (egg_id,))
            success = True
        conn.commit()
    except Exception:
        conn.rollback()
        raise

    egg = conn.execute("SELECT * FROM eggs WHERE id=?", (egg_id,)).fetchone()
    remaining = egg["quota"] - egg["claimed"]
    n, pts = player_stats(player["id"])

    if success:
        pct = round(remaining / egg["quota"] * 100) if egg["quota"] else 0
        if crit:
            crit_html = '<div class="crit-banner">暴击 · 双倍积分</div>'
            title = f"暴击捡到{tier['name']}"
            stage_cls = "egg-stage crit pop"
            confetti = confetti_html(70)
        else:
            crit_html = ""
            title = f"捡到{tier['name']}"
            stage_cls = "egg-stage pop"
            confetti = confetti_html(40)
        body = f"""{confetti}<div class="eyebrow" style="margin-top:30px">Egg Collected</div>
        <h1>{title}</h1><div class="hairline"></div>
        <div class="card center"><div class="{stage_cls}"><div class="halo"></div>{egg_svg(egg["tier"], cracked=True)}</div>
        {crit_html}<div class="score-pop">+{awarded} 分</div>
        <div class="remain-bar"><i style="width:{pct}%"></i></div>
        <p class="muted">这个蛋还剩 {remaining}/{egg['quota']} 个名额</p>
        <p>你现在共 {n} 个蛋 · {pts} 分</p>
        <a class="btn" href="/">看排行榜</a><a class="btn gray" href="/me">我的战绩</a></div>"""
    else:
        body = f"""<div class="eyebrow" style="margin-top:30px">New Year Egg Hunt</div>
        <h1>元旦捡金蛋</h1><div class="hairline"></div><div class="card center">
        <div style="width:96px;margin:2px auto;opacity:.55;filter:grayscale(.5)">{egg_svg(egg["tier"])}</div><p>{esc(msg)}</p>
        <p class="muted">这个蛋还剩 {remaining}/{egg['quota']} 个名额</p>
        <a class="btn" href="/">看排行榜</a></div>"""
    return page("捡金蛋", body, player)


@app.route("/me")
def me():
    player = current_player()
    if not player:
        return redirect(url_for("index"))
    board = leaderboard()
    rank = next((i + 1 for i, r in enumerate(board) if r["id"] == player["id"]), "-")
    n, pts = player_stats(player["id"])
    gap_html = ""
    if isinstance(rank, int) and rank > 1:
        above = board[rank - 2]
        gap_html = f"<p>离上一名（{esc(above['name'])}）还差 {above['pts'] - pts} 分，加油！</p>"
    elif rank == 1 and board:
        gap_html = "<p>你现在是第一名，守住它。</p>"
    claims = db().execute(
        """SELECT e.tier, e.code_no, c.points_awarded, c.crit, c.created_at
           FROM claims c JOIN eggs e ON e.id=c.egg_id
           WHERE c.player_id=? ORDER BY c.id DESC""", (player["id"],)).fetchall()
    rows = "".join(
        f"<tr><td>{TIERS[c['tier']]['name']}</td>"
        f"<td>+{c['points_awarded']}分{' · 暴击' if c['crit'] else ''}</td>"
        f"<td class='muted'>{esc(c['created_at'][5:16])}</td></tr>" for c in claims)
    body = f"""<div class="eyebrow" style="margin-top:30px">My Collection</div>
    <h1>我的战绩</h1><div class="hairline"></div><div class="card center">
    <div style="width:84px;margin:0 auto">{egg_svg('gold')}</div>
    <div class="big">{pts} 分</div><p>{esc(player['name'])} · 共 {n} 个蛋 · 第 {rank} 名</p>
    {gap_html}</div>
    <div class="card"><h2>我捡到的蛋</h2><table>{rows or '<tr><td class=muted>还没捡到蛋，快去找二维码！</td></tr>'}</table></div>"""
    return page("我的战绩", body, player)


# ---------------- 校园地图 ----------------
def _zone_shape_svg(zone, state="has"):
    # 关键样式同时写内联属性，不只靠 CSS，兼容各种手机浏览器内核
    g = zone["geo"]
    cls = "zone-shape lake-shape" if zone["key"] == "lake" else "zone-shape"
    if zone["key"] == "lake":
        fill, stroke = "rgba(96,128,150,0.22)", "rgba(150,180,200,0.45)"
    elif state == "empty":
        fill, stroke = "rgba(201,164,92,0.03)", "rgba(201,164,92,0.28)"
    else:
        fill, stroke = "rgba(201,164,92,0.07)", "rgba(201,164,92,0.5)"
    if zone["shape"] == "ellipse":
        return (f'<ellipse class="{cls}" cx="{g[0]}" cy="{g[1]}" '
                f'rx="{g[2]}" ry="{g[3]}" fill="{fill}" stroke="{stroke}" '
                f'stroke-width="1.1"/>')
    if zone["shape"] == "poly":
        return (f'<polygon class="{cls}" points="{g}" fill="{fill}" '
                f'stroke="{stroke}" stroke-width="1.1" stroke-linejoin="round"/>')
    return (f'<rect class="{cls}" x="{g[0]}" y="{g[1]}" width="{g[2]}" '
            f'height="{g[3]}" rx="10" fill="{fill}" stroke="{stroke}" '
            f'stroke-width="1.1"/>')


def _bldg_bars(x, y, w, rows, gap=16, h=9):
    """楼群里的一排排小楼（细金线描边矩形），表示成排建筑。"""
    return "".join(
        f'<rect x="{x}" y="{y + i * gap}" width="{w}" height="{h}" rx="2" '
        f'fill="rgba(201,164,92,0.10)" stroke="rgba(201,164,92,0.35)" '
        f'stroke-width="0.8"/>' for i in range(rows))


def _pin_svg(egg):
    """地图上的精确钉点：小金蛋 + 光晕圈，点开看这个蛋的详情。"""
    cx, cy = egg["x"] / 100 * MAP_W, egg["y"] / 100 * MAP_H
    remaining = egg["quota"] - egg["claimed"]
    done = remaining <= 0
    fill = {"gold": "#e3c078", "silver": "#c9ccd2",
            "normal": "#e8dcc0"}.get(egg["tier"], "#e3c078")
    if done:
        fill = "#5c5347"
    return (f'<g class="egg-pin{" exhausted" if done else ""}" '
            f'data-egg="{egg["id"]}" onclick="showEgg({egg["id"]})">'
            f'<title>{TIERS[egg["tier"]]["name"]} · '
            f'{"已抢完" if done else f"剩 {remaining} 个名额"}</title>'
            f'<circle class="pin-halo" cx="{cx:.1f}" cy="{cy:.1f}" r="13"/>'
            f'<path class="pin-egg" transform="translate({cx-5.5:.1f},{cy-7:.1f}) scale(0.11)" '
            f'fill="{fill}" d="M50 4 C69 4 87 37 87 62 C87 85 70 99 50 99 '
            f'C30 99 13 85 13 62 C13 37 31 4 50 4 Z"/></g>')


def campus_map_svg(zone_stats, pins=None, picker=False, picker_xy=None):
    """墨轩湖校区地图（纯 SVG，上北下南），轮廓照高德卫星截图描：
    北边科创大道、东侧墨轩湖大道、西侧学府路；墨轩湖北片上窄下宽东岸直、
    南片更大东北岸弯，两片之间东西向道路；行政楼北侧中部、经纬楼东北、
    教学楼群在北片湖东岸、图书馆在其南、宿舍西片沿湖西一排、东片成排、
    篮球场群在东片以南、综合馆+红色跑道田径场在东南角、圆形广场在
    南片湖西北岸。校外建筑不画。zone_stats: key -> (蛋数, 剩余名额)，
    只统计没钉点的蛋（钉了点的蛋以 pins 精确钉点单独显示，不重复汇总）。
    picker=True 时是管理员选点小地图：区域不可点，整图可点放标记。"""
    parts = [f"""<svg class="campus-map" {'id="picker-map" ' if picker else ''}viewBox="0 0 520 600"
    xmlns="http://www.w3.org/2000/svg" role="img" aria-label="墨轩湖校区地图">
    <defs><radialGradient id="markerEgg" cx="38%" cy="24%" r="88%">
    <stop offset="0%" stop-color="#f9ecc8"/><stop offset="55%" stop-color="#e3c078"/>
    <stop offset="100%" stop-color="#b98d4e"/></radialGradient></defs>"""]
    # 周边道路名 + 指北针（道路骨架在湖与建筑之下先画）
    parts.append(
        '<text x="120" y="24" fill="#a89a83" font-size="12" letter-spacing="3" '
        'text-anchor="middle">科创大道</text>'
        '<text x="14" y="330" fill="#a89a83" font-size="12" text-anchor="middle">'
        '<tspan x="14">学</tspan><tspan x="14" dy="17">府</tspan>'
        '<tspan x="14" dy="17">路</tspan></text>'
        '<text x="512" y="300" fill="#a89a83" font-size="12" text-anchor="middle">'
        '<tspan x="512">墨</tspan><tspan x="512" dy="17">轩</tspan>'
        '<tspan x="512" dy="17">湖</tspan><tspan x="512" dy="17">大</tspan>'
        '<tspan x="512" dy="17">道</tspan></text>'
        '<g stroke="#c9a45c" fill="#c9a45c">'
        '<line x1="496" y1="40" x2="496" y2="18" stroke-width="1.2"/>'
        '<path d="M496 10 L491 22 L501 22 Z" stroke="none"/>'
        '<text x="496" y="56" fill="#e6d5ae" font-size="12" stroke="none" '
        'text-anchor="middle">北</text></g>')
    # 道路骨架：北边大道、湖间东西路、教学/宿舍间东西路、东侧南北路、湖东岸路
    roads = ["M6 46 L514 46", "M24 448 L466 448", "M24 220 L510 220",
             "M462 46 L462 592", "M362 130 L362 448", "M222 130 L222 448",
             "M72 198 L72 482"]
    for d in roads:
        parts.append(f'<path class="road" d="{d}" fill="none" '
                     f'stroke="rgba(201,164,92,0.18)" stroke-width="5" '
                     f'stroke-linecap="round"/>'
                     f'<path class="road-line" d="{d}" fill="none" '
                     f'stroke="rgba(216,179,106,0.35)" stroke-width="1" '
                     f'stroke-dasharray="5 5"/>')
    # 墨轩湖北片（南片是 lake 区域本身）：上窄下宽、东岸较直的不规则长湖
    parts.append(
        '<polygon points="150,232 168,240 177,268 172,302 186,338 204,374 '
        '214,408 216,440 198,448 166,446 149,418 137,384 131,346 140,310 '
        '127,280 133,250" fill="rgba(96,128,150,0.22)" '
        'stroke="rgba(150,180,200,0.45)" stroke-width="1.1" '
        'stroke-linejoin="round"/>')
    # 非藏蛋地标与楼群肌理：西北宿舍排、网球场、圆形广场、广场绿地
    parts.append(
        _bldg_bars(74, 62, 52, 4) + _bldg_bars(136, 62, 52, 4)
        + _bldg_bars(74, 136, 52, 1) + _bldg_bars(136, 136, 52, 1)
        # 网球场：西侧中部偏北 + 教学楼群西北一片
        + '<g fill="rgba(176,96,80,0.16)" stroke="rgba(201,164,92,0.35)" '
          'stroke-width="0.9"><rect x="42" y="204" width="30" height="44" rx="3"/>'
          '<rect x="166" y="150" width="44" height="46" rx="3"/></g>'
        + '<text x="57" y="243" fill="#a89a83" font-size="9" letter-spacing="1" '
          'text-anchor="middle">网球场</text>'
        # 行政楼东侧广场绿地弧线
        + '<g fill="none" stroke="rgba(201,164,92,0.22)" stroke-width="1">'
          '<path d="M302 148 Q306 96 344 66"/><path d="M314 148 Q322 104 356 82"/>'
          '<circle cx="330" cy="112" r="15"/></g>'
        # 圆形广场（南片湖西北岸）
        + '<g><circle cx="116" cy="522" r="31" fill="rgba(201,164,92,0.04)" '
          'stroke="rgba(201,164,92,0.32)" stroke-width="1"/>'
          '<circle cx="116" cy="522" r="11" fill="none" '
          'stroke="rgba(201,164,92,0.32)" stroke-width="1"/>'
          '<path d="M116 491 L116 553 M85 522 L147 522" '
          'stroke="rgba(201,164,92,0.22)" stroke-width="1"/>'
          '<text x="116" y="566" fill="#a89a83" font-size="10.5" letter-spacing="1" '
          'text-anchor="middle">圆形广场</text></g>')
    # 楼群肌理（压在区域形状之上、标记之下）：成排小楼/跑道内场/圆形屋顶
    texture = {
        "admin_bldg": _bldg_bars(246, 70, 38, 3, gap=20, h=12),
        "jingwei": _bldg_bars(380, 68, 80, 4, gap=20, h=12),
        "minxue": _bldg_bars(234, 240, 42, 4, gap=17, h=11),
        "boxue": _bldg_bars(312, 240, 38, 4, gap=17, h=11),
        "library": ('<circle cx="310" cy="404" r="13" fill="rgba(201,164,92,0.10)" '
                    'stroke="rgba(201,164,92,0.4)" stroke-width="0.9"/>'
                    + _bldg_bars(290, 346, 40, 2, gap=18, h=11)),
        "dorm_west": _bldg_bars(37, 264, 24, 11, gap=19, h=12),
        "dorm_east": (_bldg_bars(378, 240, 26, 9, gap=18, h=11)
                      + _bldg_bars(410, 240, 26, 9, gap=18, h=11)),
        "basketball": "".join(
            f'<rect x="{376 + i * 22}" y="458" width="18" height="28" rx="2" '
            f'fill="rgba(176,96,80,0.16)" stroke="rgba(201,164,92,0.35)" '
            f'stroke-width="0.8"/>' for i in range(4)),
        "field": ('<ellipse cx="481" cy="540" rx="17" ry="42" '
                  'fill="rgba(96,140,96,0.20)" stroke="rgba(176,96,80,0.55)" '
                  'stroke-width="5"/>'),
    }
    # 湖面先画，建筑压在上面，避免遮挡标记
    for zone in sorted(ZONES, key=lambda z: z["key"] != "lake"):
        n_eggs, remaining = zone_stats.get(zone["key"], (0, 0))
        mx, my = zone["marker"]
        short = zone.get("sub_short")
        if n_eggs == 0:
            state, sub = "empty", "暂无" if short else "暂无金蛋"
        elif remaining == 0:
            state, sub = "exhausted", "已抢完"
        else:
            state, sub = "has", f"剩{remaining}" if short else f"剩 {remaining} 个名额"
        marker = ""
        if n_eggs:
            # 金蛋标记 + 剩余名额角标；名称放在标记上方，副标题在下方
            egg_fill = "#5c5347" if state == "exhausted" else "url(#markerEgg)"
            badge_fill = "#5c5347" if state == "exhausted" else "#c9a45c"
            num_fill = "#a89a83" if state == "exhausted" else "#2a1408"
            badge_r = 9.5 if remaining < 100 else 12.5
            marker = (f'<path class="marker-egg" transform="translate({mx-12},{my-4}) scale(0.18)" '
                      f'fill="{egg_fill}" stroke="rgba(216,179,106,0.8)" stroke-width="4" '
                      f'd="M50 4 C69 4 87 37 87 62 C87 85 70 99 50 99 '
                      f'C30 99 13 85 13 62 C13 37 31 4 50 4 Z"/>'
                      f'<circle class="marker-badge" cx="{mx+13}" cy="{my-2}" r="{badge_r}" '
                      f'fill="{badge_fill}"/>'
                      f'<text class="marker-num" x="{mx+13}" y="{my+1.8}" fill="{num_fill}" '
                      f'font-size="10.5" font-weight="700" text-anchor="middle">{remaining}</text>')
            name_y, sub_y = my - 16, my + 26
        else:
            name_y, sub_y = my - 2, my + 16
        onclick = "" if picker else f' onclick="showZone(\'{zone["key"]}\')"'
        parts.append(
            f'<g class="zone {state}" data-zone="{zone["key"]}"{onclick}>'
            f'{_zone_shape_svg(zone, state)}{texture.get(zone["key"], "")}{marker}'
            f'<text class="zone-name" x="{mx}" y="{name_y}" fill="#e6d5ae" '
            f'font-size="{zone.get("fs", 13.5)}" letter-spacing="2" '
            f'text-anchor="middle">{zone.get("map_name", zone["name"])}</text>'
            f'<text class="zone-sub" x="{mx}" y="{sub_y}" fill="#a89a83" '
            f'font-size="10.5" letter-spacing="1" text-anchor="middle">{sub}</text></g>')
    # 精确钉点压在区域标记之上，小而醒目
    for egg in (pins or []):
        parts.append(_pin_svg(egg))
    if picker:
        # 管理员选点标记（JS 点击地图时移动它），初始位置为已有坐标
        if picker_xy:
            cx, cy = picker_xy[0] / 100 * MAP_W, picker_xy[1] / 100 * MAP_H
            disp = ""
        else:
            cx, cy, disp = MAP_W / 2, MAP_H / 2, ' style="display:none"'
        parts.append(
            f'<g id="picker-pin"{disp} pointer-events="none">'
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="14" fill="rgba(216,179,106,.22)" '
            f'stroke="#f0d9a0" stroke-width="1.6"/>'
            f'<path transform="translate({cx-7:.1f},{cy-9:.1f}) scale(0.14)" '
            f'fill="#e3c078" stroke="rgba(42,20,8,.55)" stroke-width="4" '
            f'd="M50 4 C69 4 87 37 87 62 C87 85 70 99 50 99 '
            f'C30 99 13 85 13 62 C13 37 31 4 50 4 Z"/></g>')
    parts.append("</svg>")
    return "".join(parts)


def map_picker_html(initial_xy=None):
    """管理员选点小地图 + 隐藏坐标字段：点地图任意位置放金蛋标记，
    坐标百分比随表单提交；不点就留空、只按区域显示。手机点按同样有效。"""
    x_val = f"{initial_xy[0]:.1f}" if initial_xy else ""
    y_val = f"{initial_xy[1]:.1f}" if initial_xy else ""
    status = (f"已钉在地图 {initial_xy[0]:.0f}%, {initial_xy[1]:.0f}% 处，点别处可改"
              if initial_xy else "还没钉点：点地图任意位置放金蛋，不点就只按区域显示")
    return f"""<div class="map-picker"><div class="map-wrap">
    {campus_map_svg({}, picker=True, picker_xy=initial_xy)}</div>
    <input type="hidden" style="display:none" name="x" id="pick-x" value="{x_val}">
    <input type="hidden" style="display:none" name="y" id="pick-y" value="{y_val}">
    <div class="picker-status" id="pick-status">{status}</div>
    <button type="button" class="picker-clear" id="pick-clear">清除钉点</button></div>
    <script>
    (function(){{
      var svg=document.getElementById('picker-map');
      var pin=document.getElementById('picker-pin');
      var fx=document.getElementById('pick-x'), fy=document.getElementById('pick-y');
      var st=document.getElementById('pick-status');
      svg.addEventListener('click',function(ev){{
        var r=svg.getBoundingClientRect();
        var px=Math.min(100,Math.max(0,(ev.clientX-r.left)/r.width*100));
        var py=Math.min(100,Math.max(0,(ev.clientY-r.top)/r.height*100));
        fx.value=px.toFixed(1); fy.value=py.toFixed(1);
        var cx=px/100*{MAP_W}, cy=py/100*{MAP_H};
        pin.style.display='';
        pin.querySelector('circle').setAttribute('cx',cx);
        pin.querySelector('circle').setAttribute('cy',cy);
        pin.querySelector('path').setAttribute('transform',
          'translate('+(cx-7)+','+(cy-9)+') scale(0.14)');
        st.textContent='已钉在地图 '+px.toFixed(0)+'%, '+py.toFixed(0)+'% 处，点别处可改';
      }});
      document.getElementById('pick-clear').addEventListener('click',function(){{
        fx.value=''; fy.value=''; pin.style.display='none';
        st.textContent='还没钉点：点地图任意位置放金蛋，不点就只按区域显示';
      }});
    }})();
    </script>"""


@app.route("/map")
def campus_map():
    player = current_player()
    if not player:
        session["next_url"] = "/map"
        return redirect(url_for("index"))
    eggs = db().execute("SELECT * FROM eggs ORDER BY id").fetchall()
    by_zone = {z["key"]: [] for z in ZONES}
    unassigned = []
    pinned = [e for e in eggs if e["x"] is not None and e["y"] is not None]
    for e in eggs:
        if e["zone"] in by_zone:
            by_zone[e["zone"]].append(e)
        elif e not in pinned:
            # 钉了点的蛋已在地图上精确显示，不再进“位置保密”卡片
            unassigned.append(e)
    # 区域汇总只算没钉点的蛋，避免和精确钉点重复显示
    zone_stats = {
        key: (len([e for e in lst if e["x"] is None]),
              sum(e["quota"] - e["claimed"] for e in lst if e["x"] is None))
        for key, lst in by_zone.items()
    }

    def egg_rows(lst):
        rows = ""
        for e in lst:
            remaining = e["quota"] - e["claimed"]
            done = remaining <= 0
            clue = esc(e["clue"]) if e["clue"] else "没有线索，靠眼力找"
            if e["x"] is not None:
                clue += "（已在地图上钉点）"
            left = "已抢完" if done else f"剩 {remaining} 个名额"
            rows += (f'<div class="zone-egg{" done" if done else ""}">'
                     f'<span class="tier-name">{TIERS[e["tier"]]["name"]}</span>'
                     f'<span class="clue">{clue}</span>'
                     f'<span class="left">{left}</span></div>')
        return rows or '<div class="muted">这个区域暂时没有藏蛋。</div>'

    panels = ""
    for zone in ZONES:
        lst = by_zone[zone["key"]]
        n_eggs = len(lst)
        remaining = sum(e["quota"] - e["claimed"] for e in lst)
        summary = (f"共 {n_eggs} 个蛋 · 还剩 {remaining} 个名额" if n_eggs
                   else "暂时没有藏蛋")
        panels += (f'<div class="card zone-panel" id="panel-{zone["key"]}">'
                   f'<h2>{zone["name"]}</h2><div class="muted" style="margin-bottom:6px">'
                   f'{summary}</div>{egg_rows(by_zone[zone["key"]])}</div>')
    if unassigned:
        # 未指定区域、以及旧版本区域名（校门/食堂/学生宿舍区）的蛋都归这里，不丢蛋
        n_left = sum(e["quota"] - e["claimed"] for e in unassigned)
        panels += (f'<div class="card"><h2>位置保密/其他</h2>'
                   f'<div class="muted" style="margin-bottom:6px">共 {len(unassigned)} 个蛋 · '
                   f'还剩 {n_left} 个名额，藏在哪儿先不告诉你</div>'
                   f'{egg_rows(unassigned)}</div>')

    for e in pinned:
        zone_name = ZONE_NAMES.get(e["zone"], "地图钉点")
        panels += (f'<div class="card zone-panel" id="panel-egg-{e["id"]}">'
                   f'<h2>{TIERS[e["tier"]]["name"]} · {zone_name}</h2>'
                   f'{egg_rows([e])}</div>')

    body = f"""<div class="eyebrow" style="margin-top:30px">Campus Map</div>
    <h1>校园藏蛋地图</h1><div class="hairline"></div>
    <div class="map-wrap">{campus_map_svg(zone_stats, pins=pinned)}</div>
    <div class="map-note">墨轩湖校区地图 · 上北下南 · 点区域或金蛋钉点看线索 · 数字为剩余名额</div>
    <div id="zone-hint" class="card center"><span class="muted">
    点地图上的区域或小金蛋，看看那里藏了什么蛋、有什么线索。</span></div>
    {panels}
    <script>
    function showPanel(id){{
      document.querySelectorAll('.zone-panel').forEach(function(p){{p.classList.remove('show');}});
      var panel=document.getElementById(id);
      if(panel){{panel.classList.add('show');
        panel.scrollIntoView({{behavior:'smooth',block:'nearest'}});}}
      var hint=document.getElementById('zone-hint');
      if(hint){{hint.style.display='none';}}
    }}
    function showZone(key){{
      document.querySelectorAll('.campus-map .zone').forEach(function(z){{z.classList.remove('active');}});
      document.querySelectorAll('.campus-map .egg-pin').forEach(function(z){{z.classList.remove('active');}});
      var g=document.querySelector('.campus-map .zone[data-zone="'+key+'"]');
      if(g){{g.classList.add('active');}}
      showPanel('panel-'+key);
    }}
    function showEgg(id){{
      document.querySelectorAll('.campus-map .zone').forEach(function(z){{z.classList.remove('active');}});
      document.querySelectorAll('.campus-map .egg-pin').forEach(function(z){{z.classList.remove('active');}});
      var g=document.querySelector('.campus-map .egg-pin[data-egg="'+id+'"]');
      if(g){{g.classList.add('active');}}
      showPanel('panel-egg-'+id);
    }}
    </script>"""
    return page("校园藏蛋地图", body, player)


# ---------------- 管理后台 ----------------
def admin_required():
    return session.get("is_admin") is True


@app.route("/admin", methods=["GET", "POST"])
def admin():
    if request.method == "POST":
        if hmac.compare_digest(request.form.get("password", ""), ADMIN_PASSWORD):
            session["is_admin"] = True
            return redirect(url_for("admin"))
        return page("管理后台", '<div class="card center">口令不对。<a href="/admin">重试</a></div>')
    if not admin_required():
        return page("管理后台", """<h1>管理后台</h1><div class="card">
            <form method="post"><input type="password" name="password" placeholder="管理员口令">
            <button class="btn">进入</button></form></div>""")

    conn = db()
    total_eggs = conn.execute("SELECT COUNT(*) n FROM eggs").fetchone()["n"]
    total_quota = conn.execute("SELECT COALESCE(SUM(quota),0) n FROM eggs").fetchone()["n"]
    total_claimed = conn.execute("SELECT COUNT(*) n FROM claims").fetchone()["n"]
    eggs = conn.execute("SELECT * FROM eggs ORDER BY id").fetchall()
    board = leaderboard()
    wl = whitelist_map()
    is_open = get_setting("activity_open", "1") == "1"
    deadline = get_setting("deadline", DEFAULT_DEADLINE)
    daily_limit = get_setting("daily_limit", str(DEFAULT_DAILY_LIMIT))

    egg_rows = ""
    for e in eggs:
        zone_name = egg_zone_name(e)
        if zone_name == "未指定（位置保密）":
            zone_name = "未指定"
        pin_note = (f"<br><span class=\"muted\">已钉点 {e['x']:.0f}%,{e['y']:.0f}%</span>"
                    if e["x"] is not None else "")
        egg_rows += (f"<tr><td>{esc(e['code_no'])}</td><td>{TIERS[e['tier']]['name']}</td>"
                     f"<td>{e['claimed']}/{e['quota']}（剩{e['quota']-e['claimed']}）</td>"
                     f"<td>{esc(zone_name)}{pin_note}</td><td>{esc(e['clue']) or '—'}</td>"
                     f"<td>{esc(e['note'])}</td>"
                     f"""<td><a href="/admin/egg/{e['id']}/position">定位置</a>
                     <form method="post" action="/admin/reset_egg" style="display:inline">
                     <input type="hidden" name="egg_id" value="{e['id']}">
                     <button>重置</button></form>
                     <form method="post" action="/admin/delete_egg" style="display:inline"
                       onsubmit="return confirm('确定删除这颗金蛋吗？它的领取记录会一并删除，捡过它的玩家分数会相应减少，此操作不可恢复。')">
                     <input type="hidden" name="egg_id" value="{e['id']}">
                     <button style="color:#e88">删除</button></form></td></tr>""")
    board_rows = ""
    for i, r in enumerate(board):
        not_wl = (f' <span class="badge">不在白名单</span>'
                  if wl and wl.get(r["student_id"]) != r["name"] else "")
        board_rows += (f"<tr><td>{i+1}</td><td>{esc(r['name'])}（{esc(r['student_id'])}）{not_wl}</td>"
                       f"<td>{r['eggs']} 个</td><td>{r['pts']} 分</td>"
                       f"""<td><form method="post" action="/admin/clear_player" style="display:inline">
                       <input type="hidden" name="player_id" value="{r['id']}">
                       <button>清零</button></form>
                       <form method="post" action="/admin/delete_player" style="display:inline"
                         onsubmit="return confirm('确定删除这个玩家吗？他的领取记录会一并删除，占用过的蛋名额会自动还回，此操作不可恢复。')">
                       <input type="hidden" name="player_id" value="{r['id']}">
                       <button style="color:#e88">删除</button></form></td></tr>""")

    body = f"""<h1>管理后台</h1>
    <div class="card"><h2>统计看板</h2>
    <p>二维码（蛋窝）共 <b>{total_eggs}</b> 个 · 总名额 <b>{total_quota}</b> ·
    已被捡 <b>{total_claimed}</b> · 还剩 <b>{total_quota-total_claimed}</b></p>
    <p>活动状态：{'进行中' if is_open else '已关闭'} · 截止 {esc(deadline)} ·
    每人每天上限 {esc(daily_limit)} 个</p>
    <form method="get">
    <label>按区域导出二维码<select name="zone">
      <option value="all">全部区域</option>
      {''.join(f'<option value="{z["key"]}">{z["name"]}</option>' for z in ZONES)}
      <option value="none">未指定（位置保密）</option>
      </select></label>
    <button class="btn" formaction="/admin/print">导出可打印二维码页（A4）</button>
    <button class="btn" formaction="/admin/export_docx"
      style="background:none;border:1px solid rgba(201,164,92,.5);color:#e8cf96">
      导出 Word 打印包（每页8个）</button>
    <button class="btn" formaction="/admin/export_zip"
      style="background:none;border:1px solid rgba(201,164,92,.5);color:#e8cf96">
      打包下载二维码 PNG（ZIP）</button></form></div>

    <div class="card"><h2>批量生成金蛋</h2>
    <form method="post" action="/admin/generate">
    <label>数量<input name="count" type="number" value="10" min="1" max="500"></label>
    <label>等级<select name="tier">
      <option value="normal">普通蛋（1分）</option>
      <option value="silver">银蛋（3分）</option>
      <option value="gold">金蛋（5分）</option></select></label>
    <label>每码名额<input name="quota" type="number" value="{DEFAULT_QUOTA}" min="1" max="1000"></label>
    <label>藏蛋区域（显示在校园地图上）<select name="zone">
      <option value="">未指定（位置保密）</option>
      {''.join(f'<option value="{z["key"]}">{z["name"]}</option>' for z in ZONES)}
      </select></label>
    <label>线索（给同学看的模糊提示，如“讲台侧面”）<input name="clue" placeholder="可选，地图页会显示"></label>
    <label>备注（仅管理员可见，如精确藏点）<input name="note" placeholder="可选"></label>
    <p class="muted" style="margin:10px 0 0">在地图上钉位置（可选，本批蛋都钉在这一点；不点就只按上面的区域显示）</p>
    {map_picker_html()}
    <button class="btn">生成</button></form></div>

    <div class="card"><h2>登录白名单</h2>
    <p>当前白名单 <b>{len(wl)}</b> 人 ·
    {'已启用：只有名单内学号+姓名完全一致才能登录' if wl else '未启用：任何人可登录（导入名单后自动启用）'}</p>
    <form method="post" action="/admin/whitelist_import">
    <label>粘贴名单（每行一人，“姓名 学号”或“学号 姓名”，空格/逗号/制表符分隔均可）
    <textarea name="roster" rows="8" placeholder="张三 20260000000001"></textarea></label>
    <label>导入模式<select name="mode">
      <option value="replace">覆盖现有白名单</option>
      <option value="append">追加到现有白名单</option></select></label>
    <button class="btn">导入白名单</button></form>
    <form method="post" action="/admin/whitelist_clear"
      onsubmit="return confirm('确定清空登录白名单吗？清空后任何人都能登录。')">
    <button class="btn" style="background:none;border:1px solid rgba(232,136,136,.6);color:#e88">
    清空白名单（恢复开放登录）</button></form></div>

    <div class="card"><h2>活动设置</h2>
    <form method="post" action="/admin/settings">
    <label>活动开关<select name="activity_open">
      <option value="1" {'selected' if is_open else ''}>开放</option>
      <option value="0" {'selected' if not is_open else ''}>关闭</option></select></label>
    <label>截止时间（YYYY-MM-DD HH:MM）<input name="deadline" value="{esc(deadline)}"></label>
    <label>每人每天上限<input name="daily_limit" type="number" value="{esc(daily_limit)}" min="1"></label>
    <button class="btn">保存设置</button></form></div>

    <div class="card"><h2>全部金蛋</h2><table>
    <tr><th>编号</th><th>等级</th><th>已捡/名额</th><th>区域</th><th>线索</th><th>备注</th><th></th></tr>
    {egg_rows or '<tr><td colspan="7" class="muted">还没有生成金蛋</td></tr>'}</table></div>

    <div class="card"><h2>玩家排名</h2><table>
    <tr><th>#</th><th>玩家</th><th>蛋数</th><th>总分</th><th></th></tr>
    {board_rows or '<tr><td colspan="5" class="muted">暂无玩家</td></tr>'}</table></div>"""
    return page("管理后台", body)


@app.route("/admin/generate", methods=["POST"])
def admin_generate():
    if not admin_required():
        abort(403)
    count = max(1, min(500, int(request.form.get("count", 10))))
    tier = request.form.get("tier", "normal")
    if tier not in TIERS:
        tier = "normal"
    quota = max(1, int(request.form.get("quota", DEFAULT_QUOTA)))
    note = request.form.get("note", "").strip()
    zone = request.form.get("zone", "").strip()
    if zone not in ZONE_NAMES:
        zone = ""
    clue = request.form.get("clue", "").strip()[:100]
    x, y = parse_map_xy(request.form)
    conn = db()
    start = conn.execute("SELECT COUNT(*) n FROM eggs").fetchone()["n"]
    for i in range(count):
        code_no = f"EGG-{start + i + 1:03d}"
        # 编号冲突时往后顺延
        while conn.execute("SELECT 1 FROM eggs WHERE code_no=?", (code_no,)).fetchone():
            start += 1
            code_no = f"EGG-{start + i + 1:03d}"
        conn.execute(
            "INSERT INTO eggs(code_no,tier,points,quota,note,zone,clue,x,y,created_at) "
            "VALUES(?,?,?,?,?,?,?,?,?,?)",
            (code_no, tier, TIERS[tier]["points"], quota, note, zone, clue, x, y, now_str()))
    conn.commit()
    return redirect(url_for("admin"))


@app.route("/admin/egg/<int:egg_id>/position", methods=["GET", "POST"])
def admin_egg_position(egg_id):
    if not admin_required():
        abort(403)
    conn = db()
    egg = conn.execute("SELECT * FROM eggs WHERE id=?", (egg_id,)).fetchone()
    if not egg:
        abort(404)
    if request.method == "POST":
        if request.form.get("action") == "clear":
            x = y = None
        else:
            x, y = parse_map_xy(request.form)
        zone = request.form.get("zone", "").strip()
        if zone not in ZONE_NAMES:
            zone = ""
        conn.execute("UPDATE eggs SET x=?, y=?, zone=? WHERE id=?",
                     (x, y, zone, egg_id))
        conn.commit()
        return redirect(url_for("admin"))
    initial = (egg["x"], egg["y"]) if egg["x"] is not None else None
    zone_options = "".join(
        f'<option value="{z["key"]}"{" selected" if egg["zone"] == z["key"] else ""}>'
        f'{z["name"]}</option>' for z in ZONES)
    body = f"""<h1>定位置</h1>
    <div class="card"><h2>{esc(egg['code_no'])} · {TIERS[egg['tier']]['name']}</h2>
    <p class="muted">点地图任意位置把这颗蛋钉在那里，同学在地图页能看到精确钉点；
    不钉点就只按区域汇总显示。区域和钉点互不影响。</p>
    <form method="post">
    <label>藏蛋区域（列表归类用）<select name="zone">
      <option value="">未指定（位置保密）</option>{zone_options}</select></label>
    {map_picker_html(initial)}
    <button class="btn">保存位置</button>
    <button class="btn" name="action" value="clear"
      style="background:none;border:1px solid rgba(201,164,92,.5);color:#e8cf96">
      清除钉点（回到区域显示）</button>
    </form>
    <p style="text-align:center;margin-top:14px"><a href="/admin">回管理后台</a></p></div>"""
    return page("定位置", body)


@app.route("/admin/print")
def admin_print():
    if not admin_required():
        abort(403)
    eggs, zone_label = eggs_for_export(request.args.get("zone", "all"))
    cards = ""
    for e in eggs:
        url = egg_url(e["id"])
        cards += f"""<div class="qr"><img src="{qr_data_uri(url)}">
        <div class="no">{esc(e['code_no'])}</div>
        <div class="zone">{esc(egg_zone_name(e))}</div>
        <div class="tip">扫码捡蛋</div></div>"""
    return f"""<!doctype html><html lang="zh-CN"><head><meta charset="utf-8">
    <title>打印二维码</title><style>
    body{{font-family:-apple-system,'PingFang SC','Microsoft YaHei',sans-serif;margin:10mm;color:#2a1408}}
    .grid{{display:grid;grid-template-columns:repeat(4,1fr);gap:6mm}}
    .qr{{border:1px solid #c9a45c;border-radius:3mm;background:#fff;text-align:center;
    padding:5mm 2mm 4mm;break-inside:avoid}}
    .qr::before{{content:'NEW YEAR EGG HUNT';display:block;font-size:7.5pt;font-weight:600;
    color:#a8843f;letter-spacing:2.5px;margin-bottom:2.5mm}}
    .qr img{{width:31mm;height:31mm;background:#fff}}
    .no{{font-weight:600;font-size:11pt;letter-spacing:1px;margin-top:1.5mm}}
    .zone{{font-size:9pt;color:#6b4e1e;margin-top:.5mm}}
    .tip{{font-size:9pt;color:#8a6d35;letter-spacing:3px;margin-top:.5mm}}
    @media print{{.noprint{{display:none}}}}
    </style></head><body>
    <p class="noprint">【{esc(zone_label)}】共 {len(eggs)} 个二维码。按 Ctrl+P 打印，沿边框裁剪后张贴。
    注意：二维码链接用的是当前访问地址（{esc(BASE_URL or request.host_url.rstrip('/'))}），
    请确认这就是同学们手机能打开的地址再打印！</p>
    <div class="grid">{cards}</div></body></html>"""


@app.route("/admin/export_zip")
def admin_export_zip():
    if not admin_required():
        abort(403)
    if qrcode is None:
        abort(500)
    eggs, zone_label = eggs_for_export(request.args.get("zone", "all"))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for e in eggs:
            img = qrcode.make(egg_url(e["id"]))
            png = io.BytesIO()
            img.save(png, format="PNG")
            zone_name = egg_zone_name(e).replace("/", "-")
            zf.writestr(f"{e['code_no']}_{zone_name}.png", png.getvalue())
    filename = f"golden-egg-{zone_label.replace('/', '-')}.zip"
    return Response(buf.getvalue(), mimetype="application/zip", headers={
        "Content-Disposition": f"attachment; filename*=UTF-8''"
        + "".join(c if ord(c) < 128 else f"%{b:02X}"
                  for c in filename for b in c.encode("utf-8")),
    })


def _docx_set_font(run, size_pt, bold=False, color=None):
    from docx.shared import Pt, RGBColor
    from docx.oxml.ns import qn
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is not None:
        rfonts.set(qn("w:eastAsia"), "Microsoft YaHei")


def build_egg_docx(eggs, zone_label) -> bytes:
    """生成 Word 打印包：A4 纵向，每页 8 个二维码（2列×4行），
    每格标注编号/等级/区域/线索/藏放位置（备注），方便管理员藏蛋时对照。"""
    from docx import Document
    from docx.shared import Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.0)
    section.bottom_margin = Cm(1.0)
    section.left_margin = Cm(1.0)
    section.right_margin = Cm(1.0)

    per_page = 8
    pages = [eggs[i:i + per_page] for i in range(0, len(eggs), per_page)] or [[]]
    for page_no, page_eggs in enumerate(pages, 1):
        title = doc.add_paragraph()
        if page_no > 1:
            title.paragraph_format.page_break_before = True
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title.paragraph_format.space_after = Cm(0.3)
        _docx_set_font(
            title.add_run(f"元旦捡金蛋 · {zone_label} · 第 {page_no}/{len(pages)} 页"
                          f"（共 {len(eggs)} 个）"), 14, bold=True, color="7A1F1F")

        if not page_eggs:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            _docx_set_font(p.add_run("该区域暂无金蛋"), 12, color="666666")
            break

        table = doc.add_table(rows=4, cols=2)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        # 表格边框（裁剪参考线）
        tbl_pr = table._tbl.tblPr
        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            el = OxmlElement(f"w:{edge}")
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "6")
            el.set(qn("w:color"), "C9A45C")
            borders.append(el)
        tbl_pr.append(borders)

        for idx in range(per_page):
            cell = table.cell(idx // 2, idx % 2)
            cell.width = Cm(9.5)
            if idx >= len(page_eggs):
                continue
            e = page_eggs[idx]
            # 二维码
            img = qrcode.make(egg_url(e["id"]))
            png = io.BytesIO()
            img.save(png, format="PNG")
            png.seek(0)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Cm(0.1)
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_after = Cm(0.1)
            p.add_run().add_picture(png, width=Cm(3.9), height=Cm(3.9))
            # 编号 + 等级
            p = cell.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Cm(0.05)
            _docx_set_font(p.add_run(f"{e['code_no']} · {TIERS[e['tier']]['name']}"),
                           12, bold=True)
            # 区域 / 线索 / 藏放位置
            lines = [f"区域：{egg_zone_name(e)}"]
            if e["clue"]:
                lines.append(f"线索：{e['clue']}")
            lines.append(f"藏放位置：{e['note']}" if e["note"]
                         else "藏放位置：（未填写备注）")
            for line in lines:
                p = cell.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Cm(0.05)
                _docx_set_font(p.add_run(line), 10,
                               bold=line.startswith("藏放位置"),
                               color="7A1F1F" if line.startswith("藏放位置") else None)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


@app.route("/admin/export_docx")
def admin_export_docx():
    if not admin_required():
        abort(403)
    if qrcode is None or _docx is None:
        abort(500)
    eggs, zone_label = eggs_for_export(request.args.get("zone", "all"))
    data = build_egg_docx(eggs, zone_label)
    filename = f"golden-egg-{zone_label.replace('/', '-')}.docx"
    return Response(
        data,
        mimetype="application/vnd.openxmlformats-officedocument"
                 ".wordprocessingml.document",
        headers={
            "Content-Disposition": "attachment; filename*=UTF-8''"
            + "".join(c if ord(c) < 128 else f"%{b:02X}"
                      for c in filename for b in c.encode("utf-8")),
        })


@app.route("/admin/delete_egg", methods=["POST"])
def admin_delete_egg():
    if not admin_required():
        abort(403)
    egg_id = int(request.form["egg_id"])
    conn = db()
    try:
        # 分数/蛋数由 claims 实时统计，删领取记录即自动扣分
        conn.execute("DELETE FROM claims WHERE egg_id=?", (egg_id,))
        conn.execute("DELETE FROM eggs WHERE id=?", (egg_id,))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    return redirect(url_for("admin"))


@app.route("/admin/delete_player", methods=["POST"])
def admin_delete_player():
    if not admin_required():
        abort(403)
    player_id = int(request.form["player_id"])
    conn = db()
    try:
        # 先把该玩家占用的名额还回去（同蛋每人至多领一次，逐蛋 -1）
        conn.execute(
            "UPDATE eggs SET claimed=claimed-1 WHERE id IN "
            "(SELECT egg_id FROM claims WHERE player_id=?)", (player_id,))
        conn.execute("DELETE FROM claims WHERE player_id=?", (player_id,))
        conn.execute("DELETE FROM players WHERE id=?", (player_id,))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    return redirect(url_for("admin"))


@app.route("/admin/whitelist_import", methods=["POST"])
def admin_whitelist_import():
    if not admin_required():
        abort(403)
    entries, bad = parse_whitelist_text(request.form.get("roster", ""))
    mode = request.form.get("mode", "replace")
    conn = db()
    try:
        conn.execute("BEGIN IMMEDIATE")
        if mode == "replace":
            conn.execute("DELETE FROM whitelist")
        conn.executemany(
            "INSERT INTO whitelist(student_id,name) VALUES(?,?) "
            "ON CONFLICT(student_id) DO UPDATE SET name=excluded.name",
            list(entries.items()))
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    total = conn.execute("SELECT COUNT(*) n FROM whitelist").fetchone()["n"]
    bad_html = ""
    if bad:
        bad_html = ("<p>以下 %d 行无法识别，已跳过：</p><p class='muted'>%s</p>"
                    % (len(bad), "<br>".join(esc(b) for b in bad)))
    return page("登录白名单",
                f"""<h1>登录白名单</h1><div class="card">
                <p>导入成功 <b>{len(entries)}</b> 人（{'覆盖' if mode == 'replace' else '追加'}模式），
                当前白名单共 <b>{total}</b> 人。</p>{bad_html}
                <a class="btn" href="/admin">返回管理后台</a></div>""")


@app.route("/admin/whitelist_clear", methods=["POST"])
def admin_whitelist_clear():
    if not admin_required():
        abort(403)
    conn = db()
    conn.execute("DELETE FROM whitelist")
    conn.commit()
    return redirect(url_for("admin"))


@app.route("/admin/reset_egg", methods=["POST"])
def admin_reset_egg():
    if not admin_required():
        abort(403)
    egg_id = int(request.form["egg_id"])
    conn = db()
    conn.execute("DELETE FROM claims WHERE egg_id=?", (egg_id,))
    conn.execute("UPDATE eggs SET claimed=0 WHERE id=?", (egg_id,))
    conn.commit()
    return redirect(url_for("admin"))


@app.route("/admin/clear_player", methods=["POST"])
def admin_clear_player():
    if not admin_required():
        abort(403)
    player_id = int(request.form["player_id"])
    conn = db()
    # 先把该玩家占用的名额还回去
    conn.execute(
        "UPDATE eggs SET claimed=claimed-1 WHERE id IN "
        "(SELECT egg_id FROM claims WHERE player_id=?)", (player_id,))
    conn.execute("DELETE FROM claims WHERE player_id=?", (player_id,))
    conn.commit()
    return redirect(url_for("admin"))


@app.route("/admin/settings", methods=["POST"])
def admin_settings():
    if not admin_required():
        abort(403)
    set_setting("activity_open", request.form.get("activity_open", "1"))
    set_setting("deadline", request.form.get("deadline", DEFAULT_DEADLINE).strip())
    set_setting("daily_limit", request.form.get("daily_limit", str(DEFAULT_DAILY_LIMIT)).strip())
    return redirect(url_for("admin"))


init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=PORT)
