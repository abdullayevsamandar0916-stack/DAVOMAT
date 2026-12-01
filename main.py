import os, sqlite3, threading, logging
from datetime import datetime, time
from zoneinfo import ZoneInfo

from flask import Flask, request, send_file, abort, render_template_string
from telegram import Update
from telegram.ext import Application, CommandHandler, ContextTypes

import openpyxl
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

logging.basicConfig(level=logging.INFO)
TOKEN = os.environ["BOT_TOKEN"]
OWNER_ID = int(os.environ["OWNER_ID"])          # hisobot keladigan Telegram ID
WEB_KEY = os.environ.get("WEB_KEY", "change-me")  # web sahifa paroli
TZ = ZoneInfo(os.environ.get("TZ_NAME", "Asia/Tashkent"))
PORT = int(os.environ.get("PORT", "8000"))
DB, OUT = "davomat.db", "reports"
os.makedirs(OUT, exist_ok=True)


def db():
    c = sqlite3.connect(DB)
    c.execute("""CREATE TABLE IF NOT EXISTS att(
        id INTEGER PRIMARY KEY, uid INTEGER, name TEXT, day TEXT,
        t_in TEXT, t_out TEXT)""")
    return c


def now():
    return datetime.now(TZ)


# ---------- Telegram buyruqlari ----------
def who(u):
    return u.full_name or u.username or str(u.id)


async def keldim(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u, n = update.effective_user, now()
    with db() as c:
        open_ = c.execute("SELECT t_in FROM att WHERE uid=? AND t_out IS NULL ORDER BY id DESC LIMIT 1",
                          (u.id,)).fetchone()
        if open_:
            return await update.message.reply_text(f"⚠️ Siz {open_[0][11:16]} da allaqachon kelgansiz. Avval /ketdim yozing.")
        c.execute("INSERT INTO att(uid,name,day,t_in) VALUES(?,?,?,?)",
                  (u.id, who(u), n.strftime("%Y-%m-%d"), n.strftime("%Y-%m-%d %H:%M:%S")))
    await update.message.reply_text(f"✅ {who(u)} — ishga keldi: {n:%H:%M}")


async def ketdim(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    u, n = update.effective_user, now()
    with db() as c:
        r = c.execute("SELECT id,t_in FROM att WHERE uid=? AND t_out IS NULL ORDER BY id DESC LIMIT 1",
                      (u.id,)).fetchone()
        if not r:
            return await update.message.reply_text("⚠️ Avval /keldim yozing.")
        c.execute("UPDATE att SET t_out=? WHERE id=?", (n.strftime("%Y-%m-%d %H:%M:%S"), r[0]))
    h = (n.replace(tzinfo=None) - datetime.strptime(r[1], "%Y-%m-%d %H:%M:%S")).total_seconds() / 3600
    await update.message.reply_text(f"👋 {who(u)} — ketdi: {n:%H:%M}\n⏱ Ishlagan vaqt: {fmt(h)}")


def fmt(h):
    m = round(h * 60)
    return f"{m // 60} soat {m % 60} daq"


# ---------- Hisobot ----------
def get_rows(day):
    with db() as c:
        data = c.execute("SELECT name,t_in,t_out FROM att WHERE day=? ORDER BY name,t_in", (day,)).fetchall()
    rows = []
    for name, ti, to in data:
        a = datetime.strptime(ti, "%Y-%m-%d %H:%M:%S")
        if to:
            b = datetime.strptime(to, "%Y-%m-%d %H:%M:%S")
            rows.append([name, a.strftime("%H:%M"), b.strftime("%H:%M"), fmt((b - a).total_seconds() / 3600),
                         (b - a).total_seconds() / 3600])
        else:
            rows.append([name, a.strftime("%H:%M"), "chiqmagan", "—", 0])
    return rows


HEAD = ["Ishchi", "Keldi", "Ketdi", "Ishlagan vaqt"]


def build(day):
    rows = get_rows(day)
    body = [r[:4] for r in rows]
    x, p, g = (f"{OUT}/davomat_{day}.{e}" for e in ("xlsx", "pdf", "png"))

    wb = openpyxl.Workbook(); ws = wb.active; ws.title = day
    ws.append(HEAD)
    for r in body: ws.append(r)
    ws.append([]); ws.append(["JAMI", "", "", fmt(sum(r[4] for r in rows))])
    for col, w in zip("ABCD", (30, 12, 12, 18)): ws.column_dimensions[col].width = w
    wb.save(x)

    st = getSampleStyleSheet()
    t = Table([HEAD] + body + [["JAMI", "", "", fmt(sum(r[4] for r in rows))]], repeatRows=1)
    t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1f4e79")),
                           ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                           ("GRID", (0, 0), (-1, -1), .5, colors.grey),
                           ("FONTNAME", (0, -1), (-1, -1), "Helvetica-Bold")]))
    SimpleDocTemplate(p, pagesize=A4).build([Paragraph(f"Davomat hisoboti — {day}", st["Title"]), Spacer(1, 12), t])

    fig, ax = plt.subplots(figsize=(8, 1.2 + .45 * (len(body) + 2))); ax.axis("off")
    tb = ax.table(cellText=body + [["JAMI", "", "", fmt(sum(r[4] for r in rows))]] if body else [["—"] * 4],
                  colLabels=HEAD, loc="center", cellLoc="center")
    tb.auto_set_font_size(False); tb.set_fontsize(11); tb.scale(1, 1.6)
    for i in range(4): tb[0, i].set_facecolor("#1f4e79"); tb[0, i].set_text_props(color="white")
    ax.set_title(f"Davomat hisoboti — {day}", fontsize=14)
    fig.savefig(g, dpi=150, bbox_inches="tight"); plt.close(fig)
    return x, p, g


async def daily_report(ctx: ContextTypes.DEFAULT_TYPE):
    day = now().strftime("%Y-%m-%d")
    x, p, g = build(day)
    for f in (x, p):
        await ctx.bot.send_document(OWNER_ID, open(f, "rb"), caption=f"📊 Davomat — {day}")
    await ctx.bot.send_photo(OWNER_ID, open(g, "rb"), caption=f"📊 Davomat — {day}")


async def start(update: Update, ctx):
    await update.message.reply_text("Buyruqlar:\n/keldim — ishga keldim\n/ketdim — ishdan ketdim")


async def hisobot(update: Update, ctx):  # faqat egasi uchun, qo'lda so'rash
    if update.effective_user.id == OWNER_ID:
        await daily_report(ctx)


# ---------- Web ilova ----------
web = Flask(__name__)
PAGE = """<meta name=viewport content="width=device-width,initial-scale=1">
<title>Davomat</title><body style="font-family:sans-serif;max-width:700px;margin:20px auto;padding:0 12px">
<h2>Davomat — {{day}}</h2>
<form><input type=hidden name=key value="{{key}}"><input type=date name=day value="{{day}}"><button>Ko'rish</button></form>
<table border=1 cellpadding=8 style="border-collapse:collapse;width:100%;margin:12px 0">
<tr style="background:#1f4e79;color:#fff">{% for h in head %}<th>{{h}}</th>{% endfor %}</tr>
{% for r in rows %}<tr>{% for v in r[:4] %}<td>{{v}}</td>{% endfor %}</tr>{% endfor %}</table>
{% for e in ['xlsx','pdf','png'] %}<a href="/file/{{day}}.{{e}}?key={{key}}">{{e.upper()}}</a> &nbsp;{% endfor %}"""


@web.route("/")
def index():
    if request.args.get("key") != WEB_KEY: abort(403)
    day = request.args.get("day") or now().strftime("%Y-%m-%d")
    return render_template_string(PAGE, day=day, key=WEB_KEY, head=HEAD, rows=get_rows(day))


@web.route("/file/<day>.<ext>")
def file(day, ext):
    if request.args.get("key") != WEB_KEY or ext not in ("xlsx", "pdf", "png"): abort(403)
    datetime.strptime(day, "%Y-%m-%d")
    return send_file(os.path.abspath(build(day)[("xlsx", "pdf", "png").index(ext)]))


if __name__ == "__main__":
    threading.Thread(target=lambda: web.run("0.0.0.0", PORT), daemon=True).start()
    app = Application.builder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("keldim", keldim))
    app.add_handler(CommandHandler("ketdim", ketdim))
    app.add_handler(CommandHandler("hisobot", hisobot))
    app.job_queue.run_daily(daily_report, time(23, 0, tzinfo=TZ))
    app.run_polling()
