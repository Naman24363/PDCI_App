import calendar
import json
import os
import secrets
import sqlite3
from contextlib import closing, contextmanager
from datetime import date, datetime, timedelta
from decimal import ROUND_HALF_UP
from decimal import Decimal as D
from io import BytesIO
from xml.sax.saxutils import escape
from zoneinfo import ZoneInfo

from flask import (
    Flask,
    abort,
    flash,
    redirect,
    render_template,
    request,
    send_file,
    session,
)
from openpyxl import Workbook, load_workbook
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle
from werkzeug.security import check_password_hash, generate_password_hash

app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.getenv("SESSION_KEY") or secrets.token_hex(32),
    SESSION_COOKIE_SAMESITE="Lax",
    MAX_CONTENT_LENGTH=3000000,
)


@contextmanager
def db():
    # SQLite's context manager ends the transaction but leaves the file open.
    with closing(sqlite3.connect(os.getenv("PDC_DB", "pdc.db"), timeout=10)) as c:
        c.row_factory = sqlite3.Row
        with c:
            yield c


def today():
    return datetime.now(ZoneInfo("Asia/Kolkata")).date()


def check(condition, message="Invalid input"):
    if not condition:
        raise ValueError(message)


def person(c, uid, name, role, password, start, salary):
    check(
        role in roles and uid and name and len(password) >= 8,
        "Use a unique login and at least eight password characters.",
    )
    date.fromisoformat(start)
    data = {
        "start": start,
        "salary": money(salary),
        "pf": False,
        "penalty": "2000",
        "deposit": "6000",
        "days": {},
        "requests": [],
        "jobs": [],
        "slips": {},
    }
    c.execute(
        "insert into people values(?,?,?,?,1,0,?)",
        (uid, name, role, generate_password_hash(password), json.dumps(data)),
    )


roles = ["Employee", "CEO", "Admin"]


def money(x):
    v = D(str(x))
    check(v.is_finite() and 0 <= v < 10**10)
    return str(v.quantize(D(".01"), rounding=ROUND_HALF_UP))


def init():
    with db() as c:
        c.executescript("""create table if not exists people(id text primary key,name text,role text,pw text,active int,version int,data text);
        create table if not exists audit(at text default current_timestamp,actor text,target text,action text,changes text);""")


statuses = ["Present", "Absent", "Weekly off", "Permitted", "Serious"]


def block(day):
    return day[:4], day[5:7] < "07"


def balance(p, day):
    return 12 - sum(
        s == "Permitted" and block(k) == block(day) for k, s in p["days"].items()
    )


def index(day):
    return int(day[:4]) * 12 + int(day[5:7])


def offbank(p, month):
    carry = 0
    start = date.fromisoformat(p["start"])
    for i in range(index(p["start"]), index(month) + 1):
        y, m = divmod(i - 1, 12)
        first = date(y, m + 1, 1)
        last = min(today(), first.replace(day=calendar.monthrange(y, m + 1)[1]))
        earned = min(4, max(0, 1 + (last - max(first, start)).days // 7))
        used = sum(s == "Weekly off" and index(k) == i for k, s in p["days"].items())
        offdates = sorted(
            date.fromisoformat(k)
            for k, s in p["days"].items()
            if s == "Weekly off" and index(k) == i
        )
        for n, off in enumerate(offdates, 1):
            check(
                n <= carry + min(4, 1 + (off - max(first, start)).days // 7),
                "Weekly off not earned yet.",
            )
        available = earned + carry - used
        check(available >= 0, "Weekly off allowance exceeded.")
        carry = earned - max(0, used - carry)
    return available if index(month) >= index(p["start"]) else 0


def mark(p, k, s, approval=False):
    day = date.fromisoformat(k)
    check(day.isoformat() == k and k >= p["start"] and s in statuses)
    approved = any(r["day"] == k and r["status"] == "Approved" for r in p["requests"])
    check(not approved or s == "Permitted", "Approved leave is reserved.")
    check(approval or day <= today(), "Cannot mark future attendance.")
    p["days"][k] = s
    check(balance(p, k) >= 0, "No leave remaining.")
    offbank(p, str(today()))


earn = [
    "Salary",
    "Increment",
    "Bonus",
    "Allowances",
    "Arrears",
    "Additional payments",
    "Gifts",
    "Deposit refund",
    "Retention payout",
]
cuts = [
    "Advances",
    "Other deductions",
    "Unpaid absence",
    "Serious penalty",
    "Employee PF",
    "Security deposit",
]
company = [
    "Employer PF",
    "ESIC employee covered",
    "ESIC employer covered",
    "Retention accrued",
]
lines = earn + cuts + company


def calculate(p, m, values):
    age = index(m) - index(p["start"])
    check(age >= 0, "Select a month after joining or the joining month.")
    days = [s for k, s in p["days"].items() if k.startswith(m)]
    salary = D(values.get("Salary", p["salary"]))
    pf = salary if p["pf"] else D(0)
    prior = [(k, v) for k, v in p["slips"].items() if k < m]
    deposit = sum(D(v["Security deposit"]) - D(v["Deposit refund"]) for k, v in prior)
    retained = sum(D(v["Retention accrued"]) for k, v in prior if k[:4] == m[:4])
    defaults = {
        "Salary": salary,
        "Unpaid absence": salary * days.count("Absent") / 26,
        "Serious penalty": D(p["penalty"]) * days.count("Serious"),
        "Employee PF": pf * D(".12"),
        "Employer PF": pf * D(".13"),
        "Security deposit": p["deposit"] if age < 3 else 0,
        "Deposit refund": max(0, deposit) if age == 24 else 0,
        "Retention accrued": 2000,
        "Retention payout": retained + D(values.get("Retention accrued", 2000))
        if m.endswith("-12")
        else 0,
    }
    a = {k: money(values.get(k, defaults.get(k, 0))) for k in lines}
    a["Net pay"] = str(sum(D(a[k]) for k in earn) - sum(D(a[k]) for k in cuts))
    return a


def report(tab, p, m, day, span):
    if tab == "Attendance":
        begin = day - timedelta(days=day.weekday())
        rows = [
            [k, v]
            for k, v in sorted(p["days"].items(), reverse=True)
            if (
                k.startswith(m)
                if span == "Month"
                else begin <= date.fromisoformat(k) < begin + timedelta(days=7)
                if span == "Week"
                else k == str(day)
            )
        ]
        return ["Date", "Status"], rows
    if tab == "Deployment":
        return ["Location", "Client", "Dog", "Start", "End"], p["jobs"]
    if tab == "Payslips":
        return ["Month", "Item", "INR"], [
            [m, k, v] for k, v in p["slips"].get(m, {}).items()
        ]
    return [], []


def export(fmt, title, headers, rows):
    out = BytesIO()
    if fmt == "xlsx":
        w = Workbook()
        for row in [headers] + rows:
            w.active.append(row)
            for cell in w.active[w.active.max_row]:
                cell.data_type = "s"
        w.save(out)
    else:
        style = getSampleStyleSheet()
        t = Table(
            [
                [Paragraph(escape(str(x)), style["Normal"]) for x in row]
                for row in [headers] + rows
            ],
            colWidths=[450 / len(headers)] * len(headers),
            repeatRows=1,
        )
        t.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), "#bde9dc"),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]
            )
        )
        SimpleDocTemplate(out).build([Paragraph(escape(title), style["Heading2"]), t])
    out.seek(0)
    return send_file(
        out, download_name="PDC-" + title.split()[0] + "." + fmt, as_attachment=True
    )


tabs = ["Attendance", "Payslips", "Deployment", "Requests", "Accounts"]


def authorize(ok):
    if not ok:
        abort(403)


def mutate(c, me, u, p, f, manager, admin, m):
    op = f["op"]
    uid = u["id"]
    if op == "password":
        authorize(uid == me["id"] or (manager and (admin or u["role"] == "Employee")))
        check(len(f["password"]) >= 8, "Use at least eight characters.")
        c.execute(
            "update people set pw=?,version=version+1 where id=?",
            (generate_password_hash(f["password"]), uid),
        )
    elif op == "mark":
        if not manager:
            authorize(
                f["day"] == str(today())
                and f["status"] in statuses[:2]
                and f["day"] not in p["days"]
            )
        mark(p, f["day"], f["status"])
    elif op == "request":
        authorize(uid == me["id"] and me["role"] == "Employee")
        check(f["kind"] in ["Leave", "General"] and f["note"].strip())
        day = ""
        if f["kind"] == "Leave":
            day = f["day"]
            check(date.fromisoformat(day) >= today() and day >= p["start"])
            check(balance(p, day) > 0, "No leave remaining.")
            check(
                not any(
                    r["day"] == day and r["status"] != "Rejected" for r in p["requests"]
                ),
                "Already requested.",
            )
        p["requests"].append(
            {
                "day": day,
                "kind": f["kind"],
                "note": f["note"],
                "status": "Pending",
                "sent": str(today()),
            }
        )
    else:
        authorize(manager)
        if op == "add":
            authorize(admin or f["role"] == "Employee")
            person(
                c,
                f["login"].strip(),
                f["name"].strip(),
                f["role"],
                f["password"],
                f["start"],
                f["salary"],
            )
            return f["login"].strip()
        if op == "deactivate":
            authorize(uid != me["id"] and (admin or u["role"] == "Employee"))
            c.execute("update people set active=0 where id=?", (uid,))
            p["exit"] = str(today())
        elif op == "settings":
            for k in ["salary", "penalty", "deposit"]:
                p[k] = money(f[k])
            p["pf"] = "pf" in f
        elif op == "decision":
            r = p["requests"][int(f["row"])]
            check(r["status"] == "Pending" and f["choice"] in ["Approved", "Rejected"])
            if r["day"] and f["choice"] == "Approved":
                mark(p, r["day"], "Permitted", True)
            r["status"] = f["choice"]
        elif op == "job":
            job = [f[k].strip() for k in ["Location", "Client", "Dog", "Start", "End"]]
            check(
                all(job[:4])
                and (
                    not job[4]
                    or date.fromisoformat(job[4]) >= date.fromisoformat(job[3])
                )
            )
            date.fromisoformat(job[3])
            if f["row"] == "":
                p["jobs"].append(job)
            else:
                p["jobs"][int(f["row"])] = job
        elif op == "freeze":
            check(m not in p["slips"], "Payslip is already final.")
            check(f["month"] == m)
            slip = calculate(p, m, {k: f[k] for k in lines if f.get(k)})
            if f.get("net"):
                slip["Net pay"] = money(f["net"])
            p["slips"][m] = slip
        elif op == "import":
            try:
                sheet = load_workbook(
                    request.files["file"], read_only=True, data_only=True
                ).active
                rows = sheet.values
                head = next(rows)
                check(head[:2] == ("Date", "Status"))
                for row in rows:
                    k, s = row[:2]
                    if k is None and s is None:
                        continue
                    mark(p, str(k)[:10], s)
            except Exception as e:
                raise ValueError(
                    "Check Excel dates, statuses and leave limits. No rows imported."
                ) from e
        else:
            abort(400)
    c.execute("update people set data=? where id=?", (json.dumps(p), uid))
    return uid


@app.after_request
def private(resp):
    resp.headers["Cache-Control"] = "no-store"
    resp.headers["X-Frame-Options"] = "DENY"
    return resp


@app.route("/", methods=["GET", "POST"])
def home():
    import decimal

    token = session.setdefault("token", secrets.token_urlsafe())
    f = request.form
    post = request.method == "POST"
    if post:
        authorize(f.get("token") == token)
    with db() as c:
        if post:
            c.execute("begin immediate")
        people = c.execute("select * from people order by name").fetchall()
        me = next(
            (
                u
                for u in people
                if u["id"] == session.get("id")
                and u["version"] == session.get("version")
                and u["active"]
            ),
            None,
        )
        if post and f["op"] == "logout":
            session.clear()
            return redirect("/")
        if not me:
            if post:
                if not people and f["op"] == "setup":
                    try:
                        person(
                            c,
                            f["login"].strip(),
                            f["name"].strip(),
                            "Admin",
                            f["password"],
                            str(today()),
                            0,
                        )
                        c.execute(
                            "insert into audit(actor,target,action,changes) values(?,?,'setup','Admin')",
                            (f["login"], f["login"]),
                        )
                        return redirect("/")
                    except ValueError as e:
                        c.rollback()
                        flash(str(e))
                        return redirect("/")
                user = next(
                    (
                        u
                        for u in people
                        if u["id"] == f.get("login", "").strip() and u["active"]
                    ),
                    None,
                )
                if user and check_password_hash(user["pw"], f.get("password", "")):
                    session.clear()
                    session.update(id=user["id"], version=user["version"])
                    return redirect("/")
                flash("Check your login and password.")
            return render_template("index.html", token=token, setup=not people)
        admin = me["role"] == "Admin"
        manager = me["role"] != "Employee"
        users = [
            u
            for u in people
            if admin or u["id"] == me["id"] or manager and u["role"] == "Employee"
        ]
        u = next(
            (u for u in users if u["id"] == request.args.get("id", me["id"])), None
        )
        authorize(u is not None)
        p = json.loads(u["data"])
        tab = request.args.get("tab", tabs[0])
        span = request.args.get("span", "Month")
        try:
            day = date.fromisoformat(request.args.get("day", str(today())))
            m = day.isoformat()[:7]
            check(day.year >= 1900 and tab in tabs)
        except ValueError:
            abort(400)
        if post:
            try:
                authorize(u["active"] or f["op"] == "add")
                target = mutate(c, me, u, p, f, manager, admin, m)
                changes = {k: v for k, v in f.items() if k not in ["password", "token"]}
                if f["op"] == "import":
                    old = json.loads(u["data"])["days"]
                    changes["days"] = {
                        k: v for k, v in p["days"].items() if old.get(k) != v
                    }
                c.execute(
                    "insert into audit(actor,target,action,changes) values(?,?,?,?)",
                    (me["id"], target, f["op"], json.dumps(changes)),
                )
                flash("Saved successfully.")
            except (
                ValueError,
                IndexError,
                decimal.InvalidOperation,
                sqlite3.IntegrityError,
            ) as e:
                c.rollback()
                flash(
                    str(e)
                    if isinstance(e, ValueError)
                    else "Check your entries and login ID."
                )
            return redirect(request.full_path)
        headers, rows = report(tab, p, m, day, span)
        fmt = request.args.get("export")
        if fmt:
            authorize(headers and (fmt == "pdf" or manager and fmt == "xlsx"))
            return export(
                fmt,
                tab + " • " + u["name"] + " • " + (m if tab == "Payslips" else ""),
                headers,
                rows,
            )
        draft = (
            calculate(p, m, {})
            if tab == "Payslips"
            and manager
            and u["active"]
            and m >= p["start"][:7]
            and m not in p["slips"]
            else None
        )
        return render_template(
            "index.html",
            token=token,
            me=me,
            users=users,
            u=u,
            p=p,
            tab=tab,
            tabs=tabs,
            manager=manager,
            admin=admin,
            roles=roles,
            day=day,
            m=m,
            span=span,
            now=str(today()),
            headers=headers,
            rows=rows,
            unpaid=sum(v == "Absent" and k.startswith(m) for k, v in p["days"].items()),
            draft=draft,
            groups=[
                ("Earnings", earn),
                ("Deductions", cuts),
                ("Company contributions", company),
            ],
            statuses=statuses,
            left=balance(p, str(today())),
            offs=offbank(p, str(today())),
        )


init()
if __name__ == "__main__":
    app.run(port=5000)
