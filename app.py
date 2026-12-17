import mimetypes, re, secrets, smtplib, ssl, threading, time, json, random
from email.message import EmailMessage
from email.utils import make_msgid
from flask import Flask, request, jsonify, render_template_string, session, redirect
from openpyxl import load_workbook

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 20 * 1024 * 1024
# FIX: stricter regex — rejects "a@b..com" while still allowing subdomains
EMAIL_RE = re.compile(r"^[^@\s,;<>]+@[A-Za-z0-9]([A-Za-z0-9-]*[A-Za-z0-9])?(\.[A-Za-z0-9]([A-Za-z0-9-]*[A-Za-z0-9])?)+$")

SUPPRESSION_FILE = "suppression.json"
# NOTE: adjust to 2000 if you sign in with a Google Workspace account
DAILY_LIMITS = {"smtp.gmail.com": 500, "smtp.office365.com": 10000}

app.secret_key = secrets.token_hex(32)
app.config["SESSION_COOKIE_SAMESITE"] = "Strict"
accounts = {}
jobs = {}          # FIX: one job per session instead of one global job
lock = threading.Lock()

def account():
    return accounts.get(session.get("id"))

def myjob():
    return jobs.setdefault(session["id"],
        {"running": False, "total": 0, "sent": 0, "failed": [], "stop": False})

# ---------- suppression list (persisted) ----------
def suppression():
    try:
        with open(SUPPRESSION_FILE) as fh:
            return set(json.load(fh))
    except (FileNotFoundError, json.JSONDecodeError):
        return set()

def add_suppression(emails):
    s = suppression()
    s.update(m.lower() for m in emails)
    with open(SUPPRESSION_FILE, "w") as fh:
        json.dump(sorted(s), fh)

@app.post("/suppress")
def save_suppression():
    if not account():
        return jsonify(message="Session expired. Refresh the page and sign in."), 401
    emails = [e for e in re.split(r"[,\s;]+", request.form.get("list", "")) if EMAIL_RE.match(e)]
    add_suppression(emails)
    return jsonify(message=f"List saved — {len(suppression())} addresses will never be emailed.")

@app.route("/login", methods=["GET", "POST"])
def login():
    error = ""
    if request.method == "POST":
        host = request.form["host"]
        cfg = {"host": host, "port": "587" if "office365" in host else "465",
               "sender": request.form["sender"].strip(), "password": request.form["password"]}
        try:
            connect(cfg).quit()
            session["id"] = secrets.token_hex(16)
            accounts[session["id"]] = cfg
            return redirect("/")
        except Exception as e:
            time.sleep(1)  # slow down brute-force attempts
            error = explain(e)
    return render_template_string(LOGIN, error=error)

@app.post("/logout")
def logout():
    sid = session.pop("id", None)
    j = jobs.get(sid)
    if not j or not j["running"]:      # keep the job visible if a send is in flight
        jobs.pop(sid, None)
    return redirect("/login")

def read_recipients():
    f = request.files.get("excel")
    if not f or not f.filename.lower().endswith(".xlsx"):
        raise ValueError("Choose an .xlsx file.")
    name_col, mail_col = int(request.form["name_col"]), int(request.form["email_col"])
    first_row = int(request.form["first_row"])
    if min(name_col, mail_col, first_row) < 1:
        raise ValueError("Column and row numbers start at 1.")
    suppressed = suppression()
    people, skipped, blocked, seen = [], 0, 0, set()
    for row in load_workbook(f, read_only=True, data_only=True).active.iter_rows(min_row=first_row, values_only=True):
        cell = lambda c: str(row[c - 1]).strip() if c <= len(row) and row[c - 1] else ""
        name, mail = " ".join(cell(name_col).split()), cell(mail_col)
        if not EMAIL_RE.match(mail):
            if name or mail:
                skipped += 1
        elif mail.lower() in suppressed:
            blocked += 1
        elif mail.lower() in seen:
            skipped += 1
        else:
            seen.add(mail.lower())
            people.append((name or "there", mail))
    if not people:
        raise ValueError("No valid email addresses found. Check the column numbers.")
    return people, skipped, blocked

def build(sender, name, to, cfg, files):
    msg = EmailMessage()
    msg["From"], msg["To"] = sender, to
    msg["Subject"] = cfg["subject"].replace("{name}", name)
    msg["Message-ID"] = make_msgid(domain=sender.split("@")[-1])          # FIX: missing Message-ID
    msg["List-Unsubscribe"] = f"<mailto:{sender}?subject=unsubscribe>"    # NEW: unsubscribe header
    msg.set_content(cfg["body"].replace("{name}", name))
    if cfg.get("html"):                                                   # NEW: optional HTML part
        msg.add_alternative(cfg["html"].replace("{name}", name), subtype="html")
    for filename, data in files:
        main, sub = (mimetypes.guess_type(filename)[0] or "application/octet-stream").split("/")
        msg.add_attachment(data, maintype=main, subtype=sub, filename=filename)
    return msg

def connect(cfg):
    first = int(cfg["port"])
    ports = [first] + [p for p in (465, 587) if p != first]
    password = cfg["password"].replace(" ", "") if "gmail" in cfg["host"] else cfg["password"]
    for i, port in enumerate(ports):
        try:
            ctx = ssl.create_default_context()
            if port == 465:
                s = smtplib.SMTP_SSL(cfg["host"], port, timeout=20, context=ctx)
            else:
                s = smtplib.SMTP(cfg["host"], port, timeout=20)
                s.starttls(context=ctx)
            s.login(cfg["sender"], password)
            return s
        except smtplib.SMTPAuthenticationError:
            raise
        except OSError as e:
            print("Port", port, "failed:", repr(e), flush=True)
            if i == len(ports) - 1:
                raise

def explain(e):
    if isinstance(e, smtplib.SMTPAuthenticationError):
        return "Login rejected. For Gmail, use a 16-character App Password, not your normal password."
    if isinstance(e, (smtplib.SMTPServerDisconnected, TimeoutError, ConnectionError)):
        return f"Could not reach the mail server ({e}). Try a mobile hotspot, or pause your VPN or antivirus mail scanning."
    return str(e)

def send_all(cfg, people, files, delay, j):
    server = None
    try:
        server = connect(cfg)
        for i, (name, mail) in enumerate(people):
            if j["stop"]:                                   # NEW: stop button support
                j["failed"].append("Stopped — remaining recipients were not emailed.")
                break
            msg = build(cfg["sender"], name, mail, cfg, files)
            for attempt in (1, 2):                          # FIX: retry once after reconnect
                try:
                    server.send_message(msg)
                    j["sent"] += 1
                    break
                except smtplib.SMTPServerDisconnected:
                    if attempt == 1:
                        server = connect(cfg)
                    else:
                        j["failed"].append(f"{mail}: connection lost twice")
                except Exception as e:
                    j["failed"].append(f"{mail}: {e}")
                    break
            if i < len(people) - 1:                         # NEW: jittered delay (human-like pacing)
                time.sleep(delay + random.uniform(0, delay * 0.5))
    except Exception as e:
        app.logger.exception("Sending stopped")
        j["failed"].append(f"Stopped: {explain(e)}")
    finally:
        j["running"] = False
        if server:
            try: server.quit()
            except Exception: pass

@app.post("/stop")
def stop():
    if not account():
        return jsonify(message="Session expired. Refresh the page and sign in."), 401
    j = myjob()
    if not j["running"]:
        return jsonify(message="Nothing is sending right now.")
    j["stop"] = True
    return jsonify(message="Stopping — the remaining emails will be cancelled.")

@app.post("/<action>")
def handle(action):
    if not account():
        return jsonify(message="Session expired. Refresh the page and sign in."), 401
    try:
        people, skipped, blocked = read_recipients()
        if action == "preview":
            msg = f"{len(people)} recipients, {skipped} rows skipped (invalid or duplicate)"
            if blocked:
                msg += f", {blocked} on the unsubscribe list"
            return jsonify(message=msg + ".", lines=[f"{n}  <{m}>" for n, m in people[:10]])
        cfg = dict(account(), subject=request.form["subject"].strip(),
                   body=request.form["body"].strip(),
                   html=request.form.get("html", "").strip())
        if not cfg["subject"] or not cfg["body"]:
            raise ValueError("Fill in the subject and message.")
        files = [(fl.filename, fl.read()) for fl in request.files.getlist("attachments") if fl.filename]
        if action == "test":
            with connect(cfg) as s:
                s.send_message(build(cfg["sender"], people[0][0], cfg["sender"], cfg, files))
            return jsonify(message=f"Test sent to {cfg['sender']}. Check your inbox.")
        if action != "send":
            raise ValueError("Unknown action.")
        limit = DAILY_LIMITS.get(cfg["host"])
        if limit and len(people) > limit:                   # NEW: provider daily-limit guard
            raise ValueError(f"{len(people)} recipients exceeds the ~{limit}/day limit of this provider. "
                             "Split the file and send in batches.")
        delay = max(float(request.form.get("delay") or 2), 0.5)
        secs = int(len(people) * delay * 1.25)              # NEW: duration estimate (incl. jitter)
        est = f"~{secs // 60} min {secs % 60} s" if secs >= 60 else f"~{secs} s"
        j = myjob()
        with lock:
            if j["running"]:
                raise ValueError("A send is already running.")
            j.update(running=True, total=len(people), sent=0, failed=[], stop=False)
        threading.Thread(target=send_all, args=(cfg, people, files, delay, j), daemon=True).start()
        return jsonify(message=f"Sending started ({est} at this delay).", started=True)
    except Exception as e:
        return jsonify(message=explain(e)), 400

@app.get("/status")
def status():
    if not account():
        return "", 401
    return jsonify(myjob())

@app.get("/")
def index():
    if not account():
        return redirect("/login")
    return render_template_string(PAGE, user=account()["sender"],
                                  supp="\n".join(sorted(suppression())))

PAGE = r"""<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Bulk Mailer</title>
<script>
try{var t=localStorage.getItem('theme')}catch(e){t=null}
if(!t)t=matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light';
document.documentElement.dataset.theme=t;
</script>
<style>
:root{color-scheme:light;--bg:#f5f7fb;--card:#ffffff;--ink:#14213d;--mute:#5a6782;--line:#ccd5e6;--blue:#1f46b8;--red:#c8353d;--field:#ffffff;--ph:#7c88a5;--shadow:0 8px 24px #1f46b81a;--grad:linear-gradient(120deg,#1f46b8,#4a6fe3)}
html[data-theme=dark]{color-scheme:dark;--bg:#0b0f19;--card:#121826;--ink:#e6eaf2;--mute:#94a3b8;--line:#2b3648;--blue:#60a5fa;--red:#ef4444;--field:#0b0f19;--ph:#64748b;--shadow:0 8px 24px #00000073;--grad:linear-gradient(120deg,#1d4ed8,#3b82f6)}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.5 'Segoe UI',system-ui,sans-serif;transition:background .25s,color .25s}
header{background:var(--card);padding:18px max(16px,calc((100% - 1040px)/2));border-bottom:6px solid;border-image:repeating-linear-gradient(135deg,var(--red) 0 14px,transparent 14px 22px,var(--blue) 22px 36px,transparent 36px 44px) 6}
.hrow{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap}
h1{margin:0;font-size:26px}header p{margin:2px 0 0;color:var(--mute)}
header button{margin:0}
.hbtns{display:flex;gap:8px;align-items:center}
.ico{padding:8px 12px;font-size:15px;border-radius:8px}
main{max-width:1072px;margin:auto;padding:16px;display:grid;gap:16px;grid-template-columns:minmax(0,3fr) minmax(0,2fr)}
@media(max-width:760px){main{grid-template-columns:1fr}}
section{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:16px;margin-bottom:16px;box-shadow:var(--shadow)}
h2{margin:0 0 8px;font-size:17px}
label{display:block;margin:10px 0 0;font-weight:600;font-size:13px}
input,select,textarea{display:block;width:100%;margin-top:4px;padding:9px;font:15px 'Segoe UI',system-ui,sans-serif;color:inherit;background:var(--field);border:1px solid var(--line);border-radius:6px}
::placeholder{color:var(--ph)}
:focus-visible{outline:2px solid var(--blue);outline-offset:1px}
.row{display:flex;gap:10px;flex-wrap:wrap}.row>label{flex:1;min-width:120px}
button{margin:12px 8px 0 0;padding:10px 18px;font:600 14px 'Segoe UI',system-ui,sans-serif;border-radius:6px;cursor:pointer;border:1px solid var(--blue);background:transparent;color:var(--blue)}
button.main{background:var(--grad);border-color:transparent;color:#fff}button:disabled{opacity:.5;cursor:wait}
aside{position:sticky;top:12px;align-self:start}
@media(max-width:760px){aside{position:static}}
.mute{color:var(--mute);font-size:13px}progress{width:100%;height:12px;accent-color:var(--blue)}
pre{white-space:pre-wrap;overflow-wrap:anywhere;max-height:240px;overflow:auto;margin:8px 0 0}
/* email-style preview */
.mail{border:1px solid var(--line);border-radius:10px;overflow:hidden;background:var(--bg)}
.mh{padding:10px 12px;border-bottom:1px solid var(--line);font-size:13px}
.mh .r{display:flex;gap:8px;padding:2px 0;overflow-wrap:anywhere}
.mh .k{color:var(--mute);flex:0 0 62px}
.mh #ps{font-weight:600}
#pv{padding:12px 14px;white-space:pre-wrap;overflow-wrap:anywhere}
</style>
<header><div class="hrow"><div><h1>Bulk Mailer</h1><p>Signed in as {{ user }}</p></div>
<div class="hbtns"><button type="button" id="theme" class="ico" title="Switch light/dark theme">🌙</button>
<form method="post" action="/logout"><button>Sign out</button></form></div></div></header>
<main><form id="f">
<section><h2>Recipients</h2>
<label>Excel file (.xlsx)<input type="file" name="excel" accept=".xlsx" required></label>
<div class="row"><label>Name column<input type="number" name="name_col" value="1" min="1"></label>
<label>Email column<input type="number" name="email_col" value="2" min="1"></label>
<label>First data row<input type="number" name="first_row" value="2" min="1"></label></div>
<button type="button" data-a="preview">Preview recipients</button></section>
<section><h2>Message</h2>
<label>Subject<input name="subject" placeholder="e.g. Invitation for {name}"></label>
<label>Message ({name} is replaced)<textarea name="body" rows="9" placeholder="Dear {name}, ..."></textarea></label>
<label>HTML version (optional — sent as the rich part)<textarea name="html" rows="4" placeholder="Leave empty to send plain text only"></textarea></label>
<label>Attachments<input type="file" name="attachments" multiple></label><div class="mute" id="files"></div></section>
<section><h2>Unsubscribe list</h2>
<p class="mute">Addresses here are skipped on every send. Paste emails (one per line or comma-separated) from people who asked to stop receiving mail.</p>
<textarea name="list" rows="4" placeholder="someone@example.com">{{ supp }}</textarea>
<button type="button" data-a="suppress">Save list</button></section>
<section><h2>Send</h2>
<label>Seconds between emails<input name="delay" type="number" value="2" min="0.5" step="0.5"></label>
<button type="button" data-a="test">Send test to me</button>
<button type="button" data-a="stop">Stop sending</button>
<button type="button" class="main" data-a="send">Send to all</button></section>
</form>
<aside><section><h2>Email preview</h2>
<div class="mail"><div class="mh">
<div class="r"><span class="k">From</span><span>{{ user }}</span></div>
<div class="r"><span class="k">To</span><span>ansafff</span></div>
<div class="r"><span class="k">Subject</span><span id="ps"></span></div>
</div><div id="pv"></div></div>
<div class="mute" style="margin-top:6px">{name} appears as “ansafff” in this preview.</div></section>
<section><h2>Activity</h2><progress id="bar" value="0" max="1"></progress><pre id="out" role="status">Choose an Excel file to begin.</pre></section></aside></main>
<script>
const f=document.getElementById('f'),$=id=>document.getElementById(id),out=$('out'),sendBtn=f.querySelector('[data-a=send]');
let asked=false,polling=false;
const PREVIEW_NAME='ansafff';
const draw=()=>{const n=PREVIEW_NAME;
  $('ps').textContent=f.subject.value.replaceAll('{name}',n);
  $('pv').textContent=f.body.value.replaceAll('{name}',n);};
f.subject.oninput=f.body.oninput=draw;draw();
f.attachments.onchange=()=>{const a=[...f.attachments.files],mb=a.reduce((t,x)=>t+x.size,0)/1048576;
  $('files').textContent=a.length?`${a.map(x=>x.name).join(', ')} (${mb.toFixed(1)} MB)${mb>18?' is too large. Keep it under 18 MB.':''}`:''};
/* ---------- theme toggle ---------- */
const th=$('theme');
const setT=t=>{document.documentElement.dataset.theme=t;
  try{localStorage.setItem('theme',t)}catch(e){}
  th.textContent=t==='dark'?'☀️':'🌙'};
th.onclick=()=>setT(document.documentElement.dataset.theme==='dark'?'light':'dark');
setT(document.documentElement.dataset.theme);
/* ---------- rest of app ---------- */
const lock=v=>f.querySelectorAll('button').forEach(b=>b.disabled=v);
async function poll(){
  polling=true;
  try{
    const s=await (await fetch('/status')).json();
    $('bar').max=s.total||1;$('bar').value=s.sent+s.failed.length;
    out.textContent=`Sent ${s.sent} of ${s.total}, failed ${s.failed.length}${s.running?' (sending)':' (finished)'}\n${s.failed.join('\n')}`;
    if(s.running) setTimeout(poll,1500); else {polling=false;lock(false)}
  }catch(e){out.textContent='Lost contact with the server.';polling=false;lock(false)}
}
f.querySelectorAll('button').forEach(b=>b.onclick=async()=>{
  const a=b.dataset.a;
  if(a==='send'&&!asked){asked=true;b.textContent='Click again to confirm';return}
  asked=false;sendBtn.textContent='Send to all';
  lock(true);out.textContent='Working...';
  let body=new FormData(f),started=false;
  if(a==='stop')body=new FormData();
  if(a==='suppress'){body=new FormData();body.append('list',f.list.value)}
  try{
    const r=await (await fetch('/'+a,{method:'POST',body})).json();
    out.textContent=[r.message,...(r.lines||[])].join('\n');
    if(r.started){started=true;poll()}
    else if(a==='stop'&&r.message.startsWith('Stopping')&&!polling) poll();
  }catch(e){out.textContent='Request failed. Check that the server is running and attachments are small enough.'}
  if(!started&&!polling) lock(false);
});
</script>
"""
LOGIN = r"""<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>Sign in - Bulk Mailer</title>
<script>
try{var t=localStorage.getItem('theme')}catch(e){t=null}
if(!t)t=matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light';
document.documentElement.dataset.theme=t;
</script>
<style>
:root{color-scheme:light;--bg:linear-gradient(135deg,#dfe8ff,#f7f9fd 55%,#ffe4e6);--card:#ffffff;--ink:#14213d;--mute:#5a6782;--line:#ccd5e6;--field:#ffffff;--grad:linear-gradient(120deg,#1f46b8,#4a6fe3);--red:#c8353d;--blue:#1f46b8;--stripe:#ffffff;--shadow:0 20px 50px #14213d26}
html[data-theme=dark]{color-scheme:dark;--bg:linear-gradient(135deg,#0b0f19,#141a2e 55%,#1e1433);--card:#121826;--ink:#e6eaf2;--mute:#94a3b8;--line:#2b3648;--field:#0b0f19;--grad:linear-gradient(120deg,#1d4ed8,#3b82f6);--red:#ef4444;--blue:#60a5fa;--stripe:#121826;--shadow:0 20px 50px #000000b3}
*{box-sizing:border-box}
body{margin:0;min-height:100vh;display:grid;place-items:center;padding:16px;font:15px 'Segoe UI',system-ui,sans-serif;color:var(--ink);background:var(--bg)}
form{width:100%;max-width:380px;background:var(--card);border-radius:18px;overflow:hidden;box-shadow:var(--shadow)}
.stripe{height:10px;background:repeating-linear-gradient(135deg,var(--red) 0 14px,var(--stripe) 14px 22px,var(--blue) 22px 36px,var(--stripe) 36px 44px)}
.in{padding:28px}h1{margin:0}p{color:var(--mute)}
label{display:block;margin-top:14px;font-weight:600;font-size:13px}
input,select{width:100%;margin-top:5px;padding:11px;font:inherit;border:1px solid var(--line);border-radius:8px;background:var(--field);color:var(--ink)}
button{width:100%;margin-top:22px;padding:12px;font:600 15px 'Segoe UI',sans-serif;color:#fff;border:0;border-radius:8px;cursor:pointer;background:var(--grad)}
.err{color:#b3232c}
html[data-theme=dark] .err{color:#f87171}
#theme{position:fixed;top:14px;right:14px;width:auto;margin:0;padding:8px 12px;border-radius:999px;border:1px solid var(--line);background:var(--card);color:var(--ink);cursor:pointer;font-size:16px}
</style>
<button type="button" id="theme" title="Switch light/dark theme">🌙</button>
<form method="post"><div class="stripe"></div><div class="in"><h1>Bulk Mailer</h1><p>Sign in to your email account</p>
{% if error %}<p class="err" role="alert">{{ error }}</p>{% endif %}
<label>Provider<select name="host"><option value="smtp.gmail.com">Gmail</option><option value="smtp.office365.com">Microsoft 365</option></select></label>
<label>Email<input name="sender" type="email" required></label>
<label>App password<input name="password" type="password" required autocomplete="off"></label>
<button>Sign in</button><p>Gmail needs an <a href="https://myaccount.google.com/apppasswords" target="_blank" rel="noopener">App Password</a>.</p></div></form>
<script>
const th=document.getElementById('theme');
const setT=t=>{document.documentElement.dataset.theme=t;
  try{localStorage.setItem('theme',t)}catch(e){}
  th.textContent=t==='dark'?'☀️':'🌙'};
th.onclick=()=>setT(document.documentElement.dataset.theme==='dark'?'light':'dark');
setT(document.documentElement.dataset.theme);
</script>"""

if __name__ == "__main__":
    print("Bulk Mailer version 5 — light/dark theme", flush=True)
    app.run(host="127.0.0.1", port=5000)