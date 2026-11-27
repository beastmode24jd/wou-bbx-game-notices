#!/usr/bin/env python3
"""
Western Oregon Basketball - Gameday Document Generator (web version)
====================================================================

A web form in front of cli/gameday.py. The .docx is built in memory and sent
straight to the browser as a download; nothing is written to the server's disk.
Needs only Python 3.8+.

    python3 web/server.py                 # http://127.0.0.1:8000
    HOST=0.0.0.0 PORT=8080 python3 web/server.py
    BASE_PATH=/adx/tools/gameday python3 web/server.py   # served under a sub-path
"""

import argparse
import html
import io
import os
import subprocess
import sys
import tempfile
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "cli"))
import gameday  # noqa: E402

MAX_BODY = 64 * 1024
# One LibreOffice conversion at a time: it shares one profile and a Pi can't do many at once.
# PDF download is off unless ENABLE_PDF=1 (needs LibreOffice; see README "PDF DOWNLOADS").
PDF_ENABLED = os.environ.get("ENABLE_PDF") == "1"
PDF_LOCK = threading.Lock()
PDF_PROFILE = os.path.join(tempfile.gettempdir(), "lo-profile")


def to_pdf(docx):
    """Convert .docx bytes to PDF bytes with LibreOffice. The working files live in a
    temp folder that is deleted straight away (in Docker /tmp is in memory)."""
    if not PDF_LOCK.acquire(timeout=60):
        raise RuntimeError("The PDF maker is busy. Please try again in a minute.")
    try:
        with tempfile.TemporaryDirectory() as d:
            src = os.path.join(d, "doc.docx")
            with open(src, "wb") as fh:
                fh.write(docx)
            subprocess.run(["soffice", "--headless", "--norestore", f"-env:UserInstallation=file://{PDF_PROFILE}",
                            "--convert-to", "pdf", "--outdir", d, src],
                           check=True, timeout=120, capture_output=True)
            with open(os.path.join(d, "doc.pdf"), "rb") as fh:
                return fh.read()
    except FileNotFoundError:  # soffice not installed (e.g. running outside Docker)
        raise RuntimeError("PDF download isn't available on this server. Use the .docx download.")
    except (subprocess.SubprocessError, OSError):
        raise RuntimeError("Couldn't create the PDF. Please try again, or use the .docx download.")
    finally:
        PDF_LOCK.release()
# URL prefix when served under a sub-path, e.g. /adx/tools/gameday (no trailing slash)
BASE = os.environ.get("BASE_PATH", "").rstrip("/")
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "wouwolves_logo.svg"), "rb") as fh:
    FAVICON = fh.read()

FORM = """<!doctype html>
<html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Gameday Document Generator</title>
<link rel="icon" type="image/svg+xml" href="{base}/favicon.svg">
<style>
 :root{color-scheme:dark;--bg:#121214;--panel:#1c1c20;--line:#3a3a42;--text:#e8e8ec;--muted:#a0a0aa;--accent:#e2383f;--bad:#ff6b6b}
 body{font-family:system-ui,sans-serif;max-width:42rem;margin:2rem auto;padding:0 1rem;background:var(--bg);color:var(--text)}
 h1{font-size:1.4rem;color:var(--accent)}
 label{display:block;margin:.6rem 0 .2rem;font-weight:600}
 label.req::after{content:" *";color:var(--accent)}
 input,select,textarea{width:100%;padding:.45rem;box-sizing:border-box;font:inherit;background:var(--panel);color:var(--text);border:1px solid var(--line);border-radius:4px}
 input:focus,select:focus,textarea:focus{outline:2px solid var(--accent);outline-offset:0}
 input:disabled,fieldset:disabled{opacity:.45}
 input[type=radio],input[type=checkbox]{width:auto;accent-color:var(--accent)}
 .opt{font-weight:normal}
 .row{display:flex;flex-wrap:wrap;gap:0 1rem}.row>div{flex:1 1 11rem;min-width:0}
 fieldset{margin-top:1rem;border:1px solid var(--line);border-radius:6px}
 legend{color:var(--muted)}
 .hint{font-weight:normal;color:var(--muted);font-size:.9em}
 .bad{border-color:var(--bad)!important}
 .msg{display:block;min-height:1.1em;color:var(--bad);font-size:.85em}
 .err,.ok{padding:.6rem;margin-bottom:1rem;border-radius:4px}
 .err{background:#3a1416;border:1px solid var(--bad)}
 .ok{background:#13301c;border:1px solid #3fb950}
 .actions{display:flex;gap:.5rem;flex:none}
 button:disabled{opacity:.6;cursor:wait}
 .buttons{display:flex;flex-wrap:wrap;gap:.6rem;margin-top:1rem}.buttons button{margin:0}
 button.secondary{background:transparent;color:var(--text);border:1px solid var(--line)}
 button.secondary:hover{border-color:var(--accent)}
 button{margin-top:1rem;padding:.6rem 1.4rem;font:inherit;background:var(--accent);color:#fff;border:0;border-radius:4px;cursor:pointer}
 .top{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:0 1rem}
 .top h1{margin:1rem 0;flex:1 1 14rem}
 .top h1 .sub{color:var(--text);font-weight:600;font-size:.8em}
 footer{margin:2.5rem 0 1.5rem;padding-top:1rem;border-top:1px solid var(--line);color:var(--muted);font-size:.85em;text-align:center}
 .top .actions{margin-bottom:1rem}
 .help-btn{margin:0;padding:.45rem .9rem;background:transparent;color:var(--text);border:1px solid var(--line)}
 @media (max-width:30rem){.top .wide{display:none}.top h1{font-size:1.2rem}}
 .help-btn:hover{border-color:var(--accent)}
 dialog.panel{margin:0 0 0 auto;height:100dvh;max-height:none;max-width:none;width:min(30rem,100vw);box-sizing:border-box;padding:0 1.25rem 2rem;
  background:var(--panel);color:var(--text);border:0;border-left:1px solid var(--line);overflow-y:auto;line-height:1.5}
 dialog.panel[open]{animation:slide .2s ease-out}
 dialog.panel::backdrop{background:rgba(0,0,0,.6)}
 @keyframes slide{from{transform:translateX(100%)}}
 @media (prefers-reduced-motion:reduce){dialog.panel[open]{animation:none}}
 .panel-head{position:sticky;top:0;background:var(--panel);display:flex;justify-content:space-between;align-items:center;padding:1rem 0 .5rem;border-bottom:1px solid var(--line)}
 .panel-head h2{margin:0;font-size:1.2rem;color:var(--accent)}
 .panel h3{font-size:1rem;margin:1.4rem 0 .3rem}
 .panel ul,.panel ol{padding-left:1.2rem;margin:.3rem 0}.panel li{margin:.25rem 0}
 .panel code{background:var(--bg);padding:.05rem .3rem;border-radius:3px;font-size:.9em;word-break:break-all}
 .close{margin:0;padding:.2rem .7rem;font-size:1.3rem;line-height:1;background:transparent;border:1px solid var(--line);color:var(--text)}
 p.legend{color:var(--muted);font-size:.9em}
</style></head><body>
<div class="top">
 <h1>Western Oregon Basketball<br><span class="sub">Gameday Document Generator</span></h1>
 <div class="actions">
 <button type="button" class="help-btn" id="reset_btn">&#8634; Reset</button>
 <button type="button" class="help-btn" id="help_open" aria-haspopup="dialog" aria-controls="help">&#9432; <span class="wide">About &amp; </span>Help</button>
 </div>
</div>
<div id="status" role="status" aria-live="polite">{error}</div>
<p class="legend"><span style="color:var(--accent)">*</span> required</p>
<form id="f" method="post" action="{base}/generate" novalidate>
 <label for="sport" class="req">Sport</label>
 <select id="sport" name="sport" required><option>MBB</option><option>WBB</option></select>

 <div class="row">
  <div><label for="away" class="req">Away team (full name)</label>
   <input id="away" name="away" placeholder="e.g. Central Washington" required><small class="msg"></small></div>
  <div><label for="away_abbr">Abbreviation <span class="hint">(file name only)</span></label>
   <input id="away_abbr" name="away_abbr" placeholder="e.g. CWU" pattern="[A-Za-z0-9]{2,5}" maxlength="5"
    data-msg="2&ndash;5 letters/numbers, e.g. CWU"><small class="msg"></small></div>
 </div>

 <fieldset><legend>Neutral site</legend>
  <label class="opt"><input type="checkbox" id="neutral" name="neutral" value="1"> This is a neutral site game</label>
  <div class="row">
   <div><label for="home">Home team</label>
    <input id="home" name="home" class="ns" placeholder="e.g. Western Oregon"><small class="msg"></small></div>
   <div><label for="home_abbr">Abbreviation <span class="hint">(file name only)</span></label>
    <input id="home_abbr" name="home_abbr" class="ns" placeholder="e.g. WOU" pattern="[A-Za-z0-9]{2,5}" maxlength="5"
     data-msg="2&ndash;5 letters/numbers, e.g. WOU"><small class="msg"></small></div>
  </div>
  <div class="row">
   <div><label for="venue" class="req">Venue</label>
    <input id="venue" name="venue" class="ns" value="Wolves Athletic Center" placeholder="e.g. Wolves Athletic Center" required><small class="msg"></small></div>
   <div><label for="city" class="req">City, State</label>
    <input id="city" name="city" class="ns" value="Monmouth, OR" placeholder="e.g. Monmouth, OR" required
     pattern=".+,\\s*[A-Za-z]{2}" data-msg="Use City, ST, e.g. Monmouth, OR"><small class="msg"></small></div>
  </div>
 </fieldset>

 <div class="row">
  <div><label for="date" class="req">Game date</label><input id="date" name="date" type="date" required><small class="msg"></small></div>
  <div><label for="time" class="req">Scheduled tip-off</label><input id="time" name="time" type="time" value="19:00" required><small class="msg"></small></div>
 </div>

 <div class="row">
  <div><label for="of" class="req">Games at this site today</label>
   <input id="of" name="of" type="number" min="1" max="10" step="1" value="1" required><small class="msg"></small></div>
  <div><label for="game" id="game_lbl">Which game is this?</label>
   <input id="game" name="game" type="number" min="1" step="1" value="1"><small class="msg"></small></div>
 </div>

 <fieldset id="anthem_box"><legend>National anthem (first/single games only)</legend>
  <span class="hint" id="anthem_hint">The anthem adds 2 minutes, so a 7:00 pm scheduled tip actually tips at 7:02.</span>
  <label class="opt"><input type="radio" name="anthem" value="not_included" checked> The tip-off time entered is the normal scheduled tip (add the anthem minutes)</label>
  <label class="opt"><input type="radio" name="anthem" value="included"> I already added the anthem minutes to the tip-off time</label>
 </fieldset>

 <div class="row">
  <div><label for="ref" class="req">Referee</label><input id="ref" name="ref" required><small class="msg"></small></div>
  <div><label for="u1" class="req">U1</label><input id="u1" name="u1" required><small class="msg"></small></div>
  <div><label for="u2" class="req">U2</label><input id="u2" name="u2" required><small class="msg"></small></div>
 </div>

 <label for="notes">Additional notes <span class="hint">(one per line)</span></label>
 <textarea id="notes" name="notes" rows="3"></textarea>

 <div class="buttons">
  <button type="submit" name="format" value="docx">Download .docx</button>
  <button type="submit" name="format" value="pdf" class="pdf-only">Download PDF</button>
  <button type="button" class="secondary" id="reset_btn2">&#8634; Reset form</button>
 </div>
</form>
<footer>This is a public internal tool built for Western Oregon Athletics</footer>
<dialog class="panel" id="help" aria-labelledby="help_title">
 <div class="panel-head"><h2 id="help_title">About this tool</h2>
  <button type="button" class="close" id="help_close" aria-label="Close help">&times;</button></div>

 <h3>What it does</h3>
 <p>This tool creates the Western Oregon basketball gameday document as a Word file (.docx), ready
 to print or share with the game crew. Fill in the game details and it builds the document from the
 official MBB or WBB template. It adds the teams, date, venue and officials, and it works out the
 actual time for every step of the pregame countdown from the tip-off time.</p>
 <p>Download it as a Word file (.docx)<span class="pdf-only"> or a PDF</span>. The file goes straight to your computer, and nothing you enter is saved on the server.</p>

 <h3>How to use it</h3>
 <ol>
  <li>Pick the <b>sport</b> (MBB or WBB) and enter the <b>away team</b>.</li>
  <li>Tick <b>neutral site</b> only if Western Oregon isn't hosting.</li>
  <li>Enter the <b>game date</b> and the <b>scheduled tip-off</b> time.</li>
  <li>Set how many <b>games are at this site today</b> and which one this is.</li>
  <li>For a first or single game, answer the <b>national anthem</b> question.</li>
  <li>Enter the <b>Referee, U1 and U2</b>, add any notes, and click <b>Download .docx</b><span class="pdf-only"> or <b>Download PDF</b></span>.</li>
 </ol>
 <p>Fields marked <span style="color:var(--accent)">*</span> are required. If something needs fixing,
 the field turns red and says what's wrong.</p>

 <h3>Team names and abbreviations</h3>
 <p>The full team names are used in the document title, e.g. <i>CENTRAL WASHINGTON at WESTERN OREGON</i> (or <i>CENTRAL WASHINGTON vs WESTERN OREGON</i> at a neutral site).
 The abbreviations (2&ndash;5 letters or numbers, e.g. CWU) are only used in the file name. They're optional:
 if you leave one blank, the full name is used instead. Western Oregon is always WOU.</p>

 <h3>Neutral site games</h3>
 <p>Tick the box, then enter the home team, venue and city. The venue and city default to
 Wolves Athletic Center and Monmouth, OR, so change them for an away venue. If you leave the home team
 blank, Western Oregon is used. &ldquo;Neutral Site&rdquo; is added to the notes line automatically.</p>

 <h3>Doubleheaders and multi-game days</h3>
 <ul>
  <li><b>Game 1 (or a single game)</b> uses the full pregame template with the 90:00 countdown and the national anthem.</li>
  <li><b>Game 2 or later</b> uses the Second+ template. That one has no anthem, so the anthem question is greyed out.</li>
  <li>&ldquo;Game X of Y&rdquo; is added to the notes line automatically.</li>
 </ul>

 <h3>The national anthem question</h3>
 <p>The anthem adds 2 minutes before tip-off. If the game is scheduled for 7:00 pm, the ball actually goes up at 7:02.</p>
 <ul>
  <li><b>Normal scheduled tip</b> (the usual answer): enter the time from the schedule, e.g. 7:00. The document
   shows 7:00 pm as the scheduled time and 7:02 as the actual tip-off in the timing table.</li>
  <li><b>Already added</b>: choose this only if the time you entered already includes the 2 minutes, e.g.
   you entered 7:02. The tool subtracts them, so the document still shows a 7:00 pm scheduled tip.</li>
 </ul>

 <h3>How the pregame times are worked out</h3>
 <ul>
  <li><b>First or single game:</b> the 90:00 pregame clock starts 95 minutes before the scheduled tip
   and hits 0:00 five minutes before it. Each row of the table gets its actual time. For a 7:00 pm game:
   clock starts 5:25 pm, the anthem is at 6:55, player intros at 6:57, and tip-off at 7:02.</li>
  <li><b>Second or later game:</b> the start procedure depends on when the previous game ends. For a 7:00 pm
   game: if it ends before 6:35 pm, set the clock to run out at 6:55 pm. If it ends at 6:35 or later, put
   20:00 on the clock.</li>
 </ul>
 <p>The table shows times in 24-hour format (e.g. 18:55:00).</p>

 <h3>Additional notes</h3>
 <p>Put one note per line, e.g. <i>Senior Night</i>. All notes appear on a single line under the date, separated by
 &ldquo;|&rdquo;, after any automatic notes, e.g. <i>Game 1 of 2 | Neutral Site | Senior Night</i>.
 If there are no notes, the line is removed.</p>

 <h3>The downloaded file</h3>
 <p>It's named <code>YYYY-MM-DD_SPORT_AwayAtHome_GamedayDoc.docx</code><span class="pdf-only"> (or <code>.pdf</code>)</span>, e.g.
 <code>2026-11-20_MBB_CWUAtWOU_GamedayDoc.docx</code>.</p>
 <ul>
  <li><b>.docx</b> is a normal Word document, so you can open it and make last-minute changes by hand.</li>
  <li class="pdf-only"><b>PDF</b> is ready to print or email as is. It uses a font very close to the one in Word, so it may look slightly different.</li>
 </ul>
 <p>The form keeps what you typed after a download, <span class="pdf-only">so you can grab the other format too</span><span class="docx-only">so you can make a similar document</span>. Use <b>Reset</b> to start a new game.</p>

 <!-- Hidden for now; remove the "hidden" attributes to show this section again -->
 <h3 hidden>Need a template change?</h3>
 <p hidden>The layout and wording come from the official Word templates. To change something that appears in every
 document, like a pregame step or a phone number, ask the tool's administrator to update the template.</p>
</dialog>
<script>
(() => {
  const f = document.getElementById("f"), $ = id => document.getElementById(id);
  const fields = [...f.querySelectorAll("input:not([type=radio]):not([type=checkbox]),select")];
  const touched = new Set();
  const help = $("help");
  $("help_open").addEventListener("click", () => help.showModal());
  $("help_close").addEventListener("click", () => help.close());
  help.addEventListener("click", e => {  // click on the dimmed area outside the panel
    const r = help.getBoundingClientRect();
    if (e.target === help && (e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom)) help.close();
  });

  function message(el) {
    if (el.disabled) return "";
    const v = el.value.trim();
    if (el.required && !v) return "Required";
    if (!v) return "";
    if (el.validity.patternMismatch) return el.dataset.msg;
    if (el.validity.badInput || el.validity.rangeUnderflow || el.validity.rangeOverflow || el.validity.stepMismatch)
      return el.validationMessage;
    if (el.id === "game" && +v > +$("of").value) return "Can't be more than the number of games (" + $("of").value + ")";
    return "";
  }
  function show(el) {
    const m = message(el), box = el.parentElement.querySelector(".msg");
    el.classList.toggle("bad", !!m);
    el.setAttribute("aria-invalid", !!m);
    if (box) box.textContent = m;
    return !m;
  }
  function sync() {  // rules that depend on other fields
    const ns = $("neutral").checked;
    f.querySelectorAll(".ns").forEach(el => { el.disabled = !ns; });
    const multi = +$("of").value > 1;
    $("game").required = multi;
    $("game").disabled = !multi;
    $("game_lbl").classList.toggle("req", multi);
    // Second+ templates have no anthem, so the server ignores this answer for them
    const later = multi && +$("game").value > 1;
    $("anthem_box").disabled = later;
    $("anthem_hint").textContent = later
      ? "Not used: there is no anthem before a second or later game."
      : "The anthem adds 2 minutes, so a 7:00 pm scheduled tip actually tips at 7:02.";
    fields.forEach(el => { if (touched.has(el)) show(el); });
  }
  fields.forEach(el => {
    el.addEventListener("blur", () => { touched.add(el); show(el); });
    el.addEventListener("input", () => { if (touched.has(el)) show(el); sync(); });
  });
  $("neutral").addEventListener("change", sync);
  const status = $("status"), submitBtns = f.querySelectorAll("button[type=submit]");
  function say(cls, text) {
    status.innerHTML = "";
    if (!text) return;
    const d = document.createElement("div"); d.className = cls; d.textContent = text; status.append(d);
  }
  function resetForm() {
    f.reset();  // back to the page's defaults (venue, city, 7:00 pm, 1 game...)
    touched.clear();
    fields.forEach(el => { el.classList.remove("bad"); el.removeAttribute("aria-invalid"); });
    f.querySelectorAll(".msg").forEach(m => { m.textContent = ""; });
    sync();
  }
  for (const id of ["reset_btn", "reset_btn2"])
    $(id).addEventListener("click", () => { resetForm(); say(); window.scrollTo(0, 0); });

  f.addEventListener("submit", async e => {
    e.preventDefault();
    fields.forEach(el => touched.add(el));
    const bad = fields.filter(el => !show(el));
    if (bad.length) { bad[0].focus(); return; }
    // Fetch the file ourselves so a server-side error doesn't wipe what was typed.
    const fmt = (e.submitter && e.submitter.value) || "docx";
    const body = new URLSearchParams(new FormData(f));
    body.set("format", fmt);
    submitBtns.forEach(b => { b.disabled = true; });
    say("ok", fmt === "pdf" ? "Making the PDF\u2026 this can take a few seconds." : "");
    try {
      const res = await fetch(f.action, { method: "POST", body });
      if (!res.ok) {
        const page = new DOMParser().parseFromString(await res.text(), "text/html");
        const msg = page.querySelector(".err");
        say("err", msg ? msg.textContent : "Something went wrong (error " + res.status + "). Please try again.");
        window.scrollTo(0, 0);
        return;
      }
      const name = (/filename="([^"]+)"/.exec(res.headers.get("Content-Disposition") || "") || [])[1] || "GamedayDoc." + fmt;
      const url = URL.createObjectURL(await res.blob());
      const a = document.createElement("a");
      a.href = url; a.download = name; document.body.append(a); a.click(); a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 10000);
      say("ok", "Downloaded " + name + ".");
      window.scrollTo(0, 0);
    } catch (err) {
      say("err", "Couldn't reach the server. Check your connection and try again.");
    } finally {
      submitBtns.forEach(b => { b.disabled = false; });
    }
  });
  sync();
})();
</script>
</body></html>
"""


def form_page(error=""):
    box = f'<div class="err">{html.escape(error)}</div>' if error else ""
    # Hide whichever wording/buttons don't apply (PDF on or off)
    hide = ".docx-only" if PDF_ENABLED else ".pdf-only"
    page = FORM.replace("</style>", f" {hide}{{display:none!important}}\n</style>", 1)
    return page.replace("{base}", html.escape(BASE)).replace("{error}", box).encode("utf-8")


def args_from_form(fields):
    """Turn the posted form into the same argparse.Namespace the CLI builds."""
    def get(name):
        v = fields.get(name, [""])[0].strip()
        return v or None  # blank = not given, like leaving the CLI flag off

    notes = [n.strip() for n in (get("notes") or "").splitlines() if n.strip()]
    return argparse.Namespace(
        sport=get("sport"), away=get("away"), away_abbr=get("away_abbr"),
        date=get("date"), time=get("time"), ref=get("ref"), u1=get("u1"), u2=get("u2"),
        of=get("of"), game=get("game"), neutral=bool(get("neutral")),
        home=get("home"), home_abbr=get("home_abbr"), venue=get("venue"), city=get("city"),
        note=notes, anthem_included=get("anthem") == "included",
        anthem_not_included=get("anthem") != "included",
        no_prompt=True, no_prompt_notes=True, output=None,
    )


class Handler(BaseHTTPRequestHandler):
    timeout = 30  # drop clients that stall mid-request so they can't tie up threads
    def send(self, code, body, ctype="text/html; charset=utf-8", headers=()):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in headers:
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path.split("?")[0] in (BASE or "/", BASE + "/"):
            self.send(200, form_page())
        elif self.path == BASE + "/favicon.svg":
            self.send(200, FAVICON, "image/svg+xml", [("Cache-Control", "public, max-age=86400")])
        else:
            self.send(404, b"Not found", "text/plain")

    def do_POST(self):
        if self.path != BASE + "/generate":
            return self.send(404, b"Not found", "text/plain")
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = -1
        if not 0 <= length <= MAX_BODY:
            return self.send(413, b"Bad or too large request", "text/plain")
        fields = parse_qs(self.rfile.read(length).decode("utf-8", "replace"))
        try:
            # gather() reports bad input with ValueError and missing input with sys.exit()
            info = gameday.gather(args_from_form(fields))
            buf = io.BytesIO()
            gameday.build_document(info["template"], info, buf)
        except (ValueError, SystemExit) as e:
            return self.send(400, form_page(str(e)))
        name = gameday.default_filename(info)
        if fields.get("format", [""])[0] == "pdf":
            if not PDF_ENABLED:
                return self.send(400, form_page("PDF download is turned off. Use the .docx download."))
            try:
                body = to_pdf(buf.getvalue())
            except RuntimeError as e:
                return self.send(503, form_page(str(e)))
            return self.send(200, body, "application/pdf",
                             [("Content-Disposition", f'attachment; filename="{name[:-5]}.pdf"')])
        self.send(200, buf.getvalue(),
                  "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                  [("Content-Disposition", f'attachment; filename="{name}"')])


if __name__ == "__main__":
    host, port = os.environ.get("HOST", "127.0.0.1"), int(os.environ.get("PORT", "8000"))
    print(f"Serving on http://{host}:{port}")
    ThreadingHTTPServer((host, port), Handler).serve_forever()
