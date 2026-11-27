#!/usr/bin/env python3
"""
Western Oregon Basketball - Gameday Document Generator
======================================================

Fills in one of the Word templates in the "templates" folder with the details
of an upcoming game and saves a new .docx. Needs only Python 3.8+.

Run with no arguments to be asked for each detail:

    python3 gameday.py

Or pass details on the command line (anything left out will be asked for):

    python3 gameday.py --sport MBB --away "Saint Martin's" --away-abbr SMU --date 11/20/2026 \
        --time 7pm --ref "Jane Doe" --u1 "John Roe" --u2 "Sam Poe" \
        --game 1 --of 2 --note "Senior Night"

Run `python3 gameday.py --help` for every option.
"""

import argparse
import datetime as dt
import html
import os
import re
import sys
import zipfile
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_DIR = os.path.join(HERE, "templates")

# Template files: <SPORT>_1-S.docx = first/single game, <SPORT>_2.docx = second+ game
TEMPLATES = {
    ("MBB", "first"): "MBB_1-S_Gameday_Doc.docx",
    ("MBB", "second"): "MBB_2_Gameday_Doc.docx",
    ("WBB", "first"): "WBB_1-S_Gameday_Doc.docx",
    ("WBB", "second"): "WBB_2_Gameday_Doc.docx",
}

DEFAULT_HOME = "Western Oregon"
DEFAULT_HOME_ABBR = "WOU"

# The pregame clock runs out this many minutes before the scheduled tip
# (90:00 clock starts 95 minutes before tip -> hits 0:00 5 minutes before tip).
PREGAME_CLOCK_ENDS_BEFORE_TIP = 5

NEUTRAL_NOTE = "Neutral Site"
NOTE_SEPARATOR = " | "

# AP-style months (matches "Feb." in the documents; March-July are not abbreviated)
AP_MONTHS = ["Jan.", "Feb.", "March", "April", "May", "June", "July",
             "Aug.", "Sept.", "Oct.", "Nov.", "Dec."]


# --------------------------------------------------------------------------- #
#  Parsing / formatting helpers
# --------------------------------------------------------------------------- #
def parse_date(text):
    text = text.strip()
    today = dt.date.today()
    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%m-%d-%Y", "%b %d %Y",
                "%B %d %Y", "%b %d, %Y", "%B %d, %Y"):
        try:
            return dt.datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    for fmt in ("%m/%d", "%m-%d", "%b %d", "%B %d"):  # no year -> next occurrence
        try:
            d = dt.datetime.strptime(f"{text} {today.year}", fmt + " %Y").date()
            return d if d >= today else d.replace(year=today.year + 1)
        except ValueError:
            pass
    raise ValueError(f"Couldn't understand the date '{text}'. Try 11/20/2026.")


def parse_time(text):
    """Accepts 7pm, 7:30 pm, 7:02PM, 19:30, or a bare 7 / 7:30 (assumed pm)."""
    t = text.strip().lower().replace(".", "").replace(" ", "")
    m = re.fullmatch(r"(\d{1,2})(?::(\d{2}))?(am|pm|a|p)?", t)
    if not m:
        raise ValueError(f"Couldn't understand the time '{text}'. Try 7pm or 7:30 pm.")
    hour, minute, ampm = int(m.group(1)), int(m.group(2) or 0), m.group(3)
    if minute > 59 or hour > 23 or (ampm and not 1 <= hour <= 12):
        raise ValueError(f"'{text}' isn't a valid time.")
    if ampm:
        hour = hour % 12 + (12 if ampm.startswith("p") else 0)
    elif hour < 12:
        hour = 12 if hour == 12 else hour + 12  # bare "7" -> 7 pm
    return dt.time(hour, minute)


def parse_yes_no(text):
    v = text.strip().lower()
    if v in ("y", "yes", "true", "1"):
        return True
    if v in ("n", "no", "false", "0"):
        return False
    raise ValueError("Please answer y or n.")


def parse_clock(text):
    """'20:00' -> timedelta(minutes=20)"""
    m = re.search(r"(\d{1,3}):(\d{2})", text)
    if not m:
        return None
    return dt.timedelta(minutes=int(m.group(1)), seconds=int(m.group(2)))


def parse_allotted(text):
    """'2-min' -> timedelta(minutes=2)"""
    m = re.search(r"(\d+(?:\.\d+)?)\s*-?\s*min", text, re.I)
    return dt.timedelta(minutes=float(m.group(1))) if m else dt.timedelta(0)


def fmt_date(d):
    return f"{AP_MONTHS[d.month - 1]} {d.day}, {d.year}"


def fmt_tip_time(t):
    h = t.hour % 12 or 12
    return f"{h}:{t.minute:02d} {'pm' if t.hour >= 12 else 'am'}"


def hms(t):
    """24-hour HH:MM:SS for the timing tables."""
    return t.strftime("%H:%M:%S")


# --------------------------------------------------------------------------- #
#  Low-level Word XML editing
#  Word often splits one visible phrase across several <w:t> pieces, so all
#  find/replace happens on a paragraph's combined text.
# --------------------------------------------------------------------------- #
P_RE = re.compile(r"<w:p\b[^>]*>.*?</w:p>", re.S)
T_RE = re.compile(r"<w:t(?:\s[^>]*)?>(.*?)</w:t>", re.S)
TR_RE = re.compile(r"<w:tr\b.*?</w:tr>", re.S)
TC_RE = re.compile(r"<w:tc\b.*?</w:tc>", re.S)
TBL_RE = re.compile(r"<w:tbl>.*?</w:tbl>", re.S)


def text_of(xml):
    return "".join(html.unescape(m.group(1)) for m in T_RE.finditer(xml))


def para_replace(pxml, old, new, count=1):
    """Replace text inside one paragraph, even when it spans several runs."""
    done = 0
    while count is None or done < count:
        nodes = [(m.start(), m.end(), html.unescape(m.group(1))) for m in T_RE.finditer(pxml)]
        full = "".join(n[2] for n in nodes)
        idx = full.find(old)
        if idx < 0:
            break
        end = idx + len(old)
        pos, edits, placed = 0, [], False
        for s, e, txt in nodes:
            a, b = pos, pos + len(txt)
            pos = b
            if a >= end or b <= idx:  # this piece isn't part of the match
                continue
            before = txt[:idx - a] if a < idx else ""
            after = txt[end - a:] if b > end else ""
            edits.append((s, e, before + ("" if placed else new) + after))
            placed = True
        for s, e, txt in reversed(edits):
            pxml = pxml[:s] + f'<w:t xml:space="preserve">{escape(txt)}</w:t>' + pxml[e:]
        done += 1
    return pxml, done


def doc_replace(xml, old, new, count=1):
    total = 0

    def repl(m):
        nonlocal total
        if count is not None and total >= count:
            return m.group(0)
        p, n = para_replace(m.group(0), old, new, None if count is None else count - total)
        total += n
        return p

    return P_RE.sub(repl, xml), total


# --------------------------------------------------------------------------- #
#  Filling in the template
# --------------------------------------------------------------------------- #
def fill_title_block(xml, info):
    out_notes = []

    def fix(m):
        p = m.group(0)
        txt = text_of(p)
        if "{OPPONENT}" in txt:
            title = re.search(r"[^\n]*\{OPPONENT\}", txt).group(0)
            # "AWAY at HOME" for a home game; "AWAY vs HOME" at a neutral site
            joiner = "vs" if info["neutral"] else "at"
            p, _ = para_replace(p, title, f'{info["away"].upper()} {joiner} {info["home"].upper()}')
            # Date line, written out as:  Date • Time • Venue • City, ST
            # Parts are found by content, so the template's own order doesn't matter.
            old = next((t for t in map(text_of, p.split("<w:br/>")) if "{Mon}" in t), None)
            if old:
                rest = [s.strip() for s in old.split("•") if "{Mon}" not in s and "{Time}" not in s]
                venue = info["venue"] or (rest[0] if rest else "")
                city = info["city"] or (rest[1] if len(rest) > 1 else "")
                line = " • ".join(x for x in [fmt_date(info["date"]), fmt_tip_time(info["scheduled_tip"]),
                                              venue, city] if x)
                p, _ = para_replace(p, old, line)
            # Additional notes line
            notes = info["notes_line"]
            p, n = para_replace(p, "Additional Notes", notes)
            if n and not notes:
                # drop the now-empty line: remove the empty run and the line break before it
                p = re.sub(r'<w:r>(?:(?!</w:r>).)*<w:t xml:space="preserve"></w:t></w:r>', "", p, count=1, flags=re.S)
                i = p.rfind("<w:br/>")
                if i >= 0:
                    p = p[:i] + p[i + len("<w:br/>"):]
            out_notes.append(n)
        return p

    xml = P_RE.sub(fix, xml)
    if not out_notes:
        print("  ! Warning: couldn't find the '{OPPONENT}' title line in the template.")
    return xml


def fill_officials(xml, info):
    names = {"Referee:": info["ref"], "U1:": info["u1"], "U2:": info["u2"]}

    def fix(m):
        p = m.group(0)
        label = text_of(p).strip()
        if label in names:
            rpr = re.search(r"<w:r\b[^>]*>(<w:rPr>.*?</w:rPr>)?", p, re.S)
            rpr = (rpr.group(1) or "") if rpr else ""
            rpr = re.sub(r"<w:b(?:Cs)?/>", "", rpr)  # names not bold
            run = f'<w:r>{rpr}<w:t xml:space="preserve"> {escape(names[label])}</w:t></w:r>'
            p = p[: p.rfind("</w:p>")] + run + "</w:p>"
        return p

    return P_RE.sub(fix, xml)


def fill_tables(xml, info, report):
    tip = dt.datetime.combine(info["date"], info["scheduled_tip"])
    clock_end = tip - dt.timedelta(minutes=PREGAME_CLOCK_ENDS_BEFORE_TIP)

    def fill_table(tm):
        tbl = tm.group(0)
        if "XX:XX:XX" not in text_of(tbl):
            return tbl
        rows = TR_RE.findall(tbl)
        header = [text_of(c).strip().upper() for c in TC_RE.findall(rows[0])]

        # ---- Second+ game start procedure:  Before X -> Expire at Y ; X or later -> 20:00
        if "Before" in text_of(tbl) or "or later" in text_of(tbl):
            warmup = None
            for r in rows:
                if "or later" in text_of(r):
                    warmup = parse_clock(text_of(TC_RE.findall(r)[-1]))
            warmup = warmup or dt.timedelta(minutes=20)
            cutoff = clock_end - warmup

            def fix_row(r):
                cells = TC_RE.findall(r)
                for c in cells:
                    t = text_of(c)
                    if "XX:XX:XX" in t:
                        when = clock_end if "expire" in t.lower() else cutoff
                        r = r.replace(c, doc_replace(c, "XX:XX:XX", hms(when), None)[0])
                report.append("  " + "  |  ".join(text_of(c).strip() for c in TC_RE.findall(r)))
                return r

            report.append("Second+ Pregame Start Procedure:")
            return TR_RE.sub(lambda m: fix_row(m.group(0)), tbl)

        # ---- First/single game pregame timing table
        col_clock = header.index("GAME CLOCK") if "GAME CLOCK" in header else 1
        col_allot = header.index("ALLOTTED") if "ALLOTTED" in header else 2
        cursor = clock_end  # time when the next 0:00 segment (anthem, intros...) starts
        report.append("Pregame Timing:")

        def fix_row(r):
            nonlocal cursor
            cells = TC_RE.findall(r)
            texts = [text_of(c).strip() for c in cells]
            if not any("XX:XX:XX" in t for t in texts):
                return r
            action = texts[-1].lower()
            clock = parse_clock(texts[col_clock]) if col_clock < len(texts) else None
            if "tip" in action:
                when = cursor
            elif clock is not None and clock.total_seconds() == 0:
                when = cursor
                cursor += parse_allotted(texts[col_allot]) if col_allot < len(texts) else dt.timedelta(0)
            elif clock is not None:
                when = clock_end - clock
            else:
                print(f"  ! Warning: couldn't work out a time for row '{' / '.join(texts)}'")
                return r
            for c in cells:
                if "XX:XX:XX" in text_of(c):
                    r = r.replace(c, doc_replace(c, "XX:XX:XX", hms(when), None)[0])
            report.append(f"  {hms(when)}  {texts[col_clock]:>6}  {texts[-1]}")
            return r

        return TR_RE.sub(lambda m: fix_row(m.group(0)), tbl)

    return TBL_RE.sub(fill_table, xml)


def template_has_anthem(path):
    with zipfile.ZipFile(path) as z:
        return "anthem" in text_of(z.read("word/document.xml").decode("utf-8")).lower()


def anthem_minutes(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    for r in TR_RE.findall(xml):
        cells = [text_of(c) for c in TC_RE.findall(r)]
        if any("anthem" in c.lower() for c in cells):
            for c in cells:
                a = parse_allotted(c)
                if a:
                    return a
    return dt.timedelta(minutes=2)


def build_document(template_path, info, out_path):
    report = []
    with zipfile.ZipFile(template_path) as zin:
        entries = [(i, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item, data in entries:
            if item.filename.endswith("/"):
                continue
            if item.filename == "word/document.xml":
                xml = data.decode("utf-8")
                xml = fill_title_block(xml, info)
                xml = fill_officials(xml, info)
                xml = fill_tables(xml, info, report)
                left = [p for p in ("XX:XX:XX", "{OPPONENT}", "{Mon}", "{Day}", "{Year}", "{Time}")
                        if p in text_of(xml)]
                if left:
                    print(f"  ! Warning: these placeholders were left unfilled: {', '.join(left)}")
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    return report


# --------------------------------------------------------------------------- #
#  Collecting the game details
# --------------------------------------------------------------------------- #
def ask(prompt, default=None, validator=None, required=True):
    while True:
        suffix = f" [{default}]" if default not in (None, "") else ""
        val = input(f"{prompt}{suffix}: ").strip()
        if not val and default is not None:
            val = str(default)
        if not val:
            if required:
                print("  (required)")
                continue
            return ""
        if validator:
            try:
                return validator(val)
            except ValueError as e:
                print(f"  {e}")
                continue
        return val


def parse_abbr(v):
    a = re.sub(r"\s+", "", v).upper()
    if not re.fullmatch(r"[A-Z0-9]{2,5}", a):
        raise ValueError("Abbreviation should be letters/numbers only, usually 3 (e.g. WIL, SMU, CWU).")
    return a


def name_for_file(team):
    """Full team name made file-name safe: "Saint Martin's" -> 'SaintMartins'."""
    words = re.sub(r"[^A-Za-z0-9 ]+", "", team).split()
    return "".join(w[:1].upper() + w[1:] for w in words) or "Team"


def team_abbr(team, given, label, interactive):
    """Abbreviation used in the file name. Western Oregon is always WOU.
    Leaving it blank (or only spaces) falls back to the full team name."""
    if given is not None and given.strip():
        return parse_abbr(given)
    if team.strip().lower() == DEFAULT_HOME.lower():
        return DEFAULT_HOME_ABBR
    if given is None and interactive:
        while True:
            val = input(f"{label} abbreviation for the file name (3 letters, e.g. WIL; "
                        f"Enter to skip): ").strip()
            if not val:
                break
            try:
                return parse_abbr(val)
            except ValueError as e:
                print(f"  {e}")
    return name_for_file(team)


def parse_sport(v):
    s = v.strip().lower().replace("'", "").replace("’", "")
    if s in ("mbb", "m", "men", "mens"):
        return "MBB"
    if s in ("wbb", "w", "women", "womens"):
        return "WBB"
    raise ValueError("Sport must be MBB or WBB.")


def positive_int(v):
    try:
        n = int(v)
    except ValueError:
        raise ValueError("Please enter a whole number.")
    if n < 1:
        raise ValueError("Must be 1 or more.")
    return n


def gather(args):
    interactive = not args.no_prompt

    def need(value, prompt, validator=None, default=None, required=True):
        if value is not None:
            return validator(value) if validator else value
        if not interactive:
            if default is not None:
                return validator(str(default)) if validator else default
            sys.exit(f"Missing required detail: {prompt}")
        return ask(prompt, default, validator, required)

    info = {}
    info["sport"] = need(args.sport, "Sport (MBB or WBB)", parse_sport)
    info["away"] = need(args.away, "Away team (full name)")
    info["away_abbr"] = team_abbr(info["away"], args.away_abbr, "Away team", interactive)
    info["date"] = need(args.date, "Game date (e.g. 11/20/2026)", parse_date)
    entered_tip = need(args.time, "Scheduled tip-off time (e.g. 7pm, 5:30 pm)", parse_time)
    info["ref"] = need(args.ref, "Referee")
    info["u1"] = need(args.u1, "Umpire 1 (U1)")
    info["u2"] = need(args.u2, "Umpire 2 (U2)")

    # --- Games at this site today
    info["of"] = need(args.of, "How many games at this site today?", positive_int, default=1)
    if info["of"] > 1:
        info["game"] = need(args.game, f"Which game is this one? (1-{info['of']})", positive_int)
    else:
        info["game"] = args.game and positive_int(args.game) or 1
    if info["game"] > info["of"]:
        sys.exit(f"Error: game {info['game']} of {info['of']} doesn't make sense.")
    info["order"] = "first" if info["game"] == 1 else "second"

    # --- Neutral site
    neutral = args.neutral or bool(args.home and args.home.strip().lower() != DEFAULT_HOME.lower())
    if not neutral and args.home is None and interactive and not args.neutral:
        neutral = ask("Neutral site game? (y/n)", "n", parse_yes_no)
    info["neutral"] = neutral
    if neutral:
        info["home"] = need(args.home, "Home team (full name)", default=DEFAULT_HOME)
        info["home_abbr"] = team_abbr(info["home"], args.home_abbr, "Home team", interactive)
        info["venue"] = need(args.venue, "Venue (arena name)")
        info["city"] = need(args.city, "City, State (e.g. Ellensburg, WA)")
    else:
        info["home"] = args.home or DEFAULT_HOME
        info["venue"] = args.venue  # None = keep whatever the template says
        info["city"] = args.city
        info["home_abbr"] = team_abbr(info["home"], args.home_abbr, "Home team", interactive)

    # --- Additional notes
    notes = list(args.note or [])
    if not notes and interactive and not args.no_prompt_notes:
        print("Additional notes (one per line, press Enter on a blank line to finish):")
        while True:
            n = input("  > ").strip()
            if not n:
                break
            notes.append(n)
    auto = []
    if info["of"] > 1:
        auto.append(f"Game {info['game']} of {info['of']}")
    if neutral:
        auto.append(NEUTRAL_NOTE)
    info["notes_line"] = NOTE_SEPARATOR.join(auto + notes)

    # --- Template + anthem adjustment
    tpl = os.path.join(TEMPLATE_DIR, TEMPLATES[(info["sport"], info["order"])])
    if not os.path.exists(tpl):
        sys.exit(f"Template not found: {tpl}")
    info["template"] = tpl
    info["scheduled_tip"] = entered_tip
    info["anthem_adjust"] = False
    if template_has_anthem(tpl):
        extra = anthem_minutes(tpl)
        mins = int(extra.total_seconds() // 60)
        actual = (dt.datetime.combine(info["date"], entered_tip) + extra).time()
        if args.anthem_included:
            included = True
        elif args.anthem_not_included:
            included = False
        elif interactive:
            print(f"\nThe National Anthem adds {mins} minutes, so a {fmt_tip_time(entered_tip)} "
                  f"scheduled tip actually tips at {fmt_tip_time(actual)}.")
            included = ask(f"Did you ALREADY add those {mins} minutes to the time you entered "
                           f"({fmt_tip_time(entered_tip)})? (y/n)", None, parse_yes_no)
        else:
            sys.exit("Missing required detail: use --anthem-not-included (normal) or --anthem-included "
                     "to say whether the anthem minutes are already in --time.")
        if included:
            info["scheduled_tip"] = (dt.datetime.combine(info["date"], entered_tip) - extra).time()
        info["anthem_adjust"] = True
        info["anthem_min"] = mins
    return info


def default_filename(info):
    # YYYY-MM-DD_SPORT_AwayAtHome_GamedayDoc.docx  (uses the team abbreviations)
    return f'{info["date"].isoformat()}_{info["sport"]}_{info["away_abbr"]}At{info["home_abbr"]}_GamedayDoc.docx'



def main():
    p = argparse.ArgumentParser(
        description="Create a Western Oregon basketball gameday document (.docx). "
                    "Any required detail you leave out will be asked for.")
    p.add_argument("--sport", help="MBB or WBB")
    p.add_argument("--away", help="Away team full name")
    p.add_argument("--away-abbr", help="Away team abbreviation, used in the file name (e.g. WIL)")
    p.add_argument("--date", help="Game date, e.g. 11/20/2026")
    p.add_argument("--time", help="Scheduled tip-off time, e.g. 7pm or 5:30 pm")
    p.add_argument("--ref", help="Referee")
    p.add_argument("--u1", help="Umpire 1")
    p.add_argument("--u2", help="Umpire 2")
    p.add_argument("--of", help="Number of games at this site today (default 1 = single game)")
    p.add_argument("--game", help="Which game this is (1 = first; 2+ uses the Second+ template)")
    p.add_argument("--neutral", action="store_true", help="Neutral site game")
    p.add_argument("--home", help=f"Home team full name (default {DEFAULT_HOME}; anything else = neutral site)")
    p.add_argument("--home-abbr", help=f"Home team abbreviation for the file name (default {DEFAULT_HOME_ABBR})")
    p.add_argument("--venue", help="Venue (neutral site games)")
    p.add_argument("--city", help="City, State (neutral site games)")
    p.add_argument("--note", action="append", help="Additional note (repeat for more than one)")
    a = p.add_mutually_exclusive_group()
    a.add_argument("--anthem-not-included", action="store_true",
                   help="First/single games: --time is the normal scheduled tip; add the anthem minutes")
    a.add_argument("--anthem-included", action="store_true",
                   help="First/single games: --time ALREADY includes the anthem minutes")
    p.add_argument("--no-prompt-notes", action="store_true", help="Don't ask for additional notes")
    p.add_argument("--no-prompt", action="store_true",
                   help="Never ask questions; fail if a required detail is missing")
    p.add_argument("-o", "--output", help="Output file name (default: auto-named in the current folder)")
    args = p.parse_args()

    try:
        info = gather(args)
    except (KeyboardInterrupt, EOFError):
        print("\nCancelled.")
        return 1
    except ValueError as e:
        sys.exit(f"Error: {e}")

    out = args.output or default_filename(info)
    if not out.lower().endswith(".docx"):
        out += ".docx"
    report = build_document(info["template"], info, out)

    print(f"\nCreated: {os.path.abspath(out)}")
    print(f"  Template:       {os.path.basename(info['template'])}")
    print(f"  Scheduled tip:  {fmt_tip_time(info['scheduled_tip'])}"
          + (f"  (+{info['anthem_min']} min anthem -> actual tip-off shown in table)"
             if info["anthem_adjust"] else ""))
    if info["notes_line"]:
        print(f"  Notes:          {info['notes_line']}")
    for line in report:
        print("  " + line)
    return 0


if __name__ == "__main__":
    sys.exit(main())
