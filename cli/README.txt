WESTERN OREGON BASKETBALL - GAMEDAY DOCUMENT GENERATOR
======================================================
Requires: Python 3.8 or newer (nothing else to install).

QUICK START - answers questions one at a time:
    python3 gameday.py          (Windows: py gameday.py)

ALL ON ONE LINE (anything left out is still asked):
    python3 gameday.py --sport MBB --away "Saint Martin's" --away-abbr SMU --date 11/20/2026 --time 7pm --ref "Jane Doe" --u1 "John Roe" --u2 "Sam Poe"

DOUBLEHEADERS / MULTI-GAME DAYS
    --of 2 --game 1   -> first-game template (with anthem), notes get "Game 1 of 2"
    --of 2 --game 2   -> Second+ template, notes get "Game 2 of 2"

NEUTRAL SITE
    --home "Central Washington" --home-abbr CWU --venue "Nicholson Pavilion" --city "Ellensburg, WA"
    (any home team other than Western Oregon = neutral site; or use --neutral)
    Notes automatically get "Neutral Site".

TEAM NAMES: full names go in the document; the abbreviations (--away-abbr,
--home-abbr) are used only in the file name. Western Oregon is always WOU.
Abbreviations are optional: leave one blank (press Enter) and the full team
name is used instead, e.g. 2026-11-20_MBB_SaintMartinsAtWOU_GamedayDoc.docx
File name: YYYY-MM-DD_SPORT_AwayAtHome_GamedayDoc.docx  e.g. 2026-11-09_WBB_WILAtWOU_GamedayDoc.docx

NOTES: --note "text" (repeat for more). Final line reads:
    Game X of Y | Neutral Site | your notes...

ANTHEM (first/single games): the anthem adds 2 minutes, so a 7:00 pm scheduled
tip actually tips at 7:02. The program asks if you already added the 2 minutes.
On the command line say --anthem-not-included (normal) or --anthem-included.

Other: -o NAME.docx sets the file name; --no-prompt never asks questions.
Full list: python3 gameday.py --help

TEMPLATES (templates folder) - edit them in Word any time:
  MBB_1-S_Gameday_Doc.docx   MBB first/single game
  MBB_2_Gameday_Doc.docx     MBB second+ game
  WBB_1-S_Gameday_Doc.docx   WBB first/single game
  WBB_2_Gameday_Doc.docx     WBB second+ game
Keep these placeholders so the program can find them:
  WESTERN OREGON vs {OPPONENT}           (whole line is replaced with "AWAY at HOME",
                                        or "AWAY vs HOME" at a neutral site)
  {Mon}. {Day}, {Year} • {Time} pm • Venue • City, ST
                                        (written out as Date • Time • Venue • City, ST)
  Additional Notes                      (replaced, or removed if there are none)
  Referee:  U1:  U2:                    (names are added after these)
  XX:XX:XX                              (actual times, worked out from tip-off)
Rows in the pregame table can be added/removed: times are worked out from the
GAME CLOCK and ALLOTTED columns (the 90:00 clock starts 95 min before tip).

SAMPLES (samples folder): example output made before the title changed to
"AWAY at HOME" and the time moved next to the date. Make new ones if you need
up-to-date examples.


WEB VERSION
===========
The same generator as a web page (web/server.py). Fill in the form, click
"Download .docx" and the file downloads to your computer. Nothing is saved on
the server. (A PDF download option exists but is turned off; see PDF DOWNLOADS
below.) It uses the templates in cli/templates, so template edits apply to
both versions.

FILES (in the project folder, one level above this cli folder):
  web/server.py           the web page and server (form, help text, checks)
  web/wouwolves_logo.svg  favicon (browser tab icon)
  web/fonts.conf, web/fix_font.py   font setup, only used when PDF is on
  Dockerfile, docker-compose.yml, .dockerignore   Docker setup for the Pi

RUN IT LOCALLY (Python 3.8+, from the project folder):
    python3 web/server.py                   -> open http://127.0.0.1:8000
    HOST=0.0.0.0 PORT=8080 python3 web/server.py   (reachable from other machines)
    BASE_PATH=/adx/tools/gameday python3 web/server.py
        -> serves under a sub-path: http://127.0.0.1:8000/adx/tools/gameday

THE FORM (dark theme, works on phones)
  - Heading: "Western Oregon Basketball" with "Gameday Document Generator"
    under it. The browser tab says "Gameday Document Generator". The footer
    says "This is a public internal tool built for Western Oregon Athletics".
  - Fields in order: sport, away team + abbreviation, neutral site box, date +
    tip-off, games at this site + which game, national anthem, Referee/U1/U2,
    additional notes.
  - Required fields have a red *. Problems show in red under the field when you
    leave it (blank required field, abbreviation not 2-5 letters/numbers, city
    not "City, ST", game number higher than the number of games). Download is
    blocked until they're fixed. The server checks everything again.
  - Neutral site box: its fields are greyed out until "neutral site" is ticked.
    Venue and City default to Wolves Athletic Center / Monmouth, OR (the same
    as the templates). A blank home team means Western Oregon.
  - "Which game is this?" is greyed out unless there is more than 1 game.
  - The national anthem box is greyed out for game 2 or later (the Second+
    templates have no anthem, so the answer isn't used).
  - "Download .docx" sits at the bottom (plus "Download PDF" when PDF is turned
    on). After a download a green "Downloaded <file name>" message shows and
    the form keeps what you typed, so you can make a similar document.
  - "Reset" (top right) and "Reset form" (bottom) clear the form back to its
    defaults. If the server rejects something, the error shows at the top and
    what you typed is kept.
  - "About & Help" (top right) opens a side panel explaining the tool and
    every field. That text is in web/server.py (the <dialog id="help"> block).
    If you change a template, for example the anthem length or the pregame
    steps, update the help text to match. The "Need a template change?"
    section is hidden there with "hidden" attributes; remove them to show it.
  - Favicon: web/wouwolves_logo.svg (served as <BASE_PATH>/favicon.svg).
    Rebuild the Docker image after replacing it.

HOST ON A RASPBERRY PI WITH DOCKER + CLOUDFLARE TUNNEL
1. Copy the whole project folder to the Pi, then from that folder run:
       docker compose up -d --build
   The container joins the existing "CFTunnelBridge" Docker network (the one
   the cloudflared container is on) and publishes no ports, so the tunnel is
   the only way in. It restarts on its own after a reboot. Check it with:
       docker ps --filter name=gameday        (STATUS should say Up)
       docker logs gameday                    (should say Serving on ...)
2. Point the existing tunnel at it. In the Cloudflare dashboard:
   Zero Trust -> Networks -> Tunnels -> (your tunnel) -> Public Hostname -> Add
       Subdomain:  wou     Domain:  jddevs.net
       Path:       ^/adx/tools/gameday(/.*)?$
       Service:    HTTP   gameday:8000
   Cloudflare passes the full path through unchanged, so BASE_PATH in
   docker-compose.yml must match the Path (here /adx/tools/gameday).
   (If your tunnel uses a config.yml instead of the dashboard, add
       - hostname: wou.jddevs.net
         path: ^/adx/tools/gameday(/.*)?$
         service: http://gameday:8000
   above the catch-all "- service: http_status:404" line and restart cloudflared.)
3. Open https://wou.jddevs.net/adx/tools/gameday  (Cloudflare provides HTTPS.)

UPDATING: after changing templates or code, run  docker compose up -d --build  again.

PDF DOWNLOADS (TURNED OFF)
  The PDF option is off: its button and the help text about it are hidden, and
  the server refuses PDF requests. The Docker image doesn't include LibreOffice.
  To turn it back on, set both of these in docker-compose.yml to "1", then run
  docker compose up -d --build :
      build -> args -> WITH_PDF: "1"      (installs LibreOffice in the image)
      environment -> ENABLE_PDF: "1"      (shows the Download PDF button)
  Outside Docker: ENABLE_PDF=1 python3 web/server.py  (needs LibreOffice).
  When it's on, a PDF is made from the .docx in a temporary folder that is
  deleted right away (in Docker that folder is in memory).
  - Made by LibreOffice inside the Docker image, which makes the image about
    700 MB instead of about 180 MB. The first build on the Pi takes a while.
    Each PDF takes a second or two; only one is made at a time.
  - Without LibreOffice ("soffice" command), the PDF button shows an error
    and .docx still works.
  - FONT: the templates use Gill Sans MT, a commercial font that can't be
    installed on Linux. PDFs use the free look-alike Gillius ADF (set up in
    web/fonts.conf), so they look very close to Word but not identical. The
    build also stops Gillius from joining ae/oe into one letter
    (web/fix_font.py). If you have a licence for Gill Sans MT, you can add its
    font files to the image for an exact match.

NOTE: anyone with the link can use the page. To limit it to staff, add a
Cloudflare Access policy for that hostname (Zero Trust -> Access -> Applications).
