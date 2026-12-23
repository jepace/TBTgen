#!/bin/bash
# Installs TBTgen on a Mac and makes it start by itself when the Mac logs in.
#
#   Double-click "Install TBTgen.command", or in Terminal:
#   curl -fsSL https://raw.githubusercontent.com/jepace/TBTgen/main/install.sh | bash
#
# Safe to run again (to repair, change the keys, or after moving the folder): it keeps what is already set up.
# It asks for the Mac's password (Homebrew, and the Cloudflare tunnel service) and for the keys below; press
# Return to skip any question.
set -u
REPO="https://github.com/jepace/TBTgen.git"
# TBTGEN_LABEL / TBTGEN_PORT / TBTGEN_NO_ICON=1 are for testing a second copy next to a real install
LABEL="${TBTGEN_LABEL:-com.triviabytroy.tbtgen}"
PORT="${TBTGEN_PORT:-8642}"
say()  { printf '\n\033[1m%s\033[0m\n' "$*"; }
fail() { printf '\n\033[31m%s\033[0m\n' "$*"; read -r -p "Press Return to close." _ </dev/tty 2>/dev/null; exit 1; }
ask()  { local a=""; read -r -p "$1 " a </dev/tty 2>/dev/null; printf '%s' "$a"; }

[ "$(uname)" = "Darwin" ] || fail "This installer is for macOS."

# --- where TBTgen lives: this folder if run from a copy, else ~/TBTgen ------------------------------------------
HERE="$(cd "$(dirname "${BASH_SOURCE[0]:-$0}")" 2>/dev/null && pwd)"
if [ -n "$HERE" ] && [ -f "$HERE/tbtgen_app.py" ]; then DIR="$HERE"; else DIR="$HOME/TBTgen"; fi

# --- Homebrew, Python, ffmpeg, cloudflared -----------------------------------------------------------------------
if ! command -v brew >/dev/null 2>&1; then
  for b in /opt/homebrew/bin/brew /usr/local/bin/brew; do [ -x "$b" ] && eval "$("$b" shellenv)"; done
fi
if ! command -v brew >/dev/null 2>&1; then
  say "Installing Homebrew (it asks for this Mac's password)…"
  /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)" </dev/tty \
    || fail "Homebrew didn't install."
  for b in /opt/homebrew/bin/brew /usr/local/bin/brew; do [ -x "$b" ] && eval "$("$b" shellenv)"; done
fi
command -v brew >/dev/null 2>&1 || fail "Homebrew isn't available."
BREW_BIN="$(brew --prefix)/bin"

say "Installing Python, ffmpeg and Cloudflare's tunnel…"
# only what is missing: a re-run must not upgrade a working ffmpeg behind Troy's back
for f in python ffmpeg cloudflared; do
  brew list --formula "$f" >/dev/null 2>&1 || brew install "$f" || fail "brew install $f failed."
done
PY="$BREW_BIN/python3"
[ -x "$PY" ] || fail "Homebrew's python3 not found."

# --- the code -----------------------------------------------------------------------------------------------------
if [ ! -f "$DIR/tbtgen_app.py" ]; then
  say "Downloading TBTgen to $DIR…"
  git clone --quiet "$REPO" "$DIR" || fail "Couldn't download TBTgen."
fi
cd "$DIR" || fail "Can't open $DIR."

say "Installing Python packages…"
"$PY" -m pip install --quiet --user --break-system-packages --upgrade python-pptx openpyxl pillow lxml \
  || fail "pip install failed."

# --- keys -> tbtgen_config.json (kept; only filled in where missing or when you type a new value) ------------------
say "Keys (press Return to keep what's there or to skip)"
SHEET_URL="$(ask 'Google Sheet web app URL (…/exec):')"
SHEET_KEY="$(ask 'Google Sheet key (Trivia By Troy menu → Setup → Set up generator access…):')"
echo
echo "Remote access (admin.triviabytroy.com). Skip if it isn't set up in Cloudflare yet."
TEAM="$(ask 'Cloudflare Zero Trust team name (the part before .cloudflareaccess.com):')"
AUD="$(ask 'Access application AUD tag:')"
HOSTNAME_="$(ask 'Admin address [admin.triviabytroy.com]:')"
SHEET_URL="$SHEET_URL" SHEET_KEY="$SHEET_KEY" TEAM="$TEAM" AUD="$AUD" HOSTNAME_="$HOSTNAME_" PORT="$PORT" "$PY" - <<'PYEOF' \
  || fail "Couldn't write tbtgen_config.json."
import json, os, pathlib
p = pathlib.Path("tbtgen_config.json")
cfg = json.loads(p.read_text()) if p.exists() else {}
e = os.environ
if e["SHEET_URL"]: cfg["sheet_url"] = e["SHEET_URL"].strip()
if e["SHEET_KEY"]: cfg["token"] = e["SHEET_KEY"].strip()
r = dict(cfg.get("remote") or {})
if e["TEAM"]: r["team"] = e["TEAM"].strip()
if e["AUD"]: r["aud"] = e["AUD"].strip()
if e["HOSTNAME_"] or (r.get("team") and not r.get("hostname")):
    r["hostname"] = (e["HOSTNAME_"] or "admin.triviabytroy.com").strip()
if r:
    r["port"] = int(e["PORT"])
    cfg["remote"] = r
if cfg:
    p.write_text(json.dumps(cfg, indent=2) + "\n")
    p.chmod(0o600)
    print("Saved tbtgen_config.json")
PYEOF

# --- the tunnel (a background service; Cloudflare gives the token when you create the tunnel) ---------------------
if ! pgrep -qx cloudflared; then
  TUNNEL="$(ask 'Cloudflare tunnel token (from "sudo cloudflared service install <token>"), or Return to skip:')"
  TUNNEL="${TUNNEL##* }"   # accept the whole command line pasted in
  if [ -n "$TUNNEL" ]; then
    say "Starting the tunnel service (asks for this Mac's password)…"
    sudo "$BREW_BIN/cloudflared" service install "$TUNNEL" </dev/tty || echo "The tunnel service didn't install; run this again to retry."
  fi
else
  echo "Cloudflare tunnel already running."
fi

# --- start TBTgen at login, with no Terminal window ------------------------------------------------------------------
say "Making TBTgen start when this Mac logs in…"
mkdir -p "$HOME/Library/LaunchAgents" "$HOME/Library/Logs"
PLIST="$HOME/Library/LaunchAgents/$LABEL.plist"
LOG="$HOME/Library/Logs/$( [ "$LABEL" = com.triviabytroy.tbtgen ] && echo TBTgen || echo "$LABEL").log"
cat >"$PLIST" <<PLISTEOF
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>Label</key><string>$LABEL</string>
  <key>ProgramArguments</key><array>
    <string>$PY</string><string>$DIR/tbtgen_app.py</string><string>--no-browser</string>
    <string>--port</string><string>$PORT</string>
  </array>
  <key>WorkingDirectory</key><string>$DIR</string>
  <key>EnvironmentVariables</key><dict>
    <key>PATH</key><string>$BREW_BIN:/usr/local/bin:/usr/bin:/bin:/usr/sbin:/sbin</string>
    <key>TBTGEN_LOGIN_ITEM</key><string>1</string>
    <key>PYTHONUNBUFFERED</key><string>1</string>
  </dict>
  <key>RunAtLoad</key><true/>
  <key>KeepAlive</key><dict><key>SuccessfulExit</key><false/></dict>
  <key>ThrottleInterval</key><integer>10</integer>
  <key>StandardOutPath</key><string>$LOG</string>
  <key>StandardErrorPath</key><string>$LOG</string>
</dict></plist>
PLISTEOF
launchctl bootout "gui/$(id -u)/$LABEL" 2>/dev/null
launchctl bootstrap "gui/$(id -u)" "$PLIST" || fail "Couldn't start TBTgen at login (see $LOG)."

# --- a shortcut on the Desktop ---------------------------------------------------------------------------------------
[ "${TBTGEN_NO_ICON:-}" = 1 ] || cat >"$HOME/Desktop/TBTgen.webloc" <<WEBLOC
<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict><key>URL</key><string>http://127.0.0.1:$PORT/</string></dict></plist>
WEBLOC

UP=""
for _ in $(seq 1 20); do curl -fs -o /dev/null "http://127.0.0.1:$PORT/" && { UP=1; break; }; sleep 1; done
[ -n "$UP" ] || fail "TBTgen didn't start. What it printed is in $LOG"
say "Done. TBTgen is running and starts by itself whenever this Mac logs in."
if [ "${TBTGEN_NO_ICON:-}" = 1 ]; then echo "Open it at http://127.0.0.1:$PORT/"
else echo "Open it with the TBTgen icon on the Desktop (http://127.0.0.1:$PORT/)."; fi
echo "Updates: Status tab → Update TBTgen. Log: $LOG"
open "http://127.0.0.1:$PORT/"
read -r -p "Press Return to close." _ </dev/tty 2>/dev/null
exit 0
