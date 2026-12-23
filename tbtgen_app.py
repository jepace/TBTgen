#!/usr/bin/env python3
"""
TBTgen app: a local web page for everything TBTgen does.

  python3 tbtgen_app.py        (or double-click TBTgen.command on a Mac)

Tabs: Nights (build decks for a week), Sets (what's in each set, problems, history), Questions (search the
bank), Video (at-home videos, with a player), Files (decks, answer keys, videos), Status (setup checks).

It runs build.py underneath, so the command line still works the same. Only this computer can reach the page
(it listens on 127.0.0.1, and every request must carry a per-launch key). Close the Terminal window, or click
Quit, to stop it. Optional: use it from anywhere through a Cloudflare Tunnel + Access login (remote.py, README).
"""
import datetime as dt
import json
import mimetypes
import os
import re
import secrets
import shutil
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from collections import defaultdict
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import remote

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "out"
ASSETS = ROOT / "assets"
TOKEN = secrets.token_urlsafe(16)
REMOTE = None   # remote.load() at start-up: the Cloudflare Tunnel address + Access settings, when set up
# things that act on the Mac's own screen or stop the app: refused when the request came through the tunnel
LOCAL_ONLY = {"/api/quit", "/api/open", "/api/open-sheet", "/api/pick-decks", "/api/pick-folder"}
DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

MISSING = []
for mod, pkg in (("pptx", "python-pptx"), ("openpyxl", "openpyxl"), ("PIL", "pillow"), ("lxml", "lxml")):
    try:
        __import__(mod)
    except ImportError:
        MISSING.append(pkg)
if not MISSING:
    sys.path.insert(0, str(ROOT))
    import build  # noqa: E402


# ------------------------------------------------------------------------------------------ data
DATA = {"bank": None, "source": None, "loaded_at": None, "error": None, "sheet_url": None, "error_at": 0}
DATA_LOCK = threading.Lock()


def get_bank(force=False):
    """The question bank, loaded once and kept until Reload (the Google Sheet can take a few seconds)."""
    with DATA_LOCK:
        if DATA["bank"] is not None and not force:
            return DATA["bank"]
        # the page asks for several things at once: after a failure, give them all the same answer for a little
        # while instead of each one trying the (possibly slow) sheet again
        if not force and DATA["error"] and time.time() - DATA["error_at"] < 20:
            raise RuntimeError(DATA["error"])
        cfg = build.load_config()
        try:
            if cfg:
                tables = build.tables_from_sheet(cfg)
                source, url = "Google Sheet", build.SHEET_URL
            else:
                tables = build.tables_from_xlsx(ROOT / "trivia_bank.xlsx")
                source, url = "trivia_bank.xlsx", None
            DATA.update(bank=build.load_bank(tables), source=source, sheet_url=url, error=None,
                        loaded_at=time.strftime("%H:%M:%S"))
        except Exception as e:
            DATA.update(error=str(e), error_at=time.time())
            print(f"Couldn't load the question bank: {e}", file=sys.stderr, flush=True)
            raise
        return DATA["bank"]


def usage_index(bank):
    by_q, by_c = defaultdict(list), defaultdict(list)
    for u in bank["Usage"]:
        try:
            d = str(build.as_date(u["date"]))
        except (ValueError, TypeError):
            continue
        if u.get("question_id"):
            by_q[u["question_id"]].append((d, u["venue_id"]))
        by_c[u["category_id"]].append((d, u["venue_id"]))
    return by_q, by_c


def set_mix(bank, set_id):
    """How many of a set's questions each generation is likely to know (from the Questions 'generations' tags)."""
    counts = {g: 0 for g in build.GENS}
    diff = {d: 0 for d in build.DIFFS}
    total = tagged = 0
    for sl in bank["sets"].get(set_id, []):
        for l in bank["links"].get(sl["category_id"], []):
            q = bank["qs"].get(l["question_id"])
            if not q:
                continue
            total += 1
            gs = build.parse_gens(q.get("generations"))
            if gs:
                tagged += 1
            for g in gs:
                counts[g] += 1
            d = build.parse_diff(q.get("difficulty"))
            if d in diff:
                diff[d] += 1
    return {"counts": counts, "tagged": tagged, "total": total, "diff": diff}


def audience_fit(bank, venue, set_id):
    """Generations in the venue's audience that the set serves poorly (under a quarter of tagged questions)."""
    aud = build.parse_gens((venue or {}).get("audience"))
    if not aud or not set_id or set_id not in bank["sets"]:
        return {"audience": aud, "low": []}
    m = set_mix(bank, set_id)
    if m["tagged"] < max(1, m["total"] // 2):
        return {"audience": aud, "low": [], "untagged": True}
    return {"audience": aud, "low": [g for g in aud if m["counts"][g] < 0.25 * m["tagged"]]}


def venue_name(bank, vid):
    v = bank["venues"].get(vid)
    return v["name"] if v else vid


def week_bounds(spec):
    today = dt.date.today()
    ref = {"this": today, "next": today + dt.timedelta(days=7)}.get(spec) or dt.date.fromisoformat(spec)
    start = ref - dt.timedelta(days=ref.weekday())
    return start, start + dt.timedelta(days=6)


def api_week(spec):
    bank = get_bank()
    start, end = week_bounds(spec)
    nights = []
    for r in bank["Schedule"] + bank.get("cancelled", []):
        if not r.get("date"):
            continue
        d = build.as_date(r["date"])
        if not (start <= d <= end):
            continue
        venue = bank["venues"].get(r["venue_id"])
        status = "ok"
        if build.is_cancelled(r):
            status = "cancelled"
        elif not venue:
            status = "no_venue"
        elif not r.get("set_id"):
            status = "no_set"
        elif r["set_id"] not in bank["sets"]:
            status = "bad_set"
        nights.append({"date": str(d), "day": DAYS[d.weekday()], "venue_id": r["venue_id"],
                       "venue": venue["name"] if venue else (r.get("calendar_event") or r["venue_id"] or "?"),
                       "host": str(r.get("host") or ""), "set_id": str(r.get("set_id") or ""), "status": status,
                       "calendar": str(r.get("calendar_status") or "").strip(),
                       "fit": audience_fit(bank, venue, r.get("set_id"))})
    nights.sort(key=lambda n: (n["date"], n["venue"]))
    return {"start": str(start), "end": str(end), "nights": nights, "sets": sorted(bank["sets"], reverse=True)}


def video_info(set_id):
    meta = OUT / "video" / f"{build.safe_name(set_id)} at-home.json"
    if meta.exists():
        info = json.loads(meta.read_text())
        info["file"] = f"video/{build.safe_name(set_id)} at-home.mp4"
        info["poster"] = f"video/{build.safe_name(set_id)} at-home.png"
        return info
    return None


def cat_gens(bank, cid):
    c = {g: 0 for g in build.GENS}
    for l in bank["links"].get(cid, []):
        for g in build.parse_gens(bank["qs"].get(l["question_id"], {}).get("generations")):
            c[g] += 1
    return c


def api_sets():
    bank = get_bank()
    _, by_c = usage_index(bank)
    labels = cat_labels(bank, by_c)
    nights = defaultdict(list)
    for r in bank["Schedule"]:
        if r.get("set_id") and r.get("date"):
            nights[r["set_id"]].append({"date": str(build.as_date(r["date"])), "venue": venue_name(bank, r["venue_id"])})
    out = []
    for set_id in sorted(bank["sets"], reverse=True):
        errs, warns = build.check_sets(bank, {set_id})
        rounds = [[], [], []]
        for sl in sorted(bank["sets"][set_id], key=lambda r: (int(r["round"] or 0), int(r["slot"] or 0))):
            cid = sl["category_id"]
            cat = bank["cats"].get(cid, {})
            hist = sorted(by_c.get(cid, []), reverse=True)
            rnd = int(sl["round"] or 1) - 1
            if 0 <= rnd < 3:
                rounds[rnd].append({
                    "category_id": cid, "title": labels.get(cid, cat.get("title", "?")), "type": cat.get("type", ""),
                    "bonus": build.is_yes(sl["bonus"]), "questions": len(bank["links"].get(cid, [])),
                    "gens": cat_gens(bank, cid),
                    "last_played": hist[0][0] if hist else "",
                    "played_at": sorted({venue_name(bank, v) for _, v in hist})[:6]})
        tbs = build.set_tiebreakers(bank, set_id)
        out.append({"set_id": set_id, "rounds": rounds, "errors": errs, "warnings": warns, "mix": set_mix(bank, set_id),
                    "tiebreaker_id": bank["set_tiebreaker"].get(set_id, ""),
                    "tiebreakers": [{"question": str(t["question"]), "answer": str(t["answer"])} for t in tbs],
                    "nights": sorted(nights.get(set_id, []), key=lambda n: n["date"]), "video": video_info(set_id)})
    return {"sets": out}


def api_questions(q, cat, limit=300, gen="", diff=""):
    bank = get_bank()
    by_q, by_c = usage_index(bank)
    labels = cat_labels(bank, by_c)
    cats_of = defaultdict(list)
    for cid, links in bank["links"].items():
        for l in links:
            cats_of[l["question_id"]].append(cid)
    words = [w for w in q.lower().split() if w]
    res = []
    for qid, qq in bank["qs"].items():
        if cat and cat not in cats_of.get(qid, []):
            continue
        qgens = build.parse_gens(qq.get("generations"))
        if gen == "untagged" and qgens or gen and gen != "untagged" and gen not in qgens:
            continue
        qdiff = build.parse_diff(qq.get("difficulty"))
        if diff == "unrated" and qdiff in build.DIFFS or diff and diff != "unrated" and qdiff != diff:
            continue
        hay = build.plain(f"{qid} {qq['question']} {qq['answer']} {qq.get('question_note', '')} {qq.get('answer_note', '')} "
                              f"{qq.get('notes', '')}").lower()
        if any(w not in hay for w in words):
            continue
        hist = sorted(by_q.get(qid, []), reverse=True)
        res.append({"id": qid, "question": str(qq["question"]), "answer": str(qq["answer"]),
                    "question_image": str(qq.get("question_image") or ""), "answer_image": str(qq.get("answer_image") or ""),
                    "media": str(qq.get("media") or ""), "retired": build.is_yes(qq.get("retired")),
                    "notes": str(qq.get("notes") or ""), "clip_start": str(qq.get("clip_start") or ""),
                    "question_note": str(qq.get("question_note") or ""), "answer_note": str(qq.get("answer_note") or ""),
                    "clip_end": str(qq.get("clip_end") or ""), "seconds": str(qq.get("seconds") or ""),
                    "generations": qgens, "difficulty": qdiff if qdiff in build.DIFFS else "",
                    "categories": [{"id": c, "title": labels.get(c, c)} for c in cats_of.get(qid, [])],
                    "times": len(hist), "last": hist[0][0] if hist else "",
                    "history": [{"date": d, "venue": venue_name(bank, v)} for d, v in hist[:12]]})
    res.sort(key=lambda r: r["id"])
    categories = sorted(({"id": c, "title": labels.get(c, c), "retired": build.is_yes(v.get("retired"))}
                         for c, v in bank["cats"].items()), key=lambda c: c["title"].lower())
    return {"total": len(bank["qs"]), "matches": len(res), "results": res[:limit], "categories": categories}


def cat_labels(bank, by_c=None):
    """{category_id: label}. Names repeat all the time (Movies, Music), so a shared title gets a date: when it was
    last played, else the date in its notes (imported categories), else its ID."""
    if by_c is None:
        _, by_c = usage_index(bank)
    count = defaultdict(int)
    for c in bank["cats"].values():
        count[str(c.get("title", "")).strip().lower()] += 1
    out = {}
    for cid, c in bank["cats"].items():
        title = str(c.get("title", "")).strip() or cid
        if count[title.lower()] > 1:
            hist = sorted(by_c.get(cid, []), reverse=True)
            m = re.findall(r"\d{4}-\d{2}-\d{2}", str(c.get("notes", "")))
            when = hist[0][0] if hist else (m[-1] if m else "")
            title = f"{title} · {when or cid}"
        out[cid] = title
    return out


# ------------------------------------------------------------------------------------------ scores
def api_scores(venue_id="", season=""):
    import scores
    bank = get_bank()
    venues = [{"id": vid, "name": build.plain(v.get("name") or vid), "active": not build.is_no(v.get("active"))}
              for vid, v in bank["venues"].items() if vid]
    venues.sort(key=lambda v: v["name"].lower())
    if not venue_id:
        played = defaultdict(int)
        for r in bank.get("Results", []):
            played[r.get("venue_id")] += 1
        venue_id = max(venues, key=lambda v: played[v["id"]])["id"] if venues else ""
    out = {"venues": venues, "venue_id": venue_id, "has_tabs": all(t in bank for t in ("Teams", "Results", "Seasons"))}
    if not venue_id or venue_id not in bank["venues"]:
        return out
    seas = [{"season": str(x.get("season")), "start_date": str(build.as_date(x["start_date"])),
             "weeks": int(scores.num(x.get("weeks"), 13)), "drop_lowest": int(scores.num(x.get("drop_lowest"), 1))}
            for x in scores.seasons(bank, venue_id)]
    st = scores.season_standings(bank, venue_id, season=season or None)
    rules = scores.venue_rules(bank["venues"][venue_id])
    dates = sorted({str(build.as_date(r["date"])) for r in bank.get("Results", [])
                    if r.get("venue_id") == venue_id and r.get("date")}, reverse=True)
    nights = []
    for d in dates:
        rows = scores.night_results(bank, venue_id, d)
        nights.append({"date": d, "teams": len(rows), "players": scores.clean_num(sum(scores.num(r.get("players")) for r, _ in rows)),
                       "winner": scores.winners_label(bank, scores.night_winners(rows)),
                       "winner_id": str(rows[0][0]["team_id"]) if rows else "",
                       "photo": next((str(r.get("photo")) for r, _ in rows if r.get("photo")), ""),
                       "rows": [{"team_id": str(r["team_id"]), "name": scores.team_name(bank, str(r["team_id"])),
                                 "players": blank_or(r.get("players")), "round1": blank_or(r.get("round1")),
                                 "round2": blank_or(r.get("round2")), "round3": blank_or(r.get("round3")),
                                 "tiebreak": blank_or(r.get("tiebreak")), "penalty": scores.clean_num(sc["penalty"]),
                                 "total": scores.clean_num(sc["total"]), "photo": str(r.get("photo") or "")} for r, sc in rows]})
    played_here = {str(r.get("team_id")) for r in bank.get("Results", []) if r.get("venue_id") == venue_id}
    teams = [{"team_id": tid, "name": str(t.get("name") or ""), "aliases": str(t.get("aliases") or ""),
              "active": not build.is_no(t.get("active")), "home": t.get("venue_id") == venue_id,
              "games": sum(1 for r in bank.get("Results", []) if r.get("venue_id") == venue_id and str(r.get("team_id")) == tid)}
             for tid, t in scores.teams(bank).items() if t.get("venue_id") == venue_id or tid in played_here]
    out.update(seasons=seas, standings=st, nights=nights, rules=rules, teams=sorted(teams, key=lambda t: t["name"].lower()),
               demographics=scores.demographics(bank, venue_id, since=st.get("start") if st.get("season") else None),
               demographics_all=scores.demographics(bank, venue_id),
               lines=scores.standings_lines(st) if st["rows"] else [])
    return out


def blank_or(v):
    """A cell as text, keeping 0 (a perfect tiebreak) instead of turning it into blank."""
    return "" if v is None or str(v).strip() == "" else str(scores_num(v))


def scores_num(v):
    import scores
    return scores.clean_num(scores.num(v))


ID_COL = {"Questions": "question_id", "Categories": "category_id", "Sets": "set_id", "Tiebreakers": "tiebreaker_id",
          "Venues": "venue_id", "Teams": "team_id"}


def delete_problem(bank, tab, rid):
    """Why a row can't be deleted yet (it's still in use), or None."""
    if tab == "Questions":
        cats = sorted({r["category_id"] for r in bank["CategoryQuestions"] if r.get("question_id") == rid
                       and r.get("category_id") in bank["cats"]})
        if cats:
            return f"{rid} is in categor{'y' if len(cats) == 1 else 'ies'} {', '.join(cats)}: take it out of those first"
    if tab == "Categories":
        sets = sorted({sid for sid, rows in bank["sets"].items() if any(r.get("category_id") == rid for r in rows)})
        if sets:
            return f"{rid} is in set{'' if len(sets) == 1 else 's'} {', '.join(sets)}: change those first"
    if tab == "Sets":
        n = sum(1 for r in bank["Schedule"] if str(r.get("set_id") or "").strip() == rid)
        if n:
            return f"{rid} is still picked for {n} night(s) on the Nights tab: pick another set for those nights first"
    if tab == "Tiebreakers":
        sets = sorted(sid for sid, gid in bank["set_tiebreaker"].items() if gid == rid)
        if sets:
            return f"{rid} is used by set{'' if len(sets) == 1 else 's'} {', '.join(sets)}: pick other tiebreakers first"
    return None


def mark_deleted(tab, rid):
    """Soft delete: set the row's (or rows') deleted column to Y. The row stays in the sheet (clear the cell to undo)."""
    import bank_write
    bank = get_bank()
    col = ID_COL[tab]
    rows = [r for r in bank.get(tab, []) if str(r.get(col) or "").strip() == rid]
    if not rows:
        raise ValueError(f"no {rid!r} on the {tab} tab")
    if "deleted" not in rows[0]:
        raise ValueError(f'the {tab} tab has no "deleted" column yet: add one (header deleted) and Reload data')
    keep = [c for c in bank_write.EDITABLE[tab] if c != col]
    bank_write.writer(ROOT).replace(tab, {col: rid}, [{**{c: r.get(c, "") for c in keep}, "deleted": "Y"} for r in rows])


def api_delete(body):
    tab, rid = str(body.get("tab") or ""), str(body.get("id") or "").strip()
    if tab not in ID_COL or not rid:
        raise ValueError("can't delete that")
    bank = get_bank()
    why = delete_problem(bank, tab, rid)
    if why:
        raise ValueError(why)
    mark_deleted(tab, rid)
    return {"deleted": rid}


def save_night(body):
    """A night's results (typed in TBTgen, or a scorekeeper results file): new names become teams of the venue,
    then the venue's results for that date are replaced. Winners' photos already attached are kept."""
    import bank_write
    import scores
    bank = get_bank()
    venue_id, date = str(body.get("venue_id") or ""), str(body.get("date") or "")
    if venue_id not in bank["venues"]:
        raise ValueError("unknown venue")
    date = str(build.as_date(date))
    w = bank_write.writer(ROOT)
    rows, fresh = [], []
    for t in (body.get("teams") or [])[:250]:
        name = str(t.get("name") or "").strip()[:80]
        tid = str(t.get("team_id") or "").strip()
        known_team = scores.teams(bank).get(tid)
        played_here = any(str(r.get("team_id")) == tid and r.get("venue_id") == venue_id for r in bank.get("Results", []))
        if not known_team or (known_team.get("venue_id") != venue_id and not played_here):   # unknown, or another venue's
            tid = scores.find_team(bank, name, venue_id) or ""
        if not tid and not name:
            continue
        rows.append({"team_id": tid, "_name": name, **{k: t.get(k, "") for k in ("players", "round1", "round2", "round3", "tiebreak")}})
        if not tid:
            fresh.append(rows[-1])
    who = [r["team_id"] or "new:" + r["_name"].lower() for r in rows]   # checked before anything is written
    twice = sorted({r["_name"] or r["team_id"] for r, k in zip(rows, who) if who.count(k) > 1})
    if twice:
        raise ValueError("listed twice: " + ", ".join(twice))
    seen = {}
    for r in fresh:   # the same new name twice in one night = one team
        key = r["_name"].lower()
        if key not in seen:
            seen[key] = None
    if seen:
        ids = w.append("Teams", [{"name": next(r["_name"] for r in fresh if r["_name"].lower() == k), "venue_id": venue_id}
                                 for k in seen])
        for k, tid in zip(seen, ids):
            seen[k] = tid
        for r in fresh:
            r["team_id"] = seen[r["_name"].lower()]
    photos = {str(r["team_id"]): r.get("photo") for r in bank.get("Results", [])
              if r.get("venue_id") == venue_id and r.get("date") and str(build.as_date(r["date"])) == date and r.get("photo")}
    notes = {str(r["team_id"]): r.get("notes") for r in bank.get("Results", [])
             if r.get("venue_id") == venue_id and r.get("date") and str(build.as_date(r["date"])) == date and r.get("notes")}
    out = []
    for r in rows:
        clean = {k: (v if str(v).strip() == "" else scores.clean_num(scores.num(v))) for k, v in r.items()
                 if k in ("players", "round1", "round2", "round3", "tiebreak")}
        out.append({"team_id": r["team_id"], **clean, **({"photo": photos[r["team_id"]]} if r["team_id"] in photos else {}),
                    **({"notes": notes[r["team_id"]]} if r["team_id"] in notes else {})})
    w.replace("Results", {"venue_id": venue_id, "date": date}, out)
    return {"saved": len(out), "new_teams": len(seen)}


def save_team(body):
    """Rename / (de)activate a team. A rename keeps the old name as an alias, so results and matching still work."""
    import bank_write
    import scores
    bank = get_bank()
    tid = str(body.get("team_id") or "")
    t = scores.teams(bank).get(tid)
    if not t:
        raise ValueError("unknown team")
    vals = {}
    name = str(body.get("name") or "").strip()[:80]
    if name and name != str(t.get("name")):
        aliases = [a.strip() for a in str(t.get("aliases") or "").split(",") if a.strip()]
        if str(t.get("name")).strip() not in aliases:
            aliases.append(str(t.get("name")).strip())
        vals.update(name=name, aliases=", ".join(a for a in aliases if a.lower() != name.lower()))
    if "active" in body:
        vals["active"] = "" if body["active"] else "N"
    if vals:
        bank_write.writer(ROOT).upsert("Teams", {"team_id": tid}, vals)
    return {"ok": True}


def save_season(body):
    import bank_write
    bank = get_bank()
    venue_id = str(body.get("venue_id") or "")
    if venue_id not in bank["venues"]:
        raise ValueError("unknown venue")
    season = str(body.get("season") or "").strip()
    if not season:
        raise ValueError("give the season a number")
    start = str(build.as_date(body.get("start_date")))
    weeks, drop = int(body.get("weeks") or 13), int(body.get("drop_lowest") if body.get("drop_lowest") not in (None, "") else 1)
    if not (1 <= weeks <= 60 and 0 <= drop < weeks):
        raise ValueError("weeks must be 1-60, and fewer weeks dropped than played")
    old = str(body.get("old_season") or season)
    if season != old and any(str(r.get("season")) == season for r in bank.get("Seasons", []) if r.get("venue_id") == venue_id):
        raise ValueError(f"this venue already has a season {season}")
    w = bank_write.writer(ROOT)
    w.replace("Seasons", {"venue_id": venue_id, "season": old}, [{"season": season, "start_date": start, "weeks": weeks,
                                                                   "drop_lowest": drop}])
    return {"ok": True}


def make_social(body):
    """The 'Trivia Winners!' square picture for one night -> out/social/."""
    import pregame
    bank = get_bank()
    venue_id = str(body.get("venue_id") or "")
    if venue_id not in bank["venues"]:
        raise ValueError("unknown venue")
    date = build.as_date(body.get("date"))
    name = build.safe_name(f"{date} {build.plain(bank['venues'][venue_id].get('name', venue_id))} - winners") + ".png"
    out = pregame.winners_image(bank, venue_id, date, OUT / "social" / name)
    if not out:
        raise ValueError("no results for that night")
    return {"file": out.relative_to(OUT).as_posix()}


def save_winners_photo(body):
    """Upload the winners' picture and attach it to the night's winning team (Results.photo)."""
    import bank_write
    import scores
    bank = get_bank()
    venue_id, date = str(body.get("venue_id") or ""), str(build.as_date(body.get("date")))
    if venue_id not in bank["venues"]:
        raise ValueError("unknown venue")
    rows = scores.night_results(bank, venue_id, date)
    if not rows:
        raise ValueError("no results for that night yet")
    # always the night's winner as saved now (the page may be stale); a shared win: the first of the winners
    tid = scores.night_winners(rows)[0]
    rel = save_upload("winners", f"{date} {venue_id} {body.get('name') or 'winners'}", body.get("data", ""))
    w = bank_write.writer(ROOT)
    for r, _ in rows:   # one winners photo per night: take it off any other team (e.g. an earlier winner)
        if str(r["team_id"]) != tid and r.get("photo"):
            w.upsert("Results", {"date": date, "venue_id": venue_id, "team_id": str(r["team_id"])}, {"photo": ""})
    w.upsert("Results", {"date": date, "venue_id": venue_id, "team_id": tid}, {"photo": rel})
    return {"ok": True, "photo": rel}


def api_tiebreakers():
    bank = get_bank()
    used = defaultdict(list)
    for sid, gid in bank["set_tiebreaker"].items():
        if gid:
            used[gid].append(sid)
    groups = [{"id": gid, "items": [{"order": int(r.get("order") or 0), "question": str(r["question"]),
                                     "answer": str(r.get("answer", ""))} for r in rows],
               "sets": sorted(used.get(gid, []))} for gid, rows in bank["tiebreakers"].items()]
    return {"groups": sorted(groups, key=lambda g: g["id"])}


def api_categories():
    bank = get_bank()
    _, by_c = usage_index(bank)
    lookback = int(bank["settings"].get("repeat_lookback_days", 365) or 365)
    labels = cat_labels(bank, by_c)
    out = []
    for cid, c in bank["cats"].items():
        qs = [{"position": int(l["position"] or 0), "id": l["question_id"],
               "question": str(bank["qs"].get(l["question_id"], {}).get("question", "(missing)")),
               "answer": str(bank["qs"].get(l["question_id"], {}).get("answer", "")),
               "retired": build.is_yes(bank["qs"].get(l["question_id"], {}).get("retired")),
               "generations": build.parse_gens(bank["qs"].get(l["question_id"], {}).get("generations")),
               "difficulty": build.parse_diff(bank["qs"].get(l["question_id"], {}).get("difficulty"))}
              for l in bank["links"].get(cid, [])]
        hist = sorted(by_c.get(cid, []), reverse=True)
        in_sets = sorted(sid for sid, slots in bank["sets"].items() if any(sl["category_id"] == cid for sl in slots))
        out.append({"id": cid, "title": str(c.get("title", "")), "label": labels[cid], "blurb": str(c.get("blurb", "")),
                    "type": str(c.get("type", "") or "standard"), "season_tag": str(c.get("season_tag", "")),
                    "retired": build.is_yes(c.get("retired")), "notes": str(c.get("notes", "")),
                    "questions": sorted(qs, key=lambda q: q["position"]), "last_played": hist[0][0] if hist else "",
                    "played_at": sorted({venue_name(bank, v) for _, v in hist})[:8], "times": len({d for d, _ in hist}),
                    "in_sets": in_sets, "gens": cat_gens(bank, cid)})
    out.sort(key=lambda c: c["label"].lower())
    return {"categories": out, "lookback_days": lookback, "today": str(dt.date.today())}


ASSET_FOLDERS = {"images": "images", "media": "media", "venues": "venues", "winners": "winners"}


def api_assets(kind):
    folder = ASSETS / ASSET_FOLDERS.get(kind, "images")
    if not folder.exists():
        return {"files": []}
    return {"files": sorted(p.relative_to(ASSETS).as_posix() for p in folder.rglob("*")
                            if p.is_file() and not p.name.startswith("."))}


def save_upload(kind, name, data_url):
    import base64
    folder = ASSETS / ASSET_FOLDERS.get(kind, "images")
    folder.mkdir(parents=True, exist_ok=True)
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(name).stem).strip("._") or "file"
    ext = re.sub(r"[^A-Za-z0-9]", "", Path(name).suffix.lower())[:5]
    pictures = {"jpg", "jpeg", "png", "gif", "webp"}
    allowed = {"images": pictures, "venues": pictures, "winners": pictures | {"heic", "avif"}, "media": {"mp3", "m4a", "wav", "aac", "mp4", "mov", "m4v"}}
    if ext not in allowed[kind if kind in allowed else "images"]:
        raise ValueError(f"file type .{ext} isn't allowed here")
    raw = base64.b64decode(data_url.split(",", 1)[-1])
    target = folder / f"{stem}.{ext}"
    n = 2
    while target.exists():
        target = folder / f"{stem}-{n}.{ext}"
        n += 1
    target.write_bytes(raw)
    return target.relative_to(ASSETS).as_posix()


def api_venues():
    bank = get_bank()
    _, by_c = usage_index(bank)
    today = str(dt.date.today())
    nights = defaultdict(list)
    for r in bank["Schedule"]:
        if r.get("date") and r.get("venue_id"):
            nights[r["venue_id"]].append(str(build.as_date(r["date"])))
    played = defaultdict(set)
    for u in bank["Usage"]:
        try:
            played[u["venue_id"]].add(str(build.as_date(u["date"])))
        except (ValueError, TypeError):
            pass
    out = []
    for vid, v in bank["venues"].items():
        if not vid:
            continue
        upcoming = sorted(d for d in nights.get(vid, []) if d >= today)
        logo = str(v.get("logo") or "")
        out.append({"venue_id": vid, "name": str(v.get("name", "")), "logo": logo,
                    "logo_ok": bool(logo) and build.asset(logo).is_file(), "region": str(v.get("region", "")),
                    "night": str(v.get("night", "")), "upcoming_nights": str(v.get("upcoming_nights", "")),
                    "team_max": str(v.get("team_max", "") or ""), "size_penalty": str(v.get("size_penalty", "") or ""),
                    "penalty_per": str(v.get("penalty_per", "") or ""),
                    "active": str(v.get("active", "")).strip().upper() not in ("N", "NO", "FALSE", "0"),
                    "calendar_name": str(v.get("calendar_name", "")), "next_night": upcoming[0] if upcoming else "",
                    "audience": build.parse_gens(v.get("audience")),
                    "scheduled": len(upcoming), "last_played": max(played.get(vid, {""})),
                    "games_played": len(played.get(vid, ()))})
    order = {d: i for i, d in enumerate(["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"])}
    out.sort(key=lambda v: (not v["active"], order.get(v["night"][:3].title(), 9), v["name"].lower()))
    return {"venues": out}


def api_settings():
    bank = get_bank()
    return {"settings": [{"key": str(r.get("key", "")), "value": "" if r.get("value") is None else str(r.get("value")),
                          "meaning": str(r.get("meaning", "") or "")} for r in bank["Settings"] if r.get("key")]}


IMPORTS = ROOT / "imports"


def api_import_runs():
    runs = []
    if IMPORTS.exists():
        for d in sorted(IMPORTS.iterdir(), reverse=True):
            f = d / "import.json"
            if not f.exists():
                continue
            try:
                r = json.loads(f.read_text())
            except ValueError:
                continue
            runs.append({"name": d.name, "created": r.get("created", ""), "decks": len(r.get("decks", [])),
                         "categories": len(r.get("categories", [])), "questions": len(r.get("questions", {})),
                         "folders": r.get("folders", []), "deck_names": [d.get("name", "") for d in r.get("decks", [])][:3]})
    return {"runs": runs}


def import_dir(name):
    """An import run folder by its name (as listed); anything else (paths, "..", hidden names) is refused."""
    name = str(name or "")
    if not re.fullmatch(r"[A-Za-z0-9_][A-Za-z0-9_.-]*", name):
        raise ValueError("unknown import")
    return IMPORTS / name


def api_import_run(name):
    import import_decks as imp
    d = import_dir(name)
    r = json.loads((d / "import.json").read_text())
    applied = json.loads((d / "applied.json").read_text()) if (d / "applied.json").exists() else {"questions": {}, "categories": {}}
    try:
        bank = get_bank()
        existing = {imp.qkey(q["question"], q["answer"]): qid for qid, q in bank["qs"].items()}
    except Exception:
        existing = {}
    for k, q in r["questions"].items():
        q["in_bank"] = existing.get(k) or applied["questions"].get(k) or ""
    for c in r["categories"]:
        c["added_as"] = applied["categories"].get(c["key"]) or ""
        c["new_questions"] = sum(1 for k in c["questions"] if not r["questions"][k]["in_bank"])
    r["name"] = d.name
    r["has_review"] = (d / "review.xlsx").exists()
    try:
        r["deck_view"] = import_deck_view(r, bank, applied)
    except Exception as e:   # the old, category view still works
        r["deck_view"], r["deck_view_error"] = [], str(e)
    return r


def import_deck_view(r, bank, applied):
    """Each scanned deck as the set it would become: categories round by round (in the bank already, or new),
    tiebreakers, problems, and the set it matches or the new set's name."""
    import import_decks as imp
    existing_q = {imp.qkey(q["question"], q["answer"]): qid for qid, q in bank["qs"].items()}
    qid_of = {**existing_q, **applied.get("questions", {})}
    sigs = {(imp.norm(c.get("title", "")), tuple(l["question_id"] for l in bank["links"].get(cid, []))): cid
            for cid, c in bank["cats"].items()}
    set_sigs = {}
    for sid, rows in bank["sets"].items():
        sig = tuple(sorted((int(x["round"] or 0), int(x["slot"] or 0), str(x["category_id"]), build.is_yes(x.get("bonus")))
                           for x in rows))
        set_sigs.setdefault(sig, sid)
    cats = {c["key"]: c for c in r["categories"]}
    done = imp.added_decks()
    taken = set(bank["sets"])
    labels = cat_labels(bank)
    out = []
    for d in r["decks"]:
        if d.get("error") or not d.get("lineup"):
            out.append({"file": d.get("file", ""), "name": d.get("name", ""), "error": d.get("error") or "no categories found",
                        "problems": d.get("problems", [])})
            continue
        rows, slots, resolved = [], [], True
        for rnd in sorted({l["round"] for l in d["lineup"] if l.get("round") is not None}):
            in_round = sorted((l for l in d["lineup"] if l.get("round") == rnd), key=lambda l: l.get("first") or 0)
            for slot, l in enumerate(in_round, 1):
                c = cats.get(l["key"], {})
                qids = tuple(qid_of.get(k) for k in c.get("questions", []))
                cid = applied.get("categories", {}).get(l["key"]) or (sigs.get((imp.norm(c.get("title", "")), qids))
                                                                       if qids and all(qids) else None)
                resolved = resolved and bool(cid)
                slots.append((int(rnd), slot, cid or "", bool(l.get("bonus"))))
                rows.append({"round": rnd, "slot": slot, "first": l.get("first"), "last": l.get("last"),
                             "bonus": bool(l.get("bonus")), "title": c.get("title", "?"), "type": c.get("type", ""),
                             "in_bank": labels.get(cid, cid) if cid else "", "category_id": cid or "",
                             "new_questions": sum(1 for q in qids if not q),
                             "questions": [{"question": r["questions"][k]["question"], "answer": r["questions"][k]["answer"],
                                            "in_bank": qid_of.get(k, "")} for k in c.get("questions", [])]})
        same = set_sigs.get(tuple(sorted(slots))) if resolved else None
        proposed = ""
        if not same:
            try:
                monday = build.as_date(d.get("date") or dt.date.today())
            except ValueError:
                monday = dt.date.today()
            monday -= dt.timedelta(days=monday.weekday())
            for suffix in ["", "-B", "-C", "-D", "-E", "-F", "-G", "-H", "-I", "-J"]:
                if str(monday) + suffix not in taken:
                    proposed = str(monday) + suffix
                    taken.add(proposed)
                    break
        v = bank["venues"].get(d.get("venue_guess") or "", {})
        out.append({"file": d["file"], "name": d["name"], "date": d.get("date", ""), "date_source": d.get("date_source", ""),
                    "venue_id": d.get("venue_guess", ""), "venue": build.plain(v.get("name", "")) if v else "",
                    "added": (done.get(d.get("fingerprint") or "") or {}).get("added", ""),
                    "categories": rows, "tiebreakers": [{"question": q, "answer": a} for q, a in d.get("tiebreakers") or []],
                    "problems": list(d.get("problems", [])) + [f"slide {u['slide']}: {u['text']}" for u in d.get("unknown", [])],
                    "same_set": same or "", "proposed_set": proposed,
                    "new_categories": sum(1 for x in rows if not x["category_id"]),
                    "new_questions": sum(x["new_questions"] for x in rows)})
    return out


def pick_decks():
    """Mac file picker for one or more decks (.key / .pptx); returns their paths."""
    if sys.platform != "darwin":
        raise ValueError("picking files needs a Mac: type or paste the deck paths instead, one per line")
    script = ('set fs to choose file with prompt "Pick the deck(s) to import" of type '
              '{"key", "pptx", "com.apple.keynote.key", "com.apple.iwork.keynote.key", '
              '"org.openxmlformats.presentationml.presentation"} with multiple selections allowed\n'
              'set out to ""\nrepeat with f in fs\nset out to out & POSIX path of f & linefeed\nend repeat\nreturn out')
    p = subprocess.run(["osascript", "-e", script], capture_output=True, text=True, timeout=600)
    if p.returncode != 0:
        raise ValueError("no decks picked")
    return [x.rstrip("/") for x in p.stdout.splitlines() if x.strip()]


def pick_folder():
    if sys.platform != "darwin":
        raise ValueError("folder picking needs a Mac: type or paste the folder path instead")
    p = subprocess.run(["osascript", "-e", 'POSIX path of (choose folder with prompt "Pick the folder with old decks")'],
                       capture_output=True, text=True, timeout=600)
    if p.returncode != 0:
        raise ValueError("no folder picked")
    return p.stdout.strip()


def api_files():
    files = []
    if OUT.exists():
        for p in sorted(OUT.rglob("*")):
            if any(part.lower().endswith(".key") for part in p.relative_to(OUT).parts[:-1]):
                continue  # inside a Keynote package
            if p.is_dir() and p.suffix.lower() == ".key":
                st = p.stat()
                size = sum(f.stat().st_size for f in p.rglob("*") if f.is_file())
                files.append({"name": p.name, "rel": p.relative_to(OUT).as_posix(), "kind": "deck", "size": size,
                              "package": True, "modified": time.strftime("%Y-%m-%d %H:%M", time.localtime(st.st_mtime))})
                continue
            if p.is_file() and p.suffix.lower() in (".pptx", ".txt", ".mp4", ".key", ".html", ".png"):
                kind = {".pptx": "deck", ".key": "deck", ".txt": "answer key", ".mp4": "video", ".html": "scorekeeper",
                        ".png": "image"}[p.suffix.lower()]
                st = p.stat()
                files.append({"name": p.name, "rel": p.relative_to(OUT).as_posix(), "kind": kind, "size": st.st_size,
                              "modified": time.strftime("%Y-%m-%d %H:%M", time.localtime(st.st_mtime))})
    files.sort(key=lambda f: f["modified"], reverse=True)
    return {"files": files, "folder": str(OUT)}


def api_status():
    st = {"missing": MISSING, "ffmpeg": bool(shutil.which("ffmpeg") and shutil.which("ffprobe")),
          "config": (ROOT / "tbtgen_config.json").exists(), "out": str(OUT), "python": sys.version.split()[0],
          "root": str(ROOT), "version": version_info()}
    st["remote"] = ({"hostname": REMOTE["hostname"], "port": REMOTE["port"]} if REMOTE else None)
    st["remote_problem"] = remote.problem()
    if not MISSING:
        if DATA["bank"] is None:
            try:
                get_bank()
            except Exception:
                pass  # the error is shown from DATA["error"]
        st.update(source=DATA["source"] or ("Google Sheet" if build.load_config() else "trivia_bank.xlsx"),
                  loaded_at=DATA["loaded_at"], sheet_url=DATA["sheet_url"], error=DATA["error"],
                  script_version=build.SHEET_SCRIPT, script_expected=build.SCRIPT_VERSION)
        try:
            import video
            st["fonts"] = video.fonts_report()
        except Exception as e:
            st["fonts"] = {"error": str(e)}
        bank = DATA["bank"]
        if bank:
            st["counts"] = {"questions": len(bank["qs"]), "categories": len(bank["cats"]), "sets": len(bank["sets"]),
                            "venues": len(bank["venues"]), "schedule rows": len(bank["Schedule"]),
                            "usage rows": len(bank["Usage"])}
            st["settings"] = {k: str(v) for k, v in bank["settings"].items() if k != "calendar_id"}
            st["assets_missing"] = sorted({qq[col] for qq in bank["qs"].values()
                                           for col in ("question_image", "answer_image", "media")
                                           if qq.get(col) and build.asset_problem(qq[col])})[:30]
    return st


# ------------------------------------------------------------------------------------------ jobs
JOB = {"id": 0, "kind": "", "title": "", "lines": [], "done": True, "rc": None, "files": [], "progress": None}
JOB_LOCK = threading.Lock()


def start_job(kind, title, args, script="build.py"):
    with JOB_LOCK:
        if not JOB["done"]:
            return None
        JOB.update(id=JOB["id"] + 1, kind=kind, title=title, lines=[], done=False, rc=None, files=[], progress=None,
                   import_dir=None, decks=[], reading="")
        job_id = JOB["id"]

    def run():
        env = dict(os.environ, PYTHONUNBUFFERED="1")
        p = subprocess.Popen([sys.executable, str(ROOT / script), *args], cwd=ROOT, stdout=subprocess.PIPE,
                             stderr=subprocess.STDOUT, text=True, env=env)
        for line in p.stdout:
            line = line.rstrip("\n")
            with JOB_LOCK:
                m = re.match(r"(?:video|deck): (\d+)/(\d+) ?(.*)", line)
                if m:
                    JOB["progress"] = [int(m.group(1)), int(m.group(2))]
                    JOB["reading"] = m.group(3)
                    continue  # don't flood the log
                if line.startswith("DECK_DONE "):
                    try:
                        JOB["decks"].append(json.loads(line[len("DECK_DONE "):]))
                    except ValueError:
                        pass
                    continue
                if line.startswith("IMPORT_DIR "):
                    JOB["import_dir"] = Path(line[len("IMPORT_DIR "):]).name
                    continue
                JOB["lines"].append(line)
                if line.startswith("built  "):
                    rel = line[len("built  "):].split("   (")[0]
                    rel = rel[len("out/"):] if rel.startswith("out/") else Path(rel).name
                    JOB["files"].append(rel)
        rc = p.wait()
        with JOB_LOCK:
            JOB.update(done=True, rc=rc)
            if rc == 0:
                DATA["bank"] = DATA["bank"] if kind != "build" or "--record" not in args else None

    threading.Thread(target=run, daemon=True).start()
    return job_id


def open_path(path):
    path = str(path)
    if sys.platform == "darwin":
        subprocess.Popen(["open", path])
    elif sys.platform.startswith("win"):
        os.startfile(path)  # noqa: S606
    else:
        subprocess.Popen(["xdg-open", path])


def reveal_path(path):
    if sys.platform == "darwin":
        subprocess.Popen(["open", "-R", str(path)])
    else:
        open_path(Path(path).parent)


_LOGO = {}


def brand_logo(size=128):
    """The Trivia By Troy logo, shrunk once for the page header and the browser tab."""
    key = f"png{size}"
    if key not in _LOGO:
        try:
            import io
            from PIL import Image
            with Image.open(ASSETS / "brand/tbt_logo.png") as im:
                im = im.convert("RGBA")
                im.thumbnail((size, size), Image.LANCZOS)
                buf = io.BytesIO()
                im.save(buf, "PNG", optimize=True)
                _LOGO[key] = buf.getvalue()
        except Exception:
            _LOGO[key] = None
    return _LOGO[key]


def safe_under(base, rel):
    p = (base / rel).resolve()
    return p if p.is_file() and base.resolve() in p.parents else None


# ------------------------------------------------------------------------------------------ http
class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, *a):
        pass

    def send_json(self, obj, code=200):
        if code >= 500 and isinstance(obj, dict) and obj.get("error"):
            print(f"Error ({urlparse(self.path).path}): {obj['error']}", file=sys.stderr, flush=True)
        b = json.dumps(obj).encode()
        try:
            self.send_response(code)
            self.send_header("Content-Type", "application/json")
            self.send_header("Content-Length", str(len(b)))
            self.send_header("Cache-Control", "no-store")
            self.end_headers()
            self.wfile.write(b)
        except (BrokenPipeError, ConnectionResetError):
            pass  # the page stopped waiting (reloaded or closed): nothing to do

    def send_file(self, path, download=False):
        size = path.stat().st_size
        ctype = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        if path.suffix.lower() == ".txt":
            ctype = "text/plain; charset=utf-8"
        start, end, code = 0, size - 1, 200
        rng = self.headers.get("Range")
        if rng and rng.startswith("bytes=") and size:
            a, _, b = rng[6:].split(",")[0].partition("-")
            try:
                if a:
                    start, end = int(a), (int(b) if b else size - 1)
                else:
                    start, end = max(0, size - int(b)), size - 1
                end = min(end, size - 1)
                code = 206 if start <= end else 416
            except ValueError:
                pass
        if code == 416:
            self.send_response(416)
            self.send_header("Content-Range", f"bytes */{size}")
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Accept-Ranges", "bytes")
        self.send_header("Content-Length", str(end - start + 1))
        if code == 206:
            self.send_header("Content-Range", f"bytes {start}-{end}/{size}")
        if download:
            self.send_header("Content-Disposition", f'attachment; filename="{path.name}"')
        self.end_headers()
        with open(path, "rb") as f:
            f.seek(start)
            left = end - start + 1
            while left > 0:
                chunk = f.read(min(1 << 20, left))
                if not chunk:
                    break
                try:
                    self.wfile.write(chunk)
                except (BrokenPipeError, ConnectionResetError):
                    return
                left -= len(chunk)

    def host_ok(self):
        """Refuse requests whose Host isn't this app's own address. Stops a web page that points its own
        domain name at 127.0.0.1 ("DNS rebinding") from loading the page, reading the token and using the API.
        The remote (Cloudflare Tunnel) address is accepted only with a valid Cloudflare Access token, so the
        app is never reachable from the internet without the Access sign-in, even if the tunnel is misconfigured."""
        port = self.server.server_address[1]
        host = self.headers.get("Host", "").lower()
        self.remote = False
        if host in (f"127.0.0.1:{port}", f"localhost:{port}"):
            return True
        if REMOTE and host in (REMOTE["hostname"], f"{REMOTE['hostname']}:443"):
            try:
                remote.verify(self.headers.get("Cf-Access-Jwt-Assertion", ""), REMOTE)
            except remote.AccessError as e:
                print(f"Refused a remote request: {e}", file=sys.stderr, flush=True)
                self.send_json({"error": "forbidden"}, 403)
                return False
            self.remote = True
            return True
        self.send_json({"error": "forbidden"}, 403)
        return False

    def do_GET(self):
        if not self.host_ok():
            return
        u = urlparse(self.path)
        q = {k: v[0] for k, v in parse_qs(u.query).items()}
        if u.path == "/":
            b = PAGE.replace("__TOKEN__", TOKEN).replace("__REMOTE__", "true" if self.remote else "false").encode()
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(b)))
            self.end_headers()
            self.wfile.write(b)
            return
        if u.path in ("/logo.png", "/favicon.ico", "/apple-touch-icon.png", "/apple-touch-icon-precomposed.png"):
            b = brand_logo(180 if "apple" in u.path else 128)
            if b:
                self.send_response(200)
                self.send_header("Content-Type", "image/png")
                self.send_header("Content-Length", str(len(b)))
                self.send_header("Cache-Control", "max-age=86400")
                self.end_headers()
                self.wfile.write(b)
                return
        if u.path == "/favicon.ico":
            self.send_response(204)
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        if q.get("t") != TOKEN:
            return self.send_json({"error": "forbidden"}, 403)
        try:
            if u.path == "/api/sheet-script":   # the .gs text, for the Copy script button
                return self.send_json({"text": (ROOT / "tbtgen_sheet.gs").read_text(encoding="utf-8"),
                                       "version": build.SCRIPT_VERSION})
            if u.path == "/api/status":
                return self.send_json(dict(api_status(), via_remote=self.remote))
            if MISSING:
                return self.send_json({"error": "Python packages missing: " + ", ".join(MISSING)}, 500)
            if u.path == "/api/week":
                return self.send_json(api_week(q.get("week", "next")))
            if u.path == "/api/sets":
                return self.send_json(api_sets())
            if u.path == "/api/questions":
                return self.send_json(api_questions(q.get("q", ""), q.get("cat", ""), gen=q.get("gen", ""),
                                                    diff=q.get("diff", ""), limit=int(q.get("limit") or 300) or 10**9))
            if u.path == "/api/files":
                return self.send_json(api_files())
            if u.path == "/api/scores":
                return self.send_json(api_scores(q.get("venue", ""), q.get("season", "")))
            if u.path == "/api/tiebreakers":
                return self.send_json(api_tiebreakers())
            if u.path == "/api/categories":
                return self.send_json(api_categories())
            if u.path == "/api/ai/status":
                import ai
                try:
                    settings = get_bank()["settings"]
                except Exception:
                    settings = {}
                return self.send_json(ai.status(settings))
            if u.path == "/api/import/runs":
                return self.send_json(api_import_runs())
            if u.path == "/api/import/run":
                return self.send_json(api_import_run(q.get("name", "")))
            if u.path == "/api/import/asset":
                p = safe_under(import_dir(q.get("run")) / "assets", q.get("name", ""))
                if not p:
                    return self.send_json({"error": "not found"}, 404)
                return self.send_file(p)
            if u.path == "/api/venues":
                return self.send_json(api_venues())
            if u.path == "/api/settings":
                return self.send_json(api_settings())
            if u.path == "/api/assets":
                return self.send_json(api_assets(q.get("kind", "images")))
            if u.path == "/api/job":
                with JOB_LOCK:
                    return self.send_json(dict(JOB))
            if u.path in ("/api/file", "/api/asset"):
                base = OUT if u.path == "/api/file" else ASSETS
                p = safe_under(base, q.get("name", ""))
                if not p:
                    return self.send_json({"error": "not found"}, 404)
                return self.send_file(p, download=q.get("download") == "1")
        except Exception as e:  # show the reason on the page
            return self.send_json({"error": str(e)}, 500)
        self.send_json({"error": "not found"}, 404)

    def do_POST(self):
        if not self.host_ok():
            return
        if self.headers.get("X-TBTgen-Token") != TOKEN:
            return self.send_json({"error": "forbidden"}, 403)
        try:
            body = json.loads(self.rfile.read(int(self.headers.get("Content-Length") or 0)) or b"{}")
        except ValueError:
            return self.send_json({"error": "bad request"}, 400)
        path = urlparse(self.path).path
        if self.remote and path in LOCAL_ONLY:
            return self.send_json({"error": "This only works on the Mac running TBTgen."}, 403)
        if path == "/api/reload":
            try:
                get_bank(force=True)
                return self.send_json({"ok": True, "loaded_at": DATA["loaded_at"], "source": DATA["source"]})
            except Exception as e:
                return self.send_json({"error": str(e)}, 500)
        if path == "/api/edit":
            import bank_write
            try:
                w = bank_write.writer(ROOT)
                if body.get("op") == "replace":
                    w.replace(body["tab"], body.get("match") or {}, body.get("rows") or [])
                    new_id = None
                else:
                    new_id = w.upsert(body["tab"], body.get("key") or None, body.get("values") or {})
            except (bank_write.WriteError, KeyError, ValueError) as e:
                return self.send_json({"error": str(e)}, 400)
            except Exception as e:
                return self.send_json({"error": f"couldn't save: {e}"}, 500)
            with DATA_LOCK:
                DATA["bank"] = None  # re-read on next request
            return self.send_json({"ok": True, "id": new_id})
        if path == "/api/set/delete":
            import bank_write
            sid = str(body.get("set_id") or "").strip()
            bank = get_bank()
            if sid not in bank["sets"]:
                return self.send_json({"error": f"no set {sid!r}"}, 400)
            used = [r for r in bank["Schedule"] if str(r.get("set_id") or "").strip() == sid]
            if used:
                return self.send_json({"error": f"{sid} is still picked for {len(used)} night(s) on the Nights tab; "
                                                "pick another set for those nights first"}, 400)
            try:
                mark_deleted("Sets", sid)
            except bank_write.WriteError as e:
                return self.send_json({"error": str(e)}, 400)
            except Exception as e:
                return self.send_json({"error": f"couldn't delete: {e}"}, 500)
            with DATA_LOCK:
                DATA["bank"] = None
            return self.send_json({"ok": True})
        if path == "/api/file/delete":
            rel = str(body.get("file") or "")
            p = (OUT / rel).resolve()
            ok = OUT.resolve() in p.parents and (p.is_file() or (p.is_dir() and p.suffix.lower() == ".key"))
            if not ok:
                return self.send_json({"error": "not found"}, 404)
            trash = Path.home() / ".Trash"
            try:
                if trash.is_dir():  # Mac: move to the Trash so it can be put back
                    dest = trash / p.name
                    n = 1
                    while dest.exists():
                        dest = trash / f"{p.stem} {n}{p.suffix}"
                        n += 1
                    shutil.move(str(p), str(dest))
                elif p.is_dir():
                    shutil.rmtree(p)
                else:
                    p.unlink()
            except OSError as e:
                return self.send_json({"error": f"couldn't delete: {e}"}, 500)
            return self.send_json({"ok": True})
        if path.startswith("/api/ai/"):
            import ai
            try:
                if path == "/api/ai/keys":
                    ai.save_keys({k: body.get(k) for k in ("anthropic_api_key", "gemini_api_key")})
                    return self.send_json({"ok": True})
                bank = get_bank()
                if path == "/api/ai/models":
                    return self.send_json({"models": ai.list_models(bank["settings"], body.get("provider") or None)})
                if path == "/api/ai/check":
                    qids = body.get("question_ids") or []
                    cid = body.get("category_id")
                    if cid and not qids:
                        qids = [l["question_id"] for l in bank["links"].get(cid, [])]
                    ctx = body.get("context") or (bank["cats"].get(cid, {}).get("title", "") if cid else "")
                    return self.send_json(ai.check_questions(bank, qids, ctx))
                if path == "/api/ai/generate":
                    return self.send_json(ai.generate(bank, body.get("topic", ""), body.get("count", 5),
                                                      body.get("difficulty", "mixed"), body.get("notes", ""),
                                                      body.get("type", "standard"), body.get("generations")))
                if path == "/api/ai/tag":
                    qids = body.get("question_ids") or []
                    if body.get("category_id") and not qids:
                        qids = [l["question_id"] for l in bank["links"].get(body["category_id"], [])]
                    if body.get("set_id") and not qids:
                        qids = [l["question_id"] for sl in bank["sets"].get(body["set_id"], [])
                                for l in bank["links"].get(sl["category_id"], [])]
                    return self.send_json(ai.tag_generations(bank, list(dict.fromkeys(qids))))
                if path == "/api/ai/ideas":
                    return self.send_json(ai.category_ideas(bank, body.get("theme", ""), body.get("count", 10),
                                                            body.get("generations"), body.get("notes", "")))
            except ai.AIError as e:
                return self.send_json({"error": str(e)}, 400)
            except Exception as e:
                return self.send_json({"error": f"AI request failed: {e}"}, 500)
            return self.send_json({"error": "not found"}, 404)
        if path == "/api/pick-decks":
            try:
                return self.send_json({"paths": pick_decks()})
            except (ValueError, OSError, subprocess.SubprocessError) as e:
                return self.send_json({"error": str(e)}, 400)
        if path == "/api/pick-folder":
            try:
                return self.send_json({"path": pick_folder()})
            except (ValueError, OSError, subprocess.SubprocessError) as e:
                return self.send_json({"error": str(e)}, 400)
        if path == "/api/import/scan":
            folders = [str(f).strip() for f in body.get("folders", []) if str(f).strip()][:200]
            if not folders:
                return self.send_json({"error": "choose the deck(s) or folder to scan"}, 400)
            args = []
            if body.get("pictures"):
                args.append("--pictures")
            if body.get("clips"):
                args.append("--clips")
            if body.get("again"):
                args.append("--again")
            args += ["--", *folders]  # a folder name starting with "-" stays a folder
            job = start_job("import", f"Reading decks in {', '.join(Path(f).name or f for f in folders)}", args,
                            script="import_decks.py")
            return self.send_json({"job": job} if job else {"error": "something is already running"}, 200 if job else 409)
        if path == "/api/import/apply":
            import bank_write
            import import_decks as imp
            try:
                res = imp.apply_import(import_dir(body.get("run")), body.get("category_keys") or [],
                                       get_bank(), bank_write.writer(ROOT), history=bool(body.get("history")),
                                       deck_sets=[str(x) for x in (body.get("deck_sets") or [])][:500])
            except (bank_write.WriteError, ValueError, FileNotFoundError) as e:
                return self.send_json({"error": str(e)}, 400)
            except Exception as e:
                return self.send_json({"error": f"import failed: {e}"}, 500)
            finally:
                with DATA_LOCK:
                    DATA["bank"] = None  # writes may have happened even on failure: re-read before any retry
            return self.send_json({"ok": True, **res})
        if path == "/api/import/open-review":
            try:
                p = import_dir(body.get("run")) / "review.xlsx"
            except ValueError as e:
                return self.send_json({"error": str(e)}, 400)
            if p.exists():
                open_path(p)
            return self.send_json({"ok": p.exists()})
        if path.startswith("/api/scores/") or path == "/api/delete":
            import bank_write
            fn = {"/api/delete": api_delete, "/api/scores/night": save_night, "/api/scores/team": save_team, "/api/scores/season": save_season,
                  "/api/scores/photo": save_winners_photo, "/api/scores/social": make_social}.get(path)
            if not fn:
                return self.send_json({"error": "not found"}, 404)
            try:
                res = fn(body)
            except (bank_write.WriteError, ValueError, KeyError, TypeError) as e:
                return self.send_json({"error": str(e)}, 400)
            except Exception as e:
                return self.send_json({"error": f"couldn't save: {e}"}, 500)
            finally:
                with DATA_LOCK:
                    DATA["bank"] = None  # writes may have happened even on failure: re-read before any retry
            return self.send_json({"ok": True, **res})
        if path == "/api/upload":
            try:
                rel = save_upload(body.get("kind", "images"), body.get("name", "file"), body.get("data", ""))
            except (ValueError, OSError) as e:
                return self.send_json({"error": str(e)}, 400)
            return self.send_json({"ok": True, "path": rel})
        if path == "/api/run":
            mode = body.get("mode", "build")
            if mode == "video":
                set_id = str(body.get("set_id", ""))
                if not set_id:
                    return self.send_json({"error": "pick a set"}, 400)
                try:
                    secs, ans_secs = int(body.get("seconds", 30)), float(body.get("answer_seconds", 6))
                except (TypeError, ValueError):
                    return self.send_json({"error": "seconds must be numbers"}, 400)
                args = ["--video", set_id, "--video-seconds", str(secs),
                        "--video-answer-seconds", str(ans_secs),
                        "--video-height", "1080" if str(body.get("height")) == "1080" else "720"]
                if not body.get("media", True):
                    args.append("--video-no-media")
                title = f"Video: {set_id}"
            elif mode == "pregame":
                venue_id = str(body.get("venue_id", ""))
                if not re.fullmatch(r"[A-Za-z0-9_-]{1,40}", venue_id):
                    return self.send_json({"error": "pick a venue"}, 400)
                args, title = ["--pregame", venue_id], f"Pregame deck: {venue_id}"
                if body.get("keynote"):
                    args.append("--keynote")
            elif mode == "preview":
                set_id = str(body.get("set_id", ""))
                if not set_id:
                    return self.send_json({"error": "pick a set"}, 400)
                args, title = ["--preview", set_id], f"Preview deck: {set_id}"
                if body.get("keynote"):
                    args.append("--keynote")
            else:
                nights = [n for n in body.get("nights", []) if ":" in n]
                if not nights:
                    return self.send_json({"error": "no nights selected"}, 400)
                args = ["--only", ",".join(nights)]
                if body.get("keynote") and mode != "check":
                    args.append("--keynote")
                if body.get("pregame") and mode != "check":
                    args.append("--pregame-all")
                if mode == "check":
                    args.append("--check")
                elif body.get("record"):
                    args.append("--record")
                title = ("Checking " if mode == "check" else "Building ") + f"{len(nights)} night(s)"
            job = start_job(mode, title, args)
            return self.send_json({"job": job} if job else {"error": "something is already running"},
                                  200 if job else 409)
        if path == "/api/open":
            if body.get("folder"):
                OUT.mkdir(exist_ok=True)
                open_path(OUT)
                return self.send_json({"ok": True})
            p = safe_under(OUT, body.get("file", ""))
            if not p:  # a Keynote package is a folder
                q = (OUT / body.get("file", "")).resolve()
                p = q if q.is_dir() and q.suffix.lower() == ".key" and OUT.resolve() in q.parents else None
            if not p:
                return self.send_json({"error": "file not found"}, 404)
            (reveal_path if body.get("reveal") else open_path)(p)
            return self.send_json({"ok": True})
        if path == "/api/open-sheet":
            target = DATA["sheet_url"] if DATA["sheet_url"] else str(ROOT / "trivia_bank.xlsx")
            webbrowser.open(target) if target.startswith("http") else open_path(target)
            return self.send_json({"ok": True})
        if path == "/api/update":
            with JOB_LOCK:
                busy = not JOB["done"]
            if busy:
                return self.send_json({"error": "Wait until the current job finishes."}, 409)
            r = self_update()
            if r.get("updated") and r.get("restarts"):
                # the login item (launchd) starts TBTgen again when it exits with an error code
                threading.Timer(1.0, lambda: os._exit(75)).start()
            return self.send_json(r, 200 if not r.get("error") else 400)
        if path == "/api/quit":
            self.send_json({"ok": True})
            threading.Thread(target=self.server.shutdown, daemon=True).start()
            return
        self.send_json({"error": "not found"}, 404)


class Server(ThreadingHTTPServer):
    daemon_threads = True

    def handle_error(self, request, client_address):
        if isinstance(sys.exc_info()[1], (BrokenPipeError, ConnectionResetError)):
            return  # a page that went away mid-request: not worth a traceback
        super().handle_error(request, client_address)


def free_port(preferred=8642):
    for port in [preferred, *range(preferred + 1, preferred + 50)]:
        with socket.socket() as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    return 0


def git(*args, timeout=60):
    return subprocess.run(["git", "-C", str(ROOT), *args], capture_output=True, text=True, timeout=timeout)


def version_info():
    """This copy's version (Git commit), or {} when it isn't a Git checkout."""
    if not (ROOT / ".git").exists() or not shutil.which("git"):
        return {}
    try:
        r = git("log", "-1", "--format=%h %cs")
    except (OSError, subprocess.SubprocessError):
        return {}
    if r.returncode:
        return {}
    commit, _, date = r.stdout.strip().partition(" ")
    return {"commit": commit, "date": date, "auto_start": os.environ.get("TBTGEN_LOGIN_ITEM") == "1"}


def self_update():
    """Bring this copy up to date with GitHub (fast-forward only: never overwrites changes made here)."""
    if not version_info():
        return {"error": "This copy of TBTgen wasn't installed with Git, so it can't update itself. "
                         "Run install.sh again (see README)."}
    try:
        before = git("rev-parse", "HEAD").stdout.strip()
        branch = git("rev-parse", "--abbrev-ref", "HEAD").stdout.strip() or "main"
        f = git("fetch", "--quiet", "origin", branch, timeout=180)
        if f.returncode:
            return {"error": "Couldn't reach GitHub: " + (f.stderr.strip() or "unknown error")}
        changed = [ln[3:] for ln in git("status", "--porcelain", "--untracked-files=no").stdout.splitlines()]
        m = git("merge", "--ff-only", "--quiet", "FETCH_HEAD")
        if m.returncode:
            why = (" Files changed on this Mac: " + ", ".join(changed[:5])) if changed else ""
            return {"error": "Couldn't update automatically." + why + " " + m.stderr.strip()}
        after = git("rev-parse", "HEAD").stdout.strip()
    except (OSError, subprocess.SubprocessError) as e:
        return {"error": f"Update failed: {e}"}
    if before == after:
        return {"updated": False, "message": "Already up to date."}
    n = git("rev-list", "--count", f"{before}..{after}").stdout.strip()
    restarts = os.environ.get("TBTGEN_LOGIN_ITEM") == "1"
    return {"updated": True, "restarts": restarts, "changes": n,
            "message": f"Updated ({n} change{'' if n == '1' else 's'}). "
                       + ("TBTgen restarts in a moment: reload this page." if restarts
                          else "Quit TBTgen and open it again to use the new version.")}


def keep_awake():
    """While remote access is on, stop the Mac from idle-sleeping (it can't answer the tunnel asleep)."""
    if sys.platform == "darwin" and shutil.which("caffeinate"):
        try:
            subprocess.Popen(["caffeinate", "-i", "-w", str(os.getpid())])
            return True
        except OSError:
            pass
    return False


def main():
    global REMOTE
    REMOTE = remote.load()
    if remote.problem():
        print("WARNING: " + remote.problem(), file=sys.stderr)
    if REMOTE:
        # the tunnel points at one fixed port
        port = REMOTE["port"]
        try:
            srv = Server(("127.0.0.1", port), Handler)
        except OSError:
            print(f"Port {port} is busy (is TBTgen already running?). Remote access needs that port: "
                  "quit the other copy and try again.", file=sys.stderr)
            sys.exit(1)
    elif "--port" in sys.argv:   # the login item (install.sh) uses a fixed port so a bookmark keeps working
        try:
            port = int(sys.argv[sys.argv.index("--port") + 1])
            srv = Server(("127.0.0.1", port), Handler)
        except (IndexError, ValueError, OSError) as e:
            print(f"Can't use that port: {e}", file=sys.stderr)
            sys.exit(1)
    else:
        srv = Server(("127.0.0.1", free_port()), Handler)
    url = f"http://127.0.0.1:{srv.server_address[1]}/"
    print(f"TBTgen is running at {url}\nLeave this window open while you use it; close it (or click Quit) to stop.")
    if REMOTE:
        awake = keep_awake()
        print(f"Remote access: https://{REMOTE['hostname']}/ (Cloudflare Access sign-in required)"
              + ("; this Mac won't idle-sleep while TBTgen runs." if awake else "."))
    if "--no-browser" not in sys.argv:
        threading.Timer(0.5, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    print("TBTgen stopped.")


PAGE = r"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>TBTgen</title><meta name="referrer" content="no-referrer"><link rel="icon" type="image/png" href="/logo.png">
<link rel="apple-touch-icon" href="/apple-touch-icon.png"><meta name="apple-mobile-web-app-title" content="TBTgen">
<style>
:root{--bg:#f6f5f2;--card:#fff;--ink:#1d1d1f;--muted:#6b6b70;--line:#e3e1dc;--accent:#c2185b;--accent-ink:#fff;
--ok:#1b7f4b;--warn:#a15c00;--bad:#b3261e;--chip:#efede8;--log:#16161a;--logink:#e8e6e3;--gold:#b8860b;--hover:#faf9f6}
@media (prefers-color-scheme:dark){:root{--bg:#141416;--card:#1e1e22;--ink:#ececef;--muted:#9a9aa2;--line:#33333a;
--accent:#ff4f9a;--accent-ink:#1a0710;--ok:#5fd39a;--warn:#f0b35a;--bad:#ff8a80;--chip:#2a2a30;--log:#0d0d0f;--logink:#d6d4d0;--gold:#f5c242;--hover:#24242a}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.45 -apple-system,BlinkMacSystemFont,"Segoe UI",system-ui,sans-serif}
main{max-width:1100px;margin:0 auto;padding:18px 16px 60px}
header{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:10px}
h1{font-size:22px;margin:0;letter-spacing:-.01em}h1 b{color:var(--accent)}h2{font-size:17px;margin:0 0 10px}
nav{display:flex;gap:2px;border-bottom:1px solid var(--line);margin-bottom:16px;overflow-x:auto}
button:disabled{opacity:.45;cursor:not-allowed}
details.more{position:relative;display:inline-block}
details.more>summary{list-style:none;cursor:pointer;padding:4px 10px;border:1px solid var(--line);border-radius:6px;font-size:13px}
details.more>summary::-webkit-details-marker{display:none}
details.more .menu{position:absolute;right:0;z-index:20;background:var(--card, #fff);border:1px solid var(--line);border-radius:8px;padding:6px;display:flex;flex-direction:column;gap:4px;min-width:150px;box-shadow:0 4px 14px rgba(0,0,0,.2)}
@media(max-width:700px){main,body{overflow-x:hidden}table{display:block;overflow-x:auto}.row{flex-wrap:wrap}}
nav .navsep{width:1px;background:var(--line);margin:6px 10px}
@media(max-width:700px){nav{flex-wrap:wrap;overflow-x:visible}nav .navsep{display:none}}
nav a{padding:9px 14px;color:var(--muted);text-decoration:none;border-bottom:2px solid transparent;white-space:nowrap;font-weight:500}
nav a.on{color:var(--ink);border-bottom-color:var(--accent)}nav a:hover{color:var(--ink)}
.pill{font-size:12px;padding:3px 10px;border-radius:99px;background:var(--chip);color:var(--muted);white-space:nowrap}
.pill.busy{background:var(--accent);color:var(--accent-ink);cursor:pointer}
.spacer{flex:1}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:16px;margin-bottom:14px}
.row{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
.label{font-size:12px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);margin-right:4px}
button{font:inherit;border:1px solid var(--line);background:var(--card);color:var(--ink);padding:7px 14px;border-radius:8px;cursor:pointer}
button:hover{border-color:var(--muted)}button:disabled{opacity:.45;cursor:default}
button.primary{background:var(--accent);border-color:var(--accent);color:var(--accent-ink);font-weight:600}
button.sm{padding:3px 10px;font-size:13px}button.link{border:none;background:none;color:var(--accent);padding:0;font-size:13px}
.seg{display:flex}.seg button{border-radius:0;margin-left:-1px}.seg button:first-child{border-radius:8px 0 0 8px;margin-left:0}
.seg button:last-child{border-radius:0 8px 8px 0}.seg button.on,.chip.on{background:var(--ink);color:var(--bg);border-color:var(--ink)}
.chip{padding:5px 11px;border-radius:99px;font-size:13px}
input[type=date],input[type=search],input[type=number],select{font:inherit;padding:6px 9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink)}
input[type=search]{min-width:260px;flex:1}input[type=number]{width:80px}
table{width:100%;border-collapse:collapse;font-size:14px}th,td{text-align:left;padding:8px 6px;border-bottom:1px solid var(--line);vertical-align:top}
th{font-size:12px;text-transform:uppercase;letter-spacing:.05em;color:var(--muted);font-weight:600}
tr.dim td{color:var(--muted)}td.c{width:30px}tr.click{cursor:pointer}tr.click:hover td{background:var(--hover)}
.tag{font-size:12px;padding:2px 8px;border-radius:99px;background:var(--chip);white-space:nowrap;display:inline-block}
.tag.ok{color:var(--ok)}.tag.warn{color:var(--warn)}.tag.bad{color:var(--bad)}.tag.gold{color:var(--gold)}
.empty{color:var(--muted);padding:20px 0;text-align:center}
.muted{color:var(--muted)}.small{font-size:13px}.mono{font-family:ui-monospace,Menlo,monospace;font-size:12.5px}
pre{background:var(--log);color:var(--logink);border-radius:10px;padding:12px;margin:0;max-height:300px;overflow:auto;font:12.5px/1.5 ui-monospace,Menlo,monospace;white-space:pre-wrap}
.note{border-left:3px solid var(--warn);padding:8px 12px;background:var(--chip);border-radius:6px;margin-bottom:12px}
.note.bad{border-color:var(--bad)}.note code{font-size:12.5px}
.ln-err{color:#ff8a80}.ln-warn{color:#f0b35a}.ln-ok{color:#5fd39a}.ln-skip{color:#9a9aa2}
.grid3{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
.rnd{border:1px solid var(--line);border-radius:10px;padding:10px}.rnd h4{margin:0 0 6px;font-size:13px;color:var(--muted);text-transform:uppercase;letter-spacing:.05em}
.cat{padding:6px 0;border-top:1px dashed var(--line)}.cat:first-of-type{border-top:none}
.bar{height:10px;background:var(--chip);border-radius:99px;overflow:hidden}.bar i{display:block;height:100%;background:var(--accent);width:0;transition:width .4s}
video{width:100%;max-height:62vh;background:#000;border-radius:10px}
.thumb{width:84px;height:56px;object-fit:cover;border-radius:6px;background:var(--chip)}
.detail{background:var(--hover)}.detail td{padding:12px}.detail img{max-height:160px;border-radius:8px;margin-right:10px}
.kv{display:grid;grid-template-columns:max-content 1fr;gap:4px 16px;font-size:14px}.kv div:nth-child(odd){color:var(--muted)}
.ok-i{color:var(--ok)}.bad-i{color:var(--bad)}
.hidden{display:none!important}
dialog{border:1px solid var(--line);border-radius:14px;background:var(--card);color:var(--ink);padding:0;width:min(760px,94vw);max-height:90vh}
dialog::backdrop{background:rgba(0,0,0,.45)}
dialog[open]{display:flex;flex-direction:column;overflow:hidden}dialog .db{flex:1 1 auto}dialog:has(.sgrid){width:min(1100px,96vw)}
dialog .dh{display:flex;align-items:center;gap:10px;padding:14px 18px;border-bottom:1px solid var(--line);position:sticky;top:0;background:var(--card);z-index:1}
dialog .db{padding:16px 18px;overflow:auto;max-height:calc(90vh - 130px)}dialog .df{display:flex;gap:10px;padding:12px 18px;border-top:1px solid var(--line);position:sticky;bottom:0;background:var(--card)}
.f{display:grid;grid-template-columns:150px 1fr;gap:10px 14px;align-items:start}.f>label{padding-top:7px;color:var(--muted);font-size:14px}
.f input[type=text],.f textarea,.f select{width:100%;font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink)}
.f textarea{min-height:76px;resize:vertical}
.pickrow input[type=text],dialog input[type=text]{font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink)}.f .hint{font-size:12px;color:var(--muted);margin-top:3px}
.pickrow{display:flex;gap:6px;align-items:center;flex-wrap:wrap}.pickrow input[type=text]{flex:1;min-width:160px}.pickrow img{height:46px;border-radius:6px}
.slot{display:flex;gap:8px;align-items:flex-start;padding:7px 0;border-bottom:1px dashed var(--line)}.slot .n{width:22px;color:var(--muted);font-weight:600;padding-top:2px}
.slot .t{flex:1}.slot button{padding:2px 8px;font-size:13px}
.res{max-height:220px;overflow:auto;border:1px solid var(--line);border-radius:8px;margin-top:6px}.res div{padding:6px 10px;border-bottom:1px solid var(--line);display:flex;gap:8px;align-items:center}
.res div:last-child{border-bottom:none}.res .t{flex:1;font-size:14px}
.sgrid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}.sgrid .rnd select{width:100%;margin-bottom:4px;font-size:13px;text-overflow:ellipsis}.sgrid label.b{font-size:12px;color:var(--muted);display:flex;gap:4px;align-items:center;margin-bottom:8px}
.warnlist div{font-size:13px;margin:2px 0}
#toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:var(--ink);color:var(--bg);padding:10px 18px;border-radius:10px;font-size:14px;z-index:99;opacity:0;transition:opacity .25s;pointer-events:none}
#toast.show{opacity:1}#toast.err{background:var(--bad);color:#fff}
select.setpick{font-size:13px;padding:3px 6px}
.airesult{border:1px solid var(--line);border-radius:10px;padding:12px;margin-bottom:10px}
.airesult .q{font-weight:600}.airesult ul{margin:6px 0 6px 18px;padding:0}.airesult li{font-size:14px}
.sugg{background:var(--hover);border-radius:8px;padding:8px 10px;margin:6px 0;font-size:14px}
.ai-busy{display:flex;gap:10px;align-items:center;padding:18px 0;color:var(--muted)}
.spin{width:18px;height:18px;border:2px solid var(--line);border-top-color:var(--accent);border-radius:50%;animation:sp 0.8s linear infinite}
@keyframes sp{to{transform:rotate(360deg)}}
.gen{display:flex;gap:10px;align-items:flex-start;border-bottom:1px dashed var(--line);padding:9px 0}.gen input{margin-top:4px}
.gchips{display:inline-flex;gap:4px;flex-wrap:wrap}.gchip{font-size:11px;padding:1px 7px;border-radius:99px;background:var(--chip);color:var(--muted);white-space:nowrap}
.gpick{display:flex;gap:6px;flex-wrap:wrap}.gpick label{display:flex;gap:4px;align-items:center;font-size:13px;border:1px solid var(--line);border-radius:99px;padding:3px 10px;cursor:pointer}
.gpick label:has(input:checked){background:var(--ink);color:var(--bg);border-color:var(--ink)}.gpick input{display:none}
.mix{display:grid;grid-template-columns:max-content 1fr max-content;gap:3px 10px;align-items:center;font-size:12.5px;max-width:420px}
.mix .b{height:8px;background:var(--chip);border-radius:99px;overflow:hidden}.mix .b i{display:block;height:100%;background:var(--accent)}
.mix .lo{color:var(--warn)}
.dtag{font-size:11px;padding:1px 7px;border-radius:99px;white-space:nowrap;border:1px solid var(--line)}
.dtag.easy{color:var(--ok)}.dtag.medium{color:var(--warn)}.dtag.hard{color:var(--bad)}
@media (max-width:760px){.f{grid-template-columns:1fr}.f>label{padding-top:0}.sgrid{grid-template-columns:1fr}}
@media (max-width:760px){.grid3{grid-template-columns:1fr}.hide-sm{display:none}input[type=search]{min-width:0}}
th[data-sort]{cursor:pointer;user-select:none;white-space:nowrap}th[data-sort]:hover{color:var(--text,#000)}
th.asc::after{content:" ▲";font-size:.75em}th.desc::after{content:" ▼";font-size:.75em}
.pager{display:flex;gap:10px;align-items:center;justify-content:center;padding:10px 0 4px}
.brandlogo{height:44px;width:44px;border-radius:9px;background:#000;margin-right:2px}
.mk-red{color:#d32f2f}.mk-gold{color:#b8860b}
.slideprev{background:#000;color:#fff;border-radius:8px;padding:12px 14px;font-family:"Trebuchet MS",sans-serif;line-height:1.3}
.slideprev .mk-red{color:#e53935}.slideprev .mk-gold{color:#f5c242}.slideprev .pn .mi{font-style:normal}.slideprev .pq{font-weight:bold;white-space:pre-wrap}
.slideprev .pn{font-style:italic;font-size:.88em;margin-top:2px;white-space:pre-wrap}.slideprev .pa{color:#f5c242;font-weight:bold;font-size:1.2em;margin-top:10px}
</style></head><body><main>
<header><img class="brandlogo" src="/logo.png" alt="Trivia By Troy"><h1><b>TBT</b>gen</h1><span class="pill" id="source">…</span><span class="pill busy hidden" id="busy" title="Show progress"></span>
<span class="spacer"></span><button id="reloadData" title="Read the spreadsheet again">Reload data</button>
<button id="openSheet" class="hidden">Open spreadsheet</button><button id="quit" title="Stop TBTgen">Quit</button></header>
<nav id="tabs"><a data-tab="nights">Nights</a><a data-tab="sets">Sets</a><a data-tab="scores">Scores</a><a data-tab="files">Files</a><a data-tab="video">Video</a>
<span class="navsep" title="Setting up"></span><a data-tab="categories">Categories</a><a data-tab="questions">Questions</a><a data-tab="venues">Venues</a><a data-tab="import">Import</a>
<span class="navsep"></span><a data-tab="settings">Settings</a><a data-tab="status">Status</a></nav>
<div id="notes"></div>

<!-- ============================== NIGHTS -->
<section data-pane="nights">
<div class="card">
  <div class="row" style="margin-bottom:12px"><span class="label">Week</span>
    <div class="seg" id="weekSeg"><button data-week="this">This week</button><button data-week="next">Next week</button></div>
    <input type="date" id="pick" title="Any date in the week"></div>
  <div class="row"><span class="label">Days</span><span id="days" class="row" style="gap:6px"></span></div>
</div>
<div class="card">
  <div class="row" style="margin-bottom:8px"><strong id="range">Loading…</strong><span class="spacer"></span>
    <button id="all" class="sm">Select all</button><button id="none" class="sm">Select none</button></div>
  <table><thead><tr><th class="c"></th><th data-tbl="nights" data-sort="date">Day</th><th class="hide-sm" data-tbl="nights" data-sort="date">Date</th><th data-tbl="nights" data-sort="venue">Venue</th><th data-tbl="nights" data-sort="host">Host</th><th data-tbl="nights" data-sort="set">Set</th></tr></thead>
  <tbody id="rows"></tbody></table>
  <div class="row" style="margin-top:14px">
    <button id="check">Check</button><button id="build" class="primary">Build</button>
    <label class="row" style="gap:6px" title="Writes what was played to the Usage tab, so repeat checks know about it">
      <input type="checkbox" id="record"> Mark these questions as used (so they aren't repeated)</label>
    <label class="row" style="gap:6px" title="Mac only: Keynote opens each deck, fixes the timing and saves a .key next to the .pptx">
      <input type="checkbox" id="keynoteCopies"> Also make Keynote copies</label>
    <label class="row" style="gap:6px" title="The deck that plays while teams arrive: welcome, last week's winners, season standings…">
      <input type="checkbox" id="pregameToo"> Also make pregame decks</label>
    <span class="spacer"></span><button id="openout">Open decks folder</button></div>
</div>
</section>

<!-- ============================== SETS -->
<section data-pane="sets" class="hidden">
<div class="card"><div class="row"><span class="muted small">Each set is 3 rounds × 3 categories, with one bonus category.</span><span class="spacer"></span>
  <button class="primary" id="newSet">New set</button></div></div>
<div class="card"><div class="row"><input type="search" id="sSearch" placeholder="Search sets, categories, nights…">
  <select id="sSort"><option value="id-desc">Newest set ID first</option><option value="id-asc">Oldest set ID first</option>
  <option value="night-asc">Next night first</option><option value="night-desc">Latest night first</option><option value="status">Problems first</option></select>
  <span class="muted small" id="sCount"></span></div></div>
<div id="setsList"><div class="empty">Loading…</div></div><div id="pg-sets"></div></section>

<!-- ============================== CATEGORIES -->
<section data-pane="categories" class="hidden">
<div class="card"><div class="row"><input type="search" id="cSearch" placeholder="Search categories…">
  <label class="row small" style="gap:5px"><input type="checkbox" id="cRetired"> show retired</label>
  <span class="muted small" id="cCount"></span><span class="spacer"></span><button id="ideasBtn">Category ideas with AI…</button><button class="primary" id="newCat">New category</button></div></div>
<div class="card" style="padding:6px 16px"><table><thead><tr><th data-tbl="cats" data-sort="id">ID</th><th data-tbl="cats" data-sort="label">Category</th><th class="hide-sm" data-tbl="cats" data-sort="type">Type</th><th data-tbl="cats" data-sort="n">Questions</th>
  <th class="hide-sm" data-tbl="cats" data-sort="last">Last played</th><th class="hide-sm" data-tbl="cats" data-sort="sets">In sets</th></tr></thead><tbody id="cRows"></tbody></table><div id="pg-cats"></div></div>
</section>

<!-- ============================== QUESTIONS -->
<section data-pane="questions" class="hidden">
<div class="card"><div class="row"><input type="search" id="qSearch" placeholder="Search questions, answers, IDs…">
  <select id="qCat"><option value="">All categories</option></select>
  <select id="qGen"><option value="">All ages</option><option>Boomer</option><option>Gen X</option><option>Millennial</option><option>Gen Z</option><option>Gen Alpha</option><option value="untagged">Not tagged yet</option></select>
  <select id="qDiff"><option value="">Any difficulty</option><option>easy</option><option>medium</option><option>hard</option><option value="unrated">Not rated yet</option></select>
  <span class="muted small" id="qCount"></span>
  <span class="spacer"></span><button class="primary" id="newQ">New question</button></div>
  <p class="muted small" style="margin:10px 0 0">Click a question for details and Edit. Changes are saved straight to the spreadsheet.</p></div>
<div class="card" style="padding:6px 16px"><table><thead><tr><th class="hide-sm" data-tbl="q" data-sort="media" title="Sort by picture / clip"></th><th data-tbl="q" data-sort="id">ID</th><th data-tbl="q" data-sort="question">Question</th><th data-tbl="q" data-sort="answer">Answer</th>
  <th class="hide-sm" data-tbl="q" data-sort="cats">Categories</th><th class="hide-sm" data-tbl="q" data-sort="asked">Asked</th></tr></thead><tbody id="qRows"></tbody></table><div id="pg-q"></div></div>
</section>

<!-- ============================== VENUES -->
<section data-pane="scores" class="hidden">
<div class="card"><div class="row"><select id="scVenue"></select><select id="scSeason"></select>
  <button id="scSeasonEdit" class="sm">Season settings</button><button id="scSeasonNew" class="sm">New season</button>
  <span class="spacer"></span><button id="scPregame" title="The deck that plays while teams arrive: welcome, last week's winners, standings…">Pregame deck</button><button id="scImport">Import results file…</button><button class="primary" id="scNight">Enter a night's scores</button>
  <input type="file" id="scFile" accept=".json,application/json" class="hidden"></div>
  <p class="muted small" style="margin:10px 0 0" id="scRules"></p></div>
<div id="scBody"><div class="empty">Loading…</div></div>
</section>

<section data-pane="venues" class="hidden">
<div class="card"><div class="row"><input type="search" id="vnSearch" placeholder="Search venues…">
  <label class="row small" style="gap:5px"><input type="checkbox" id="vnInactive"> show inactive</label>
  <span class="muted small" id="vnCount"></span><span class="spacer"></span><button class="primary" id="newVenue">New venue</button></div>
  <p class="muted small" style="margin:10px 0 0">The calendar name must match how the venue is written in calendar events (“<i>Calendar name</i> - Host”).
  Venues without a logo use the Trivia By Troy logo.</p></div>
<div class="card" style="padding:6px 16px"><table><thead><tr><th data-tbl="vn" data-sort="logo" title="Sort by logo"></th><th data-tbl="vn" data-sort="name">Venue</th><th data-tbl="vn" data-sort="night">Night</th><th class="hide-sm" data-tbl="vn" data-sort="cal">Calendar name</th>
  <th class="hide-sm" data-tbl="vn" data-sort="region">Region</th><th class="hide-sm" data-tbl="vn" data-sort="next">Next night</th></tr></thead><tbody id="vnRows"></tbody></table><div id="pg-vn"></div></div>
</section>

<!-- ============================== IMPORT -->
<section data-pane="import" class="hidden">
<div class="card"><h2 style="margin-bottom:4px">Import old decks</h2>
  <p class="muted small" style="margin:0 0 12px">Each deck becomes a set in the bank: its categories, questions, bonus round and tiebreakers,
    so TBTgen can rebuild that game. Nothing changes until you click Add.</p>
  <div class="row"><button id="imPickDecks" class="primary">Choose decks…</button><button id="imPick">Choose folder…</button>
    <span class="spacer"></span><button class="primary" id="imScan">Scan</button></div>
  <div id="imChosen" class="small" style="margin-top:10px"></div>
  <details style="margin-top:8px"><summary class="small muted">Options</summary><div style="margin-top:8px">
    <textarea id="imFolder" rows="3" placeholder="Paths to scan, one per line (filled in by the buttons above)" style="width:100%;font:12px ui-monospace,monospace"></textarea>
    <div class="row small" style="margin-top:6px;gap:14px"><label class="row" style="gap:6px"><input type="checkbox" id="imPics" checked> import pictures</label>
      <label class="row" style="gap:6px"><input type="checkbox" id="imClips"> import song &amp; movie clips (big)</label>
      <label class="row" style="gap:6px"><input type="checkbox" id="imAgain"> scan decks already added again</label>
      <label class="row" style="gap:6px" title="Puts each night on the Schedule and logs its questions as played at that venue (venue + date from the file name)"><input type="checkbox" id="imHistory" checked> record each night as played</label></div></div></details>
</div>
<div class="card hidden" id="imLive"><div class="row" style="margin-bottom:8px"><strong id="imLiveTitle">Reading…</strong><span class="spacer"></span><span class="muted small" id="imPct"></span></div>
  <div class="bar"><i id="imBar"></i></div><div id="imErr" style="margin-top:8px"></div><div id="imLiveList" style="margin-top:8px"></div></div>
<div id="imDecks"></div>
<div class="card hidden" id="imAddBar" style="position:sticky;bottom:10px;z-index:5"><div class="row"><span id="imAddInfo" class="small"></span><span class="spacer"></span>
  <button class="primary" id="imAdd">Add</button></div></div>
<details class="card"><summary><strong>Earlier scans</strong></summary><div id="imRuns" class="muted small" style="margin-top:8px">None yet.</div></details>
</section>

<!-- ============================== SETTINGS -->
<section data-pane="settings" class="hidden">
<div class="card"><h2>Settings</h2><p class="muted small" style="margin-top:0">These live on the spreadsheet's Settings tab and apply to every deck and video.</p>
  <div class="f" id="stForm"><div class="empty">Loading…</div></div>
  <div class="row" style="margin-top:14px"><button class="primary" id="stSave" disabled>Save changes</button><span class="muted small" id="stDirty"></span></div></div>
<div class="card" id="aiCard"><h2>AI assistant</h2>
  <p class="muted small" style="margin-top:0">Used only when you click <b>Check with AI</b> or <b>Generate with AI</b>. It suggests; you decide what to keep.
  Keys are stored only on this computer (tbtgen_config.json), never in the spreadsheet or GitHub.</p>
  <div class="f">
    <label>Provider</label><div><select id="aiProvider"><option value="anthropic">Claude (Anthropic)</option><option value="gemini">Gemini (Google)</option></select></div>
    <label>Model</label><div><div class="pickrow"><input type="text" id="aiModel" list="aiModelList" placeholder="default"><datalist id="aiModelList"></datalist>
      <button class="sm" id="aiList">List models</button></div><div class="hint" id="aiModelHint"></div></div>
    <label>Effort</label><div><select id="aiEffort"><option value="low">low (cheapest)</option><option value="medium">medium</option><option value="high">high (most careful)</option></select>
      <div class="hint">How hard the AI thinks. Higher costs more. Applies to Claude.</div></div>
    <label>Fact-check online</label><div><label class="row small" style="gap:6px"><input type="checkbox" id="aiWeb"> let the AI search the web to verify facts (recommended; small extra cost per search)</label></div>
    <label>Claude API key</label><div><input type="password" id="aiKeyA" autocomplete="off" style="width:100%;font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink)">
      <div class="hint">From console.anthropic.com → API keys. Leave blank to keep the saved one.</div></div>
    <label>Gemini API key</label><div><input type="password" id="aiKeyG" autocomplete="off" style="width:100%;font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:8px;background:var(--card);color:var(--ink)">
      <div class="hint">From aistudio.google.com → Get API key. Leave blank to keep the saved one.</div></div>
  </div>
  <div class="row" style="margin-top:14px"><button class="primary" id="aiSave">Save AI settings</button><span class="small muted" id="aiUsage"></span></div></div>
<div class="card"><h2>Add a setting</h2><div class="pickrow"><input type="text" id="stNewKey" placeholder="key (e.g. video_media_extra_seconds)">
  <input type="text" id="stNewVal" placeholder="value" style="max-width:160px"><input type="text" id="stNewMeaning" placeholder="what it's for (optional)">
  <button id="stAdd">Add</button></div><div class="hint muted small" style="margin-top:6px">Known extras: <span class="mono">video_media_extra_seconds</span> (seconds after a clip in videos, default 10).</div></div>
</section>

<!-- ============================== VIDEO -->
<section data-pane="video" class="hidden">
<div class="card"><h2>At-home video</h2>
  <p class="muted small" style="margin-top:0">One video per set: title, how to play, three rounds with a countdown on every question,
  answers after each round, and a thanks-for-playing card. Music and movie clips play on their questions.</p>
  <div class="row" style="margin-bottom:10px"><span class="label">Set</span><select id="vSet"></select>
    <span class="label" style="margin-left:10px">Size</span><div class="seg" id="vSize"><button data-h="720" class="on">720p</button><button data-h="1080">1080p</button></div></div>
  <div class="row" style="margin-bottom:10px">
    <label class="row" style="gap:6px">Seconds per question <input type="number" id="vSec" value="30" min="5" max="120"></label>
    <label class="row" style="gap:6px">Seconds per answer <input type="number" id="vAns" value="6" min="2" max="30" step="0.5"></label></div>
  <div class="row" style="margin-bottom:12px"><label class="row" style="gap:6px"><input type="checkbox" id="vMedia" checked>
    Include music &amp; movie categories</label>
    <span class="muted small">Song and movie clips may be copyrighted: fine to watch at home, risky to post publicly.</span></div>
  <div class="row"><button class="primary" id="vBuild">Make video</button><span class="muted small" id="vEta"></span></div>
</div>
<div class="card hidden" id="vProgress"><div class="row" style="margin-bottom:8px"><strong id="vTitle">Making video…</strong>
  <span class="spacer"></span><span class="muted small" id="vPct"></span></div><div class="bar"><i id="vBar"></i></div></div>
<div class="card hidden" id="vPlayerCard"><div class="row" style="margin-bottom:8px"><strong id="vPlayerTitle"></strong><span class="spacer"></span>
  <button class="sm" id="vDownload">Download</button><button class="sm" id="vOpen">Open in player</button><button class="sm" id="vReveal">Show in folder</button></div>
  <video id="vPlayer" controls preload="metadata"></video><div class="muted small" id="vMeta" style="margin-top:6px"></div></div>
<div class="card"><h2>Made so far</h2><div id="vList" class="muted">None yet.</div></div>
</section>

<!-- ============================== FILES -->
<section data-pane="files" class="hidden">
<div class="card"><div class="row"><div class="seg" id="fKind"><button data-k="" class="on">All</button><button data-k="deck">Decks</button>
  <button data-k="answer key">Answer keys</button><button data-k="video">Videos</button><button data-k="scorekeeper">Scorekeepers</button><button data-k="image">Images</button></div><input type="search" id="fSearch" placeholder="Filter by name…">
  <span class="spacer"></span><button id="fOpenFolder">Open folder</button></div></div>
<div class="card" style="padding:6px 16px"><table><thead><tr><th data-tbl="files" data-sort="name">Name</th><th class="hide-sm" data-tbl="files" data-sort="kind">Kind</th><th class="hide-sm" data-tbl="files" data-sort="size">Size</th><th class="hide-sm" data-tbl="files" data-sort="made">Made</th><th></th></tr></thead>
  <tbody id="fRows"></tbody></table><div id="pg-files"></div></div>
<div class="card hidden" id="fView"><div class="row" style="margin-bottom:8px"><strong id="fViewTitle"></strong><span class="spacer"></span>
  <button class="sm" id="fViewClose">Close</button></div><pre id="fViewBody" style="max-height:480px"></pre></div>
</section>

<!-- ============================== STATUS -->
<section data-pane="status" class="hidden"><div id="statusBody"><div class="empty">Loading…</div></div></section>

<!-- ============================== DIALOGS -->
<dialog id="dlg"><div class="dh"><strong id="dlgTitle"></strong><span class="spacer"></span><button class="sm" data-close>✕</button></div>
  <div class="db" id="dlgBody"></div><div class="df" id="dlgFoot"></div></dialog>
<dialog id="dlg2"><div class="dh"><strong id="dlg2Title"></strong><span class="spacer"></span><button class="sm" data-close>✕</button></div>
  <div class="db" id="dlg2Body"></div><div class="df" id="dlg2Foot"></div></dialog>
<div id="toast"></div>

<!-- ============================== RUN LOG (shared) -->
<section class="card hidden" id="runcard">
  <div class="row" style="margin-bottom:8px"><strong id="runtitle">Running…</strong><span class="spacer"></span><button class="sm" id="runHide">Hide</button></div>
  <pre id="log"></pre><div id="runfiles" class="row" style="margin-top:10px"></div>
</section>
</main>
<script>
const T="__TOKEN__",REMOTE=__REMOTE__,$=s=>document.querySelector(s),$$=s=>[...document.querySelectorAll(s)];
const DAYS=["Mon","Tue","Wed","Thu","Fri","Sat","Sun"];
const S={week:[0,1,2,3,4].includes(new Date().getDay())?"this":"next",autoWeek:true,nights:[],dayOn:new Set(DAYS),polling:null,files:[],fKind:"",vHeight:"720",sets:[],qTimer:null,loaded:{}};
/* ---------- sorting & paging (any table: <th data-tbl="id" data-sort="key">, a #pg-id div for the pager) ---------- */
const SORT=(()=>{try{return JSON.parse(localStorage.getItem("tbt_sort"))||{}}catch(e){return {}}})(),PAGE={},RENDER={};
const plainTxt=s=>String(s??"").replace(/\*+|\[\/?(red|gold)?\]/gi,"");
function sortRows(id,rows,getters,dflt){const st=SORT[id]||dflt;if(!st||!getters[st.key])return rows;const g=getters[st.key];
  return rows.map((r,i)=>[r,g(r),i]).sort((a,b)=>{const x=a[1],y=b[1];const ex=x===""||x==null,ey=y===""||y==null;if(ex!==ey)return ex?1:-1;
    const c=(typeof x==="number"&&typeof y==="number")?x-y:String(x).localeCompare(String(y),undefined,{numeric:true,sensitivity:"base"});return c*st.dir||a[2]-b[2]}).map(a=>a[0])}
function pageRows(id,rows,size){const pages=Math.max(1,Math.ceil(rows.length/size));const pg=Math.min(PAGE[id]||0,pages-1);PAGE[id]=pg;
  const el=document.getElementById("pg-"+id);
  if(el)el.innerHTML=pages>1?`<div class="pager"><button class="sm" data-pg="${id}:-1" ${pg?"":"disabled"}>‹ Prev</button><span class="small muted">${pg*size+1}–${Math.min(rows.length,(pg+1)*size)} of ${rows.length}</span><button class="sm" data-pg="${id}:1" ${pg<pages-1?"":"disabled"}>Next ›</button></div>`:"";
  return rows.slice(pg*size,(pg+1)*size)}
function markSort(id,dflt){const st=SORT[id]||dflt;document.querySelectorAll(`th[data-tbl="${id}"]`).forEach(th=>{th.classList.remove("asc","desc");
  if(st&&th.dataset.sort===st.key)th.classList.add(st.dir>0?"asc":"desc")})}
document.addEventListener("click",e=>{const th=e.target.closest("th[data-sort]");
  if(th){const id=th.dataset.tbl,k=th.dataset.sort,cur=SORT[id];SORT[id]={key:k,dir:cur&&cur.key===k?-cur.dir:1};PAGE[id]=0;
    try{localStorage.setItem("tbt_sort",JSON.stringify(SORT))}catch(_){}if(RENDER[id])RENDER[id]();return}
  const pb=e.target.closest("[data-pg]");if(pb){const [id,d]=pb.dataset.pg.split(":");PAGE[id]=(PAGE[id]||0)+(+d);if(RENDER[id])RENDER[id]();
    const t=document.getElementById("pg-"+id);const tbl=t&&t.previousElementSibling;if(tbl&&tbl.getBoundingClientRect().top<0)tbl.scrollIntoView({block:"start"})}});
const store={get(k,d){try{const v=localStorage.getItem("tbt_"+k);return v===null?d:JSON.parse(v)}catch(e){return d}},set(k,v){try{localStorage.setItem("tbt_"+k,JSON.stringify(v))}catch(e){}}};
const get=p=>fetch(p+(p.includes("?")?"&":"?")+"t="+T).then(r=>r.json());
// put the Google Sheet's script on the clipboard (to paste into Extensions → Apps Script)
async function copyScript(){const r=await get("/api/sheet-script").catch(e=>({error:String(e)}));if(r.error){toast(r.error,true);return}
  try{await navigator.clipboard.writeText(r.text);toast(`Script ${r.version} copied: paste it over everything in Apps Script, save, then deploy a New version`)}
  catch(e){toast("Couldn't copy: "+e,true)}}
const post=(p,b)=>fetch(p,{method:"POST",headers:{"Content-Type":"application/json","X-TBTgen-Token":T},body:JSON.stringify(b||{})}).then(r=>r.json());
// slide-text markup, same rules as build.markup_runs: *italic* **bold** [red]..[/red] [gold]..[/gold]
function md(s){let t=esc(s).replace(/\\\*/g,"\x07").replace(/\\\[/g,"\x08"),p;
  do{p=t;t=t.replace(/(?<![\w*])\*\*\*(?=[^\s*])([\s\S]+?)(?<=[^\s*])\*\*\*(?![\w*])/g,"<b><i>$1</i></b>")
    .replace(/(?<![\w*])\*\*(?=[^\s*])([\s\S]+?)(?<=[^\s*])\*\*(?![\w*])/g,"<b>$1</b>")
    .replace(/(?<![\w*])\*(?=[^\s*])([\s\S]+?)(?<=[^\s*])\*(?![\w*])/g,'<i class="mi">$1</i>')
    .replace(/\[(red|gold)\]([\s\S]*?)\[\/(?:\1)?\]/gi,(m,c,x)=>`<span class="mk-${c.toLowerCase()}">${x}</span>`)}while(p!==t);
  return t.replace(/\x07/g,"*").replace(/\x08/g,"[")}
const esc=s=>String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));
const fileUrl=(rel,dl)=>`/api/file?name=${encodeURIComponent(rel)}&t=${T}${dl?"&download=1":""}`;
const assetUrl=rel=>`/api/asset?name=${encodeURIComponent(rel)}&t=${T}`;
const fmtDate=s=>s?new Date(s+"T12:00:00").toLocaleDateString(undefined,{month:"short",day:"numeric"}):"";
const fmtLong=s=>s?new Date(s+"T12:00:00").toLocaleDateString(undefined,{weekday:"short",month:"short",day:"numeric",year:"numeric"}):"";
const fmtSize=b=>b>1e9?(b/1e9).toFixed(1)+" GB":b>1e6?(b/1e6).toFixed(1)+" MB":Math.max(1,Math.round(b/1e3))+" KB";
const fmtLen=s=>`${Math.floor(s/60)}:${String(Math.round(s%60)).padStart(2,"0")}`;

/* ---------- tabs ---------- */
function showTab(t){if(!$(`[data-pane="${t}"]`))t="nights";store.set("tab",t);
  $$("nav a").forEach(a=>a.classList.toggle("on",a.dataset.tab===t));$$("[data-pane]").forEach(p=>p.classList.toggle("hidden",p.dataset.pane!==t));
  if(location.hash!=="#"+t)history.replaceState(null,"","#"+t);
  ({nights:()=>S.loaded.nights||loadWeek(),sets:loadSets,categories:loadCats,questions:()=>S.loaded.q||loadQuestions(),venues:loadVenues,scores:loadScores,video:loadVideoTab,files:loadFiles,import:loadImportTab,settings:loadSettings,status:loadStatus}[t]||(()=>{}))()}
$$("nav a").forEach(a=>a.onclick=()=>showTab(a.dataset.tab));
window.addEventListener("hashchange",()=>{const t=location.hash.slice(1);if(t&&t!==store.get("tab",""))showTab(t)});

/* ---------- nights ---------- */
function chips(){$("#days").innerHTML=DAYS.map(d=>`<button class="chip${S.dayOn.has(d)?" on":""}" data-d="${d}">${d}</button>`).join("");
  $$("#days .chip").forEach(b=>b.onclick=()=>{const d=b.dataset.d;S.dayOn.has(d)?S.dayOn.delete(d):S.dayOn.add(d);store.set("days",[...S.dayOn]);chips();renderNights()})}
RENDER.nights=()=>renderNights();
function renderNights(){const shown=sortRows("nights",S.nights.filter(n=>S.dayOn.has(n.day)),{date:n=>n.date,venue:n=>n.venue,host:n=>n.host,set:n=>n.set_id});markSort("nights");
  if(S.rangeTxt)$("#range").textContent=S.rangeTxt+(shown.length<S.nights.length?` · ${shown.length} shown`:"");
  $("#rows").innerHTML=shown.length?shown.map(n=>{const ok=n.status==="ok";
    const cal=n.status==="cancelled"?`<div class="small" style="color:var(--bad);margin-top:3px">✗ cancelled in the calendar${n.set_id?` (set ${esc(n.set_id)} was picked)`:""}</div>`:
      n.calendar?`<div class="small" style="color:var(--warn);margin-top:3px">⚠ ${esc(n.calendar)} <button class="sm" data-calok="${n.date}" data-venue="${esc(n.venue_id)}" title="Clear this note">OK</button></div>`:"";
    const tag=n.status==="cancelled"?"":n.status==="no_venue"?`<span class="tag bad">venue not on Venues tab</span>`:
      `<select class="setpick" data-date="${n.date}" data-venue="${esc(n.venue_id)}" title="Pick the set for this night (saved to the spreadsheet)">
        <option value="">— no set yet —</option>${(S.setIds||[]).map(id=>`<option value="${esc(id)}"${id===n.set_id?" selected":""}>${esc(id)}${setWeek(id)?" · "+esc(setWeek(id)):""}</option>`).join("")}
        ${n.status==="bad_set"?`<option selected>${esc(n.set_id)} (not on Sets tab)</option>`:""}</select>`;
    return `<tr class="${ok?"":"dim"}"><td class="c"><input type="checkbox" data-k="${n.date}:${esc(n.venue_id)}" ${ok&&n.sel!==false?"checked":""} ${ok?"":"disabled"}></td>
      <td>${n.day}</td><td class="hide-sm">${fmtDate(n.date)}</td><td>${md(n.venue)}${n.fit&&n.fit.audience.length?`<div>${gchips(n.fit.audience)}</div>`:""}</td><td>${md(n.host)}</td>
      <td>${tag}${cal}${n.fit&&n.fit.low&&n.fit.low.length?`<div class="small" style="color:var(--warn);margin-top:3px" title="Under a quarter of this set's tagged questions suit them">⚠ light on ${esc(n.fit.low.join(", "))}</div>`:""}</td></tr>`}).join("")
    :`<tr><td colspan="6" class="empty">No nights on the schedule for these days. The sheet copies them from the calendar (Trivia By Troy menu → Sync schedule from calendar now, or turn on the daily sync), then Reload data.</td></tr>`;
  $$("#rows input").forEach(c=>c.onchange=()=>{const n=S.nights.find(x=>`${x.date}:${x.venue_id}`===c.dataset.k);if(n)n.sel=c.checked;countSel()});
  $$("#rows select.setpick").forEach(sel=>sel.onchange=async()=>{sel.disabled=true;
    const r=await edit({op:"upsert",tab:"Schedule",key:{date:sel.dataset.date,venue_id:sel.dataset.venue},values:{set_id:sel.value}});
    if(r)toast(sel.value?`Set ${sel.value} saved for ${sel.dataset.venue}`:"Set cleared");S.loaded={};loadWeek()});
  $$("#rows [data-calok]").forEach(b=>b.onclick=async()=>{b.disabled=true;
    const r=await edit({op:"upsert",tab:"Schedule",key:{date:b.dataset.calok,venue_id:b.dataset.venue},values:{calendar_status:""}});
    if(r){S.loaded={};loadWeek()}else b.disabled=false});countSel()}
const selected=()=>$$("#rows input:checked").map(c=>c.dataset.k);
function countSel(){const k=selected().length;$("#build").textContent=k?`Build ${k} deck${k>1?"s":""}`:"Build";$("#build").disabled=$("#check").disabled=!k||!!S.polling}
async function loadWeek(){S.loaded.nights=true;$("#range").textContent="Loading schedule…";$("#rows").innerHTML="";
  const r=await get("/api/week?week="+encodeURIComponent(S.week)).catch(e=>({error:String(e)}));
  if(r.error){$("#range").textContent="Couldn't load the schedule";$("#rows").innerHTML=`<tr><td colspan="6" class="empty">${esc(r.error)}</td></tr>`;return}
  // first load: if the chosen week has no nights, try the other one
  if(S.autoWeek&&!r.nights.length&&(S.week=="this"||S.week=="next")){S.autoWeek=false;S.week=S.week=="this"?"next":"this";return loadWeek()}
  S.autoWeek=false;$$("#weekSeg button").forEach(x=>x.classList.toggle("on",x.dataset.week===S.week));
  S.nights=r.nights;S.setIds=r.sets;S.rangeTxt=`${fmtDate(r.start)} – ${fmtDate(r.end)} · ${S.nights.length} night${S.nights.length==1?"":"s"}`;renderNights();refreshSource()}
$$("#weekSeg button").forEach(b=>b.onclick=()=>{$$("#weekSeg button").forEach(x=>x.classList.remove("on"));b.classList.add("on");$("#pick").value="";S.week=b.dataset.week;loadWeek()});
$("#pick").onchange=e=>{if(!e.target.value)return;$$("#weekSeg button").forEach(x=>x.classList.remove("on"));S.week=e.target.value;loadWeek()};
$("#all").onclick=()=>{S.nights.forEach(n=>n.sel=true);renderNights()};$("#none").onclick=()=>{S.nights.forEach(n=>n.sel=false);renderNights()};
$("#check").onclick=()=>run({mode:"check",nights:selected()});
$("#build").onclick=()=>run({mode:"build",nights:selected(),record:$("#record").checked,keynote:$("#keynoteCopies").checked,pregame:$("#pregameToo").checked});
$("#pregameToo").checked=store.get("pregame",false);$("#pregameToo").onchange=e=>store.set("pregame",e.target.checked);
$("#keynoteCopies").checked=store.get("keynote",false);$("#keynoteCopies").onchange=e=>store.set("keynote",e.target.checked);
$("#openout").onclick=()=>post("/api/open",{folder:true});

/* ---------- sets ---------- */
async function loadSets(){const r=await get("/api/sets").catch(e=>({error:String(e)}));
  if(r.error){$("#setsList").innerHTML=`<div class="card note bad">${esc(r.error)}</div>`;return}S.sets=r.sets;
  if(S.openSet){$("#sSearch").value=S.openSet;PAGE.sets=0;S.openSet=null}renderSets()}
RENDER.sets=()=>renderSets();
function renderSets(){const q=$("#sSearch").value.toLowerCase(),how=$("#sSort").value;store.set("sSort",how);
  const nextN=s=>(s.nights.find(n=>n.date>=new Date().toISOString().slice(0,10))||s.nights[s.nights.length-1]||{}).date||"";
  const hay=s=>[s.set_id,s.tiebreaker_id,...s.rounds.flat().map(c=>c.title+" "+c.category_id),...s.nights.map(n=>n.date+" "+n.venue)].join(" ").toLowerCase();
  const [key,dir]=how==="status"?["status",1]:how.split("-");
  const list=sortRows("sets",S.sets.filter(s=>hay(s).includes(q)),{id:s=>s.set_id,night:s=>nextN(s),status:s=>s.errors.length?0:s.warnings.length?1:2},{key,dir:dir==="desc"?-1:1});
  $("#sCount").textContent=`${list.length} set${list.length==1?"":"s"}`;const r={sets:pageRows("sets",list,10)};
  $("#setsList").innerHTML=r.sets.length?r.sets.map(s=>{
    const probs=[...s.errors.map(e=>`<div class="small" style="color:var(--bad)">✗ ${esc(e)}</div>`),...s.warnings.map(w=>`<div class="small" style="color:var(--warn)">! ${esc(w)}</div>`)].join("");
    const rounds=s.rounds.map((cats,i)=>`<div class="rnd"><h4>Round ${i+1}</h4>${cats.map(c=>`<div class="cat"><strong>${md(c.title)}</strong>
      ${c.bonus?'<span class="tag gold">bonus ×2</span>':""} ${c.type!=="standard"?`<span class="tag">${esc(c.type)}</span>`:""}
      ${c.questions!==5?`<span class="tag bad">${c.questions} questions</span>`:""}
      <div class="muted small">${esc(c.category_id)} · ${c.last_played?`last played ${fmtDate(c.last_played)} at ${esc(c.played_at.join(", "))}`:"never played"}</div></div>`).join("")||'<div class="muted small">empty</div>'}</div>`).join("");
    const nights=s.nights.length?s.nights.map(n=>`${fmtDate(n.date)} ${md(n.venue)}`).join(" · "):"not assigned to any night";
    const tbInfo=s.tiebreaker_id?`Tiebreakers: <span class="mono">${esc(s.tiebreaker_id)}</span> ${s.tiebreakers.map(t=>esc(plainTxt(t.question)).slice(0,40)).join(" · ")}`:'<span style="color:var(--warn)">No tiebreaker group</span>';
    return `<div class="card"><div class="row" style="margin-bottom:10px"><h2 style="margin:0">${esc(s.set_id)}</h2>${setWeek(s.set_id)?`<span class="muted small">${esc(setWeek(s.set_id))}</span>`:""}
      ${s.errors.length?'<span class="tag bad">problems</span>':s.warnings.length?'<span class="tag warn">warnings</span>':'<span class="tag ok">ready</span>'}
      ${s.video?`<span class="tag">video ${fmtLen(s.video.length_seconds)}</span>`:""}<span class="spacer"></span>
      <button class="sm primary" data-preview="${esc(s.set_id)}" title="A deck of this set with the Trivia By Troy logo and no host, not tied to a night">Preview deck</button>
      <button class="sm" data-editset="${esc(s.set_id)}">Edit set</button>
      <button class="sm" data-video="${esc(s.set_id)}">${s.video?"Watch / remake video":"Make video"}</button>
      <details class="more"><summary class="sm">More ▾</summary><div class="menu">
        <button class="sm" data-aiset="${esc(s.set_id)}">Check with AI</button><button class="sm" data-tagset="${esc(s.set_id)}">Tag with AI</button>
        <button class="sm" data-delset="${esc(s.set_id)}" style="color:var(--bad)">Delete set…</button></div></details></div>
      <div class="grid3">${rounds}</div><div class="small muted" style="margin-top:10px">Nights: ${nights}</div><div class="small muted" style="margin-top:4px">${tbInfo}</div>
      <details style="margin-top:8px"><summary class="small">Age &amp; difficulty mix</summary><div style="margin-top:6px">${mixHtml(s.mix)}</div></details>
      ${probs?`<div style="margin-top:8px">${probs}</div>`:""}</div>`}).join(""):`<div class="card empty">${S.sets.length?"No sets match.":"No sets on the Sets tab yet."}</div>`;
  $$("[data-video]").forEach(b=>b.onclick=()=>{store.set("vSet",b.dataset.video);showTab("video")});
  $$("[data-preview]").forEach(b=>b.onclick=()=>run({mode:"preview",set_id:b.dataset.preview,keynote:store.get("keynote",false)}));
  $$("[data-delset]").forEach(b=>b.onclick=async()=>{const id=b.dataset.delset;
    if(!confirm(`Delete set ${id}? Its rows on the Sets tab are cleared. Categories and questions stay.`))return;
    const r=await post("/api/set/delete",{set_id:id});if(r.error){alert(r.error);return}loadSets()});
  $$("[data-editset]").forEach(b=>b.onclick=()=>editSet(S.sets.find(x=>x.set_id===b.dataset.editset)));
  $$("[data-aiset]").forEach(b=>b.onclick=()=>aiCheckSet(S.sets.find(x=>x.set_id===b.dataset.aiset)));
  $$("[data-tagset]").forEach(b=>b.onclick=()=>aiTag({set_id:b.dataset.tagset},`Tag: set ${b.dataset.tagset}`,1,()=>loadSets()))}

/* ---------- questions ---------- */
async function loadQuestions(){S.loaded.q=true;const q=$("#qSearch").value,cat=$("#qCat").value,gen=$("#qGen").value,diff=$("#qDiff").value;
  const r=await get(`/api/questions?limit=0&q=${encodeURIComponent(q)}&cat=${encodeURIComponent(cat)}&gen=${encodeURIComponent(gen)}&diff=${encodeURIComponent(diff)}`).catch(e=>({error:String(e)}));
  if(r.error){$("#qRows").innerHTML=`<tr><td colspan="6" class="empty">${esc(r.error)}</td></tr>`;return}
  S.qR=r;renderQuestions()}
RENDER.q=()=>renderQuestions();
function renderQuestions(){const r0=S.qR;if(!r0)return;
  const all=sortRows("q",r0.results,{id:x=>x.id,question:x=>plainTxt(x.question),answer:x=>plainTxt(x.answer),cats:x=>(x.categories[0]||{}).title||"",
    asked:x=>x.last||"",media:x=>x.question_image||x.answer_image?0:x.media?1:2});markSort("q");
  const r={...r0,results:pageRows("q",all,50)};
  if($("#qCat").options.length<=1)$("#qCat").innerHTML='<option value="">All categories</option>'+r.categories.map(c=>`<option value="${esc(c.id)}">${esc(plainTxt(c.title))}${c.retired?" (retired)":""}</option>`).join("");
  $("#qCount").textContent=r.matches===r.total?`${r.total} questions`:`${r.matches} of ${r.total}`;
  $("#qRows").innerHTML=r.results.length?r.results.map((x,i)=>{const img=x.question_image||x.answer_image;
    return `<tr class="click${x.retired?" dim":""}" data-i="${i}"><td class="hide-sm">${img?`<img class="thumb" loading="lazy" src="${assetUrl(img)}" alt="">`:x.media?'<span class="tag">'+(/\.(mp3|m4a|wav|aac)$/i.test(x.media)?"♪ audio":"▶ video")+'</span>':""}</td>
      <td class="mono">${esc(x.id)}</td><td>${md(x.question)}${x.retired?' <span class="tag">retired</span>':""}<div class="row" style="gap:4px">${dtag(x.difficulty)}${gchips(x.generations)}</div></td><td><strong>${md(x.answer)}</strong></td>
      <td class="hide-sm small">${x.categories.map(c=>md(c.title)).join("<br>")||'<span class="muted">none</span>'}</td>
      <td class="hide-sm small" style="white-space:nowrap">${x.times?`${x.times}× · ${fmtDate(x.last)}`:'<span class="muted">never</span>'}</td></tr>`}).join("")
    :`<tr><td colspan="6" class="empty">No questions match.</td></tr>`;
  $$("#qRows tr.click").forEach(tr=>tr.onclick=()=>{const nx=tr.nextElementSibling;if(nx&&nx.classList.contains("detail")){nx.remove();return}
    const x=r.results[+tr.dataset.i];const d=document.createElement("tr");d.className="detail";
    d.innerHTML=`<td colspan="6"><div class="row" style="align-items:flex-start">
      ${x.question_image?`<div><div class="small muted">Question picture</div><img src="${assetUrl(x.question_image)}" alt=""></div>`:""}
      ${x.answer_image?`<div><div class="small muted">Answer picture</div><img src="${assetUrl(x.answer_image)}" alt=""></div>`:""}
      ${x.media?`<div><div class="small muted">Clip: ${esc(x.media)}</div>${/\.(mp3|m4a|wav|aac)$/i.test(x.media)?`<audio controls preload="none" src="${assetUrl(x.media)}"></audio>`:`<video controls preload="none" style="max-width:320px" src="${assetUrl(x.media)}"></video>`}</div>`:""}
      <div style="flex:1;min-width:220px"><div style="white-space:pre-wrap">${md(x.question)}</div>${x.question_note?`<div class="small"><i>${md(x.question_note)}</i></div>`:""}
      <div style="margin-top:6px">Answer: <strong>${md(x.answer)}</strong>${x.answer_note?` <span class="small"><i>${md(x.answer_note)}</i></span>`:""}</div>
      ${x.notes?`<div class="small muted">Notes: ${esc(x.notes)}</div>`:""}
      <div class="small" style="margin-top:6px">In: ${x.categories.map(c=>`${md(c.title)} <span class="muted mono">${esc(c.id)}</span>`).join(", ")||"no category"}</div>
      <div class="small muted" style="margin-top:4px">${x.history.length?"Asked: "+x.history.map(h=>`${fmtDate(h.date)} ${esc(h.venue)}`).join(" · "):"Never asked yet"}</div>
      <div style="margin-top:10px" class="row"><button class="sm primary" data-editq>Edit question</button><button class="sm" data-aiq>Check with AI</button></div></div></div></td>`;
    d.querySelector("[data-editq]").onclick=()=>editQuestion(x,()=>loadQuestions());
    d.querySelector("[data-aiq]").onclick=()=>aiCheck({question_ids:[x.id]},`Check: ${x.id}`,1,()=>loadQuestions());
    tr.after(d)})}
const qFilter=()=>{PAGE.q=0;loadQuestions()};
$("#qSearch").oninput=()=>{clearTimeout(S.qTimer);S.qTimer=setTimeout(qFilter,250)};$("#qCat").onchange=qFilter;$("#qGen").onchange=qFilter;$("#qDiff").onchange=qFilter;

/* ---------- video ---------- */
async function loadVideoTab(){const r=await get("/api/sets").catch(e=>({error:String(e)}));if(r.error){$("#vList").textContent=r.error;return}
  S.sets=r.sets;const want=store.get("vSet",""),cur=$("#vSet").value||want;
  $("#vSet").innerHTML=r.sets.map(s=>`<option value="${esc(s.set_id)}">${esc(s.set_id)}${s.errors.length?" (has problems)":""}</option>`).join("");
  if(cur&&r.sets.some(s=>s.set_id===cur))$("#vSet").value=cur;
  const made=r.sets.filter(s=>s.video);
  $("#vList").innerHTML=made.length?`<table><tbody>${made.map(s=>`<tr class="click" data-play="${esc(s.set_id)}"><td style="width:96px"><img class="thumb" src="${fileUrl(s.video.poster)}" alt=""></td>
    <td><strong>${esc(s.set_id)}</strong><div class="small muted">${fmtLen(s.video.length_seconds)} · ${s.video.height}p · ${s.video.seconds}s per question${s.video.media?"":" · no music/movies"}</div></td>
    <td style="text-align:right"><button class="sm">Play</button></td></tr>`).join("")}</tbody></table>`:"None yet.";
  $$("[data-play]").forEach(tr=>tr.onclick=()=>playVideo(S.sets.find(s=>s.set_id===tr.dataset.play)));vEta()}
function playVideo(s){if(!s||!s.video)return;const v=s.video;$("#vPlayerCard").classList.remove("hidden");
  $("#vPlayerTitle").textContent=`${s.set_id} · at-home video`;$("#vPlayer").poster=fileUrl(v.poster);$("#vPlayer").src=fileUrl(v.file);
  $("#vMeta").textContent=`${fmtLen(v.length_seconds)} long · ${v.height}p · ${v.seconds}s per question · ${v.answer_seconds}s per answer`+(v.skipped&&v.skipped.length?` · left out: ${v.skipped.join(", ")}`:"");
  $("#vDownload").onclick=()=>{location.href=fileUrl(v.file,true)};$("#vOpen").onclick=()=>post("/api/open",{file:v.file});
  $("#vReveal").onclick=()=>post("/api/open",{file:v.file,reveal:true});$("#vPlayerCard").scrollIntoView({behavior:"smooth",block:"nearest"})}
function vEta(){const sec=+$("#vSec").value||30,ans=+$("#vAns").value||6;const est=45*(sec+2.5+ans)+60+60;
  $("#vEta").textContent=`About ${Math.round(est/60)} minutes long (plus clip time). Making it takes a few minutes.`}
["#vSec","#vAns"].forEach(id=>$(id).oninput=()=>{store.set(id,$(id).value);vEta()});$("#vMedia").onchange=()=>store.set("vMedia",$("#vMedia").checked);
$("#vSet").onchange=()=>store.set("vSet",$("#vSet").value);
$$("#vSize button").forEach(b=>b.onclick=()=>{$$("#vSize button").forEach(x=>x.classList.remove("on"));b.classList.add("on");S.vHeight=b.dataset.h;store.set("vHeight",S.vHeight)});
$("#vBuild").onclick=()=>run({mode:"video",set_id:$("#vSet").value,seconds:+$("#vSec").value||30,answer_seconds:+$("#vAns").value||6,height:S.vHeight,media:$("#vMedia").checked});

/* ---------- files ---------- */
async function loadFiles(){const r=await get("/api/files");S.files=r.files||[];renderFiles()}
RENDER.files=()=>renderFiles();
function renderFiles(){const q=$("#fSearch").value.toLowerCase(),dflt={key:"made",dir:-1};
  const fall=sortRows("files",S.files.filter(f=>(!S.fKind||f.kind===S.fKind)&&f.name.toLowerCase().includes(q)),{name:f=>f.name,kind:f=>f.kind,size:f=>f.size,made:f=>f.modified},dflt);
  markSort("files",dflt);const fs=pageRows("files",fall,50);
  $("#fRows").innerHTML=fs.length?fs.map(f=>`<tr><td>${esc(f.name)}${f.rel.includes("/")?` <span class="muted small">${esc(f.rel.split("/")[0])}/</span>`:""}</td>
    <td class="hide-sm"><span class="tag">${f.kind}</span></td><td class="hide-sm small">${fmtSize(f.size)}</td><td class="hide-sm small">${esc(f.modified)}</td>
    <td style="text-align:right;white-space:nowrap">${f.kind!=="deck"?`<button class="sm" data-view="${esc(f.rel)}" data-kind="${f.kind}">View</button> `:""}<button class="sm" data-open="${esc(f.rel)}">Open</button>
    ${f.package?"":`<button class="sm" data-dl="${esc(f.rel)}">Download</button>`} <button class="sm" data-delf="${esc(f.rel)}" style="color:var(--bad)">Delete</button></td></tr>`).join(""):`<tr><td colspan="5" class="empty">No files yet. Build some decks or a video.</td></tr>`;
  $$("[data-open]").forEach(b=>b.onclick=()=>post("/api/open",{file:b.dataset.open}));
  $$("[data-delf]").forEach(b=>b.onclick=async()=>{const rel=b.dataset.delf;
    if(!confirm(`Move ${rel} to the Trash?`))return;const r=await post("/api/file/delete",{file:rel});if(r.error){alert(r.error);return}loadFiles()});
  $$("[data-dl]").forEach(b=>b.onclick=()=>{location.href=fileUrl(b.dataset.dl,true)});
  $$("[data-view]").forEach(b=>b.onclick=async()=>{const rel=b.dataset.view;
    if(b.dataset.kind==="scorekeeper"||b.dataset.kind==="image"){window.open(fileUrl(rel),"_blank");return}
    if(b.dataset.kind==="video"){const s=S.sets.find(x=>x.video&&x.video.file===rel);if(s){showTab("video");setTimeout(()=>playVideo(s),300);return}
      $("#fView").classList.remove("hidden");$("#fViewTitle").textContent=rel;$("#fViewBody").outerHTML=`<video id="fViewBody" controls src="${fileUrl(rel)}"></video>`;return}
    const txt=await fetch(fileUrl(rel)).then(r=>r.text());$("#fView").classList.remove("hidden");$("#fViewTitle").textContent=rel;
    if($("#fViewBody").tagName!=="PRE")$("#fViewBody").outerHTML='<pre id="fViewBody" style="max-height:480px"></pre>';$("#fViewBody").textContent=txt;
    $("#fView").scrollIntoView({behavior:"smooth",block:"nearest"})})}
$$("#fKind button").forEach(b=>b.onclick=()=>{$$("#fKind button").forEach(x=>x.classList.remove("on"));b.classList.add("on");S.fKind=b.dataset.k;renderFiles()});
$("#fSearch").oninput=renderFiles;$("#fOpenFolder").onclick=()=>post("/api/open",{folder:true});$("#fViewClose").onclick=()=>$("#fView").classList.add("hidden");

/* ---------- status ---------- */
async function loadStatus(){const s=await get("/api/status");const ok=b=>b?'<span class="ok-i">✓</span>':'<span class="bad-i">✗</span>';
  const rows=[["Python",`${ok(true)} ${esc(s.python)}`],["Python packages",s.missing.length?`${ok(false)} missing: ${esc(s.missing.join(", "))}`:`${ok(true)} all installed`],
    ["ffmpeg",s.ffmpeg?`${ok(true)} installed`:`${ok(false)} not installed: needed for music/movie clips and videos`],
    ["Data source",`${esc(s.source||"?")}${s.loaded_at?` <span class="muted">(read at ${esc(s.loaded_at)})</span>`:""}`],
    ["Google Sheet link",s.config?`${ok(true)} tbtgen_config.json found`:`<span class="muted">not set up: using trivia_bank.xlsx (see README: “Connect the generator to the Google Sheet”)</span>`],
    ...(s.config&&s.script_version!==undefined&&s.source==="Google Sheet"?[["Sheet script",s.script_version>=s.script_expected?`${ok(true)} up to date (${esc(s.script_version)}) <button class="sm" onclick="copyScript()">Copy script</button>`:
      `${ok(false)} out of date (${esc(s.script_version||"older version")}; needs ${esc(s.script_expected)}): <button class="sm" onclick="copyScript()">Copy script</button>, paste it in Extensions → Apps Script and save, then Deploy → Manage deployments → pencil → Version: <b>New version</b> → Deploy`]]:[]),
    ["Remote access",s.remote?`${ok(true)} https://${esc(s.remote.hostname)}/ via Cloudflare Tunnel (port ${s.remote.port})${s.via_remote?" · you're using it now":""}`:s.remote_problem?`${ok(false)} ${esc(s.remote_problem)}`:`<span class="muted">off (see README: “Use TBTgen away from the Mac”)</span>`],
    ["Version",s.version&&s.version.commit?`${esc(s.version.date)} <span class="muted mono">(${esc(s.version.commit)})</span>${s.version.auto_start?' <span class="muted">· starts when the Mac logs in</span>':""} <button class="sm" id="updBtn">Update TBTgen</button> <span id="updRes" class="small"></span>`:`<span class="muted">not installed with Git: can't update itself</span>`],
    ["TBTgen folder",`<span class="mono">${esc(s.root)}</span>`],["Decks & videos",`<span class="mono">${esc(s.out)}</span>`]];
  let html=`<div class="card"><h2>Setup</h2><div class="kv">${rows.map(([k,v])=>`<div>${k}</div><div>${v}</div>`).join("")}</div>
    <div class="row" style="margin-top:12px"><button id="testConn">${s.config?"Test Google Sheet connection":"Reload data"}</button><span id="testRes" class="small"></span></div></div>`;
  if(s.error)html+=`<div class="card note bad">Last load failed: ${esc(s.error)}</div>`;
  const ai=await get("/api/ai/status").catch(()=>null);
  if(ai)html+=`<div class="card"><h2>AI assistant <button class="sm" onclick="showTab('settings')" style="margin-left:8px">Set up</button></h2><div class="kv">
    <div>Provider</div><div>${ai.provider==="anthropic"?"Claude (Anthropic)":"Gemini (Google)"} · ${esc(ai.model||"no model picked")}</div>
    <div>Python package</div><div>${ok(ai.sdk[ai.provider])} ${ai.sdk[ai.provider]?"installed":`missing: <span class="mono">python3 -m pip install --user --break-system-packages ${ai.provider==="anthropic"?"anthropic":"google-genai"}</span>`}</div>
    <div>API key</div><div>${ok(ai.keys[ai.provider])} ${ai.keys[ai.provider]?"saved":"not set"}</div>
    <div>This month</div><div>${ai.usage.calls} request${ai.usage.calls==1?"":"s"} · about $${ai.usage.cost_usd.toFixed(2)}${ai.usage.unpriced_calls?` (+${ai.usage.unpriced_calls} Gemini, not priced)`:""}${ai.usage.web_searches?` · ${ai.usage.web_searches} web searches`:""}</div></div></div>`;
  if(s.counts)html+=`<div class="card"><h2>In the spreadsheet</h2><div class="kv">${Object.entries(s.counts).map(([k,v])=>`<div>${esc(k)}</div><div>${v}</div>`).join("")}</div></div>`;
  if(s.assets_missing&&s.assets_missing.length)html+=`<div class="card note">Files referenced by questions but not in the assets folder:<br><span class="mono">${s.assets_missing.map(esc).join("<br>")}</span></div>`;
  if(s.fonts)html+=`<div class="card"><h2>Video fonts</h2><p class="muted small" style="margin-top:0">Decks use Trebuchet MS, Savoye LET and Brush Script MT by name. Videos draw text themselves with these font files:</p>
    <div class="kv">${Object.entries(s.fonts).map(([k,v])=>`<div>${esc(k)}</div><div class="mono">${esc(v)}</div>`).join("")}</div></div>`;
  $("#statusBody").innerHTML=html;
  if($("#updBtn"))$("#updBtn").onclick=async()=>{$("#updRes").textContent="Checking GitHub…";const r=await post("/api/update");
    $("#updRes").textContent=r.error||r.message;$("#updRes").style.color=r.error?"var(--bad)":"var(--ok)";if(r.restarts)setTimeout(()=>location.reload(),6000)};
  $("#testConn").onclick=async()=>{$("#testRes").textContent="Reading…";const r=await post("/api/reload");
    const msg=r.error?`<span class="bad-i">✗ ${esc(r.error)}</span>`:`<span class="ok-i">✓ read ${esc(r.source)} at ${esc(r.loaded_at)}</span>`;
    if(!r.error){refreshSource();await loadStatus()}$("#testRes").innerHTML=msg}}

/* ---------- generations ---------- */
const GENS=["Boomer","Gen X","Millennial","Gen Z","Gen Alpha"],GEN_YEARS={"Boomer":"1946–64","Gen X":"1965–80","Millennial":"1981–96","Gen Z":"1997–2012","Gen Alpha":"2013+"};
const gchips=gs=>gs&&gs.length?`<span class="gchips">${gs.map(g=>`<span class="gchip">${esc(g)}</span>`).join("")}</span>`:"";
const gpick=(name,sel)=>`<div class="gpick" data-gpick="${name}">${GENS.map(g=>`<label title="born ${GEN_YEARS[g]}"><input type="checkbox" value="${g}" ${(sel||[]).includes(g)?"checked":""}>${g}</label>`).join("")}</div>`;
const gread=(root,name)=>[...root.querySelectorAll(`[data-gpick="${name}"] input:checked`)].map(i=>i.value);
const DIFFS=["easy","medium","hard"];
const dtag=d=>d?`<span class="dtag ${esc(d)}">${esc(d)}</span>`:"";
function diffHtml(diff,total){if(!diff)return"";const rated=DIFFS.reduce((a,d)=>a+(diff[d]||0),0);if(!rated)return`<div class="small muted">No difficulty ratings yet</div>`;
  return `<div class="row small" style="gap:6px;margin-top:6px"><span class="muted">Difficulty:</span>${DIFFS.map(d=>`${dtag(d)} ${diff[d]||0}`).join(" ")}<span class="muted">· ${rated} of ${total} rated</span></div>`}
function mixHtml(mix,audience){if(!mix||!mix.total)return"";const t=Math.max(mix.tagged,1);
  return `<div class="mix">${GENS.map(g=>{const n=mix.counts[g],pct=Math.round(100*n/t),lo=(audience||[]).includes(g)&&n<0.25*mix.tagged;
    return `<span class="${lo?"lo":""}">${g}</span><span class="b"><i style="width:${pct}%"></i></span><span class="muted">${n}</span>`}).join("")}</div>
    <div class="small muted" style="margin-top:4px">Questions each generation is likely to know · ${mix.tagged} of ${mix.total} tagged${mix.tagged<mix.total?` (use Tag with AI, or tick ages in the question editor)`:""}</div>${diffHtml(mix.diff,mix.total)}`}

/* ---------- editing ---------- */
function toast(msg,err){const t=$("#toast");t.textContent=msg;t.className="show"+(err?" err":"");clearTimeout(S.toastT);S.toastT=setTimeout(()=>t.className="",err?6000:2600)}
async function edit(body){const r=await post("/api/edit",body).catch(e=>({error:String(e)}));if(r.error){toast("Couldn't save: "+r.error,true);return null}S.loaded={};return r}
function dialog(which,title,bodyHtml,buttons){const d=$(which==2?"#dlg2":"#dlg"),p=which==2?"#dlg2":"#dlg";
  $(p+"Title").textContent=title;$(p+"Body").innerHTML=bodyHtml;$(p+"Foot").innerHTML="";
  buttons.forEach(([label,cls,fn])=>{const b=document.createElement("button");b.textContent=label;if(cls)b.className=cls;
    if(label==="spacer"){const sp=document.createElement("span");sp.className="spacer";$(p+"Foot").appendChild(sp);return}
    b.onclick=async()=>{b.disabled=true;try{if(fn)await fn(d)}finally{b.disabled=false}};$(p+"Foot").appendChild(b)});
  d.querySelectorAll("[data-close]").forEach(x=>x.onclick=()=>d.close());if(!d.open)d.showModal();return d}
const val=(root,sel)=>root.querySelector(sel).value.trim();
// a "Delete…" footer button: marks the row deleted (deleted = Y on the sheet; clear that cell to bring it back)
function delBtn(tab,id,what){return ["Delete…","",async dd=>{
  if(!confirm(`Delete ${what||id}?\n\nIt disappears from TBTgen. It stays in the spreadsheet with deleted = Y, so you can bring it back by clearing that cell.`))return;
  const r=await post("/api/delete",{tab,id});if(r.error){toast(r.error,true);return}
  toast(`Deleted ${id}`);dd.close();S.loaded={};showTab(store.get("tab","nights"))}]}
async function assetPicker(root,name,kind,current){const box=root.querySelector(`[data-asset="${name}"]`);
  const list=(await get("/api/assets?kind="+kind)).files||[];const ph={media:"media/clip.mp3",venues:"venues/logo.png"}[kind]||"images/picture.jpg";const dl=`dl_${name}_${Math.random().toString(36).slice(2,7)}`;
  box.innerHTML=`<div class="pickrow"><input type="text" list="${dl}" value="${esc(current)}" placeholder="${ph}">
    <datalist id="${dl}">${list.map(f=>`<option value="${esc(f)}">`).join("")}</datalist>
    <label class="btn" style="border:1px solid var(--line);padding:6px 12px;border-radius:8px;cursor:pointer;font-size:14px">Upload…<input type="file" hidden accept="${kind==="media"?"audio/*,video/*":"image/*"}"></label>
    <button type="button" class="sm" data-clear>Clear</button><span class="pv"></span></div>`;
  const inp=box.querySelector("input[type=text]"),pv=box.querySelector(".pv");
  const show=()=>{const v=inp.value.trim();pv.innerHTML=!v?"":kind==="media"?`<span class="tag">${/\.(mp3|m4a|wav|aac)$/i.test(v)?"♪":"▶"} ${esc(v.split("/").pop())}</span>`:`<img src="${assetUrl(v)}" alt="" onerror="this.replaceWith(document.createTextNode('(not found)'))">`};
  inp.oninput=show;box.querySelector("[data-clear]").onclick=()=>{inp.value="";show()};show();
  box.querySelector("input[type=file]").onchange=async e=>{const f=e.target.files[0];if(!f)return;pv.textContent="Uploading…";
    const data=await new Promise(res=>{const r=new FileReader();r.onload=()=>res(r.result);r.readAsDataURL(f)});
    const r=await post("/api/upload",{kind,name:f.name,data});
    if(r.error){toast(r.error,true);show();return}inp.value=r.path;show();toast("Uploaded "+r.path)};
  return ()=>inp.value.trim()}
async function editQuestion(q,after,which){q=q||{};const isNew=!q.id;
  let getQ=()=>q.question_image||"",getA=()=>q.answer_image||"",getM=()=>q.media||"";  // until the pickers load
  const d=dialog(which||1,isNew?"New question":`Edit ${q.id}`,`<div class="f">
    <label>Question</label><div><textarea data-f="question">${esc(q.question)}</textarea>
      <div class="hint">Formatting for the question, answer and notes: <span class="mono">*italic*</span> · <span class="mono">**bold**</span> · <span class="mono">[red]red[/red]</span> · <span class="mono">[gold]gold[/gold]</span></div></div>
    <label>Answer</label><div><input type="text" data-f="answer" value="${esc(q.answer)}"></div>
    <label>Note under question</label><div><input type="text" data-f="question_note" value="${esc(q.question_note)}" placeholder="optional, e.g. One point each!">
      <div class="hint">Extra text on the question slide, shown smaller under the question</div></div>
    <label>Note with answer</label><div><input type="text" data-f="answer_note" value="${esc(q.answer_note)}" placeholder="optional, e.g. One point for title · one for artist">
      <div class="hint">Extra text revealed together with the answer (scoring note, fun fact…)</div></div>
    <label>Slide preview</label><div><div class="slideprev" id="qPrev"></div></div>
    <label>Question picture</label><div data-asset="qimg"></div>
    <label>Answer picture</label><div data-asset="aimg"><div class="hint">optional: shown when the answer is revealed</div></div>
    <label>Song / movie clip</label><div><div data-asset="media"></div><div class="hint">for Music and Movie categories</div></div>
    <label>Clip start / end</label><div class="pickrow"><input type="text" data-f="clip_start" value="${esc(q.clip_start)}" placeholder="start (s)" style="max-width:110px">
      <input type="text" data-f="clip_end" value="${esc(q.clip_end)}" placeholder="end (s)" style="max-width:110px"><span class="hint">seconds into the clip; blank = whole clip</span></div>
    <label>Seconds on screen</label><div><input type="text" data-f="seconds" value="${esc(q.seconds)}" placeholder="blank = default (60)" style="max-width:180px"></div>
    <label>Host notes</label><div><input type="text" data-f="notes" value="${esc(q.notes)}"><div class="hint">For you only: never shown on a slide</div></div>
    <label>Difficulty</label><div><select data-f="difficulty" style="max-width:200px"><option value="">not rated</option>${DIFFS.map(d=>`<option${d===q.difficulty?" selected":""}>${d}</option>`).join("")}</select>
      <div class="hint">For a typical bar team: easy = most teams get it, hard = few do</div></div>
    <label>Who'll know it</label><div>${gpick("qg",q.generations)}<div class="hint">Generations likely to know the answer: used to balance sets for each venue's crowd</div></div>
    <label>Retired</label><div><label class="row small" style="gap:6px"><input type="checkbox" data-f="retired" ${q.retired?"checked":""}> don't use this question any more</label></div>
    ${isNew?"":`<label>Used in</label><div class="small" style="padding-top:7px">${(q.categories||[]).map(c=>md(c.title)).join(", ")||"no category yet"}</div>`}</div>`,
    [...(isNew?[]:[delBtn("Questions",q.id,`question ${q.id}`)]),["spacer"],["Cancel","",dd=>dd.close()],[isNew?"Add question":"Save","primary",async dd=>{
      const v={question:val(dd,'[data-f=question]'),answer:val(dd,'[data-f=answer]'),question_note:val(dd,'[data-f=question_note]'),
        answer_note:val(dd,'[data-f=answer_note]'),question_image:getQ(),answer_image:getA(),media:getM(),
        clip_start:val(dd,'[data-f=clip_start]'),clip_end:val(dd,'[data-f=clip_end]'),seconds:val(dd,'[data-f=seconds]'),
        notes:val(dd,'[data-f=notes]'),retired:dd.querySelector('[data-f=retired]').checked?"Y":"",generations:gread(dd,"qg").join(", "),difficulty:dd.querySelector('[data-f=difficulty]').value};
      if(!v.question||!v.answer){toast("A question needs both the question and the answer",true);return}
      const r=await edit({op:"upsert",tab:"Questions",key:isNew?null:{question_id:q.id},values:v});if(!r)return;
      toast(isNew?`Added ${r.id}`:`Saved ${q.id}`);dd.close();if(after)after(r.id||q.id,v)}]]);
  const prev=()=>{const g=f=>val(d,`[data-f=${f}]`);d.querySelector("#qPrev").innerHTML=
    `<div class="pq">${md(g("question"))||'<span style="opacity:.5">Question text</span>'}</div>${g("question_note")?`<div class="pn">${md(g("question_note"))}</div>`:""}
    <div class="pa">${md(g("answer"))||'<span style="opacity:.5">Answer</span>'}</div>${g("answer_note")?`<div class="pn">${md(g("answer_note"))}</div>`:""}`};
  ["question","answer","question_note","answer_note"].forEach(f=>d.querySelector(`[data-f=${f}]`).addEventListener("input",prev));prev();
  [getQ,getA,getM]=await Promise.all([assetPicker(d,"qimg","images",q.question_image||""),assetPicker(d,"aimg","images",q.answer_image||""),assetPicker(d,"media","media",q.media||"")])}

/* categories */
async function loadCats(){const r=await get("/api/categories").catch(e=>({error:String(e)}));
  if(r.error){$("#cRows").innerHTML=`<tr><td colspan="5" class="empty">${esc(r.error)}</td></tr>`;return}S.cats=r;renderCats()}
function daysAgo(d){return d?Math.round((Date.parse(S.cats?.today||new Date().toISOString().slice(0,10))-Date.parse(d))/864e5):null}
function renderCats(){if(!S.cats)return;const q=$("#cSearch").value.toLowerCase(),showR=$("#cRetired").checked;
  const all=sortRows("cats",S.cats.categories.filter(c=>(showR||!c.retired)&&(`${c.id} ${c.label} ${c.blurb} ${c.season_tag}`.toLowerCase().includes(q))),
    {id:c=>c.id,label:c=>c.label,type:c=>c.type,n:c=>c.questions.length,last:c=>c.last_played,sets:c=>c.in_sets.length});markSort("cats");
  $("#cCount").textContent=`${all.length} categor${all.length==1?"y":"ies"}`;const cs=pageRows("cats",all,50);
  $("#cRows").innerHTML=cs.length?cs.map(c=>{const n=c.questions.length,ago=daysAgo(c.last_played);
    return `<tr class="click${c.retired?" dim":""}" data-cid="${esc(c.id)}"><td class="mono">${esc(c.id)}</td><td><strong>${md(c.label)}</strong>${c.retired?' <span class="tag">retired</span>':""}
      <div class="small muted">${esc(plainTxt(c.blurb)).slice(0,110)}${plainTxt(c.blurb).length>110?"…":""}</div><div class="row" style="gap:4px">${(()=>{const n=Object.fromEntries(DIFFS.map(x=>[x,c.questions.filter(q=>q.difficulty===x).length]));
        return DIFFS.filter(x=>n[x]).map(x=>`${dtag(x)}<span class="small muted">${n[x]}</span>`).join(" ")})()}${gchips(GENS.filter(g=>c.gens[g]>=3))}</div></td><td class="hide-sm">${c.type!=="standard"?`<span class="tag">${esc(c.type)}</span>`:'<span class="muted small">standard</span>'}${c.season_tag?`<div class="small muted">${esc(c.season_tag)}</div>`:""}</td>
      <td>${n===5?`<span class="tag ok">5</span>`:`<span class="tag ${n?"warn":"bad"}">${n}</span>`}</td>
      <td class="hide-sm small">${c.last_played?`${fmtDate(c.last_played)} <span class="muted">(${ago} days ago)</span><div class="muted">${esc(c.played_at.join(", "))}</div>`:'<span class="muted">never</span>'}</td>
      <td class="hide-sm small" style="white-space:nowrap">${c.in_sets.map(esc).join("<br>")||'<span class="muted">—</span>'}</td></tr>`}).join("")
    :`<tr><td colspan="6" class="empty">No categories match.</td></tr>`;
  $$("#cRows tr.click").forEach(tr=>tr.onclick=()=>editCategory(S.cats.categories.find(c=>c.id===tr.dataset.cid)))}
RENDER.cats=renderCats;$("#cSearch").oninput=()=>{PAGE.cats=0;renderCats()};$("#cRetired").onchange=renderCats;$("#newCat").onclick=()=>editCategory(null);$("#ideasBtn").onclick=aiIdeas;
async function editCategory(c){c=c||{questions:[],type:"standard"};const isNew=!c.id;let slots=c.questions.map(q=>({id:q.id,question:q.question,answer:q.answer,generations:q.generations||[],difficulty:q.difficulty||""}));
  const d=dialog(1,isNew?"New category":`Edit ${plainTxt(c.title)} (${c.id})`,`<div class="f">
    <label>Title</label><div><input type="text" data-f="title" value="${esc(c.title)}" placeholder="e.g. Turkey"></div>
    <label>Intro blurb</label><div><textarea data-f="blurb" placeholder="Shown on the category intro slide">${esc(c.blurb)}</textarea><div class="hint">Formatting: <span class="mono">*italic*</span> · <span class="mono">**bold**</span> · <span class="mono">[red]…[/red]</span> · <span class="mono">[gold]…[/gold]</span></div></div>
    <label>Type</label><div><select data-f="type">${["standard","music","movie"].map(t=>`<option${t===c.type?" selected":""}>${t}</option>`).join("")}</select></div>
    <label>Season</label><div><input type="text" data-f="season_tag" value="${esc(c.season_tag)}" placeholder="e.g. November (optional)"></div>
    <label>Notes</label><div><input type="text" data-f="notes" value="${esc(c.notes)}"></div>
    <label>Retired</label><div><label class="row small" style="gap:6px"><input type="checkbox" data-f="retired" ${c.retired?"checked":""}> don't use this category any more</label></div>
    <label>Questions</label><div><div id="slots"></div>
      <div class="pickrow" style="margin-top:8px"><input type="text" id="qFind" placeholder="Find a question to add (text, answer or ID)…"><button class="sm" id="qNewHere">New question…</button></div>
      <div class="res hidden" id="qFound"></div><div class="hint">A category needs exactly 5 questions. A question can be in more than one category.</div>
      <div class="row" style="margin-top:10px"><button class="sm" id="aiGenHere">Generate with AI…</button><button class="sm" id="aiCheckHere">Check these with AI</button>
        <button class="sm" id="aiTagHere">Tag with AI</button></div></div></div>`,
    [...(isNew?[]:[delBtn("Categories",c.id,`category ${c.id}`)]),["spacer"],["Cancel","",dd=>dd.close()],[isNew?"Create category":"Save","primary",async dd=>{
      const v={title:val(dd,'[data-f=title]'),blurb:val(dd,'[data-f=blurb]'),type:val(dd,'[data-f=type]'),season_tag:val(dd,'[data-f=season_tag]'),
        notes:val(dd,'[data-f=notes]'),retired:dd.querySelector('[data-f=retired]').checked?"Y":""};
      if(!v.title){toast("Give the category a title",true);return}
      if(slots.length!==5&&!confirm(`This category has ${slots.length} question(s); a game needs 5. Save anyway?`))return;
      const r=await edit({op:"upsert",tab:"Categories",key:isNew?null:{category_id:c.id},values:v});if(!r)return;
      const cid=isNew?r.id:c.id;
      const r2=await edit({op:"replace",tab:"CategoryQuestions",match:{category_id:cid},rows:slots.map((q,i)=>({position:i+1,question_id:q.id}))});if(!r2)return;
      toast(isNew?`Created ${cid}`:`Saved ${v.title}`);dd.close();loadCats()}]]);
  const draw=()=>{d.querySelector("#slots").innerHTML=slots.length?slots.map((q,i)=>`<div class="slot"><span class="n">${i+1}</span><div class="t">${md(q.question)}<div class="small"><strong>${md(q.answer)}</strong> <span class="mono muted">${esc(q.id)}</span> ${dtag(q.difficulty)} ${gchips(q.generations)}</div></div>
      <button data-up="${i}" ${i?"":"disabled"}>↑</button><button data-dn="${i}" ${i<slots.length-1?"":"disabled"}>↓</button><button data-rm="${i}">✕</button></div>`).join("")
      :'<div class="muted small" style="padding:6px 0">No questions yet.</div>';
    d.querySelectorAll("[data-up]").forEach(b=>b.onclick=()=>{const i=+b.dataset.up;[slots[i-1],slots[i]]=[slots[i],slots[i-1]];draw()});
    d.querySelectorAll("[data-dn]").forEach(b=>b.onclick=()=>{const i=+b.dataset.dn;[slots[i+1],slots[i]]=[slots[i],slots[i+1]];draw()});
    d.querySelectorAll("[data-rm]").forEach(b=>b.onclick=()=>{slots.splice(+b.dataset.rm,1);draw();find()})};
  let ft=null;const find=async()=>{const q=d.querySelector("#qFind").value.trim(),box=d.querySelector("#qFound");if(!q){box.classList.add("hidden");return}
    const r=await get("/api/questions?q="+encodeURIComponent(q));const rs=(r.results||[]).filter(x=>!x.retired).slice(0,12);box.classList.remove("hidden");
    box.innerHTML=rs.length?rs.map(x=>`<div><span class="t">${md(x.question)}<br><span class="small"><strong>${md(x.answer)}</strong> <span class="mono muted">${esc(x.id)}</span>
      ${x.categories.length?`<span class="muted"> · in ${esc(x.categories.map(c=>c.title).join(", "))}</span>`:""}</span></span>
      <button class="sm" data-add="${esc(x.id)}" ${slots.length>=5||slots.some(s=>s.id===x.id)?"disabled":""}>${slots.some(s=>s.id===x.id)?"Added":"Add"}</button></div>`).join(""):'<div class="muted small">No matches</div>';
    box.querySelectorAll("[data-add]").forEach(b=>b.onclick=()=>{const x=rs.find(y=>y.id===b.dataset.add);slots.push({id:x.id,question:x.question,answer:x.answer});draw();find()})};
  d.querySelector("#qFind").oninput=()=>{clearTimeout(ft);ft=setTimeout(find,250)};
  d.querySelector("#qNewHere").onclick=()=>editQuestion(null,(id,v)=>{if(slots.length<5){slots.push({id,question:v.question,answer:v.answer});draw()}},2);
  d.querySelector("#aiTagHere").onclick=()=>{if(!slots.length){toast("Add some questions first",true);return}
    aiTag({question_ids:slots.map(q=>q.id)},`Tag: ${val(d,'[data-f=title]')||"category"}`,2,tags=>{slots.forEach(q=>{if(tags[q.id]){q.generations=tags[q.id].generations;q.difficulty=tags[q.id].difficulty}});draw()})};
  d.querySelector("#aiCheckHere").onclick=()=>{if(!slots.length){toast("Add some questions first",true);return}
    aiCheck({question_ids:slots.map(q=>q.id),context:val(d,'[data-f=title]')},`Check: ${val(d,'[data-f=title]')||"category"}`,2,()=>{})};
  d.querySelector("#aiGenHere").onclick=()=>aiGenerate({title:val(d,'[data-f=title]'),type:val(d,'[data-f=type]'),room:5-slots.length,gens:c.generations||[],
    blurbEmpty:!val(d,'[data-f=blurb]'),onAdd:(added,blurb)=>{added.forEach(q=>{if(slots.length<5)slots.push(q)});draw();
      if(blurb)d.querySelector('[data-f=blurb]').value=blurb;if(!val(d,'[data-f=title]')&&added.topic)d.querySelector('[data-f=title]').value=added.topic}});draw()}

/* sets */
// set IDs are the Monday of the week the set is for (next week by default); a second set that week gets -B, -C…
function mondayOf(d){const m=new Date(d.getFullYear(),d.getMonth(),d.getDate());m.setDate(m.getDate()-((m.getDay()+6)%7));
  return `${m.getFullYear()}-${String(m.getMonth()+1).padStart(2,"0")}-${String(m.getDate()).padStart(2,"0")}`}
function nextSetId(){const ids=(S.sets||[]).map(s=>s.set_id);const base=mondayOf(new Date(Date.now()+7*864e5));
  for(const L of ["","-B","-C","-D","-E","-F","-G","-H"]){if(!ids.includes(base+L))return base+L}return ""}
// "Week of Mon Dec 7" for a date-style set ID (blank for anything else)
function setWeek(id){const m=/^(\d{4})-(\d{2})-(\d{2})(-[A-Z])?$/.exec(String(id||""));if(!m)return "";
  const d=new Date(+m[1],+m[2]-1,+m[3]);return "week of "+d.toLocaleDateString([], {weekday:"short",month:"short",day:"numeric"})+(m[4]?` (set ${m[4].slice(1)})`:"")}
$("#newSet").onclick=()=>editSet(null);
// jump to one set on the Sets tab (fresh data, search filled in)
function openSet(id){S.openSet=id;showTab("sets")}
$("#sSort").value=store.get("sSort","id-desc");$("#sSearch").oninput=()=>{PAGE.sets=0;renderSets()};$("#sSort").onchange=()=>{PAGE.sets=0;renderSets()};
async function editSet(set){const isNew=!set;const cr=await get("/api/categories");const cats=cr.categories,look=cr.lookback_days;S.cats=cr;
  const cur=Array.from({length:9},(_,i)=>{const c=set&&set.rounds[Math.floor(i/3)][i%3];return c?{id:c.category_id,bonus:c.bonus}:{id:"",bonus:false}});
  const tr=await get("/api/tiebreakers").catch(()=>({groups:[]}));let groups=tr.groups||[],tbSel=set?set.tiebreaker_id||"":"";
  // a category already used in another slot isn't offered again
  const opts=(sel,taken)=>`<option value="">— pick a category —</option>`+cats.filter(c=>(!c.retired||c.id===sel)&&(c.id===sel||!taken.has(c.id))).map(c=>{const ago=daysAgo(c.last_played);
    return `<option value="${esc(c.id)}"${c.id===sel?" selected":""}>${esc(plainTxt(c.label))}${c.questions.length!==5?` (${c.questions.length}q)`:""}${c.type!=="standard"?` · ${c.type}`:""}${ago!==null?` · played ${ago} days ago`:""}</option>`}).join("");
  const tbLabel=g=>`${g.id}: ${g.items.map(t=>plainTxt(t.question).replace(/^what year (did|was|were)\s*/i,"")).join(" · ").slice(0,90)}${g.sets.length?` (used in ${g.sets.length} set${g.sets.length>1?"s":""})`:""}`;
  const d=dialog(1,isNew?"New set":`Edit set ${set.set_id}`,`<div class="f" style="margin-bottom:12px"><label>Set ID</label><div>
      <input type="text" id="setId" value="${esc(isNew?nextSetId():set.set_id)}" ${isNew?"":"readonly"}><div class="hint">${isNew?"The Monday of the week it's for, e.g. 2026-12-07; add -B for a second set that week":"Set IDs can't be changed here (nights and history refer to them)"}</div></div></div>
    <div class="sgrid">${[0,1,2].map(r=>`<div class="rnd"><h4>Round ${r+1}</h4>${[0,1,2].map(sl=>{const i=r*3+sl;return `<div class="small muted">Questions ${sl*5+1}–${sl*5+5}</div>
      <select data-slot="${i}">${opts(cur[i].id,new Set(cur.filter((x,j)=>j!==i).map(x=>x.id)))}</select><label class="b"><input type="radio" name="bonus" value="${i}" ${cur[i].bonus?"checked":""}> bonus ×2</label>`}).join("")}</div>`).join("")}</div>
    <div class="warnlist" id="setWarn" style="margin-top:10px"></div><div id="setMix" style="margin-top:10px"></div>
    <h4 style="margin:14px 0 6px">Tiebreakers <span class="muted small" style="font-weight:400">(a group of year questions: closest total wins)</span></h4>
    <div class="pickrow"><select id="tbPick" style="flex:1;min-width:0;width:100%;text-overflow:ellipsis"></select><button class="sm" id="tbEdit">Edit group</button><button class="sm" id="tbNew">New group</button></div>
    <div id="tbShow" class="small" style="margin-top:6px"></div>`,
    [["spacer"],["Cancel","",dd=>dd.close()],[isNew?"Create set":"Save set","primary",async dd=>{
      const id=dd.querySelector("#setId").value.trim();if(!id){toast("Give the set an ID",true);return}
      if(isNew&&(S.sets||[]).some(s=>s.set_id===id)){toast(`There's already a set called ${id}`,true);return}
      const picks=[...dd.querySelectorAll("[data-slot]")].map(s=>s.value),b=dd.querySelector("input[name=bonus]:checked");
      if(picks.some(p=>!p)&&!confirm("Some slots are empty. Save anyway?"))return;
      const rows=picks.map((cid,i)=>({round:Math.floor(i/3)+1,slot:i%3+1,category_id:cid,bonus:b&&+b.value===i?"Y":"",tiebreaker_id:tbSel})).filter(r=>r.category_id);
      if(!await edit({op:"replace",tab:"Sets",match:{set_id:id},rows}))return;
      toast(isNew?`Created set ${id}`:`Saved set ${id}`);dd.close();loadSets()}]]);
  const warn=()=>{const picks=[...d.querySelectorAll("[data-slot]")].map(s=>s.value),w=[];const seen={};
    picks.forEach((cid,i)=>{if(!cid)return;const c=cats.find(x=>x.id===cid);const where=`Round ${Math.floor(i/3)+1}`;
      if(seen[cid])w.push(["bad",`${c.label} is picked twice`]);seen[cid]=1;
      if(c.questions.length!==5)w.push(["bad",`${c.label} has ${c.questions.length} questions (needs 5)`]);
      const ago=daysAgo(c.last_played);if(ago!==null&&ago<=look)w.push(["warn",`${c.label} (${where}) was played ${ago} days ago at ${c.played_at.join(", ")}`]);
      if(c.questions.some(q=>q.retired))w.push(["bad",`${c.label} contains a retired question`])});
    const qs={};picks.forEach(cid=>{const c=cats.find(x=>x.id===cid);if(c)c.questions.forEach(q=>{if(qs[q.id]&&qs[q.id]!==c.label)w.push(["bad",`Question ${q.id} is in both ${qs[q.id]} and ${c.label}`]);qs[q.id]=c.label})});
    if(!tbSel)w.push(["warn","No tiebreaker group picked"]);
    if(!d.querySelector("input[name=bonus]:checked"))w.push(["warn","No bonus category picked"]);
    const mix={counts:Object.fromEntries(GENS.map(g=>[g,0])),tagged:0,total:0,diff:Object.fromEntries(DIFFS.map(x=>[x,0]))};
    picks.forEach(cid=>{const c=cats.find(x=>x.id===cid);if(c)c.questions.forEach(q=>{mix.total++;if(q.generations&&q.generations.length){mix.tagged++;q.generations.forEach(g=>mix.counts[g]++)}
      if(mix.diff[q.difficulty]!==undefined)mix.diff[q.difficulty]++})});
    d.querySelector("#setMix").innerHTML=mix.total?`<h4 style="margin:0 0 6px">Age &amp; difficulty mix</h4>${mixHtml(mix)}`:"";
    d.querySelector("#setWarn").innerHTML=w.length?w.map(([k,t])=>`<div style="color:var(--${k})">${k==="bad"?"✗":"!"} ${esc(t)}</div>`).join(""):'<div style="color:var(--ok)">✓ Looks good</div>'};
  // re-offer categories whenever a slot changes, so each category can only be picked once
  const refreshSlots=()=>{const sels=[...d.querySelectorAll("[data-slot]")];
    sels.forEach(sl=>{const v=sl.value,taken=new Set(sels.filter(o=>o!==sl).map(o=>o.value).filter(Boolean));sl.innerHTML=opts(v,taken);sl.value=v})};
  const drawTb=()=>{d.querySelector("#tbPick").innerHTML=`<option value="">— pick a tiebreaker group —</option>`+groups.map(g=>`<option value="${esc(g.id)}"${g.id===tbSel?" selected":""}>${esc(tbLabel(g))}</option>`).join("");
    const g=groups.find(x=>x.id===tbSel);d.querySelector("#tbEdit").disabled=!g;
    d.querySelector("#tbShow").innerHTML=g?g.items.map((t,i)=>`<div>${i+1}. ${md(t.question)} <strong>${md(t.answer)}</strong></div>`).join(""):'<span class="muted">No group picked.</span>';warn()};
  d.querySelector("#tbPick").onchange=e=>{tbSel=e.target.value;drawTb()};
  const afterTb=async id=>{const r2=await get("/api/tiebreakers");groups=r2.groups||[];tbSel=id;drawTb()};
  d.querySelector("#tbEdit").onclick=()=>editTiebreakers(groups.find(x=>x.id===tbSel),groups,afterTb);
  d.querySelector("#tbNew").onclick=()=>editTiebreakers(null,groups,afterTb);
  d.querySelectorAll("[data-slot]").forEach(x=>x.onchange=()=>{refreshSlots();warn()});d.querySelectorAll("input[name=bonus]").forEach(x=>x.onchange=warn);drawTb()}

/* tiebreaker groups: like a category's questions, a set picks one group */
function editTiebreakers(g,groups,after){const isNew=!g;
  const nextId=()=>{const n=Math.max(0,...groups.map(x=>+(/^T(\d+)$/.exec(x.id)||[0,0])[1]));return "T"+String(n+1).padStart(3,"0")};
  const id=isNew?nextId():g.id;let items=isNew?[{question:"",answer:""},{question:"",answer:""},{question:"",answer:""}]:g.items.map(t=>({...t}));
  const draw=dd=>{dd.querySelector("#tbRows").innerHTML=items.map((t,i)=>`<div class="pickrow" style="margin-bottom:6px"><input type="text" data-tbq="${i}" value="${esc(t.question)}" placeholder="Tiebreaker ${i+1}: What year…">
    <input type="text" data-tba="${i}" value="${esc(t.answer)}" placeholder="year" style="max-width:100px;flex:0 0 100px"></div>`).join("")};
  const grab=dd=>items.map((t,i)=>({question:val(dd,`[data-tbq="${i}"]`),answer:val(dd,`[data-tba="${i}"]`)}));
  const d=dialog(2,isNew?`New tiebreaker group ${id}`:`Edit tiebreaker group ${id}`,`<p class="muted small" style="margin-top:0">Teams answer each with a year; the host adds up how far off each team is, lowest total wins.
    ${g&&g.sets.length?`<br>Used in: ${g.sets.map(esc).join(", ")} (changes apply to all of them)`:""}</p><div id="tbRows"></div><button class="sm" id="tbAdd">Add another</button>`,
    [...(isNew?[]:[delBtn("Tiebreakers",g.id,`tiebreaker group ${g.id}`)]),["spacer"],["Cancel","",dd=>dd.close()],[isNew?"Create group":"Save group","primary",async dd=>{items=grab(dd);
      const rows=items.filter(t=>t.question).map((t,i)=>({order:i+1,question:t.question,answer:t.answer}));
      if(!rows.length){toast("Add at least one question",true);return}
      if(rows.some(r=>!r.answer)&&!confirm("Some questions have no answer. Save anyway?"))return;
      if(!await edit({op:"replace",tab:"Tiebreakers",match:{tiebreaker_id:id},rows}))return;
      toast(`Saved tiebreaker group ${id}`);dd.close();if(after)after(id)}]]);
  draw(d);d.querySelector("#tbAdd").onclick=()=>{items=grab(d);items.push({question:"",answer:""});draw(d)}}

$("#newQ").onclick=()=>editQuestion(null,()=>loadQuestions());

/* scores: per venue season standings, nights, teams, stats */
async function loadScores(){const v=$("#scVenue").value||store.get("scVenue",""),sea=$("#scSeason").dataset.v||"";
  const r=await get(`/api/scores?venue=${encodeURIComponent(v)}&season=${encodeURIComponent(sea)}`).catch(e=>({error:String(e)}));
  if(r.error){$("#scBody").innerHTML=`<div class="card note bad">${esc(r.error)}</div>`;return}S.sc=r;
  $("#scVenue").innerHTML=r.venues.map(x=>`<option value="${esc(x.id)}"${x.id===r.venue_id?" selected":""}>${esc(x.name)}${x.active?"":" (inactive)"}</option>`).join("");
  if(!r.has_tabs){$("#scBody").innerHTML=`<div class="card note bad">The spreadsheet has no Teams / Results / Seasons tabs yet.</div>`;return}
  const st=r.standings||{rows:[]};
  $("#scSeason").innerHTML=(r.seasons||[]).length?r.seasons.map(x=>`<option value="${esc(x.season)}"${String(x.season)===String(st.season)?" selected":""}>Season ${esc(x.season)} (from ${fmtDate(x.start_date)})</option>`).join(""):'<option value="">No seasons yet</option>';
  $("#scSeason").dataset.v=st.season??"";$("#scSeasonEdit").disabled=!st.season;
  const R=r.rules;$("#scRules").textContent=`Team size ${R.team_max}; −${R.size_penalty} per extra member ${R.penalty_per==="round"?"every round":"once per game"} (set on the Venues tab). Results come from the hosts' scorekeeper pages, a results file, or are typed in here.`;
  S.scRows=st.rows;RENDER.scs=renderStandings;RENDER.scn=renderNights2;RENDER.sct=renderTeams;
  const d=r.demographics||{},a=r.demographics_all||{};
  $("#scBody").innerHTML=`<div class="card"><div class="row" style="margin-bottom:8px"><h2 style="margin:0">${st.season?`Season ${esc(st.season)} standings`:"Standings"}</h2>
      <span class="muted small">${st.season?`${st.weeks_played} of ${st.weeks_total} weeks played · lowest ${st.drop_lowest} week${st.drop_lowest==1?"":"s"} dropped (a missed week counts as 0) · ties: weighted, then total, then wins`:"Add a season (New season) to see standings."}</span>
      <span class="spacer"></span><button class="sm" id="scCopy">Copy standings</button></div>
    <table><thead><tr><th data-tbl="scs" data-sort="rank">#</th><th data-tbl="scs" data-sort="team">Team</th><th data-tbl="scs" data-sort="weighted">Weighted</th>
      <th data-tbl="scs" data-sort="total">Season total</th><th class="hide-sm" data-tbl="scs" data-sort="weeks_played">Weeks</th><th class="hide-sm" data-tbl="scs" data-sort="low">Low</th>
      <th class="hide-sm" data-tbl="scs" data-sort="wins">Wins</th><th class="hide-sm" data-tbl="scs" data-sort="last">Last week</th></tr></thead><tbody id="scsRows"></tbody></table><div id="pg-scs"></div></div>
    <div class="card"><h2>Nights</h2><table><thead><tr><th data-tbl="scn" data-sort="date">Date</th><th data-tbl="scn" data-sort="teams">Teams</th><th class="hide-sm" data-tbl="scn" data-sort="players">Players</th>
      <th data-tbl="scn" data-sort="winner">Winner</th><th></th></tr></thead><tbody id="scnRows"></tbody></table><div id="pg-scn"></div></div>
    <div class="card"><h2>Crowd</h2><div class="kv">
      <div>This season</div><div>${d.nights||0} nights · ${d.teams_per_night||0} teams and ${d.players_per_night||0} players a night · team size avg ${d.team_size_avg||0}, median ${d.team_size_median||0} · ${d.repeat_teams||0} of ${d.teams_total||0} teams came back (their avg size ${d.repeat_team_size_avg||0})</div>
      <div>All time here</div><div>${a.nights||0} nights · ${a.teams_total||0} teams · ${a.teams_per_night||0} teams and ${a.players_per_night||0} players a night</div></div>
      <div class="bars" style="margin-top:10px">${(d.by_night||[]).map(n=>`<div class="row small" style="gap:8px"><span style="width:80px">${fmtDate(n.date)}</span><span style="background:var(--accent,#c2185b);height:10px;border-radius:5px;width:${Math.max(4,n.players*4)}px"></span><span class="muted">${n.teams} teams · ${n.players} players</span></div>`).join("")}</div></div>
    <div class="card"><h2>Teams</h2><p class="muted small" style="margin-top:0">Renaming a team keeps its history (the old name is remembered). Teams belong to a venue: same-named teams at other venues are separate.</p>
      <table><thead><tr><th data-tbl="sct" data-sort="name">Team</th><th class="hide-sm" data-tbl="sct" data-sort="aliases">Also known as</th><th data-tbl="sct" data-sort="games">Games here</th><th></th></tr></thead>
      <tbody id="sctRows"></tbody></table><div id="pg-sct"></div></div>`;
  renderStandings();renderNights2();renderTeams();
  $("#scCopy").onclick=()=>{navigator.clipboard.writeText((r.lines||[]).join("\n")).then(()=>toast("Standings copied"),()=>toast("Couldn't copy",true))}}
function renderStandings(){const st=S.sc.standings||{rows:[]};const dflt={key:"rank",dir:1};
  const rows=pageRows("scs",sortRows("scs",st.rows,{rank:x=>x.rank,team:x=>x.team,weighted:x=>x.weighted,total:x=>x.total,weeks_played:x=>x.weeks_played,low:x=>x.low,wins:x=>x.wins,last:x=>x.last},dflt),50);markSort("scs",dflt);
  const medal=i=>["🥇","🥈","🥉"][i-1]||i;
  $("#scsRows").innerHTML=rows.length?rows.map(x=>`<tr><td>${medal(x.rank)}</td><td><strong>${md(x.team)}</strong></td><td><strong>${x.weighted}</strong></td><td>${x.total}</td>
    <td class="hide-sm">${x.weeks_played}</td><td class="hide-sm">${x.low}</td><td class="hide-sm">${x.wins||0}</td><td class="hide-sm">${x.last}</td></tr>`).join(""):'<tr><td colspan="8" class="empty">No scores this season yet.</td></tr>'}
function renderNights2(){const dflt={key:"date",dir:-1};
  const rows=pageRows("scn",sortRows("scn",S.sc.nights||[],{date:n=>n.date,teams:n=>n.teams,players:n=>n.players,winner:n=>n.winner},dflt),20);markSort("scn",dflt);
  $("#scnRows").innerHTML=rows.length?rows.map(n=>`<tr><td>${fmtDate(n.date)}</td><td>${n.teams}</td><td class="hide-sm">${n.players}</td>
    <td>${md(n.winner)} ${n.photo?`<img class="thumb" style="vertical-align:middle;width:36px;height:36px" src="${assetUrl(n.photo)}" alt="">`:""}</td>
    <td style="text-align:right;white-space:nowrap"><button class="sm" data-scedit="${n.date}">Scores</button> <button class="sm" data-scphoto="${n.date}">${n.photo?"Change photo":"Winners photo"}</button> <button class="sm" data-scsocial="${n.date}" title="Square 'Trivia Winners!' picture for social media">Social image</button></td></tr>`).join(""):'<tr><td colspan="5" class="empty">No nights recorded yet.</td></tr>';
  let nx=$("#scNext");if(!nx){nx=document.createElement("div");nx.id="scNext";$("#scnRows").closest("table").before(nx)}
  const just=S.scNext&&(S.sc.nights||[]).find(n=>n.date===S.scNext);
  nx.innerHTML=just?`<div class="note ok row" style="margin:6px 0 10px;flex-wrap:wrap;gap:6px"><span>Saved ${fmtDate(just.date)} · winners <strong>${md(just.winner)}</strong>. Next:</span>
    <button class="sm" data-scphoto="${just.date}">1. ${just.photo?"Change":"Add"} winners photo</button>
    <button class="sm" data-scsocial="${just.date}">2. Social image</button>
    <button class="sm" id="scNextPre">3. Pregame deck for next week</button><span class="spacer"></span><button class="sm" id="scNextX">✕</button></div>`:"";
  if(just){$("#scNextPre").onclick=()=>$("#scPregame").click();$("#scNextX").onclick=()=>{S.scNext=null;nx.innerHTML=""}}
  $$("[data-scedit]").forEach(b=>b.onclick=()=>editNight(S.sc.nights.find(n=>n.date===b.dataset.scedit)));
  $$("[data-scphoto]").forEach(b=>b.onclick=()=>pickWinnersPhoto(S.sc.nights.find(n=>n.date===b.dataset.scphoto)));
  $$("[data-scsocial]").forEach(b=>b.onclick=async()=>{const r=await post("/api/scores/social",{venue_id:S.sc.venue_id,date:b.dataset.scsocial});
    if(r.error){toast(r.error,true);return}window.open(fileUrl(r.file),"_blank")})}
function renderTeams(){const rows=pageRows("sct",sortRows("sct",S.sc.teams||[],{team_id:t=>t.team_id,name:t=>t.name,aliases:t=>t.aliases,games:t=>t.games},{key:"name",dir:1}),50);markSort("sct",{key:"name",dir:1});
  $("#sctRows").innerHTML=rows.length?rows.map(t=>`<tr class="${t.active?"":"dim"}"><td><strong>${md(t.name)}</strong>${t.home?"":' <span class="tag">visiting</span>'}${t.active?"":' <span class="tag">inactive</span>'}</td>
    <td class="hide-sm small">${esc(t.aliases)}</td><td>${t.games}</td><td style="text-align:right"><button class="sm" data-scteam="${esc(t.team_id)}">Edit</button></td></tr>`).join(""):'<tr><td colspan="5" class="empty">No teams yet.</td></tr>';
  $$("[data-scteam]").forEach(b=>b.onclick=()=>{const t=S.sc.teams.find(x=>x.team_id===b.dataset.scteam);
    dialog(1,`Team ${t.team_id}`,`<div class="f"><label>Name</label><div><input type="text" id="tmName" value="${esc(t.name)}"><div class="hint">The current name moves to "also known as", so old results and scoresheets still match.</div></div>
      <label>Active</label><div><label class="row small" style="gap:6px"><input type="checkbox" id="tmActive" ${t.active?"checked":""}> offered on this venue's scorekeeper</label></div></div>`,
      [delBtn("Teams",t.team_id,`team ${plainTxt(t.name)}`),["spacer"],["Cancel","",d=>d.close()],["Save","primary",async d=>{const r=await post("/api/scores/team",{team_id:t.team_id,name:val(d,"#tmName"),active:d.querySelector("#tmActive").checked});
        if(r.error){toast(r.error,true);return}toast("Team saved");d.close();loadScores()}]])})}
function editNight(n,prefill){const vid=S.sc.venue_id,isNew=!n;const teams=S.sc.teams||[];
  let rows=(n?n.rows:prefill||[]).map(x=>({...x}));if(!rows.length)rows=[{name:"",players:"",round1:"",round2:"",round3:"",tiebreak:""}];
  const draw=d=>{d.querySelector("#nRows").innerHTML=rows.map((x,i)=>`<tr data-i="${i}"><td><input type="text" list="nTeams" data-k="name" value="${esc(x.name)}" placeholder="team"></td>
      ${["players","round1","round2","round3","tiebreak"].map(k=>`<td><input type="text" inputmode="decimal" data-k="${k}" value="${esc(x[k])}" style="max-width:78px;text-align:center"></td>`).join("")}
      <td><button class="sm" data-rm="${i}">✕</button></td></tr>`).join("");
    d.querySelectorAll("#nRows input").forEach(inp=>inp.oninput=()=>{rows[+inp.closest("tr").dataset.i][inp.dataset.k]=inp.value;if(inp.dataset.k==="name")rows[+inp.closest("tr").dataset.i].team_id=""});
    d.querySelectorAll("[data-rm]").forEach(b=>b.onclick=()=>{rows.splice(+b.dataset.rm,1);draw(d)})};
  const vname=plainTxt(((S.sc.venues||[]).find(v=>v.id===vid)||{}).name||vid);
  const d=dialog(1,isNew?`Enter a night's scores · ${vname}`:`${vname} · scores for ${fmtDate(n.date)}`,`<div class="f" style="margin-bottom:10px"><label>Date</label><div><input type="date" id="nDate" value="${n?n.date:new Date().toISOString().slice(0,10)}" ${isNew?"":"readonly"} style="max-width:200px"></div></div>
    <datalist id="nTeams">${teams.map(t=>`<option value="${esc(t.name)}">`).join("")}</datalist>
    <table><thead><tr><th>Team</th><th>Players</th><th>Round 1</th><th>Round 2</th><th>Round 3</th><th title="Total years off on the tiebreaker (only for ties)">Tiebreak</th><th></th></tr></thead><tbody id="nRows"></tbody></table>
    <button class="sm" id="nAdd" style="margin-top:6px">Add team</button>
    <p class="muted small">Names that don't match a team at this venue become new teams.</p><p class="note warn small">Saving replaces everything recorded for this venue on this date.</p>`,
    [["spacer"],["Cancel","",dd=>dd.close()],["Save scores","primary",async dd=>{const date=val(dd,"#nDate");if(!date){toast("Pick the date",true);return}
      const list=rows.filter(x=>String(x.name||"").trim());if(!list.length){toast("Add at least one team",true);return}
      const r=await post("/api/scores/night",{venue_id:vid,date,teams:list});if(r.error){toast(r.error,true);return}
      toast(`Saved ${r.saved} team${r.saved==1?"":"s"}${r.new_teams?`, ${r.new_teams} new`:""}`);S.scNext=date;dd.close();loadScores()}]]);
  draw(d);d.querySelector("#nAdd").onclick=()=>{rows.push({name:"",players:"",round1:"",round2:"",round3:"",tiebreak:""});draw(d)}}
function pickWinnersPhoto(n){const inp=document.createElement("input");inp.type="file";inp.accept="image/*";
  inp.onchange=async()=>{const f=inp.files[0];if(!f)return;const data=await new Promise(res=>{const fr=new FileReader();fr.onload=()=>res(fr.result);fr.readAsDataURL(f)});
    const r=await post("/api/scores/photo",{venue_id:S.sc.venue_id,date:n.date,team_id:n.winner_id,name:f.name,data});if(r.error){toast(r.error,true);return}toast("Winners photo saved");loadScores()};inp.click()}
function editSeason(x){const isNew=!x;const vid=S.sc.venue_id;const next=Math.max(0,...(S.sc.seasons||[]).map(s=>+s.season||0))+1;
  x=x||{season:String(next),start_date:new Date().toISOString().slice(0,10),weeks:13,drop_lowest:1};
  dialog(1,isNew?"New season":`Season ${x.season}`,`<div class="f"><label>Season number</label><div><input type="text" id="seN" value="${esc(x.season)}" style="max-width:120px"></div>
    <label>First night</label><div><input type="date" id="seS" value="${esc(x.start_date)}" style="max-width:200px"><div class="hint">The season counts this venue's game nights from this date on</div></div>
    <label>Weeks</label><div><input type="text" id="seW" value="${esc(x.weeks)}" style="max-width:120px"></div>
    <label>Lowest weeks dropped</label><div><input type="text" id="seD" value="${esc(x.drop_lowest)}" style="max-width:120px"><div class="hint">1 = best 12 of 13</div></div></div>`,
    [["spacer"],["Cancel","",d=>d.close()],[isNew?"Create season":"Save","primary",async d=>{
      const r=await post("/api/scores/season",{venue_id:vid,season:val(d,"#seN"),old_season:isNew?"":x.season,start_date:val(d,"#seS"),weeks:val(d,"#seW"),drop_lowest:val(d,"#seD")});
      if(r.error){toast(r.error,true);return}toast("Season saved");d.close();$("#scSeason").dataset.v=val(d,"#seN");loadScores()}]])}
$("#scVenue").onchange=()=>{store.set("scVenue",$("#scVenue").value);$("#scSeason").dataset.v="";["scs","scn","sct"].forEach(k=>PAGE[k]=0);loadScores()};
$("#scSeason").onchange=()=>{$("#scSeason").dataset.v=$("#scSeason").value;loadScores()};
$("#scSeasonNew").onclick=()=>editSeason(null);
$("#scSeasonEdit").onclick=()=>editSeason((S.sc.seasons||[]).find(x=>String(x.season)===String(S.sc.standings.season)));
$("#scNight").onclick=()=>editNight(null);
$("#scPregame").onclick=()=>run({mode:"pregame",venue_id:S.sc.venue_id,keynote:store.get("keynote",false)});
$("#scImport").onclick=()=>$("#scFile").click();
$("#scFile").onchange=async()=>{const f=$("#scFile").files[0];$("#scFile").value="";if(!f)return;let j;
  try{j=JSON.parse(await f.text())}catch(e){toast("That isn't a results file",true);return}
  if(!j.tbtgen_results||!j.venue_id||!j.date){toast("That isn't a TBTgen results file",true);return}
  if(!S.sc.venues.some(v=>v.id===j.venue_id)){toast(`Unknown venue ${j.venue_id}`,true);return}
  if(!confirm(`Import ${j.teams.length} team${j.teams.length==1?"":"s"} for ${j.venue_id} on ${j.date}? This replaces that night's results.`))return;
  const r=await post("/api/scores/night",{venue_id:j.venue_id,date:j.date,teams:j.teams});if(r.error){toast(r.error,true);return}
  toast(`Imported ${r.saved} team${r.saved==1?"":"s"}${r.new_teams?`, ${r.new_teams} new`:""}`);S.scNext=j.date;$("#scVenue").value=j.venue_id;store.set("scVenue",j.venue_id);loadScores()};

/* venues */
async function loadVenues(){const r=await get("/api/venues").catch(e=>({error:String(e)}));
  if(r.error){$("#vnRows").innerHTML=`<tr><td colspan="6" class="empty">${esc(r.error)}</td></tr>`;return}S.venues=r.venues;renderVenues()}
RENDER.vn=()=>renderVenues();
function renderVenues(){const q=$("#vnSearch").value.toLowerCase(),all=$("#vnInactive").checked;
  const vall=sortRows("vn",(S.venues||[]).filter(v=>(all||v.active)&&`${v.venue_id} ${v.name} ${v.calendar_name} ${v.region}`.toLowerCase().includes(q)),
    {logo:v=>v.logo_ok?0:1,name:v=>v.name,night:v=>v.night,cal:v=>v.calendar_name,region:v=>v.region,next:v=>v.next_night});markSort("vn");
  $("#vnCount").textContent=`${vall.length} venue${vall.length==1?"":"s"}`;const vs=pageRows("vn",vall,50);
  $("#vnRows").innerHTML=vs.length?vs.map(v=>`<tr class="click${v.active?"":" dim"}" data-vid="${esc(v.venue_id)}">
    <td style="width:70px">${v.logo_ok?`<img class="thumb" style="width:56px;height:56px;object-fit:contain;background:#000" src="${assetUrl(v.logo)}" alt="">`:'<span class="tag warn">no logo</span>'}</td>
    <td><strong>${md(v.name)}</strong> <span class="mono muted">${esc(v.venue_id)}</span>${v.active?"":' <span class="tag">inactive</span>'}
      <div class="small muted">${v.games_played?`${v.games_played} game${v.games_played>1?"s":""} logged · last ${fmtDate(v.last_played)}`:"no games logged yet"}</div></td>
    <td>${esc(v.night)||'<span class="muted">—</span>'}<div>${gchips(v.audience)}</div></td><td class="hide-sm">${esc(v.calendar_name)||'<span class="tag bad">missing</span>'}</td>
    <td class="hide-sm">${esc(v.region)||'<span class="muted">—</span>'}</td>
    <td class="hide-sm small">${v.next_night?`${fmtDate(v.next_night)}${v.scheduled>1?` <span class="muted">(+${v.scheduled-1} more)</span>`:""}`:'<span class="muted">none scheduled</span>'}</td></tr>`).join("")
    :`<tr><td colspan="6" class="empty">No venues match.</td></tr>`;
  $$("#vnRows tr.click").forEach(tr=>tr.onclick=()=>editVenue(S.venues.find(v=>v.venue_id===tr.dataset.vid)))}
$("#vnSearch").oninput=renderVenues;$("#vnInactive").onchange=renderVenues;$("#newVenue").onclick=()=>editVenue(null);
const slug=s=>s.toLowerCase().normalize("NFKD").replace(/[̀-ͯ]/g,"").replace(/&/g," and ").replace(/['’]/g,"").replace(/[^a-z0-9]+/g,"_").replace(/^_+|_+$/g,"").slice(0,30);
async function editVenue(v){const isNew=!v;v=v||{active:true,night:""};let idTouched=false;
  const days=["Mon","Tue","Wed","Thu","Fri","Sat","Sun"];
  const d=dialog(1,isNew?"New venue":`Edit ${plainTxt(v.name)}`,`<div class="f">
    <label>Name</label><div><input type="text" data-f="name" value="${esc(v.name)}" placeholder="e.g. Pop's Public House"><div class="hint">Shown on the decks. Formatting works here too: <span class="mono">*italic*</span>, <span class="mono">[gold]…[/gold]</span>…</div></div>
    <label>Venue ID</label><div><input type="text" data-f="venue_id" value="${esc(v.venue_id)}" ${isNew?"":"readonly"} placeholder="e.g. pops">
      <div class="hint">${isNew?"Short code used by the schedule and history (letters, numbers, _). Can't be changed later.":"Can't be changed: the schedule and history refer to it."}</div></div>
    <label>Calendar name</label><div><input type="text" data-f="calendar_name" value="${esc(v.calendar_name)}" placeholder="e.g. Pop's">
      <div class="hint">Exactly how the venue starts its calendar events: “<b>${esc(v.calendar_name||"Pop's")}</b> - Host”</div></div>
    <label>Logo</label><div data-asset="vlogo"></div>
    <label>Night</label><div><select data-f="night"><option value="">—</option>${days.map(x=>`<option${String(v.night).slice(0,3).toLowerCase()===x.toLowerCase()?" selected":""}>${x}</option>`).join("")}</select><div class="hint">The calendar sync keeps this up to date once the venue has a few calendar events</div></div>
    <label>Region</label><div><input type="text" data-f="region" value="${esc(v.region)}" placeholder="e.g. Morgan Hill">
      <div class="hint">Venues in the same region get a warning if they share questions on back-to-back nights</div></div>
    <label>Upcoming nights (optional)</label><div><textarea data-f="upcoming_nights" placeholder="Leave empty: the dates come from the schedule">${esc(v.upcoming_nights)}</textarea>
      <div class="hint">The deck's “Upcoming Trivia Nights” slide lists the next dates by itself. Anything typed here is shown <b>instead</b> of those dates until you clear it, e.g. “No trivia Nov 25th - Happy Thanksgiving!”</div></div>
    <label>Team size</label><div class="pickrow"><input type="text" data-f="team_max" value="${esc(v.team_max)}" placeholder="6" style="max-width:70px">
      <span class="small">members max; extras cost</span><input type="text" data-f="size_penalty" value="${esc(v.size_penalty)}" placeholder="1" style="max-width:60px">
      <span class="small">point(s) each</span><select data-f="penalty_per" style="max-width:150px"><option value="game">once per game</option><option value="round"${v.penalty_per==="round"?" selected":""}>every round</option></select></div>
    <label>Audience</label><div>${gpick("va",v.audience)}<div class="hint">Who usually plays here. Nights whose set misses this crowd get flagged on the Nights tab.</div></div>
    <label>Active</label><div><label class="row small" style="gap:6px"><input type="checkbox" data-f="active" ${v.active?"checked":""}> currently hosting trivia</label></div></div>`,
    [...(isNew?[]:[delBtn("Venues",v.venue_id,`venue ${plainTxt(v.name||v.venue_id)}`)]),["spacer"],["Cancel","",dd=>dd.close()],[isNew?"Add venue":"Save","primary",async dd=>{
      const vals={name:val(dd,'[data-f=name]'),calendar_name:val(dd,'[data-f=calendar_name]'),logo:getLogo(),night:val(dd,'[data-f=night]'),
        region:val(dd,'[data-f=region]'),upcoming_nights:dd.querySelector('[data-f=upcoming_nights]').value.replace(/\s+$/,""),active:dd.querySelector('[data-f=active]').checked?"Y":"N",
        audience:gread(dd,"va").join(", "),team_max:val(dd,'[data-f=team_max]'),size_penalty:val(dd,'[data-f=size_penalty]'),penalty_per:dd.querySelector('[data-f=penalty_per]').value};
      const id=val(dd,'[data-f=venue_id]');
      if(!vals.name||!id){toast("A venue needs a name and an ID",true);return}
      if(isNew&&!/^[a-z0-9_]+$/.test(id)){toast("Use only lower-case letters, numbers and _ in the venue ID",true);return}
      if(isNew&&(S.venues||[]).some(x=>x.venue_id===id)){toast(`There's already a venue with ID ${id}`,true);return}
      const clash=(S.venues||[]).find(x=>x.venue_id!==id&&vals.calendar_name&&x.calendar_name.toLowerCase()===vals.calendar_name.toLowerCase());
      if(clash){toast(`${clash.name} already uses the calendar name “${vals.calendar_name}”`,true);return}
      if(!await edit({op:"upsert",tab:"Venues",key:{venue_id:id},values:vals}))return;
      toast(isNew?`Added ${vals.name}`:`Saved ${vals.name}`);dd.close();loadVenues()}]]);
  let getLogo=()=>v.logo||"";
  if(isNew){const nm=d.querySelector('[data-f=name]'),idf=d.querySelector('[data-f=venue_id]'),cal=d.querySelector('[data-f=calendar_name]');let calTouched=false;
    idf.oninput=()=>idTouched=true;cal.oninput=()=>calTouched=true;
    nm.oninput=()=>{if(!idTouched)idf.value=slug(nm.value);if(!calTouched)cal.value=nm.value}}
  getLogo=await assetPicker(d,"vlogo","venues",v.logo||"")}

/* settings */
const KNOWN_SETTINGS={
  default_seconds:{label:"Seconds per question",type:"int",min:10,max:600,help:"How long each question slide stays up in the decks (and the logo countdown)."},
  media_extra_seconds:{label:"Extra seconds after a clip",type:"int",min:0,max:300,help:"Music/movie question slides last the clip length plus this, unless a question sets its own seconds."},
  repeat_lookback_days:{label:"Repeat warning window (days)",type:"int",min:1,max:3650,help:"Warn when a venue saw a category or question within this many days."},
  video_media_extra_seconds:{label:"Video: extra seconds after a clip",type:"int",min:0,max:300,help:"In at-home videos, time to answer after a song or movie clip ends."},
  company_name:{label:"Company name",type:"text",help:""},
  contact_email:{label:"Contact email",type:"text",help:"Shown on the pregame deck's contact slide."},
  pregame_seconds:{label:"Pregame: seconds per slide",type:"int",min:3,max:120,help:"The pregame deck loops while teams arrive."},
  results_sms:{label:"Text results to",type:"text",help:"Phone number for the scorekeeper's \"Text the results\" button (blank: pick in Messages)."},
  instagram:{label:"Instagram handle",type:"text",help:"Shown on the Upcoming Trivia Nights slide and the video's end card."},
  facebook:{label:"Facebook page",type:"text",help:"Shown on the Upcoming Trivia Nights slide and the video's end card."},
  calendar_id:{label:"Google Calendar ID",type:"text",help:"The calendar that the sheet's Trivia By Troy menu copies the schedule from. Ends in @group.calendar.google.com."}};
async function loadSettings(){const r=await get("/api/settings").catch(e=>({error:String(e)}));
  if(r.error){$("#stForm").innerHTML=`<div class="note bad">${esc(r.error)}</div>`;return}S.settings=r.settings;
  $("#stForm").innerHTML=r.settings.filter(st=>!st.key.startsWith("ai_")).map(st=>{const k=KNOWN_SETTINGS[st.key]||{label:st.key,type:"text",help:st.meaning};
    return `<label title="${esc(st.key)}">${esc(k.label)}</label><div><input type="text" data-key="${esc(st.key)}" data-type="${k.type}" value="${esc(st.value)}"
      ${k.type==="int"?`inputmode="numeric" style="max-width:140px"`:""}><div class="hint"><span class="mono">${esc(st.key)}</span>${k.help||st.meaning?" · "+esc(k.help||st.meaning):""}</div></div>`}).join("")||'<div class="muted">The Settings tab is empty.</div>';
  $$("#stForm input").forEach(i=>i.oninput=markDirty);markDirty();loadAiCard()}
function changedSettings(){return $$("#stForm input").filter(i=>{const st=S.settings.find(x=>x.key===i.dataset.key);return st&&i.value.trim()!==st.value})}
function markDirty(){const ch=changedSettings();$("#stSave").disabled=!ch.length;$("#stDirty").textContent=ch.length?`${ch.length} unsaved change${ch.length>1?"s":""}`:""}
$("#stSave").onclick=async()=>{const ch=changedSettings();
  for(const i of ch){const k=KNOWN_SETTINGS[i.dataset.key];if(k&&k.type==="int"){const n=Number(i.value.trim());
    if(!Number.isInteger(n)||n<k.min||n>k.max){toast(`${k.label} must be a whole number from ${k.min} to ${k.max}`,true);i.focus();return}}}
  $("#stSave").disabled=true;
  for(const i of ch){const k=KNOWN_SETTINGS[i.dataset.key];const v=k&&k.type==="int"?Number(i.value.trim()):i.value.trim();
    if(!await edit({op:"upsert",tab:"Settings",key:{key:i.dataset.key},values:{value:v}})){markDirty();return}}
  toast(`Saved ${ch.length} setting${ch.length>1?"s":""}`);loadSettings()};
$("#stAdd").onclick=async()=>{const key=$("#stNewKey").value.trim(),v=$("#stNewVal").value.trim(),m=$("#stNewMeaning").value.trim();
  if(!/^[a-z0-9_]+$/.test(key)){toast("Setting keys use lower-case letters, numbers and _",true);return}
  if((S.settings||[]).some(x=>x.key===key)){toast(`${key} is already there: change it above`,true);return}
  const r=await edit({op:"upsert",tab:"Settings",key:{key},values:{value:/^\d+$/.test(v)?Number(v):v,meaning:m}});if(!r)return;
  ["#stNewKey","#stNewVal","#stNewMeaning"].forEach(x=>$(x).value="");toast(`Added ${key}`);loadSettings()};

/* ---------- AI assistant ---------- */
const VERDICT={ok:["ok","Looks good"],revise:["warn","Suggest changes"],wrong:["bad","Answer looks wrong"],unchecked:["","Not checked"]};
const busy=msg=>`<div class="ai-busy"><div class="spin"></div><div>${esc(msg)}</div></div>`;
async function aiReady(){const st=await get("/api/ai/status");const p=st.provider;
  if(!st.sdk[p]){toast(`Install the ${p==="anthropic"?"anthropic":"google-genai"} Python package first (see Settings → AI assistant)`,true);return null}
  if(!st.keys[p]){toast(`Add your ${p==="anthropic"?"Claude":"Gemini"} API key on the Settings tab first`,true);showTab("settings");return null}
  if(p==="gemini"&&!st.model){toast("Pick a Gemini model on the Settings tab first",true);showTab("settings");return null}return st}
function aiMeta(r){return `${esc(r.provider)} · ${esc(r.model)}${r.web?` · ${r.web_searches} web search${r.web_searches==1?"":"es"}`:""}${r.cost_usd!=null?` · about $${r.cost_usd.toFixed(3)}`:""}`}
function renderAiResults(list){return list.map((r,i)=>{const [cls,label]=VERDICT[r.verdict]||VERDICT.unchecked;const sug=r.suggested_question||r.suggested_answer;
  return `<div class="airesult"><div class="row" style="margin-bottom:4px"><span class="tag ${cls}">${label}</span><span class="mono muted small">${esc(r.id)}</span>
    ${r.verdict!=="unchecked"?`<span class="muted small">confidence: ${esc(r.confidence)}</span>`:""}<span class="spacer"></span>
    ${r.verdict!=="ok"&&r.verdict!=="unchecked"||r.accept_also.length?`<button class="sm primary" data-apply="${i}">Use suggestion…</button>`:""}</div>
    <div class="q">${md(r.question)}</div><div class="small">Answer: <strong>${md(r.answer)}</strong></div>
    ${r.issues.length?`<ul>${r.issues.map(x=>`<li>${esc(x)}</li>`).join("")}</ul>`:""}
    ${sug?`<div class="sugg">${r.suggested_question?`<div><span class="muted">Suggested question:</span> ${esc(r.suggested_question)}</div>`:""}${r.suggested_answer?`<div><span class="muted">Suggested answer:</span> <strong>${esc(r.suggested_answer)}</strong></div>`:""}</div>`:""}
    ${r.accept_also.length?`<div class="small"><span class="muted">Also accept:</span> ${esc(r.accept_also.join(", "))}</div>`:""}
    ${r.fun_fact?`<div class="small"><span class="muted">Fun fact:</span> ${esc(r.fun_fact)}</div>`:""}
    ${r.sources.length?`<div class="small muted">Sources: ${r.sources.map(u=>`<a href="${esc(u)}" target="_blank" rel="noopener noreferrer">${esc(u.replace(/^https?:\/\/(www\.)?/,"").split("/")[0])}</a>`).join(" · ")}</div>`:""}</div>`}).join("")}
function noteWith(notes,r){const add=[];if(r.accept_also.length)add.push("Accept also: "+r.accept_also.join(", "));if(r.fun_fact)add.push("Fun fact: "+r.fun_fact);
  return [notes,...add].filter(Boolean).join(" | ").slice(0,500)}
async function aiCheck(body,title,which,after){if(!await aiReady())return;
  const d=dialog(which,title,busy("Checking… this can take up to a minute, longer when it searches the web."),[["spacer"],["Close","",dd=>dd.close()]]);
  const r=await post("/api/ai/check",body).catch(e=>({error:String(e)}));if(!d.open)return;
  const body_=d.querySelector(".db");if(r.error){body_.innerHTML=`<div class="note bad">${esc(r.error)}</div>`;return}
  showAiResults(d,r.results,aiMeta(r),after)}
function showAiResults(d,results,meta,after){const body_=d.querySelector(".db");const bad=results.filter(x=>x.verdict!=="ok").length;
  body_.innerHTML=`<div class="row small muted" style="margin-bottom:10px">${bad?`${bad} of ${results.length} need a look`:`All ${results.length} look good`} · ${meta}</div>${renderAiResults(results)}
    <p class="muted small">AI can be wrong: check anything surprising before you change a question.</p>`;
  body_.querySelectorAll("[data-apply]").forEach(b=>b.onclick=async()=>{const r=results[+b.dataset.apply];
    const qs=await get("/api/questions?q="+encodeURIComponent(r.id));const q=(qs.results||[]).find(x=>x.id===r.id);if(!q){toast("Couldn't find "+r.id,true);return}
    const pre={...q,question:r.suggested_question||q.question,answer:r.suggested_answer||q.answer,notes:noteWith(q.notes,r)};
    editQuestion(pre,()=>{b.textContent="Saved ✓";b.disabled=true;if(after)after()},d.id==="dlg2"?1:2)})}
async function aiCheckSet(set){if(!set||!await aiReady())return;const cats=set.rounds.flat();
  const d=dialog(1,`Check set ${set.set_id} with AI`,busy(`Checking ${cats.length} categories, one at a time…`),[["spacer"],["Close","",dd=>dd.close()]]);
  const all=[];let meta="",cost=0,searches=0;
  for(const [i,c] of cats.entries()){if(!d.open)return;d.querySelector(".ai-busy div:last-child").textContent=`Checking ${c.title} (${i+1} of ${cats.length})…`;
    const r=await post("/api/ai/check",{category_id:c.category_id}).catch(e=>({error:String(e)}));
    if(r.error){d.querySelector(".db").innerHTML=`<div class="note bad">${esc(plainTxt(c.title))}: ${esc(r.error)}</div>`;return}
    r.results.forEach(x=>x.id=x.id);all.push(...r.results);cost+=r.cost_usd||0;searches+=r.web_searches||0;meta=`${esc(r.provider)} · ${esc(r.model)}`}
  showAiResults(d,all,`${meta}${searches?` · ${searches} web searches`:""}${cost?` · about $${cost.toFixed(2)}`:""}`,()=>{})}
async function aiGenerate(opts){if(!await aiReady())return;const st=S.aiStatus;
  const d=dialog(2,"Generate questions with AI",`<div class="f">
    <label>Topic</label><div><input type="text" id="gTopic" value="${esc(opts.title||"")}" placeholder="e.g. Famous Thanksgiving TV episodes"></div>
    <label>How many</label><div><input type="text" id="gCount" value="${Math.max(1,Math.min(10,opts.room>0?opts.room:5))}" style="max-width:80px"><div class="hint">You'll pick which ones to keep</div></div>
    <label>Difficulty</label><div><select id="gDiff"><option value="mixed">a mix</option><option>easy</option><option>medium</option><option>hard</option></select></div>
    <label>Aim at</label><div>${gpick("gg",opts.gens)}<div class="hint">Optional: pick generations to write for. None = a general crowd.</div></div>
    <label>Notes</label><div><input type="text" id="gNotes" placeholder="optional: angle, things to include or avoid"></div></div><div id="gOut"></div>`,
    [["spacer"],["Close","",dd=>dd.close()],["Generate","primary",async dd=>{
      const topic=dd.querySelector("#gTopic").value.trim();if(!topic){toast("Give a topic",true);return}
      const out=dd.querySelector("#gOut");out.innerHTML=busy("Writing questions… this can take a minute.");
      const r=await post("/api/ai/generate",{topic,count:+dd.querySelector("#gCount").value||5,difficulty:dd.querySelector("#gDiff").value,
        notes:dd.querySelector("#gNotes").value,type:opts.type||"standard",generations:gread(dd,"gg")}).catch(e=>({error:String(e)}));
      if(r.error){out.innerHTML=`<div class="note bad">${esc(r.error)}</div>`;return}
      out.innerHTML=`<h4 style="margin:14px 0 4px">Pick the ones to keep</h4><div class="small muted">${aiMeta(r)}</div>
        ${r.questions.map((q,i)=>`<label class="gen"><input type="checkbox" data-g="${i}" ${i<Math.max(opts.room,0)?"checked":""}>
          <div><div>${esc(q.question)}</div><div class="small"><strong>${esc(q.answer)}</strong>${q.accept_also.length?` <span class="muted">(also: ${esc(q.accept_also.join(", "))})</span>`:""}
          ${q.difficulty?` <span class="tag">${esc(q.difficulty)}</span>`:""} ${gchips(q.generations)}</div>
          ${q.fun_fact?`<div class="small muted">Fun fact: ${esc(q.fun_fact)}</div>`:""}${q.picture_idea?`<div class="small muted">Picture idea: ${esc(q.picture_idea)}</div>`:""}
          ${q.sources.length?`<div class="small muted">Sources: ${q.sources.map(u=>`<a href="${esc(u)}" target="_blank" rel="noopener noreferrer">${esc(u.replace(/^https?:\/\/(www\.)?/,"").split("/")[0])}</a>`).join(" · ")}</div>`:""}</div></label>`).join("")}
        ${r.blurb?`<label class="gen"><input type="checkbox" id="gBlurb" ${opts.blurbEmpty?"checked":""}><div><div class="small muted">Category intro:</div><div>${esc(r.blurb)}</div></div></label>`:""}
        <div class="row" style="margin-top:10px"><button class="primary" id="gAdd">Add selected to the bank</button><span class="small muted">Room for ${Math.max(opts.room,0)} more in this category</span></div>`;
      out.querySelector("#gAdd").onclick=async()=>{const pick=[...out.querySelectorAll("[data-g]:checked")].map(c=>r.questions[+c.dataset.g]);
        if(!pick.length){toast("Tick at least one question",true);return}
        if(pick.length>Math.max(opts.room,0)&&!confirm(`Only ${Math.max(opts.room,0)} fit in this category. Add all ${pick.length} to the bank anyway (the extras won't be in the category)?`))return;
        out.querySelector("#gAdd").disabled=true;const added=[];
        for(const q of pick){const notes=[`AI-generated (${r.model})`,q.accept_also.length?"Accept also: "+q.accept_also.join(", "):"",q.fun_fact?"Fun fact: "+q.fun_fact:"",q.picture_idea?"Picture idea: "+q.picture_idea:""].filter(Boolean).join(" | ").slice(0,500);
          const res=await edit({op:"upsert",tab:"Questions",key:null,values:{question:q.question,answer:q.answer,notes,generations:(q.generations||[]).join(", "),difficulty:q.difficulty||""}});if(!res)break;
          added.push({id:res.id,question:q.question,answer:q.answer,generations:q.generations||[],difficulty:q.difficulty||""})}
        added.topic=topic;toast(`Added ${added.length} question${added.length==1?"":"s"} to the bank`);
        opts.onAdd(added,(out.querySelector("#gBlurb")||{}).checked?r.blurb:"");dd.close()}}]])}

async function aiTag(body,title,which,after){if(!await aiReady())return;
  const d=dialog(which,title,busy("Rating difficulty and who'll know each question… (quick and cheap: no web search)"),[["spacer"],["Close","",dd=>dd.close()]]);
  const r=await post("/api/ai/tag",body).catch(e=>({error:String(e)}));if(!d.open)return;const b=d.querySelector(".db");
  if(r.error){b.innerHTML=`<div class="note bad">${esc(r.error)}</div>`;return}
  b.innerHTML=`<div class="small muted" style="margin-bottom:10px">${esc(r.provider)} · ${esc(r.model)}${r.cost_usd!=null?` · about $${r.cost_usd.toFixed(3)}`:""} · adjust the ticks, then Save tags</div>
    ${r.results.map((x,i)=>`<div class="airesult"><div class="q">${md(x.question)}</div><div class="small">Answer: <strong>${md(x.answer)}</strong> <span class="mono muted">${esc(x.id)}</span></div>
      <div class="row" style="margin-top:6px"><select data-td="${i}" style="font-size:13px;padding:3px 6px"><option value="">not rated</option>${DIFFS.map(dd=>`<option${dd===(x.missing?x.current_difficulty:x.suggested_difficulty||x.current_difficulty)?" selected":""}>${dd}</option>`).join("")}</select>
        ${gpick("t"+i,x.missing?x.current:x.suggested)}</div>
      <div class="small muted" style="margin-top:4px">${x.missing?"The AI skipped this one.":esc(x.why)}${x.current.length||x.current_difficulty?` · currently: ${esc([x.current_difficulty,...x.current].filter(Boolean).join(", "))}`:" · not tagged yet"}</div></div>`).join("")}`;
  const foot=d.querySelector(".df");const save=document.createElement("button");save.className="primary";save.textContent="Save tags";foot.appendChild(save);
  save.onclick=async()=>{save.disabled=true;const tags={};let n=0;
    for(const [i,x] of r.results.entries()){const g=gread(b,"t"+i),dv=b.querySelector(`[data-td="${i}"]`).value;tags[x.id]={generations:g,difficulty:dv};
      const vals={};if(g.join(",")!==x.current.join(","))vals.generations=g.join(", ");if(dv!==x.current_difficulty)vals.difficulty=dv;if(!Object.keys(vals).length)continue;
      if(!await edit({op:"upsert",tab:"Questions",key:{question_id:x.id},values:vals})){save.disabled=false;return}n++}
    toast(n?`Saved tags for ${n} question${n==1?"":"s"}`:"No changes to save");d.close();if(after)after(tags)}}
async function aiIdeas(){if(!await aiReady())return;
  const d=dialog(1,"Category ideas with AI",`<p class="muted small" style="margin-top:0">Ideas only: titles, blurbs and angles to spark thinking. No questions are written, and nothing is saved unless you click Create.</p>
    <div class="f"><label>Theme</label><div><input type="text" id="iTheme" placeholder="optional: e.g. December, 90s nostalgia, food, a younger crowd"></div>
    <label>How many</label><div><input type="text" id="iCount" value="10" style="max-width:80px"></div>
    <label>Aim at</label><div>${gpick("ig",[])}<div class="hint">Optional: generations the ideas should land with</div></div>
    <label>Notes</label><div><input type="text" id="iNotes" placeholder="optional: anything to include or avoid"></div></div><div id="iOut"></div>`,
    [["spacer"],["Close","",dd=>dd.close()],["Get ideas","primary",async dd=>{const out=dd.querySelector("#iOut");out.innerHTML=busy("Brainstorming…");
      const r=await post("/api/ai/ideas",{theme:dd.querySelector("#iTheme").value,count:+dd.querySelector("#iCount").value||10,generations:gread(dd,"ig"),
        notes:dd.querySelector("#iNotes").value}).catch(e=>({error:String(e)}));
      if(r.error){out.innerHTML=`<div class="note bad">${esc(r.error)}</div>`;return}
      out.innerHTML=`<div class="small muted" style="margin:12px 0 6px">${esc(r.provider)} · ${esc(r.model)}${r.cost_usd!=null?` · about $${r.cost_usd.toFixed(3)}`:""}</div>
        ${r.ideas.map((x,i)=>`<div class="airesult"><div class="row"><strong>${esc(x.title)}</strong>${x.type!=="standard"?` <span class="tag">${esc(x.type)}</span>`:""}
          ${x.season?` <span class="tag">${esc(x.season)}</span>`:""}<span class="spacer"></span><button class="sm primary" data-create="${i}">Create category…</button></div>
          <div style="margin-top:4px">${esc(x.blurb)}</div><div class="small muted" style="margin-top:4px">${esc(x.angle)}</div><div style="margin-top:4px">${gchips(x.generations)}</div></div>`).join("")}`;
      out.querySelectorAll("[data-create]").forEach(b=>b.onclick=()=>{const x=r.ideas[+b.dataset.create];dd.close();
        editCategory({questions:[],type:x.type,title:x.title,blurb:x.blurb,season_tag:x.season,notes:`Idea: ${x.angle}`.slice(0,300),generations:x.generations})})}]])}

/* ---------- import ---------- */
const MB=b=>b>=1e9?(b/1e9).toFixed(1)+" GB":(b/1e6).toFixed(1)+" MB";
async function loadImportTab(){$("#imFolder").value=$("#imFolder").value||store.get("imFolder","");showChosen();const r=await get("/api/import/runs");
  $("#imRuns").innerHTML=r.runs.length?`<table><tbody>${r.runs.map(x=>`<tr class="click" data-run="${esc(x.name)}"><td><strong>${esc(x.decks===1&&x.deck_names&&x.deck_names[0]?x.deck_names[0]:`${x.decks} decks`)}</strong>
    <div class="small muted">scanned ${esc(x.created.replace("T"," "))}</div></td><td style="text-align:right"><button class="sm">Show</button></td></tr>`).join("")}</tbody></table>`:"None yet.";
  $$("#imRuns [data-run]").forEach(tr=>tr.onclick=()=>showImport(tr.dataset.run));
  if(!S.imRun&&r.runs.length&&!S.imScanning)showImport(r.runs[0].name)}
const imPaths=()=>$("#imFolder").value.split("\n").map(x=>x.trim()).filter(Boolean);
const imSet=list=>{$("#imFolder").value=[...new Set(list)].join("\n");store.set("imFolder",$("#imFolder").value);showChosen()};
function showChosen(){const l=imPaths();$("#imChosen").innerHTML=l.length?l.map((x,i)=>`<div class="row" style="gap:6px;margin:2px 0">
    <span>${/\.(key|pptx)\/?$/i.test(x)?"🗂":"📁"} <strong>${esc(x.replace(/\/$/,"").split("/").pop())}</strong> <span class="muted mono" style="font-size:11px">${esc(x)}</span></span>
    <button class="sm" data-unpick="${i}" title="Remove">✕</button></div>`).join(""):'<span class="muted">Nothing chosen yet.</span>';
  $$("[data-unpick]").forEach(b=>b.onclick=()=>{const l2=imPaths();l2.splice(+b.dataset.unpick,1);imSet(l2)})}
$("#imFolder").oninput=()=>{store.set("imFolder",$("#imFolder").value);showChosen()};
$("#imPick").onclick=async()=>{const r=await post("/api/pick-folder");if(r.error){toast(r.error,true);return}imSet([r.path])};
$("#imPickDecks").onclick=async()=>{const r=await post("/api/pick-decks");if(r.error){toast(r.error,true);return}imSet(r.paths)};
$("#imScan").onclick=async()=>{const list=imPaths();if(!list.length){toast("Choose decks or a folder first",true);return}
  const r=await post("/api/import/scan",{folders:list,pictures:$("#imPics").checked,clips:$("#imClips").checked,again:$("#imAgain").checked});if(r.error){toast(r.error,true);return}
  S.imRun=null;S.imData=null;S.imScanning=true;$("#imDecks").innerHTML="";$("#imAddBar").classList.add("hidden");$("#imErr").innerHTML="";$("#imLiveList").innerHTML="";
  $("#imLive").classList.remove("hidden");$("#imBar").style.width="0";$("#imLiveTitle").textContent="Looking for decks…";$("#imPct").textContent="";
  $("#log").innerHTML="";$("#runfiles").innerHTML="";S.polling=setInterval(poll,700);poll();setBusy(true)};   // the Import card shows progress itself
// live list while a scan runs (from the job's DECK_DONE lines)
function importLive(j){if(j.progress){const [a,b]=j.progress;$("#imBar").style.width=Math.round(100*(a-1)/b)+"%";$("#imPct").textContent=`${a} of ${b}`;
    $("#imLiveTitle").textContent=j.done?"":`Reading ${j.reading||"…"}`;setBusy(true,`Import ${a}/${b}`)}
  $("#imLiveList").innerHTML=(j.decks||[]).map(d=>`<div class="row small" style="gap:8px;margin:3px 0">${d.error?'<span class="bad-i">✗</span>':'<span class="ok-i">✓</span>'}
    <strong>${esc(d.name)}</strong><span class="muted">${d.error?esc(d.error):`${d.date?fmtDate(d.date)+" · ":""}${d.venue?esc(d.venue)+" · ":""}${d.categories} categories · ${d.questions} questions${d.tiebreakers?` · ${d.tiebreakers} tiebreakers`:""}${d.problems?` · ${d.problems} to check`:""}`}</span></div>`).join("")}
async function importFinished(j){S.imScanning=false;$("#imBar").style.width="100%";
  const skipped=j.lines.findIndex(l=>l.startsWith("Skipped "));
  if(skipped>=0)$("#imErr").innerHTML=`<div class="note">${esc(j.lines[skipped])}<br>${j.lines.slice(skipped+1).filter(l=>/^\s{3}/.test(l)).map(l=>esc(l.trim())).join("<br>")}</div>`;
  if(j.rc!==0){$("#imLiveTitle").textContent="Scan failed";const msg=j.lines.filter(l=>l.trim()&&!/^\s{3}/.test(l)).slice(-3);
    $("#imErr").innerHTML+=`<div class="note bad" style="margin-top:6px">${msg.map(esc).join("<br>")||"The scan stopped without a message."}</div>`;return}
  if(!j.import_dir){$("#imLiveTitle").textContent="Nothing new to scan";return}
  $("#imLiveTitle").textContent="Scan finished";S.imRun=j.import_dir;await loadImportTab();showImport(j.import_dir)}
async function showImport(name){S.imRun=name;const r=await get("/api/import/run?name="+encodeURIComponent(name)).catch(e=>({error:String(e)}));
  if(r.error){toast(r.error,true);return}S.imData=r;
  S.imPick=new Set((r.deck_view||[]).filter(d=>!d.error&&!d.added).map(d=>d.file));renderImportDecks()}
function renderImportDecks(){const r=S.imData;if(!r)return;const decks=r.deck_view||[];
  if(r.deck_view_error)$("#imErr").innerHTML=`<div class="note bad">${esc(r.deck_view_error)}</div>`;
  $("#imDecks").innerHTML=decks.map((d,i)=>{if(d.error)return `<div class="card"><div class="row"><h2 style="margin:0">${esc(d.name)}</h2><span class="tag bad">couldn't read</span></div>
      <div class="small muted mono">${esc(d.file)}</div><div class="small" style="margin-top:6px;color:var(--bad)">${esc(d.error)}</div></div>`;
    const rounds=[1,2,3].map(n=>d.categories.filter(c=>c.round===n));
    const status=d.added?`<span class="tag">added ${esc(d.added)}</span>`:d.same_set?`<span class="tag ok">same as set ${esc(d.same_set)}</span>`:`<span class="tag gold">new set ${esc(d.proposed_set)}</span>`;
    return `<div class="card"><div class="row" style="margin-bottom:6px;align-items:flex-start">
      <label class="row" style="gap:10px;align-items:flex-start;cursor:pointer"><input type="checkbox" data-pick="${i}" ${S.imPick.has(d.file)?"checked":""} style="width:20px;height:20px;margin-top:3px">
      <div><h2 style="margin:0">${esc(d.name)}</h2><div class="small muted">${d.date?fmtDate(d.date):"no date"}${d.date_source?` (from ${esc(d.date_source)})`:""}${d.venue?` · ${esc(d.venue)}`:""}</div></div></label>
      <span class="spacer"></span>${status}${d.same_set?` <button class="sm" data-openset="${esc(d.same_set)}">Open set ${esc(d.same_set)}</button>`:""}</div>
      <div class="small muted mono" style="margin-bottom:10px;word-break:break-all">${esc(d.file)}</div>
      <div class="grid3">${rounds.map((cs,n)=>`<div class="rnd"><h4>Round ${n+1}</h4>${cs.map(c=>`<div class="cat"><strong>${md(c.title)}</strong>
          ${c.bonus?'<span class="tag gold">bonus ×2</span>':""} ${c.type&&c.type!=="standard"?`<span class="tag">${esc(c.type)}</span>`:""}
          <div class="small muted">Questions ${c.first}–${c.last} · ${c.category_id?`in the bank (${esc(c.category_id)})`:`<b style="color:var(--ok)">new</b>${c.new_questions<c.questions.length?` · ${c.questions.length-c.new_questions} already in the bank`:""}`}</div>
          <details><summary class="small">${c.questions.length} question${c.questions.length==1?"":"s"}</summary>${c.questions.map(q=>`<div class="small" style="margin:4px 0">${md(q.question)} <strong>${md(q.answer||"(no answer found)")}</strong>${q.in_bank?` <span class="muted mono">${esc(q.in_bank)}</span>`:""}</div>`).join("")}</details></div>`).join("")||'<div class="muted small">none found</div>'}</div>`).join("")}</div>
      <div class="small" style="margin-top:8px">${d.tiebreakers.length?`<b>Tiebreakers:</b> ${d.tiebreakers.map(t=>`${esc(t.question)} <strong>${esc(t.answer||"?")}</strong>`).join(" · ")}`:'<span class="muted">No tiebreakers found.</span>'}</div>
      ${d.problems.length?`<details style="margin-top:6px"><summary class="small" style="color:var(--warn)">${d.problems.length} thing${d.problems.length==1?"":"s"} to check</summary><div class="small muted" style="margin-top:4px">${d.problems.map(esc).join("<br>")}</div></details>`:""}</div>`}).join("");
  $$("[data-pick]").forEach(cb=>cb.onchange=()=>{const f=decks[+cb.dataset.pick].file;cb.checked?S.imPick.add(f):S.imPick.delete(f);updAdd()});
  $$("[data-openset]").forEach(b=>b.onclick=()=>openSet(b.dataset.openset));
  updAdd()}
function updAdd(){const decks=(S.imData&&S.imData.deck_view||[]).filter(d=>S.imPick.has(d.file));const n=decks.length;
  $("#imAddBar").classList.toggle("hidden",!(S.imData&&(S.imData.deck_view||[]).some(d=>!d.error)));
  const newSets=decks.filter(d=>!d.same_set).length,cats=decks.reduce((a,d)=>a+d.new_categories,0),qs=decks.reduce((a,d)=>a+d.new_questions,0);
  $("#imAddInfo").textContent=n?`${n} deck${n==1?"":"s"}: ${newSets} new set${newSets==1?"":"s"}, ${cats} new categor${cats==1?"y":"ies"}, ${qs} new question${qs==1?"":"s"}`:"Tick the decks to add.";
  $("#imAdd").textContent=n?`Add ${n} deck${n==1?"":"s"}`:"Add";$("#imAdd").disabled=!n}
$("#imAdd").onclick=async()=>{const r=S.imData,files=[...S.imPick];if(!files.length)return;
  $("#imAdd").disabled=true;$("#imAdd").textContent="Adding…";
  const res=await post("/api/import/apply",{run:r.name,category_keys:[],deck_sets:files,history:$("#imHistory").checked}).catch(e=>({error:String(e)}));
  if(res.error){toast("Couldn't add: "+res.error,true);updAdd();return}S.loaded={};
  toast([res.sets_added&&res.sets_added.length?`New set${res.sets_added.length==1?"":"s"} ${res.sets_added.join(", ")}`:"",
    res.sets_reused&&res.sets_reused.length?`already a set: ${res.sets_reused.join(", ")}`:"",
    `${res.categories_added} new categor${res.categories_added==1?"y":"ies"}, ${res.questions_added} new question${res.questions_added==1?"":"s"}`,
    res.schedule_rows?`${res.schedule_rows} night${res.schedule_rows==1?"":"s"} on the schedule`:""].filter(Boolean).join(" · "));
  showImport(r.name)};

/* AI settings */
async function loadAiCard(){const st=await get("/api/ai/status");S.aiStatus=st;
  $("#aiProvider").value=st.provider;$("#aiModel").value=(S.settings||[]).find(x=>x.key==="ai_model")?.value||"";
  $("#aiModel").placeholder=st.provider==="anthropic"?"claude-opus-5-5 (default)":"pick one with List models";
  $("#aiEffort").value=st.effort;$("#aiWeb").checked=st.web;
  $("#aiKeyA").placeholder=st.keys.anthropic?"saved ✓ (type to replace)":"not set";$("#aiKeyG").placeholder=st.keys.gemini?"saved ✓ (type to replace)":"not set";
  const miss=["anthropic","gemini"].filter(p=>!st.sdk[p]).map(p=>p==="anthropic"?"anthropic":"google-genai");
  $("#aiModelHint").innerHTML=miss.length?`To use ${miss.join(" / ")}, install it: <span class="mono">python3 -m pip install --user --break-system-packages ${miss.join(" ")}</span>`:"Blank = the default for the provider.";
  const u=st.usage;$("#aiUsage").textContent=u.calls?`This month: ${u.calls} AI request${u.calls==1?"":"s"} · about $${u.cost_usd.toFixed(2)}${u.unpriced_calls?` (+${u.unpriced_calls} Gemini, not priced)`:""}${u.web_searches?` · ${u.web_searches} web searches`:""}`:"No AI requests yet this month."}
$("#aiProvider").onchange=()=>{$("#aiModel").value="";$("#aiModelList").innerHTML="";$("#aiModel").placeholder=$("#aiProvider").value==="anthropic"?"claude-opus-5-5 (default)":"pick one with List models"};
$("#aiList").onclick=async()=>{$("#aiList").disabled=true;$("#aiList").textContent="Asking…";
  const r=await post("/api/ai/models",{provider:$("#aiProvider").value}).catch(e=>({error:String(e)}));$("#aiList").disabled=false;$("#aiList").textContent="List models";
  if(r.error){toast(r.error,true);return}$("#aiModelList").innerHTML=r.models.map(m=>`<option value="${esc(m)}">`).join("");
  toast(`${r.models.length} models available: click the Model box to pick one`)};
$("#aiSave").onclick=async()=>{const keys={anthropic_api_key:$("#aiKeyA").value.trim()||null,gemini_api_key:$("#aiKeyG").value.trim()||null};
  if(keys.anthropic_api_key||keys.gemini_api_key){const r=await post("/api/ai/keys",keys);if(r.error){toast(r.error,true);return}}
  const want={ai_provider:$("#aiProvider").value,ai_model:$("#aiModel").value.trim(),ai_effort:$("#aiEffort").value,ai_web_search:$("#aiWeb").checked?"Y":"N"};
  const have=Object.fromEntries((S.settings||[]).map(x=>[x.key,x.value]));
  const meaning={ai_provider:"AI used by Check/Generate: anthropic or gemini",ai_model:"AI model (blank = provider default)",ai_effort:"AI effort: low, medium or high",ai_web_search:"Y = AI may search the web to verify facts"};
  for(const [k,v] of Object.entries(want)){if(have[k]===v||(have[k]===undefined&&v===""))continue;
    const vals=have[k]===undefined?{value:v,meaning:meaning[k]}:{value:v};if(!await edit({op:"upsert",tab:"Settings",key:{key:k},values:vals}))return}
  $("#aiKeyA").value="";$("#aiKeyG").value="";toast("AI settings saved");await loadSettings()};

/* ---------- runs (shared) ---------- */
function cls(l){return/^(ERROR|Stopped|Google Sheet:|Traceback|Video failed|Nothing to build)/.test(l)?"ln-err":/^WARNING/.test(l)?"ln-warn":/^built/.test(l)?"ln-ok":/^(SKIPPED|NOTE)/.test(l)?"ln-skip":""}
async function run(body){const r=await post("/api/run",body);if(r.error){alert(r.error);return}
  $("#runcard").classList.remove("hidden");$("#log").innerHTML="";$("#runfiles").innerHTML="";
  if(body.mode==="video"){$("#vProgress").classList.remove("hidden");$("#vBar").style.width="0";$("#vPct").textContent="";$("#vTitle").textContent=`Making video for ${body.set_id}…`}
  S.polling=setInterval(poll,800);poll();setBusy(true)}
function setBusy(on,txt){$("#busy").classList.toggle("hidden",!on);if(txt)$("#busy").textContent=txt;$("#vBuild").disabled=on;countSel()}
async function poll(){const j=await get("/api/job");$("#runtitle").textContent=j.title+(j.done?"":"…");
  $("#log").innerHTML=j.lines.map(l=>`<span class="${cls(l)}">${esc(l)}</span>`).join("\n");$("#log").scrollTop=1e9;
  if(j.kind==="import")importLive(j);
  else if(j.progress){const [a,b]=j.progress,p=Math.round(100*a/b);$("#vBar").style.width=p+"%";$("#vPct").textContent=`${a} of ${b} slides`;setBusy(true,`Video ${p}%`)}
  else if(!j.done)setBusy(true,j.kind==="check"?"Checking…":"Building…");
  $("#runfiles").innerHTML=j.files.map(f=>`<span class="tag ok">${esc(f.split("/").pop())}</span> <button class="sm" data-o="${esc(f)}">Open</button>`).join(" ");
  $$("#runfiles [data-o]").forEach(b=>b.onclick=()=>post("/api/open",{file:b.dataset.o}));
  if(j.done){clearInterval(S.polling);S.polling=null;setBusy(false);
    const warns=j.lines.filter(l=>cls(l)==="ln-warn").length,decks=j.files.filter(f=>f.endsWith(".pptx")).length;
    $("#runtitle").textContent=j.rc!==0?`${j.title}: stopped, see the messages below`:
      j.kind==="video"||j.kind==="import"?`${j.title}: done`:decks?`Done: ${decks} deck${decks>1?"s":""} built${warns?`, ${warns} warning${warns>1?"s":""}`:""}`:
      warns?`Check finished: ${warns} warning${warns>1?"s":""}`:"Check finished: no problems found";
    if(j.kind==="import")await importFinished(j);
    if(j.kind==="video"){$("#vTitle").textContent=j.rc===0?"Video ready":"Video failed: see the messages below";
      if(j.rc===0){$("#vBar").style.width="100%";await loadVideoTab();playVideo(S.sets.find(s=>s.set_id===$("#vSet").value))}}
    if(!$('[data-pane="files"]').classList.contains("hidden"))loadFiles()}}
$("#runHide").onclick=()=>$("#runcard").classList.add("hidden");$("#busy").onclick=()=>$("#runcard").classList.remove("hidden");

/* ---------- header ---------- */
async function refreshSource(){const s=await get("/api/status");$("#source").textContent="Reading: "+(s.source||"?")+(s.loaded_at?` · ${s.loaded_at}`:"");
  const old=s.source==="Google Sheet"&&s.script_version!==null&&s.script_version!==undefined&&s.script_version<s.script_expected;
  let ban=$("#scriptBanner");if(old&&!ban){ban=document.createElement("div");ban.id="scriptBanner";ban.className="card note bad";document.querySelector("main").insertBefore(ban,document.querySelector("nav")||document.querySelector("main").children[1])}
  if(ban){ban.classList.toggle("hidden",!old);if(old)ban.innerHTML=`<strong>The Google Sheet's script is out of date</strong> (${esc(s.script_version||"an older version")}; this TBTgen needs ${esc(s.script_expected)}), so some saves will be refused.
    <button class="sm" onclick="copyScript()">Copy script</button> then in the sheet: Extensions → Apps Script, select all, paste, save, then <b>Deploy → Manage deployments → pencil → Version: New version → Deploy</b>, then Reload data.`}
  $("#openSheet").classList.toggle("hidden",!(s.sheet_url||s.source==="trivia_bank.xlsx"));$("#openSheet").textContent=s.sheet_url?"Open Google Sheet":"Open spreadsheet";S.sheetUrl=s.sheet_url||"";return s}
$("#reloadData").onclick=async()=>{$("#reloadData").disabled=true;$("#reloadData").textContent="Reading…";const r=await post("/api/reload");
  $("#reloadData").disabled=false;$("#reloadData").textContent="Reload data";if(r.error){alert("Couldn't read the spreadsheet: "+r.error);return}
  S.loaded={};$$("#qCat option").slice(1).forEach(o=>o.remove());refreshSource();showTab(store.get("tab","nights"))};
$("#openSheet").onclick=()=>{if(REMOTE){if(S.sheetUrl)window.open(S.sheetUrl,"_blank","noopener");else toast("The spreadsheet file is on the Mac running TBTgen.",true);return}post("/api/open-sheet")};
if(REMOTE)$("#quit").classList.add("hidden");
$("#quit").onclick=async()=>{if(S.polling&&!confirm("Something is still running. Quit anyway?"))return;await post("/api/quit");
  document.body.innerHTML='<main><h1><b>TBT</b>gen stopped.</h1><p>You can close this tab.</p></main>'};

/* ---------- start ---------- */
(async()=>{const days=store.get("days",null);if(days)S.dayOn=new Set(days);chips();
  $("#vSec").value=store.get("#vSec",30);$("#vAns").value=store.get("#vAns",6);$("#vMedia").checked=store.get("vMedia",true);
  S.vHeight=store.get("vHeight","720");$$("#vSize button").forEach(b=>b.classList.toggle("on",b.dataset.h===S.vHeight));
  const s=await refreshSource();const notes=[];
  if(s.missing.length)notes.push(`Missing Python packages: <b>${s.missing.join(", ")}</b>. In Terminal run:<br><code>python3 -m pip install --user --break-system-packages ${s.missing.join(" ")}</code><br>then restart TBTgen.`);
  if(!s.ffmpeg)notes.push(`<b>ffmpeg</b> isn't installed, so music/movie clips and videos won't work. In Terminal run: <code>brew install ffmpeg</code>`);
  $("#notes").innerHTML=notes.map(n=>`<div class="note">${n}</div>`).join("");
  const j=await get("/api/job");if(!j.done){$("#runcard").classList.remove("hidden");S.polling=setInterval(poll,800);setBusy(true)}
  if(!s.missing.length)showTab((location.hash||"").slice(1)||store.get("tab","nights"));else showTab("status")})();
</script></body></html>
"""

if __name__ == "__main__":
    main()
