# TBTgen notes for Claude

Generates Trivia By Troy game decks (.pptx) from a question bank spreadsheet. See README.md.

- `build.py` is the whole generator. `make_sample_bank.py` writes the sample `trivia_bank.xlsx`.
- Data model: Categories (C####), Questions (Q#####), CategoryQuestions (many-to-many, position 1-5),
  Sets (9 categories, one bonus), Schedule, Usage (per question). IDs are permanent values, never formulas.
  Columns whose header starts with "(auto)" are formula helpers; the generator ignores them.
- Verified by the user: PowerPoint (Windows) plays the 60 s auto-advance, countdown logo wipe, media
  autoplay and click-to-reveal answers. Keynote import does NOT advance timed slides (it adds the
  transition delay after the 60 s build); `keynote_finish.applescript` fixes it (delay 0.1 on timed slides) and saves
  .key: first real run on the user's Mac worked (45 slides fixed, classic Keynote). It prefers Keynote Creator Studio
  (bundle com.apple.Keynote; classic = com.apple.iWork.Keynote), compiles the Keynote part at run time for the chosen
  app, opens files with `open -b` (sandboxed app refused script-passed paths). TBT_KEYNOTE=<bundle id> overrides.
  build.py --keynote -> make_keynote() runs it after building (Mac only); app: "Also make Keynote copies" checkbox
  (remembered; also used by Preview deck). Files tab lists .key packages as one file (Open only).
- The user didn't want the question photo animated: it appears immediately. Only the logo countdown animates.
- Answer slides never reuse the question photo: only the answer photo (right side), revealed with the answer.
- Hosts are all on Macs today; presenting in PowerPoint is acceptable.
- Real data: Google Drive folder "TBTgen"; schedule in the "Trivia By Troy Schedule" calendar
  (events named "Venue - Host", ~16 venues Mon-Thu).
- Troy assigns a set to each night by hand (no fixed A/B groups). Flow: `tbtgen_sheet.gs` syncSchedule_(start,end)
  copies the calendar to Schedule (date, venue_id via Venues.calendar_name, host, calendar_event) with set_id blank;
  Troy picks set_id from a drop-down; build.py skips rows with no set or unknown venue (prints SKIPPED). Venues without
  a logo fall back to the TBT logo. Sync (2026-12-17): daily time trigger (toggleDailySync, 35 days ahead since 2026-12-24 so the site always shows the monthly venues) + "now" + one
  week; rows matched by date+venue (also by calendar venue text); host change updates (calendar_status "changed: host
  A → B (date)" only when a set is picked); missing event -> calendar_status "cancelled (date)", never deleted; returns
  -> cleared; hand-typed rows (no calendar_event) untouched; set_id never written; adds the calendar_status header if
  missing. load_bank moves cancelled rows to bank["cancelled"]; app Nights shows them + OK button clears a change note.
  Tested with a Node harness of fake Apps Script services, NOT yet in Google. The website no longer needs its iCal feed.
- The Apps Script is syntax-checked and its parsing was tested in Node, but it has not been run in Google yet.
- Slide 2 is the host slide: "Tonight's host" + name, script font (Schedule tab `host` column).
  Deck file names include the host: "2026-11-23 101 Wine Press (James).pptx".
- The live Google Sheet is "TBT Master Sheet" (was "Trivia Bank"; its script menu is "Trivia By Troy", was "TBTgen"; id 1ssBfjj26jdF-gxIXVKcn7VzYJZqV6unsyLx0OXZVRMU) in Drive folder TBTgen.
  Keep its layout in sync with make_sample_bank.py when columns change. It still holds the sample
  questions/sets; Venues and Schedule there are real.
- build.py reads the live Google Sheet through an Apps Script web app (doGet/doPost in tbtgen_sheet.gs,
  secret key in Script Properties) configured in tbtgen_config.json (gitignored). No Google Cloud/API
  libraries needed. Tested against a local stand-in server that mimics Google's 302 redirects, and the
  .gs logic against fake Apps Script services, but NOT yet deployed for real.
- The user won't use a venv. GUI = `tbtgen_app.py`: stdlib http.server on 127.0.0.1 + a page in the
  browser (Tkinter avoided: missing in Homebrew Python, old/crashy in Apple's). It shells out to
  `build.py --only date:venue,...`; per-launch token guards the API. `TBTgen.command` launches it on a Mac.
- Fonts come from Troy's Keynote template: Trebuchet MS (body), Savoye LET (script titles),
  Brush Script MT (bonus labels). Savoye is Mac-only. Sizes were guessed without seeing Savoye rendered.
- Pending: font sizes/layout review on a Mac, packaging as a real Mac app, venue logos for all venues, real questions in the sheet.
- At-home video is BUILT: `video.py` (Pillow draws slides in the deck style, ffmpeg makes one clip per slide
  in parallel, then concat). `build.py --video SET_ID` / app Video tab. Countdown = 61 PNG frames of the logo
  filling, overlaid per question. Tested here (fallback fonts); not yet seen on a Mac with the real fonts.
- App tabs: Nights (set drop-down per night saves to Schedule), Sets (New/Edit set), Categories (create/edit,
  pick+order 5 questions), Questions (New/Edit, upload pictures/clips to assets/), Venues (add/edit, logo upload to assets/venues/),
  Video, Files, Settings (labelled form for the Settings tab, int range checks, add keys), Status.
  Writes go through `bank_write.py` (SheetWriter -> web app doPost actions upsert/replace; XlsxWriter for the
  .xlsx); EDITABLE tab/column whitelist is duplicated in bank_write.py and tbtgen_sheet.gs: keep them in sync.
  New IDs are assigned by the writer (Apps Script nextNumber_ / max+1 in xlsx). Tested via Playwright on the xlsx
  and the .gs logic against fake Apps Script services; not yet against the real deployed sheet.
- AI assistant (`ai.py`): ONLY on explicit clicks (user requirement: never automatic). Providers Anthropic
  (anthropic SDK 2.x, beta messages + server-side fallback "default", web_search_20260209, effort from Settings,
  pause_turn resume, JSON parsed from the reply) and Gemini (google-genai, GoogleSearch grounding; model must be
  chosen via List models). Settings keys ai_provider/ai_model/ai_effort/ai_web_search (hidden from the generic
  Settings form, edited in the AI card). API keys in tbtgen_config.json. Usage log ai_usage.jsonl (gitignored).
  Tested with stand-in providers (no real keys here) - real API calls not yet exercised.
- Difficulty: Questions.difficulty (easy|medium|hard; build.DIFFS/parse_diff), rated by hand or by the same
  AI tag call as generations ("Tag with AI"); set_mix includes a diff count; live sheet column M.
- Generations: Questions.generations and Venues.audience (comma lists; build.GENS / parse_gens normalises
  aliases). App: set_mix (per-set counts), audience_fit (flag audience gens < 25% of tagged questions),
  question filter, editor ticks. AI: tag_generations (effort low, no web), category_ideas (no questions),
  generate(..., generations). Live sheet got the two columns (Questions L, Venues I).
- Deck importer: `keynote_read.py` decodes Keynote IWA (snappy + generic protobuf walk: show object type 2 field 3 =
  slide nodes (type 4) -> slide (5); text storages type 2001 field 3; drawables 3000-3099 carry data ids matched to
  Data/*-<id>.ext) and .pptx; `import_decks.py` classifies slides (intro / Question N / answer), dedupes by
  normalised question+answer, writes imports/<run>/import.json + review.xlsx; apply_import() bulk-appends via the
  new "append" action (gs + bank_write) and remembers applied keys in applied.json. Tested on Troy's (trimmed)
  sample .key, a single-file .key built from it, and a generated .pptx (all 45 questions recovered). Keynote '09
  (index.apxl) path is untested.
  Decks are read in place, never copied: .key reads only Index/*.iwa (media sizes from the listing, bytes only when
  importing); .pptx is read with zipfile+lxml (not python-pptx, which loaded every video into RAM), pictures/clips
  named by zip CRC+size. 405 MB test deck: 22 MB peak memory.
  find_decks() reports iCloud placeholders (".Name.key.icloud", older macOS) as cloud_only with a WARNING.
- Video style parity idea (not done): one shared layout spec used by both the pptx builder and video.py. Data cached until
  "Reload data". `build.check_sets()` = per-set checks without a schedule.
- Future idea (not started): an AI voice host (TTS, possibly a licensed
  clone of Troy's voice; Claude-drafted banter with a sheet column to override; pronunciation column).
  Big caveat discussed with the user: publishing song/movie clips and web photos raises copyright issues.
- Slide notes: Questions.question_note (smaller italic under the question, on question + answer slides) and
  answer_note (italic, revealed in the same click as the answer). Live sheet columns N/O; `notes` stays host-only.
  Importer fills them from extra slide text (NOTE_SKIP filters structural labels).
- Text markup applies to ALL slide text (build.text markup=True by default; video Canvas.text = rich() with align/valign;
  script/brush fonts: colour only). App: md() in lists, plainTxt() in <option>s and dialog titles. File names use plain().
  Markup syntax (question/answer/notes/tiebreakers/titles/blurbs/venue/host/settings): *italic* (flips), **bold**, ***both***, [red]/[gold]..[/red|/gold|/].
  build.markup_runs/plain + text(markup=True); video Canvas.rich wraps mixed runs; app md() mirrors the regexes
  (keep in sync); AI prompts use plain (ai._p). Colours in build.MARK_COLORS. Importer does not capture formatting.
- Security: app checks Host header (127.0.0.1/localhost:port, anti DNS-rebinding) + per-launch token; import scan
  passes folders after "--"; text starting with "=" is written as text (gs toCell_ prefixes ', XlsxWriter data_type s).
  build.sheet_call always POSTs (key only in the body); reads are POST action "tables"; doGet refuses everything.
- Paths: sheet file cells go through build.asset()/asset_problem() (must resolve inside assets/, else check() errors);
  output names through build.safe_name() (deck stem from venue+host, video from set_id); app import runs via
  import_dir() (strict name regex). All subprocess calls use arg lists (no shell). review.xlsx "=" cells forced text.
- Tiebreakers are groups: Tiebreakers.tiebreaker_id (T###) rows; Sets.tiebreaker_id (written on every row of the set)
  picks one. load_bank: bank["tiebreakers"][gid], bank["set_tiebreaker"][set_id]; legacy set_id-keyed rows still work.
  App: /api/tiebreakers, editTiebreakers() (dialog 2, next T### client-side). Live sheet migrated (Sets F, Tiebreakers A).
- App tables: generic sortRows/pageRows/markSort + RENDER[id] (th data-tbl/data-sort, #pg-id pager, sort saved in
  localStorage). Questions fetched with limit=0 and paged client-side (50); Sets cards paged 10 with search/sort.
  cat_labels(): shared category titles get " · date" (last played, else date in notes, else ID); used in all pickers.
  Set editor hides categories picked in other slots. Header/favicon: /logo.png (brand_logo(), 128 px, no token).
- Importer subtext: keynote_read gives Slide.parts[(main, sub)] per text box from styles (Keynote storage field 5 para
  / field 8 char style tables; CharacterStyleProperties 2=italic 3=size; pptx a:rPr i/sz). Only a TRAILING italic/
  smaller run is sub (mid-sentence emphasis stays). Question box sub -> question_note; answer boxes kept whole.
- Script versioning: tbtgen_sheet.gs SCRIPT_VERSION (returned by "tables") vs build.SCRIPT_VERSION. Version = "YYYY-MM-DD HH:MM";
  run `python3 bump_script_version.py` after EVERY .gs change (stamps .gs first line, .gs SCRIPT_VERSION, build.py). Out-of-date script: terminal WARNING, red banner in the app, Status row, and save errors
  ("not editable"/"unknown action") get the redeploy hint.
- Pictures: build.slide_image() converts formats a .pptx can't hold (AVIF, WebP, HEIC...; pptx = JPEG/PNG/GIF/BMP/TIFF)
  once into build/img-<hash>.png|jpg (Pillow, else sips on a Mac); picture()/fit_box()/video Canvas.picture use it;
  check() reports unreadable pictures via image_problem(). Importer CONVERT includes avif.
- Scores (replaces Troy's per-venue Numbers scoresheet; user shared one: Game/Season/Output/Demographics, best 12 of 13,
  tie = weighted -> total -> wins, team renames lost history there). Tabs Teams (TM####, per venue: same names at
  different venues are different teams; aliases = old names), Results (date, venue_id, team_id, players, round1-3,
  tiebreak, photo), Seasons (per venue). Venues: team_max/size_penalty/penalty_per (game|round). scores.py = engine.
  scorekeeper.py writes "<deck stem> - scorekeeper.html" with each night (offline, localStorage, phone layout); sends via
  gs submit_results with a PER-NIGHT token = HMAC-SHA256(resultsKey_, "venue|date") (gs nightToken_; build.RESULTS_KEY
  from "tables", never put in the page); submissions must be non-empty, team ids only of that venue, no team twice; fetch
  no-cors text/plain; fallback text/sms + results .json imported in the app. App Scores tab (/api/scores, /api/scores/
  night|team|season|photo|social). pregame.py: build.py --pregame VENUE / --pregame-all; Troy's two policy graphics in
  assets/brand/pregame/; winners_image() 1080px (TBT logo pasted with luminance mask, venue logo black cut away).
  Winners photos go to assets/winners/ (gitignored: photos of customers). Live sheet has the tabs (empty) + Seasons
  row wine_press 13 from 2026-09-23. Old Numbers history import: NOT done (cells are in IWA tiles; strings readable).
- Security audit 2026-12-02 (scores/scorekeeper/pregame/deletes): scorekeeper data JSON escapes < > & (page can run in the
  app origin via Files, whose URL holds the app token), referrer no-referrer on app + scorekeeper; deck index reads capped
  (MAX_INDEX, snappy declared length). Delete buttons (Sets: refused while scheduled; Files: moved to ~/.Trash, only inside out/).
- Set IDs = the Monday of the week (2026-12-07; -B/-C for more that week); app nextSetId()/setWeek() ("week of Mon, Dec 7");
  table_rows turns date-valued set_id cells into yyyy-mm-dd. Live sheet sets renamed 2026-W48-A -> 2026-11-23, W49-A -> 2026-11-30.
- Import tab REDESIGNED around decks -> sets (user: categories view was confusing): pick decks/folder, live list from
  DECK_DONE json lines (JOB["decks"]), then one card per deck (api_import_run -> deck_view via import_deck_view(): rounds,
  in-bank/new categories, tiebreakers, problems, same_set or proposed_set) and one Add (deck_sets, category_keys=[]).
  No category picking any more. Older notes:
- Import tab: names the scanned deck(s) + paths; one deck -> categories in game order (deck "lineup": round/first/last);
  a scan clears old results and a failed scan shows why (#imErr). find_decks accepts a .key package path itself.
  Import picks specific decks (Mac multi-file picker /api/pick-decks) or folders; textarea = one path per line. Decks already
  added are skipped: imports/added_decks.json keyed by keynote_read.fingerprint() (sha256 of index/slide data + media
  names/sizes(/CRCs) - edited -> rescanned, moved/renamed -> still skipped); written by apply_import; --again overrides.
  apply_import(deck_sets=[deck file paths]) recreates each deck's set (lineup -> round/slot by first question, bonus,
  tiebreakers parsed from "Tiebreaker" slides: "N.  question" + "Answer: x"), id = Monday of deck date (+-B..); identical set
  (same round/slot/category/bonus) reused; tiebreaker groups reused by normalised Q/A; history -> Schedule upsert + Usage set_id.
- Never commit generated decks (out/), cache (build/) or media (assets/media/).
- Soft delete: "deleted" column (Y) on Questions/Categories/Sets/Tiebreakers/Venues/Teams (build.DELETABLE); load_bank drops
  those rows, so the app/decks never see them; IDs never reused; clear the cell to undo. App: Delete… in editors -> /api/delete
  (refused while in use: question in a category, category in a set, set on the schedule, tiebreaker used by a set). Live sheet has the
  columns (after the (auto) ones); C0038-C0043 (duplicate imports) are marked deleted.
- Live sheet has a "Script" tab: tbtgen_sheet.gs one line per row in column A (written as plain strings), so the user can copy
  column A into Apps Script. After EVERY .gs change (and bump_script_version.py), rewrite that tab too.
- Remote access (remote.py): Cloudflare Tunnel (cloudflared on the Mac -> 127.0.0.1:8642) + Cloudflare Access. host_ok()
  accepts tbtgen_config.json remote.hostname only with a valid Cf-Access-Jwt-Assertion (RS256 checked with pow(), keys from
  <team>.cloudflareaccess.com/cdn-cgi/access/certs, aud + iss + exp). LOCAL_ONLY POSTs refused remotely; page gets REMOTE flag.
  Fixed port when remote; caffeinate -i -w on macOS. Tested with a local RSA key; real tunnel/Access NOT set up yet.
- Easy install (install.sh + "Install TBTgen.command"): brew python/ffmpeg/cloudflared, git clone to ~/TBTgen, pip --user, keys ->
  tbtgen_config.json, `sudo cloudflared service install <token>`, LaunchAgent com.triviabytroy.tbtgen (--no-browser --port 8642,
  TBTGEN_LOGIN_ITEM=1, KeepAlive on non-zero exit), Desktop TBTgen.webloc. Status "Update TBTgen" = /api/update: git fetch +
  merge --ff-only; exits 75 so launchd restarts it. TBTgen.command just opens the page if 8642 answers. Tested on James's Mac
  2026-12-17 (macOS 26, test label/port 8699): install, login item, update+restart all worked; Homebrew-install and cloudflared
  service steps not exercised (brew present, no tty). brew installs only missing formulae; PYTHONUNBUFFERED for the log.
- Website publishing (2026-12-17): gs publishSchedule_() POSTs {nights:[{date,start,end,venue,venue_id,host}]} (next 14 days from the
  calendar) to Settings.website_url + /api/schedule with Bearer Script Property TBTGEN_SITE_KEY, after syncScheduleDaily (throws if
  refused, so Google e-mails) and in the Sync now / toggle alerts. Site side (TriviaByTroy.com repo): functions/api/schedule.js
  (Pages Function, KV TBT_DATA, secret PUBLISH_KEY) + js/schedule.js (fills .week-grid/.event-cards/.venue-grid; static HTML is the
  fallback). Tested in Node + Playwright with fakes; not deployed.
- Venues learned from the calendar (2026-12-23): gs syncVenues_() (daily sync + Sync now) fills Venues website columns
  address/lat/lng/start_time/end_time/frequency/next_night from the last 120 / next 90 days (learnVenue_: Weekly, Every other X,
  Nth Xs, Last Xs, Occasional Xs from the latest 6 events), adds venues seen 3+ times with a night ahead (VENUE_SKIP: private/
  holiday/...), geocodes addresses with Maps.newGeocoder. override_start/end/frequency win. Live sheet Website tab F1 = active,
  non-deleted venues with a next_night (or no calendar_name) -> triviabytroy.com /api/schedule venues. Tested in Node with fakes.
- Upcoming Trivia Nights slide (game deck + pregame): build.upcoming_text() = typed Venues.upcoming_nights (override) else the next 3
  nights after the deck's date from Schedule + Venues.upcoming_dates (gs syncVenues_ writes the next 8 calendar dates within 150 days, text column;
  further than the 35-day sync window) minus cancelled, else usual night + "Next dates coming soon!".
- Sheet tidy-up (2026-12-23): syncVenues_ also overwrites Venues.night. Live sheet: columns the sync overwrites (night, start_time, end_time,
  frequency, next_night, upcoming_dates) are shaded grey, address/lat/lng (filled only when blank) light blue, with header cell notes; header
  text must stay as is (matched by name). Venues.region = town, used for the back-to-back-nights warning, not a copy of the address.
- Sheet tidy-up (2026-12-25): Venues columns regrouped (basics | scoring | website typed by hand | calendar-filled T:Y | deleted); warning-only
  protection on header rows, "(auto)" columns, the calendar-filled Venues columns and the Website tab (doesn't stop scripts). Sample data (set
  2026-11-23, C0001-C0010 except C0002/C0004 which set 2026-11-30 uses) marked deleted; Usage history added for the Sep 30, Nov 18, Dec 1 decks.
- 10-question categories: every slot holds 5, so the importer splits them into "X" + "X (Part 2)" in consecutive slots (both keep the bonus flag).
