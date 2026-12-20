"""Parse a Kerki cup from BepInEx LiveLeaderboardLogger.log → JSON + (optional) xlsx write.

Usage:
    python parse_kerki_from_log.py 35
    python parse_kerki_from_log.py 35 --mappers 76561198125435428,76561198083300332
    python parse_kerki_from_log.py 35 --mappers 76561198050792757,76561198083300332 --write-xlsx
    python parse_kerki_from_log.py 35 --date 2026-05-10 --log "C:/path/to/LiveLeaderboardLogger.log"

Rules (kept aligned with project_kerki.md):
- Warmup: first played round on each of the 3 unique maps (3 warmup rounds).
- Aborted rounds (final LB has 0 finishers) are dropped.
- Points v1 (<= #40): 1=100, 2=80, 3=70, 4-5=60, 6-9=50, 10-16=40, 17-24=35, 25+=30, DNF=0
- Points v2 (#41-#45): 150 125 110 100 92 85 79 73 68 63 59 55 52 49 46 44 42 40 38 37 36 35, 22nd+=35, DNF=20
- Points v3 (>= #46): same top 22, 23rd+=20, DNF=1. The tail is the host's setting:
  TAIL_BY_CUP overrides it per cup (#48: 23rd+=30, DNF=0).
- Finalist threshold: 750 points through #40, 1000 from #41 (capped; see POINTS_V1/V2).
  Mappers excluded from championship contention
  (they take points off the pool by occupying slots).
- Winner = finalist who wins a round AS finalist. Up to 5. Order = round won asc.
  v2: crossing the threshold while finishing pos 1 wins that same round.
- --baseline: seed totals from the in-game board when /livelog started late (implies --no-warmup).
- Finalists section sorted by qualifying-round asc.
- Last-round-rule: if a player qualifies in the LAST scoring round, no finalist tag.
- Participation filter: must be rostered ≥6 scoring rounds AND have ≥1 finish.
"""
import argparse
import json
import os
import re
import shutil
import sys
from collections import defaultdict
from datetime import date as _date

# Windows consoles default to cp1252; player names are arbitrary Unicode.
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

# ── Config ─────────────────────────────────────────────────────────
DEFAULT_LOG = r"C:\Program Files (x86)\Steam\steamapps\common\Zeepkist\BepInEx\LiveLeaderboardLogger.log"
PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
MIN_ROUNDS_PLAYED = 6

# Per-cup points systems. v1 ran through Kerki #40; v2 starts at #41
# (confirmed by aizpun 2026-09-06, validated against the in-game board).
POINTS_V1 = {
    "name": "v1 (<= #40)",
    "threshold": 750,   # finalist at this total, then capped
    "dnf": 0,           # rostered but no finish
    "table": [(1, 1, 100), (2, 2, 80), (3, 3, 70), (4, 5, 60),
              (6, 9, 50), (10, 16, 40), (17, 24, 35), (25, 9999, 30)],
    "floor": 30,
    # v1 published data has flat 750s in the Points column, so v1 capped.
    # No board screenshot exists to say otherwise; leave it alone.
    "cap_at_threshold": True,
}
_V2_TOP = [150, 125, 110, 100, 92, 85, 79, 73, 68, 63, 59,
           55, 52, 49, 46, 44, 42, 40, 38, 37, 36, 35]
POINTS_V2 = {
    "name": "v2 (#41-#45)",
    "threshold": 1000,
    "dnf": 20,
    "table": [(i, i, pts) for i, pts in enumerate(_V2_TOP, start=1)],
    "floor": 35,        # 22nd finisher onward
    # v2 does NOT cap: the #42 final-round board shows Tommygaming on 1089 and
    # Victor on 1068, both still short of finalist because status flips only at
    # round change.
    "cap_at_threshold": False,
}

# v3 from #46: the top 22 are unchanged, the tail was cut. Nobody announced it;
# read off the in-game board during #46 and validated against it after rounds
# 1, 2, 6, 7 and 9. The Top->Out overlay still prints Points: 1000, Winners: 5.
POINTS_V3 = {
    "name": "v3 (>= #46)",
    "threshold": 1000,
    "dnf": 1,           # rostered but no finish
    "table": [(i, i, pts) for i, pts in enumerate(_V2_TOP, start=1)],
    "floor": 20,        # 23rd finisher onward
    "cap_at_threshold": False,
}

# The tail (23rd finisher onward, and no finish) is the HOST's setting, not a
# version: #46 paid 20 and 1, #47 paid 30 and 0 (host file), #48 paid 30 and 0.
# The top 22 never moved. POINTS_V3 carries #46's tail; a later livelog cup
# gets its own entry here once the tail has been read off the in-game board.
# #48: read off Maki's VOD (Noxitu, Hunter and Heart on 30 after round 1;
# aizpun confirmed 0 for no finish).
TAIL_BY_CUP = {
    48: (30, 0),
}

# Status changes at ROUND CHANGE, never mid-round (aizpun relaying Maki,
# 2026-10-05): "the round you cross the threshold you become a finalist. Then
# you need to start a new round and WIN to become a winner. You can't win
# before your status changes from points to finalist at round change."
# So a win ALWAYS needs a strictly earlier qualifying round. Not dated, not a
# v1/v2 difference - it is how the tracker has always worked.
def points_system_for(kerki_id):
    if kerki_id < 41:
        return POINTS_V1
    if kerki_id < 46:
        return POINTS_V2
    if kerki_id in TAIL_BY_CUP:
        floor, dnf = TAIL_BY_CUP[kerki_id]
        return dict(POINTS_V3, floor=floor, dnf=dnf,
                    name=f"v3 top 22, host tail {floor}/{dnf} (#{kerki_id})")
    return POINTS_V3

def points_for_pos(pos, system):
    for lo, hi, pts in system["table"]:
        if lo <= pos <= hi:
            return pts
    return system["floor"]

def strip_tag(name):
    """'[CSC] Shadynook' -> 'Shadynook' (in-game clan tag prefix)."""
    return re.sub(r"^\[[^\]]*\]\s*", "", name or "").strip()

# ── Steam ID registry ──────────────────────────────────────────────
# ONE registry for all Zeepkist comps (aizpun 2026-09-21: "zeepkist players
# are zeepkist players"). Kerki reads the shared master and never keeps its
# own copy. Steam ID is the source of truth; the in-game name is not, because
# players rename mid-cup (Sterben -> tatari_lover2008 during #42 walked off
# with a win as a phantom player until this check existed).
PLAYERS_MASTER = os.path.normpath(
    os.path.join(PROJECT_DIR, '..', 'zeepkist cotd elo', 'players.json'))

# Steam IDs where the ID does NOT identify the person, so resolution is wrong.
# Brothers sharing accounts/machines: whoever set the in-game name is the best
# signal we have, and we genuinely cannot know which of them raced. Keep the
# observed name. Confirmed by aizpun 2026-09-21.
IDENTITY_EXCEPTIONS = {
    '76561199498272376': 'Butter/Pants are brothers and share accounts',
    '76561199529259554': 'Butter/Pants are brothers and share accounts',
}


def load_registry(path=PLAYERS_MASTER):
    """{sid: (canonical, {aliases lowercased})} from the shared players.json.

    Returns ({}, []) when the file is missing so a cup can still be parsed;
    mirrors new_cup.py's skip-with-a-banner behaviour rather than hard failing.
    Second element is the list of sid collisions found, for reporting."""
    if not os.path.exists(path):
        return {}, []
    try:
        with open(path, encoding='utf-8') as f:
            data = json.load(f)
    except (OSError, json.JSONDecodeError) as e:
        print(f"  WARN: could not read {path}: {e}", file=sys.stderr)
        return {}, []

    # Which canonicals appear as somebody else's alias? Those lose a tiebreak.
    aliased = set()
    for canon, rec in data.items():
        for a in (rec.get('aliases') or []):
            if a != canon:
                aliased.add(a.lower())

    by_sid = {}
    for canon, rec in data.items():
        sid = rec.get('steam_id')
        if sid:
            by_sid.setdefault(str(sid), []).append(canon)

    registry, collisions = {}, []
    for sid, canons in by_sid.items():
        if len(canons) > 1:
            collisions.append((sid, sorted(canons)))
            # Prefer an untagged name, then one nobody lists as an alias, then
            # most aliases, then alphabetical. Untagged first matters: the master
            # holds entries like '[BORK] Valco' beside 'Valco' for one sid, and
            # the bare name is the real canonical.
            canons = sorted(canons, key=lambda c: (
                c.startswith('['), c.lower() in aliased,
                -len(data[c].get('aliases') or []), c.lower()))
        # Every name bound to this sid, across ALL its duplicate entries. A name
        # already in here is legitimate and must never be "corrected" (that is
        # what tried to rewrite Aurum -> [ARL]Aurum and Fly8oy -> FlyBoy).
        names = set()
        for c in canons:
            for n in [c] + list(data[c].get('aliases') or []):
                names.add(n.lower())
                names.add(strip_tag(n).lower())
        # The canonical SPELLINGS for this sid, as opposed to its aliases. A
        # name in here is a real identity and is never rewritten (the master
        # holds both 'Fly8oy' and 'FlyBoy' for one sid; picking between them is
        # not this script's call). A name that is merely an alias, like
        # 'tatari_lover2008', IS rewritten to the canonical.
        spellings = {strip_tag(c).lower(): strip_tag(c) for c in canons}
        registry[sid] = (canons[0], names, spellings)
    return registry, collisions


def resolve_roster(roster, roster_names, registry, apply_fix=True):
    """Rewrite roster names to the registry's canonical, keyed on Steam ID.

    Deliberately conservative: a name already bound to this sid (as a canonical
    or an alias, with or without a clan tag) is left alone. Only a name the
    registry does not associate with this sid at all gets substituted, which is
    exactly the rename case ('tatari_lover2008' belongs to nobody) and the
    identity-theft case (Butter playing as 'Pants', a name owned by another sid).

    Returns (substitutions, unknown_sids, exceptions)."""
    subs, unknown, exempt = [], [], []
    # Which names belong to some OTHER sid? Used to flag the stolen-name case.
    owner = {}
    for sid, (canon, names, _spellings) in registry.items():
        for n in names:
            owner.setdefault(n, sid)
    for sid, seen in sorted(roster_names.items()):
        if sid in IDENTITY_EXCEPTIONS:
            exempt.append((sid, sorted(seen), IDENTITY_EXCEPTIONS[sid]))
            continue
        entry = registry.get(sid)
        if entry is None:
            unknown.append((sid, sorted(seen)))
            continue
        canon, known, spellings = entry
        # Judge the name that will actually be written, i.e. the last one seen.
        shown = roster.get(sid, '')
        key = strip_tag(shown).lower()
        if key in spellings:
            # A real identity for this sid. Only tidy the tag and the spelling.
            if apply_fix:
                roster[sid] = spellings[key]
            continue
        target = strip_tag(canon)
        stolen = sorted({owner[k] for k in (shown.lower(), key)
                         if owner.get(k) and owner[k] != sid})
        subs.append((sid, sorted(seen), target, stolen))
        if apply_fix:
            roster[sid] = target
    return subs, unknown, exempt


def report_identity(subs, unknown, exempt, collisions, registry_loaded, apply_fix):
    """Print the Steam ID resolution report. Never raises."""
    if not registry_loaded:
        print(f"\n  !! STEAM ID CHECK SKIPPED — no registry at {PLAYERS_MASTER}")
        print("     Names go in as the log saw them; a rename would create a phantom player.")
        return
    if subs:
        verb = "resolved" if apply_fix else "NOT resolved (--accept-names)"
        print(f"\n  Steam ID {verb}: {len(subs)}")
        for sid, seen, canon, stolen in subs:
            print(f"    {sid}  saw {', '.join(repr(n) for n in seen)}  ->  {canon!r}")
            if stolen:
                print(f"      !! that name belongs to {', '.join(stolen)} — "
                      f"without this fix two players would merge")
    else:
        print("\n  Steam ID check: every name matches the registry")
    if exempt:
        print(f"  Identity exceptions, name kept as logged ({len(exempt)}):")
        for sid, seen, why in exempt:
            print(f"    {sid}  {', '.join(repr(n) for n in seen)}  ({why})")
    if unknown:
        print(f"  Not in the registry ({len(unknown)}) — add them so future renames resolve:")
        for sid, seen in unknown:
            print(f"    {sid}  {', '.join(repr(n) for n in seen)}")

# Tab + column for a given kerki id
# Tab "Kerki 31-35" → col_offsets [1,7,13,19,25] for kerkis 31,32,33,34,35
# Tab "Kerki 36-40" → col_offsets [1,7,13,19,25] for 36,37,38,39,40
def xlsx_target(kerki_id):
    if 1 <= kerki_id <= 5:    return ("Kerki Comp Results.xlsx", "Kerki 1-5", kerki_id - 1)
    if 6 <= kerki_id <= 10:   return ("Kerki Comp Results.xlsx", "Kerki 6-10", kerki_id - 6)
    if 11 <= kerki_id <= 15:  return ("Kerki Comp Results.xlsx", "Kerki 11-15", kerki_id - 11)
    if 16 <= kerki_id <= 20:  return ("Kerki Comp Results 16-30.xlsx", "Kerki 16-20", kerki_id - 16)
    if 21 <= kerki_id <= 25:  return ("Kerki Comp Results 16-30.xlsx", "Kerki 21-25", kerki_id - 21)
    if 26 <= kerki_id <= 30:  return ("Kerki Comp Results 16-30.xlsx", "Kerki 26-30", kerki_id - 26)
    # 31+ block — extend tab list as new ones are created
    if 31 <= kerki_id <= 35:  return ("Kerki Comp Results 31+.xlsx", "Kerki 31-35", kerki_id - 31)
    if 36 <= kerki_id <= 40:  return ("Kerki Comp Results 31+.xlsx", "Kerki 36-40", kerki_id - 36)
    if 41 <= kerki_id <= 45:  return ("Kerki Comp Results 31+.xlsx", "Kerki 41-45", kerki_id - 41)
    if 46 <= kerki_id <= 50:  return ("Kerki Comp Results 31+.xlsx", "Kerki 46-50", kerki_id - 46)
    raise ValueError(f"No xlsx mapping for Kerki #{kerki_id} — add a row to xlsx_target()")

OFFSETS = [1, 7, 13, 19, 25]  # 5 kerkis per tab, 6 cols each (3 data + 3 spacer)

# ── Log parsing ────────────────────────────────────────────────────
def _close_lb(rnd, lb):
    """Final leaderboard for a round, or [] if the round was aborted.

    A round that reached ROUND_ENDED is real: its post-end reset to count=0 is
    already ignored, so the best board stands. A round that never ended and whose
    LAST board was the engine resetting to zero is a restart/skip - the non-empty
    board it briefly showed is the PREVIOUS round's, still on screen because the
    reset had not landed yet. Counting it scores that round twice.
    Seen in #44 r5: ROUND_ENDED|4, then ROUND_STARTED|5 0.4s later carrying r4's
    29-entry board, reset to 0 nine seconds in, then r6."""
    if not rnd.get("ended") and rnd.get("ended_empty"):
        return []
    return lb


def parse_log(log_path, target_kerki, restrict_date=None, extra_maps=(), drop_maps=(),
              skip_rounds=(), drop_results=()):
    """Return (kerki_rounds, roster, logged_nums) for the given kerki id.
    `restrict_date`: 'YYYY-MM-DD' or None. If None, takes latest session containing the kerki.
    `extra_maps`: extra map-name substrings to match rounds whose in-game name
    lacks the 'Kerki #N' tag (mappers don't always tag them).
    `logged_nums`: {session: set(round nums seen via ROUND_STARTED)} — used to
    detect rounds that happened before the mod hooked.
    `roster_names`: {sid: set(names)} — every name a sid wore, so a mid-cup
    rename is visible instead of silently overwriting the earlier name."""
    map_marker = f"Kerki #{target_kerki}"
    extra_maps = [m.lower() for m in extra_maps if m]
    drop_maps = [m.lower() for m in drop_maps if m]
    skip_rounds = set(skip_rounds or ())
    drop_results = set(drop_results or ())
    roster = {}        # sid -> name (latest seen)
    roster_names = {}  # sid -> {every name this sid wore} (catches mid-cup renames)
    rounds = []
    logged_nums = {}   # session -> set of round nums with a ROUND_STARTED line
    result_sids = {}   # (session, round num) -> {sid} seen in RESULT lines
    current_round = None
    current_lb = None
    current_session = 0
    session_active = False

    with open(log_path, encoding="utf-8") as f:
        for line in f:
            m = re.match(r"^([\d\-T:.]+) \[LiveLeaderboardLogger\] (.+)$", line.rstrip("\n"))
            if not m:
                continue
            ts, evt = m.group(1), m.group(2)
            if restrict_date and not ts.startswith(restrict_date):
                continue
            parts = evt.split("|")
            kind = parts[0]

            if kind == "SESSION_START":
                current_session += 1
                session_active = True
                if current_round is not None:
                    current_round["last_lb"] = _close_lb(current_round, current_lb)
                    rounds.append(current_round)
                    current_round = None
                    current_lb = None
            elif kind == "SESSION_END":
                if current_round is not None:
                    current_round["last_lb"] = _close_lb(current_round, current_lb)
                    rounds.append(current_round)
                    current_round = None
                    current_lb = None
                session_active = False
            elif not session_active:
                continue
            elif kind == "RESULT":
                # RESULT|<round>|<sid>|<name>|time=?|finished=?|dnf=?|pos=?
                # The trailing fields are unresolved reflection and stay unusable,
                # but the line is ROUND-TAGGED and its sid is reliable. That is the
                # only signal for a player who joined mid-round: ROSTER is a dump
                # taken at round start, so a mid-round joiner who then DNFs is
                # invisible until the next round and silently loses a DNF credit.
                # Confirmed #44: the in-game board gave Sterben 787 and FINSTER83
                # 413 against our 767/393, exactly one DNF each, and both have
                # RESULT|8 lines in the round their ROSTER entry misses.
                # ...and only while the round is still live. After ROUND_ENDED the
                # mod keeps tagging with the stale round number, so a player who
                # joins during the break gets RESULT lines for a round they never
                # raced. Same guard LEADERBOARD already uses. Confirmed #44:
                # Redstony joined 5s after ROUND_ENDED|7 and the board gives him
                # 750, not the 770 that crediting r7 would produce.
                if current_round is None or current_round.get("ended"):
                    pass
                elif len(parts) >= 4 and parts[1].isdigit():
                    rnum = int(parts[1])
                    rsid, rname = parts[2], parts[3]
                    result_sids.setdefault((current_session, rnum), set()).add(rsid)
                    roster.setdefault(rsid, rname)
                    roster_names.setdefault(rsid, set()).add(rname)
            elif kind == "ROSTER":
                sid, name = parts[1], parts[2]
                roster[sid] = name
                roster_names.setdefault(sid, set()).add(name)
                if current_round is not None:
                    current_round["roster"].add(sid)
            elif kind == "ROUND_STARTED":
                if current_round is not None:
                    current_round["last_lb"] = _close_lb(current_round, current_lb)
                    rounds.append(current_round)
                rmap = parts[3] if len(parts) > 3 else ""
                current_round = {
                    "num": int(parts[1]), "hash": parts[2], "map": rmap,
                    "session": current_session, "last_lb": None, "ended": False,
                    "roster": set(), "ts": ts,
                }
                logged_nums.setdefault(current_session, set()).add(int(parts[1]))
                current_lb = None
            elif kind == "ROUND_ENDED":
                if current_round is not None:
                    current_round["ended"] = True
            elif kind == "LEADERBOARD":
                if current_round is None or current_round.get("ended"):
                    continue
                payload = parts[3] if len(parts) > 3 else ""
                entries = []
                if payload:
                    for tok in payload.split(","):
                        p = tok.split(":")
                        if len(p) >= 3:
                            entries.append({"pos": int(p[0]), "sid": p[1], "time": p[2]})
                current_round["ended_empty"] = not entries
                if current_lb is None or len(entries) >= len(current_lb):
                    current_lb = entries

    if current_round is not None:
        current_round["last_lb"] = _close_lb(current_round, current_lb)
        rounds.append(current_round)

    for r in rounds:
        extra = result_sids.get((r["session"], r["num"]))
        if extra:
            r["roster"] |= extra

    # --drop-results removes one player's time from one round's final board and
    # moves everyone below up a place. For a finisher who left right at the end
    # of a round: the game scored the round without them, but they are still on
    # the last board this log saw before ROUND_ENDED. #46 r30: Quickracer10 was
    # raw pos 1 at ROUND_ENDED here and gone 0.7s later (he quit on purpose);
    # the game gave the round, and the third win, to RoundNzt. The player stays
    # on the round roster.
    for r in rounds:
        gone = {sid for num, sid in drop_results if num == r["num"]}
        if gone and r["last_lb"]:
            kept = [e for e in sorted(r["last_lb"], key=lambda x: x["pos"])
                    if e["sid"] not in gone]
            if len(kept) == len(r["last_lb"]):
                print(f"  WARN: --drop-results matched nobody in round {r['num']}: {sorted(gone)}",
                      file=sys.stderr)
            for i, e in enumerate(kept):
                e["pos"] = i
            r["last_lb"] = kept

    def is_kerki(r):
        ml = r["map"].lower()
        # --exclude-maps wins over every other match: a tagged map can still be
        # one the tournament did not score. #45 opened with a 10-minute round on
        # "Kerki #45 - Timed Variety P", a separate hash and a separate map from
        # the "Timed Variety" that ran the other 19 rounds.
        if any(x in ml for x in drop_maps):
            return False
        # --skip-rounds drops a round by its in-game number even when the map is
        # right. A tournament restarted after a false start replays the same map,
        # so the map name cannot distinguish the discarded rounds. #45 r7 and r8
        # were played and then thrown away while Maki got the multipath logic to
        # fire; the board proves it, their points are absent from every total.
        if r["num"] in skip_rounds:
            return False
        if map_marker in r["map"]:
            return True
        return any(x in ml for x in extra_maps)

    kerki_rounds = [r for r in rounds if is_kerki(r)]
    return kerki_rounds, roster, logged_nums, roster_names

# ── Standings computation ──────────────────────────────────────────
def resolve_baseline(baseline, roster, roster_names=None):
    """Map a {name_or_sid: points} baseline onto roster sids.
    Names are matched with clan tags stripped, case-insensitive.

    Indexes EVERY name a sid wore (`roster_names`) rather than just the
    display name, so a baseline transcribed from the in-game board still
    matches after Steam ID resolution has renamed someone. Without this,
    re-running #41 fails on 'Jake', 'AndMe18' and 'Eclipse135', which the
    registry has since rewritten to JakeAdjacent, AndMe and Azalea.

    Returns (sid -> points). Raises ValueError listing unmatched names."""
    by_name = {}
    for sid, names in (roster_names or {}).items():
        for n in names:
            by_name.setdefault(strip_tag(n).lower(), sid)
    for sid, name in roster.items():
        by_name.setdefault(strip_tag(name).lower(), sid)
    out, missing = {}, []
    for key, pts in baseline.items():
        if key.startswith("_"):
            continue  # metadata keys
        if key in roster:
            out[key] = int(pts)
            continue
        sid = by_name.get(strip_tag(key).lower())
        if sid is None:
            missing.append(key)
        else:
            out[sid] = int(pts)
    if missing:
        raise ValueError(f"baseline names not found in roster: {missing}")
    return out


def compute_standings(kerki_rounds, roster, mapper_sids, system, skip_warmup=True,
                      discovered_off_log=(), baseline=None):
    """`system`: POINTS_V1 / POINTS_V2. `baseline`: sid -> championship points
    already earned before the first logged round (in-game board transcription,
    used when /livelog started late). Baseline players count as having played
    enough rounds (they were on the board)."""
    threshold = system["threshold"]
    baseline = baseline or {}
    played = [r for r in kerki_rounds if r["last_lb"] and len(r["last_lb"]) > 0]

    # Map rotation: order maps appeared
    seen_maps = set()
    rotation = []
    for r in played:
        if r["map"] not in seen_maps:
            seen_maps.add(r["map"])
            rotation.append(r["map"])
    if len(rotation) != 3:
        print(f"  WARN: expected 3 unique maps, found {len(rotation)}: {rotation}", file=sys.stderr)

    # Warmup = first played round on each of the 3 unique maps.
    # Skipped entirely when the mod was started AFTER all discoveries
    # (--no-warmup), or per-map via `discovered_off_log`: maps whose discovery
    # happened before logging started — their first LOGGED round is a real
    # scoring round, so no warmup skip for them.
    disc_off = [m.lower() for m in discovered_off_log if m]
    warmup_keys = set()
    if skip_warmup:
        seen = set()
        for r in played:
            if r["map"] not in seen:
                seen.add(r["map"])
                if not any(x in r["map"].lower() for x in disc_off):
                    warmup_keys.add((r["session"], r["num"]))
            if len(seen) == 3:
                break

    scoring_rounds = [r for r in played if (r["session"], r["num"]) not in warmup_keys]

    points = defaultdict(int)
    qualified_round = {}
    won_in_round = {}
    winners_in_order = []
    all_participants = set()
    rounds_played_by = defaultdict(int)
    finishes_by = defaultdict(int)
    mapper_points = defaultdict(int)

    # Seed from the pre-log board. Nuisance points stay off-pool; anyone
    # already at/over the threshold is a finalist before the first logged round.
    for sid, pts in baseline.items():
        all_participants.add(sid)
        if sid in mapper_sids:
            mapper_points[sid] += pts
        elif pts >= threshold:
            points[sid] = threshold if system.get("cap_at_threshold") else pts
            qualified_round[sid] = 0
        else:
            points[sid] = pts

    def add_points(sid, pts, s_idx):
        if sid in mapper_sids:
            mapper_points[sid] += pts
            return
        # Points are NOT capped at the threshold. The in-game board shows real
        # running totals above it (#42 final round: Tommygaming 1089, Victor
        # 1068, neither a finalist yet because status only flips at round
        # change). Capping made every last-round qualifier a flat 1000.
        if system.get("cap_at_threshold") and sid in qualified_round:
            return
        points[sid] += pts
        if sid not in qualified_round and points[sid] >= threshold:
            qualified_round[sid] = s_idx
            if system.get("cap_at_threshold"):
                points[sid] = threshold

    for s_idx, r in enumerate(scoring_rounds, start=1):
        for sid in r["roster"]:
            rounds_played_by[sid] += 1
        lb = sorted(r["last_lb"], key=lambda x: x["pos"])
        for entry in lb:
            sid = entry["sid"]
            all_participants.add(sid)
            finishes_by[sid] += 1

        # ── Points (raw rank) ──────────────────────────────────────
        # Nuisance players' points go off-pool (mapper_points, uncapped).
        # Championship players accumulate at their RAW rank until the threshold.
        finished = set()
        for rank0, entry in enumerate(lb):
            sid = entry["sid"]
            finished.add(sid)
            add_points(sid, points_for_pos(rank0 + 1, system), s_idx)
        # DNF: rostered for the round but not on its leaderboard (v2 = 20 pts).
        if system["dnf"]:
            for sid in r["roster"]:
                if sid not in finished:
                    all_participants.add(sid)
                    add_points(sid, system["dnf"], s_idx)

        # ── Round winner (W determination) ─────────────────────────
        # Raw pos-1, but skip the round's own-map mapper if applicable.
        # NOTE: own-map-mapper-skip not implemented (would need per-map mapper config).
        # All nuisance/mapper wins block the round (no W produced).
        # v1: must already be a finalist from an earlier round.
        # v2: qualifying in this very round while at pos 1 also counts.
        round_winner = lb[0]["sid"] if lb else None
        if round_winner and round_winner not in mapper_sids and round_winner in qualified_round:
            # Strictly earlier: status flips to finalist only at round change.
            if qualified_round[round_winner] < s_idx and round_winner not in won_in_round:
                won_in_round[round_winner] = s_idx
                winners_in_order.append(round_winner)

    last_round_idx = len(scoring_rounds)
    finalists_valid = {sid: q for sid, q in qualified_round.items() if q < last_round_idx}
    winners_final = [sid for sid in winners_in_order if sid in finalists_valid][:5]
    winner_set = set(winners_final)

    def name_of(sid):
        return roster.get(sid, f"<{sid}>")

    def qualifies(sid):
        enough_rounds = rounds_played_by[sid] >= MIN_ROUNDS_PLAYED or sid in baseline
        finished_once = finishes_by[sid] >= 1 or baseline.get(sid, 0) > 0
        return enough_rounds and finished_once

    # Build winners detail (winner is raw pos 1 of the won round)
    winners_out = []
    for i, sid in enumerate(winners_final, 1):
        won_idx = won_in_round[sid]
        won_round = scoring_rounds[won_idx - 1]
        lb = sorted(won_round["last_lb"], key=lambda x: x["pos"])
        winner_entry = next((e for e in lb if e["sid"] == sid), None)
        winners_out.append({
            "rank": i, "sid": sid, "name": name_of(sid),
            "won_scoring_round": won_idx,
            "qualified_scoring_round": qualified_round[sid],
            "map": won_round["map"],
            "time": winner_entry["time"] if winner_entry else "?",
        })

    finalists_only = sorted(
        (sid for sid in finalists_valid if sid not in winner_set),
        key=lambda s: finalists_valid[s],
    )
    finalists_out = [
        {"rank": i, "sid": sid, "name": name_of(sid),
         "qualified_scoring_round": finalists_valid[sid]}
        for i, sid in enumerate(finalists_only, 1)
    ]

    # Others
    rest = []
    excluded = []
    for sid in all_participants:
        if sid in winner_set or sid in finalists_valid:
            continue
        if sid in mapper_sids:
            continue
        if not qualifies(sid):
            excluded.append(sid)
            continue
        rest.append((sid, points[sid]))
    rest.sort(key=lambda x: (-x[1], name_of(x[0]).lower()))
    others_out = [
        {"rank": i, "sid": sid, "name": name_of(sid), "points": pts,
         "rounds_played": rounds_played_by[sid], "finishes": finishes_by[sid]}
        for i, (sid, pts) in enumerate(rest, 1)
    ]

    # Nuisance — mappers + playtesters listed if they participated
    nuisance_out = []
    for sid in sorted(mapper_sids, key=lambda s: -mapper_points[s]):
        if sid in all_participants or rounds_played_by[sid] > 0:
            nuisance_out.append({
                "sid": sid, "name": name_of(sid), "points": mapper_points[sid],
                "rounds_played": rounds_played_by[sid], "finishes": finishes_by[sid],
            })

    excluded_out = [
        {"sid": sid, "name": name_of(sid), "points": points[sid],
         "rounds_played": rounds_played_by[sid], "finishes": finishes_by[sid]}
        for sid in sorted(excluded, key=lambda s: -rounds_played_by[s])
    ]

    return {
        "rotation": rotation,
        "warmup_round_keys": sorted(warmup_keys),
        "scoring_rounds_count": len(scoring_rounds),
        "winners": winners_out,
        "finalists": finalists_out,
        "others": others_out,
        "nuisance": nuisance_out,
        "excluded": excluded_out,
    }

# ── xlsx writer ─────────────────────────────────────────────────────
def write_to_xlsx(kerki_id, standings, header_text, project_dir=PROJECT_DIR, dry_run=False,
                  cup_date=None):
    from openpyxl import load_workbook
    fname, sheet, idx = xlsx_target(kerki_id)
    col = OFFSETS[idx]
    name_col, points_col = col + 1, col + 2

    path = os.path.join(project_dir, fname)
    if not dry_run:
        backup = path + ".bak"
        shutil.copy(path, backup)
        print(f"  Backup: {backup}")

    wb = load_workbook(path)
    if sheet not in wb.sheetnames:
        wb.create_sheet(sheet)
    ws = wb[sheet]

    # Clear cols col..points_col rows 1-60
    for r in range(1, 60):
        for c in (col, name_col, points_col):
            ws.cell(row=r, column=c).value = None

    # Date the CUP, not the day we happen to run this. Re-parsing an old cup
    # used to silently stamp today's date, and a wrong date here has already
    # crashed the cross-comp refresh once (K40 entered M/D/YY). Always D/M/YY.
    d = _date.fromisoformat(cup_date) if cup_date else _date.today()
    date_str = f"{d.day}/{d.month}/{d.year % 100}"

    ws.cell(row=1, column=col).value = date_str
    ws.cell(row=2, column=col).value = header_text
    ws.cell(row=3, column=col).value = "Placement"
    ws.cell(row=3, column=name_col).value = "Name"
    ws.cell(row=3, column=points_col).value = "Points"

    row = 4
    ws.cell(row=row, column=col).value = "Winners"; row += 1
    for w in standings["winners"]:
        ws.cell(row=row, column=col).value = w["rank"]
        ws.cell(row=row, column=name_col).value = w["name"]
        row += 1

    if standings["finalists"]:
        ws.cell(row=row, column=col).value = "Finalists"; row += 1
        for f in standings["finalists"]:
            ws.cell(row=row, column=col).value = f["rank"]
            ws.cell(row=row, column=name_col).value = f["name"]
            row += 1

    if standings["others"]:
        ws.cell(row=row, column=col).value = "Other"; row += 1
        for o in standings["others"]:
            ws.cell(row=row, column=col).value = o["rank"]
            ws.cell(row=row, column=name_col).value = o["name"]
            ws.cell(row=row, column=points_col).value = o["points"]
            row += 1

    if standings["nuisance"]:
        ws.cell(row=row, column=col).value = "Nuisance"; row += 1
        for i, n in enumerate(standings["nuisance"], 1):
            ws.cell(row=row, column=col).value = i
            ws.cell(row=row, column=name_col).value = n["name"]
            ws.cell(row=row, column=points_col).value = n["points"]
            row += 1

    if not dry_run:
        wb.save(path)
        print(f"  Wrote {fname} sheet '{sheet}' col {col}")

# ── CLI ─────────────────────────────────────────────────────────────
def main():
    p = argparse.ArgumentParser()
    p.add_argument("kerki", type=int, help="Kerki number, e.g. 35")
    p.add_argument("--log", default=DEFAULT_LOG, help="Path to LiveLeaderboardLogger.log")
    p.add_argument("--date", default=None, help="Restrict to YYYY-MM-DD (default: any date)")
    p.add_argument("--mappers", default="",
                   help="Comma-separated steamIDs of championship-excluded players (mappers + playtesters)")
    p.add_argument("--header", default=None,
                   help="R2 cell content. Default: 'Kerki Comp #N - Maps by ?, ?, ?'")
    p.add_argument("--write-xlsx", action="store_true", help="Write to the xlsx (creates .bak first)")
    p.add_argument("--no-warmup", action="store_true",
                   help="No discovery/warmup rounds in the log (mod started AFTER discovery). "
                        "Scores every round; without this the first appearance of each map is treated as warmup.")
    p.add_argument("--maps", default="",
                   help="Comma-separated extra map-name substrings for rounds whose in-game "
                        "name lacks the 'Kerki #N' tag (mappers don't always tag).")
    p.add_argument("--exclude-maps", default="",
                   help="Comma-separated map-name substrings to DROP even though they carry "
                        "the 'Kerki #N' tag (a broken or test map that the tournament did not score).")
    p.add_argument("--skip-rounds", default="",
                   help="Comma-separated in-game round numbers to DROP (a false start the "
                        "tournament replayed; the map name cannot distinguish them).")
    p.add_argument("--drop-results", default="",
                   help="Comma-separated <round>:<steamid> pairs. Removes that player's time "
                        "from that round's final board (a finisher who left right at round end, "
                        "whom the game scored the round without).")
    p.add_argument("--accept-names", action="store_true",
                   help="Trust the in-game names and skip Steam ID resolution. "
                        "Only for when the shared registry is known to be wrong.")
    p.add_argument("--baseline", default=None,
                   help="JSON {name_or_sid: points} transcribed from the in-game Championship "
                        "Leaderboard at the moment /livelog started (mod hooked mid-cup). "
                        "Seeds championship totals; implies --no-warmup.")
    p.add_argument("--discovered", default="",
                   help="Comma-separated map-name substrings whose DISCOVERY happened before "
                        "logging started — their first logged round is scored, not warmup. "
                        "Required when the log is missing early rounds (ask aizpun which maps "
                        "were already discovered). Pass --discovered none if no discovery was missed.")
    args = p.parse_args()

    mapper_sids = set(s.strip() for s in args.mappers.split(",") if s.strip())
    extra_maps = [s.strip() for s in args.maps.split(",") if s.strip()]
    discovered = [s.strip() for s in args.discovered.split(",") if s.strip()]
    discovered_ack = [d for d in discovered if d.lower() != "none"]

    system = points_system_for(args.kerki)
    if args.baseline:
        args.no_warmup = True  # every logged round is a scoring round

    print(f"== Kerki #{args.kerki} ==")
    print(f"  points system: {system['name']}  threshold={system['threshold']}  dnf={system['dnf']}")
    print(f"  log: {args.log}")
    print(f"  date filter: {args.date or '(any)'}")
    print(f"  mappers (exc.): {sorted(mapper_sids) or '(none)'}")
    if extra_maps:
        print(f"  extra map matchers: {extra_maps}")

    drop_maps = [x.strip() for x in args.exclude_maps.split(",") if x.strip()]
    if drop_maps:
        print(f"  excluded map matchers: {drop_maps}")
    skip_rounds = {int(x) for x in args.skip_rounds.replace(" ", "").split(",") if x}
    if skip_rounds:
        print(f"  skipped round numbers: {sorted(skip_rounds)}")
    drop_results = set()
    for tok in args.drop_results.replace(" ", "").split(","):
        if tok:
            rnum, _, dsid = tok.partition(":")
            drop_results.add((int(rnum), dsid))
    if drop_results:
        print(f"  dropped results (round, sid): {sorted(drop_results)}")
    kerki_rounds, roster, logged_nums, roster_names = parse_log(
        args.log, args.kerki, restrict_date=args.date, extra_maps=extra_maps,
        drop_maps=drop_maps, skip_rounds=skip_rounds, drop_results=drop_results)
    if not kerki_rounds:
        print(f"  ERROR: no rounds tagged 'Kerki #{args.kerki}' found", file=sys.stderr)
        sys.exit(1)
    print(f"  kerki rounds parsed: {len(kerki_rounds)}")
    print(f"  roster size: {len(roster)}")

    # Steam ID is the source of truth for who a player is — resolve before
    # anything downstream (baseline matching, standings, xlsx) sees a name.
    registry, collisions = load_registry()
    subs, unknown, exempt = resolve_roster(roster, roster_names, registry,
                                           apply_fix=not args.accept_names)
    report_identity(subs, unknown, exempt, collisions, registry,
                    not args.accept_names)

    # Detect rounds that ran before the mod hooked: round numbers below the
    # first kerki round with no ROUND_STARTED line in the same session.
    # If any are missing we can't know which map discoveries happened off-log,
    # so require an explicit answer instead of guessing (per aizpun 2026-07-05).
    if not args.no_warmup:
        sessions = {r["session"] for r in kerki_rounds}
        missing = {}
        for s in sessions:
            first_num = min(r["num"] for r in kerki_rounds if r["session"] == s)
            seen = logged_nums.get(s, set())
            gap = [n for n in range(1, first_num) if n not in seen]
            if gap:
                missing[s] = gap
        if missing and not discovered:
            print(f"\n  ERROR: rounds missing before the first kerki round "
                  f"(per session: {missing}).", file=sys.stderr)
            print("  The mod hooked mid-cup — some discovery rounds may be off-log.",
                  file=sys.stderr)
            print("  ASK AIZPUN which maps had already had their discovery round, then re-run",
                  file=sys.stderr)
            print("  with:  --discovered \"<map name>[,<map name>]\"   (or --discovered none)",
                  file=sys.stderr)
            sys.exit(2)
        if discovered_ack:
            print(f"  discovery off-log for: {discovered_ack} (their first logged round is scored)")

    baseline = None
    if args.baseline:
        with open(args.baseline, encoding="utf-8") as f:
            raw = json.load(f)
        try:
            baseline = resolve_baseline(raw, roster, roster_names)
        except ValueError as e:
            print(f"  ERROR: {e}", file=sys.stderr)
            sys.exit(3)
        print(f"  baseline: {len(baseline)} players seeded from {args.baseline}")

    standings = compute_standings(kerki_rounds, roster, mapper_sids, system,
                                  skip_warmup=not args.no_warmup,
                                  discovered_off_log=discovered_ack,
                                  baseline=baseline)
    standings["points_system"] = system["name"]
    if args.no_warmup:
        print("  warmup: DISABLED (--no-warmup) — all rounds scored")
    print(f"\n  rotation: {[m.replace(f'Kerki #{args.kerki} - ','') for m in standings['rotation']]}")
    print(f"  scoring rounds: {standings['scoring_rounds_count']}")

    print(f"\nWinners ({len(standings['winners'])}):")
    for w in standings["winners"]:
        m = w["map"].replace(f"Kerki #{args.kerki} - ", "")
        print(f"  {w['rank']}. {w['name']:25s}  S{w['won_scoring_round']} {m}  {w['time']}  (qualified S{w['qualified_scoring_round']})")

    print(f"\nFinalists ({len(standings['finalists'])}):")
    for f in standings["finalists"]:
        print(f"  {f['rank']}. {f['name']:25s}  qualified S{f['qualified_scoring_round']}")

    print(f"\nOthers ({len(standings['others'])}):")
    for o in standings["others"]:
        print(f"  {o['rank']:2d}. {o['name']:25s} {o['points']:>4} pts  ({o['rounds_played']}r/{o['finishes']}f)")

    print(f"\nNuisance ({len(standings['nuisance'])}):")
    for n in standings["nuisance"]:
        print(f"   - {n['name']:25s} {n['points']} pts  ({n['rounds_played']}r/{n['finishes']}f)")

    if standings["excluded"]:
        print(f"\nExcluded — <{MIN_ROUNDS_PLAYED}r or 0f ({len(standings['excluded'])}):")
        for e in standings["excluded"]:
            print(f"   - {e['name']:25s} pts={e['points']:>4}  rounds={e['rounds_played']}  finishes={e['finishes']}")

    out_path = os.path.join(PROJECT_DIR, f"kerki_{args.kerki}.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump({"kerki": args.kerki, "header": args.header, **standings}, f, indent=2, ensure_ascii=False)
    print(f"\nJSON: {out_path}")

    if args.write_xlsx:
        header = args.header or f"Kerki Comp #{args.kerki} - Maps by ?, ?, ?"
        print(f"\nWriting xlsx (header='{header}'):")
        write_to_xlsx(args.kerki, standings, header, cup_date=args.date)
        print(f"  Done. Now run: python build_kerki.py")

if __name__ == "__main__":
    main()
