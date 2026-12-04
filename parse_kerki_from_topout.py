"""Read a Kerki cup from the host's Top->Out results file -> JSON + (optional) xlsx write.

Usage:
    python parse_kerki_from_topout.py 47 --file logs/kerki_47_topoutresults.json --date 2026-12-04
    python parse_kerki_from_topout.py 47 --file ... --date ... --header "Kerki Comp #47 - Maps by A, B, C" --write-xlsx

The file is `topoutresults_bckp.json` from the HOST's
%APPDATA%/Zeepkist/Mods/TopOutTournament/ (only the host has it, and the mod
overwrites it at the host's next topout). It is the game's own record, so this
reads the result instead of rebuilding it the way parse_kerki_from_log.py does.
Use this when there is no livelog. First used for #47.

What the file means (checked on #47):
- pointsTotal is the in-game board. gainedPoints is NOT reliable: the two
  disagree whenever the game scored a round without a player whose time is
  still in the round record (#47 round 2, RoundNzt: "gained 110", total
  unchanged, everyone below paid one place higher). Never sum gainedPoints
  for a championship player.
- A finalist's pointsTotal is threshold + that round's gain, a winner's is
  threshold + 1. Neither is a running total, so they carry no points here,
  same as every other cup.
- winnerPosition is -1 until the player wins, then the 0-based winner slot.
- Once a player is in the file they are in every later round, present or not.

Rules (same as parse_kerki_from_log.py):
- Winners in winner-slot order. Finalists by the round they qualified in.
- Last-round rule: qualifying in the LAST round gives no finalist tag.
- Participation filter: in the file for >= 6 rounds AND >= 1 finish.
- Nuisance points are off-pool: the sum of their raw-place gainedPoints.
"""
import argparse
import json
import os
import sys

from parse_kerki_from_log import (MIN_ROUNDS_PLAYED, PROJECT_DIR, load_registry,
                                  report_identity, resolve_roster, write_to_xlsx)

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def finished(p):
    return not isinstance(p["time"], str)   # DNF is the string "NaN"


def read_topout(path):
    with open(path, encoding="utf-8-sig") as f:
        data = json.load(f)
    rounds = sorted(data["rounds"], key=lambda r: r["roundNumber"])
    return data["settings"], rounds


def compute_standings(rounds, roster):
    """`roster`: sid -> name, already resolved against the registry."""
    last_idx = len(rounds) - 1
    final = {}            # sid -> that player's row in the last round they appear in
    qualified = {}        # sid -> (round index first flagged finalist, pointsTotal then)
    rounds_in = {}
    finishes = {}
    nuisance = set()
    nuisance_pts = {}
    for i, r in enumerate(rounds):
        for p in r["playerResults"]:
            sid = str(p["steamID"])
            final[sid] = p
            rounds_in[sid] = rounds_in.get(sid, 0) + 1
            if finished(p):
                finishes[sid] = finishes.get(sid, 0) + 1
            if p.get("nuisance"):
                nuisance.add(sid)
                nuisance_pts[sid] = nuisance_pts.get(sid, 0) + p["gainedPoints"]
            # A winner's finalist flag drops again, so the first flag is the
            # qualifying round for winners and finalists alike.
            if p.get("finalist") and sid not in qualified:
                qualified[sid] = (i, p["pointsTotal"])

    def name_of(sid):
        return roster.get(sid, f"<{sid}>")

    def won_round(sid):
        for i, r in enumerate(rounds):
            for p in r["playerResults"]:
                if str(p["steamID"]) == sid and p.get("winnerPosition", -1) >= 0:
                    return i, r, p
        return None, None, None

    winner_sids = sorted((sid for sid, p in final.items() if p.get("winnerPosition", -1) >= 0),
                         key=lambda s: final[s]["winnerPosition"])
    winners_out = []
    for rank, sid in enumerate(winner_sids, 1):
        i, r, p = won_round(sid)
        winners_out.append({
            "rank": rank, "sid": sid, "name": name_of(sid),
            "won_scoring_round": i + 1,
            "qualified_scoring_round": qualified[sid][0] + 1 if sid in qualified else None,
            "map": r["level"]["Name"],
            "time": f"{p['time']:.3f}" if finished(p) else "?",
        })
    winner_set = set(winner_sids)

    finalist_sids = sorted(
        (sid for sid, p in final.items()
         if p.get("finalist") and sid not in winner_set and sid not in nuisance
         and qualified[sid][0] < last_idx),
        key=lambda s: (qualified[s][0], -qualified[s][1]))
    finalists_out = [
        {"rank": i, "sid": sid, "name": name_of(sid),
         "qualified_scoring_round": qualified[sid][0] + 1}
        for i, sid in enumerate(finalist_sids, 1)
    ]
    finalist_set = set(finalist_sids)

    rest, excluded = [], []
    for sid, p in final.items():
        if sid in winner_set or sid in finalist_set or sid in nuisance:
            continue
        if rounds_in[sid] >= MIN_ROUNDS_PLAYED and finishes.get(sid, 0) >= 1:
            rest.append((sid, p["pointsTotal"]))
        else:
            excluded.append(sid)
    rest.sort(key=lambda x: (-x[1], name_of(x[0]).lower()))
    others_out = [
        {"rank": i, "sid": sid, "name": name_of(sid), "points": pts,
         "rounds_played": rounds_in[sid], "finishes": finishes.get(sid, 0)}
        for i, (sid, pts) in enumerate(rest, 1)
    ]
    nuisance_out = [
        {"sid": sid, "name": name_of(sid), "points": nuisance_pts[sid],
         "rounds_played": rounds_in[sid], "finishes": finishes.get(sid, 0)}
        for sid in sorted(nuisance, key=lambda s: -nuisance_pts[s])
    ]
    excluded_out = [
        {"sid": sid, "name": name_of(sid), "points": final[sid]["pointsTotal"],
         "rounds_played": rounds_in[sid], "finishes": finishes.get(sid, 0)}
        for sid in sorted(excluded, key=lambda s: -rounds_in[s])
    ]

    rotation = []
    for r in rounds:
        if r["level"]["Name"] not in rotation:
            rotation.append(r["level"]["Name"])

    return {
        "rotation": rotation,
        "warmup_round_keys": [],
        "scoring_rounds_count": len(rounds),
        "winners": winners_out,
        "finalists": finalists_out,
        "others": others_out,
        "nuisance": nuisance_out,
        "excluded": excluded_out,
    }


def main():
    p = argparse.ArgumentParser()
    p.add_argument("kerki", type=int, help="Kerki number, e.g. 47")
    p.add_argument("--file", required=True, help="Path to the host's topoutresults(_bckp).json")
    p.add_argument("--date", default=None, help="Cup date YYYY-MM-DD (written to the xlsx)")
    p.add_argument("--header", default=None,
                   help="R2 cell content. Default: 'Kerki Comp #N - Maps by ?, ?, ?'")
    p.add_argument("--write-xlsx", action="store_true", help="Write to the xlsx (creates .bak first)")
    p.add_argument("--accept-names", action="store_true",
                   help="Trust the in-game names and skip Steam ID resolution.")
    args = p.parse_args()

    settings, rounds = read_topout(args.file)
    print(f"== Kerki #{args.kerki} (Top->Out results file) ==")
    print(f"  file: {args.file}")
    print(f"  settings: threshold={settings.get('threshold')}  winners={settings.get('winners')}")
    print(f"  rounds: {len(rounds)}")

    # Steam ID is the source of truth for who a player is. Same resolution as
    # the log parser: last name seen is the one judged.
    roster, roster_names = {}, {}
    for r in rounds:
        for pr in r["playerResults"]:
            if pr["username"]:
                sid = str(pr["steamID"])
                roster[sid] = pr["username"]
                roster_names.setdefault(sid, set()).add(pr["username"])
    print(f"  players: {len(roster)}")
    registry, collisions = load_registry()
    subs, unknown, exempt = resolve_roster(roster, roster_names, registry,
                                           apply_fix=not args.accept_names)
    report_identity(subs, unknown, exempt, collisions, registry, not args.accept_names)

    standings = compute_standings(rounds, roster)
    standings["points_system"] = "read from the Top->Out results file"
    tag = f"Kerki #{args.kerki} - "
    print(f"\n  rotation: {[m.replace(tag, '') for m in standings['rotation']]}")
    print(f"  scoring rounds: {standings['scoring_rounds_count']}")

    print(f"\nWinners ({len(standings['winners'])}):")
    for w in standings["winners"]:
        print(f"  {w['rank']}. {w['name']:25s}  S{w['won_scoring_round']} "
              f"{w['map'].replace(tag, '')}  {w['time']}  (qualified S{w['qualified_scoring_round']})")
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
        json.dump({"kerki": args.kerki, "header": args.header, **standings}, f,
                  indent=2, ensure_ascii=False)
    print(f"\nJSON: {out_path}")

    if args.write_xlsx:
        header = args.header or f"Kerki Comp #{args.kerki} - Maps by ?, ?, ?"
        print(f"\nWriting xlsx (header='{header}'):")
        write_to_xlsx(args.kerki, standings, header, cup_date=args.date)
        print("  Done. Now run: python build_kerki.py")


if __name__ == "__main__":
    main()
