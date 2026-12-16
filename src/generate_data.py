"""Generate the synthetic data for the fabrication crew KPI project.

Run:  python src/generate_data.py --seed 42

Everything here is SYNTHETIC. It is not data from any company.
Output (all CSV):
  data/teams.csv, data/norms.csv, data/weekly_log.csv      <- "dirty" files, like a real export
  data/clean_reference/weekly_log_clean.csv                <- the true, clean version (answer key)
  data/clean_reference/injected_issues.csv                 <- which dirty rows were injected, and why
"""
import argparse
import csv
import random
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FIRST_MONDAY = date(2025, 12, 29)  # Monday of ISO week 1 of 2026
N_WEEKS = 26                       # ISO week 1..26 (29 Dec 2025 - 28 Jun 2026)
HOURS_PER_DAY = 8                  # [FACT] Indonesian labour rules
OT_LIMIT_PER_PERSON = 18           # [FACT] max overtime hours per person per week

# Holidays that fall on weekdays, from the 2026 SKB 3 Menteri (national holiday + cuti bersama).
# Source: setneg.go.id article on SKB No. 1497/2025. Idulfitri and Iduladha dates are set by
# the Minister of Religious Affairs, so check them again if the decree is amended.
HOLIDAYS = {
    date(2026, 1, 1), date(2026, 1, 16), date(2026, 2, 16), date(2026, 2, 17),
    date(2026, 3, 18), date(2026, 3, 19), date(2026, 3, 20), date(2026, 3, 23),
    date(2026, 3, 24), date(2026, 4, 3), date(2026, 5, 1), date(2026, 5, 14),
    date(2026, 5, 15), date(2026, 5, 27), date(2026, 5, 28), date(2026, 6, 1),
    date(2026, 6, 16),
}

# team_id, discipline, supervisor (fictional), headcount, unit
TEAMS = [
    ("PIPE-1", "PIPE", "Supervisor A", 12, "DI"),
    ("PIPE-2", "PIPE", "Supervisor B", 10, "DI"),
    ("STR-1", "STRUCTURAL", "Supervisor C", 14, "TON"),
    ("STR-2", "STRUCTURAL", "Supervisor D", 11, "TON"),
    ("PNT-1", "PAINTING", "Supervisor E", 8, "M2"),
    ("PNT-2", "PAINTING", "Supervisor F", 9, "M2"),
]

# Norm = person-hours needed for 1 unit of output. All three are [ASSUMPTION].
# Change them HERE only (one place), then re-run the generator.
NORMS = {
    "PIPE": ("DI", 0.74,
             "ASSUMPTION. 32.5 DI per welder per day = midpoint of 25-40 (FACT, EPCLand). "
             "Assume 3 people per welder (welder + fitter + helper): 3 x 8 / 32.5 = 0.74 person-hours per DI"),
    "STRUCTURAL": ("TON", 30.0,
                   "ASSUMPTION. One fixed number; public norms vary a lot with complexity"),
    "PAINTING": ("M2", 0.45,
                 "ASSUMPTION. One fixed number for blasting + painting"),
}

# Per-crew behaviour. All [ASSUMPTION]. eff = how fast the crew works when not doing rework,
# rework = normal share of hours spent on rework, ot = normal overtime share of regular hours.
CREW = {
    "PIPE-1": dict(eff=1.03, rework=0.035, ot=0.12),
    "PIPE-2": dict(eff=1.05, rework=0.030, ot=0.08),
    "STR-1": dict(eff=1.04, rework=0.035, ot=0.10),
    "STR-2": dict(eff=1.05, rework=0.035, ot=0.09),
    "PNT-1": dict(eff=1.04, rework=0.060, ot=0.06),
    "PNT-2": dict(eff=1.06, rework=0.045, ot=0.07),
}
PIPE1_BUSY_WEEKS = set(range(8, 13)) | set(range(20, 25))  # planted pattern: heavy overtime
STR2_DECLINE_FROM = 10                                    # planted pattern: PF falls after this week

REASONS = ["WELD_REPAIR", "DIMENSION", "COATING_DEFECT", "DRAWING_REV", "MATERIAL"]
REASON_WEIGHTS = {
    "PIPE": [60, 15, 0, 10, 15],
    "STRUCTURAL": [25, 40, 0, 20, 15],
    "PAINTING": [0, 10, 75, 5, 10],
}

COLUMNS = ["record_id", "week_start", "team_id", "working_days", "planned_hours", "regular_hours",
           "overtime_hours", "planned_output", "output_qty", "rework_hours", "rework_reason"]


def working_days(monday):
    """Weekdays of this week that are not a holiday."""
    days = [monday + timedelta(days=i) for i in range(5)]
    return sum(1 for d in days if d not in HOLIDAYS)


def build_true_rows(rng):
    """One clean row per crew per week."""
    rows = []
    for week in range(1, N_WEEKS + 1):
        monday = FIRST_MONDAY + timedelta(weeks=week - 1)
        days = working_days(monday)
        for team_id, discipline, _, headcount, _ in TEAMS:
            p = CREW[team_id]
            norm = NORMS[discipline][1]
            planned_hours = headcount * days * HOURS_PER_DAY
            regular = planned_hours * (1 - rng.uniform(0.02, 0.06))  # absence 2-6%

            ot_rate = max(0.0, p["ot"] + rng.gauss(0, 0.02))
            rework_rate = p["rework"] + rng.gauss(0, 0.007)
            eff = p["eff"] + rng.gauss(0, 0.025)
            weights = list(REASON_WEIGHTS[discipline])

            if team_id == "PIPE-1":
                if week in PIPE1_BUSY_WEEKS:
                    ot_rate = max(0.0, 0.25 + rng.gauss(0, 0.02))
                rework_rate += 0.12 * (ot_rate - p["ot"])  # more overtime -> more rework
            if team_id == "STR-2" and week > STR2_DECLINE_FROM:
                t = week - STR2_DECLINE_FROM
                rework_rate += 0.006 * t   # more drawing revisions -> more rework
                eff -= 0.002 * t           # and the crew slows down
                weights[3] = 20 + 12 * t   # DRAWING_REV becomes the main reason
            rework_rate = max(0.01, rework_rate)

            overtime = regular * ot_rate
            actual = regular + overtime
            rework = actual * rework_rate
            output = (actual - rework) * eff / norm  # only non-rework hours produce output
            planned_output = headcount * 40 / norm    # plan assumes a normal 5-day week, PF = 1.0

            rows.append(dict(
                week_start=monday.isoformat(), team_id=team_id, working_days=days,
                planned_hours=round(planned_hours, 1), regular_hours=round(regular, 1),
                overtime_hours=round(overtime, 1), planned_output=round(planned_output, 1),
                output_qty=round(output, 1), rework_hours=round(rework, 1),
                rework_reason=rng.choices(REASONS, weights)[0], headcount=headcount))
    for i, row in enumerate(rows, start=1):
        row["record_id"] = f"R{i:04d}"
    return rows


def fmt(row, column):
    return str(row[column])


def inject_dirt(rng, true_rows):
    """Copy the true rows as text, then break a few of them on purpose (about 3-4%)."""
    raw = [{c: fmt(r, c) for c in COLUMNS} for r in true_rows]
    issues, used = [], set()

    def pick(condition=lambda i: True):
        i = rng.choice([i for i in range(len(raw)) if i not in used and condition(i)])
        used.add(i)
        return i

    i = pick(); raw[i]["team_id"] = raw[i]["team_id"].lower()
    issues.append((raw[i]["record_id"], "team_id written in lower case"))
    i = pick(); raw[i]["team_id"] = raw[i]["team_id"].replace("-", " ") + " "
    issues.append((raw[i]["record_id"], "team_id with space instead of hyphen and trailing space"))
    i = pick(); raw[i]["output_qty"] = raw[i]["output_qty"].replace(".", ",")
    issues.append((raw[i]["record_id"], "output_qty stored as text with decimal comma"))
    i = pick(); raw[i]["regular_hours"] = raw[i]["regular_hours"].replace(".", ",")
    issues.append((raw[i]["record_id"], "regular_hours stored as text with decimal comma"))
    i = pick(); raw[i]["output_qty"] = ""
    issues.append((raw[i]["record_id"], "output_qty empty (true value only in clean_reference)"))
    # Overtime typed 10x too big (decimal slip). Pick a row where the slip breaks the 18 h limit.
    i = pick(lambda k: true_rows[k]["overtime_hours"] * 10 > true_rows[k]["headcount"] * OT_LIMIT_PER_PERSON
              and true_rows[k]["overtime_hours"] <= true_rows[k]["headcount"] * OT_LIMIT_PER_PERSON)
    raw[i]["overtime_hours"] = str(round(true_rows[i]["overtime_hours"] * 10, 1))
    issues.append((raw[i]["record_id"], "overtime_hours 10x too big (decimal slip), above 18 h per person"))
    # Exact duplicate of a row that was not touched above.
    i = pick(); copy = dict(raw[i])
    raw.insert(rng.randint(i + 1, len(raw)), copy)
    issues.append((copy["record_id"], "exact duplicate row"))
    return raw, issues


def write_csv(path, columns, rows):
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns, lineterminator="\n")
        writer.writeheader()
        writer.writerows(rows)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--seed", type=int, default=42)
    args = parser.parse_args()
    rng = random.Random(args.seed)

    true_rows = build_true_rows(rng)
    raw_rows, issues = inject_dirt(rng, true_rows)

    data = ROOT / "data"
    write_csv(data / "teams.csv", ["team_id", "discipline", "supervisor", "headcount", "unit"],
              [dict(team_id=t, discipline=d, supervisor=s, headcount=h, unit=u) for t, d, s, h, u in TEAMS])
    write_csv(data / "norms.csv", ["discipline", "unit", "norm_hours_per_unit", "source_note"],
              [dict(discipline=d, unit=u, norm_hours_per_unit=n, source_note=note) for d, (u, n, note) in NORMS.items()])
    write_csv(data / "weekly_log.csv", COLUMNS, raw_rows)
    ref = data / "clean_reference"
    clean = []
    for r in true_rows:
        row = {c: r[c] for c in COLUMNS}
        row["ot_fixed"] = r["record_id"] in {i for i, why in issues if "decimal slip" in why}
        clean.append(row)
    write_csv(ref / "weekly_log_clean.csv", COLUMNS + ["ot_fixed"], clean)
    write_csv(ref / "injected_issues.csv", ["record_id", "issue"], [dict(record_id=i, issue=w) for i, w in issues])
    print(f"seed {args.seed}: {len(true_rows)} clean rows, {len(raw_rows)} raw rows, {len(issues)} injected issues")


if __name__ == "__main__":
    main()
