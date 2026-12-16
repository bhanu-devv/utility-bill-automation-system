"""Audit synthetic utility billing periods and reconcile billed and meter usage."""
import argparse
import csv
from datetime import date, timedelta
from itertools import groupby
from pathlib import Path
from decimal import Decimal


def audit(bills, readings, tolerance):
    usage = {}
    for row in readings:
        key = (row["meter"], date.fromisoformat(row["day"]))
        if key in usage:
            raise ValueError(f"Duplicate daily reading: {key}")
        usage[key] = Decimal(row["kwh"])

    for meter, rows in groupby(sorted(bills, key=lambda r: (r["meter"], r["start"], r["end"])),
                               key=lambda r: r["meter"]):
        latest_end = None
        seen = set()
        for row in rows:
            start = date.fromisoformat(row["start"])
            end = date.fromisoformat(row["end"])
            if end <= start:
                yield meter, row["bill"], "invalid_period", f"{start} to {end}"
                continue
            period = (start, end)
            if period in seen:
                yield meter, row["bill"], "duplicate_period", f"{start} to {end}"
                continue
            seen.add(period)
            if latest_end is not None and start != latest_end:
                if start > latest_end:
                    yield meter, row["bill"], "gap", f"{(start - latest_end).days} day(s)"
                else:
                    overlap_days = (min(latest_end, end) - start).days
                    yield meter, row["bill"], "overlap", f"{overlap_days} day(s)"
            latest_end = max(latest_end or end, end)
            days = [start + timedelta(days=i) for i in range((end - start).days)]
            missing = sum((meter, day) not in usage for day in days)
            if missing:
                yield meter, row["bill"], "missing_meter_readings", f"{missing} day(s)"
                continue
            difference = Decimal(row["kwh"]) - sum(usage[meter, day] for day in days)
            if abs(difference) > tolerance:
                yield meter, row["bill"], "usage_variance", f"{difference} kWh"


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("bills", type=Path)
    parser.add_argument("readings", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("--tolerance-kwh", type=Decimal, default=Decimal("1"))
    args = parser.parse_args()
    if not args.tolerance_kwh.is_finite() or args.tolerance_kwh < 0:
        parser.error("tolerance must be a finite nonnegative number")
    with args.bills.open(newline="") as bills, args.readings.open(newline="") as readings:
        issues = list(audit(csv.DictReader(bills), csv.DictReader(readings), args.tolerance_kwh))
    with args.output.open("w", newline="") as output:
        writer = csv.writer(output)
        writer.writerow(["meter", "bill", "issue", "detail"])
        writer.writerows(issues)
    print(f"Wrote {len(issues)} exceptions to {args.output}")


if __name__ == "__main__":
    main()
