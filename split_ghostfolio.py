#!/usr/bin/env python3
"""
Splits a Ghostfolio import JSON into chunks of N activities.
Usage: python3 split_ghostfolio.py [input.json] [--chunk-size 25]
"""
import json
import argparse
from pathlib import Path

parser = argparse.ArgumentParser()
parser.add_argument("input", nargs="?", default="ghostfolio_import.json")
parser.add_argument("--chunk-size", "-n", type=int, default=25)
args = parser.parse_args()

data = json.loads(Path(args.input).read_text(encoding="utf-8"))
activities = data["activities"]
meta = data.get("meta", {})
total = len(activities)
chunk = args.chunk_size
parts = (total + chunk - 1) // chunk

stem = Path(args.input).stem
out_dir = Path(args.input).parent

print(f"Total activities: {total}  →  {parts} files of max {chunk}")

for i in range(parts):
    batch = activities[i * chunk : (i + 1) * chunk]
    out = {"meta": meta, "activities": batch}
    out_path = out_dir / f"{stem}_part{i+1:03d}.json"
    out_path.write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"  {out_path.name}  ({len(batch)} activities)")

print("Done.")
