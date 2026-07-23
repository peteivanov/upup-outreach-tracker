#!/usr/bin/env python3
"""Build the public tracker seed from the SERP workbook without changing CRM state."""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import load_workbook


def normalise_domain(value: str | None) -> str:
    raw = (value or "").strip().lower()
    if not raw:
        return ""
    if "://" not in raw:
        raw = "https://" + raw
    host = urlparse(raw).hostname or ""
    return host.removeprefix("www.")


def stable_id(domain: str) -> str:
    return "serp-" + re.sub(r"[^a-z0-9]+", "-", domain).strip("-")


def compact_number(value: object) -> str:
    try:
        number = float(value or 0)
    except (TypeError, ValueError):
        return ""
    if number >= 1_000_000:
        return f"{number / 1_000_000:.1f}M".replace(".0M", "M")
    if number >= 1_000:
        return f"{number / 1_000:.1f}K".replace(".0K", "K")
    return f"{number:,.0f}"


def clean(value: object) -> object:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", type=Path)
    parser.add_argument("tracker_snapshot", type=Path)
    parser.add_argument("output", type=Path)
    parser.add_argument("seed_payload", type=Path)
    args = parser.parse_args()

    current = json.loads(args.tracker_snapshot.read_text())
    current_by_domain = {
        normalise_domain(row.get("name")): row
        for row in current
        if normalise_domain(row.get("name"))
    }

    # Keep the live CRM rows as the base. Notes are deliberately not committed.
    targets: list[dict[str, object]] = []
    target_by_id: dict[str, dict[str, object]] = {}
    for row in current:
        target = {
            "id": row["id"],
            "section": row.get("section") or "t3",
            "name": row.get("name") or "",
            "owner": row.get("owner") or "",
            "traffic": row.get("traffic") or "",
            "done": bool(row.get("done")),
            "stage": row.get("stage") or "To message",
            "sort": row.get("sort") or 0,
            "is_custom": bool(row.get("is_custom")),
            "source": "Affiliate Partner CRM",
        }
        targets.append(target)
        target_by_id[target["id"]] = target

    tier_to_section = {
        "Very High": "t1",
        "High": "t2",
        "Medium": "t3",
        "Low": "t3",
    }
    max_sort = {
        section: max(
            [int(t.get("sort") or 0) for t in targets if t["section"] == section] or [0]
        )
        for section in ("net", "t1", "t2", "t3")
    }

    wb = load_workbook(args.workbook, read_only=True, data_only=True)
    ws = wb["Prospect Ranking"]
    rows = ws.iter_rows(values_only=True)
    headers = None
    prospects: list[dict[str, object]] = []
    new_rows: list[dict[str, object]] = []

    for row in rows:
        if row and row[0] == "Rank":
            headers = [str(value or "").strip() for value in row]
            continue
        if headers is None or not row or not row[1]:
            continue
        record = {headers[i]: clean(row[i]) for i in range(min(len(headers), len(row)))}
        domain = normalise_domain(str(record["Domain"]))
        if not domain:
            continue
        existing = current_by_domain.get(domain)
        section = tier_to_section.get(str(record["Potential Tier"]), "t3")
        keywords = [
            item.strip()
            for item in str(record.get("Keywords Covered") or "").split(",")
            if item.strip()
        ]
        metadata = {
            "potential": record.get("Potential Tier") or "",
            "coverage": int(record.get("Keyword Coverage") or 0),
            "coverage_pct": float(record.get("Coverage %") or 0),
            "organic_keywords": int(record.get("Organic KWs") or 0),
            "nonorganic_keywords": int(record.get("Non-organic-only KWs") or 0),
            "serp_listings": int(record.get("Total SERP Listings") or 0),
            "best_rank": int(record.get("Best Rank") or 0),
            "avg_best_rank": round(float(record.get("Avg Best Rank") or 0), 1),
            "top_10_keywords": int(record.get("Top-10 KWs") or 0),
            "dr": int(record.get("Max DR") or 0),
            "ahrefs_traffic": int(record.get("Max Ahrefs Traffic") or 0),
            "publisher_type": record.get("Publisher Type") or "",
            "source_owner": record.get("Parent / Owner") or "",
            "contact": record.get("Affiliate Contact") or "",
            "nbl_tier": record.get("Existing NBL Tier") or "",
            "existing_research": record.get("Existing Research?") or "",
            "keywords": keywords,
            "ranking_url": record.get("Best Ranking URL") or "",
            "research_notes": record.get("Last Contact / Notes") or "",
            "source": "Ahrefs SERP landscape · 23 Jul 2026",
            "source_rank": int(record.get("Rank") or 0),
        }

        if existing:
            target = target_by_id[existing["id"]]
            target.update(metadata)
            # Enrich display fields only when the CRM did not already have them.
            if not target.get("owner"):
                target["owner"] = metadata["source_owner"] or metadata["publisher_type"]
            if not target.get("traffic"):
                target["traffic"] = compact_number(metadata["ahrefs_traffic"])
            prospects.append(target)
            continue

        max_sort[section] += 1
        target = {
            "id": stable_id(domain),
            "section": section,
            "name": domain,
            "owner": metadata["source_owner"] or metadata["publisher_type"],
            "traffic": compact_number(metadata["ahrefs_traffic"]),
            "done": False,
            "stage": "To message",
            "sort": max_sort[section],
            "is_custom": False,
            **metadata,
        }
        targets.append(target)
        target_by_id[target["id"]] = target
        prospects.append(target)
        new_rows.append(
            {
                "id": target["id"],
                "section": target["section"],
                "name": target["name"],
                "owner": target["owner"],
                "traffic": target["traffic"],
                "done": False,
                "stage": "To message",
                "notes": "",
                "sort": target["sort"],
                "is_custom": False,
            }
        )

    targets.sort(key=lambda item: (("net", "t1", "t2", "t3").index(item["section"]), item["sort"]))
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(targets, indent=2, ensure_ascii=False) + "\n")
    args.seed_payload.write_text(json.dumps(new_rows, indent=2, ensure_ascii=False) + "\n")

    print(
        json.dumps(
            {
                "existing_tracker_rows": len(current),
                "workbook_prospects": len(prospects),
                "matched_existing": len(prospects) - len(new_rows),
                "new_rows": len(new_rows),
                "combined_targets": len(targets),
                "contacted_preserved": sum(
                    1 for row in current if row.get("stage") not in ("", None, "To message")
                ),
            }
        )
    )


if __name__ == "__main__":
    main()
