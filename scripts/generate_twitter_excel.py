#!/usr/bin/env python3
"""
Generate an Excel workbook containing one row per congressional term for every
legislator in this repository who has an official Twitter account.
"""
from __future__ import annotations

import argparse
import datetime as dt
from collections import OrderedDict
from pathlib import Path
from typing import Any, Dict, Iterable, List, MutableMapping, Optional

import yaml

try:
    from openpyxl import Workbook
except ImportError as exc:  # pragma: no cover - hard failure makes intent obvious
    raise SystemExit(
        "openpyxl is required to write .xlsx files. Install it with "
        "`pip install openpyxl` and re-run this script."
    ) from exc


DATA_FILES = ("legislators-current.yaml", "legislators-historical.yaml")
SOCIAL_FILE = "legislators-social-media.yaml"
FIRST_CONGRESS_YEAR = 1789


COLUMN_ORDER = [
    "full_name",
    "official_full_name",
    "first_name",
    "last_name",
    "suffix",
    "bioguide_id",
    "govtrack_id",
    "thomas_id",
    "fec_ids",
    "twitter_handle",
    "twitter_id",
    "facebook",
    "instagram",
    "youtube",
    "congress",
    "chamber",
    "term_type",
    "party",
    "party_normalized",
    "state",
    "district",
    "senate_class",
    "state_rank",
    "term_start",
    "term_end",
    "url",
    "phone",
    "office",
    "address",
    "contact_form",
    "fax",
    "birthday",
    "gender",
]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Generate an Excel file with one row per congressional term for"
            " every legislator who has an official Twitter account."
        )
    )
    parser.add_argument(
        "--data-dir",
        type=Path,
        default=Path("."),
        help="Directory containing the YAML source files (default: current directory).",
    )
    parser.add_argument(
        "--output",
        "-o",
        type=Path,
        default=Path("twitter_congress_terms.xlsx"),
        help="Where to write the Excel workbook (default: twitter_congress_terms.xlsx).",
    )
    return parser.parse_args()


def load_yaml(path: Path) -> Any:
    with path.open("r", encoding="utf-8") as handle:
        data = yaml.safe_load(handle)
    return data or []


def build_social_index(records: Iterable[MutableMapping[str, Any]]) -> Dict[str, Dict[str, Dict[str, Any]]]:
    index: Dict[str, Dict[str, Dict[str, Any]]] = {}
    for entry in records:
        ids = entry.get("id") or {}
        social = entry.get("social") or {}
        if not social.get("twitter"):
            continue
        for key, raw_val in ids.items():
            values = raw_val if isinstance(raw_val, list) else [raw_val]
            for value in values:
                if value in (None, ""):
                    continue
                index.setdefault(key, {})[str(value)] = social
    return index


def lookup_social(legislator_ids: MutableMapping[str, Any], social_index: Dict[str, Dict[str, Dict[str, Any]]]) -> Optional[Dict[str, Any]]:
    for key, raw_val in (legislator_ids or {}).items():
        values = raw_val if isinstance(raw_val, list) else [raw_val]
        for value in values:
            match = social_index.get(key, {}).get(str(value))
            if match:
                return match
    return None


def parse_date(date_str: Optional[str]) -> Optional[dt.date]:
    if not date_str:
        return None
    return dt.datetime.strptime(date_str, "%Y-%m-%d").date()


def congress_number_for(date_value: Optional[dt.date]) -> Optional[int]:
    if not date_value:
        return None
    if date_value.year < FIRST_CONGRESS_YEAR:
        return None
    return ((date_value.year - FIRST_CONGRESS_YEAR) // 2) + 1


def normalize_party(raw_party: Optional[str]) -> Optional[str]:
    if not raw_party:
        return None
    party = raw_party.lower()
    if "democrat" in party:
        return "Democrat"
    if "republic" in party:
        return "Republican"
    if "independent" in party or party in {"indep", "ind"}:
        return "Independent"
    return "Other"


def build_rows(legislators: Iterable[MutableMapping[str, Any]], social_index: Dict[str, Dict[str, Dict[str, Any]]]) -> List[OrderedDict]:
    rows: List[OrderedDict[str, Any]] = []
    for legislator in legislators:
        ids = legislator.get("id") or {}
        social = lookup_social(ids, social_index)
        if not social:
            continue
        name = legislator.get("name") or {}
        bio = legislator.get("bio") or {}
        for term in legislator.get("terms", []):
            start = parse_date(term.get("start"))
            end = parse_date(term.get("end"))
            row = OrderedDict(
                full_name=name.get("official_full") or " ".join(
                    filter(None, [name.get("first"), name.get("last")])
                ),
                official_full_name=name.get("official_full"),
                first_name=name.get("first"),
                last_name=name.get("last"),
                suffix=name.get("suffix"),
                bioguide_id=ids.get("bioguide"),
                govtrack_id=ids.get("govtrack"),
                thomas_id=ids.get("thomas"),
                fec_ids=",".join(ids["fec"]) if isinstance(ids.get("fec"), list) else ids.get("fec"),
                twitter_handle=social.get("twitter"),
                twitter_id=social.get("twitter_id"),
                facebook=social.get("facebook"),
                instagram=social.get("instagram"),
                youtube=social.get("youtube") or social.get("youtube_id"),
                congress=congress_number_for(start),
                chamber="Senate" if term.get("type") == "sen" else "House" if term.get("type") == "rep" else term.get("type"),
                term_type=term.get("type"),
                party=term.get("party"),
                party_normalized=normalize_party(term.get("party")),
                state=term.get("state"),
                district=term.get("district"),
                senate_class=term.get("class"),
                state_rank=term.get("state_rank"),
                term_start=start,
                term_end=end,
                url=term.get("url"),
                phone=term.get("phone"),
                office=term.get("office"),
                address=term.get("address"),
                contact_form=term.get("contact_form"),
                fax=term.get("fax"),
                birthday=parse_date(bio.get("birthday")) if bio.get("birthday") else None,
                gender=bio.get("gender"),
            )
            rows.append(row)
    rows.sort(key=lambda r: (r.get("last_name") or "", r.get("term_start") or dt.date.min))
    return rows


def write_excel(rows: List[OrderedDict], output_path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "twitter_terms"
    sheet.append(COLUMN_ORDER)
    for row in rows:
        sheet.append([row.get(column) for column in COLUMN_ORDER])
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)


def main() -> None:
    args = parse_args()
    data_dir = args.data_dir
    missing_files = [filename for filename in (*DATA_FILES, SOCIAL_FILE) if not (data_dir / filename).exists()]
    if missing_files:
        raise SystemExit(f"Missing expected data files: {', '.join(missing_files)}")

    legislators = []
    for filename in DATA_FILES:
        legislators.extend(load_yaml(data_dir / filename))
    social_index = build_social_index(load_yaml(data_dir / SOCIAL_FILE))
    rows = build_rows(legislators, social_index)
    if not rows:
        raise SystemExit("No rows generated; ensure the social-media file contains Twitter handles.")
    write_excel(rows, args.output)
    print(f"Wrote {len(rows)} rows to {args.output}")  # noqa: T201 (simple progress output)


if __name__ == "__main__":
    main()
