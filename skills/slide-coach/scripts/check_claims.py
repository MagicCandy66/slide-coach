"""Check approved literal anchors in a PPTX. Python 3.8+, standard library."""
import argparse
import json
import re
import sys
from zipfile import BadZipFile, ZipFile
from xml.etree.ElementTree import ParseError

from slide_index import slide_paths, xml


def clean(value):
    return "".join(value.split())


def check(path, rules):
    if not isinstance(rules, dict) or set(rules) - {"pages", "required", "forbidden"}:
        raise ValueError("Expected an object with pages, required or forbidden")
    count = rules.get("pages")
    required = rules.get("required", {})
    forbidden = rules.get("forbidden", [])
    if "pages" in rules and (type(count) is not int or count < 1):
        raise ValueError("pages must be a positive integer")
    if not isinstance(required, dict) or not isinstance(forbidden, list):
        raise ValueError("required must be an object, forbidden a list")
    if not (count or required or forbidden):
        raise ValueError("No checks supplied")
    if any(not re.fullmatch("[1-9][0-9]*", key) for key in required):
        raise ValueError("Use 1-based page numbers without leading zeroes")
    for terms in list(required.values()) + ([forbidden] if forbidden else []):
        if not isinstance(terms, list) or not terms or any(
                not isinstance(x, str) or not clean(x) for x in terms):
            raise ValueError("Expected a list of non-empty strings")
    with ZipFile(path) as z:
        paths = list(slide_paths(z))
        if not paths:
            raise ValueError("No slides")
        failures = []
        if count and count != len(paths):
            failures.append(f"Expected {count} slides, found {len(paths)}")
        for key in required:
            if int(key) > len(paths):
                failures.append(f"P{key} missing slide")
        for n, part in enumerate(paths, 1):
            root = xml(z, part)
            content = clean("".join(t.text or "" for b in root.iter()
                                    if b.tag.rsplit("}", 1)[-1] in ("sp", "tbl")
                                    for t in b.iterfind(".//{*}t")))
            for term in required.get(str(n), []):
                if clean(term) not in content:
                    failures.append(f"P{n:02d} missing: {term}")
            for term in forbidden:
                if clean(term) in content:
                    failures.append(f"P{n:02d} excluded: {term}")
    return failures


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("presentation")
    parser.add_argument("rules")
    args = parser.parse_args()
    try:
        with open(args.rules, encoding="utf-8-sig") as src:
            failures = check(args.presentation, json.load(src))
    except (OSError, KeyError, BadZipFile, ValueError, RuntimeError, ParseError) as exc:
        parser.error(str(exc))
    if failures:
        print("\n".join(failures))
        return 1
    print("Literal checks passed. Verify meaning, visuals and notes separately.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
