#!/usr/bin/env python3
from __future__ import annotations

import json
import sys
import xml.etree.ElementTree as ET
from pathlib import Path


def local_name(name: str) -> str:
    return name.rsplit("}", 1)[-1].rsplit(":", 1)[-1]


def parse_element(element: ET.Element) -> dict:
    node = {"tag": local_name(element.tag)}

    attributes = {
        local_name(name): value
        for name, value in element.attrib.items()
    }
    if attributes:
        node["attributes"] = attributes

    text = (element.text or "").strip()
    if text:
        node["text"] = text

    children = [parse_element(child) for child in element]
    if children:
        node["children"] = children

    return node


def find_xml_files(category: Path) -> list[Path]:
    return sorted(
        path
        for path in category.rglob("*.xml")
        if path.name in {"item.xml", "rss.xml"}
    )


def main() -> int:
    category = Path(__file__).resolve().parent
    args = [Path(arg).resolve() for arg in sys.argv[1:]]

    if args:
        targets = args
    else:
        targets = find_xml_files(category)

    documents = []
    failures = []
    for path in targets:
        try:
            root = ET.parse(path).getroot()
            documents.append({
                "file": str(path),
                "root": parse_element(root),
            })
        except (ET.ParseError, OSError) as error:
            failures.append({"file": str(path), "error": str(error)})

    print(json.dumps({
        "documents": documents,
        "failures": failures,
        "documentCount": len(documents),
    }, ensure_ascii=False, indent=2))
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
