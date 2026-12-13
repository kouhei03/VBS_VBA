#!/usr/bin/env python3
from __future__ import annotations

import json
import argparse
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


def find_elements(root: ET.Element, tag: str) -> list[ET.Element]:
    wanted = local_name(tag)
    return [
        element
        for element in root.iter()
        if local_name(element.tag) == wanted
    ]


def summarize_document(path: Path, root: ET.Element) -> dict:
    def text(tag: str) -> str:
        element = root.find(f".//{{*}}{tag}")
        if element is None:
            element = next(
                (item for item in root.iter() if local_name(item.tag) == tag),
                None,
            )
        return (element.text or "").strip() if element is not None else ""

    endpoint = root.find(".//{*}endpoint")
    endpoint_url = endpoint.attrib.get("use", "") if endpoint is not None else ""
    if not endpoint_url:
        endpoint_url = root.find(".//{*}link")
        endpoint_url = endpoint_url.text.strip() if endpoint_url is not None and endpoint_url.text else ""

    return {
        "file": str(path),
        "root": local_name(root.tag),
        "title": text("title"),
        "category": text("category"),
        "status": text("status"),
        "endpoint": endpoint_url,
    }


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="XMLツリー配下の全カテゴリXMLを読み込み、JSONまたは概要を出力します。",
    )
    parser.add_argument("files", nargs="*", help="読み込むXMLファイル。省略時はカテゴリ全体を対象")
    parser.add_argument(
        "--directory",
        type=Path,
        help="指定ディレクトリ配下のitem.xmlとrss.xmlだけを読み込みます。",
    )
    parser.add_argument(
        "--format",
        choices=("json", "summary"),
        default="summary",
        help="出力形式（既定値: summary）",
    )
    parser.add_argument(
        "--tag",
        action="append",
        default=[],
        help="指定要素名のテキストだけを出力。複数指定できます。",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_arguments()
    category = Path(__file__).resolve().parent
    targets = [Path(arg).resolve() for arg in args.files]

    if not targets:
        target_directory = args.directory.resolve() if args.directory else category
        targets = find_xml_files(target_directory)

    documents = []
    failures = []
    summaries = []
    tagged_values = []
    for path in targets:
        try:
            root = ET.parse(path).getroot()
            documents.append({
                "file": str(path),
                "root": parse_element(root),
            })
            summaries.append(summarize_document(path, root))
            for tag in args.tag:
                for element in find_elements(root, tag):
                    tagged_values.append({
                        "file": str(path),
                        "tag": local_name(element.tag),
                        "text": (element.text or "").strip(),
                        "attributes": dict(element.attrib),
                    })
        except (ET.ParseError, OSError) as error:
            failures.append({"file": str(path), "error": str(error)})

    if args.tag:
        output = {
            "values": tagged_values,
            "failures": failures,
            "valueCount": len(tagged_values),
        }
        print(json.dumps(output, ensure_ascii=False, indent=2))
    elif args.format == "json":
        print(json.dumps({
            "documents": documents,
            "summaries": summaries,
            "failures": failures,
            "documentCount": len(documents),
        }, ensure_ascii=False, indent=2))
    else:
        for summary in summaries:
            print(f"[{summary['root']}] {summary['title']}")
            print(f"  file: {summary['file']}")
            if summary["category"]:
                print(f"  category: {summary['category']}")
            if summary["status"]:
                print(f"  status: {summary['status']}")
            if summary["endpoint"]:
                print(f"  endpoint: {summary['endpoint']}")
        for failure in failures:
            print(f"[error] {failure['file']}: {failure['error']}")
        print(f"読み込み件数: {len(summaries)}、エラー件数: {len(failures)}")
    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
