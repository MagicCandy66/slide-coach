"""Read-only PPTX title index or selected slide text. Python 3.8+, standard library."""
import argparse
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile


def xml(archive, path):
    if archive.getinfo(path).file_size > 16 * 1024 * 1024:
        raise ValueError("单项 XML 超过读取上限，请用演示工具检查该页。")
    raw = archive.read(path)
    if b"<!DOCTYPE" in raw.upper():
        raise ValueError("不支持带 DTD 的文档。")
    return ET.fromstring(raw)


def slide_paths(archive):
    doc = xml(archive, "ppt/presentation.xml")
    rels = xml(archive, "ppt/_rels/presentation.xml.rels")
    paths = {r.get("Id"): posixpath.normpath(posixpath.join("ppt", r.attrib["Target"])).lstrip("/")
             for r in rels if r.get("Type", "").endswith("/slide") and r.get("TargetMode") != "External"}
    for entry in doc.findall("./{*}sldIdLst/{*}sldId"):
        rid = next((v for k, v in entry.attrib.items() if k.endswith("}id")), None)
        if rid not in paths:
            raise ValueError("无法解析页序，请核对文件。")
        yield paths[rid]


def page_numbers(spec, total):
    if spec is None:
        return range(1, total + 1)
    pages = set()
    for token in spec.split(","):
        m = re.fullmatch(r"(\d+)(?:-(\d+))?", token.strip())
        if not m:
            raise ValueError("页码格式示例 1,3-5")
        left, right = int(m[1]), int(m[2] or m[1])
        if not 1 <= left <= right <= total:
            raise ValueError(f"页码应按升序范围给出，文稿共 {total} 页。")
        pages.update(range(left, right + 1))
    return sorted(pages)


def words(element):
    parts = []
    for para in element.iterfind(".//{*}p"):
        raw = "".join((e.text or "") if e.tag.endswith("}t") else " "
                      for e in para.iter() if e.tag.endswith(("}t", "}br")))
        clean = " ".join(raw.split())
        if clean:
            parts.append(clean)
    return " / ".join(parts)


def describe(root, number, detail, limit):
    blocks, title, images, charts, tables = [], "", 0, 0, 0
    for node in root.iter():
        kind = node.tag.rsplit("}", 1)[-1]
        if kind == "sp":
            value = words(node)
            ph = node.find("./{*}nvSpPr/{*}nvPr/{*}ph")
            if value and ph is not None and ph.get("type") in ("title", "ctrTitle"):
                title = value
            if value and (ph is None or ph.get("type") not in ("ftr", "hdr", "dt", "sldNum")):
                blocks.append(value)
        elif kind == "tbl":
            tables += 1
            for row in node.findall("./{*}tr"):
                blocks.append(" | ".join(words(c) for c in row.findall("./{*}tc")))
        elif kind == "pic":
            images += 1
        elif kind == "chart":
            charts += 1
    detail_text = "\n".join(blocks) if detail else title or ("[首段] " + blocks[0] if blocks else "")
    if len(detail_text) > limit:
        detail_text = detail_text[:limit] + "…[截断]"
    hidden = " 隐藏" if root.get("show", "1").lower() in {"0", "false", "off"} else ""
    flags = "".join(f" {tag}{n}" for tag, n in (("图片", images), ("表", tables), ("图表", charts)) if n)
    return f"P{number:02d}{hidden}{flags}｜{detail_text or '[需看画面]'}"


def index(source, pages=None, limit=None):
    with ZipFile(source) as archive:
        paths = list(slide_paths(archive))
        for n in page_numbers(pages, len(paths)):
            yield describe(xml(archive, paths[n - 1]), n, pages is not None,
                           limit or (1200 if pages else 70))


def main():
    parser = argparse.ArgumentParser(description="按演示顺序查标题，指定页时读取文本和表格。含隐藏页，不含备注、图中数据或 OCR。")
    parser.add_argument("file")
    parser.add_argument("--pages", help="1,3-5")
    parser.add_argument("--limit", type=int, help="单页字符上限，索引默认 70，正文默认 1200")
    args = parser.parse_args()
    if args.limit is not None and args.limit < 1:
        parser.error("--limit 必须大于零")
    try:
        for line in index(args.file, args.pages, args.limit):
            print(line)
    except (OSError, ValueError, BadZipFile, KeyError, ET.ParseError, RuntimeError) as err:
        parser.error(str(err))


if __name__ == "__main__":
    main()
