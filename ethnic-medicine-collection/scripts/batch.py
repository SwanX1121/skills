"""Locate an ethnic medicine batch or start one with a clean, local pipeline."""
import argparse
from collections import Counter
from datetime import datetime
from hashlib import sha256
import json
from pathlib import Path
import re
import shutil
from urllib.parse import urlsplit

import openpyxl

BOOK = Path("F:/ResearchSpace/Project/04_WZW/2ai.xlsx")
TEMPLATE = Path(__file__).resolve().parents[1] / "assets" / "engine"
REGION_NAMES = {
    "广西省": "广西壮族自治区", "南宁": "南宁市", "百色": "百色市",
    "五指山": "五指山市", "东方": "东方市", "保亭": "保亭黎族苗族自治县",
    "琼中": "琼中黎族苗族自治县", "白沙": "白沙黎族自治县", "乐东": "乐东黎族自治县",
    "昌江": "昌江黎族自治县", "陵水": "陵水黎族自治县",
}


def load(path, default=None):
    if not path.exists():
        return default
    return json.loads(path.read_text(encoding="utf-8-sig"))


def emit(data):
    return json.dumps(data, ensure_ascii=False, indent=2)


def save_new(path, value):
    with path.open("x", encoding="utf-8") as file:
        file.write(emit(value) + "\n")


def digest(path):
    return sha256(path.read_bytes()).hexdigest()


def clean(value):
    return str(value or "").strip()


def unique(values):
    return list(dict.fromkeys(v for v in values if v))


def read_scope(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    groups = {}
    try:
        rows = enumerate(wb.active.values, 1)
        _, header = next(rows)
        if [clean(x) for x in header[:2]] != ["民族医药", "省份"] or "市人民政府" not in header[5:]:
            raise ValueError("范围表结构已变动，请重新核对表头")
        for i, row in rows:
            name = clean(row[0])
            if name:
                groups.setdefault(name, []).append({"row": i, "values": list(row)})
            elif any(clean(x) for x in row):
                raise ValueError(f"第{i}行未标民族，请先确认归属")
    finally:
        wb.close()
    return groups


def scope(rows):
    def label(x):
        name = re.sub(r"[，,]\s*较多$", "", clean(x))
        return REGION_NAMES.get(name, name)
    provinces = [label(r["values"][1]) for r in rows]
    cities = [label(v) for r in rows for v in r["values"][5:]]
    return unique(["国家", *provinces, *cities]) if rows else []


def check_name(name):
    if not re.fullmatch(r"[\u3400-\u9fff·]{1,32}族", name):
        raise ValueError("请使用完整民族名，例如 黎族")
    return name


def location(root, name):
    batch = root / (check_name(name) + "采集")
    if not batch.exists() and name == "傣族" and (root / "交付" / name).is_dir():
        return root
    return batch


def status(root, groups, name):
    batch = location(root, name)
    data = batch / "过程资料"
    state = load(batch / "STATE.json", {})
    folders = (batch / "交付" / (name + "_修订版"), batch / "交付" / name)
    delivered = next((d for d in folders if (d / f"{name}医药政策与新闻汇编.docx").is_file()
                      and (d / f"采集失败与异常清单_{name}.xlsx").is_file()), None)
    rows = groups.get(name, [])
    return {"民族": name, "行": [r["row"] for r in rows],
            "状态": "有交付" if delivered else ("需续查" if batch.exists() else "未建批次"),
            "范围": state.get("scope") or state.get("scope_regions") or scope(rows),
            "阶段": state.get("stage", ""), "目录": str(delivered or batch),
            "阶段计数": dict(Counter(r.get("status") for r in load(data / "records.json", [])))}


def inspect(root, groups, name):
    if name:
        return status(root, groups, name)
    names = unique([*groups, *(p.name[:-2] for p in sorted(root.glob("*族采集")) if p.is_dir())])
    items = [status(root, groups, n) for n in names]
    return {"批次": [{k: d[k] for k in ("民族", "行", "状态")} for d in items],
            "需续查": [d["民族"] for d in items if d["状态"] == "需续查"],
            "表内首个未建": next((d for d in items if d["行"] and d["状态"] == "未建批次"), None)}


def init(root, groups, args):
    name = check_name(args.ethnic)
    batch = location(root, name)
    if batch.exists():
        raise ValueError(f"已有批次，禁止覆盖。请在原目录续跑 {batch}")
    rows = groups.get(name, [])
    regions = unique(["国家", *map(clean, args.regions)]) if args.regions else scope(rows)
    if len(regions) < 2:
        raise ValueError("未取得地区，请按用户确认范围提供 --regions 省名 市州名 …")
    for value in args.period:
        if len(value) != 8:
            raise ValueError("日期使用 YYYYMMDD")
        datetime.strptime(value, "%Y%m%d")
    start, end = args.period
    if start > end:
        raise ValueError("起始日期晚于截止日期")
    base = name.removesuffix("族")
    keywords = unique([base + "医药", name + "医药", base + "医", base + "药",
                       name + "传统医药", name + "民间医药", *map(clean, args.keyword)])
    source = TEMPLATE
    modules = ["dai.py", "text_helpers.py", "attachment_extract.py"]
    hashes = {p: digest(source / p) for p in modules}
    config = {"start_date": start, "end_date": end, "timezone": "Asia/Shanghai",
              "timeout": [8, 22], "max_attempts": 2, "official_hosts": ["gov.cn"],
              "official_attachment_urls": [], "ethnic": name, "regions": regions, "keywords": keywords}
    origin = {"scope_rows": rows, "regions": regions,
              "scope_basis": "指定范围" if args.regions else "按范围表归并，保留原行",
              "path": str(args.book.resolve()) if groups else None,
              "sha256": digest(args.book) if groups else None,
              "template": str(source), "template_sha256": hashes}
    state = {"ethnic": name, "stage": "已初始化，待检索", "scope": regions, "period": args.period}
    # Reserve the whole new directory exclusively before writing any files.
    batch.mkdir(exist_ok=False)
    work = batch / "工程"
    work.mkdir()
    data = batch / "过程资料"
    (data / "raw").mkdir(parents=True)
    for module in modules:
        shutil.copyfile(source / module, work / module)
    save_new(data / "input_provenance.json", origin)
    save_new(data / "config.json", config)
    save_new(data / "candidates.json", [])
    save_new(batch / "STATE.json", state)
    return {**state, "keywords": keywords, "batch": str(batch)}


def scan(root, name):
    """Shortlist prior cross-topic hits without inheriting approvals or fetching."""
    batch = location(root, name)
    cfg = load(batch / "过程资料" / "config.json", {})
    if cfg.get("ethnic") != name:
        raise ValueError("请先初始化此民族的关键词和范围")
    hits = {}
    for base in [root, *sorted(root.glob("*族采集"))]:
        if base == batch:
            continue
        for record in load(base / "过程资料" / "records.json", []):
            if record.get("region") not in cfg["regions"]:
                continue
            text = re.sub(r"\s+", "", record.get("title", "") + "".join(record.get("blocks", [])))
            word = next((k for k in cfg["keywords"] if k in text), None)
            if word and record.get("url"):
                hits[record["url"]] = {"url": record["url"], "title_hint": record.get("title", ""),
                    "region": record["region"], "site": record.get("site", ""),
                    "discovery": f"既有缓存 {base.name} 命中 {word}"}
    return list(hits.values())


def reuse(root, name):
    """Only reuse exact, requested URLs. Never carry over a prior topic decision."""
    batch = location(root, name)
    data = batch / "过程资料"
    cfg = load(data / "config.json", {})
    if cfg.get("ethnic") != name or not (data / "candidates.json").exists():
        raise ValueError("仅用于本技能已初始化的批次")
    sources = [p / "过程资料" for p in [root, *sorted(root.glob("*族采集"))] if p != batch]
    urls = unique(c.get(k) for c in load(data / "candidates.json") for k in ("url", "document_url"))
    copied = 0
    def allowed(url):
        parsed = urlsplit(url)
        host = parsed.hostname or ""
        return parsed.scheme in {"http", "https"} and any(
            host == domain or host.endswith("." + domain) for domain in cfg["official_hosts"])
    for url in urls:
        key = sha256(url.encode()).hexdigest()[:20]
        dest = data / "raw"
        if not allowed(url) or any((dest / (key + ext)).exists() for ext in [".json", ".bin"]):
            continue
        options = {}
        for source in sources:
            raw = source / "raw"
            meta = load(raw / (key + ".json"), {})
            file = raw / (key + ".bin")
            if (meta.get("status") == 200 and meta.get("url") == url and allowed(meta.get("final_url") or url)
                    and file.is_file() and file.stat().st_size and digest(file) == meta.get("sha256")):
                options[meta["sha256"]] = (file, meta)
        if len(options) != 1:
            continue  # No evidence or different historical versions: fetch afresh.
        file, meta = next(iter(options.values()))
        with (dest / (key + ".bin")).open("xb") as output:
            output.write(file.read_bytes())
        save_new(dest / (key + ".json"), {**meta, "reused_from": str(file)})
        copied += 1
    return {"候选及原件URL数": len(urls), "本次复用响应": copied}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=["status", "init", "scan", "reuse"])
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--book", type=Path, default=BOOK)
    parser.add_argument("--ethnic")
    parser.add_argument("--regions", nargs="+", help="明确指定的全部省份、州市，按层级排列")
    parser.add_argument("--keyword", action="append", default=[])
    parser.add_argument("--period", nargs=2, default=["20211221", "20261221"])
    args = parser.parse_args()
    root = args.root.resolve(strict=True)
    if args.action != "status" and not args.ethnic:
        parser.error("请明确指定 --ethnic")
    if args.action in {"scan", "reuse"}:
        result = (scan if args.action == "scan" else reuse)(root, args.ethnic)
    else:
        if not args.book.is_file() and not (args.ethnic and (args.regions or args.action == "status")):
            parser.error("无法定位范围表，请指定 --book 或提供明确民族及地区")
        groups = read_scope(args.book) if args.book.is_file() else {}
        result = inspect(root, groups, args.ethnic) if args.action == "status" else init(root, groups, args)
    print(emit(result))


if __name__ == "__main__":
    try:
        main()
    except (ValueError, OSError) as exc:
        raise SystemExit(str(exc))
