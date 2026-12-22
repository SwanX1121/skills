"""Read-only cross-check of a finished batch against its records and source cache."""
import argparse
from collections import Counter
from hashlib import sha256
import json
from pathlib import Path
from urllib.parse import unquote, urlsplit

from docx import Document
from docx.oxml.ns import qn
import openpyxl

from batch import check_name, digest, emit, load, location

FIELDS = ["民族", "省份/州市", "目标站点", "文章标题/关键词", "目标 URL", "失败原因分类", "详细报错/说明", "后续处理建议"]


def require(ok, message):
    if not ok:
        raise ValueError(message)


def audit(root, name):
    batch = location(root, name)
    data = batch / "过程资料"
    cfg = load(data / "config.json")
    state = load(batch / "STATE.json", {})
    regions = cfg.get("regions") or state.get("scope") or state.get("scope_regions") or load(
        data / "input_provenance.json", {}).get("regions")
    out = batch / "交付" / name
    if (out.parent / (name + "_修订版")).is_dir():
        out = out.parent / (name + "_修订版")
    records = load(data / "records.json", [])
    inc = [r for r in records if r["status"] in ("全部完成", "部分完成")]
    require(inc, "没有可核对的入库文章")
    require(not any(r["status"] in ("待审核", "已审核") for r in records), "仍有未完成审核或编排的候选")
    require(len({r["url"] for r in inc}) == len(inc), "重复入库 URL")
    for r in inc:
        require(r["category"] in ("政策文件", "新闻报道") and r["region"] in regions, "分类或范围错误 " + r["title"])
        require(cfg["start_date"] <= r["date"] <= cfg["end_date"], "超期 " + r["title"])
        require(r["blocks"] and sha256("\n".join(r["blocks"]).encode()).hexdigest() == r["text_sha256"],
                "正文已变动 " + r["title"])
        if r.get("source_format") == "web_extract":
            raw = (data / r["web_source_file"]).resolve()
            require(raw.is_relative_to(data.resolve()), "网页证据路径越界")
        else:
            url = r["document_url"] if r.get("source_format") == "policy_pdf" else r["url"]
            raw = data / "raw" / (sha256(url.encode()).hexdigest()[:20] + ".bin")
        require(digest(raw) == r["raw_sha256"], "原始响应不一致 " + r["title"])
    ordered = sorted(inc, key=lambda r: (regions.index(r["region"]), ("政策文件", "新闻报道").index(
        r["category"]), -int(r["date"]), r["title"], r["url"]))
    files = {f"{name}医药政策与新闻汇编.docx", f"采集失败与异常清单_{name}.xlsx"}
    good = {}
    for a in load(data / "attachment_results.json", []):
        if a["status"] != "成功":
            continue
        path = (out / a["relative_path"]).resolve()
        require(path.is_relative_to((out / ("附件_" + name)).resolve()) and path.is_relative_to(out.resolve()),
                "附件位置不符合约定")
        require(digest(path) == a["sha256"], "原件哈希不一致 " + path.name)
        rel = path.relative_to(out.resolve()).as_posix()
        good[(a["article_url"], a["url"])] = rel
        files.add(rel)
    actual = {p.relative_to(out).as_posix() for p in out.rglob("*") if p.is_file()}
    require(files == actual, "交付目录缺少文件或有额外文件 " + str(files ^ actual))
    doc = Document(out / f"{name}医药政策与新闻汇编.docx")
    sections = []
    region = category = current = None
    for p in doc.paragraphs:
        style = p.style.style_id
        if style == "Heading1":
            region, category, current = p.text, None, None
        elif style == "Heading2":
            category, current = p.text, None
        elif style == "Heading3":
            current = {"key": (region, category, p.text), "body": [], "links": []}
            sections.append(current)
        elif current is not None:
            current["body"].append(p.text)
            for link in p._p.xpath(".//w:hyperlink"):
                current["links"].append(doc.part.rels[link.get(qn("r:id"))].target_ref)
    require(len(sections) == len(ordered), "Word 文章数与入库记录数不同")
    missing, linked = set(), set()
    for section, r in zip(sections, ordered):
        title = r["title"]
        heading = f"{r['date']} {r['issuer']}·{title}"
        require(section["key"] == (r["region"], r["category"], heading), "层级或顺序错误 " + title)
        body = section["body"]
        require(r["url"] in section["links"], "缺原文链接 " + title)
        require(any(body[i:i+len(r["blocks"])] == r["blocks"] for i in range(len(body))),
                "正文内容或段落不一致 " + title)
        if r["category"] == "政策文件":
            require("文号：" + (r.get("docno") or "原文未标注") in body, "文号不符 " + title)
        if r.get("reprint_from"):
            require(any(r["reprint_from"] in p and r["site"] in p for p in body), "转载来源缺失 " + title)
        local = [unquote(x) for x in section["links"] if not urlsplit(x).scheme]
        expected = []
        for a in r.get("attachments", []):
            path = good.get((r["url"], a["url"]))
            if path:
                expected.append(path)
                linked.add((r["url"], a["url"]))
            else:
                missing.add(a["url"])
        require(Counter(local) == Counter(expected), "附件错配 " + title)
    require(linked == set(good), "有未绑定文章的成功附件")

    workbook = openpyxl.load_workbook(out / f"采集失败与异常清单_{name}.xlsx", read_only=True)
    try:
        rows = workbook["未完成条目"].iter_rows()
        require([c.value for c in next(rows)] == FIELDS, "异常字段不符")
        pending = []
        for row in rows:
            require(all(c.data_type != "f" for c in row), "异常清单存在公式")
            values = [c.value for c in row]
            require(values[0] == name and values[3] and values[5], "异常缺少具体目标或原因")
            pending.append(values)
    finally:
        workbook.close()
    urls = {row[4] for row in pending}
    closed = {r["url"] for r in records if r["status"] in ("全部完成", "重复", "排除")}
    resolved = load(data / "resolutions.json", {})
    closed.update(k for k, v in resolved.items() if v.get("replacement_url") in closed)
    require(not urls.intersection(closed), "异常清单含已完成、已补救或已排除的网址")
    require(missing <= urls, "有缺失附件未列异常")
    require(len({(r[3], r[4]) for r in pending}) == len(pending), "异常有重复条目")
    require(len(pending) == load(data / "build_manifest.json")["failure_rows"], "异常行数与构建记录不符")
    counts = Counter(r["region"] for r in inc)
    return {"民族": name, "入库": len(inc), **Counter(r["category"] for r in inc), "附件绑定": len(good),
            "异常行": len(pending), "分区入库": counts, "无入库地区": [v for v in regions if not counts[v]],
            "标题机关疑为域名": [r["title"] for r in inc if r["issuer"] == urlsplit(r["url"]).hostname],
            "核验范围": "本地来源哈希、编排、转载字段、附件、异常清单。不代表检索穷尽或原文语义审核。"}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd())
    parser.add_argument("--ethnic", required=True)
    args = parser.parse_args()
    try:
        print(emit(audit(args.root.resolve(), check_name(args.ethnic))))
    except (ValueError, OSError, KeyError) as exc:
        raise SystemExit(str(exc))
