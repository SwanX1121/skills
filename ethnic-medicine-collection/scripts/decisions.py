"""Compile explicit article decisions. Re-collecting a source invalidates its old decision."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
import re
from datetime import datetime

from batch import emit, load


def sha(text):
    return sha256(text.encode()).hexdigest()


def evidence(data, r):
    url = r["url"]
    if r.get("blocks"):
        if not r.get("raw_sha256") or sha("\n".join(r["blocks"])) != r.get("text_sha256"):
            raise ValueError("缺原始哈希或正文变化，请重新解析 " + url)
        proof = {k: r[k] for k in ("raw_sha256", "text_sha256")}
    else:
        meta = load(data / "raw" / (sha(url)[:20] + ".json"), {})
        proof = {"raw_evidence_sha256": sha(json.dumps(meta, sort_keys=True))}
    token = sha(json.dumps([url, proof, r.get("title"), r.get("attachments"), r.get("error")],
                           ensure_ascii=False, sort_keys=True))[:20]
    return token, proof


def decision(r, item, proof, cfg):
    action = item["action"]
    reason = item.get("reason", "").strip()
    if not reason:
        raise ValueError("缺审核依据 " + r["url"])
    if action == "failed":
        if r.get("blocks") or r.get("status") != "失败":
            raise ValueError("failed 仅供未取到正文且采集失败的具体条目")
        return None
    if action in ("exclude", "duplicate", "pending"):
        result = {**proof, "include": False, "status": {"exclude": "排除", "duplicate": "重复",
                  "pending": "待核验"}[action], "reason": reason}
        if action == "duplicate":
            result["duplicate_of"] = item["duplicate_of"]
        if item.get("suggestion"):
            result["suggestion"] = item["suggestion"]
        return result
    if action != "include" or not r.get("blocks"):
        raise ValueError("必须明确审核结果，缺正文不能入库 " + r["url"])
    result = {**proof, "include": True, "reason": reason}
    for key in ("category", "issuer", "date", "date_basis"):
        if not item.get(key):
            raise ValueError("缺 " + key + " " + r["url"])
        result[key] = item[key]
    for key in ("region", "site", "source", "page_date"):
        result[key] = item.get(key, r.get(key, ""))
    for key in ("reprint_from", "original_date", "docno"):
        result[key] = item.get(key, "")
    for key in ("date", "page_date", "original_date"):
        value = result[key]
        if value and datetime.strptime(value, "%Y%m%d").strftime("%Y%m%d") != value:
            raise ValueError("日期格式 " + value)
    if result["category"] not in ("政策文件", "新闻报道") or result["region"] not in cfg["regions"]:
        raise ValueError("分类或范围错误 " + r["url"])
    if not cfg["start_date"] <= result["date"] <= cfg["end_date"]:
        raise ValueError("超出本批时间范围 " + r["url"])
    if not result["site"] or re.fullmatch(r"(?:https?://)?[\w.-]+\.[a-zA-Z]{2,}/?", result["issuer"].strip()):
        raise ValueError("请核实站点及署名机构，域名不能作为发文机关 " + r["url"])
    if result["category"] == "政策文件" and "docno" not in item:
        raise ValueError("政策须明确复核文号，确认未标时填空串")
    if result["category"] == "新闻报道":
        result["docno"] = ""
    if "reprint_from" not in item:
        raise ValueError("须核对转载来源，非转载填空串")
    return result


def run(data, action):
    records = load(data / "records.json")
    cfg = load(data / "config.json")
    if not records or "keywords" not in cfg:
        raise ValueError("仅适用于新建并解析过的批次")
    items = load(data / "decisions.json", {})
    reviews = {}
    index = []
    for r in records:
        token, proof = evidence(data, r)
        if action == "index":
            blocks = r.get("blocks", [])
            sample = next((s for s in blocks if any(k in s for k in cfg["keywords"])), "")
            index.append({"id": token, "title": r.get("title") or r.get("title_hint"),
                          "region": r.get("region"), "date": r.get("page_date"), "url": r["url"],
                          "chars": sum(map(len, blocks)), "sample": sample[:140],
                          "http_status": r.get("http_status"), "decision": items.get(token, {}).get("action")})
        else:
            if token not in items:
                raise ValueError("缺少审核或证据变化，请重新查 index " + token)
            review = decision(r, items[token], proof, cfg)
            if review is not None:
                reviews[r["url"]] = review
    if action == "index":
        return index
    for review in reviews.values():
        if review.get("status") == "重复" and not reviews.get(review["duplicate_of"], {}).get("include"):
            raise ValueError("重复项必须指向实际纳入的主条目")
    path = data / "reviews.json"
    temp = data / "reviews.json.new"
    with temp.open("x", encoding="utf-8") as out:
        out.write(emit(reviews) + "\n")
    temp.replace(path)
    return {"候选": len(records), "纳入决定": sum(d["include"] for d in reviews.values())}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=["index", "compile"])
    parser.add_argument("--batch", type=Path, required=True)
    args = parser.parse_args()
    try:
        print(emit(run(args.batch / "过程资料", args.action)))
    except (ValueError, OSError, KeyError) as exc:
        raise SystemExit(str(exc))
