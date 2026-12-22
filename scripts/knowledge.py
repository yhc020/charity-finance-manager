#!/usr/bin/env python3
"""knowledge.py —— 基础财务知识库：检索 / 浏览 / 更新 / 校验

用法：
    python knowledge.py index
    python knowledge.py query "限定性净资产 重分类" --top 5
    python knowledge.py list
    python knowledge.py add --title "民发2026 募捐成本" --category 费用 \
        --content "年度募捐成本不得高于前三年捐赠收入平均数的3%" --source "民发〔2026〕12号第十五条"
    python knowledge.py validate

约定：
* 权威存储是 references/*.md（人可读），机器索引是 references/knowledge.json（自动生成）。
* 新增知识必须标注来源文号，无来源不入库；每次 add 自动登记到 99-知识更新日志.md。
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
from collections import Counter
from datetime import date
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
REF_DIR = BASE / "references"
INDEX_FILE = REF_DIR / "knowledge.json"
LOG_FILE = REF_DIR / "99-知识更新日志.md"

CJK = re.compile(r"[\u4e00-\u9fff]")
WORD = re.compile(r"[A-Za-z0-9_〔〕%]+")


def tokens(text: str) -> list[str]:
    """中文二元组 + 英文/数字词，够用且不依赖分词库。"""
    result: list[str] = []
    for word in WORD.findall(text or ""):
        if len(word) > 1:
            result.append(word.lower())
    chars = [c for c in (text or "") if CJK.match(c)]
    for i in range(len(chars) - 1):
        result.append(chars[i] + chars[i + 1])
    for c in chars:
        result.append(c)
    return result


def split_sections(path: Path) -> list[dict]:
    """按二级/三级标题切分章节。"""
    lines = path.read_text(encoding="utf-8").splitlines()
    sections = []
    current = {"file": path.name, "heading": path.stem, "level": 0, "line": 1, "lines": []}
    in_code = False
    for i, line in enumerate(lines, start=1):
        if line.strip().startswith("```"):
            in_code = not in_code
        m = re.match(r"^(#{1,3})\s+(.*)$", line)
        if m and not in_code:
            if current["lines"]:
                sections.append(current)
            current = {"file": path.name, "heading": m.group(2).strip(),
                       "level": len(m.group(1)), "line": i, "lines": []}
        else:
            current["lines"].append(line)
    if current["lines"]:
        sections.append(current)
    return sections


def build_index() -> dict:
    docs = []
    if not REF_DIR.exists():
        return {"generated": "", "files": [], "sections": []}
    for path in sorted(REF_DIR.glob("*.md")):
        if path.name in ("knowledge.json",):
            continue
        sections = split_sections(path)
        text = path.read_text(encoding="utf-8")
        docs.append({"file": path.name, "title": path.stem, "chars": len(text),
                     "sections": len(sections), "has_source": "〔" in text})
    return {
        "generated": date.today().isoformat(),
        "standard": "财会〔2024〕25号《民间非营利组织会计制度》（2026-01-01 施行）",
        "files": docs,
        "sections": [],
    }


def load_sections() -> list[dict]:
    result = []
    for path in sorted(REF_DIR.glob("*.md")):
        for sec in split_sections(path):
            body = "\n".join(sec["lines"]).strip()
            if len(body) < 20 and sec["level"] >= 2:
                continue
            result.append({
                "file": sec["file"], "heading": sec["heading"], "line": sec["line"],
                "level": sec["level"], "text": body,
                "tokens": Counter(tokens(f"{sec['heading']} {body}")),
            })
    return result


def cmd_index(args) -> int:
    sections = load_sections()
    data = build_index()
    data["sections"] = [
        {"file": s["file"], "heading": s["heading"], "line": s["line"], "chars": len(s["text"])}
        for s in sections
    ]
    data["stats"] = {"files": len(data["files"]), "sections": len(sections),
                     "chars": sum(len(s["text"]) for s in sections)}
    INDEX_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"✅ 索引已生成：{INDEX_FILE.relative_to(BASE)}"
          f"（{data['stats']['files']} 个文件 / {data['stats']['sections']} 个章节 / {data['stats']['chars']} 字）")
    return 0


def cmd_query(args) -> int:
    sections = load_sections()
    if not sections:
        print("❌ references/ 下没有可检索的 Markdown")
        return 1
    query_tokens = Counter(tokens(args.query))
    if not query_tokens:
        print("❌ 查询词为空")
        return 1
    n = len(sections)
    df = Counter()
    for sec in sections:
        for token in query_tokens:
            if token in sec["tokens"]:
                df[token] += 1
    scored = []
    for sec in sections:
        score = 0.0
        for token, qcount in query_tokens.items():
            tf = sec["tokens"].get(token, 0)
            if not tf:
                continue
            idf = math.log((n + 1) / (df[token] + 0.5)) + 1
            weight = 3.0 if token in sec["heading"] else 1.0
            score += weight * (1 + math.log(tf)) * idf * min(qcount, 3)
        if score > 0:
            scored.append((score, sec))
    scored.sort(key=lambda x: x[0], reverse=True)
    if not scored:
        print("未命中。可换用制度用语（如「限定性净资产」「业务活动成本」）再试。")
        return 1
    print(f"检索：{args.query}（命中 {len(scored)} 个章节，显示前 {min(args.top, len(scored))} 个）\n")
    for i, (score, sec) in enumerate(scored[: args.top], start=1):
        snippet = re.sub(r"\s+", " ", sec["text"])[: args.chars]
        print(f"{i}. [{score:.1f}] {sec['file']} › {sec['heading']}（第 {sec['line']} 行）")
        print(f"   {snippet}…\n")
    print("引用时请写明：文件名 + 章节标题 + 制度文号；不确定的条款以现行有效文本为准。")
    return 0


def cmd_list(args) -> int:
    data = build_index()
    print(f"知识库：{len(data['files'])} 个文件（标准：{data['standard']}）\n")
    for doc in data["files"]:
        mark = "〔有出处〕" if doc["has_source"] else "〔待补出处〕"
        print(f"- {doc['file']}　{doc['sections']} 节　{doc['chars']} 字　{mark}")
    return 0


def cmd_add(args) -> int:
    if not (args.source or "").strip():
        print("❌ 必须提供 --source（文号或权威出处）。无来源不入库。")
        return 1
    today = date.today().isoformat()
    target = REF_DIR / (args.file or "99-知识更新日志.md")
    content = args.content.strip()
    block = (
        f"\n## {today} · {args.title}\n\n"
        f"- 分类：{args.category or '未分类'}\n"
        f"- 来源：{args.source}\n"
        f"- 内容：{content}\n"
        f"- 维护人：{args.owner or '待填'}\n"
    )
    if target.name != "99-知识更新日志.md":
        header = f"# {args.title}\n\n> 来源：{args.source}　入库日期：{today}\n"
        target.write_text(header + block, encoding="utf-8")
    else:
        if not LOG_FILE.exists():
            LOG_FILE.write_text("# 知识更新日志\n\n> 每次知识追加、修订、废止均在此登记；无来源不入库。\n", encoding="utf-8")
        with open(LOG_FILE, "a", encoding="utf-8") as fh:
            fh.write(block)
    print(f"✅ 已入库：{target.name}（来源：{args.source}）。请运行 `python knowledge.py index` 重建索引。")
    return 0


def cmd_validate(args) -> int:
    problems: list[str] = []
    md_files = sorted(REF_DIR.glob("*.md"))
    if not md_files:
        print("❌ references/ 为空")
        return 1
    headings = {}
    for path in md_files:
        text = path.read_text(encoding="utf-8")
        if len(text) < 100:
            problems.append(f"{path.name} 内容过短（{len(text)} 字），疑似空壳")
        for sec in split_sections(path):
            key = (path.name, sec["heading"])
            if key in headings:
                problems.append(f"{path.name} 章节重名：{sec['heading']}")
            headings[key] = sec["line"]
        if not re.search(r"〔\d{4}〕", text) and path.name not in ("99-知识更新日志.md", "INDEX.md"):
            problems.append(f"{path.name} 未出现任何文号（〔20XX〕），请补出处")
    if INDEX_FILE.exists():
        data = json.loads(INDEX_FILE.read_text(encoding="utf-8"))
        indexed = {s["file"] for s in data.get("sections", [])}
        actual = {p.name for p in md_files}
        missing = actual - indexed
        if missing:
            problems.append(f"索引未覆盖：{', '.join(sorted(missing))}（请重跑 index）")
    else:
        problems.append("knowledge.json 不存在，请先运行 index")

    log = LOG_FILE.read_text(encoding="utf-8") if LOG_FILE.exists() else ""
    if log and "〔" not in log:
        problems.append("知识更新日志中没有文号记录")

    print(f"校验 {len(md_files)} 个文件 / {len(headings)} 个章节")
    if problems:
        for p in problems:
            print(f"❌ {p}")
        return 1
    print("✅ 知识库结构、出处、索引一致")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="财务知识库检索与维护")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_index = sub.add_parser("index", help="重建机器索引")
    p_index.set_defaults(func=cmd_index)

    p_query = sub.add_parser("query", help="检索章节")
    p_query.add_argument("query")
    p_query.add_argument("--top", type=int, default=5)
    p_query.add_argument("--chars", type=int, default=220)
    p_query.set_defaults(func=cmd_query)

    p_list = sub.add_parser("list", help="知识地图")
    p_list.set_defaults(func=cmd_list)

    p_add = sub.add_parser("add", help="追加知识条目")
    p_add.add_argument("--title", required=True)
    p_add.add_argument("--category", default="")
    p_add.add_argument("--content", required=True)
    p_add.add_argument("--source", required=True)
    p_add.add_argument("--owner", default="")
    p_add.add_argument("--file", default="")
    p_add.set_defaults(func=cmd_add)

    p_val = sub.add_parser("validate", help="校验知识库")
    p_val.set_defaults(func=cmd_validate)

    args = parser.parse_args()
    return args.func(args)


if __name__ == "__main__":
    raise SystemExit(main())
