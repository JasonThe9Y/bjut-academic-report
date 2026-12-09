#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""北京工业大学学业情况统计报告生成器。

用法:
    python3 build_report.py --input data.json --outdir ./学业情况统计_20261209

输入 data.json 的 schema 见 SKILL.md；缺失字段会尽量由课程明细复算。
输出:
    学业情况统计.xlsx   （需要 openpyxl；缺失时跳过并提示）
    学业情况统计.html   （自包含，无外链）
"""

import argparse
import html
import json
import os
import re
from collections import OrderedDict

PASS_TEXTS = ("合格", "通过", "及格", "优秀", "良好", "中等", "优", "良", "中")
FAIL_TEXTS = ("不合格", "不及格", "不通过", "未通过", "缺考", "舞弊", "违纪", "取消资格")


# ---------------------------------------------------------------- 基础工具

def num(value):
    """从任意值中尽量取出数字；无法解析返回 None。"""
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace("，", "").replace(",", "")
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group()) if match else None


def fmt(value, digits=1, dash="—"):
    if value is None or value == "":
        return dash
    if isinstance(value, float):
        if digits == 0:
            return str(int(round(value)))
        return ("%." + str(digits) + "f") % value
    return str(value)


def esc(value):
    return html.escape("" if value is None else str(value))


def safe_text(value):
    """避免以 = + - @ 开头的内容被 Excel 当作公式。"""
    text = "" if value is None else str(value)
    if text[:1] in ("=", "+", "-", "@"):
        return " " + text
    return text


def decide_pass(score, text):
    if score is not None:
        return score >= 60
    raw = (text or "").strip()
    if not raw:
        return None
    if any(key in raw for key in FAIL_TEXTS):
        return False
    if any(key in raw for key in PASS_TEXTS):
        return True
    return None


def term_key(term):
    match = re.match(r"(\d{4})-(\d{4})-(\d)", term or "")
    if match:
        return (int(match.group(1)), int(match.group(3)))
    match = re.match(r"(\d{4})-(\d{4})", term or "")
    if match:
        return (int(match.group(1)), 0)
    return (9999, 9)


def short_student_id(student_id):
    raw = str(student_id or "").strip()
    if len(raw) <= 4:
        return raw
    return "****" + raw[-4:]


# ---------------------------------------------------------------- 数据规整

def normalize_course(raw):
    score_raw = raw.get("score")
    score = num(score_raw)
    text_raw = raw.get("scoreText")
    if text_raw in (None, ""):
        text_raw = score_raw if score_raw is not None else ""
    text = str(text_raw).strip()

    credit = num(raw.get("credit")) or 0.0
    gpa = num(raw.get("gpa"))

    passed = raw.get("pass")
    if not isinstance(passed, bool):
        passed = decide_pass(score, text)

    notes = " ".join(
        str(raw.get(key) or "") for key in ("examType", "note", "type", "name")
    )
    retake = bool(raw.get("retake")) or bool(re.search(r"重修|补考", notes))

    attempts = num(raw.get("attempts"))
    return {
        "term": str(raw.get("term") or "").strip(),
        "code": str(raw.get("code") or "").strip(),
        "name": str(raw.get("name") or "").strip(),
        "type": str(raw.get("type") or "").strip(),
        "credit": credit,
        "score": score,
        "scoreText": text,
        "gpa": gpa,
        "examType": str(raw.get("examType") or "").strip(),
        "retake": retake,
        "pass": passed,
        "attempts": int(attempts) if attempts else 1,
        "note": str(raw.get("note") or "").strip(),
    }


def weighted(pairs):
    total = sum(weight for weight, _ in pairs)
    if total <= 0:
        return None
    return sum(weight * value for weight, value in pairs) / total


def normalize(raw):
    meta = dict(raw.get("meta") or {})
    courses = [normalize_course(c) for c in (raw.get("courses") or [])]
    courses.sort(key=lambda c: (term_key(c["term"]), c["term"], c["name"]))

    # 学期汇总
    grouped = OrderedDict()
    for course in courses:
        grouped.setdefault(course["term"] or "未标注学期", []).append(course)

    semester_rows = []
    for term, items in grouped.items():
        gpa = weighted([(c["credit"], c["gpa"]) for c in items if c["gpa"] is not None and c["credit"] > 0])
        avg = weighted([(c["credit"], c["score"]) for c in items if c["score"] is not None and c["credit"] > 0])
        earned = sum(c["credit"] for c in items if c["pass"] is True)
        semester_rows.append({
            "term": term,
            "gpa": gpa,
            "avgScore": avg,
            "credits": sum(c["credit"] for c in items),
            "earnedCredits": earned,
            "courses": len(items),
        })

    # 汇总：系统值优先，缺失才复算
    summary = dict(raw.get("summary") or {})
    calc_gpa = weighted([(c["credit"], c["gpa"]) for c in courses if c["gpa"] is not None and c["credit"] > 0])
    calc_avg = weighted([(c["credit"], c["score"]) for c in courses if c["score"] is not None and c["credit"] > 0])
    calc_earned = sum(c["credit"] for c in courses if c["pass"] is True)
    calc_gpa_all = weighted([(1.0, c["gpa"]) for c in courses if c["gpa"] is not None])

    summary["gpa"] = num(summary.get("gpa"))
    if summary["gpa"] is None:
        summary["gpa"] = calc_gpa if calc_gpa is not None else calc_gpa_all
    summary["avgScore"] = num(summary.get("avgScore")) or calc_avg
    summary["earnedCredits"] = num(summary.get("earnedCredits"))
    if summary["earnedCredits"] is None:
        summary["earnedCredits"] = calc_earned
    summary["requiredCredits"] = num(summary.get("requiredCredits"))
    summary["totalCourses"] = int(num(summary.get("totalCourses")) or len(courses))

    max_gpa = max([c["gpa"] for c in courses if c["gpa"] is not None] or [0])
    scale = num(summary.get("gpaScale"))
    if not scale:
        scale = 5.0 if max_gpa > 4.0 else 4.0

    summary["gpaScale"] = scale
    delta = None
    if summary["gpa"] is not None and calc_gpa is not None:
        delta = round(summary["gpa"] - calc_gpa, 3)
    summary["recalcGpa"] = calc_gpa
    summary["delta"] = delta

    # 挂科与重修
    failures = raw.get("failures")
    if failures is None:
        failures = []
        for course in courses:
            if course["pass"] is False:
                failures.append({
                    "term": course["term"],
                    "name": course["name"],
                    "credit": course["credit"],
                    "score": course["score"],
                    "status": "未通过",
                    "attempts": course["attempts"],
                    "note": course["note"],
                })
    normalized_failures = []
    for item in failures:
        normalized_failures.append({
            "term": str(item.get("term") or ""),
            "name": str(item.get("name") or ""),
            "credit": num(item.get("credit")) or 0.0,
            "score": num(item.get("score")),
            "status": str(item.get("status") or "未通过"),
            "attempts": int(num(item.get("attempts")) or 1),
            "note": str(item.get("note") or ""),
        })

    rank = dict(raw.get("rank") or {})
    rank.setdefault("status", "unavailable" if rank.get("majorRank") is None else "ok")
    for key in ("majorRank", "majorTotal", "classRank", "classTotal", "percentile"):
        if key in rank:
            rank[key] = num(rank[key])

    warnings = raw.get("warnings") or []
    normalized_warnings = []
    for item in warnings:
        normalized_warnings.append({
            "level": str(item.get("level") or "学业预警"),
            "term": str(item.get("term") or ""),
            "reason": str(item.get("reason") or ""),
            "action": str(item.get("action") or ""),
        })

    return {
        "meta": meta,
        "summary": summary,
        "rank": rank,
        "warnings": normalized_warnings,
        "plan": raw.get("plan") or None,
        "semesters": semester_rows,
        "courses": courses,
        "failures": normalized_failures,
        "coursesByTerm": grouped,
    }


# ---------------------------------------------------------------- HTML

CSS = """
:root{
  --bg:#f5f5f7;--card:#ffffff;--text:#1d1d1f;--muted:#6e6e73;--line:#e5e5ea;
  --blue:#0071e3;--green:#34c759;--red:#ff3b30;--orange:#ff9f0a;--purple:#af52de;
  --radius:18px;--shadow:0 1px 2px rgba(0,0,0,.04),0 8px 24px rgba(0,0,0,.06);
}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--text);
  font-family:-apple-system,BlinkMacSystemFont,"SF Pro Text","PingFang SC","Helvetica Neue",Arial,sans-serif;
  -webkit-font-smoothing:antialiased;line-height:1.5}
.wrap{max-width:1080px;margin:0 auto;padding:44px 20px 64px}
.hero{padding:8px 4px 26px}
.eyebrow{font-size:13px;font-weight:600;letter-spacing:.08em;color:var(--blue);text-transform:uppercase}
h1{margin:8px 0 6px;font-size:34px;line-height:1.15;letter-spacing:-.02em}
.sub{color:var(--muted);font-size:14px}
.grid{display:grid;gap:16px}
.kpis{grid-template-columns:repeat(auto-fit,minmax(200px,1fr));margin-bottom:18px}
.card{background:var(--card);border-radius:var(--radius);box-shadow:var(--shadow);padding:20px 22px}
.kpi .label{font-size:13px;color:var(--muted);font-weight:500}
.kpi .value{font-size:30px;font-weight:700;letter-spacing:-.02em;margin-top:6px}
.kpi .hint{font-size:12px;color:var(--muted);margin-top:4px}
.kpi.gpa{display:flex;align-items:center;gap:16px}
.ring{width:104px;height:104px;flex:none}
.ring-bg{fill:none;stroke:#ececf0;stroke-width:12}
.ring-fg{fill:none;stroke:var(--blue);stroke-width:12;stroke-linecap:round;
  transform:rotate(-90deg);transform-origin:70px 70px;transition:stroke-dashoffset .6s ease}
.bar-track{height:8px;border-radius:4px;background:#ececf0;overflow:hidden;margin-top:12px}
.bar-fill{height:100%;border-radius:4px;background:linear-gradient(90deg,#0a84ff,#64d2ff)}
h2{font-size:20px;letter-spacing:-.01em;margin:34px 4px 14px}
h2 small{font-size:13px;color:var(--muted);font-weight:400;margin-left:8px}
.trend{display:grid;grid-template-columns:repeat(auto-fit,minmax(120px,1fr));gap:14px}
.term{text-align:center}
.term .bar-box{height:132px;display:flex;align-items:flex-end;justify-content:center}
.term .bar{width:44px;border-radius:10px 10px 4px 4px;background:linear-gradient(180deg,#64d2ff,#0071e3);min-height:4px}
.term .t-name{font-size:12px;color:var(--muted);margin-top:8px}
.term .t-val{font-size:15px;font-weight:600;margin-top:2px}
table{width:100%;border-collapse:collapse;font-size:13.5px}
th{text-align:left;color:var(--muted);font-weight:600;font-size:12px;letter-spacing:.02em;
  padding:10px 12px;border-bottom:1px solid var(--line);white-space:nowrap}
td{padding:11px 12px;border-bottom:1px solid #f0f0f3;vertical-align:top}
tr:last-child td{border-bottom:none}
tr.fail td{background:#fff5f5}
td.num,th.num{text-align:right;font-variant-numeric:tabular-nums}
.chip{display:inline-block;padding:2px 9px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap}
.chip.ok{color:#1a7f37;background:#e8f8ed}
.chip.bad{color:#c81e1e;background:#ffecec}
.chip.warn{color:#8a5a00;background:#fff4d6}
.chip.info{color:#004f9e;background:#e8f1ff}
.list{display:grid;gap:12px}
.item{border-left:3px solid var(--orange);background:#fffaf0;border-radius:12px;padding:14px 16px}
.item .t{font-weight:600;margin-bottom:4px}
.item .d{font-size:13px;color:#5b5b60}
.item .a{font-size:13px;color:var(--muted);margin-top:6px}
details{background:var(--card);border-radius:14px;box-shadow:var(--shadow);margin-bottom:12px;overflow:hidden}
details summary{cursor:pointer;padding:15px 18px;font-weight:600;font-size:14.5px;list-style:none;
  display:flex;justify-content:space-between;align-items:center}
details summary::-webkit-details-marker{display:none}
details summary .meta{font-weight:400;font-size:12.5px;color:var(--muted)}
details .inner{padding:0 6px 8px}
.empty{color:var(--muted);font-size:13.5px;padding:10px 2px}
.note{font-size:12.5px;color:var(--muted);background:#f0f2f5;border-radius:12px;padding:12px 16px;margin-top:16px}
footer{margin-top:40px;padding-top:18px;border-top:1px solid var(--line);color:var(--muted);font-size:12px}
@media print{
  body{background:#fff}.wrap{max-width:none;padding:0}
  .card,details{box-shadow:none;border:1px solid var(--line)}
  h2{page-break-after:avoid}
}
"""


def render_kpis(data):
    summary = data["summary"]
    gpa = summary.get("gpa")
    scale = summary.get("gpaScale") or 4.0
    pct = max(0.0, min(1.0, (gpa or 0) / scale)) if gpa is not None else 0.0
    circumference = 2 * 3.1415926 * 58
    offset = circumference * (1 - pct)

    earned = summary.get("earnedCredits")
    required = summary.get("requiredCredits")
    credit_pct = 0.0
    if earned is not None and required:
        credit_pct = max(0.0, min(1.0, earned / required))

    fail_count = len(data["failures"])

    return """
<div class="grid kpis">
  <div class="card kpi gpa">
    <div>
      <div class="label">平均学分绩点</div>
      <div class="value">%s<span style="font-size:14px;color:var(--muted);font-weight:500"> / %s</span></div>
      <div class="hint">系统口径 %s 分制</div>
    </div>
    <svg class="ring" viewBox="0 0 140 140" aria-hidden="true">
      <circle class="ring-bg" cx="70" cy="70" r="58"></circle>
      <circle class="ring-fg" cx="70" cy="70" r="58"
        stroke-dasharray="%.1f" stroke-dashoffset="%.1f"></circle>
    </svg>
  </div>
  <div class="card kpi">
    <div class="label">已获得学分</div>
    <div class="value">%s</div>
    <div class="hint">%s</div>
    <div class="bar-track"><div class="bar-fill" style="width:%.1f%%"></div></div>
  </div>
  <div class="card kpi">
    <div class="label">加权平均分</div>
    <div class="value">%s</div>
    <div class="hint">共 %d 门课程</div>
  </div>
  <div class="card kpi">
    <div class="label">挂科 / 重修</div>
    <div class="value">%d</div>
    <div class="hint">门课程需要关注</div>
  </div>
</div>
""" % (
        fmt(gpa, 2), fmt(scale, 0), fmt(scale, 0),
        circumference, offset,
        fmt(earned, 1), ("应修 %s 学分" % fmt(required, 1)) if required else "应修学分未获取",
        credit_pct * 100,
        fmt(summary.get("avgScore"), 1), summary.get("totalCourses") or 0,
        fail_count,
    )


def render_semesters(data):
    semesters = data["semesters"]
    if not semesters:
        return '<div class="card empty">暂无学期数据</div>'
    scale = data["summary"].get("gpaScale") or 4.0
    blocks = []
    for semester in semesters:
        gpa = semester.get("gpa")
        height = max(4.0, min(132.0, (gpa or 0) / scale * 132.0)) if gpa is not None else 4.0
        blocks.append("""
    <div class="term">
      <div class="bar-box"><div class="bar" style="height:%.1fpx"></div></div>
      <div class="t-val">%s</div>
      <div class="t-name">%s · %s 学分</div>
    </div>""" % (height, fmt(gpa, 2), esc(semester["term"]), fmt(semester.get("credits"), 1)))
    return '<div class="card"><div class="trend">%s</div></div>' % "".join(blocks)


def render_failures(data):
    failures = data["failures"]
    if not failures:
        return '<div class="card empty">无挂科与重修记录</div>'
    rows = []
    for item in failures:
        status = item["status"]
        cls = "ok" if status == "已通过" else ("warn" if status == "重修中" else "bad")
        rows.append("""
      <tr class="fail"><td>%s</td><td>%s</td><td class="num">%s</td><td class="num">%s</td>
      <td class="num">%d</td><td><span class="chip %s">%s</span></td><td>%s</td></tr>""" % (
            esc(item["term"]), esc(item["name"]), fmt(item["credit"], 1),
            fmt(item["score"], 0), item["attempts"], cls, esc(status), esc(item["note"])))
    return """
<div class="card" style="padding:8px 6px">
  <table>
    <thead><tr><th>学期</th><th>课程</th><th class="num">学分</th><th class="num">成绩</th>
    <th class="num">修读次数</th><th>状态</th><th>说明</th></tr></thead>
    <tbody>%s</tbody>
  </table>
</div>""" % "".join(rows)


def _plan_categories(plan):
    """把培养方案分类展开为一层列表，子类名前加缩进。"""
    result = []
    for cat in plan.get("categories") or []:
        result.append(cat)
        for child in cat.get("children") or []:
            item = dict(child)
            item["name"] = "　└ " + item.get("name", "")
            item["kind"] = cat.get("kind", "选修")
            result.append(item)
    return result


def fmt_credit(value):
    v = num(value)
    if v is None:
        return "—"
    if 0 < v < 1:
        return ("%.2f" % v).rstrip("0").rstrip(".")
    return fmt(v, 1)


def _term_label(term):
    match = re.match(r"(\d{4})-(\d{4})-(\d)", str(term or ""))
    if match:
        return "%s-%s 第%s学期" % (match.group(1), match.group(2), match.group(3))
    return str(term or "待定")


def render_plan(data):
    plan = data.get("plan")
    if not plan:
        return ""
    rows = []
    for cat in _plan_categories(plan):
        required = num(cat.get("required")) or 0.0
        earned = num(cat.get("earned")) or 0.0
        gap = max(0.0, required - earned)
        pct = min(100.0, earned / required * 100.0) if required else 100.0
        if gap <= 0:
            chip, label = "ok", "已完成"
        elif earned > 0:
            chip, label = "warn", "缺 %.1f" % gap
        else:
            chip, label = "bad", "未开始"
        note = cat.get("note") or ""
        rows.append("""
      <tr><td>%s</td><td class="num">%s</td><td class="num">%s</td>
      <td class="num">%s</td><td><span class="chip %s">%s</span>%s</td></tr>""" % (
            esc(cat.get("name")), fmt(required, 1), fmt(earned, 1), fmt(gap, 1),
            chip, label, ("<div class='empty' style='padding:2px 0'>%s</div>" % esc(note)) if note else ""))
    total_required = num(plan.get("requiredTotal"))
    total_earned = num(plan.get("earnedTotal"))
    total_note = ""
    if total_required and total_earned is not None:
        total_note = " <small>总进度 %s / %s 学分（%.1f%%）</small>" % (
            fmt(total_earned, 1), fmt(total_required, 1), total_earned / total_required * 100.0)
    return """
<div class="card" style="padding:8px 6px">
  <table>
    <thead><tr><th>课程类别</th><th class="num">要求</th><th class="num">已获</th>
    <th class="num">缺口</th><th>状态</th></tr></thead>
    <tbody>%s</tbody>
  </table>
</div>""" % "".join(rows) + (("<div class='empty'>%s</div>" % total_note) if total_note else "")


def render_gaps(data):
    plan = data.get("plan")
    if not plan:
        return ""
    retake, groups = [], OrderedDict()
    for cat in _plan_categories(plan):
        required = num(cat.get("required")) or 0.0
        earned = num(cat.get("earned")) or 0.0
        gap = required - earned
        if gap <= 0:
            continue
        for course in cat.get("courses") or []:
            status = course.get("status")
            if status not in ("未修", "未过", "在修"):
                continue
            if status == "未过":
                retake.append((cat.get("name"), course))
            elif status == "未修":
                groups.setdefault(course.get("term") or "待定", []).append((cat.get("name"), course))

    blocks = []
    if retake:
        items = "".join(
            "<div class='item'><div class='t'>%s · %s</div><div class='d'>%s 学分 · 未通过，需重修</div></div>"
            % (esc(name), esc(course.get("name")), fmt_credit(course.get("credit")))
            for name, course in retake)
        blocks.append("<div class='list'>%s</div>" % items)

    for term in sorted(groups, key=term_key):
        rows = []
        for name, course in groups[term]:
            rows.append("""
      <tr><td>%s</td><td>%s</td><td class="num">%s</td><td>%s</td></tr>""" % (
                esc(course.get("name")), esc(name), fmt_credit(course.get("credit")),
                esc(_term_label(term))))
        blocks.append("""
<div class="card" style="padding:8px 6px;margin-bottom:12px">
  <div style="padding:10px 12px 6px;font-weight:600;font-size:14px">%s</div>
  <table><thead><tr><th>课程</th><th>类别</th><th class="num">学分</th><th>建议学期</th></tr></thead>
  <tbody>%s</tbody></table>
</div>""" % (esc(_term_label(term)), "".join(rows)))

    if not blocks:
        return '<div class="card empty">培养方案已全部完成</div>'
    return "".join(blocks)


def render_advice(data):
    plan = data.get("plan")
    if not plan:
        return ""
    next_term = plan.get("nextTerm") or ""
    cards = []

    for cat in _plan_categories(plan):
        required = num(cat.get("required")) or 0.0
        earned = num(cat.get("earned")) or 0.0
        gap = required - earned
        courses = [c for c in (cat.get("courses") or []) if c.get("term") == next_term
                   and c.get("status") in ("未修", "未过")]
        if not courses:
            continue
        lines = []
        if gap <= 0:
            for course in courses:
                lines.append("<li><span class='chip ok'>可退</span> %s（%s 学分）— 该类学分已满足</li>"
                             % (esc(course.get("name")), fmt_credit(course.get("credit"))))
        elif cat.get("kind") in ("必修", "实践"):
            for course in courses:
                lines.append("<li><span class='chip bad'>必须保留</span> %s（%s 学分）— 必修缺口 %.1f 学分</li>"
                             % (esc(course.get("name")), fmt_credit(course.get("credit")), gap))
        else:
            needed = gap
            for course in sorted(courses, key=lambda c: num(c.get("credit")) or 0.0):
                credit = num(course.get("credit")) or 0.0
                if needed > 0:
                    lines.append("<li><span class='chip warn'>建议保留</span> %s（%s 学分）</li>"
                                 % (esc(course.get("name")), fmt_credit(credit)))
                    needed -= credit
                else:
                    lines.append("<li><span class='chip ok'>可退</span> %s（%s 学分）— 超出缺口部分</li>"
                                 % (esc(course.get("name")), fmt_credit(credit)))
            if needed > 0:
                lines.append("<li><span class='chip info'>需补选</span> 还需 %s 学分，请从该类别其他课程中补足</li>" % fmt_credit(needed))
        cards.append("""
  <div class="card" style="margin-bottom:12px">
    <div style="font-weight:600;font-size:14px;margin-bottom:8px">%s <span class="chip %s">%s</span></div>
    <ul style="margin:0;padding-left:18px;font-size:13.5px;line-height:1.9">%s</ul>
  </div>""" % (esc(cat.get("name")), "ok" if gap <= 0 else "warn",
                "已满足" if gap <= 0 else "差 %.1f 学分" % gap, "".join(lines)))

    if not cards:
        return '<div class="card empty">下学期无需要调整的课程</div>'
    return ("<div class='empty'>以下建议针对 %s，基于当前培养方案缺口与在修课程推算，最终以选课系统与教务老师确认为准。</div>"
            % esc(_term_label(next_term))) + "".join(cards)


def render_courses(data):
    grouped = data["coursesByTerm"]
    if not grouped:
        return '<div class="card empty">暂无课程明细</div>'
    blocks = []
    for term in reversed(list(grouped.keys())):
        items = grouped[term]
        rows = []
        for course in items:
            state = "通过" if course["pass"] is True else ("未通过" if course["pass"] is False else "—")
            chip = "ok" if course["pass"] is True else ("bad" if course["pass"] is False else "info")
            rows.append("""
        <tr class="%s"><td>%s</td><td>%s</td><td>%s</td><td class="num">%s</td>
        <td class="num">%s</td><td class="num">%s</td><td>%s</td><td><span class="chip %s">%s</span></td></tr>""" % (
                "fail" if course["pass"] is False else "",
                esc(course["name"]), esc(course["type"] or "—"), esc(course["examType"] or "—"),
                fmt(course["credit"], 1), esc(course["scoreText"] or fmt(course["score"], 0)),
                fmt(course["gpa"], 2), esc("重修" if course["retake"] else "—"),
                chip, esc(state)))
        gpa = next((s.get("gpa") for s in data["semesters"] if s["term"] == term), None)
        blocks.append("""
  <details>
    <summary><span>%s</span><span class="meta">%d 门 · %s 学分 · GPA %s</span></summary>
    <div class="inner">
      <table>
        <thead><tr><th>课程</th><th>性质</th><th>考核</th><th class="num">学分</th>
        <th class="num">成绩</th><th class="num">绩点</th><th>重修</th><th>状态</th></tr></thead>
        <tbody>%s</tbody>
      </table>
    </div>
  </details>""" % (esc(term), len(items), fmt(sum(c["credit"] for c in items), 1), fmt(gpa, 2), "".join(rows)))
    return "".join(blocks)


def build_html(data, path):
    meta = data["meta"]
    summary = data["summary"]

    title = "%s 学业情况统计报告" % (meta.get("school") or "北京工业大学")
    who = " · ".join([x for x in [
        meta.get("studentName"),
        meta.get("major"),
        meta.get("grade"),
        ("学号 " + short_student_id(meta.get("studentId"))) if meta.get("studentId") else "",
    ] if x])

    note = ""
    delta = summary.get("delta")
    if delta is not None and abs(delta) > 0.02:
        note = ('<div class="note">数据核对：系统 GPA 为 %s，按课程明细按学分加权复算为 %s，差异 %+.2f；'
                '报告以系统值为准，建议在教务系统中核对等级成绩或免修课程。</div>') % (
            fmt(summary.get("gpa"), 2), fmt(summary.get("recalcGpa"), 2), delta)

    collected = meta.get("collectedAt") or ""
    demo_note = ""
    if meta.get("demo"):
        demo_note = ('<div class="note" style="margin:0 4px 16px">示例数据，仅用于演示报告效果，'
                     '不代表真实学生成绩。</div>')

    body = """
<div class="wrap">
  <header class="hero">
    <div class="eyebrow">Academic Report</div>
    <h1>%s</h1>
    <div class="sub">%s</div>
    <div class="sub" style="margin-top:4px">统计范围：%s · 采集时间：%s</div>
  </header>
  %s
  %s
  %s
  <h2 id="plan">培养方案进度</h2>
  %s
  <h2 id="gaps">还差哪些课 <small>按建议修读学期</small></h2>
  %s
  <h2 id="advice">下学期选课与退课建议</h2>
  %s
  <h2 id="failures">挂科与重修</h2>
  %s
  <h2 id="courses">课程明细 <small>按学期倒序，可展开</small></h2>
  %s
  %s
  <footer>
    数据来源：北京工业大学教务系统（只读采集）；采集时间 %s。<br>
    本报告由 bjut-academic-report 生成，数字以教务系统为准。
  </footer>
</div>
""" % (
        esc(title), esc(who), esc(meta.get("semesters") or "全部学期"), esc(collected),
        demo_note,
        render_kpis(data),
        '<h2 id="trend">学期 GPA 趋势</h2>' + render_semesters(data),
        render_plan(data),
        render_gaps(data),
        render_advice(data),
        render_failures(data),
        render_courses(data),
        note,
        esc(collected),
    )

    document = """<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>%s</title>
<style>%s</style>
</head>
<body>
%s
</body>
</html>
""" % (esc(title), CSS, body)

    with open(path, "w", encoding="utf-8") as handle:
        handle.write(document)
    return path


# ---------------------------------------------------------------- Excel

def build_excel(data, path):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
        from openpyxl.utils import get_column_letter
        from openpyxl.chart import BarChart, Reference
    except ImportError:
        print("WARN: 未安装 openpyxl，已跳过 Excel。安装后重跑：python3 -m pip install openpyxl")
        return None

    dark = "1D1D1F"
    blue = "0071E3"
    light = "F5F5F7"
    red_bg = "FFF1F0"
    red_font = "C81E1E"

    header_fill = PatternFill("solid", fgColor=dark)
    header_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style="thin", color="E5E5EA")
    border = Border(bottom=thin)
    title_font = Font(bold=True, size=18)
    sub_font = Font(color="6E6E73", size=11)

    workbook = Workbook()

    def style_header(sheet, row, count):
        for col in range(1, count + 1):
            cell = sheet.cell(row=row, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        sheet.row_dimensions[row].height = 22

    def autosize(sheet, min_width=10, max_width=44):
        for column in sheet.columns:
            letter = get_column_letter(column[0].column)
            width = 0
            for cell in column:
                if cell.value is None:
                    continue
                text = str(cell.value)
                size = sum(2 if ord(ch) > 127 else 1 for ch in text)
                width = max(width, size)
            sheet.column_dimensions[letter].width = min(max(width + 3, min_width), max_width)

    def write_title(sheet, text, subtitle, span):
        sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=span)
        cell = sheet.cell(row=1, column=1, value=text)
        cell.font = title_font
        cell.alignment = Alignment(vertical="center")
        sheet.row_dimensions[1].height = 32
        sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=span)
        cell = sheet.cell(row=2, column=1, value=subtitle)
        cell.font = sub_font
        sheet.sheet_view.showGridLines = False

    meta = data["meta"]
    summary = data["summary"]
    subtitle = " · ".join([x for x in [
        meta.get("studentName"), meta.get("major"), meta.get("grade"),
        ("学号 " + short_student_id(meta.get("studentId"))) if meta.get("studentId") else "",
        ("采集于 " + meta["collectedAt"]) if meta.get("collectedAt") else "",
    ] if x])

    # --- 概览
    overview = workbook.active
    overview.title = "概览"
    write_title(overview, "北京工业大学 学业情况统计", subtitle, 6)

    overview["A4"] = "核心指标"
    overview["A4"].font = Font(bold=True, size=13)
    overview["A6"] = "指标"
    overview["B6"] = "数值"
    style_header(overview, 6, 2)

    fail_count = len(data["failures"])
    kpis = [
        ("平均学分绩点", summary.get("gpa"), "0.00"),
        ("绩点制", summary.get("gpaScale"), "0"),
        ("加权平均分", summary.get("avgScore"), "0.0"),
        ("已获得学分", summary.get("earnedCredits"), "0.0"),
        ("应修学分", summary.get("requiredCredits"), "0.0"),
        ("课程门数", summary.get("totalCourses"), "0"),
        ("挂科/重修门数", fail_count, "0"),
    ]
    row = 7
    for label, value, number_format in kpis:
        overview.cell(row=row, column=1, value=label).border = border
        cell = overview.cell(row=row, column=2, value=value)
        cell.number_format = number_format
        cell.alignment = Alignment(horizontal="right")
        cell.border = border
        row += 1

    # --- 培养方案与选课
    plan = data.get("plan")
    if plan:
        plan_sheet = workbook.create_sheet("培养方案与选课")
        write_title(plan_sheet, "培养方案进度与选课建议", subtitle, 5)
        heads = ["课程类别", "要求学分", "已获学分", "缺口", "状态"]
        for index, head in enumerate(heads, 1):
            plan_sheet.cell(row=4, column=index, value=head)
        style_header(plan_sheet, 4, len(heads))
        row = 5
        for cat in _plan_categories(plan):
            required = num(cat.get("required")) or 0.0
            earned = num(cat.get("earned")) or 0.0
            gap = max(0.0, required - earned)
            values = [cat.get("name"), required, earned, gap, "已完成" if gap <= 0 else "缺 %.1f" % gap]
            for index, value in enumerate(values, 1):
                cell = plan_sheet.cell(row=row, column=index,
                                       value=safe_text(value) if isinstance(value, str) else value)
                cell.border = border
                if index in (2, 3, 4):
                    cell.number_format = "0.0"
            row += 1

        row += 1
        plan_sheet.cell(row=row, column=1, value="还差哪些课").font = Font(bold=True, size=12)
        row += 1
        for index, head in enumerate(["课程", "类别", "学分", "建议学期", "状态"], 1):
            plan_sheet.cell(row=row, column=index, value=head)
        style_header(plan_sheet, row, 5)
        row += 1
        for cat in _plan_categories(plan):
            required = num(cat.get("required")) or 0.0
            earned = num(cat.get("earned")) or 0.0
            if required - earned <= 0:
                continue
            for course in cat.get("courses") or []:
                if course.get("status") not in ("未修", "未过"):
                    continue
                values = [course.get("name"), cat.get("name"), num(course.get("credit")) or 0.0,
                          _term_label(course.get("term")), course.get("status")]
                for index, value in enumerate(values, 1):
                    cell = plan_sheet.cell(row=row, column=index,
                                           value=safe_text(value) if isinstance(value, str) else value)
                    cell.border = border
                    if index == 3:
                        cell.number_format = "0.0#"
                row += 1
        autosize(plan_sheet)

    # --- 学期汇总
    semester_sheet = workbook.create_sheet("学期汇总")
    write_title(semester_sheet, "学期汇总", subtitle, 6)
    heads = ["学期", "GPA", "加权平均分", "修读学分", "获得学分", "课程数"]
    for index, head in enumerate(heads, 1):
        semester_sheet.cell(row=4, column=index, value=head)
    style_header(semester_sheet, 4, len(heads))

    row = 5
    for semester in data["semesters"]:
        values = [
            semester["term"], semester.get("gpa"), semester.get("avgScore"),
            semester.get("credits"), semester.get("earnedCredits"), semester.get("courses"),
        ]
        for index, value in enumerate(values, 1):
            cell = semester_sheet.cell(row=row, column=index,
                                       value=safe_text(value) if isinstance(value, str) else value)
            cell.border = border
            if index in (2, 3):
                cell.number_format = "0.00"
            elif index in (4, 5):
                cell.number_format = "0.0"
        row += 1

    if data["semesters"]:
        chart = BarChart()
        chart.type = "col"
        chart.style = 10
        chart.title = "各学期 GPA"
        chart.y_axis.title = "GPA"
        chart.height = 7.5
        chart.width = 14
        chart.legend = None
        last_row = 4 + len(data["semesters"])
        chart.add_data(Reference(semester_sheet, min_col=2, min_row=4, max_row=last_row), titles_from_data=True)
        chart.set_categories(Reference(semester_sheet, min_col=1, min_row=5, max_row=last_row))
        overview.add_chart(chart, "H6")

    autosize(semester_sheet)

    # --- 课程明细
    course_sheet = workbook.create_sheet("课程明细")
    write_title(course_sheet, "课程明细", subtitle, 10)
    course_heads = ["学期", "课程代码", "课程名称", "课程性质", "学分", "成绩", "绩点", "考试性质", "重修", "状态"]
    for index, head in enumerate(course_heads, 1):
        course_sheet.cell(row=4, column=index, value=head)
    style_header(course_sheet, 4, len(course_heads))

    row = 5
    for course in data["courses"]:
        state = "通过" if course["pass"] is True else ("未通过" if course["pass"] is False else "—")
        values = [
            course["term"], course["code"], course["name"], course["type"], course["credit"],
            course["scoreText"] or course["score"], course["gpa"], course["examType"],
            "是" if course["retake"] else "", state,
        ]
        for index, value in enumerate(values, 1):
            cell = course_sheet.cell(row=row, column=index,
                                     value=safe_text(value) if isinstance(value, str) else value)
            cell.border = border
            if index == 5:
                cell.number_format = "0.0"
            elif index == 7:
                cell.number_format = "0.00"
            elif index == 6 and isinstance(value, (int, float)):
                cell.number_format = "0"
        if course["pass"] is False:
            for index in range(1, len(course_heads) + 1):
                cell = course_sheet.cell(row=row, column=index)
                cell.fill = PatternFill("solid", fgColor=red_bg)
                cell.font = Font(color=red_font)
        row += 1

    if data["courses"]:
        autosize(course_sheet)
        course_sheet.freeze_panes = "A5"
        course_sheet.auto_filter.ref = "A4:J%d" % (row - 1)

    # --- 挂科与重修
    fail_sheet = workbook.create_sheet("挂科与重修")
    write_title(fail_sheet, "挂科与重修", subtitle, 7)
    fail_heads = ["学期", "课程名称", "学分", "成绩", "修读次数", "状态", "说明"]
    for index, head in enumerate(fail_heads, 1):
        fail_sheet.cell(row=4, column=index, value=head)
    style_header(fail_sheet, 4, len(fail_heads))

    row = 5
    for item in data["failures"]:
        values = [item["term"], item["name"], item["credit"], item["score"], item["attempts"], item["status"], item["note"]]
        for index, value in enumerate(values, 1):
            cell = fail_sheet.cell(row=row, column=index,
                                   value=safe_text(value) if isinstance(value, str) else value)
            cell.border = border
            if index == 3:
                cell.number_format = "0.0"
        row += 1
    if not data["failures"]:
        fail_sheet.cell(row=5, column=1, value="无挂科与重修记录").font = sub_font
    autosize(fail_sheet)

    workbook.save(path)
    return path


# ---------------------------------------------------------------- 主流程

def main():
    parser = argparse.ArgumentParser(description="生成 BJUT 学业情况统计 Excel 与 HTML 报告")
    parser.add_argument("--input", required=True, help="采集数据 data.json")
    parser.add_argument("--outdir", required=True, help="输出目录")
    parser.add_argument("--name", default="学业情况统计", help="输出文件名（不含扩展名）")
    args = parser.parse_args()

    with open(args.input, "r", encoding="utf-8") as handle:
        raw = json.load(handle)
    data = normalize(raw)

    os.makedirs(args.outdir, exist_ok=True)
    html_path = os.path.join(args.outdir, args.name + ".html")
    xlsx_path = os.path.join(args.outdir, args.name + ".xlsx")

    build_html(data, html_path)
    xlsx_result = build_excel(data, xlsx_path)

    summary = data["summary"]
    print(json.dumps({
        "html": html_path,
        "xlsx": xlsx_result or "",
        "gpa": summary.get("gpa"),
        "earnedCredits": summary.get("earnedCredits"),
        "courses": len(data["courses"]),
        "failures": len(data["failures"]),
        "warnings": len(data["warnings"]),
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
