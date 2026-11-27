# -*- coding: utf-8 -*-
"""审批流：从源单审批详情 loadData 解析结构化记录，并渲染 PNG。

数据来源（2026-10-19 实测，两类源单通用）：
  源单表单 pageId + dlkf_er_eimbursebill selectTab(tabap_approvede, temporaryrecord)
  + dlkf_er_eimbursebill loadData → approvalRecordItems
"""
import json
import re
from datetime import datetime
from pathlib import Path

# 状态颜色
_GREEN = (5, 150, 105)
_RED = (220, 38, 38)
_BLUE = (37, 99, 235)
_GRAY = (107, 114, 128)
_DARK = (17, 24, 39)
_TEXT = (55, 65, 81)
_LIGHT = (229, 231, 235)


def find_record_items(resp):
    """在 loadData 响应中递归找 approvalRecordItems 列表。"""
    def walk(o):
        if isinstance(o, dict):
            v = o.get("approvalRecordItems")
            if isinstance(v, list):
                return v
            for x in o.values():
                r = walk(x)
                if r is not None:
                    return r
        elif isinstance(o, list):
            for x in o:
                r = walk(x)
                if r is not None:
                    return r
        elif isinstance(o, str):
            s = o.strip()
            if s[:1] in "[{":
                try:
                    r = walk(json.loads(s))
                    if r is not None:
                        return r
                except Exception:
                    pass
        return None
    return walk(resp)


def _s(x):
    return re.sub(r"\s+", " ", str(x or "")).strip()


def normalize(items):
    """approvalRecordItems → [{activity, rule, decision, steps:[...]}]。"""
    out = []
    for g in items or []:
        children = g.get("children") or []
        name = _s(g.get("activityName"))
        if not name and children:
            c0 = children[0]
            name = _s(c0.get("activityName") or c0.get("originalActivityName")
                      or c0.get("subactivityname"))
        steps = []
        for c in children:
            steps.append({
                "assignee": _s(c.get("assignee")),
                "time": _s(c.get("time")),
                "result": _s(c.get("result")),
                "message": _s(c.get("message")),
                "decision": _s(c.get("decisionType")),
                "sub": _s(c.get("subactivityname")),
                "activity": _s(c.get("activityName") or c.get("originalActivityName")),
            })
        out.append({
            "activity": name,
            "rule": _s(g.get("throughRule")),
            "decision": _s(g.get("groupDecisionType")),
            "steps": steps,
        })
    return out


def _font(size, bold=False):
    from PIL import ImageFont
    candidates = [r"C:\Windows\Fonts\msyhbd.ttc" if bold else r"C:\Windows\Fonts\msyh.ttc",
                  r"C:\Windows\Fonts\msyh.ttc",
                  r"C:\Windows\Fonts\simhei.ttf",
                  r"C:\Windows\Fonts\simsun.ttc"]
    for p in candidates:
        try:
            if Path(p).exists():
                return ImageFont.truetype(p, size)
        except Exception:
            pass
    return ImageFont.load_default()


def _wrap(draw, text, font, max_width):
    if not text:
        return []
    lines = []
    cur = ""
    for ch in text:
        if ch == "\n":
            lines.append(cur)
            cur = ""
            continue
        test = cur + ch
        if draw.textlength(test, font=font) <= max_width:
            cur = test
        else:
            if cur:
                lines.append(cur)
            cur = ch
    if cur:
        lines.append(cur)
    return lines


def _status_color(decision, result=""):
    d = (decision or "").lower()
    r = result or ""
    if d in ("reject", "refuse", "disagree") or "驳回" in r or "不通过" in r:
        return _RED
    if d == "completed" or "审批完成" in r:
        return _BLUE
    if d in ("approve", "pass", "agree") or "同意" in r or "通过" in r:
        return _GREEN
    return _GRAY


def _decision_label(g):
    d = (g.get("decision") or "").lower()
    return {"approve": "已通过", "completed": "已完成", "submit": "",
            "reject": "已驳回"}.get(d, "")


def render_png(groups, company, voucher, period, path):
    """渲染审批流 PNG；返回 path。"""
    from PIL import Image, ImageDraw

    W = 1180
    pad = 44
    font_title = _font(30, bold=True)
    font_sub = _font(19)
    font_group = _font(23, bold=True)
    font_rule = _font(18)
    font_step = _font(21)
    font_msg = _font(19)

    # 预计算高度
    tmp = Image.new("RGB", (W, 10), "white")
    d0 = ImageDraw.Draw(tmp)
    content_w = W - 2 * pad
    y = pad + 46 + 30 + 14
    for g in groups:
        name = g.get("activity") or "审批"
        y += 38
        if g.get("rule"):
            y += 26
        for s in g.get("steps") or []:
            y += 32
            msg = s.get("message") or ""
            if msg and msg not in (s.get("result"), "同意"):
                y += 26 * len(_wrap(d0, msg, font_msg, content_w - 60))
        y += 22
    H = y + pad

    img = Image.new("RGB", (W, max(240, H)), "white")
    draw = ImageDraw.Draw(img)
    # 标题
    draw.text((pad, pad - 6), f"{company}  {voucher}  审批流", font=font_title, fill=_DARK)
    draw.text((pad, pad + 42),
              f"期间: {period or '?'}    生成时间: {datetime.now():%Y-%m-%d %H:%M:%S}",
              font=font_sub, fill=_GRAY)
    yy = pad + 46 + 30 + 18

    for gi, g in enumerate(groups):
        name = g.get("activity") or "审批"
        color = _status_color(g.get("decision"))
        draw.ellipse([pad, yy + 8, pad + 12, yy + 20], fill=color)
        draw.text((pad + 24, yy), name, font=font_group, fill=_DARK)
        label = _decision_label(g)
        if label:
            draw.text((W - pad - 90, yy + 3), label, font=font_rule, fill=color)
        yy += 38
        if g.get("rule"):
            draw.text((pad + 24, yy), g["rule"], font=font_rule, fill=_GRAY)
            yy += 26
        for s in g.get("steps") or []:
            result = s.get("result") or ""
            sub = s.get("sub") or ""
            head = " / ".join([x for x in (s.get("assignee"), sub, result) if x])
            draw.text((pad + 24, yy), head, font=font_step,
                      fill=_status_color(s.get("decision"), result))
            if s.get("time"):
                tw = draw.textlength(s["time"], font=font_rule)
                draw.text((W - pad - tw, yy + 4), s["time"], font=font_rule, fill=_GRAY)
            yy += 32
            msg = s.get("message") or ""
            if msg and msg not in (result, "同意"):
                for line in _wrap(draw, msg, font_msg, content_w - 60):
                    draw.text((pad + 40, yy), line, font=font_msg, fill=_TEXT)
                    yy += 26
        draw.line([pad, yy + 6, W - pad, yy + 6], fill=_LIGHT, width=1)
        yy += 22

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    img.save(path, "PNG")
    return path


def write_json(groups, path):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(groups, ensure_ascii=False, indent=1), encoding="utf-8")
    return path
