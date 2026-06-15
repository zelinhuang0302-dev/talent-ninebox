#!/usr/bin/env python3
"""Generate 50 demo talent review records (271 ratios) for colleague testing."""

from __future__ import annotations

import json
import random
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from openpyxl import Workbook
from server import DataStore, GRID_LABELS

random.seed(20260615)

GRID_LABELS_ZH = {value: key for key, value in GRID_LABELS.items()}

SURNAMES = list("赵钱孙李周吴郑王冯陈褚卫蒋沈韩杨朱秦尤许何吕施张孔曹严华金魏陶姜")
GIVEN = list("伟芳娜敏静丽强磊洋勇军杰娟涛明超秀英华慧建平刚桂兰")

DEPTS = [
    "三七游戏-研发事业群/孵化一部/吸沙项目组/服务端程序组",
    "三七游戏-研发事业群/孵化一部/吸沙项目组/客户端程序组",
    "三七游戏-研发事业群/引擎中心/渲染组",
    "三七游戏-研发事业群/平台部/数据中台组",
    "三七游戏-发行事业群/国内发行部/渠道运营组",
    "三七游戏-发行事业群/海外发行部/本地化组",
    "三七游戏-美术中心/角色原画组",
    "三七游戏-美术中心/场景组",
    "三七互娱-人力资源行政中心/组织发展部",
    "三七互娱-战略管理中心/战略投资部",
]

LEVELS = ["P4", "P5", "P5", "P6", "P6", "P6", "P7", "P7", "P8", "P9"]
GROUPS = ["干部"] * 15 + ["校招"] * 5 + ["-"] * 30

# 789:456:123 = 2:7:1  →  10 : 35 : 5
GRIDS = [9, 9, 8, 8, 8, 8, 7, 7, 7, 7] + [5] * 15 + [6] * 10 + [4] * 10 + [3, 3, 2, 2, 1]

# 绩效等级 271
PERF_BANDS = ["高"] * 10 + ["中"] * 35 + ["低"] * 5
PERF_ANNUAL = {"高": "A", "中": "B", "低": "C"}

LEADERSHIP_DIMS = [
    ("实施战略", "打造团队", "勇于创新", "追求卓越"),
    ("推动计划", "推动协作", "数据高效", "结果导向"),
]

AI_ASSIGNMENTS = (
    [("L4", "L4", "AI KOL")] * 5
    + [("L3", "L3", "AI潜力股")] * 15
    + [("L3", "L2", "AI待提升者")] * 5
    + [("L2", "L3", "AI待提升者")] * 3
    + [("L2", "L2", "AI无成长者")] * 4
    + [("L1", "L2", "AI无成长者")] * 3
    + [("", "", "")] * 15
)

INCENTIVES = ["晋升/任命", "奖金/调薪", "重点培养", "轮岗历练", ""]
DEV_ADVICE = ["IDP个人发展规划", "导师制", "项目历练", "跨部门协作", ""]

HISTORY_TEMPLATES = {
    "star": ["8绩效之星", "7潜力之星", "9超级明星"],
    "core": ["5中坚力量", "5中坚力量", "6熟练员工"],
    "risk": ["3基本胜任", "2差距员工", "1问题员工"],
    "growth_risk": ["6熟练员工", "3基本胜任", "2差距员工"],
    "mixed": ["5中坚力量", "7潜力之星", "5中坚力量"],
}


def grid_label(n: int) -> str:
    return GRID_LABELS.get(n, f"{n}")


def make_name(index: int) -> str:
    return f"{random.choice(SURNAMES)}{random.choice(GIVEN)}{index:02d}"


def leadership_scores(low: bool = False) -> tuple[list[tuple[str, float]], float]:
    dims = random.choice(LEADERSHIP_DIMS)
    scores = []
    for dim in dims:
        if low:
            score = round(random.uniform(2.8, 3.4), 2)
        else:
            score = round(random.uniform(3.8, 4.7), 2)
        scores.append((dim, score))
    return scores, round(sum(s for _, s in scores) / len(scores), 2)


def build_rows() -> list[dict]:
    indices = list(range(50))
    random.shuffle(indices)

    perf_by_idx = {}
    for i, band in zip(indices[:50], PERF_BANDS):
        perf_by_idx[i] = band

    low_lead_indices = set(random.sample([i for i, g in enumerate(GROUPS) if g == "干部"], 5))

    growth_warn_indices = set()
    for i, grid in enumerate(GRIDS):
        if grid <= 3:
            growth_warn_indices.add(i)
    for i, grid in enumerate(GRIDS):
        if grid == 6 and len(growth_warn_indices) < 10:
            growth_warn_indices.add(i)
    for i, band in perf_by_idx.items():
        if band == "低":
            growth_warn_indices.add(i)

    rows = []
    for i in range(50):
        grid = GRIDS[i]
        band = perf_by_idx[i]
        group = GROUPS[i]
        is_cadre = group == "干部"
        low_lead = i in low_lead_indices and is_cadre

        original_grid = grid
        calibrated_grid = grid
        if i < 5 and grid in (4, 5, 6):
            calibrated_grid = min(9, grid + random.choice([1, 2]))
        elif i in (10, 11) and grid in (7, 8):
            calibrated_grid = max(1, grid - 1)

        if grid >= 7:
            history = "/".join(HISTORY_TEMPLATES["star"])
        elif grid >= 4:
            history = "/".join(HISTORY_TEMPLATES["mixed"])
        elif i in growth_warn_indices:
            history = "/".join(HISTORY_TEMPLATES["growth_risk"])
        else:
            history = "/".join(HISTORY_TEMPLATES["risk"])

        ai_thinking, ai_app, ai_tag = AI_ASSIGNMENTS[i]
        if ai_thinking and ai_app:
            if ai_thinking <= "L2" or ai_app <= "L2":
                ai_tag = "AI无成长者"
            elif ai_thinking >= "L4" and ai_app >= "L3":
                ai_tag = "AI KOL"
            elif ai_thinking >= "L3" and ai_app >= "L3":
                ai_tag = "AI潜力股"
            else:
                ai_tag = "AI待提升者"

        no_growth = "是" if i in growth_warn_indices else "否"
        if band == "低" and no_growth == "否" and random.random() < 0.6:
            no_growth = "是"

        lead_detail, lead_avg = ([], 0.0)
        cadre_quality = ""
        if is_cadre:
            lead_detail, lead_avg = leadership_scores(low=low_lead)
            cadre_quality = round(random.uniform(3.2, 4.6) if low_lead else random.uniform(4.0, 4.8), 2)

        potential = "高" if grid >= 7 else ("中" if grid >= 4 else "低")
        potential_score = round(3.5 + (grid - 5) * 0.15 + random.uniform(-0.2, 0.2), 2)

        row = {
            "群体": group,
            "姓名": make_name(i + 1),
            "组织全称": DEPTS[i % len(DEPTS)],
            "职级": LEVELS[i % len(LEVELS)],
            "年龄": str(random.randint(24, 45)),
            "司龄": str(round(random.uniform(0.5, 12.0), 1)),
            "创新": random.randint(3, 5),
            "进取": random.randint(3, 5),
            "分享": random.randint(3, 5),
            "尊重": random.randint(3, 5),
            "知识及技能": round(random.uniform(3.5, 4.8), 2) if not is_cadre else "",
            "干部品质": cadre_quality,
            "成就欲": random.randint(2, 5) if not is_cadre else "",
            "韧性": random.randint(2, 5) if not is_cadre else "",
            "谦逊好学": random.randint(2, 5) if not is_cadre else "",
            "潜能综合得分": potential_score,
            "潜能等级": potential,
            "年度绩效": PERF_ANNUAL[band],
            "校准后绩效": PERF_ANNUAL[band],
            "绩效等级": band,
            "九宫格位置": grid_label(original_grid),
            "校准后九宫格位置": grid_label(calibrated_grid) if calibrated_grid != original_grid or i % 7 == 0 else "",
            "近3年九宫格位置": history,
            "AI思维": ai_thinking,
            "AI应用": ai_app,
            "AI人才标签": ai_tag,
            "校准后AI人才标签": ai_tag if i % 9 == 0 else "",
            "无成长预警": no_growth,
            "校准后无成长预警": no_growth,
            "激励(可多选)": random.choice(INCENTIVES),
            "发展建议(可多选)": random.choice(DEV_ADVICE),
            "综合备注": "【演示数据】仅供测试" if i == 0 else "",
            "当前步骤": "校准完成" if i % 3 else "待校准",
            "当前执行人": "HRBP" if i % 4 else "直属经理",
            "员工ID": f"DEMO{50001 + i}",
        }

        for idx, (dim, score) in enumerate(lead_detail, start=1):
            row[f"领导力{idx}"] = dim
            row[f"得分{idx}"] = score

        rows.append(row)
    return rows


HEADERS = [
    "群体", "姓名", "组织全称", "职级", "年龄", "司龄", "创新", "进取", "分享", "尊重",
    "知识及技能", "干部品质", "领导力1", "得分1", "领导力2", "得分2", "领导力3", "得分3",
    "领导力4", "得分4", "成就欲", "韧性", "谦逊好学", "潜能综合得分", "潜能等级", "年度绩效",
    "校准后绩效", "绩效等级", "九宫格位置", "校准后九宫格位置", "近3年九宫格位置", "AI思维",
    "AI应用", "AI人才标签", "校准后AI人才标签", "无成长预警", "校准后无成长预警",
    "激励(可多选)", "发展建议(可多选)", "综合备注", "当前步骤", "当前执行人",
]


def write_excel(rows: list[dict], path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(HEADERS)
    for row in rows:
        ws.append([row.get(h, "") for h in HEADERS])
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def summarize(records: list[dict]) -> dict:
    def band(grid):
        if grid in (7, 8, 9):
            return "789"
        if grid in (4, 5, 6):
            return "456"
        return "123"

    grids = [r.get("gridCurrent") or r.get("gridOriginal") for r in records]
    perf = [r.get("performanceBand") for r in records]
    groups = [r.get("group") for r in records]
    cadres = [r for r in records if r.get("group") == "干部"]
    low_lead = 0
    for person in cadres:
        scores = [float(x[1]) for x in (person.get("leadership") or {}).get("detail", []) if x[1]]
        if scores and sum(scores) / len(scores) < 3.5:
            low_lead += 1
    def ai_level(value):
        match = re.search(r"^L(\d+)$", str(value or "").strip().upper())
        return int(match.group(1)) if match else None

    ai_no_growth = sum(
        1
        for r in records
        if any(level is not None and level <= 2 for level in (ai_level(r.get("aiThinking")), ai_level(r.get("aiApplication"))))
    )
    return {
        "total": len(records),
        "grid789": sum(1 for g in grids if band(g) == "789"),
        "grid456": sum(1 for g in grids if band(g) == "456"),
        "grid123": sum(1 for g in grids if band(g) == "123"),
        "perfHigh": perf.count("高"),
        "perfMid": perf.count("中"),
        "perfLow": perf.count("低"),
        "groups": {g: groups.count(g) for g in set(groups)},
        "cadreLowLeadership": low_lead,
        "aiNoGrowthByLevel": ai_no_growth,
        "growthWarning": sum(1 for r in records if r.get("noGrowthWarning") == "是"),
    }


def main() -> None:
    store = DataStore(ROOT / "data")
    rows = build_rows()
    records = [store._review_row_to_record(row) for row in rows]

    demo_dir = ROOT / "data" / "demo"
    demo_dir.mkdir(parents=True, exist_ok=True)

    json_path = demo_dir / "talent_review_demo_50.json"
    meta = {
        "version": "demo-50-v1",
        "description": "内置演示数据，50人，271比例；上传Excel后会被覆盖",
        "generatedAt": datetime.now(timezone.utc).isoformat(),
        "summary": summarize(records),
        "records": records,
    }
    json_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")

    slim_records = records
    slim_path = ROOT / "data" / "talent_review_2026.json"
    slim_path.write_text(json.dumps(slim_records, ensure_ascii=False, indent=2), encoding="utf-8")

    xlsx_path = demo_dir / "盘点-人才台账-演示50人.xlsx"
    write_excel(rows, xlsx_path)

    print(json.dumps(meta["summary"], ensure_ascii=False, indent=2))
    print(f"Wrote {json_path}")
    print(f"Wrote {slim_path}")
    print(f"Wrote {xlsx_path}")


if __name__ == "__main__":
    main()
