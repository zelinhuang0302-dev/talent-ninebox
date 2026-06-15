"""Report templates, stats, generation and export."""

from __future__ import annotations

import copy
import json
import re
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
from typing import Any

GRID_LABELS = {
    1: "1问题员工",
    2: "2差距员工",
    3: "3基本胜任",
    4: "4待发展者",
    5: "5中坚力量",
    6: "6熟练员工",
    7: "7潜力之星",
    8: "8绩效之星",
    9: "9超级明星",
}

REPORT_THEMES = {
    "overview": {
        "name": "盘点总览",
        "description": "整体健康度与结构概览",
        "templateId": "standard-v1",
        "enableSections": ["overview", "grid", "narrative"],
        "narrativeHint": "从整体结构、271分布是否健康、需要关注的大方向给出判断。",
    },
    "high-potential": {
        "name": "高潜与明星",
        "description": "789 区与高潜人群",
        "templateId": "detailed-v1",
        "enableSections": ["overview", "grid", "cadre", "narrative"],
        "narrativeHint": "重点分析789明星区占比、高潜保留与加速培养建议。",
    },
    "risk": {
        "name": "风险与预警",
        "description": "1236 区、无成长与低绩效",
        "templateId": "detailed-v1",
        "enableSections": ["overview", "grid", "risk", "narrative"],
        "narrativeHint": "聚焦风险人群规模、集中组织与干预优先级。",
    },
    "cadre": {
        "name": "干部分析",
        "description": "干部梯队与领导力",
        "templateId": "detailed-v1",
        "enableSections": ["overview", "cadre", "risk", "narrative"],
        "narrativeHint": "重点分析干部梯队结构、领导力短板与任用建议。",
    },
    "ai-talent": {
        "name": "AI 人才",
        "description": "AI 标签与无成长者",
        "templateId": "detailed-v1",
        "enableSections": ["overview", "ai", "risk", "narrative"],
        "narrativeHint": "分析 AI 能力结构、无成长者占比与培训/干预建议。",
    },
    "calibration": {
        "name": "校准复盘",
        "description": "校准前后变化说明",
        "templateId": "detailed-v1",
        "enableSections": ["overview", "calibration", "grid", "narrative"],
        "narrativeHint": "说明校准变化的主要方向、原因假设与后续跟进动作。",
    },
}


def active_grid(person: dict[str, Any]) -> int | None:
    value = person.get("gridCurrent")
    if value in (None, ""):
        value = person.get("gridOriginal")
    try:
        return int(value) if value not in (None, "") else None
    except (TypeError, ValueError):
        return None


def ai_level(value: Any) -> int | None:
    match = re.search(r"^L(\d+)$", str(value or "").strip().upper())
    return int(match.group(1)) if match else None


def is_ai_no_growth(person: dict[str, Any]) -> bool:
    thinking = ai_level(person.get("aiThinking") or (person.get("raw") or {}).get("AI思维"))
    application = ai_level(person.get("aiApplication") or (person.get("raw") or {}).get("AI应用"))
    return (thinking is not None and thinking <= 2) or (application is not None and application <= 2)


def current_ai_tag(person: dict[str, Any]) -> str:
    if is_ai_no_growth(person):
        return "AI无成长者"
    tag = person.get("aiAbilityCalibrated") or person.get("aiAbilityOriginal") or person.get("aiTalentTag") or ""
    return str(tag).strip()


def growth_warning(person: dict[str, Any]) -> str:
    return str(
        person.get("noGrowthWarningCalibrated")
        or person.get("noGrowthWarningOriginal")
        or person.get("noGrowthWarning")
        or ""
    ).strip()


def has_calibration_difference(person: dict[str, Any]) -> bool:
    original = person.get("gridOriginal")
    current = person.get("gridCurrent")
    if original not in (None, "") and current not in (None, "") and int(original) != int(current):
        return True
    if person.get("adjustment"):
        return True
    if person.get("supervisorAdjustments"):
        return True
    return False


def compute_report_stats(people: list[dict[str, Any]]) -> dict[str, Any]:
    grids = [active_grid(person) for person in people]
    perf_bands = [str(person.get("performanceBand") or "").strip() for person in people]
    cadre = [person for person in people if str(person.get("group") or "") == "干部"]
    grid789 = sum(1 for grid in grids if grid in {7, 8, 9})
    grid456 = sum(1 for grid in grids if grid in {4, 5, 6})
    grid123 = sum(1 for grid in grids if grid in {1, 2, 3})
    perf_high = sum(1 for band in perf_bands if band == "高")
    perf_mid = sum(1 for band in perf_bands if band == "中")
    perf_low = sum(1 for band in perf_bands if band == "低")
    ai_tags: dict[str, int] = {}
    for person in people:
        tag = current_ai_tag(person)
        if tag:
            ai_tags[tag] = ai_tags.get(tag, 0) + 1
    return {
        "headcount": len(people),
        "cadreCount": len(cadre),
        "grid789": grid789,
        "grid456": grid456,
        "grid123": grid123,
        "grid271": {"high": grid789, "mid": grid456, "low": grid123},
        "perfHigh": perf_high,
        "perfMid": perf_mid,
        "perfLow": perf_low,
        "perf271": {"high": perf_high, "mid": perf_mid, "low": perf_low},
        "growthWarningCount": sum(1 for person in people if growth_warning(person) == "是"),
        "calibrationDiffCount": sum(1 for person in people if has_calibration_difference(person)),
        "aiNoGrowthCount": sum(1 for person in people if is_ai_no_growth(person)),
        "aiTags": ai_tags,
        "gridCells": {str(i): sum(1 for grid in grids if grid == i) for i in range(1, 10)},
    }


class ReportEngine:
    def __init__(self, data_dir: Path):
        self.data_dir = Path(data_dir)
        self.report_root = self.data_dir / "报告生成"
        self.templates_dir = self.report_root / "templates"
        self.custom_templates_dir = self.report_root / "custom_templates"
        self.history_dir = self.report_root / "history"
        self.preferences_path = self.report_root / "preferences.json"
        self.latest_path = self.report_root / "generated_report.json"
        self.skill_dir = self.report_root / "skills"
        self.material_dir = self.report_root / "materials"
        self.reference_dir = self.report_root / "references"
        self.templates_dir.mkdir(parents=True, exist_ok=True)
        self.custom_templates_dir.mkdir(parents=True, exist_ok=True)
        self.history_dir.mkdir(parents=True, exist_ok=True)
        self.reference_dir.mkdir(parents=True, exist_ok=True)

    def _read_json(self, path: Path, fallback):
        if not path.exists():
            return fallback
        return json.loads(path.read_text(encoding="utf-8-sig"))

    def themes(self):
        return [{"id": key, **value} for key, value in REPORT_THEMES.items()]

    def preferences(self):
        default = {
            "lastTheme": "overview",
            "lastTemplateId": "standard-v1",
            "lastFormats": ["web"],
            "recentTemplates": [],
            "selectedAssetFiles": [],
        }
        return self._read_json(self.preferences_path, default)

    def save_preferences(self, payload: dict[str, Any]):
        current = self.preferences()
        merged = {**current, **{k: v for k, v in payload.items() if v is not None}}
        self.preferences_path.parent.mkdir(parents=True, exist_ok=True)
        self.preferences_path.write_text(json.dumps(merged, ensure_ascii=False, indent=2), encoding="utf-8")
        return merged

    def touch_recent_template(self, template_id: str, template_name: str):
        prefs = self.preferences()
        recent = [item for item in prefs.get("recentTemplates", []) if item.get("id") != template_id]
        recent.insert(
            0,
            {
                "id": template_id,
                "name": template_name,
                "usedAt": datetime.now().isoformat(timespec="seconds"),
                "count": next((item.get("count", 0) + 1 for item in prefs.get("recentTemplates", []) if item.get("id") == template_id), 1),
            },
        )
        prefs["recentTemplates"] = recent[:8]
        self.save_preferences(prefs)
        return prefs

    def list_templates(self):
        templates = []
        for folder in (self.templates_dir, self.custom_templates_dir):
            if not folder.exists():
                continue
            for path in sorted(folder.glob("*.json")):
                payload = self._read_json(path, {})
                if payload.get("id"):
                    templates.append({**payload, "builtin": folder == self.templates_dir})
        return templates

    def get_template(self, template_id: str):
        for folder in (self.custom_templates_dir, self.templates_dir):
            path = folder / f"{template_id}.json"
            if path.exists():
                return self._read_json(path, None)
        for template in self.list_templates():
            if template.get("id") == template_id:
                return template
        return self._read_json(self.templates_dir / "standard-v1.json", {})

    def save_custom_template(self, payload: dict[str, Any]):
        template_id = str(payload.get("id") or "").strip() or f"custom-{datetime.now().strftime('%Y%m%d%H%M%S')}"
        safe = re.sub(r"[^\w\-]+", "-", template_id).strip("-") or template_id
        data = {
            "id": safe,
            "name": str(payload.get("name") or "我的模板").strip(),
            "builtin": False,
            "cover": payload.get("cover") or {"title": "{{subtitle}} 人才盘点报告", "subtitle": ""},
            "sections": payload.get("sections") or [],
        }
        self.custom_templates_dir.mkdir(parents=True, exist_ok=True)
        path = self.custom_templates_dir / f"{safe}.json"
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        return data

    def resolve_template(self, theme_id: str | None, template_id: str | None):
        theme = REPORT_THEMES.get(theme_id or "") if theme_id else None
        base_id = template_id or (theme or {}).get("templateId") or self.preferences().get("lastTemplateId") or "standard-v1"
        template = copy.deepcopy(self.get_template(base_id) or {})
        if theme:
            enabled = set(theme.get("enableSections") or [])
            for section in template.get("sections", []):
                section["enabled"] = section.get("id") in enabled if enabled else section.get("enabled", True)
            for section in template.get("sections", []):
                if section.get("id") == "narrative" and theme.get("narrativeHint"):
                    section["promptHint"] = theme["narrativeHint"]
        return template, theme

    def list_assets(self):
        def list_folder(folder: Path, kind: str):
            if not folder.exists():
                return []
            return [
                {
                    "kind": kind,
                    "filename": path.name,
                    "size": path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(path.stat().st_mtime).isoformat(),
                }
                for path in sorted(folder.iterdir(), key=lambda item: item.stat().st_mtime, reverse=True)
                if path.is_file()
            ]

        return {
            "skills": list_folder(self.skill_dir, "skill"),
            "materials": list_folder(self.material_dir, "material"),
            "references": list_folder(self.reference_dir, "reference"),
        }

    def import_asset(self, kind: str, filename: str, content: bytes):
        folders = {
            "skill": self.skill_dir,
            "material": self.material_dir,
            "reference": self.reference_dir,
        }
        folder = folders.get(kind)
        if folder is None:
            raise ValueError("不支持的上传类型。")
        folder.mkdir(parents=True, exist_ok=True)
        safe_name = Path(filename or f"{kind}.txt").name
        target = folder / safe_name
        target.write_bytes(content)
        return {"filename": target.name, "kind": kind, "size": target.stat().st_size}

    def asset_context(self, selected_files: list[str] | None = None):
        selected = set(selected_files or [])
        sections = []
        mapping = [
            ("skill", "分析规则", self.skill_dir),
            ("material", "分析资料", self.material_dir),
            ("reference", "参考模板", self.reference_dir),
        ]
        for kind, label, folder in mapping:
            if not folder.exists():
                continue
            for path in sorted(folder.iterdir(), key=lambda item: item.stat().st_mtime, reverse=True):
                if not path.is_file():
                    continue
                if selected and path.name not in selected:
                    continue
                text = self._read_text(path)
                sections.append({"kind": kind, "label": label, "filename": path.name, "content": text})
        return sections

    def _read_text(self, path: Path, limit: int = 30000) -> str:
        for encoding in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                return path.read_text(encoding=encoding)[:limit]
            except UnicodeDecodeError:
                continue
        return f"[二进制文件：{path.name}]"

    def _render_cover(self, template: dict[str, Any], app_settings: dict[str, Any]) -> dict[str, Any]:
        subtitle = app_settings.get("sidebarSubtitle") or "【人才盘点】"
        title = (template.get("cover") or {}).get("title", "{{subtitle}} 人才盘点报告").replace("{{subtitle}}", subtitle)
        cover_sub = (template.get("cover") or {}).get("subtitle", "")
        html = f"<div class='report-cover'><h1>{title}</h1><p>{cover_sub}</p></div>"
        return {"id": "cover", "title": title, "type": "cover", "locked": True, "contentHtml": html}

    def _metric_lines(self, stats: dict[str, Any], metrics: list[str]) -> list[str]:
        labels = {
            "headcount": ("盘点人数", stats.get("headcount", 0)),
            "cadreCount": ("干部人数", stats.get("cadreCount", 0)),
            "grid271": ("九宫格 789/456/123", f"{stats.get('grid789', 0)}/{stats.get('grid456', 0)}/{stats.get('grid123', 0)}"),
            "perf271": ("绩效 高/中/低", f"{stats.get('perfHigh', 0)}/{stats.get('perfMid', 0)}/{stats.get('perfLow', 0)}"),
            "growthWarningCount": ("无成长预警", stats.get("growthWarningCount", 0)),
            "calibrationDiffCount": ("校准有差异", stats.get("calibrationDiffCount", 0)),
            "aiNoGrowthCount": ("AI无成长者", stats.get("aiNoGrowthCount", 0)),
        }
        lines = []
        for key in metrics:
            if key in labels:
                label, value = labels[key]
                lines.append(f"{label}：{value}")
        return lines

    def _build_auto_section(self, section: dict[str, Any], stats: dict[str, Any], people: list[dict[str, Any]]) -> dict[str, Any]:
        section_id = section.get("id")
        title = section.get("title", "")
        section_type = section.get("type")
        lines: list[str] = []
        html_parts: list[str] = []

        if section_type == "auto-stats":
            lines = self._metric_lines(stats, section.get("metrics") or list(stats.keys()))
            html_parts.append("<ul>" + "".join(f"<li>{item}</li>" for item in lines) + "</ul>")
        elif section_type == "auto-grid":
            lines.append(
                f"789明星区 {stats.get('grid789', 0)} 人，456中间区 {stats.get('grid456', 0)} 人，123风险区 {stats.get('grid123', 0)} 人。"
            )
            rows = []
            for i in range(1, 10):
                count = stats.get("gridCells", {}).get(str(i), 0)
                rows.append(f"<tr><td>{GRID_LABELS.get(i, i)}</td><td>{count}</td></tr>")
            html_parts.append(f"<p>{lines[0]}</p><table class='report-table'><thead><tr><th>落格</th><th>人数</th></tr></thead><tbody>{''.join(rows)}</tbody></table>")
        elif section_type == "auto-cadre-summary":
            cadre = [person for person in people if str(person.get("group") or "") == "干部"]
            c789 = sum(1 for person in cadre if active_grid(person) in {7, 8, 9})
            c123 = sum(1 for person in cadre if active_grid(person) in {1, 2, 3})
            warn = sum(1 for person in cadre if growth_warning(person) == "是")
            lines = [f"干部 {len(cadre)} 人", f"789区 {c789} 人", f"123区 {c123} 人", f"无成长预警 {warn} 人"]
            html_parts.append("<ul>" + "".join(f"<li>{item}</li>" for item in lines) + "</ul>")
        elif section_type == "auto-ai-summary":
            tags = stats.get("aiTags") or {}
            if not tags:
                lines = ["暂无 AI 标签数据。"]
            else:
                lines = [f"{tag}：{count} 人" for tag, count in sorted(tags.items(), key=lambda item: -item[1])]
            html_parts.append("<ul>" + "".join(f"<li>{item}</li>" for item in lines) + "</ul>")
        elif section_type == "auto-risk-list":
            limit = int(section.get("limit") or 20)
            risky = []
            for person in people:
                grid = active_grid(person)
                if growth_warning(person) == "是" or (grid and grid <= 3) or is_ai_no_growth(person):
                    risky.append(person)
            rows = []
            for person in risky[:limit]:
                grid = active_grid(person)
                label = GRID_LABELS.get(grid, str(grid or "-"))
                rows.append(
                    f"<tr><td>{person.get('name', '')}</td><td>{person.get('departmentPath', '')}</td>"
                    f"<td>{label}</td><td>{growth_warning(person) or '否'}</td></tr>"
                )
            lines.append(f"共识别 {len(risky)} 人，展示前 {min(limit, len(risky))} 人。")
            html_parts.append(
                f"<p>{lines[-1]}</p><table class='report-table'><thead><tr><th>姓名</th><th>组织</th><th>九宫格</th><th>无成长预警</th></tr></thead><tbody>{''.join(rows) or '<tr><td colspan=\"4\">暂无</td></tr>'}</tbody></table>"
            )
        elif section_type == "auto-calibration-diff":
            limit = int(section.get("limit") or 20)
            changed = [person for person in people if has_calibration_difference(person)]
            rows = []
            for person in changed[:limit]:
                before = GRID_LABELS.get(person.get("gridOriginal"), person.get("gridOriginal"))
                after = GRID_LABELS.get(person.get("gridCurrent"), person.get("gridCurrent"))
                rows.append(
                    f"<tr><td>{person.get('name', '')}</td><td>{before}</td><td>{after}</td><td>{person.get('departmentPath', '')}</td></tr>"
                )
            lines.append(f"校准有差异 {len(changed)} 人。")
            html_parts.append(
                f"<p>{lines[-1]}</p><table class='report-table'><thead><tr><th>姓名</th><th>校准前</th><th>校准后</th><th>组织</th></tr></thead><tbody>{''.join(rows) or '<tr><td colspan=\"4\">暂无</td></tr>'}</tbody></table>"
            )
        else:
            lines = ["该章节待生成。"]
            html_parts.append("<p>该章节待生成。</p>")

        return {
            "id": section_id,
            "title": title,
            "type": section_type,
            "locked": True,
            "contentMarkdown": "\n".join(f"- {line}" for line in lines),
            "contentHtml": f"<h2>{title}</h2>{''.join(html_parts)}",
            "rawData": {"lines": lines},
        }

    def build_preview(self, theme_id: str | None, template_id: str | None, app_settings: dict[str, Any], people: list[dict[str, Any]]):
        template, theme = self.resolve_template(theme_id, template_id)
        stats = compute_report_stats(people)
        cover = self._render_cover(template, app_settings)
        sections = []
        for section in template.get("sections", []):
            if not section.get("enabled", True):
                continue
            if section.get("type") == "ai-narrative":
                sections.append(
                    {
                        "id": section.get("id"),
                        "title": section.get("title"),
                        "type": section.get("type"),
                        "locked": False,
                        "placeholder": True,
                        "contentHtml": f"<h2>{section.get('title')}</h2><p class='report-placeholder'>生成时将调用 AI 撰写本章节。</p>",
                    }
                )
            else:
                sections.append(self._build_auto_section(section, stats, people))
        return {
            "theme": theme,
            "template": {"id": template.get("id"), "name": template.get("name")},
            "stats": stats,
            "cover": cover,
            "sections": sections,
        }

    def _narrative_prompt(
        self,
        section: dict[str, Any],
        stats: dict[str, Any],
        theme: dict[str, Any] | None,
        instruction: str,
        assets: list[dict[str, Any]],
    ) -> str:
        asset_text = "\n\n".join(f"[{item.get('label')} · {item.get('filename')}]\n{item.get('content', '')}" for item in assets)
        hint = section.get("promptHint") or (theme or {}).get("narrativeHint") or "输出核心发现、主要风险与行动建议。"
        return (
            f"请撰写报告章节「{section.get('title')}」。\n"
            f"要求：{hint}\n"
            f"补充要求：{instruction or '无'}\n"
            f"已确认统计数据（不得修改数字）：{json.dumps(stats, ensure_ascii=False)}\n"
            f"参考材料：\n{asset_text or '无'}\n"
            "输出 Markdown，含小标题与条目，不要编造不存在的员工。"
        )

    def save_report(self, payload: dict[str, Any], history: bool = True):
        self.latest_path.parent.mkdir(parents=True, exist_ok=True)
        self.latest_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        if history:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            history_path = self.history_dir / f"report_{stamp}.json"
            history_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return payload

    def latest_report(self):
        payload = self._read_json(self.latest_path, {"content": "", "updatedAt": "", "source": "none"})
        if payload.get("sections"):
            return payload
        if payload.get("content"):
            return {
                "legacy": True,
                "content": payload.get("content"),
                "updatedAt": payload.get("updatedAt", ""),
                "sections": [],
            }
        return payload

    def list_history(self):
        if not self.history_dir.exists():
            return []
        items = []
        for path in sorted(self.history_dir.glob("report_*.json"), reverse=True)[:20]:
            payload = self._read_json(path, {})
            items.append(
                {
                    "filename": path.name,
                    "updatedAt": payload.get("meta", {}).get("generatedAt", ""),
                    "theme": payload.get("meta", {}).get("themeName", ""),
                    "templateName": payload.get("meta", {}).get("templateName", ""),
                }
            )
        return items

    def export_docx(self, report: dict[str, Any]) -> bytes:
        try:
            from docx import Document
            from docx.shared import Pt
        except ImportError as error:
            raise RuntimeError("请先安装 python-docx：pip install python-docx") from error

        document = Document()
        cover = report.get("cover") or {}
        document.add_heading(str(cover.get("title") or "人才盘点报告"), 0)
        if cover.get("contentHtml"):
            pass
        for section in report.get("sections", []):
            document.add_heading(str(section.get("title") or "章节"), level=1)
            text = section.get("contentMarkdown") or re.sub(r"<[^>]+>", "", section.get("contentHtml") or "")
            for line in text.splitlines():
                line = line.strip().lstrip("-•").strip()
                if line:
                    paragraph = document.add_paragraph(line)
                    paragraph.style.font.size = Pt(11)
        buffer = BytesIO()
        document.save(buffer)
        return buffer.getvalue()

    def export_pptx(self, report: dict[str, Any]) -> bytes:
        try:
            from pptx import Presentation
            from pptx.util import Inches, Pt
        except ImportError as error:
            raise RuntimeError("请先安装 python-pptx：pip install python-pptx") from error

        presentation = Presentation()
        title_slide = presentation.slides.add_slide(presentation.slide_layouts[0])
        cover = report.get("cover") or {}
        title_slide.shapes.title.text = str(cover.get("title") or "人才盘点报告")
        if len(title_slide.placeholders) > 1:
            title_slide.placeholders[1].text = str((report.get("meta") or {}).get("themeName") or "")
        for section in report.get("sections", []):
            slide = presentation.slides.add_slide(presentation.slide_layouts[1])
            slide.shapes.title.text = str(section.get("title") or "章节")
            body = slide.shapes.placeholders[1].text_frame
            body.clear()
            text = section.get("contentMarkdown") or re.sub(r"<[^>]+>", "", section.get("contentHtml") or "")
            for index, line in enumerate(text.splitlines()[:8]):
                line = line.strip().lstrip("-•").strip()
                if not line:
                    continue
                paragraph = body.paragraphs[0] if index == 0 else body.add_paragraph()
                paragraph.text = line
                paragraph.font.size = Pt(18)
        buffer = BytesIO()
        presentation.save(buffer)
        return buffer.getvalue()
