from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import threading
import time
import xml.etree.ElementTree as ET
from copy import copy
from datetime import datetime, timezone
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from zipfile import ZipFile
from urllib.parse import quote, urlparse
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from openpyxl import Workbook, load_workbook

from report_engine import ReportEngine


def app_root():
    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        parent = exe_dir.parent
        if (parent / "index.html").exists():
            return parent
        return exe_dir
    return Path(__file__).resolve().parent


ROOT = app_root()
DATA_DIR = ROOT / "data"

SERVER_RUNTIME = {
    "host": "127.0.0.1",
    "port": 8770,
    "started_at": "",
    "pid": 0,
}


def server_status_payload():
    host = SERVER_RUNTIME.get("host") or "127.0.0.1"
    port = int(SERVER_RUNTIME.get("port") or 8770)
    display_host = "127.0.0.1" if host in {"0.0.0.0", "::"} else host
    return {
        "connected": True,
        "host": host,
        "port": port,
        "address": f"{display_host}:{port}",
        "pid": os.getpid(),
        "startedAt": SERVER_RUNTIME.get("started_at") or "",
        "checkedAt": datetime.now().isoformat(timespec="seconds"),
    }


def spawn_server_process(host: str, port: int):
    args = [sys.executable, str(ROOT / "server.py"), "--host", host, "--port", str(port)]
    kwargs = {
        "cwd": str(ROOT),
        "stdin": subprocess.DEVNULL,
        "stdout": subprocess.DEVNULL,
        "stderr": subprocess.DEVNULL,
    }
    if sys.platform == "win32":
        kwargs["creationflags"] = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
    else:
        kwargs["start_new_session"] = True
    subprocess.Popen(args, **kwargs)


def schedule_server_shutdown(delay: float = 0.8):
    def _shutdown():
        time.sleep(delay)
        os._exit(0)

    threading.Thread(target=_shutdown, daemon=True).start()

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


class DataStore:
    def __init__(self, data_dir: Path):
        self.data_dir = Path(data_dir)
        self.review_source_dir = self.data_dir / "盘点结果"
        self.profile_source_dir = self.data_dir / "25年度绩效"
        self.employee_source_dir = self.data_dir / "员工关系"
        self.cadre_360_source_dir = self.data_dir / "干部360评分"
        self.no_growth_source_dir = self.data_dir / "无成长表"
        self.talent_pool_source_dir = self.data_dir / "人才池"
        self.legacy_review_source_dir = self.data_dir / "鐩樼偣缁撴灉"
        self.legacy_profile_source_dir = self.data_dir / "浜烘墠妗ｆ"
        self.review_path = self.data_dir / "talent_review_2026.json"
        self.demo_review_path = self.data_dir / "demo" / "talent_review_demo_50.json"
        self.profile_path = self.data_dir / "people_profiles.json"
        self.employee_map_path = self.data_dir / "employee_manager_map.json"
        self.baseline_path = self.data_dir / "calibration_baseline.json"
        self.overrides_path = self.data_dir / "calibration_overrides.json"
        self.history_path = self.data_dir / "calibration_history.json"
        self.ai_config_path = self.data_dir / "ai_config.json"
        self.app_settings_path = self.data_dir / "app_settings.json"
        self.talent_pool_path = self.data_dir / "talent_pools.json"
        self.cadre_360_path = self.data_dir / "cadre_360_ratings.json"
        self.report_skill_dir = self.data_dir / "报告生成" / "skills"
        self.report_material_dir = self.data_dir / "报告生成" / "materials"
        self.generated_report_path = self.data_dir / "报告生成" / "generated_report.json"
        self.report_engine = ReportEngine(self.data_dir)

    def _read_json(self, path: Path, fallback):
        if not path.exists():
            return fallback
        return json.loads(path.read_text(encoding="utf-8-sig"))

    def _latest_json_in(self, folder: Path):
        if not folder.exists():
            return None
        files = [path for path in folder.glob("*.json") if path.is_file()]
        if not files:
            return None
        return max(files, key=lambda path: (path.stat().st_mtime, path.name))

    def _latest_file_in(self, folders, pattern):
        files = []
        for folder in folders:
            if folder.exists():
                files.extend(path for path in folder.glob(pattern) if path.is_file())
        if not files:
            return None
        return max(files, key=lambda path: (path.stat().st_mtime, path.name))

    def _read_source_json(self, folders, fallback_path: Path, fallback):
        source_path = self._latest_file_in(folders, "*.json") or fallback_path
        return self._read_json(source_path, fallback)

    def _clear_imported_files(self, folder: Path, patterns):
        folder.mkdir(parents=True, exist_ok=True)
        for pattern in patterns:
            for path in folder.glob(pattern):
                if path.is_file():
                    path.unlink()

    def clear_imported_data(self):
        cleared_files = []

        def clear_files(folder, patterns):
            folder.mkdir(parents=True, exist_ok=True)
            before = set(folder.iterdir())
            self._clear_imported_files(folder, patterns)
            for path in before:
                if path.is_file() and not path.exists():
                    cleared_files.append(str(path.relative_to(self.data_dir)))

        for folder in (self.review_source_dir, self.legacy_review_source_dir):
            clear_files(folder, ["*.xlsx", "*.json"])
        for folder in (self.profile_source_dir, self.legacy_profile_source_dir):
            clear_files(folder, ["*.json"])
        clear_files(self.no_growth_source_dir, ["*.xlsx", "*.json"])
        clear_files(self.data_dir / "uploads", ["*"])
        clear_files(self.data_dir / "exports", ["*.xlsx"])
        clear_files(self.report_skill_dir, ["*"])
        clear_files(self.report_material_dir, ["*"])

        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.review_path.write_text("[]", encoding="utf-8")
        self.profile_path.write_text("[]", encoding="utf-8")
        self.employee_map_path.write_text(
            json.dumps({"sourceFile": "", "generatedAt": "", "byEmployeeId": {}, "byName": {}}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        self.baseline_path.write_text(
            json.dumps({"version": "2026-talent-calibration-baseline-v1", "createdAt": "", "updatedAt": "", "byEmployeeId": {}, "byName": {}}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        self.overrides_path.write_text(
            json.dumps({"version": "2026-talent-calibration-v1", "updatedAt": "", "changes": []}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        self.history_path.write_text(
            json.dumps({"version": "2026-talent-calibration-history-v1", "updatedAt": "", "events": []}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        self.talent_pool_path.write_text(json.dumps({"pools": []}, ensure_ascii=False, indent=2), encoding="utf-8")
        self.generated_report_path.parent.mkdir(parents=True, exist_ok=True)
        self.generated_report_path.write_text(
            json.dumps({"content": "", "updatedAt": "", "source": "none"}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return {
            "ok": True,
            "clearedFiles": len(cleared_files),
            "clearedAt": datetime.now().isoformat(timespec="seconds"),
        }

    def clear_data_module(self, module: str):
        cleared_files = []

        def clear_files(folder, patterns):
            folder.mkdir(parents=True, exist_ok=True)
            before = set(folder.iterdir())
            self._clear_imported_files(folder, patterns)
            for path in before:
                if path.is_file() and not path.exists():
                    cleared_files.append(str(path.relative_to(self.data_dir)))

        def write_json(path, payload):
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

        module = str(module or "").strip()
        labels = {
            "review": "盘点结果",
            "baseline": "初始基准",
            "profiles": "25年度绩效",
            "cadre360": "干部360评分",
            "noGrowth": "无成长表",
            "employee": "员工关系",
            "calibration": "校准调整与历史",
            "talentPools": "人才池",
            "report": "报告素材与生成结果",
            "uploads": "上传缓存",
            "exports": "导出文件",
        }
        if module == "review":
            for folder in (self.review_source_dir, self.legacy_review_source_dir):
                clear_files(folder, ["*.xlsx", "*.json"])
            self.review_path.write_text("[]", encoding="utf-8")
        elif module == "baseline":
            write_json(self.baseline_path, {"version": "2026-talent-calibration-baseline-v1", "createdAt": "", "updatedAt": "", "byEmployeeId": {}, "byName": {}})
        elif module == "profiles":
            for folder in (self.profile_source_dir, self.legacy_profile_source_dir):
                clear_files(folder, ["*.xlsx", "*.json"])
            self.profile_path.write_text("[]", encoding="utf-8")
        elif module == "cadre360":
            clear_files(self.cadre_360_source_dir, ["*.xlsx", "*.json"])
            write_json(
                self.cadre_360_path,
                {"updatedAt": "", "rows": 0, "byEmployeeId": {}, "byName": {}},
            )
        elif module == "noGrowth":
            clear_files(self.no_growth_source_dir, ["*.xlsx", "*.json"])
        elif module == "employee":
            clear_files(self.employee_source_dir, ["*.xlsx"])
            write_json(self.employee_map_path, {"sourceFile": "", "generatedAt": "", "byEmployeeId": {}, "byName": {}})
        elif module == "calibration":
            write_json(self.overrides_path, {"version": "2026-talent-calibration-v1", "updatedAt": "", "changes": []})
            write_json(self.history_path, {"version": "2026-talent-calibration-history-v1", "updatedAt": "", "events": []})
        elif module == "talentPools":
            clear_files(self.talent_pool_source_dir, ["*.xlsx"])
            write_json(self.talent_pool_path, {"pools": []})
        elif module == "report":
            clear_files(self.report_skill_dir, ["*"])
            clear_files(self.report_material_dir, ["*"])
            write_json(self.generated_report_path, {"content": "", "updatedAt": "", "source": "none"})
        elif module == "uploads":
            clear_files(self.data_dir / "uploads", ["*"])
        elif module == "exports":
            clear_files(self.data_dir / "exports", ["*.xlsx"])
        else:
            raise ValueError("未知清空模块。")
        return {
            "ok": True,
            "module": module,
            "label": labels.get(module, module),
            "clearedFiles": len(cleared_files),
            "clearedAt": datetime.now().isoformat(timespec="seconds"),
        }

    def delete_import_file(self, module: str, filename: str):
        module = str(module or "").strip()
        safe_name = Path(filename or "").name
        if not safe_name:
            raise ValueError("缺少要删除的文件名。")
        dispatch = {
            "review": (self.review_source_dir, self.rebuild_review_from_sources),
            "employee": (self.employee_source_dir, self.rebuild_employee_map_from_sources),
            "profiles": (self.profile_source_dir, self.rebuild_annual_performance_from_sources),
            "cadre360": (self.cadre_360_source_dir, self.rebuild_cadre_360_from_sources),
            "noGrowth": (self.no_growth_source_dir, self.rebuild_no_growth_from_sources),
            "talentPool": (self.talent_pool_source_dir, self.rebuild_talent_pools_from_sources),
        }
        if module not in dispatch:
            raise ValueError("未知数据模块。")
        folder, rebuild = dispatch[module]
        target = folder / safe_name
        if not target.exists() or not target.is_file():
            raise ValueError("文件不存在或已删除。")
        target.unlink()
        rebuild()
        return {"ok": True, "module": module, "filename": safe_name}

    def _imported_review_path(self):
        return self._latest_file_in([self.review_source_dir, self.legacy_review_source_dir], "*.json")

    def review_data_source(self):
        if self._imported_review_path():
            return "imported"
        demo_bundle = self._read_json(self.demo_review_path, {})
        if isinstance(demo_bundle, dict) and demo_bundle.get("records"):
            return "demo"
        if self.review_path.exists() and self._read_json(self.review_path, []):
            return "fallback"
        return "empty"

    def review_results(self):
        imported_path = self._imported_review_path()
        if imported_path:
            return self._read_json(imported_path, [])
        demo_bundle = self._read_json(self.demo_review_path, {})
        if isinstance(demo_bundle, dict) and demo_bundle.get("records"):
            return demo_bundle["records"]
        if isinstance(demo_bundle, list) and demo_bundle:
            return demo_bundle
        return self._read_json(self.review_path, [])

    def profiles(self):
        profiles = self._read_source_json([self.profile_source_dir, self.legacy_profile_source_dir], self.profile_path, [])
        if not isinstance(profiles, list):
            return []
        normalized = []
        for profile in profiles:
            if not isinstance(profile, dict):
                continue
            item = dict(profile)
            if item.get("employeeId") not in (None, ""):
                item["employeeId"] = self._normalize_employee_id(item.get("employeeId"))
            normalized.append(item)
        return normalized

    def employee_map(self):
        return self._read_json(self.employee_map_path, {"byEmployeeId": {}, "byName": {}})

    def _employee_info_for(self, record):
        mapping = self.employee_map()
        employee_id = self._normalize_employee_id(record.get("employeeId") or record.get("员工ID") or record.get("工号") or "")
        name = str(record.get("name") or record.get("姓名") or "").strip()
        return mapping.get("byEmployeeId", {}).get(employee_id) or mapping.get("byName", {}).get(name) or {}

    def _normalize_employee_id(self, value):
        text = str(value or "").strip()
        if re.fullmatch(r"\d+\.0", text):
            return text[:-2]
        return text

    def _normalize_period(self, value):
        text = re.sub(r"\s+", "", str(value or "").strip())
        return text.lstrip(":：")

    def _normalize_multi_value(self, value):
        parts = [part.strip() for part in re.split(r"[;,，、；\n\r]+", str(value or "")) if part and part.strip()]
        seen = []
        for part in parts:
            if part not in seen:
                seen.append(part)
        return ",".join(seen)

    def _profile_annual_manager_comment(self, record):
        for item in record.get("performanceHistory", []) or []:
            if not isinstance(item, dict):
                continue
            period = self._normalize_period(item.get("period", ""))
            comment = item.get("managerComment") or item.get("manager comment") or item.get("Manager Comment")
            if period == "2025年度" and comment not in (None, ""):
                return comment
        return ""

    def _enrich_with_employee_info(self, record):
        enriched = dict(record)
        annual_comment = self._profile_annual_manager_comment(enriched)
        if annual_comment:
            enriched["managerComment2025"] = annual_comment
            enriched["annualPerformanceReview"] = annual_comment
        info = self._employee_info_for(record)
        if not info:
            return enriched
        for target, source in (
            ("manager", "manager"),
            ("managerEmail", "managerEmail"),
            ("title", "title"),
            ("level", "level"),
            ("sequence", "sequence"),
            ("primarySequence", "primarySequence"),
            ("secondarySequence", "secondarySequence"),
            ("departmentPath", "departmentPath"),
            ("age", "age"),
            ("tenure", "tenure"),
            ("email", "email"),
            ("一级组织", "一级组织"),
            ("二级组织", "二级组织"),
            ("三级组织", "三级组织"),
            ("四级组织", "四级组织"),
            ("五级组织", "五级组织"),
        ):
            if info.get(source) and not enriched.get(target):
                enriched[target] = info.get(source)
        if info.get("manager"):
            enriched["manager"] = info.get("manager")
        if info.get("sequence"):
            enriched["sequence"] = info.get("sequence")
        return enriched

    def _safe_upload_name(self, filename: str, fallback: str):
        safe_name = Path(filename or fallback).name
        return safe_name or fallback

    def _read_text_file(self, path: Path, limit=60000):
        data = path.read_bytes()
        for encoding in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                text = data.decode(encoding)
                return text[:limit]
            except UnicodeDecodeError:
                continue
        return f"[二进制文件，仅记录文件名：{path.name}]"

    def import_report_asset(self, kind: str, filename: str, content: bytes):
        folder = self.report_skill_dir if kind == "skill" else self.report_material_dir
        folder.mkdir(parents=True, exist_ok=True)
        safe_name = self._safe_upload_name(filename, f"{kind}_{datetime.now().strftime('%Y%m%d%H%M%S')}.txt")
        target = folder / safe_name
        target.write_bytes(content)
        return {"filename": target.name, "path": str(target), "size": target.stat().st_size}

    def report_assets(self):
        def list_files(folder):
            if not folder.exists():
                return []
            return [
                {"filename": path.name, "size": path.stat().st_size, "updatedAt": datetime.fromtimestamp(path.stat().st_mtime).isoformat()}
                for path in sorted(folder.iterdir(), key=lambda item: item.stat().st_mtime, reverse=True)
                if path.is_file()
            ]
        return {"skills": list_files(self.report_skill_dir), "materials": list_files(self.report_material_dir)}

    def report_asset_context(self):
        sections = []
        for label, folder in (("skill框架与分析逻辑", self.report_skill_dir), ("其他分析材料", self.report_material_dir)):
            if not folder.exists():
                continue
            for path in sorted(folder.iterdir(), key=lambda item: item.stat().st_mtime, reverse=True):
                if path.is_file():
                    sections.append({"type": label, "filename": path.name, "content": self._read_text_file(path)})
        return sections

    def generated_report(self):
        return self._read_json(self.generated_report_path, {"content": "", "updatedAt": "", "source": "none"})

    def save_generated_report(self, content: str, instruction: str):
        self.generated_report_path.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "content": content,
            "instruction": instruction,
            "updatedAt": datetime.now().isoformat(timespec="seconds"),
            "source": "ai",
        }
        self.generated_report_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return payload

    def _parse_grid(self, value, fallback=5):
        if value is None or value == "":
            return fallback
        match = re.search(r"[1-9]", str(value))
        return int(match.group(0)) if match else fallback

    def _first_value(self, row, names):
        for name in names:
            value = row.get(name)
            if value not in (None, ""):
                return value
        normalized = {re.sub(r"\s+", "", str(key)).lower(): value for key, value in row.items()}
        for name in names:
            value = normalized.get(re.sub(r"\s+", "", str(name)).lower())
            if value not in (None, ""):
                return value
        return ""

    def _row_employee_id(self, row):
        explicit = row.get("员工ID") or row.get("工号") or row.get("employeeId")
        if explicit:
            return self._normalize_employee_id(explicit)
        return f"{row.get('姓名', '')}|{row.get('组织全称', '')}".strip()

    def _clean_compare_value(self, value):
        return re.sub(r"\s+", "", str(value or "").strip())

    def _ledger_adjustments(self, row, original_grid, current_grid):
        adjustments = []

        def add_adjustment(label, before, after, require_before=False):
            before_text = str(before or "").strip()
            after_text = str(after or "").strip()
            if require_before and not before_text:
                return
            if (before_text or after_text) and self._clean_compare_value(before_text) != self._clean_compare_value(after_text):
                adjustments.append({"label": label, "from": before_text or "空白", "to": after_text or "空白"})

        calibrated_grid_value = row.get("校准后九宫格位置")
        if calibrated_grid_value not in (None, "") and original_grid and current_grid and original_grid != current_grid:
            add_adjustment("九宫格位置", GRID_LABELS.get(original_grid, str(original_grid)), GRID_LABELS.get(current_grid, str(current_grid)))
        add_adjustment("AI人才标签", row.get("AI人才标签", ""), row.get("校准后AI人才标签", ""), require_before=True)
        add_adjustment("无成长预警", row.get("无成长预警", ""), row.get("校准后无成长预警", ""))
        return adjustments

    def _normalize_department(self, value):
        normalized = str(value or "").strip()
        normalized = normalized.replace(" > ", "/").replace(">", "/")
        normalized = re.sub(r"/+", "/", normalized)
        return normalized.strip("/")

    def _profile_department_values(self, profile):
        values = [
            profile.get("departmentPathRaw"),
            profile.get("departmentPath"),
            profile.get("组织全称"),
            profile.get("department"),
        ]
        return [self._normalize_department(value) for value in values if value]

    def _profile_matches_review_department(self, profile, review_department):
        review = self._normalize_department(review_department)
        if not review:
            return False
        for profile_department in self._profile_department_values(profile):
            if profile_department and (review == profile_department or review.endswith("/" + profile_department)):
                return True
        return False

    def _profile_for_result(self, result, profiles, profile_by_id):
        employee_id = self._normalize_employee_id(result.get("employeeId"))
        if employee_id in profile_by_id:
            return profile_by_id[employee_id]
        same_name = [profile for profile in profiles if profile.get("name") == result.get("name")]
        if len(same_name) == 1:
            return same_name[0]
        for profile in same_name:
            if self._profile_matches_review_department(profile, result.get("departmentPath")):
                return profile
        return {}

    def _department_levels(self, department_path):
        parts = [part.strip() for part in str(department_path or "").split("/") if part and part.strip()]
        levels = parts[:5] + [""] * max(0, 5 - len(parts))
        return {
            "一级组织": levels[0],
            "二级组织": levels[1],
            "三级组织": levels[2],
            "四级组织": levels[3],
            "五级组织": levels[4],
        }

    def _review_row_to_record(self, row):
        original_grid = self._parse_grid(row.get("九宫格位置"), None)
        calibrated_grid_value = row.get("校准后九宫格位置")
        has_calibrated_grid = calibrated_grid_value not in (None, "")
        current_grid = self._parse_grid(calibrated_grid_value, original_grid)
        supervisor_adjustments = self._ledger_adjustments(row, original_grid, current_grid)
        department_levels = self._department_levels(row.get("组织全称", ""))
        history_value = self._first_value(row, ["近3年人才盘点落格", "近3年九宫格位置", "近三年人才盘点落格", "近三年九宫格位置"])
        history = [part.strip() for part in re.split(r"[/／;；,\n\r]+", str(history_value or "")) if part and part.strip()]
        leadership_detail = [
            [row.get(f"领导力{index}", f"领导力{index}"), row.get(f"得分{index}", "")]
            for index in range(1, 5)
            if row.get(f"领导力{index}") or row.get(f"得分{index}")
        ]
        annual_manager_comment = self._first_value(
            row,
            [
                "2025年度上级评语",
                "2025 年度上级评语",
                "2025年度Manager Comment",
                "2025 Manager Comment",
                "manager comment",
                "Manager Comment",
                "上级评语",
                "年度上级评语",
                "年度绩效评价",
            ],
        )
        original_no_growth_warning = row.get("无成长预警", "")
        calibrated_no_growth_warning = row.get("校准后无成长预警", "") or row.get("无成长预警", "")
        record = {
            "employeeId": self._row_employee_id(row),
            "name": row.get("姓名", ""),
            "group": row.get("群体", ""),
            "departmentPath": row.get("组织全称", ""),
            **department_levels,
            "level": row.get("职级", ""),
            "age": row.get("年龄", ""),
            "tenure": row.get("司龄", ""),
            "performanceLatest": row.get("年度绩效", ""),
            "performanceOriginal": row.get("年度绩效", ""),
            "performanceCalibrated": row.get("校准后绩效", ""),
            "performanceBand": row.get("绩效等级", ""),
            "annualPerformanceReview": annual_manager_comment,
            "managerComment2025": annual_manager_comment,
            "potentialBand": row.get("潜能等级", ""),
            "potentialScore": row.get("潜能综合得分", ""),
            "importedOriginalGrid": original_grid,
            "meetingBaselineGrid": current_grid,
            "gridOriginal": original_grid,
            "gridCurrent": current_grid,
            "gridOriginalLabel": row.get("九宫格位置", ""),
            "gridCurrentLabel": calibrated_grid_value or "",
            "hasCalibratedGrid": has_calibrated_grid,
            "supervisorAdjustments": supervisor_adjustments,
            "hasSupervisorAdjustment": bool(supervisor_adjustments),
            "gridHistory": history_value or "",
            "grid2025": self._parse_grid(history[0], None) if len(history) > 0 else None,
            "grid2024": self._parse_grid(history[1], None) if len(history) > 1 else None,
            "grid2023": self._parse_grid(history[2], None) if len(history) > 2 else None,
            "aiThinking": row.get("AI思维", ""),
            "aiApplication": row.get("AI应用", ""),
            "aiTalentTag": row.get("AI人才标签", ""),
            "aiTalentTagCalibrated": row.get("校准后AI人才标签", ""),
            "aiAbilityOriginal": row.get("校准后AI人才标签") or row.get("AI人才标签", ""),
            "aiAbilityCalibrated": row.get("校准后AI人才标签") or row.get("AI人才标签", ""),
            "noGrowthWarningOriginal": original_no_growth_warning,
            "noGrowthWarningCalibrated": calibrated_no_growth_warning,
            "noGrowthWarning": calibrated_no_growth_warning,
            "backboneOriginal": row.get("是否脊梁骨", ""),
            "backboneCalibrated": row.get("校准后是否脊梁骨", "") or row.get("是否脊梁骨", ""),
            "backbone": row.get("校准后是否脊梁骨", "") or row.get("是否脊梁骨", ""),
            "incentive": row.get("激励(可多选)", ""),
            "incentives": row.get("激励(可多选)", ""),
            "developmentAdvice": row.get("发展建议(可多选)", ""),
            "reviewNote": row.get("综合备注", ""),
            "workflowStep": row.get("当前步骤", ""),
            "workflowOwner": row.get("当前执行人", ""),
            "professionalAbility": {
                "total": row.get("知识及技能", ""),
                "detail": [
                    ["知识及技能", row.get("知识及技能", "")],
                    ["干部品质", row.get("干部品质", "")],
                    ["创新", row.get("创新", "")],
                    ["进取", row.get("进取", "")],
                    ["分享", row.get("分享", "")],
                    ["尊重", row.get("尊重", "")],
                ],
            },
            "growthMindset": {
                "total": "",
                "detail": [
                    ["成就欲", row.get("成就欲", "")],
                    ["韧性", row.get("韧性", "")],
                    ["谦逊好学", row.get("谦逊好学", "")],
                ],
            },
            "leadership": {
                "total": "",
                "detail": leadership_detail,
            },
            "raw": row,
        }
        return self._enrich_with_employee_info(record)

    def _excel_rows(self, excel_path):
        workbook = load_workbook(excel_path, read_only=True, data_only=True)
        try:
            sheet = workbook[workbook.sheetnames[0]]
            rows = sheet.iter_rows(values_only=True)
            headers = [str(value).strip() if value is not None else "" for value in next(rows)]
            parsed = []
            for row in rows:
                item = {headers[index]: value for index, value in enumerate(row) if index < len(headers) and headers[index]}
                if any(value not in (None, "") for value in item.values()):
                    parsed.append(item)
            return headers, parsed
        finally:
            workbook.close()

    def _text(self, value):
        if value is None:
            return ""
        return str(value).strip()

    def _pick_row_value(self, row, names):
        normalized = {re.sub(r"[\s_\-]+", "", str(key or "")).lower(): value for key, value in row.items()}
        for name in names:
            value = row.get(name)
            if value not in (None, ""):
                return value
        for name in names:
            value = normalized.get(re.sub(r"[\s_\-]+", "", str(name or "")).lower())
            if value not in (None, ""):
                return value
        return ""

    def _excel_column_index(self, cell_ref):
        match = re.match(r"([A-Z]+)", str(cell_ref or ""))
        if not match:
            return 0
        index = 0
        for char in match.group(1):
            index = index * 26 + ord(char) - ord("A") + 1
        return index

    def _xlsx_shared_strings(self, archive):
        if "xl/sharedStrings.xml" not in archive.namelist():
            return []
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        strings = []
        for item in root:
            if item.tag.endswith("si"):
                strings.append("".join(item.itertext()))
        return strings

    def _xlsx_sheet_paths(self, archive):
        workbook_root = ET.fromstring(archive.read("xl/workbook.xml"))
        rel_root = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        rels = {
            rel.attrib.get("Id"): rel.attrib.get("Target", "")
            for rel in rel_root
            if rel.tag.endswith("Relationship")
        }
        paths = []
        for sheet in workbook_root.iter():
            if not sheet.tag.endswith("sheet"):
                continue
            relationship_id = sheet.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            target = rels.get(relationship_id, "")
            if target:
                paths.append("xl/" + target.lstrip("/"))
        return paths or [name for name in archive.namelist() if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")]

    def _xlsx_cell_value(self, cell, shared_strings):
        cell_type = cell.attrib.get("t", "")
        value_node = next((child for child in cell if child.tag.endswith("v")), None)
        if cell_type == "inlineStr":
            return self._text("".join(cell.itertext()))
        if value_node is None or value_node.text is None:
            return ""
        value = value_node.text
        if cell_type == "s":
            try:
                return shared_strings[int(value)]
            except (ValueError, IndexError):
                return ""
        return value

    def _xlsx_rows_from_xml(self, source_path: Path):
        rows_by_sheet = []
        with ZipFile(source_path) as archive:
            shared_strings = self._xlsx_shared_strings(archive)
            for sheet_path in self._xlsx_sheet_paths(archive):
                if sheet_path not in archive.namelist():
                    continue
                root = ET.fromstring(archive.read(sheet_path))
                rows = []
                for row_node in root.iter():
                    if not row_node.tag.endswith("row"):
                        continue
                    cells = {}
                    for cell in row_node:
                        if not cell.tag.endswith("c"):
                            continue
                        column = self._excel_column_index(cell.attrib.get("r", ""))
                        if column:
                            cells[column] = self._xlsx_cell_value(cell, shared_strings)
                    if cells:
                        max_column = max(cells)
                        rows.append([cells.get(column, "") for column in range(1, max_column + 1)])
                if rows:
                    rows_by_sheet.append(rows)
        return rows_by_sheet

    def _record_merge_key(self, record):
        employee_id = self._normalize_employee_id(record.get("employeeId") or "")
        if employee_id:
            return employee_id
        return f"{record.get('name', '')}|{record.get('departmentPath', '')}".strip()

    def _folder_file_inventory(self, folder: Path, pattern: str):
        if not folder.exists():
            return []
        files = []
        for path in sorted(folder.glob(pattern), key=lambda item: item.stat().st_mtime, reverse=True):
            if not path.is_file():
                continue
            files.append(
                {
                    "filename": path.name,
                    "size": path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds"),
                }
            )
        return files

    def rebuild_review_from_sources(self):
        self.review_source_dir.mkdir(parents=True, exist_ok=True)
        excel_files = sorted(
            [path for path in self.review_source_dir.glob("*.xlsx") if path.is_file()],
            key=lambda path: (path.stat().st_mtime, path.name),
        )
        merged = {}
        file_stats = []
        for excel_path in excel_files:
            _, rows = self._excel_rows(excel_path)
            for row in rows:
                record = self._review_row_to_record(row)
                merged[self._record_merge_key(record)] = record
            file_stats.append(
                {
                    "filename": excel_path.name,
                    "rowsInFile": len(rows),
                    "size": excel_path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(excel_path.stat().st_mtime).isoformat(timespec="seconds"),
                }
            )
        records = list(merged.values())
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        json_path = self.review_source_dir / f"talent_review_merged_{timestamp}.json"
        json_path.write_text(json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
        for old_json in self.review_source_dir.glob("talent_review_merged_*.json"):
            if old_json != json_path:
                old_json.unlink(missing_ok=True)
        return records, file_stats

    def rebuild_employee_map_from_sources(self):
        self.employee_source_dir.mkdir(parents=True, exist_ok=True)
        items = []
        file_stats = []
        for excel_path in sorted(
            [path for path in self.employee_source_dir.glob("*.xlsx") if path.is_file()],
            key=lambda path: (path.stat().st_mtime, path.name),
        ):
            sheet_items = self._employee_roster_items(excel_path)
            items.extend(sheet_items)
            file_stats.append(
                {
                    "filename": excel_path.name,
                    "rowsInFile": len(sheet_items),
                    "size": excel_path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(excel_path.stat().st_mtime).isoformat(timespec="seconds"),
                }
            )
        by_employee_id = {}
        for item in items:
            employee_id = item.get("employeeId")
            if employee_id:
                by_employee_id[employee_id] = item
        name_counts = {}
        for item in items:
            name = item.get("name")
            if name:
                name_counts[name] = name_counts.get(name, 0) + 1
        payload = {
            "sourceFile": "；".join(stat["filename"] for stat in file_stats),
            "updatedAt": datetime.now(timezone.utc).isoformat(),
            "rows": len(items),
            "byEmployeeId": by_employee_id,
            "byName": {item["name"]: item for item in items if item.get("name") and name_counts.get(item["name"]) == 1},
        }
        self.employee_map_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return payload, file_stats

    def rebuild_annual_performance_from_sources(self):
        self.profile_source_dir.mkdir(parents=True, exist_ok=True)
        merged_by_key = {}
        file_stats = []
        for excel_path in sorted(
            [path for path in self.profile_source_dir.glob("*.xlsx") if path.is_file()],
            key=lambda path: (path.stat().st_mtime, path.name),
        ):
            rows_in_file = 0
            for item in self._annual_performance_items(excel_path):
                key = item.get("employeeId") or item.get("name")
                if key:
                    merged_by_key[key] = item
                    rows_in_file += 1
            file_stats.append(
                {
                    "filename": excel_path.name,
                    "rowsInFile": rows_in_file,
                    "size": excel_path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(excel_path.stat().st_mtime).isoformat(timespec="seconds"),
                }
            )
        merged = list(merged_by_key.values())
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        target = self.profile_source_dir / f"annual_performance_merged_{timestamp}.json"
        target.write_text(json.dumps(merged, ensure_ascii=False, indent=2), encoding="utf-8")
        for old_json in self.profile_source_dir.glob("annual_performance_merged_*.json"):
            if old_json != target:
                old_json.unlink(missing_ok=True)
        return merged, file_stats

    def _integrity_match_rate(self, matched, total):
        if not total:
            return None
        return round(matched * 100 / total, 1)

    def import_integrity_report(self, merged_people=None):
        review_records = self.review_results()
        review_count = len(review_records)
        employee_map = self.employee_map()
        profiles = self.profiles()
        profile_by_id = {
            self._normalize_employee_id(profile.get("employeeId")): profile
            for profile in profiles
            if self._normalize_employee_id(profile.get("employeeId"))
        }
        cadre_360 = self.cadre_360_lookup()
        if merged_people is None:
            merged_people = self.people() if review_count else []

        name_counts = {}
        for record in review_records:
            name = str(record.get("name") or "").strip()
            if name:
                name_counts[name] = name_counts.get(name, 0) + 1
        duplicate_names = sorted(name for name, count in name_counts.items() if count > 1)

        with_employee_id = 0
        roster_matched = 0
        profile_matched = 0
        cadre360_matched = 0
        missing_name = 0
        cadre_in_review = 0

        for result in review_records:
            employee_id = self._normalize_employee_id(result.get("employeeId"))
            if employee_id:
                with_employee_id += 1
            if not str(result.get("name") or "").strip():
                missing_name += 1
            if self._employee_info_for(result):
                roster_matched += 1
            if self._profile_for_result(result, profiles, profile_by_id):
                profile_matched += 1
            leadership360 = self._leadership360_for_result(result, cadre_360)
            if leadership360 and not leadership360.get("demo") and any(
                leadership360.get(key) for key in ("superior", "subordinate", "colleague")
            ):
                cadre360_matched += 1
            if str(result.get("group") or "").strip() == "干部":
                cadre_in_review += 1

        review_ids = {
            self._normalize_employee_id(record.get("employeeId"))
            for record in review_records
            if self._normalize_employee_id(record.get("employeeId"))
        }
        review_name_set = {str(record.get("name") or "").strip() for record in review_records if record.get("name")}

        orphan_profiles = []
        for profile in profiles:
            profile_id = self._normalize_employee_id(profile.get("employeeId"))
            profile_name = str(profile.get("name") or "").strip()
            if profile_id and profile_id in review_ids:
                continue
            if profile_name in review_name_set:
                continue
            orphan_profiles.append(profile_name or profile_id or "未知")

        orphan_360 = []
        for employee_id, item in cadre_360.get("byEmployeeId", {}).items():
            if employee_id not in review_ids:
                orphan_360.append(str(item.get("name") or employee_id))
        for name in cadre_360.get("byName", {}):
            if name not in review_name_set:
                orphan_360.append(name)
        orphan_360 = list(dict.fromkeys(orphan_360))

        checks = []

        def add_check(label, status, detail, level="ok"):
            checks.append({"label": label, "status": status, "detail": detail, "level": level})

        if review_count == 0:
            add_check("盘点台账", "未上传", "请先上传盘点台账 Excel", "warn")
        else:
            merged_count = len(merged_people)
            add_check(
                "盘点台账",
                f"{review_count} 人",
                f"合并后 {merged_count} 人进入系统（九宫格与各分析页数据源）",
                "ok" if merged_count == review_count else "warn",
            )

        if review_count:
            employee_total = len(employee_map.get("byEmployeeId", {}))
            id_rate = self._integrity_match_rate(with_employee_id, review_count)
            add_check(
                "工号覆盖",
                f"{with_employee_id}/{review_count}",
                "有工号时与人员表、绩效、360 关联更准确"
                if id_rate is not None and id_rate < 90
                else "工号覆盖良好",
                "ok" if id_rate is not None and id_rate >= 90 else "warn",
            )

            roster_rate = self._integrity_match_rate(roster_matched, review_count)
            add_check(
                "人员表关联",
                f"{roster_matched}/{review_count}",
                f"全部人员表共 {employee_total} 条；未匹配 {review_count - roster_matched} 人",
                "ok" if roster_rate is not None and roster_rate >= 80 else "warn" if employee_total else "info",
            )

            profile_rate = self._integrity_match_rate(profile_matched, review_count)
            orphan_profile_text = ""
            if orphan_profiles:
                sample = "、".join(orphan_profiles[:3])
                orphan_profile_text = f"；绩效表未挂到台账 {len(orphan_profiles)} 条（如 {sample}）"
            add_check(
                "25年度绩效",
                f"{profile_matched}/{review_count}",
                f"绩效表 {len(profiles)} 条{orphan_profile_text}",
                "ok" if profile_rate is not None and profile_rate >= 70 else "warn" if profiles else "info",
            )

            if cadre_in_review:
                cadre360_rate = self._integrity_match_rate(cadre360_matched, cadre_in_review)
                add_check(
                    "干部360",
                    f"{cadre360_matched}/{cadre_in_review} 干部",
                    "已导入真实 360 评分"
                    if cadre360_matched
                    else "干部分析将使用演示 360 分或空白",
                    "ok" if cadre360_rate is not None and cadre360_rate >= 50 else "warn",
                )

            if duplicate_names:
                sample = "、".join(duplicate_names[:5])
                suffix = "…" if len(duplicate_names) > 5 else ""
                add_check(
                    "重名复查",
                    f"{len(duplicate_names)} 组",
                    f"{sample}{suffix}（依赖工号/部门区分）",
                    "warn",
                )
            else:
                add_check("重名复查", "无重复", "姓名在盘点台账中唯一", "ok")

            if missing_name:
                add_check("姓名字段", f"缺 {missing_name} 条", "部分行缺少姓名，无法进入人员列表", "warn")

            if orphan_360:
                sample = "、".join(orphan_360[:3])
                add_check(
                    "360 未挂台账",
                    f"{len(orphan_360)} 人",
                    f"如 {sample}（360 表有、台账无）",
                    "warn",
                )

        return {
            "checks": checks,
            "duplicateNames": duplicate_names[:20],
            "orphanProfiles": orphan_profiles[:10],
            "orphan360": orphan_360[:10],
            "reviewCount": review_count,
            "mergedPeopleCount": len(merged_people),
        }

    def import_inventory(self):
        review_records = self.review_results()
        employee_map = self.employee_map()
        baseline = self.calibration_baseline()
        review_file_list = self._folder_file_inventory(self.review_source_dir, "*.xlsx")
        employee_file_list = self._folder_file_inventory(self.employee_source_dir, "*.xlsx")
        profile_file_list = self._folder_file_inventory(self.profile_source_dir, "*.xlsx")
        cadre_360_file_list = self._folder_file_inventory(self.cadre_360_source_dir, "*.xlsx")
        cadre_360_data = self._read_json(self.cadre_360_path, {})
        no_growth_file_list = self._folder_file_inventory(self.no_growth_source_dir, "*.xlsx")
        no_growth_merged = self._read_no_growth_merged()
        talent_pool_file_list = self._folder_file_inventory(self.talent_pool_source_dir, "*.xlsx")
        talent_pool_data = self.talent_pools()
        merged_people = self.people()

        def module_block(label, files, total_people):
            return {
                "label": label,
                "fileCount": len(files),
                "totalPeople": total_people,
                "files": files,
            }

        return {
            "summary": {
                "peopleCount": len(merged_people),
                "reviewDataSource": self.review_data_source(),
                "reviewPeople": len(review_records),
            },
            "integrity": self.import_integrity_report(merged_people=merged_people),
            "review": module_block("盘点台账", review_file_list, len(review_records)),
            "employee": module_block("全部人员", employee_file_list, len(employee_map.get("byEmployeeId", {}))),
            "profiles": module_block("25年度绩效", profile_file_list, len(self.profiles())),
            "cadre360": module_block("干部360评分", cadre_360_file_list, cadre_360_data.get("rows", 0) if isinstance(cadre_360_data, dict) else 0),
            "noGrowth": module_block("无成长表", no_growth_file_list, len(no_growth_merged)),
            "talentPool": module_block("人才池", talent_pool_file_list, len(talent_pool_data.get("pools", []))),
            "baseline": {
                "label": "初始基准",
                "totalPeople": len(baseline.get("byEmployeeId", {})),
                "updatedAt": baseline.get("updatedAt", ""),
            },
        }

    def refresh_all_imports(self):
        self.rebuild_review_from_sources()
        self.rebuild_employee_map_from_sources()
        self.rebuild_annual_performance_from_sources()
        self.rebuild_cadre_360_from_sources()
        self.rebuild_no_growth_from_sources()
        self.rebuild_talent_pools_from_sources()
        return self.import_inventory()

    def import_baseline_excels(self, files):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        records = []
        saved_files = []
        for index, (source_path, filename) in enumerate(files, start=1):
            safe_name = Path(filename).name or f"baseline_review_{timestamp}_{index}.xlsx"
            headers, rows = self._excel_rows(Path(source_path))
            records.extend(self._review_row_to_record(row) for row in rows)
            saved_files.append(safe_name)
        baseline = self.replace_calibration_baseline(records, saved_files)
        return {
            "rows": len(records),
            "files": saved_files,
            "baselineRows": len(baseline.get("byEmployeeId", {})),
            "message": "初始基准已补录；当前校准进度未被覆盖。",
        }

    def import_review_excel(self, source_path: Path, filename: str):
        return self.import_review_excels([(source_path, filename)])

    def import_review_excels(self, files):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        self.review_source_dir.mkdir(parents=True, exist_ok=True)
        saved_files = []
        added_rows = 0
        for index, (source_path, filename) in enumerate(files, start=1):
            safe_name = Path(filename).name or f"talent_review_{timestamp}_{index}.xlsx"
            excel_path = self.review_source_dir / safe_name
            excel_path.write_bytes(Path(source_path).read_bytes())
            _, rows = self._excel_rows(excel_path)
            added_rows += len(rows)
            saved_files.append(excel_path.name)
        records, file_stats = self.rebuild_review_from_sources()
        baseline = self.ensure_calibration_baseline(records, [item["filename"] for item in file_stats])
        return {
            "rows": len(records),
            "addedRows": added_rows,
            "files": saved_files,
            "inventory": file_stats,
            "baselineRows": len(baseline.get("byEmployeeId", {})),
            "message": f"已追加 {len(saved_files)} 个文件，当前合计 {len(records)} 人。",
        }

    def import_profiles_json(self, data, filename: str):
        return self.import_profiles_jsons([(data, filename)])

    def import_profiles_jsons(self, files):
        merged = []
        source_files = []
        for data, filename in files:
            profiles = data.get("profiles") if isinstance(data, dict) and "profiles" in data else data
            if not isinstance(profiles, list):
                raise ValueError("人才档案 JSON 必须是数组，或包含 profiles 数组。")
            for profile in profiles:
                normalized_profile = dict(profile)
                if normalized_profile.get("employeeId") not in (None, ""):
                    normalized_profile["employeeId"] = self._normalize_employee_id(normalized_profile.get("employeeId"))
                merged.append(self._enrich_with_employee_info(normalized_profile))
            source_files.append(Path(filename).name or "profiles.json")
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        self._clear_imported_files(self.profile_source_dir, ["*.json"])
        target = self.profile_source_dir / f"people_profiles_merged_{timestamp}.json"
        target.write_text(json.dumps(merged, ensure_ascii=False, indent=2), encoding="utf-8")
        return {"rows": len(merged), "files": source_files, "jsonPath": str(target)}

    def import_annual_performance_excels(self, files):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        self.profile_source_dir.mkdir(parents=True, exist_ok=True)
        saved_files = []
        added_rows = 0
        for index, (source_path, filename) in enumerate(files, start=1):
            source_path = Path(source_path)
            safe_name = Path(filename).name or f"annual_performance_{timestamp}_{index}.xlsx"
            target_excel = self.profile_source_dir / safe_name
            target_excel.write_bytes(source_path.read_bytes())
            added_rows += len(self._annual_performance_items(target_excel))
            saved_files.append(safe_name)
        merged, file_stats = self.rebuild_annual_performance_from_sources()
        if not merged:
            raise ValueError("未识别到绩效 Excel 中的有效数据，请确认表内包含姓名/员工和总评语。")
        return {
            "rows": len(merged),
            "addedRows": added_rows,
            "files": saved_files,
            "inventory": file_stats,
            "message": f"已追加 {len(saved_files)} 个文件，当前合计 {len(merged)} 人。",
        }

    def _annual_performance_items(self, source_path: Path):
        rows_by_sheet = self._xlsx_rows_from_xml(source_path)
        if not rows_by_sheet:
            headers, rows = self._excel_rows(source_path)
            rows_by_sheet = [[headers] + [[row.get(header, "") for header in headers] for row in rows]]
        items = []
        for rows in rows_by_sheet:
            items.extend(self._annual_performance_items_from_rows(rows))
        return items

    def _annual_performance_items_from_rows(self, rows):
        if not rows:
            return []
        name_markers = {"员工", "姓名", "员工姓名", "人员姓名"}
        id_markers = {"工号", "员工ID", "员工编号"}
        comment_markers = {"总评语", "2025年度上级评语", "年度绩效评价", "上级评语"}
        header_scan_rows = min(len(rows), 12)

        def clean(value):
            return re.sub(r"\s+", "", str(value or "").strip())

        def find_column(markers):
            marker_set = {clean(marker) for marker in markers}
            for row_index in range(header_scan_rows):
                for col_index, value in enumerate(rows[row_index]):
                    if clean(value) in marker_set:
                        return row_index, col_index
            return None, None

        name_row, name_col = find_column(name_markers)
        comment_row, comment_col = find_column(comment_markers)
        id_row, id_col = find_column(id_markers)
        if name_col is None or comment_col is None:
            return []
        start_row = max(row for row in (name_row, comment_row, id_row or 0) if row is not None) + 1
        items = []
        seen = set()
        for row in rows[start_row:]:
            name = self._text(row[name_col] if name_col < len(row) else "")
            comment = self._text(row[comment_col] if comment_col < len(row) else "")
            employee_id = self._normalize_employee_id(row[id_col]) if id_col is not None and id_col < len(row) else ""
            if not name or not comment:
                continue
            key = employee_id or name
            if key in seen:
                continue
            seen.add(key)
            items.append(
                {
                    "employeeId": employee_id,
                    "name": name,
                    "annualPerformanceReview": comment,
                    "managerComment2025": comment,
                    "performanceHistory": [
                        {
                            "period": "2025年度",
                            "managerComment": comment,
                        }
                    ],
                }
            )
        return items

    # ----- 无成长表（无成长预警导入模板）-----
    def import_no_growth_excels(self, files):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        self.no_growth_source_dir.mkdir(parents=True, exist_ok=True)
        saved_files = []
        added_rows = 0
        for index, (source_path, filename) in enumerate(files, start=1):
            source_path = Path(source_path)
            safe_name = Path(filename).name or f"no_growth_{timestamp}_{index}.xlsx"
            target_excel = self.no_growth_source_dir / safe_name
            target_excel.write_bytes(source_path.read_bytes())
            added_rows += len(self._no_growth_items(target_excel))
            saved_files.append(safe_name)
        merged, file_stats = self.rebuild_no_growth_from_sources()
        if not merged:
            raise ValueError("未识别到无成长表中的有效数据，请确认表内包含姓名/工号与各维度『是否预警』、『综合预警』列。")
        return {
            "rows": len(merged),
            "addedRows": added_rows,
            "files": saved_files,
            "inventory": file_stats,
            "message": f"已追加 {len(saved_files)} 个文件，当前合计 {len(merged)} 人。",
        }

    def rebuild_no_growth_from_sources(self):
        self.no_growth_source_dir.mkdir(parents=True, exist_ok=True)
        merged_by_key = {}
        file_stats = []
        for excel_path in sorted(
            [path for path in self.no_growth_source_dir.glob("*.xlsx") if path.is_file()],
            key=lambda path: (path.stat().st_mtime, path.name),
        ):
            rows_in_file = 0
            for item in self._no_growth_items(excel_path):
                key = item.get("employeeId") or item.get("name")
                if key:
                    merged_by_key[key] = item
                    rows_in_file += 1
            file_stats.append(
                {
                    "filename": excel_path.name,
                    "rowsInFile": rows_in_file,
                    "size": excel_path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(excel_path.stat().st_mtime).isoformat(timespec="seconds"),
                }
            )
        merged = list(merged_by_key.values())
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        target = self.no_growth_source_dir / f"no_growth_merged_{timestamp}.json"
        target.write_text(json.dumps(merged, ensure_ascii=False, indent=2), encoding="utf-8")
        for old_json in self.no_growth_source_dir.glob("no_growth_merged_*.json"):
            if old_json != target:
                old_json.unlink(missing_ok=True)
        return merged, file_stats

    def _no_growth_items(self, source_path: Path):
        rows_by_sheet = self._xlsx_rows_from_xml(source_path)
        if not rows_by_sheet:
            headers, rows = self._excel_rows(source_path)
            rows_by_sheet = [[headers] + [[row.get(header, "") for header in headers] for row in rows]]
        items = []
        for rows in rows_by_sheet:
            items.extend(self._no_growth_items_from_rows(rows))
        return items

    def _no_growth_items_from_rows(self, rows):
        if not rows:
            return []

        def clean(value):
            return re.sub(r"\s+", "", str(value or "").strip())

        sub_row_idx = None
        for idx in range(min(len(rows), 8)):
            cells = [clean(cell) for cell in rows[idx]]
            if "姓名" in cells and any(marker in cells for marker in ("工号", "员工ID", "员工编号")):
                sub_row_idx = idx
                break
        if sub_row_idx is None:
            return []

        sub_row = rows[sub_row_idx]
        group_row = rows[sub_row_idx - 1] if sub_row_idx > 0 else []
        column_count = max(len(group_row), len(sub_row))

        group_labels = [""] * column_count
        current_label = ""
        for col in range(column_count):
            raw = clean(group_row[col]) if col < len(group_row) else ""
            if raw:
                current_label = raw
            group_labels[col] = current_label

        name_col = id_col = None
        for col in range(len(sub_row)):
            text = clean(sub_row[col])
            if text == "姓名" and name_col is None:
                name_col = col
            elif text in ("工号", "员工ID", "员工编号") and id_col is None:
                id_col = col
        if name_col is None:
            return []

        overall_col = None
        for col in range(column_count):
            if "综合预警" in group_labels[col]:
                overall_col = col
                break

        group_columns = {}
        for col in range(column_count):
            group_columns.setdefault(group_labels[col], []).append(col)

        dimension_defs = [
            ("晋升", "晋升"),
            ("人才盘点", "人才盘点"),
            ("绩效", "绩效"),
            ("进取价值观分数", "进取价值观"),
            ("360", "360评估"),
            ("价值观品质红线", "价值观品质红线"),
            ("最新无成长状态", "最新无成长状态"),
            ("AI人才标签", "AI人才标签"),
        ]

        start_row = sub_row_idx + 1
        items = []
        seen = set()
        for row in rows[start_row:]:
            def cell(col):
                if col is None or col >= len(row):
                    return ""
                return self._text(row[col])

            name = cell(name_col)
            employee_id = (
                self._normalize_employee_id(row[id_col])
                if id_col is not None and id_col < len(row)
                else ""
            )
            if not name and not employee_id:
                continue
            key = employee_id or name
            if key in seen:
                continue
            seen.add(key)

            overall_raw = clean(cell(overall_col))
            if overall_raw in ("是", "否"):
                verdict = overall_raw
            elif overall_raw:
                verdict = "是" if overall_raw in ("有", "预警", "y", "Y", "true", "True", "1") else "否"
            else:
                verdict = ""

            dimensions = []
            for group_label, friendly in dimension_defs:
                cols = group_columns.get(group_label)
                if not cols:
                    continue
                verdict_col = None
                detail_pairs = []
                for col in cols:
                    sub = clean(sub_row[col]) if col < len(sub_row) else ""
                    value = cell(col)
                    if sub == "是否预警":
                        verdict_col = col
                    elif value and clean(value) not in ("/", "-", "", "否"):
                        detail_pairs.append({"label": sub, "value": value})
                dim_flag = clean(cell(verdict_col)) if verdict_col is not None else ""
                dimensions.append(
                    {
                        "name": friendly,
                        "flag": dim_flag,
                        "warned": dim_flag == "是",
                        "details": detail_pairs,
                    }
                )

            items.append(
                {
                    "employeeId": employee_id,
                    "name": name,
                    "verdict": verdict,
                    "dimensions": dimensions,
                    "hasData": True,
                }
            )
        return items

    def _read_no_growth_merged(self):
        latest = self._latest_json_in(self.no_growth_source_dir)
        if not latest:
            return []
        data = self._read_json(latest, [])
        return data if isinstance(data, list) else []

    def no_growth_lookup(self):
        by_id = {}
        by_name = {}
        for item in self._read_no_growth_merged():
            if not isinstance(item, dict):
                continue
            employee_id = self._normalize_employee_id(item.get("employeeId"))
            if employee_id:
                by_id[employee_id] = item
            name = str(item.get("name") or "").strip()
            if name:
                by_name.setdefault(name, item)
        return {"byEmployeeId": by_id, "byName": by_name}

    def _parse_score(self, value):
        if value in (None, "", "-"):
            return None
        try:
            return round(float(str(value).strip()), 2)
        except (TypeError, ValueError):
            return None

    def _cadre_360_items_from_rows(self, rows):
        if not rows:
            return []
        name_markers = {"员工", "姓名", "员工姓名", "人员姓名"}
        id_markers = {"工号", "员工ID", "员工编号"}
        superior_markers = {"上级", "上级评分", "上级评价"}
        subordinate_markers = {"下级", "下级评分", "下级评价"}
        colleague_markers = {"同事", "同事评分", "同事评价"}
        self_markers = {"自评", "自评得分"}
        other_markers = {"他评", "他评得分", "他人评价"}
        header_scan_rows = min(len(rows), 12)

        def clean(value):
            return re.sub(r"\s+", "", str(value or "").strip())

        def find_column(markers):
            marker_set = {clean(marker) for marker in markers}
            for row_index in range(header_scan_rows):
                for col_index, value in enumerate(rows[row_index]):
                    if clean(value) in marker_set:
                        return row_index, col_index
            return None, None

        name_row, name_col = find_column(name_markers)
        id_row, id_col = find_column(id_markers)
        superior_row, superior_col = find_column(superior_markers)
        subordinate_row, subordinate_col = find_column(subordinate_markers)
        colleague_row, colleague_col = find_column(colleague_markers)
        self_row, self_col = find_column(self_markers)
        other_row, other_col = find_column(other_markers)
        if name_col is None:
            return []
        start_row = max(row for row in (name_row, id_row or 0, superior_row or 0, subordinate_row or 0, colleague_row or 0) if row is not None) + 1
        items = []
        seen = set()
        for row in rows[start_row:]:
            name = self._text(row[name_col] if name_col < len(row) else "")
            if not name:
                continue
            employee_id = self._normalize_employee_id(row[id_col]) if id_col is not None and id_col < len(row) else ""
            superior = self._parse_score(row[superior_col] if superior_col is not None and superior_col < len(row) else None)
            subordinate = self._parse_score(row[subordinate_col] if subordinate_col is not None and subordinate_col < len(row) else None)
            colleague = self._parse_score(row[colleague_col] if colleague_col is not None and colleague_col < len(row) else None)
            self_score = self._parse_score(row[self_col] if self_col is not None and self_col < len(row) else None)
            other_score = self._parse_score(row[other_col] if other_col is not None and other_col < len(row) else None)
            if superior is None and subordinate is None and colleague is None:
                continue
            key = employee_id or name
            if key in seen:
                continue
            seen.add(key)
            items.append(
                {
                    "employeeId": employee_id,
                    "name": name,
                    "superior": superior,
                    "subordinate": subordinate,
                    "colleague": colleague,
                    "self": self_score,
                    "other": other_score,
                }
            )
        return items

    def _cadre_360_items(self, source_path: Path):
        rows_by_sheet = self._xlsx_rows_from_xml(source_path)
        if not rows_by_sheet:
            headers, rows = self._excel_rows(source_path)
            rows_by_sheet = [[headers] + [[row.get(header, "") for header in headers] for row in rows]]
        items = []
        for rows in rows_by_sheet:
            items.extend(self._cadre_360_items_from_rows(rows))
        return items

    def rebuild_cadre_360_from_sources(self):
        self.cadre_360_source_dir.mkdir(parents=True, exist_ok=True)
        merged_by_key = {}
        file_stats = []
        for excel_path in sorted(
            [path for path in self.cadre_360_source_dir.glob("*.xlsx") if path.is_file()],
            key=lambda path: (path.stat().st_mtime, path.name),
        ):
            rows_in_file = 0
            for item in self._cadre_360_items(excel_path):
                key = item.get("employeeId") or item.get("name")
                if key:
                    merged_by_key[key] = item
                    rows_in_file += 1
            file_stats.append(
                {
                    "filename": excel_path.name,
                    "rowsInFile": rows_in_file,
                    "size": excel_path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(excel_path.stat().st_mtime).isoformat(timespec="seconds"),
                }
            )
        merged = list(merged_by_key.values())
        by_employee_id = {item["employeeId"]: item for item in merged if item.get("employeeId")}
        name_counts = {}
        for item in merged:
            name = item.get("name")
            if name:
                name_counts[name] = name_counts.get(name, 0) + 1
        by_name = {item["name"]: item for item in merged if item.get("name") and name_counts.get(item["name"]) == 1}
        payload = {
            "updatedAt": datetime.now(timezone.utc).isoformat(),
            "rows": len(merged),
            "byEmployeeId": by_employee_id,
            "byName": by_name,
        }
        self.cadre_360_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return merged, file_stats

    def cadre_360_lookup(self):
        data = self._read_json(self.cadre_360_path, {"byEmployeeId": {}, "byName": {}})
        return {
            "byEmployeeId": data.get("byEmployeeId", {}) if isinstance(data, dict) else {},
            "byName": data.get("byName", {}) if isinstance(data, dict) else {},
        }

    def _demo_leadership360_for(self, result):
        employee_id = self._normalize_employee_id(result.get("employeeId"))
        name = str(result.get("name") or "").strip()
        key = employee_id or name
        if not key:
            return {}
        seed = sum(ord(ch) for ch in key)
        presets = [
            {"superior": 4.55, "subordinate": 4.42, "colleague": 4.38, "selfScore": 4.40, "peerScore": 4.45},
            {"superior": 3.65, "subordinate": 4.28, "colleague": 4.15, "selfScore": 4.10, "peerScore": 4.02},
            {"superior": 3.48, "subordinate": 3.82, "colleague": 4.12, "selfScore": 3.90, "peerScore": 3.85},
            {"superior": 4.10, "subordinate": 3.70, "colleague": 3.68, "selfScore": 3.95, "peerScore": 3.88},
            {"superior": 4.35, "subordinate": 4.51, "colleague": 4.48, "selfScore": 4.40, "peerScore": 4.46},
            {"superior": 4.20, "subordinate": 3.55, "colleague": 4.05, "selfScore": 3.88, "peerScore": 3.92},
        ]
        preset = presets[seed % len(presets)]
        return {
            "employeeId": employee_id,
            "name": name,
            **preset,
            "demo": True,
        }

    def _leadership360_for_result(self, result, lookup):
        employee_id = self._normalize_employee_id(result.get("employeeId"))
        if employee_id and employee_id in lookup["byEmployeeId"]:
            return dict(lookup["byEmployeeId"][employee_id])
        name = str(result.get("name") or "").strip()
        if name and name in lookup["byName"]:
            return dict(lookup["byName"][name])
        if str(result.get("group") or "").strip() == "干部":
            return self._demo_leadership360_for(result)
        return {}

    def import_cadre_360_excels(self, files):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        self.cadre_360_source_dir.mkdir(parents=True, exist_ok=True)
        saved_files = []
        added_rows = 0
        for index, (source_path, filename) in enumerate(files, start=1):
            source_path = Path(source_path)
            safe_name = Path(filename).name or f"cadre_360_{timestamp}_{index}.xlsx"
            target_excel = self.cadre_360_source_dir / safe_name
            target_excel.write_bytes(source_path.read_bytes())
            added_rows += len(self._cadre_360_items(target_excel))
            saved_files.append(safe_name)
        merged, file_stats = self.rebuild_cadre_360_from_sources()
        if not merged:
            raise ValueError("未识别到干部360评分 Excel 中的有效数据，请确认表内包含姓名及上级/下级/同事评分列。")
        return {
            "rows": len(merged),
            "addedRows": added_rows,
            "files": saved_files,
            "inventory": file_stats,
            "message": f"已追加 {len(saved_files)} 个文件，当前合计 {len(merged)} 人。",
        }

    def _profiles_from_json(self, data):
        profiles = data.get("profiles") if isinstance(data, dict) and "profiles" in data else data
        if not isinstance(profiles, list):
            raise ValueError("人才档案 JSON 必须是数组，或包含 profiles 数组。")
        return profiles

    def import_employee_roster_excel(self, source_path: Path, filename: str):
        return self.import_employee_roster_excels([(source_path, filename)])

    def _employee_roster_items(self, source_path: Path):
        items = []
        header_markers = {
            "直线经理", "职务", "姓名", "工号", "员工ID",
            "POIdEmpAdmin-ExportName", "POldEmpAdmin-ExportName", "OIdJobPost", "OIdJobPost-ExportName",
        }
        normalized_markers = {re.sub(r"[\s_\-]+", "", marker).lower() for marker in header_markers}

        def parse_sheet_rows(sheet_rows):
            sheet_items = []
            if not sheet_rows:
                return sheet_items
            header_row = None
            headers = []
            scan_rows = min(len(sheet_rows), 20)
            for row_index in range(scan_rows):
                candidate = [self._text(value) for value in sheet_rows[row_index]]
                candidate_norm = {re.sub(r"[\s_\-]+", "", header).lower() for header in candidate if header}
                if candidate_norm.intersection(normalized_markers):
                    header_row = row_index
                    headers = candidate
                    if {"姓名", "工号"}.issubset(set(candidate)) or {"姓名", "直线经理"}.issubset(set(candidate)):
                        break
            if header_row is None:
                return sheet_items
            for row_values in sheet_rows[header_row + 1:]:
                row = {
                    headers[index]: row_values[index] if index < len(row_values) else ""
                    for index in range(len(headers))
                    if headers[index]
                }
                if not any(value not in (None, "") for value in row.values()):
                    continue

                name = self._text(self._pick_row_value(row, ["姓名", "Name", "ExportName", "EmpName", "OIdEmp-ExportName", "OIdEmpAdmin-ExportName", "FName", "员工姓名"]))
                employee_id = self._normalize_employee_id(self._text(self._pick_row_value(row, ["工号", "员工ID", "employeeId", "EmpId", "OIdEmp", "OIdEmpAdmin", "PersonId", "UserId", "Code", "EmployeeCode", "JobNumber"])))
                if not name and not employee_id:
                    continue

                levels = [self._text(self._pick_row_value(row, [key])) for key in ("一级组织", "二级组织", "三级组织", "四级组织", "五级组织")]
                levels = [value for value in levels if value]
                title = self._text(self._pick_row_value(row, ["职位", "岗位", "Title", "JobTitle", "岗位名称", "OIdJobPosition_Name"]))
                job_post = self._text(self._pick_row_value(row, ["职务", "OIdJobPost", "OIdJobPost-ExportName", "岗位", "职位"]))
                primary_sequence = self._text(self._pick_row_value(row, ["一级序列", "一级业务序列", "一级职类", "PrimarySequence"]))
                secondary_sequence = self._text(self._pick_row_value(row, ["二级序列", "二级业务序列", "二级职类", "SecondarySequence"]))
                sheet_items.append(
                    {
                        "employeeId": employee_id,
                        "name": name,
                        "manager": self._text(self._pick_row_value(row, ["直线经理", "POIdEmpAdmin-ExportName", "POldEmpAdmin-ExportName", "直接上级", "上级姓名", "Manager", "ManagerName"])),
                        "managerEmail": self._text(self._pick_row_value(row, ["直线经理邮箱", "上级邮箱", "ManagerEmail", "POIdEmpAdmin-Email"])),
                        "title": title,
                        "level": self._text(self._pick_row_value(row, ["职级", "Level", "Rank", "OIdJobLevel_Name"])),
                        "sequence": job_post,
                        "primarySequence": primary_sequence,
                        "secondarySequence": secondary_sequence,
                        "departmentPath": self._text(self._pick_row_value(row, ["组织全称", "部门全称", "部门路径", "OrganizationFullName", "DeptFullName", "LookupPrefix_OIdDepartment_POIdOrgAdminNameTreePath", "parent_Name"])) or "/".join(levels),
                        "一级组织": self._text(self._pick_row_value(row, ["一级组织"])),
                        "二级组织": self._text(self._pick_row_value(row, ["二级组织"])),
                        "三级组织": self._text(self._pick_row_value(row, ["三级组织"])),
                        "四级组织": self._text(self._pick_row_value(row, ["四级组织"])),
                        "五级组织": self._text(self._pick_row_value(row, ["五级组织"])),
                        "age": self._text(self._pick_row_value(row, ["年龄", "Age"])),
                        "tenure": self._text(self._pick_row_value(row, ["累计司龄", "司龄", "Tenure"])),
                        "email": self._text(self._pick_row_value(row, ["企业邮箱", "邮箱", "Email"])),
                    }
                )
            return sheet_items

        for sheet_rows in self._xlsx_rows_from_xml(source_path):
            items.extend(parse_sheet_rows(sheet_rows))

        if not items:
            workbook = load_workbook(source_path, data_only=True)
            try:
                for sheet in workbook.worksheets:
                    sheet_rows = [
                        [sheet.cell(row=row_number, column=column).value for column in range(1, sheet.max_column + 1)]
                        for row_number in range(1, sheet.max_row + 1)
                    ]
                    items.extend(parse_sheet_rows(sheet_rows))
            finally:
                workbook.close()

        if not items:
            raise ValueError("未识别到全部人员 Excel 中的有效人员数据。请确认表内有姓名/工号/直线经理/职务等人员数据行。")
        return items

    def import_employee_roster_excels(self, files):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        self.employee_source_dir.mkdir(parents=True, exist_ok=True)
        saved_files = []
        added_rows = 0
        for source_path, filename in files:
            safe_name = Path(filename).name or f"employee_roster_{timestamp}.xlsx"
            target = self.employee_source_dir / safe_name
            target.write_bytes(Path(source_path).read_bytes())
            added_rows += len(self._employee_roster_items(target))
            saved_files.append(safe_name)
        payload, file_stats = self.rebuild_employee_map_from_sources()
        return {
            "rows": payload.get("rows", 0),
            "addedRows": added_rows,
            "files": saved_files,
            "inventory": file_stats,
            "message": f"已追加 {len(saved_files)} 个文件，当前映射 {len(payload.get('byEmployeeId', {}))} 人。",
        }

    def overrides(self):
        data = self._read_json(self.overrides_path, {"changes": []})
        if isinstance(data, list):
            return {"changes": data}
        return {"changes": data.get("changes", [])}

    def calibration_baseline(self):
        data = self._read_json(
            self.baseline_path,
            {"version": "2026-talent-calibration-baseline-v1", "createdAt": "", "updatedAt": "", "byEmployeeId": {}, "byName": {}},
        )
        if not isinstance(data, dict):
            data = {}
        return {
            "version": "2026-talent-calibration-baseline-v1",
            "createdAt": data.get("createdAt", ""),
            "updatedAt": data.get("updatedAt", ""),
            "sourceFiles": data.get("sourceFiles", []),
            "byEmployeeId": data.get("byEmployeeId", {}) if isinstance(data.get("byEmployeeId"), dict) else {},
            "byName": data.get("byName", {}) if isinstance(data.get("byName"), dict) else {},
        }

    def _baseline_record(self, record):
        grid = record.get("meetingBaselineGrid", record.get("gridCurrent", record.get("gridOriginal")))
        grid = int(grid) if grid not in (None, "") else None
        return {
            "employeeId": record.get("employeeId", ""),
            "name": record.get("name", ""),
            "departmentPath": record.get("departmentPath", ""),
            "grid": grid,
            "gridImportedOriginal": record.get("importedOriginalGrid", record.get("gridOriginal")),
            "performance": record.get("performanceOriginal", ""),
            "ai": record.get("aiAbilityCalibrated", record.get("aiAbilityOriginal", "")),
            "growth": record.get("noGrowthWarningOriginal", record.get("noGrowthWarningCalibrated", "")),
            "incentives": self._normalize_multi_value(record.get("incentives", "")),
            "development": self._normalize_multi_value(record.get("developmentAdvice", "")),
        }

    def ensure_calibration_baseline(self, records=None, source_files=None, replace=False):
        records = records if records is not None else self.review_results()
        baseline = self.calibration_baseline()
        by_employee_id = baseline["byEmployeeId"]
        by_name = baseline["byName"]
        timestamp = datetime.now(timezone.utc).isoformat()
        added = 0
        for record in records or []:
            employee_id = record.get("employeeId", "")
            name = record.get("name", "")
            if not employee_id and not name:
                continue
            if employee_id and employee_id in by_employee_id and not replace:
                continue
            if not employee_id and name in by_name and not replace:
                continue
            snapshot = self._baseline_record(record)
            if employee_id:
                by_employee_id[employee_id] = snapshot
            if name and (name not in by_name or replace):
                by_name[name] = snapshot
            added += 1
        if added or replace or not self.baseline_path.exists():
            payload = {
                "version": "2026-talent-calibration-baseline-v1",
                "createdAt": baseline.get("createdAt") or timestamp,
                "updatedAt": timestamp,
                "sourceFiles": sorted(set((baseline.get("sourceFiles") or []) + (source_files or []))),
                "byEmployeeId": by_employee_id,
                "byName": by_name,
            }
            self.baseline_path.parent.mkdir(parents=True, exist_ok=True)
            self.baseline_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
            return payload
        return baseline

    def replace_calibration_baseline(self, records, source_files=None):
        return self.ensure_calibration_baseline(records, source_files, replace=True)

    def _baseline_for_record(self, record):
        baseline = self.ensure_calibration_baseline()
        employee_id = record.get("employeeId", "")
        name = record.get("name", "")
        return baseline["byEmployeeId"].get(employee_id) or baseline["byName"].get(name) or self._baseline_record(record)

    def calibration_history(self):
        data = self._read_json(
            self.history_path,
            {"version": "2026-talent-calibration-history-v1", "updatedAt": "", "events": []},
        )
        events = data.get("events", []) if isinstance(data, dict) else []
        return {
            "version": "2026-talent-calibration-history-v1",
            "updatedAt": data.get("updatedAt", "") if isinstance(data, dict) else "",
            "events": events,
        }

    def people(self):
        profiles = self.profiles()
        profile_by_id = {item.get("employeeId"): item for item in profiles}
        cadre_360_lookup = self.cadre_360_lookup()
        no_growth_lookup = self.no_growth_lookup()
        change_by_id = {item.get("employeeId"): item for item in self.overrides()["changes"]}
        merged = []
        for result in self.review_results():
            result = self._enrich_with_employee_info(result)
            raw = result.get("raw", {}) if isinstance(result.get("raw"), dict) else {}
            if raw:
                raw_original_grid = self._parse_grid(raw.get("九宫格位置"), None)
                raw_calibrated_value = raw.get("校准后九宫格位置")
                raw_has_calibrated_grid = raw_calibrated_value not in (None, "")
                raw_current_grid = self._parse_grid(raw_calibrated_value, raw_original_grid)
                result["gridOriginal"] = raw_original_grid
                result["meetingBaselineGrid"] = raw_current_grid
                result["gridCurrent"] = raw_current_grid
                result["hasCalibratedGrid"] = raw_has_calibrated_grid
            if "supervisorAdjustments" not in result and isinstance(result.get("raw"), dict):
                original_for_adjustment = self._parse_grid(raw.get("九宫格位置"), result.get("gridOriginal"))
                current_for_adjustment = self._parse_grid(raw.get("校准后九宫格位置"), original_for_adjustment)
                supervisor_adjustments = self._ledger_adjustments(result.get("raw", {}), original_for_adjustment, current_for_adjustment)
                result["supervisorAdjustments"] = supervisor_adjustments
                result["hasSupervisorAdjustment"] = bool(supervisor_adjustments)
            employee_id = result.get("employeeId")
            change = change_by_id.get(employee_id, {})
            baseline = self._baseline_for_record(result)
            grid_original = baseline.get("grid", result.get("meetingBaselineGrid", result.get("gridCurrent", result.get("gridOriginal"))))
            grid_current = change.get("calibratedGrid", result.get("gridCurrent", grid_original))
            grid_original = int(grid_original) if grid_original not in (None, "") else None
            grid_current = int(grid_current) if grid_current not in (None, "") else None
            has_calibrated_grid = bool(result.get("hasCalibratedGrid") or change.get("calibratedGrid"))
            ai_original = baseline.get("ai", result.get("aiAbilityOriginal", ""))
            ai_calibrated = change.get("aiAbilityCalibrated", result.get("aiAbilityCalibrated", ai_original))
            ledger_growth_original = str(
                raw.get("无成长预警", "") or result.get("noGrowthWarningOriginal", "") or ""
            ).strip()
            ledger_growth_calibrated = str(
                raw.get("校准后无成长预警", "")
                or raw.get("无成长预警", "")
                or result.get("noGrowthWarningCalibrated", "")
                or ""
            ).strip()
            growth_original = ledger_growth_original or baseline.get("growth", "") or ledger_growth_calibrated
            no_growth_import = (
                no_growth_lookup["byEmployeeId"].get(self._normalize_employee_id(employee_id))
                or no_growth_lookup["byName"].get(str(result.get("name") or "").strip())
            )
            no_growth_calibrated = change.get(
                "noGrowthWarningCalibrated",
                ledger_growth_calibrated or result.get("noGrowthWarningCalibrated", growth_original),
            )
            backbone_calibrated = change.get(
                "backboneCalibrated",
                result.get("backboneCalibrated", result.get("backboneOriginal", "")),
            )
            incentives_original = baseline.get("incentives", result.get("incentives", ""))
            development_original = baseline.get("development", result.get("developmentAdvice", ""))
            performance_original = result.get("performanceOriginal", "") or baseline.get("performance", "")
            performance_calibrated = change.get(
                "performanceCalibrated",
                result.get("performanceCalibrated", performance_original),
            )
            profile = self._enrich_with_employee_info(self._profile_for_result(result, profiles, profile_by_id))
            leadership360 = self._leadership360_for_result(result, cadre_360_lookup)
            annual_review = profile.get("annualPerformanceReview") or result.get("annualPerformanceReview", "")
            manager_comment_2025 = profile.get("managerComment2025") or result.get("managerComment2025", "")
            merged.append(
                {
                    **result,
                    "gridOriginal": grid_original,
                    "gridCurrent": grid_current,
                    "hasCalibratedGrid": has_calibrated_grid,
                    "aiAbilityOriginal": ai_original,
                    "aiAbilityCalibrated": ai_calibrated,
                    "noGrowthWarningOriginal": growth_original,
                    "noGrowthWarningCalibrated": no_growth_calibrated,
                    "noGrowthWarning": no_growth_calibrated,
                    "noGrowthImport": no_growth_import,
                    "backboneCalibrated": backbone_calibrated,
                    "backbone": backbone_calibrated,
                    "performanceOriginal": performance_original,
                    "performanceCalibrated": performance_calibrated,
                    "incentivesOriginal": incentives_original,
                    "incentives": change.get("incentives", result.get("incentives", "")),
                    "developmentAdviceOriginal": development_original,
                    "developmentAdvice": change.get("developmentAdvice", result.get("developmentAdvice", "")),
                    "annualPerformanceReview": annual_review,
                    "managerComment2025": manager_comment_2025,
                    "leadership360": leadership360,
                    "adjustment": change,
                    "profile": profile,
                }
            )
        return merged

    def analysis_context(self):
        return {
            "generatedAt": datetime.now(timezone.utc).isoformat(),
            "reviewResults": self.review_results(),
            "profiles": self.profiles(),
            "overrides": self.overrides(),
            "talentPools": self.talent_pools(),
            "people": self.people(),
        }

    def compact_analysis_context(self):
        def compact_person(person):
            profile = person.get("profile") or {}
            return {
                "name": person.get("name", ""),
                "employeeId": person.get("employeeId", ""),
                "group": person.get("group", ""),
                "departmentPath": person.get("departmentPath") or profile.get("departmentPath", ""),
                "level": person.get("level") or profile.get("level", ""),
                "sequence": person.get("sequence") or profile.get("sequence", ""),
                "title": person.get("title") or profile.get("title", ""),
                "manager": person.get("manager") or profile.get("manager", ""),
                "gridOriginal": person.get("gridOriginal", ""),
                "gridCurrent": person.get("gridCurrent", ""),
                "performance": person.get("performanceOriginal", ""),
                "performanceBand": person.get("performanceBand", ""),
                "potentialBand": person.get("potentialBand", ""),
                "potentialScore": person.get("potentialScore", ""),
                "aiAbilityOriginal": person.get("aiAbilityOriginal", ""),
                "aiAbilityCalibrated": person.get("aiAbilityCalibrated", ""),
                "noGrowthWarningOriginal": person.get("noGrowthWarningOriginal", ""),
                "noGrowthWarningCalibrated": person.get("noGrowthWarningCalibrated", ""),
                "managerComment2025": person.get("managerComment2025", ""),
                "supervisorAdjustments": person.get("supervisorAdjustments", []),
                "calibrationReason": (person.get("adjustment") or {}).get("reason", ""),
            }

        people = self.people()
        return {
            "generatedAt": datetime.now(timezone.utc).isoformat(),
            "summary": {
                "people": len(people),
                "calibrationDifferences": sum(1 for person in people if self._has_calibration_difference(person)),
                "supervisorAdjusted": sum(1 for person in people if person.get("supervisorAdjustments")),
            },
            "talentPools": self.talent_pools(),
            "people": [compact_person(person) for person in people],
        }

    def compact_cadre_context(self):
        def detail_pairs(block):
            return [[name, value] for name, value in (block or {}).get("detail", []) if name]

        def cadre_quality(person):
            for name, value in detail_pairs(person.get("professionalAbility")):
                if name == "干部品质":
                    return value
            return person.get("raw", {}).get("干部品质", "")

        def compact_cadre_person(person):
            profile = person.get("profile") or {}
            grid = person.get("gridCurrent") if person.get("gridCurrent") not in (None, "") else person.get("gridOriginal")
            return {
                "name": person.get("name", ""),
                "employeeId": person.get("employeeId", ""),
                "departmentPath": person.get("departmentPath") or profile.get("departmentPath", ""),
                "level": person.get("level") or profile.get("level", ""),
                "sequence": person.get("sequence") or profile.get("sequence", ""),
                "title": person.get("title") or profile.get("title", ""),
                "manager": person.get("manager") or profile.get("manager", ""),
                "age": person.get("age", ""),
                "tenure": person.get("tenure", ""),
                "performanceOriginal": person.get("performanceOriginal", ""),
                "performanceBand": person.get("performanceBand", ""),
                "potentialBand": person.get("potentialBand", ""),
                "potentialScore": person.get("potentialScore", ""),
                "gridOriginal": person.get("gridOriginal", ""),
                "gridCurrent": person.get("gridCurrent", ""),
                "gridActive": grid,
                "grid2025": person.get("grid2025", ""),
                "grid2024": person.get("grid2024", ""),
                "grid2023": person.get("grid2023", ""),
                "cadreQuality": cadre_quality(person),
                "professionalAbility": detail_pairs(person.get("professionalAbility")),
                "leadership": detail_pairs(person.get("leadership")),
                "growthMindset": detail_pairs(person.get("growthMindset")),
                "aiAbilityOriginal": person.get("aiAbilityOriginal", ""),
                "aiAbilityCalibrated": person.get("aiAbilityCalibrated", ""),
                "noGrowthWarningOriginal": person.get("noGrowthWarningOriginal", ""),
                "noGrowthWarningCalibrated": person.get("noGrowthWarningCalibrated", ""),
                "backboneOriginal": person.get("backboneOriginal", ""),
                "backboneCalibrated": person.get("backboneCalibrated", ""),
                "incentives": person.get("incentives") or person.get("incentivesOriginal", ""),
                "developmentAdvice": person.get("developmentAdvice") or person.get("developmentAdviceOriginal", ""),
                "managerComment2025": person.get("managerComment2025", ""),
                "supervisorAdjustments": person.get("supervisorAdjustments", []),
                "calibrationReason": (person.get("adjustment") or {}).get("reason", ""),
            }

        cadre_people = [person for person in self.people() if (person.get("group") or "") == "干部"]

        def active_grid(person):
            value = person.get("gridCurrent") if person.get("gridCurrent") not in (None, "") else person.get("gridOriginal")
            try:
                return int(value)
            except (TypeError, ValueError):
                return None

        return {
            "generatedAt": datetime.now(timezone.utc).isoformat(),
            "scope": "cadre",
            "summary": {
                "total": len(cadre_people),
                "grid123": sum(1 for person in cadre_people if active_grid(person) in {1, 2, 3}),
                "grid456": sum(1 for person in cadre_people if active_grid(person) in {4, 5, 6}),
                "grid789": sum(1 for person in cadre_people if active_grid(person) in {7, 8, 9}),
                "noGrowthWarning": sum(
                    1
                    for person in cadre_people
                    if (person.get("noGrowthWarningCalibrated") or person.get("noGrowthWarningOriginal") or "") == "是"
                ),
            },
            "people": [compact_cadre_person(person) for person in cadre_people],
        }

    def ai_config(self):
        return self._read_json(
            self.ai_config_path,
            {
                "apiKey": "",
                "baseUrl": "",
                "apiPath": "/v1/chat/completions",
                "model": "",
            },
        )

    def ai_config_status(self):
        config = self.ai_config()
        return {
            "configured": bool(config.get("apiKey") and config.get("baseUrl") and config.get("model")),
            "baseUrl": config.get("baseUrl", ""),
            "apiPath": config.get("apiPath", "/v1/chat/completions"),
            "model": config.get("model", ""),
        }

    def app_settings(self):
        return self._read_json(
            self.app_settings_path,
            {
                "homeTitle": "三七互娱集团人才盘点",
                "sidebarTitle": "三七互娱集团人才盘点",
                "sidebarSubtitle": "【2026年三七互娱人才盘点】",
            },
        )

    def save_app_settings(self, settings):
        current = self.app_settings()
        payload = {
            "homeTitle": str(settings.get("homeTitle") or current.get("homeTitle") or settings.get("sidebarTitle") or current.get("sidebarTitle") or "三七互娱集团人才盘点").strip(),
            "sidebarTitle": str(settings.get("sidebarTitle") or current.get("sidebarTitle") or "三七互娱集团人才盘点").strip(),
            "sidebarSubtitle": str(settings.get("sidebarSubtitle") if settings.get("sidebarSubtitle") is not None else current.get("sidebarSubtitle") or "【2026年三七互娱人才盘点】").strip(),
            "updatedAt": datetime.now(timezone.utc).isoformat(),
        }
        if "aiTalentAnalysis" in settings:
            payload["aiTalentAnalysis"] = settings.get("aiTalentAnalysis") or {}
        elif isinstance(current.get("aiTalentAnalysis"), dict):
            payload["aiTalentAnalysis"] = current["aiTalentAnalysis"]
        self.app_settings_path.parent.mkdir(parents=True, exist_ok=True)
        self.app_settings_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return payload

    def save_ai_config(self, config):
        current = self.ai_config()
        api_key = config.get("apiKey")
        payload = {
            "apiKey": api_key if api_key is not None else current.get("apiKey", ""),
            "baseUrl": config.get("baseUrl") or current.get("baseUrl", ""),
            "apiPath": config.get("apiPath") or current.get("apiPath", "/v1/chat/completions"),
            "model": config.get("model") or current.get("model", ""),
            "updatedAt": datetime.now(timezone.utc).isoformat(),
        }
        self.ai_config_path.parent.mkdir(parents=True, exist_ok=True)
        self.ai_config_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return self.ai_config_status()

    def talent_pools(self):
        payload = self._read_json(self.talent_pool_path, {"pools": []})
        pools = payload.get("pools", []) if isinstance(payload, dict) else []
        normalized = []
        seen = set()
        for pool in pools:
            if not isinstance(pool, dict):
                continue
            name = str(pool.get("name", "")).strip()
            if not name or name in seen:
                continue
            members = []
            member_seen = set()
            for member in pool.get("members", []):
                member_name = str(member).strip()
                if member_name and member_name not in member_seen:
                    members.append(member_name)
                    member_seen.add(member_name)
            normalized.append({"name": name, "members": members})
            seen.add(name)
        return {"pools": normalized}

    def save_talent_pools(self, pools):
        normalized = []
        seen = set()
        for pool in pools or []:
            if not isinstance(pool, dict):
                continue
            name = str(pool.get("name", "")).strip()
            if not name or name in seen:
                continue
            raw_members = pool.get("members", [])
            if isinstance(raw_members, str):
                raw_members = re.split(r"[;；]+", raw_members)
            members = []
            member_seen = set()
            for member in raw_members:
                member_name = str(member).strip()
                if member_name and member_name not in member_seen:
                    members.append(member_name)
                    member_seen.add(member_name)
            normalized.append({"name": name, "members": members})
            seen.add(name)
        payload = {
            "updatedAt": datetime.now(timezone.utc).isoformat(),
            "pools": normalized,
        }
        self.talent_pool_path.parent.mkdir(parents=True, exist_ok=True)
        self.talent_pool_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return payload

    def _talent_pool_records_from_excel(self, source_path: Path):
        headers, rows = self._excel_rows(source_path)
        if not headers:
            return []
        header_map = {}
        for index, header in enumerate(headers):
            key = str(header or "").strip()
            if key:
                header_map[key] = index
        def col(*names):
            for name in names:
                if name in header_map:
                    return header_map[name]
            return None
        pool_col = col("人才池名称", "人才池", "池名称")
        member_col = col("姓名", "人员", "成员", "人员名单")
        if pool_col is None or member_col is None:
            raise ValueError("未识别到人才池 Excel：需含「人才池名称」与「姓名」列。")
        records = []
        for row in rows:
            pool_name = self._text(row[pool_col] if pool_col < len(row) else "")
            member_raw = self._text(row[member_col] if member_col < len(row) else "")
            if not pool_name or not member_raw:
                continue
            for part in re.split(r"[;；\n\r]+", member_raw):
                member = part.strip()
                if member:
                    records.append({"name": pool_name, "member": member})
        return records

    def rebuild_talent_pools_from_sources(self):
        self.talent_pool_source_dir.mkdir(parents=True, exist_ok=True)
        merged = {}
        for pool in self.talent_pools().get("pools", []):
            name = str(pool.get("name", "")).strip()
            if not name:
                continue
            members = merged.setdefault(name, [])
            for member in pool.get("members", []):
                member_name = str(member).strip()
                if member_name and member_name not in members:
                    members.append(member_name)
        file_stats = []
        excel_files = sorted(
            [path for path in self.talent_pool_source_dir.glob("*.xlsx") if path.is_file()],
            key=lambda path: (path.stat().st_mtime, path.name),
        )
        for excel_path in excel_files:
            rows_in_file = 0
            for record in self._talent_pool_records_from_excel(excel_path):
                pool_name = record["name"]
                member = record["member"]
                members = merged.setdefault(pool_name, [])
                if member not in members:
                    members.append(member)
                rows_in_file += 1
            file_stats.append(
                {
                    "filename": excel_path.name,
                    "rowsInFile": rows_in_file,
                    "size": excel_path.stat().st_size,
                    "updatedAt": datetime.fromtimestamp(excel_path.stat().st_mtime).isoformat(timespec="seconds"),
                }
            )
        pools = [{"name": name, "members": members} for name, members in merged.items()]
        self.save_talent_pools(pools)
        return {"pools": pools}, file_stats

    def import_talent_pool_excels(self, files):
        timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
        self.talent_pool_source_dir.mkdir(parents=True, exist_ok=True)
        saved_files = []
        added_rows = 0
        for index, (source_path, filename) in enumerate(files, start=1):
            safe_name = Path(filename).name or f"talent_pool_{timestamp}_{index}.xlsx"
            target = self.talent_pool_source_dir / safe_name
            target.write_bytes(Path(source_path).read_bytes())
            added_rows += len(self._talent_pool_records_from_excel(target))
            saved_files.append(safe_name)
        payload, file_stats = self.rebuild_talent_pools_from_sources()
        return {
            "rows": len(payload.get("pools", [])),
            "addedRows": added_rows,
            "files": saved_files,
            "inventory": file_stats,
            "message": f"已导入 {len(saved_files)} 个人才池文件，当前 {len(payload.get('pools', []))} 个人才池。",
        }

    def _history_source_values(self, source):
        baseline = self._baseline_for_record(source)
        original_grid = baseline.get("gridImportedOriginal", baseline.get("grid"))
        baseline_grid = baseline.get("grid")
        original_grid = int(original_grid) if original_grid not in (None, "") else None
        baseline_grid = int(baseline_grid) if baseline_grid not in (None, "") else None
        return {
            "grid": baseline_grid,
            "gridImportedOriginal": original_grid,
            "performance": baseline.get("performance", source.get("performanceOriginal", "")),
            "ai": baseline.get("ai", source.get("aiAbilityOriginal", "")),
            "growth": baseline.get("growth", source.get("noGrowthWarningOriginal", "")),
            "incentives": self._normalize_multi_value(baseline.get("incentives", source.get("incentives", ""))),
            "development": self._normalize_multi_value(baseline.get("development", source.get("developmentAdvice", ""))),
            "reason": "",
        }

    def _history_change_values(self, change, source_values):
        if not change:
            return dict(source_values)
        grid = change.get("calibratedGrid", source_values["grid"])
        grid = int(grid) if grid not in (None, "") else None
        return {
            "grid": grid,
            "gridImportedOriginal": source_values["gridImportedOriginal"],
            "performance": change.get("performanceCalibrated", source_values["performance"]),
            "ai": change.get("aiAbilityCalibrated", source_values["ai"]),
            "growth": change.get("noGrowthWarningCalibrated", source_values["growth"]),
            "incentives": self._normalize_multi_value(change.get("incentives", source_values["incentives"])),
            "development": self._normalize_multi_value(change.get("developmentAdvice", source_values["development"])),
            "reason": change.get("reason", ""),
        }

    def _history_display_value(self, key, value):
        if key == "grid":
            value = int(value) if value not in (None, "") else None
            return GRID_LABELS.get(value, "") if value else ""
        return value or ""

    def _append_calibration_history(self, previous_changes, normalized_changes, review_by_id, timestamp):
        previous_by_id = {item.get("employeeId"): item for item in previous_changes if item.get("employeeId")}
        current_by_id = {item.get("employeeId"): item for item in normalized_changes if item.get("employeeId")}
        history = self.calibration_history()
        events = history.get("events", [])
        next_round = max([int(item.get("round", 0) or 0) for item in events] + [0]) + 1
        field_defs = [
            ("grid", "九宫格位置"),
            ("performance", "年度绩效"),
            ("ai", "AI人才标签"),
            ("growth", "无成长预警"),
            ("incentives", "激励"),
            ("development", "发展建议"),
            ("reason", "调整原因"),
        ]
        added = []
        for employee_id in sorted(set(previous_by_id) | set(current_by_id)):
            source = review_by_id.get(employee_id)
            if not source:
                continue
            source_values = self._history_source_values(source)
            before = self._history_change_values(previous_by_id.get(employee_id), source_values)
            after = self._history_change_values(current_by_id.get(employee_id), source_values)
            for key, label in field_defs:
                before_value = self._history_display_value(key, before.get(key))
                after_value = self._history_display_value(key, after.get(key))
                if before_value == after_value:
                    continue
                original_value = self._history_display_value(key, source_values.get(key))
                entry = {
                    "round": next_round,
                    "employeeId": employee_id,
                    "name": source.get("name", ""),
                    "field": label,
                    "initialValue": original_value,
                    "beforeValue": before_value,
                    "afterValue": after_value,
                    "changedAt": timestamp,
                    "remark": after.get("reason") or before.get("reason") or "",
                    "updatedBy": current_by_id.get(employee_id, previous_by_id.get(employee_id, {})).get("updatedBy", "local-user"),
                }
                added.append(entry)
        if not added:
            return 0
        payload = {
            "version": "2026-talent-calibration-history-v1",
            "updatedAt": timestamp,
            "events": events + added,
        }
        self.history_path.parent.mkdir(parents=True, exist_ok=True)
        self.history_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        return len(added)

    def save_overrides(self, changes):
        timestamp = datetime.now(timezone.utc).isoformat()
        normalized = []
        review_by_id = {item.get("employeeId"): item for item in self.review_results()}
        previous_changes = self.overrides().get("changes", [])
        for change in changes:
            employee_id = change.get("employeeId")
            if employee_id not in review_by_id:
                continue
            source = review_by_id[employee_id]
            source_values = self._history_source_values(source)
            original_grid = source_values["grid"]
            source_grid_current = source.get("gridCurrent", original_grid)
            original_grid = int(original_grid) if original_grid not in (None, "") else None
            calibrated_grid = change.get("calibratedGrid", source_grid_current)
            calibrated_grid = int(calibrated_grid) if calibrated_grid not in (None, "") else None
            original_ai = source_values["ai"]
            calibrated_ai = change.get("aiAbilityCalibrated", original_ai)
            original_growth = source_values["growth"]
            calibrated_growth = change.get("noGrowthWarningCalibrated", original_growth)
            original_backbone = source.get("backboneCalibrated", source.get("backboneOriginal", ""))
            calibrated_backbone = change.get("backboneCalibrated", original_backbone)
            original_performance = source_values["performance"]
            calibrated_performance = change.get("performanceCalibrated", original_performance)
            original_incentives = source_values["incentives"]
            calibrated_incentives = change.get("incentives", original_incentives)
            original_development = source_values["development"]
            calibrated_development = change.get("developmentAdvice", original_development)
            if (
                calibrated_grid == original_grid
                and calibrated_performance == original_performance
                and calibrated_ai == original_ai
                and calibrated_growth == original_growth
                and calibrated_backbone == original_backbone
                and calibrated_incentives == original_incentives
                and calibrated_development == original_development
                and not change.get("reason")
                and not change.get("notes")
            ):
                continue
            normalized.append(
                {
                    "employeeId": employee_id,
                    "name": source.get("name", change.get("name", "")),
                    "originalGrid": original_grid,
                    "calibratedGrid": calibrated_grid,
                    "performanceOriginal": original_performance,
                    "performanceCalibrated": calibrated_performance,
                    "aiAbilityOriginal": original_ai,
                    "aiAbilityCalibrated": calibrated_ai,
                    "noGrowthWarningOriginal": original_growth,
                    "noGrowthWarningCalibrated": calibrated_growth,
                    "backboneOriginal": source.get("backboneOriginal", ""),
                    "backboneCalibrated": calibrated_backbone,
                    "incentives": calibrated_incentives,
                    "developmentAdvice": calibrated_development,
                    "reason": change.get("reason", ""),
                    "reasonEntries": change.get("reasonEntries", []),
                    "notes": change.get("notes", ""),
                    "noteEntries": change.get("noteEntries", []),
                    "updatedBy": change.get("updatedBy", "local-user"),
                    "updatedAt": change.get("updatedAt", timestamp),
                }
            )
        payload = {
            "version": "2026-talent-calibration-v1",
            "updatedAt": timestamp,
            "changes": normalized,
        }
        self.overrides_path.parent.mkdir(parents=True, exist_ok=True)
        self.overrides_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        payload["historyAdded"] = self._append_calibration_history(previous_changes, normalized, review_by_id, timestamp)
        payload["historyTotal"] = len(self.calibration_history().get("events", []))
        return payload

    def _has_calibration_difference(self, person):
        original_grid = person.get("gridOriginal", person.get("meetingBaselineGrid"))
        current_grid = person.get("gridCurrent", original_grid)
        original_grid = int(original_grid) if original_grid not in (None, "") else None
        current_grid = int(current_grid) if current_grid not in (None, "") else None
        original_ai = person.get("aiAbilityOriginal", "")
        current_ai = person.get("aiAbilityCalibrated", original_ai)
        original_growth = person.get("noGrowthWarningOriginal", "")
        current_growth = person.get("noGrowthWarningCalibrated", original_growth)
        original_performance = person.get("performanceOriginal", "")
        current_performance = person.get("performanceCalibrated", original_performance)
        original_incentives = self._normalize_multi_value(person.get("incentivesOriginal", ""))
        current_incentives = self._normalize_multi_value(person.get("incentives", original_incentives))
        original_development = self._normalize_multi_value(person.get("developmentAdviceOriginal", ""))
        current_development = self._normalize_multi_value(person.get("developmentAdvice", original_development))
        reason = person.get("adjustment", {}).get("reason", "")
        notes = person.get("adjustment", {}).get("notes", "")
        return (
            current_grid != original_grid
            or current_performance != original_performance
            or current_ai != original_ai
            or current_growth != original_growth
            or current_incentives != original_incentives
            or current_development != original_development
            or bool(reason)
            or bool(notes)
        )

    def _should_export_calibrated_grid(self, person, original_grid, current_grid):
        if current_grid in (None, ""):
            return False
        original = int(original_grid) if original_grid not in (None, "") else None
        current = int(current_grid) if current_grid not in (None, "") else None
        if original != current:
            return True
        if person.get("hasCalibratedGrid"):
            return True
        if (person.get("adjustment") or {}).get("calibratedGrid") not in (None, ""):
            return True
        return False

    def _export_raw_cell_value(self, person, header):
        raw = person.get("raw", {}) or {}
        key = str(header or "").strip()
        for candidate in (key, key.lstrip("*")):
            value = raw.get(candidate)
            if value not in (None, ""):
                return value
        return ""

    def _looks_like_department_path(self, value):
        text = str(value or "").strip()
        if not text:
            return False
        if "|" in text:
            return True
        if "/" in text and any(token in text for token in ("中心", "事业", "技术", "部", "组", "公司")):
            return True
        return False

    def _invalid_as_employee_id(self, value, person=None):
        text = self._normalize_employee_id(value)
        if not text:
            return True
        if self._looks_like_department_path(text):
            return True
        raw = (person or {}).get("raw", {}) or {}
        dept_candidates = {
            str(raw.get("组织全称") or "").strip(),
            str(raw.get("部门") or "").strip(),
            str((person or {}).get("departmentPath") or "").strip(),
        }
        for dept in dept_candidates:
            if not dept:
                continue
            if text == dept:
                return True
            for part in dept.replace(">", "/").split("/"):
                part = part.strip()
                if part and text == part:
                    return True
        return False

    def _resolve_export_employee_id(self, person):
        raw = person.get("raw", {}) or {}
        name = str(person.get("name") or "").strip()
        employee_map = self.employee_map()

        for key in ("工号", "员工ID", "员工编号"):
            value = self._normalize_employee_id(raw.get(key, ""))
            if value and not self._invalid_as_employee_id(value, person):
                return value

        if name and name in employee_map.get("byName", {}):
            mapped = self._normalize_employee_id(employee_map["byName"][name].get("employeeId", ""))
            if mapped and not self._invalid_as_employee_id(mapped, person):
                return mapped

        profile_id = self._normalize_employee_id((person.get("profile") or {}).get("employeeId", ""))
        if profile_id and not self._invalid_as_employee_id(profile_id, person):
            return profile_id

        return ""

    def _export_employee_id(self, person):
        return self._resolve_export_employee_id(person)

    def _export_combined_notes(self, person):
        adjustment = person.get("adjustment") or {}
        raw = person.get("raw", {}) or {}
        note_lines = self._adjustment_text_lines(adjustment, "notes")
        review_note = str(raw.get("综合备注", "") or person.get("reviewNote", "") or "").strip()
        ai_notes = self.app_settings().get("aiTalentAnalysis", {}).get("personNotes", {})
        lines = []
        for line in note_lines:
            lines.append(line)
        ai_note = ai_notes.get(person.get("employeeId", ""))
        if ai_note not in (None, ""):
            for line in str(ai_note).splitlines():
                clean = line.strip()
                if clean:
                    lines.append(clean)
        if review_note:
            for line in review_note.splitlines():
                clean = line.strip()
                if clean:
                    lines.append(clean)
        return "\n".join(list(dict.fromkeys(lines)))

    def _export_calibration_reasons(self, person):
        adjustment = person.get("adjustment") or {}
        reason_lines = self._adjustment_text_lines(adjustment, "reason")
        return "\n".join(list(dict.fromkeys(reason_lines)))

    def _export_detail_value(self, details, *names):
        for name in names:
            for label, value in details or []:
                if label == name and value not in (None, ""):
                    return value
        return ""

    def _adjustment_text_lines(self, adjustment, key):
        if not isinstance(adjustment, dict):
            return []
        lines = []
        entry_key = "reasonEntries" if key == "reason" else "noteEntries"
        entries = adjustment.get(entry_key, [])
        if isinstance(entries, list):
            for entry in entries:
                text = entry.get("text") if isinstance(entry, dict) else entry
                if text in (None, ""):
                    continue
                for line in str(text).splitlines():
                    clean = line.strip()
                    if clean:
                        lines.append(clean)
        raw_text = adjustment.get(key, "")
        if raw_text not in (None, ""):
            for line in str(raw_text).splitlines():
                clean = line.strip()
                if clean:
                    lines.append(clean)
        return list(dict.fromkeys(lines))

    def _build_export_calibrated_values(self, person):
        original_grid = person.get("gridOriginal", person.get("meetingBaselineGrid"))
        current_grid = person.get("gridCurrent", original_grid)
        original_grid = int(original_grid) if original_grid not in (None, "") else None
        current_grid = int(current_grid) if current_grid not in (None, "") else None
        professional = (person.get("professionalAbility") or {}).get("detail", [])
        growth = (person.get("growthMindset") or {}).get("detail", [])
        adjustment = person.get("adjustment") or {}
        raw = person.get("raw", {}) or {}
        incentives = self._normalize_multi_value(person.get("incentives", ""))
        development = self._normalize_multi_value(person.get("developmentAdvice", ""))
        combined_note = self._export_combined_notes(person)
        calibration_reason = self._export_calibration_reasons(person)
        calibrated_grid_label = ""
        if self._should_export_calibrated_grid(person, original_grid, current_grid):
            calibrated_grid_label = GRID_LABELS.get(current_grid, str(current_grid))

        def raw_value(*keys):
            for key in keys:
                value = raw.get(key)
                if value not in (None, ""):
                    return value
            for key in keys:
                value = person.get(key)
                if value not in (None, ""):
                    return value
            return ""

        performance_calibrated = person.get("performanceCalibrated") or person.get("performanceOriginal", "")
        ai_calibrated = person.get("aiAbilityCalibrated") or person.get("aiAbilityOriginal", "")
        growth_calibrated = person.get("noGrowthWarningCalibrated") or person.get("noGrowthWarningOriginal", "")

        values = {
            "*工号": self._export_employee_id(person),
            "*姓名": person.get("name", ""),
            "*校准后绩效": performance_calibrated,
            "*知识及技能": self._export_detail_value(professional, "知识及技能") or raw_value("知识及技能"),
            "*成就欲": self._export_detail_value(growth, "成就欲") or raw_value("成就欲"),
            "*韧性": self._export_detail_value(growth, "韧性") or raw_value("韧性"),
            "*谦逊好学": self._export_detail_value(growth, "谦逊好学") or raw_value("谦逊好学"),
            "*潜能综合得分": person.get("potentialScore", ""),
            "*潜能等级": person.get("potentialBand", ""),
            "*绩效等级": person.get("performanceBand", ""),
            "*九宫格位置": GRID_LABELS.get(original_grid, str(original_grid)) if original_grid else raw_value("九宫格位置"),
            "*校准后九宫格位置": calibrated_grid_label,
            "*校准后AI人才标签": ai_calibrated,
            "*校准后无成长预警": growth_calibrated,
            "*激励": incentives,
            "*发展建议": development,
            "*校准原因": calibration_reason,
            "校准后绩效": performance_calibrated,
            "九宫格位置": GRID_LABELS.get(original_grid, str(original_grid)) if original_grid else raw_value("九宫格位置"),
            "校准后九宫格位置": calibrated_grid_label,
            "校准后AI人才标签": ai_calibrated,
            "校准后无成长预警": growth_calibrated,
            "激励(可多选)": incentives,
            "发展建议(可多选)": development,
            "校准原因": calibration_reason,
            "综合备注": combined_note,
        }
        return values

    def _override_matches_person(self, override, person):
        issues = []

        def norm_grid(value):
            return int(value) if value not in (None, "") else None

        if norm_grid(override.get("calibratedGrid")) != norm_grid(person.get("gridCurrent")):
            issues.append("九宫格")
        if str(override.get("performanceCalibrated") or "") != str(person.get("performanceCalibrated") or person.get("performanceOriginal") or ""):
            issues.append("绩效")
        if str(override.get("aiAbilityCalibrated") or "") != str(person.get("aiAbilityCalibrated") or person.get("aiAbilityOriginal") or ""):
            issues.append("AI标签")
        if str(override.get("noGrowthWarningCalibrated") or "") != str(
            person.get("noGrowthWarningCalibrated") or person.get("noGrowthWarningOriginal") or ""
        ):
            issues.append("无成长预警")
        if self._normalize_multi_value(override.get("incentives")) != self._normalize_multi_value(person.get("incentives")):
            issues.append("激励")
        if self._normalize_multi_value(override.get("developmentAdvice")) != self._normalize_multi_value(person.get("developmentAdvice")):
            issues.append("发展建议")
        if str(override.get("reason") or "").strip() != str((person.get("adjustment") or {}).get("reason") or "").strip():
            issues.append("校准原因")
        if str(override.get("notes") or "").strip() != str((person.get("adjustment") or {}).get("notes") or "").strip():
            issues.append("备注")
        return issues

    def calibration_verify_report(self):
        people = self.people()
        people_by_id = {person.get("employeeId"): person for person in people if person.get("employeeId")}
        review_ids = {item.get("employeeId") for item in self.review_results() if item.get("employeeId")}
        overrides = self.overrides()
        changes = overrides.get("changes", [])

        errors = []
        warnings = []
        checks = []

        if not people:
            errors.append("当前无人员数据，请先上传盘点台账。")

        for change in changes:
            employee_id = change.get("employeeId")
            name = change.get("name") or employee_id or "未知"
            if employee_id not in review_ids:
                errors.append(f"校准记录「{name}」不在盘点台账中")
                continue
            person = people_by_id.get(employee_id)
            if not person:
                errors.append(f"校准记录「{name}」未能合并到人员列表")
                continue
            mismatch = self._override_matches_person(change, person)
            if mismatch:
                warnings.append(f"{person.get('name', name)}：存储记录与各入口展示不一致（{', '.join(mismatch)}）")

        diff_count = sum(1 for person in people if self._has_calibration_difference(person))
        saved_count = len(changes)
        change_ids = {change.get("employeeId") for change in changes if change.get("employeeId")}
        unsynced = sum(
            1 for person in people
            if self._has_calibration_difference(person) and person.get("employeeId") not in change_ids
        )

        checks.append(
            {
                "label": "校准记录",
                "status": f"{saved_count} 条已保存",
                "detail": f"{diff_count} 人在九宫格/干部/成长性预警入口显示有校准差异",
                "level": "ok" if not errors else "warn",
            }
        )
        if unsynced:
            checks.append(
                {
                    "label": "入口同步",
                    "status": f"{unsynced} 人待保存",
                    "detail": "导入自带校准或现场编辑尚未写入保存记录，导出前请先保存调整",
                    "level": "warn",
                }
            )
        else:
            checks.append(
                {
                    "label": "入口同步",
                    "status": "已拉通",
                    "detail": "九宫格、干部情况、成长性预警共用同一套校准数据",
                    "level": "ok",
                }
            )

        history_count = len(self.calibration_history().get("events", []))
        checks.append(
            {
                "label": "校准历史",
                "status": f"{history_count} 条",
                "detail": "各入口保存的调整会写入统一历史记录",
                "level": "ok" if history_count or saved_count == 0 else "info",
            }
        )

        integrity = self.import_integrity_report(merged_people=people)
        export_ready = not errors
        return {
            "checks": checks + (integrity.get("checks") or [])[:3],
            "errors": errors,
            "warnings": warnings,
            "savedCount": saved_count,
            "diffCount": diff_count,
            "historyCount": history_count,
            "exportReady": export_ready,
            "updatedAt": overrides.get("updatedAt", ""),
        }

    def export_calibrated_excel(self, differences_only=False, skip_verify=False):
        if not skip_verify:
            verify = self.calibration_verify_report()
            if verify.get("errors"):
                raise ValueError("；".join(verify["errors"]))
        template_path = self.data_dir / "盘点结果导入模板.xlsx"
        if not template_path.exists():
            raise FileNotFoundError("缺少盘点结果导入模板.xlsx。")
        source_excel = self._latest_file_in([self.review_source_dir, self.legacy_review_source_dir], "*.xlsx")
        workbook = load_workbook(template_path)
        sheet = workbook[workbook.sheetnames[0]]
        template_styles = [copy(sheet.cell(row=3, column=column)._style) for column in range(1, sheet.max_column + 1)]
        template_height = sheet.row_dimensions[3].height
        if sheet.max_row > 2:
            sheet.delete_rows(3, sheet.max_row - 2)

        people = self.people()
        if differences_only:
            people = [person for person in people if self._has_calibration_difference(person)]
        if not people:
            raise ValueError("没有可导出的人员数据。")

        for row_index, person in enumerate(people, start=3):
            calibrated_values = self._build_export_calibrated_values(person)
            sheet.row_dimensions[row_index].height = template_height
            for column in range(1, sheet.max_column + 1):
                header = str(sheet.cell(row=2, column=column).value or "").strip()
                plain_header = header.lstrip("*")
                if header in calibrated_values:
                    value = calibrated_values[header]
                elif plain_header in calibrated_values:
                    value = calibrated_values[plain_header]
                else:
                    value = self._export_raw_cell_value(person, header)
                cell = sheet.cell(row=row_index, column=column, value=value)
                if column <= len(template_styles):
                    cell._style = copy(template_styles[column - 1])
        export_dir = self.data_dir / "exports"
        export_dir.mkdir(parents=True, exist_ok=True)
        source_stem = source_excel.stem if source_excel else "盘点结果"
        prefix = "校准差异人员" if differences_only else "校准后"
        output_path = export_dir / f"{prefix}-{source_stem}-模板格式-{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        workbook.save(output_path)
        return output_path

    def export_calibration_differences(self):
        return self.export_calibrated_excel(differences_only=True)

    def export_calibration_history(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "校准历史"
        headers = ["轮次", "员工", "工号", "字段", "初始导入值", "调整前", "调整后", "调整时间", "备注", "更新人"]
        sheet.append(headers)
        for event in self.calibration_history().get("events", []):
            sheet.append(
                [
                    event.get("round", ""),
                    event.get("name", ""),
                    event.get("employeeId", ""),
                    event.get("field", ""),
                    event.get("initialValue", ""),
                    event.get("beforeValue", ""),
                    event.get("afterValue", ""),
                    event.get("changedAt", ""),
                    event.get("remark", ""),
                    event.get("updatedBy", ""),
                ]
            )
        for column in range(1, len(headers) + 1):
            sheet.column_dimensions[chr(64 + column)].width = 18
        sheet.column_dimensions["E"].width = 24
        sheet.column_dimensions["F"].width = 24
        sheet.column_dimensions["G"].width = 24
        sheet.column_dimensions["H"].width = 26
        sheet.column_dimensions["I"].width = 36
        export_dir = self.data_dir / "exports"
        export_dir.mkdir(parents=True, exist_ok=True)
        output_path = export_dir / f"校准历史-{datetime.now().strftime('%Y%m%d%H%M%S')}.xlsx"
        workbook.save(output_path)
        return output_path


class Handler(SimpleHTTPRequestHandler):
    store = DataStore(DATA_DIR)

    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def end_headers(self):
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0")
        self.send_header("Pragma", "no-cache")
        self.send_header("Expires", "0")
        super().end_headers()

    def _send_json(self, payload, status=200):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_file(self, path: Path, content_type: str):
        body = path.read_bytes()
        filename = quote(path.name)
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Content-Disposition", f"attachment; filename=\"talent-export.xlsx\"; filename*=UTF-8''{filename}")
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(self, body: bytes, filename: str, content_type: str):
        encoded = quote(filename)
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Content-Disposition", f"attachment; filename=\"{filename}\"; filename*=UTF-8''{encoded}")
        self.end_headers()
        self.wfile.write(body)

    def _read_request_json(self):
        length = int(self.headers.get("Content-Length", "0"))
        try:
            return json.loads(self.rfile.read(length).decode("utf-8") or "{}")
        except json.JSONDecodeError:
            return None

    def _read_multipart_file(self):
        files = self._read_multipart_files()
        return files[0] if files else (None, None)

    def _read_multipart_files(self):
        content_type = self.headers.get("Content-Type", "")
        match = re.search(r"boundary=(.+)", content_type)
        if not match:
            return []
        boundary = match.group(1).strip('"').encode("utf-8")
        length = int(self.headers.get("Content-Length", "0"))
        body = self.rfile.read(length)
        files = []
        for part in body.split(b"--" + boundary):
            if b"\r\n\r\n" not in part:
                continue
            raw_headers, content = part.split(b"\r\n\r\n", 1)
            headers = raw_headers.decode("utf-8", errors="replace")
            if "filename=" not in headers:
                continue
            filename_match = re.search(r'filename="([^"]*)"', headers)
            filename = filename_match.group(1) if filename_match else "upload"
            if content.endswith(b"\r\n"):
                content = content[:-2]
            if filename and content:
                files.append((filename, content))
        return files

    @staticmethod
    def _ai_request_payload(model, messages):
        return {
            "model": model,
            "messages": messages,
            "max_tokens": 1600,
        }

    def _extract_ai_content(self, data):
        if not isinstance(data, dict):
            return ""
        output_text = data.get("output_text")
        if isinstance(output_text, str) and output_text.strip():
            return output_text.strip()
        choices = data.get("choices")
        if isinstance(choices, list) and choices:
            choice = choices[0] or {}
            for container in (choice.get("message"), choice.get("delta"), choice):
                if not isinstance(container, dict):
                    continue
                content = container.get("content") or container.get("text")
                if isinstance(content, str) and content.strip():
                    return content.strip()
                if isinstance(content, list):
                    parts = []
                    for item in content:
                        if isinstance(item, str):
                            parts.append(item)
                        elif isinstance(item, dict):
                            text = item.get("text") or item.get("content")
                            if isinstance(text, str):
                                parts.append(text)
                    joined = "".join(parts).strip()
                    if joined:
                        return joined
        output = data.get("output")
        if isinstance(output, list):
            parts = []
            for item in output:
                content = item.get("content") if isinstance(item, dict) else None
                if isinstance(content, list):
                    for block in content:
                        if isinstance(block, dict):
                            text = block.get("text") or block.get("content")
                            if isinstance(text, str):
                                parts.append(text)
            joined = "".join(parts).strip()
            if joined:
                return joined
        return ""

    def _call_ai_model(self, messages):
        config = self.store.ai_config()
        if not (config.get("apiKey") and config.get("baseUrl") and config.get("model")):
            return {
                "configured": False,
                "message": "请先配置 API key、Base URL 和模型名称，再使用人才分析。"
            }

        base_url = config["baseUrl"].rstrip("/")
        api_path = str(config.get("apiPath") or "/v1/chat/completions").strip()
        if api_path.startswith("http://") or api_path.startswith("https://"):
            endpoint = api_path
        elif base_url.endswith("/chat/completions") or not api_path:
            endpoint = base_url
        else:
            endpoint = base_url + "/" + api_path.lstrip("/")
        payload = self._ai_request_payload(config["model"], messages)
        request = Request(
            endpoint,
            data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
            headers={
                "Authorization": f"Bearer {config['apiKey']}",
                "Content-Type": "application/json",
            },
            method="POST",
        )
        try:
            with urlopen(request, timeout=60) as response:
                data = json.loads(response.read().decode("utf-8"))
        except HTTPError as error:
            detail = error.read().decode("utf-8", errors="replace")
            return {"configured": True, "error": f"模型接口返回 {error.code}: {detail}"}
        except URLError as error:
            return {"configured": True, "error": f"无法连接模型接口: {error.reason}"}

        if isinstance(data, dict) and data.get("error"):
            return {"configured": True, "error": f"模型接口返回错误：{data.get('error')}", "raw": data}
        content = self._extract_ai_content(data)
        if not content:
            return {"configured": True, "error": "模型接口已响应，但返回格式中没有可展示内容。请检查接口路径、模型名称或网关返回格式。", "raw": data}
        return {"configured": True, "message": content, "raw": data}

    def _build_ai_messages(self, question, history):
        context = self.store.compact_analysis_context()
        context_text = json.dumps(context, ensure_ascii=False)
        if len(context_text) > 55000:
            context_text = context_text[:55000] + "\n...数据已截断，请基于已提供内容分析。"
        system = (
            "你是HR人才盘点分析助手。只能基于给定的盘点结果、人才档案和现场校准数据分析，"
            "不要编造不存在的员工信息。输出要适合HR校准会现场使用，结论清晰、可行动。"
        )
        messages = [
            {"role": "system", "content": system},
            {"role": "system", "content": f"可用数据如下：\n{context_text}"},
        ]
        for item in history[-6:]:
            role = item.get("role")
            content = item.get("content")
            if role in {"user", "assistant"} and content:
                messages.append({"role": role, "content": content})
        messages.append({"role": "user", "content": question})
        return messages

    def _build_cadre_messages(self, question, history):
        context = self.store.compact_cadre_context()
        context_text = json.dumps(context, ensure_ascii=False)
        if len(context_text) > 55000:
            context_text = context_text[:55000] + "\n...干部数据已截断，请基于已提供内容分析。"
        system = (
            "你是三七游戏HR干部梯队分析助手。只能基于给定的干部盘点数据（群体=干部）进行分析，不要编造不存在的员工信息。"
            "重点覆盖：基础信息、干部品质、领导力四项评分、成长型思维、绩效与九宫格落位/历史、无成长预警、AI人才标签、激励与发展建议。"
            "若存在预警项（如无成长预警、123风险区、低领导力/干部品质、低绩效等级、AI待提升等），必须在结论中明确点出并说明风险。"
            "输出适合HR校准会使用：结构清晰、结论可行动，可使用 Markdown 小标题与列表。"
        )
        messages = [
            {"role": "system", "content": system},
            {"role": "system", "content": f"干部分析数据如下：\n{context_text}"},
        ]
        for item in history[-6:]:
            role = item.get("role")
            content = item.get("content")
            if role in {"user", "assistant"} and content:
                messages.append({"role": role, "content": content})
        messages.append({"role": "user", "content": question})
        return messages

    def _build_report_messages(self, instruction):
        context = self.store.analysis_context()
        context_text = json.dumps(context, ensure_ascii=False)
        if len(context_text) > 100000:
            context_text = context_text[:100000] + "\n...数据已截断，请基于已提供内容分析。"
        assets_text = json.dumps(self.store.report_asset_context(), ensure_ascii=False)
        if len(assets_text) > 80000:
            assets_text = assets_text[:80000] + "\n...材料已截断，请基于已提供内容分析。"
        system = (
            "你是HR人才盘点报告生成助手。请只基于给定的人才盘点结果、人才档案、现场校准数据、导入的分析材料和skill框架生成报告。"
            "输出要适合直接呈现在Web报告页：结构清晰、标题明确、结论可行动。不要编造不存在的员工信息。"
        )
        user_instruction = instruction or "请按照导入的skill框架与分析逻辑，生成三七游戏2026人才盘点报告内容。"
        return [
            {"role": "system", "content": system},
            {"role": "system", "content": f"人才盘点与档案数据：\n{context_text}"},
            {"role": "system", "content": f"导入的skill和分析材料：\n{assets_text}"},
            {"role": "user", "content": user_instruction},
        ]

    def _build_narrative_messages(self, prompt: str):
        return [
            {
                "role": "system",
                "content": "你是HR人才盘点报告撰写助手。只能基于给定统计数据与材料撰写，不得修改任何数字，不得编造员工。输出 Markdown。",
            },
            {"role": "user", "content": prompt},
        ]

    def _generate_structured_report(self, payload):
        engine = self.store.report_engine
        people = self.store.people()
        if not people:
            return {"error": "暂无盘点数据，请先导入或使用演示数据。"}
        app_settings = self.store.app_settings()
        theme_id = (payload.get("theme") or "").strip() or None
        template_id = (payload.get("templateId") or "").strip() or None
        instruction = (payload.get("instruction") or "").strip()
        selected_assets = payload.get("selectedAssets") or []
        regenerate_section_id = (payload.get("regenerateSectionId") or "").strip() or None
        existing = engine.latest_report() if regenerate_section_id else {}
        existing_sections = {item.get("id"): item for item in (existing.get("sections") or [])}
        preview = engine.build_preview(theme_id, template_id, app_settings, people)
        template, theme = engine.resolve_template(theme_id, template_id)
        assets = engine.asset_context(selected_assets if selected_assets else None)
        stats = preview["stats"]
        sections = []
        for section_cfg in template.get("sections", []):
            if not section_cfg.get("enabled", True):
                continue
            section_id = section_cfg.get("id")
            if regenerate_section_id and section_id != regenerate_section_id:
                if section_id in existing_sections:
                    sections.append(existing_sections[section_id])
                continue
            if section_cfg.get("type") == "ai-narrative":
                prompt = engine._narrative_prompt(section_cfg, stats, theme, instruction, assets)
                ai_result = self._call_ai_model(self._build_narrative_messages(prompt))
                if ai_result.get("error") and not ai_result.get("message"):
                    if ai_result.get("configured") is False:
                        content = (
                            "（当前未配置 AI 模型，请在「报告生成」中配置 Base URL / Model / API Key 后，"
                            "使用「重生成本章」或重新生成。）\n\n"
                            f"本章写作要求：{section_cfg.get('promptHint') or (theme or {}).get('narrativeHint') or '总结与建议'}"
                        )
                    else:
                        return ai_result
                else:
                    content = ai_result.get("message") or "（模型未返回内容）"
                sections.append(
                    {
                        "id": section_id,
                        "title": section_cfg.get("title"),
                        "type": "ai-narrative",
                        "locked": False,
                        "contentMarkdown": content,
                        "contentHtml": f"<h2>{section_cfg.get('title')}</h2>{self._markdown_to_html(content)}",
                    }
                )
            else:
                sections.append(engine._build_auto_section(section_cfg, stats, people))
        report = {
            "meta": {
                "themeId": theme_id or "",
                "themeName": (theme or {}).get("name", ""),
                "templateId": template.get("id"),
                "templateName": template.get("name"),
                "instruction": instruction,
                "generatedAt": datetime.now().isoformat(timespec="seconds"),
                "formats": payload.get("formats") or ["web"],
                "status": "draft",
            },
            "stats": stats,
            "cover": preview["cover"],
            "sections": sections,
            "legacy": False,
        }
        engine.save_report(report)
        engine.touch_recent_template(template.get("id", ""), template.get("name", ""))
        engine.save_preferences(
            {
                "lastTheme": theme_id or engine.preferences().get("lastTheme"),
                "lastTemplateId": template.get("id"),
                "lastFormats": payload.get("formats") or ["web"],
                "selectedAssetFiles": selected_assets,
            }
        )
        return {"ok": True, "report": report}

    def _markdown_to_html(self, content: str) -> str:
        lines = str(content or "").splitlines()
        html = []
        paragraph = []

        def flush():
            if paragraph:
                html.append(f"<p>{''.join(paragraph)}</p>")
                paragraph.clear()

        for line in lines:
            text = line.strip()
            if not text:
                flush()
                continue
            if text.startswith("### "):
                flush()
                html.append(f"<h3>{text[4:]}</h3>")
            elif text.startswith("## "):
                flush()
                html.append(f"<h3>{text[3:]}</h3>")
            elif text.startswith("# "):
                flush()
                html.append(f"<h2>{text[2:]}</h2>")
            elif text.startswith(("- ", "* ")):
                flush()
                html.append(f"<p>• {text[2:]}</p>")
            else:
                paragraph.append(text + " ")
        flush()
        return "".join(html)

    def do_GET(self):
        path = urlparse(self.path).path
        if path == "/api/people":
            demo_bundle = self.store._read_json(self.store.demo_review_path, {})
            payload = {
                "people": self.store.people(),
                "reviewDataSource": self.store.review_data_source(),
            }
            if isinstance(demo_bundle, dict) and demo_bundle.get("summary"):
                payload["demoSummary"] = demo_bundle["summary"]
            self._send_json(payload)
            return
        if path == "/api/review-results":
            self._send_json({"results": self.store.review_results()})
            return
        if path == "/api/profiles":
            self._send_json({"profiles": self.store.profiles()})
            return
        if path == "/api/overrides":
            self._send_json(self.store.overrides())
            return
        if path == "/api/calibration/verify":
            self._send_json(self.store.calibration_verify_report())
            return
        if path == "/api/calibration-history":
            self._send_json(self.store.calibration_history())
            return
        if path == "/api/ai/config":
            self._send_json(self.store.ai_config_status())
            return
        if path == "/api/app-settings":
            self._send_json(self.store.app_settings())
            return
        if path == "/api/ai/context":
            self._send_json(self.store.analysis_context())
            return
        if path == "/api/import/inventory":
            self._send_json(self.store.import_inventory())
            return
        if path == "/api/server/status":
            self._send_json(server_status_payload())
            return
        if path == "/api/talent-pools":
            self._send_json(self.store.talent_pools())
            return
        if path == "/api/report/assets":
            self._send_json(self.store.report_assets())
            return
        if path == "/api/report/config":
            engine = self.store.report_engine
            self._send_json(
                {
                    "themes": engine.themes(),
                    "templates": engine.list_templates(),
                    "preferences": engine.preferences(),
                    "assets": engine.list_assets(),
                }
            )
            return
        if path == "/api/report/history":
            self._send_json({"items": self.store.report_engine.list_history()})
            return
        if path == "/api/report/latest":
            self._send_json(self.store.generated_report())
            return
        if path.startswith("/api/report/export/"):
            export_format = path.rsplit("/", 1)[-1]
            report = self.store.report_engine.latest_report()
            if not report.get("sections"):
                self._send_json({"error": "暂无可导出的结构化报告，请先生成报告。"}, status=404)
                return
            try:
                if export_format == "docx":
                    body = self.store.report_engine.export_docx(report)
                    self._send_bytes(body, "人才盘点报告.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
                elif export_format == "pptx":
                    body = self.store.report_engine.export_pptx(report)
                    self._send_bytes(body, "人才盘点报告.pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation")
                else:
                    self._send_json({"error": "不支持的导出格式。"}, status=400)
            except Exception as error:
                self._send_json({"error": str(error)}, status=500)
            return
        if path == "/api/export/calibrated-excel":
            try:
                output_path = self.store.export_calibrated_excel()
                self._send_file(output_path, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            except FileNotFoundError as error:
                self._send_json({"error": str(error)}, status=404)
            except Exception as error:
                self._send_json({"error": f"导出失败：{error}"}, status=500)
            return
        if path == "/api/export/calibration-differences":
            try:
                output_path = self.store.export_calibration_differences()
                self._send_file(output_path, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            except FileNotFoundError as error:
                self._send_json({"error": str(error)}, status=404)
            except Exception as error:
                self._send_json({"error": f"导出失败：{error}"}, status=500)
            return
        if path == "/api/export/calibration-history":
            try:
                output_path = self.store.export_calibration_history()
                self._send_file(output_path, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            except Exception as error:
                self._send_json({"error": f"导出失败：{error}"}, status=500)
            return
        super().do_GET()

    def do_POST(self):
        path = urlparse(self.path).path
        if path == "/api/import/review-excel":
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选择要导入的 Excel 文件。"}, status=400)
                return
            temp_dir = self.store.data_dir / "uploads"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_files = []
            for filename, content in files:
                temp_path = temp_dir / (Path(filename).name or "review.xlsx")
                temp_path.write_bytes(content)
                temp_files.append((temp_path, filename))
            try:
                self._send_json(self.store.import_review_excels(temp_files))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/import/baseline-excel":
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选择初始版本盘点 Excel 文件。"}, status=400)
                return
            temp_dir = self.store.data_dir / "uploads"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_files = []
            for filename, content in files:
                temp_path = temp_dir / (Path(filename).name or "baseline_review.xlsx")
                temp_path.write_bytes(content)
                temp_files.append((temp_path, filename))
            try:
                self._send_json(self.store.import_baseline_excels(temp_files))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/import/employee-roster-excel":
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选择要导入的全部人员 Excel 文件。"}, status=400)
                return
            temp_dir = self.store.data_dir / "uploads"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_files = []
            for filename, content in files:
                temp_path = temp_dir / (Path(filename).name or "employee_roster.xlsx")
                temp_path.write_bytes(content)
                temp_files.append((temp_path, filename))
            try:
                self._send_json(self.store.import_employee_roster_excels(temp_files))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/import/annual-performance-excel":
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选择要导入的 25 年度绩效 Excel 文件。"}, status=400)
                return
            temp_dir = self.store.data_dir / "uploads"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_files = []
            for filename, content in files:
                temp_path = temp_dir / (Path(filename).name or "annual_performance.xlsx")
                temp_path.write_bytes(content)
                temp_files.append((temp_path, filename))
            try:
                self._send_json(self.store.import_annual_performance_excels(temp_files))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/import/cadre-360-excel":
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选择要导入的干部360评分 Excel 文件。"}, status=400)
                return
            temp_dir = self.store.data_dir / "uploads"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_files = []
            for filename, content in files:
                temp_path = temp_dir / (Path(filename).name or "cadre_360.xlsx")
                temp_path.write_bytes(content)
                temp_files.append((temp_path, filename))
            try:
                self._send_json(self.store.import_cadre_360_excels(temp_files))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/import/no-growth-excel":
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选择要导入的无成长表 Excel 文件。"}, status=400)
                return
            temp_dir = self.store.data_dir / "uploads"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_files = []
            for filename, content in files:
                temp_path = temp_dir / (Path(filename).name or "no_growth.xlsx")
                temp_path.write_bytes(content)
                temp_files.append((temp_path, filename))
            try:
                self._send_json(self.store.import_no_growth_excels(temp_files))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/import/talent-pool-excel":
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选要导入的人才池 Excel 文件。"}, status=400)
                return
            temp_dir = self.store.data_dir / "uploads"
            temp_dir.mkdir(parents=True, exist_ok=True)
            temp_files = []
            for filename, content in files:
                temp_path = temp_dir / (Path(filename).name or "talent_pool.xlsx")
                temp_path.write_bytes(content)
                temp_files.append((temp_path, filename))
            try:
                self._send_json(self.store.import_talent_pool_excels(temp_files))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/import/refresh":
            try:
                self._send_json(self.store.refresh_all_imports())
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path in {"/api/report/upload-skill", "/api/report/upload-material"}:
            files = self._read_multipart_files()
            if not files:
                self._send_json({"error": "请选择要导入的文件。"}, status=400)
                return
            kind = "skill" if path == "/api/report/upload-skill" else "material"
            try:
                uploaded = [self.store.import_report_asset(kind, filename, content) for filename, content in files]
                self._send_json({"rows": len(uploaded), "files": uploaded})
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/admin/clear-imported-data":
            try:
                self._send_json(self.store.clear_imported_data())
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        payload = self._read_request_json()
        if payload is None:
            self._send_json({"error": "Invalid JSON"}, status=400)
            return
        if path == "/api/admin/clear-data-module":
            try:
                self._send_json(self.store.clear_data_module(payload.get("module", "")))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/admin/delete-import-file":
            try:
                self._send_json(self.store.delete_import_file(payload.get("module", ""), payload.get("filename", "")))
            except Exception as error:
                self._send_json({"error": str(error)}, status=400)
            return
        if path == "/api/overrides":
            changes = payload.get("changes", [])
            self._send_json(self.store.save_overrides(changes))
            return
        if path == "/api/ai/config":
            self._send_json(self.store.save_ai_config(payload))
            return
        if path == "/api/app-settings":
            self._send_json(self.store.save_app_settings(payload))
            return
        if path == "/api/talent-pools":
            self._send_json(self.store.save_talent_pools(payload.get("pools", [])))
            return
        if path == "/api/ai/chat":
            question = (payload.get("message") or "").strip()
            if not question:
                self._send_json({"error": "请输入要分析的问题。"}, status=400)
                return
            scope = (payload.get("scope") or "general").strip()
            if scope == "cadre":
                messages = self._build_cadre_messages(question, payload.get("history", []))
            else:
                messages = self._build_ai_messages(question, payload.get("history", []))
            self._send_json(self._call_ai_model(messages))
            return
        if path == "/api/report/generate":
            instruction = (payload.get("instruction") or "").strip()
            result = self._call_ai_model(self._build_report_messages(instruction))
            if result.get("message"):
                result["report"] = self.store.save_generated_report(result["message"], instruction)
            self._send_json(result)
            return
        if path == "/api/report/preview":
            engine = self.store.report_engine
            people = self.store.people()
            if not people:
                self._send_json({"error": "暂无盘点数据。"}, status=400)
                return
            preview = engine.build_preview(
                (payload or {}).get("theme"),
                (payload or {}).get("templateId"),
                self.store.app_settings(),
                people,
            )
            self._send_json(preview)
            return
        if path == "/api/report/preferences":
            self._send_json(self.store.report_engine.save_preferences(payload or {}))
            return
        if path == "/api/report/templates":
            saved = self.store.report_engine.save_custom_template(payload or {})
            self._send_json({"template": saved})
            return
        if path == "/api/report/legacy-generate":
            instruction = (payload.get("instruction") or "").strip()
            result = self._call_ai_model(self._build_report_messages(instruction))
            if result.get("message"):
                result["report"] = self.store.save_generated_report(result["message"], instruction)
            self._send_json(result)
            return
        if path == "/api/server/restart":
            host = SERVER_RUNTIME.get("host") or "127.0.0.1"
            port = int(SERVER_RUNTIME.get("port") or 8770)
            self._send_json(
                {
                    "ok": True,
                    "message": "服务器正在重启，请稍候刷新页面。",
                    "address": server_status_payload()["address"],
                }
            )
            spawn_server_process(host, port)
            schedule_server_shutdown()
            return
        self._send_json({"error": "Not found"}, status=404)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", default=8770, type=int)
    args = parser.parse_args()
    SERVER_RUNTIME.update(
        {
            "host": args.host,
            "port": args.port,
            "started_at": datetime.now().isoformat(timespec="seconds"),
            "pid": os.getpid(),
        }
    )
    server = ThreadingHTTPServer((args.host, args.port), Handler)
    display_host = "127.0.0.1" if args.host in {"0.0.0.0", "::"} else args.host
    print(f"Talent nine-box app running at http://{display_host}:{args.port}/index.html")
    print(f"PID {os.getpid()} · started {SERVER_RUNTIME['started_at']}")
    server.serve_forever()


if __name__ == "__main__":
    main()
