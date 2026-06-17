"""Pack production release zip with empty data (no demo personnel)."""
from __future__ import annotations

import json
import shutil
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
STAGE = Path(__import__("tempfile").gettempdir()) / "talent-review-prod"
OUTDIR = ROOT / "release" / "业务使用包"
ZIP_PATH = OUTDIR / "三七互娱人才盘点-正式版.zip"

INCLUDE_FILES = [
    "启动人才九宫格.bat",
    "启动公网分享.bat",
    "环境检测.bat",
    "index.html",
    "server.py",
    "report_engine.py",
    "requirements.txt",
    "README_使用说明.md",
]

INCLUDE_DIRS = [
    "assets",
    "data/报告生成/templates",
    "发给AI-使用包",
]

SCRIPT_KEEP = {
    "find_python.bat",
    "wait_for_port.bat",
    "run_public_tunnel.ps1",
}

EMPTY_JSON = {
    "data/talent_review_2026.json": [],
    "data/people_profiles.json": [],
    "data/employee_manager_map.json": {
        "sourceFile": "",
        "generatedAt": "",
        "byEmployeeId": {},
        "byName": {},
    },
    "data/calibration_baseline.json": {
        "version": "2026-talent-calibration-baseline-v1",
        "createdAt": "",
        "updatedAt": "",
        "byEmployeeId": {},
        "byName": {},
    },
    "data/calibration_overrides.json": {
        "version": "2026-talent-calibration-v1",
        "updatedAt": "",
        "changes": [],
    },
    "data/calibration_history.json": {
        "version": "2026-talent-calibration-history-v1",
        "updatedAt": "",
        "events": [],
    },
    "data/talent_pools.json": {"pools": []},
    "data/cadre_360_ratings.json": {
        "updatedAt": "",
        "rows": 0,
        "byEmployeeId": {},
        "byName": {},
    },
    "data/报告生成/generated_report.json": {
        "content": "",
        "updatedAt": "",
        "source": "none",
    },
}

EMPTY_DIRS = [
    "data/盘点结果",
    "data/25年度绩效",
    "data/员工关系",
    "data/干部360评分",
    "data/无成长表",
    "data/人才池",
    "data/uploads",
    "data/exports",
    "data/demo",
]


def copy_readme(stage: Path) -> None:
    src = ROOT / "请先读我-正式版.txt"
    if not src.exists():
        src = ROOT / "请先读我.txt"
    shutil.copy2(src, stage / "请先读我.txt")


def main() -> int:
    if STAGE.exists():
        shutil.rmtree(STAGE)
    STAGE.mkdir(parents=True)

    for name in INCLUDE_FILES:
        src = ROOT / name
        if src.exists():
            shutil.copy2(src, STAGE / name)

    copy_readme(STAGE)

    scripts_dir = STAGE / "scripts"
    scripts_dir.mkdir(parents=True, exist_ok=True)
    for name in SCRIPT_KEEP:
        src = ROOT / "scripts" / name
        if src.exists():
            shutil.copy2(src, scripts_dir / name)

    for rel in INCLUDE_DIRS:
        src = ROOT / rel
        if not src.exists():
            continue
        dest = STAGE / rel
        dest.parent.mkdir(parents=True, exist_ok=True)
        if src.is_dir():
            shutil.copytree(src, dest, dirs_exist_ok=True)
        else:
            shutil.copy2(src, dest)

    for rel in EMPTY_DIRS:
        (STAGE / rel).mkdir(parents=True, exist_ok=True)

    for rel, payload in EMPTY_JSON.items():
        path = STAGE / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    demo_readme = STAGE / "data/demo/README.txt"
    demo_readme.write_text(
        "正式版不含演示人员数据。\n首次使用请在「数据导入」页上传您自己的盘点 Excel。\n",
        encoding="utf-8",
    )

    template = ROOT / "data/盘点结果导入模板.xlsx"
    if template.exists():
        shutil.copy2(template, STAGE / "data/盘点结果导入模板.xlsx")

    OUTDIR.mkdir(parents=True, exist_ok=True)
    if ZIP_PATH.exists():
        ZIP_PATH.unlink()

    with zipfile.ZipFile(ZIP_PATH, "w", zipfile.ZIP_DEFLATED) as zf:
        for path in STAGE.rglob("*"):
            if path.is_file():
                zf.write(path, path.relative_to(STAGE).as_posix())

    ai_dest = OUTDIR / "发给AI-使用包"
    if ai_dest.exists():
        shutil.rmtree(ai_dest)
    shutil.copytree(ROOT / "发给AI-使用包", ai_dest)

    readme = OUTDIR / "README-先看这个.md"
    src_readme = ROOT / "release/业务使用包/README-先看这个.md"
    if src_readme.resolve() != readme.resolve() and src_readme.exists():
        shutil.copy2(src_readme, readme)

    shutil.rmtree(STAGE)

    size_mb = ZIP_PATH.stat().st_size / (1024 * 1024)
    print(f"Packed: {ZIP_PATH}")
    print(f"Size: {size_mb:.2f} MB")
    print(f"AI folder: {ai_dest}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
