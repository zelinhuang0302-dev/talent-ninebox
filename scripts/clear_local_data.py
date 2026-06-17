"""Clear all imported personnel data and calibrations (local admin)."""
from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from server import DataStore  # noqa: E402


def main():
    store = DataStore(ROOT / "data")
    result = store.clear_imported_data()
    cadre_path = ROOT / "data" / "cadre_360_ratings.json"
    cadre_path.write_text(
        '{"updatedAt": "", "rows": 0, "byEmployeeId": {}, "byName": {}}',
        encoding="utf-8",
    )
    print("OK: cleared imported data and calibrations")
    print(f"  clearedFiles: {result.get('clearedFiles', 0)}")
    print(f"  clearedAt: {result.get('clearedAt', '')}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
