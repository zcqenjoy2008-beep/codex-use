from __future__ import annotations

import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "transfer_bundle"
STAGE_DIR = OUT_DIR / "staging"
ARCHIVE_BASENAME = OUT_DIR / "excel_tool_project"

INCLUDE_PATHS = [
    "main.py",
    "requirements.txt",
    "README.md",
    "core",
    "ui",
]


def clean() -> None:
    if OUT_DIR.exists():
        shutil.rmtree(OUT_DIR)
    STAGE_DIR.mkdir(parents=True, exist_ok=True)


def copy_files() -> None:
    for item in INCLUDE_PATHS:
        src = ROOT / item
        dst = STAGE_DIR / item
        if src.is_dir():
            shutil.copytree(src, dst, ignore=shutil.ignore_patterns("__pycache__", "*.pyc"))
        else:
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(src, dst)


def write_quickstart() -> None:
    content = """# 新环境快速启动\n\n1. 进入该目录\n2. 创建并激活虚拟环境\n3. 安装依赖并运行\n\n```bash\npython -m venv .venv\n# Windows\n.venv\\Scripts\\activate\npip install -r requirements.txt\npython main.py\n```\n"""
    (STAGE_DIR / "QUICKSTART.md").write_text(content, encoding="utf-8")


def make_archive() -> Path:
    archive = shutil.make_archive(str(ARCHIVE_BASENAME), "zip", root_dir=STAGE_DIR)
    return Path(archive)


def main() -> None:
    clean()
    copy_files()
    write_quickstart()
    archive = make_archive()
    print(f"打包完成: {archive}")


if __name__ == "__main__":
    main()
