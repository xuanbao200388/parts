from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import unicodedata
from datetime import datetime, timezone
from pathlib import Path


BASE_DIR = Path(r"D:\OneDrive - Suntory Group\QNP_Master Data\Web App Inventory")
DEFAULT_SOURCE = Path(
    r"D:\OneDrive - Suntory Group\Ngo Xuan Bao - Sharepoint - Documents\Parts_images"
)
DEFAULT_DEST = BASE_DIR / "docs" / "images"
DEFAULT_MANIFEST = BASE_DIR / "docs" / "image_manifest.json"
ALLOWED_EXTENSIONS = {".gif", ".png"}


def normalize_key(value: object) -> str:
    text = unicodedata.normalize("NFKC", str(value or "").replace("\u00a0", " "))
    return " ".join(text.split()).strip().casefold()


def whitespace_score(value: str) -> tuple[int, int]:
    stripped = re.sub(r"^[\s\u00a0]+|[\s\u00a0]+$", "", value)
    return (len(value) - len(stripped), len(value))


def build_manifest(source: Path) -> dict[str, str]:
    candidates: dict[str, list[Path]] = {}
    for file in source.iterdir():
        if not file.is_file() or file.suffix.casefold() not in ALLOWED_EXTENSIONS:
            continue
        candidates.setdefault(normalize_key(file.stem), []).append(file)

    manifest: dict[str, str] = {}
    for key, files in candidates.items():
        if not key:
            continue
        files.sort(key=lambda p: (whitespace_score(p.stem), p.name.casefold(), p.name))
        manifest[key] = files[0].name
    return manifest


def sync_files(source: Path, dest: Path) -> tuple[int, int]:
    dest.mkdir(parents=True, exist_ok=True)
    source_files = {
        file.name: file
        for file in source.iterdir()
        if file.is_file() and file.suffix.casefold() in ALLOWED_EXTENSIONS
    }

    for stale in dest.iterdir():
        if stale.is_file() and stale.name not in source_files:
            stale.unlink()

    copied = 0
    for name, src in source_files.items():
        dst = dest / name
        if dst.exists():
            continue
        shutil.copy2(src, dst)
        copied += 1
    return copied, len(source_files)


def write_manifest(manifest: dict[str, str], output: Path) -> None:
    output.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "total_files": len(manifest),
        "images": manifest,
    }
    output.write_text(
        json.dumps(payload, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )


def load_manifest_images(output: Path) -> dict[str, str] | None:
    if not output.exists():
        return None
    data = json.loads(output.read_text(encoding="utf-8"))
    images = data.get("images")
    if not isinstance(images, dict):
        raise ValueError(f"image_manifest.json không có object 'images': {output}")
    return images


def run_git(repo: Path, *args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [r"C:\Users\60015240\AppData\Local\Programs\Git\cmd\git.exe", "-C", str(repo), *args],
        check=True,
        text=True,
        capture_output=True,
    )


def push_changes(repo: Path) -> None:
    run_git(repo, "add", "-A", "--", "docs/images", "docs/image_manifest.json")
    names = run_git(repo, "diff", "--cached", "--name-only").stdout.splitlines()
    if not names:
        print("Không có thay đổi ảnh để commit.")
        return

    if names == ["docs/image_manifest.json"]:
        staged_manifest = json.loads(
            run_git(repo, "show", ":docs/image_manifest.json").stdout
        )
        head_manifest = json.loads(
            run_git(repo, "show", "HEAD:docs/image_manifest.json").stdout
        )
        if staged_manifest.get("images") == head_manifest.get("images"):
            run_git(repo, "restore", "--staged", "--", "docs/image_manifest.json")
            run_git(repo, "restore", "--source=HEAD", "--", "docs/image_manifest.json")
            print("Chỉ generated_at thay đổi; bỏ qua commit/push.")
            return

    cached = subprocess.run(
        [
            r"C:\Users\60015240\AppData\Local\Programs\Git\cmd\git.exe",
            "-C",
            str(repo),
            "diff",
            "--cached",
            "--quiet",
        ],
        text=True,
        capture_output=True,
    )
    if cached.returncode == 0:
        print("Không có thay đổi ảnh để commit.")
        return
    if cached.returncode != 1:
        raise RuntimeError(f"Git diff --cached thất bại: {cached.stderr}")
    run_git(repo, "commit", "-m", "Sync part images")
    run_git(repo, "push", "origin", "main")


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Đồng bộ ảnh Part Number -> GitHub Pages")
    parser.add_argument("--source", default=str(DEFAULT_SOURCE))
    parser.add_argument("--dest", default=str(DEFAULT_DEST))
    parser.add_argument("--manifest", default=str(DEFAULT_MANIFEST))
    parser.add_argument("--push", action="store_true")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    source = Path(args.source)
    dest = Path(args.dest)
    manifest_path = Path(args.manifest)
    if not source.exists():
        raise FileNotFoundError(f"Không tìm thấy thư mục ảnh: {source}")

    manifest = build_manifest(source)
    copied, total = sync_files(source, dest)
    current_images = load_manifest_images(manifest_path)
    if current_images is None or current_images != manifest:
        write_manifest(manifest, manifest_path)
        print("Manifest đã cập nhật.")
    else:
        print("Manifest không đổi; bỏ qua ghi.")
    print(f"Đã đồng bộ {total} ảnh; copy mới/cập nhật {copied}; manifest {len(manifest)} key.")
    if args.push:
        push_changes(BASE_DIR)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
