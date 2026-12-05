"""DocuPilot 단일 실행 파일(.exe) 원클릭 PyInstaller 빌드 스크립트."""

from __future__ import annotations

from pathlib import Path
import subprocess
import sys


def build() -> int:
    project_root = Path(__file__).resolve().parent
    entry_script = project_root / "main.py"
    if not entry_script.exists():
        print(f"[오류] 진입점 파일을 찾을 수 없습니다: {entry_script}")
        return 1

    cmd = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onefile",
        "--windowed",
        "--name",
        "DocuPilot",
        "--collect-all",
        "customtkinter",
        "--collect-all",
        "litellm",
        str(entry_script),
    ]

    print("==========================================")
    print("DocuPilot 단일 실행 파일 빌드를 시작합니다...")
    print("실행 명령:", " ".join(cmd))
    print("==========================================")

    result = subprocess.run(cmd, cwd=str(project_root), check=False)
    if result.returncode != 0:
        print(f"[실패] PyInstaller 빌드가 오류 코드 {result.returncode}로 종료되었습니다.")
        return result.returncode

    exe_path = project_root / "dist" / "DocuPilot.exe"
    print("==========================================")
    print(f"빌드 완료! 생성된 실행 파일: {exe_path}")
    print("==========================================")
    return 0


if __name__ == "__main__":
    raise SystemExit(build())
