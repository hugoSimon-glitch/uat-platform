from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from .db import BASE_DIR, get_data_dir, now_iso

CONFIG_PATH = BASE_DIR / "python_location.json"
REQUIRED_PACKAGES = ["fastapi", "uvicorn", "openpyxl", "multipart"]
PIP_REQUIREMENTS_FILE = BASE_DIR / "requirements.txt"

_ALLOWED_PY_NAME_RE = re.compile(r"^python(\d+(\.\d+)*)?w?(\.exe)?$", re.IGNORECASE)


def load_python_config() -> dict[str, Any]:
    if not CONFIG_PATH.exists():
        return {
            "pythonPath": "",
            "dataDir": "",
            "updatedAt": "",
        }
    try:
        data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        if not isinstance(data, dict):
            raise ValueError("Invalid config format")
        return {
            "pythonPath": str(data.get("pythonPath") or "").strip(),
            "dataDir": str(data.get("dataDir") or "").strip(),
            "updatedAt": str(data.get("updatedAt") or ""),
        }
    except Exception:
        return {
            "pythonPath": "",
            "dataDir": "",
            "updatedAt": "",
        }


def save_python_config(python_path: str, data_dir: str = "") -> dict[str, Any]:
    clean_py = (python_path or "").strip().strip('"').strip("'")
    clean_data = (data_dir or "").strip().strip('"').strip("'")

    if clean_py:
        validated = validate_python_executable_path(clean_py)
        clean_py = str(validated)

    payload = {
        "pythonPath": clean_py,
        "dataDir": clean_data,
        "updatedAt": now_iso(),
    }
    CONFIG_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return payload


def validate_python_executable_path(raw_path: str) -> Path:
    clean = (raw_path or "").strip().strip('"').strip("'")
    if not clean:
        raise ValueError("請輸入或選擇 Portable Python 執行檔路徑（例如 D:\\PortablePython\\python.exe）。")

    p = Path(clean)
    # Allow selecting the folder containing python.exe as a convenience
    if p.is_dir():
        for candidate_name in ("python.exe", "python3.exe", "python", "python3"):
            cand = p / candidate_name
            if cand.is_file():
                p = cand
                break
        else:
            # Also check common portable layouts like <dir>/python/python.exe or <dir>/App/Python/python.exe
            nested_hits = [
                p / "python" / "python.exe",
                p / "App" / "Python" / "python.exe",
                p / "Scripts" / "python.exe",
            ]
            found = next((c for c in nested_hits if c.is_file()), None)
            if found:
                p = found
            else:
                raise ValueError(f"在資料夾「{p}」內找不到 python.exe，請直接選擇 python.exe 檔案。")

    if not p.exists() or not p.is_file():
        raise ValueError(f"找不到指定的 Python 執行檔：{p}")

    if not _ALLOWED_PY_NAME_RE.match(p.name):
        raise ValueError(
            f"為確保安全，所選檔案必須為 Python 執行檔（例如 python.exe），目前收到「{p.name}」。"
        )

    return p.resolve()


def inspect_python_executable(raw_path: str) -> dict[str, Any]:
    exe_path = validate_python_executable_path(raw_path)

    probe_code = (
        "import importlib.util, json, sys; "
        "pkgs = ['fastapi', 'uvicorn', 'openpyxl', 'multipart', 'pip']; "
        "installed = {p: (importlib.util.find_spec(p) is not None) for p in pkgs}; "
        "print(json.dumps({"
        "'executable': sys.executable, "
        "'version': sys.version.split()[0], "
        "'versionInfo': list(sys.version_info[:3]), "
        "'prefix': sys.prefix, "
        "'packages': installed"
        "}))"
    )

    try:
        proc = subprocess.run(
            [str(exe_path), "-c", probe_code],
            capture_output=True,
            text=True,
            timeout=15,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise ValueError("驗證 Python 逾時（超過 15 秒），請確認該執行檔是否正常。") from exc
    except OSError as exc:
        raise ValueError(f"無法執行指定的 Python：{exc}") from exc

    if proc.returncode != 0:
        err_msg = (proc.stderr or proc.stdout or "").strip()
        raise ValueError(f"執行 Python 驗證失敗（退出碼 {proc.returncode}）：{err_msg[:300]}")

    lines = [ln.strip() for ln in (proc.stdout or "").splitlines() if ln.strip()]
    if not lines:
        raise ValueError("Python 未回傳有效的版本資訊。")

    try:
        info = json.loads(lines[-1])
    except json.JSONDecodeError as exc:
        raise ValueError(f"無法解析 Python 檢查輸出：{lines[-1][:200]}") from exc

    packages = info.get("packages") or {}
    version_info = info.get("versionInfo") or [0, 0, 0]
    version_ok = len(version_info) >= 2 and (version_info[0] > 3 or (version_info[0] == 3 and version_info[1] >= 10))
    missing = [p for p in REQUIRED_PACKAGES if not packages.get(p)]
    has_pip = bool(packages.get("pip"))

    # Check if this looks like a Windows embeddable zip with disabled site-packages (._pth file)
    pth_files = list(exe_path.parent.glob("python*._pth"))
    is_embeddable = len(pth_files) > 0

    warnings: list[str] = []
    if not version_ok:
        warnings.append(f"偵測到 Python {info.get('version')}，建議使用 Python 3.10 或以上版本。")
    if is_embeddable and not has_pip:
        warnings.append(
            "此路徑看起來是 Windows Embeddable Portable Python 且尚未啟用 pip；如需安裝套件，請先在同目錄的 python3xx._pth 取消註解 `import site` 並安裝 pip，或直接選用含 pip 的 WinPython / Portable Python。"
        )
    elif not has_pip and missing:
        warnings.append("此 Python 環境缺少 pip，無法自動線上補裝缺少套件。")

    return {
        "valid": True,
        "path": str(exe_path),
        "resolvedExecutable": info.get("executable") or str(exe_path),
        "version": info.get("version") or "unknown",
        "versionOk": version_ok,
        "prefix": info.get("prefix") or "",
        "packages": packages,
        "missingPackages": missing,
        "hasPip": has_pip,
        "isEmbeddable": is_embeddable,
        "ready": version_ok and len(missing) == 0,
        "warnings": warnings,
    }


def install_requirements_into_python(raw_path: str) -> dict[str, Any]:
    exe_path = validate_python_executable_path(raw_path)
    if not PIP_REQUIREMENTS_FILE.exists():
        raise ValueError("找不到專案根目錄的 requirements.txt。")

    try:
        proc = subprocess.run(
            [
                str(exe_path),
                "-m",
                "pip",
                "install",
                "--disable-pip-version-check",
                "-r",
                str(PIP_REQUIREMENTS_FILE),
            ],
            capture_output=True,
            text=True,
            timeout=180,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise ValueError("安裝套件逾時（超過 3 分鐘），請檢查公司網路／Proxy 設定或手動於終端機執行。") from exc
    except OSError as exc:
        raise ValueError(f"無法啟動 pip 安裝：{exc}") from exc

    output = ((proc.stdout or "") + "\n" + (proc.stderr or "")).strip()
    if proc.returncode != 0:
        raise ValueError(f"套件安裝失敗（退出碼 {proc.returncode}）：\n{output[-800:]}")

    verification = inspect_python_executable(str(exe_path))
    return {
        "installed": True,
        "output": output[-1500:],
        "verification": verification,
    }


def discover_portable_pythons() -> list[dict[str, Any]]:
    """Scan common local & portable folders for python.exe candidates without freezing on slow drives."""
    seen: set[str] = set()
    candidates: list[dict[str, str]] = []

    def add_candidate(p: Path, source: str) -> None:
        try:
            if not p.is_file():
                return
            resolved = str(p.resolve())
            key = resolved.lower()
            if key in seen:
                return
            seen.add(key)
            candidates.append({"path": resolved, "source": source})
        except OSError:
            pass

    # 1. Currently running Python & saved config
    add_candidate(Path(sys.executable), "目前執行中 (Active Runtime)")
    cfg = load_python_config()
    if cfg.get("pythonPath"):
        add_candidate(Path(cfg["pythonPath"]), "已儲存設定 (Saved Config)")

    # 2. Portable folders inside or adjacent to project directory
    nearby_roots = [BASE_DIR, BASE_DIR.parent]
    for root in nearby_roots:
        for rel in (
            "python/python.exe",
            "portable-python/python.exe",
            "PortablePython/python.exe",
            "PortablePython/App/Python/python.exe",
            "venv/Scripts/python.exe",
            ".venv/Scripts/python.exe",
        ):
            add_candidate(root / rel, "專案附近 (Portable)")

    # 3. PATH / shutil.which
    for cmd in ("python", "python3"):
        found = shutil.which(cmd)
        if found and "WindowsApps" not in found:
            add_candidate(Path(found), "系統 PATH")

    # 4. Common Windows user/portable installation roots (shallow scan up to 2 levels)
    home = Path.home()
    local_app = Path(os.environ.get("LOCALAPPDATA") or (home / "AppData" / "Local"))
    scan_dirs = [
        (local_app / "Programs" / "Python", "本機安裝"),
        (home / "Desktop", "桌面 Portable"),
        (home / "Downloads", "下載資料夾 Portable"),
        (Path("C:/Tools"), "C:\\Tools Portable"),
        (Path("C:/Portable"), "C:\\Portable"),
        (Path("C:/Python"), "C:\\Python"),
        (Path("D:/Portable"), "D:\\Portable"),
        (Path("D:/Tools"), "D:\\Tools"),
        (Path("D:/Python"), "D:\\Python"),
    ]

    for base, label in scan_dirs:
        try:
            if not base.exists() or not base.is_dir():
                continue
            add_candidate(base / "python.exe", label)
            for child in list(base.iterdir())[:40]:
                if not child.is_dir():
                    continue
                name_low = child.name.lower()
                if any(k in name_low for k in ("py", "winpython", "conda", "venv", "portable", "embed")):
                    add_candidate(child / "python.exe", label)
                    add_candidate(child / "python" / "python.exe", label)
                    add_candidate(child / "App" / "Python" / "python.exe", label)
                    # WinPython layout: WPy64-31190/python-3.11.9.amd64/python.exe
                    for sub in list(child.iterdir())[:12]:
                        if sub.is_dir() and "python" in sub.name.lower():
                            add_candidate(sub / "python.exe", f"{label} (WinPython)")
        except OSError:
            continue

    return candidates


def browse_python_file_native() -> str | None:
    """Open native Windows file picker for python.exe when running locally on Windows."""
    if os.name != "nt":
        raise ValueError("本機檔案瀏覽視窗僅支援 Windows 桌面環境，請直接貼上 Python 執行檔路徑。")

    ps_script = (
        "Add-Type -AssemblyName System.Windows.Forms; "
        "$dlg = New-Object System.Windows.Forms.OpenFileDialog; "
        "$dlg.Title = '選擇 Portable Python 執行檔 (python.exe)'; "
        "$dlg.Filter = 'Python 執行檔 (python*.exe)|python*.exe|所有執行檔 (*.exe)|*.exe'; "
        "$dlg.CheckFileExists = $true; "
        "$form = New-Object System.Windows.Forms.Form; "
        "$form.TopMost = $true; "
        "$res = $dlg.ShowDialog($form); "
        "$form.Dispose(); "
        "if ($res -eq [System.Windows.Forms.DialogResult]::OK) { Write-Output $dlg.FileName }"
    )
    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", ps_script],
            capture_output=True,
            text=True,
            timeout=120,
            shell=False,
        )
    except subprocess.TimeoutExpired as exc:
        raise ValueError("檔案選擇視窗逾時，請重試或直接貼上路徑。") from exc
    except OSError as exc:
        raise ValueError(f"無法開啟檔案選擇視窗：{exc}") from exc

    selected = (proc.stdout or "").strip()
    return selected or None


def get_runtime_status() -> dict[str, Any]:
    cfg = load_python_config()
    current_info = inspect_python_executable(sys.executable)
    saved_verification = None
    saved_error = None
    if cfg.get("pythonPath"):
        try:
            saved_verification = inspect_python_executable(cfg["pythonPath"])
        except ValueError as exc:
            saved_error = str(exc)

    return {
        "activeRuntime": current_info,
        "config": cfg,
        "configFile": str(CONFIG_PATH),
        "dataDir": str(get_data_dir()),
        "savedVerification": saved_verification,
        "savedError": saved_error,
        "isWindows": os.name == "nt",
    }
