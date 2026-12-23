import json
import locale
import os
from pathlib import Path
import shutil
import subprocess
from dataclasses import dataclass


@dataclass(frozen=True)
class PowerShellResult:
    returncode: int
    stdout: str
    stderr: str


def _decode_output(value: bytes | str | None) -> str:
    if value is None:
        return ""
    if isinstance(value, str):
        return value

    try:
        return value.decode("utf-8-sig")
    except UnicodeDecodeError:
        return value.decode(locale.getpreferredencoding(False), errors="replace")


def powershell_executable() -> str:
    return shutil.which("pwsh") or shutil.which("powershell") or "powershell"


def windows_powershell_executable() -> str:
    system_powershell = Path(
        r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
    )
    if system_powershell.exists():
        return str(system_powershell)

    return shutil.which("powershell") or powershell_executable()


def ps_quote(value: str) -> str:
    escaped = str(value).replace("'", "''")
    return f"'{escaped}'"


def run_powershell(
    script: str,
    timeout: int = 300,
    use_windows_powershell: bool = False,
) -> PowerShellResult:
    executable = (
        windows_powershell_executable()
        if use_windows_powershell
        else powershell_executable()
    )
    env = os.environ.copy()
    if use_windows_powershell:
        module_paths = [
            path
            for path in env.get("PSModulePath", "").split(os.pathsep)
            if "PowerShell_7" not in path and r"\PowerShell\Modules" not in path
        ]
        env["PSModulePath"] = os.pathsep.join(module_paths)

    completed = subprocess.run(
        [
            executable,
            "-NoProfile",
            "-NonInteractive",
            "-ExecutionPolicy",
            "Bypass",
            "-Command",
            script,
        ],
        capture_output=True,
        timeout=timeout,
        check=False,
        env=env,
    )

    return PowerShellResult(
        returncode=completed.returncode,
        stdout=_decode_output(completed.stdout).strip(),
        stderr=_decode_output(completed.stderr).strip(),
    )


def parse_json_output(result: PowerShellResult) -> list[dict]:
    if result.returncode != 0:
        raise RuntimeError(f"PowerShell failed: {result.stderr or result.stdout}")

    if not result.stdout:
        return []

    output = result.stdout.strip()
    start_marker = "__M365_JSON_START__"
    end_marker = "__M365_JSON_END__"

    if start_marker in output and end_marker in output:
        output = output.split(start_marker, 1)[1].split(end_marker, 1)[0].strip()

    starts = [
        index
        for index in [output.find("[\n"), output.find("[{"), output.find("{")]
        if index >= 0
    ]

    if starts:
        output = output[min(starts) :]

    parsed, _ = json.JSONDecoder().raw_decode(output)

    if isinstance(parsed, list):
        return parsed

    return [parsed]
