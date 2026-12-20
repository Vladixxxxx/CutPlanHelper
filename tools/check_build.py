"""Verify the redistributable and frozen EXE before publishing a Win7 build."""
import argparse
import hashlib
import json
from pathlib import Path
import shutil
import sys

import pefile

from prepare_ucrt import DEST, ROOT, SHA512, URL

UCRTBASE_SHA256 = '83e7252e6af0e63bd80bc996eed6cb687c36b94f20a55a16145d5e68076b1587'

# These APIs are unavailable on Windows 7 (not even with KB2533623).
POST_WIN7_KERNEL_APIS = {
    "CreateFile2", "GetSystemTimePreciseAsFileTime", "GetTempPath2A", "GetTempPath2W",
    "GetCurrentThreadStackLimits", "GetSystemCpuSetInformation", "IsWow64Process2",
    "SetThreadDescription", "GetThreadDescription", "WaitOnAddress",
    "WakeByAddressSingle", "WakeByAddressAll", "SetProcessMitigationPolicy",
    "GetOverlappedResultEx",
}


def sha256(data):
    return hashlib.sha256(data).hexdigest()


def official_ucrt():
    manifest = json.loads((DEST / "manifest.json").read_text(encoding="utf-8"))
    if (manifest.get("package_url") != URL or manifest.get("package_sha512") != SHA512
            or manifest.get("architecture") != "x64" or len(manifest.get("files", {})) != 42):
        raise RuntimeError("Missing or unexpected official x64 UCRT manifest. Run tools/prepare_ucrt.py.")
    result = {}
    for name, digest in manifest["files"].items():
        if Path(name).name != name or not name.lower().endswith(".dll"):
            raise RuntimeError("Unsafe DLL name in the UCRT manifest: " + name)
        path = DEST / name
        data = path.read_bytes()
        if sha256(data) != digest or (name.lower() == 'ucrtbase.dll' and digest != UCRTBASE_SHA256):
            raise RuntimeError("UCRT DLL checksum mismatch: " + name)
        pe = pefile.PE(data=data)
        if pe.FILE_HEADER.Machine != 0x8664:
            raise RuntimeError("A non-x64 runtime DLL cannot be bundled: " + name)
        pe.close()
        result[name] = path
    return result


def pe_record(name, data):
    pe = pefile.PE(data=data)
    imports = []
    for directory in ("DIRECTORY_ENTRY_IMPORT", "DIRECTORY_ENTRY_DELAY_IMPORT"):
        for entry in getattr(pe, directory, []):
            imports.append({
                "dll": entry.dll.decode("ascii").lower(),
                "symbols": [(symbol.name.decode("ascii") if symbol.name else "#" + str(symbol.ordinal))
                            for symbol in entry.imports],
            })
    forwarders = []
    for symbol in getattr(getattr(pe, "DIRECTORY_ENTRY_EXPORT", None), "symbols", []):
        if symbol.forwarder:
            forwarders.append(symbol.forwarder.decode("ascii"))
    version = None
    if getattr(pe, "VS_FIXEDFILEINFO", None):
        v = pe.VS_FIXEDFILEINFO[0]
        version = [v.FileVersionMS >> 16, v.FileVersionMS & 65535,
                   v.FileVersionLS >> 16, v.FileVersionLS & 65535]
    result = {"name": name, "sha256": sha256(data), "machine": pe.FILE_HEADER.Machine,
              "file_version": version, "imports": imports, "forwarders": forwarders}
    pe.close()
    return result


def audit_exe(exe):
    from PyInstaller.archive.readers import CArchiveReader
    runtime = official_ucrt()
    archive = CArchiveReader(str(exe))
    binaries = {name: archive.extract(name) for name in archive.toc
                if name.lower().endswith((".dll", ".pyd"))}
    records = [pe_record(exe.name, exe.read_bytes())]
    records.extend(pe_record(name, data) for name, data in binaries.items())
    names = {Path(name).name.lower() for name in binaries}
    errors = []
    if "python38.dll" not in names or any(name.startswith("python3") and name != "python38.dll"
                                         for name in names if name.endswith(".dll")):
        errors.append("The frozen executable must use Python 3.8 x64.")
    for name, path in runtime.items():
        if name not in binaries or binaries[name] != path.read_bytes():
            errors.append("The EXE is missing the official runtime DLL (or uses a different one): " + name)
    for record in records:
        if record["machine"] != 0x8664:
            errors.append(record["name"] + " is not x64.")
        for entry in record["imports"]:
            dll = entry["dll"]
            if dll.startswith(("api-ms-win-", "ext-ms-win-")) and dll not in names:
                errors.append(record["name"] + " imports an unbundled API-set: " + dll)
            if dll == "kernel32.dll":
                for symbol in set(entry["symbols"]) & POST_WIN7_KERNEL_APIS:
                    errors.append(record["name"] + " imports a post-Windows-7 API: " + symbol)
        for forwarder in record["forwarders"]:
            module = forwarder.split(".", 1)[0].lower() + ".dll"
            if module.startswith(("api-ms-win-", "ext-ms-win-")) and module not in names:
                errors.append(record["name"] + " forwards to an unbundled API-set: " + module)
    return {"executable": str(exe), "sha256": sha256(exe.read_bytes()),
            "target": "Windows 7 SP1 x64 (with KB2533623)",
            "check": "static PE imports, architecture and exact official UCRT checksums; not an OS execution test",
            "official_ucrt_dlls": len(runtime), "pe_binaries": len(records),
            "passed": not errors, "errors": errors, "binaries": records}


def deploy_runtime(exe):
    # On pre-Windows-8 systems API-set forwarders must also be next to the main EXE.
    # Deploy all 42 SDK DLLs, not arbitrary files copied from a modern System32.
    for name, path in official_ucrt().items():
        target = exe.parent / name
        if target.exists():
            if target.read_bytes() != path.read_bytes():
                raise RuntimeError("Refusing to overwrite an unknown sidecar DLL: " + str(target))
        else:
            shutil.copy2(str(path), str(target))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("exe", type=Path)
    parser.add_argument("--report", type=Path)
    parser.add_argument("--deploy", action="store_true")
    args = parser.parse_args()
    report = audit_exe(args.exe.resolve())
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    if not report["passed"]:
        print("WINDOWS 7 BINARY AUDIT FAILED", *report["errors"], sep="\n", file=sys.stderr)
        return 1
    if args.deploy:
        deploy_runtime(args.exe.resolve())
    print("PASS: {} x64 binaries; all {} official UCRT DLLs verified. SHA256 {}".format(
        report["pe_binaries"], report["official_ucrt_dlls"], report["sha256"]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
