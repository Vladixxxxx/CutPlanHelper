"""Prepare official down-level x64 UCRT, without installing it in Windows."""
import base64
import hashlib
import io
import json
from pathlib import Path
import urllib.request
import zipfile

ROOT = Path(__file__).resolve().parent.parent
PACKAGE = "microsoft.windows.sdk.cpp"
VERSION = "10.0.19041.5"
URL = "https://api.nuget.org/v3-flatcontainer/{0}/{1}/{0}.{1}.nupkg".format(PACKAGE, VERSION)
SHA512 = "6kRappwcPle+pBqSYbbKuTSSD/w5994cXUegff77U3mqyf5oEojwwGC4WliEsjn4E22aiVLC/vxpuCKNqgdxRg=="
PREFIX = "c/Redist/10.0.19041.0/ucrt/DLLs/x64/"
DEST = ROOT / "vendor" / "ucrt" / "x64"


def main():
    import pefile
    manifest_path = DEST / "manifest.json"
    if manifest_path.is_file():
        manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
        if manifest.get("package_url") != URL or manifest.get("package_sha512") != SHA512:
            raise RuntimeError("The existing UCRT manifest has a different source.")
        for name, digest in manifest["files"].items():
            path = DEST / name
            if hashlib.sha256(path.read_bytes()).hexdigest() != digest:
                raise RuntimeError("UCRT file is missing or modified: " + name)
        print("Verified existing official x64 UCRT: {} DLLs".format(len(manifest["files"])))
        return

    print("Downloading official Microsoft SDK: " + URL, flush=True)
    with urllib.request.urlopen(URL, timeout=120) as response:
        archive = response.read()
    digest = base64.b64encode(hashlib.sha512(archive).digest()).decode("ascii")
    if digest != SHA512:
        raise RuntimeError("Microsoft SDK archive SHA-512 verification failed.")

    with zipfile.ZipFile(io.BytesIO(archive)) as sdk:
        members = [name for name in sdk.namelist()
                   if name.startswith(PREFIX) and name.lower().endswith(".dll")]
        if len(members) != 42:
            raise RuntimeError("Unexpected number of x64 UCRT DLLs: {}".format(len(members)))
        files = {}
        payloads = {}
        for member in sorted(members):
            name = member[len(PREFIX):]
            if "/" in name or "\\" in name or name.startswith("."):
                raise RuntimeError("Unsafe SDK archive member: " + member)
            data = sdk.read(member)
            pe = pefile.PE(data=data, fast_load=False)
            if pe.FILE_HEADER.Machine != 0x8664:
                raise RuntimeError("Not an x64 DLL: " + name)
            imports = [entry.dll.lower() for entry in getattr(pe, "DIRECTORY_ENTRY_IMPORT", [])]
            if b"api-ms-win-core-sysinfo-l1-2-0.dll" in imports:
                raise RuntimeError("This UCRT is not the down-level redistributable.")
            payloads[name] = data
            files[name] = hashlib.sha256(data).hexdigest()
            pe.close()

        for name, data in payloads.items():
            path = DEST / name
            if path.exists() and path.read_bytes() != data:
                raise RuntimeError("Refusing to overwrite a different DLL: " + str(path))
        DEST.mkdir(parents=True, exist_ok=True)
        for name, data in payloads.items():
            path = DEST / name
            if not path.exists():
                path.write_bytes(data)
        manifest = {
            "package": PACKAGE,
            "package_version": VERSION,
            "package_url": URL,
            "package_sha512": SHA512,
            "redistributable_path": PREFIX,
            "license_url": "https://aka.ms/WinSDKLicenseURL",
            "deployment_reference": "https://learn.microsoft.com/en-us/cpp/windows/universal-crt-deployment",
            "architecture": "x64",
            "files": files,
        }
        manifest_path.write_text(json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print("Prepared and verified {} official DLLs in {}".format(len(files), DEST), flush=True)


if __name__ == "__main__":
    main()
