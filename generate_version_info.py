#!/usr/bin/env python
"""Generate a Windows VERSIONINFO resource for the current TimeServerTester release."""
from __future__ import annotations
import ast
from pathlib import Path
ROOT = Path(__file__).resolve().parent
SOURCE = ROOT / "TimeServerTester.py"
OUTPUT = ROOT / "version_info.txt"
REPOSITORY = "https://github.com/MojtabaFaal/TimeServerTester"
COMPANY = "Mojtaba Faal"
PRODUCT = "TimeServerTester"
tree = ast.parse(SOURCE.read_text(encoding="utf-8"), filename=str(SOURCE))
version = None
for node in tree.body:
    if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id == "APP_VERSION" for t in node.targets):
        version = ast.literal_eval(node.value)
        break
if not isinstance(version, str) or not version.strip():
    raise SystemExit("Could not read APP_VERSION from TimeServerTester.py")
parts = version.split(".")
if len(parts) > 4 or any(not p.isdigit() for p in parts):
    raise SystemExit(f"APP_VERSION must contain 1-4 numeric components: {version!r}")
numeric = tuple(int(p) for p in parts) + (0,) * (4-len(parts))
if any(p > 65535 for p in numeric):
    raise SystemExit("Each numeric file-version component must be <= 65535")
exe_name = f"TimeServerTester_{version}.exe"
comments = ("Windows Internet Time (NTP) server tester and synchronization utility. "
 "Tests public NTP servers, measures response time, displays Stratum and country, "
 "supports manual and scheduled Windows time synchronization, Internet connectivity "
 "diagnostics, Persian and English interfaces, and GitHub release update notifications. "
 f"Developer: {COMPANY}. Source code and releases: {REPOSITORY}")
def q(value): return repr(value)
resource = f"""VSVersionInfo(
  ffi=FixedFileInfo(filevers={numeric}, prodvers={numeric}, mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),
  kids=[
    StringFileInfo([StringTable("040904B0", [
      StringStruct("CompanyName", {q(COMPANY)}),
      StringStruct("FileDescription", {q("TimeServerTester - Internet Time Server Tester")}),
      StringStruct("FileVersion", {q(version)}),
      StringStruct("InternalName", {q(PRODUCT)}),
      StringStruct("LegalCopyright", {q("Copyright (C) 2026 Mojtaba Faal. All rights reserved.")}),
      StringStruct("OriginalFilename", {q(exe_name)}),
      StringStruct("ProductName", {q(PRODUCT)}),
      StringStruct("ProductVersion", {q(version)}),
      StringStruct("Comments", {q(comments)}),
      StringStruct("LegalTrademarks", {q("")}),
      StringStruct("PrivateBuild", {q("")}),
      StringStruct("SpecialBuild", {q("Stable release")})
    ])]),
    VarFileInfo([VarStruct("Translation", [1033, 1200])])
  ]
)
"""
OUTPUT.write_text(resource, encoding="utf-8")
print(f"Generated {OUTPUT.name} for {PRODUCT} {version} ({exe_name})")
