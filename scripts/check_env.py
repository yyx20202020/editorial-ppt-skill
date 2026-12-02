#!/usr/bin/env python3
"""
Cross-platform environment detector for editorial-ppt-skill.
Uses ONLY Python standard library so it runs anywhere (Windows / macOS / Linux / Cloud Sandboxes).
"""
import importlib.util
import json
import os
import platform
import shutil
import subprocess
import sys

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")


def run_cmd(cmd, timeout=8):
    try:
        res = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
        )
        return res.returncode, res.stdout.strip(), res.stderr.strip()
    except Exception as e:
        return -1, "", str(e)


def has_py_pkg(name):
    return importlib.util.find_spec(name) is not None


def detect_fonts():
    sys_name = platform.system()
    found = set()

    if sys_name == "Windows":
        ps = (
            '[System.Reflection.Assembly]::LoadWithPartialName("System.Drawing") | Out-Null; '
            '(New-Object System.Drawing.Text.InstalledFontCollection).Families | '
            'Select-Object -ExpandProperty Name'
        )
        shell = shutil.which("pwsh") or shutil.which("powershell")
        if shell:
            rc, out, _ = run_cmd([shell, "-NoProfile", "-Command", ps], timeout=10)
            if rc == 0:
                for line in out.splitlines():
                    if line.strip():
                        found.add(line.strip())
    elif sys_name == "Darwin":
        # macOS: check fc-list if present, else scan standard font folders
        if shutil.which("fc-list"):
            rc, out, _ = run_cmd(["fc-list", ":", "family"], timeout=8)
            if rc == 0:
                for line in out.splitlines():
                    for fam in line.split(","):
                        if fam.strip():
                            found.add(fam.strip())
        # macOS always ships PingFang SC, Songti SC, Helvetica Neue, Arial
        found.update(["PingFang SC", "Songti SC", "Hiragino Sans GB", "Helvetica Neue", "Arial"])
        for d in ["/Library/Fonts", os.path.expanduser("~/Library/Fonts")]:
            if os.path.isdir(d):
                for fn in os.listdir(d):
                    low = fn.lower()
                    if "notosanssc" in low or "notosanscjk" in low:
                        found.add("Noto Sans SC")
                    if "notoserifsc" in low or "notoserifcjk" in low:
                        found.add("Noto Serif SC")
                    if "montserrat" in low:
                        found.add("Montserrat")
                    if "inter" in low:
                        found.add("Inter")
    else:
        # Linux / Cloud Sandbox
        if shutil.which("fc-list"):
            rc, out, _ = run_cmd(["fc-list", ":", "family"], timeout=8)
            if rc == 0:
                for line in out.splitlines():
                    for fam in line.split(","):
                        if fam.strip():
                            found.add(fam.strip())

    def pick(candidates, fallback):
        lower_map = {f.lower(): f for f in found}
        for c in candidates:
            if c.lower() in lower_map:
                return lower_map[c.lower()]
            # substring match for CJK font variants (e.g. "Noto Sans CJK SC")
            for k, orig in lower_map.items():
                if c.lower() in k:
                    return orig
        return fallback

    sans = pick(
        [
            "Noto Sans SC",
            "Noto Sans CJK SC",
            "Source Han Sans SC",
            "MiSans",
            "HarmonyOS Sans SC",
            "PingFang SC",
            "Microsoft YaHei UI",
            "Microsoft YaHei",
            "微软雅黑",
            "WenQuanYi Micro Hei",
            "SimHei",
        ],
        "Microsoft YaHei UI" if sys_name == "Windows" else ("PingFang SC" if sys_name == "Darwin" else "DejaVu Sans"),
    )
    serif = pick(
        [
            "Noto Serif SC",
            "Noto Serif CJK SC",
            "Source Han Serif SC",
            "思源宋体",
            "Songti SC",
            "华文宋体",
            "STSong",
            "SimSun",
        ],
        sans,
    )
    num = pick(
        [
            "Montserrat",
            "Inter",
            "Roboto",
            "Bahnschrift",
            "Segoe UI",
            "Helvetica Neue",
            "Arial",
            "DejaVu Sans",
        ],
        "Arial",
    )

    return {
        "serif": serif,
        "sans": sans,
        "num": num,
        "total_detected": len(found),
    }


def detect_pptxgenjs():
    node = shutil.which("node")
    if not node:
        return {"available": False, "path": None}
    # Check local, cwd, or global npm root
    code = (
        "const paths=[process.cwd()+'/node_modules/pptxgenjs'];"
        "try{const cp=require('child_process');"
        "const root=cp.execSync('npm root -g',{encoding:'utf8',stdio:['ignore','pipe','ignore']}).trim();"
        "paths.push(root+'/pptxgenjs');}catch(e){}"
        "for(const p of paths){try{require.resolve(p);console.log(p);process.exit(0);}catch(e){}}"
        "try{console.log(require.resolve('pptxgenjs'));process.exit(0);}catch(e){process.exit(1);}"
    )
    rc, out, _ = run_cmd([node, "-e", code], timeout=8)
    if rc == 0 and out:
        return {"available": True, "path": out.splitlines()[0].strip()}
    return {"available": False, "path": None}


def detect_powerpoint_com():
    if platform.system() != "Windows":
        return False
    shell = shutil.which("pwsh") or shutil.which("powershell")
    if not shell:
        return False
    ps = "try { $p = New-Object -ComObject PowerPoint.Application; $p.Quit(); Write-Output 'OK' } catch { exit 1 }"
    rc, out, _ = run_cmd([shell, "-NoProfile", "-Command", ps], timeout=10)
    return rc == 0 and "OK" in out


def detect_soffice():
    for name in ["soffice", "libreoffice"]:
        p = shutil.which(name)
        if p:
            return p
    if platform.system() == "Windows":
        for cand in [
            r"C:\Program Files\LibreOffice\program\soffice.exe",
            r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        ]:
            if os.path.isfile(cand):
                return cand
    elif platform.system() == "Darwin":
        cand = "/Applications/LibreOffice.app/Contents/MacOS/soffice"
        if os.path.isfile(cand):
            return cand
    return None


def main():
    sys_name = platform.system()
    node_bin = shutil.which("node")
    pptxgen = detect_pptxgenjs()
    py_pptx = has_py_pkg("pptx")
    playwright_ok = has_py_pkg("playwright")
    matplotlib_ok = has_py_pkg("matplotlib")
    pil_ok = has_py_pkg("PIL")
    fitz_ok = has_py_pkg("fitz")
    ppt_com = detect_powerpoint_com()
    soffice = detect_soffice()
    pdftoppm = shutil.which("pdftoppm")
    fonts = detect_fonts()

    # Recommend best execution tiers
    if pptxgen["available"]:
        builder = "pptxgenjs (Node)"
    elif py_pptx:
        builder = "python-pptx (Python)"
    else:
        builder = "NEED_INSTALL (pip install python-pptx OR npm i -g pptxgenjs)"

    if playwright_ok:
        chart_engine = "playwright-html-svg-3x"
    elif matplotlib_ok:
        chart_engine = "matplotlib-300dpi"
    else:
        chart_engine = "native-vector-shapes"

    if ppt_com:
        preview_engine = "powerpoint-com (Windows native, highest fidelity)"
    elif soffice and (pdftoppm or fitz_ok):
        preview_engine = "libreoffice + " + ("pdftoppm" if pdftoppm else "pymupdf")
    else:
        preview_engine = "none (install LibreOffice + poppler for automated visual QA)"

    report = {
        "os": sys_name,
        "python": sys.version.split()[0],
        "node": bool(node_bin),
        "tools": {
            "pptxgenjs": pptxgen,
            "python_pptx": py_pptx,
            "playwright": playwright_ok,
            "matplotlib": matplotlib_ok,
            "pillow": pil_ok,
            "pymupdf": fitz_ok,
            "powerpoint_com": ppt_com,
            "libreoffice": soffice,
            "pdftoppm": pdftoppm,
        },
        "recommended_fonts": {
            "serif": fonts["serif"],
            "sans": fonts["sans"],
            "num": fonts["num"],
        },
        "recommended_pipeline": {
            "builder": builder,
            "chart_engine": chart_engine,
            "preview_engine": preview_engine,
        },
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
