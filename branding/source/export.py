"""Export Ubewise logo PNGs and brand PDFs from the SVG/HTML sources using headless Edge.

Run from anywhere:  python branding/source/export.py
"""
import os, pathlib, subprocess, tempfile, shutil

EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
BR = pathlib.Path(__file__).resolve().parent.parent  # branding/
JOBS = [  # (source, output, width, height)
    ("source/logo-full-color.html", "logo/ubewise-logo-color.png", 1200, 400),
    ("source/logo-full-white.html", "logo/ubewise-logo-on-purple.png", 1200, 400),
    ("logo/ubewise-icon-circle.svg", "logo/ubewise-avatar-1000.png", 1000, 1000),
    ("logo/ubewise-icon-square.svg", "logo/ubewise-app-icon-1024.png", 1024, 1024),
    ("logo/ube-buddy-mascot.svg", "logo/ube-buddy-mascot.png", 640, 600),
]

PDFS = [  # (source, output)
    ("source/ubewise-brand-guide.html", "ubewise-brand-guide.pdf"),
    ("source/logo-concepts.html", "ubewise-logo-concepts.pdf"),
    ("source/logo-concepts-v2.html", "ubewise-logo-concepts-v2.pdf"),
]


def edge(out, make_args, tries=2):
    """Render to a temp file, then swap it into place (works even if the old file is open)."""
    target = BR / out
    tmp = target.with_name(target.stem + ".tmp" + target.suffix)
    for attempt in range(tries):
        tmp.unlink(missing_ok=True)
        profile = tempfile.mkdtemp(prefix="edge-")
        try:
            subprocess.run([EDGE, "--headless=new", "--disable-gpu", f"--user-data-dir={profile}",
                            "--virtual-time-budget=6000", *make_args(tmp)],
                           capture_output=True, timeout=90)
        except subprocess.TimeoutExpired:
            pass
        finally:
            shutil.rmtree(profile, ignore_errors=True)
        if tmp.exists() and tmp.stat().st_size > 0:
            try:
                os.replace(tmp, target)
                print(out, "OK")
            except PermissionError:
                print(out, f"LOCKED: close it in your viewer; new version saved as {tmp.name}")
            return
    print(out, "FAILED")


for src, out, w, h in JOBS:
    edge(out, lambda t, s=src, w=w, h=h: ["--hide-scrollbars", "--default-background-color=00000000",
         f"--window-size={w},{h}", f"--screenshot={t}", (BR / s).as_uri()])

for src, out in PDFS:
    edge(out, lambda t, s=src: ["--no-pdf-header-footer", f"--print-to-pdf={t}", (BR / s).as_uri()])
