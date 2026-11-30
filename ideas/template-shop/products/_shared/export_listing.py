"""Export each <section class="slide" id="..."> in a listing.html to its own PNG.

python export_listing.py <path/to/listing.html> <out_dir>
Uses headless Edge; each slide is shown alone via a URL hash, sized to its own dimensions.
"""
import sys, re, pathlib, subprocess, tempfile, shutil

EDGE = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
html = pathlib.Path(sys.argv[1]).resolve()
out = pathlib.Path(sys.argv[2]).resolve()
out.mkdir(parents=True, exist_ok=True)
src = html.read_text(encoding="utf-8")
slides = re.findall(r'<section class="slide( sq)?[^"]*" id="([^"]+)"', src)

# A tiny wrapper page per slide: loads listing.html in an iframe-free way by injecting CSS that hides other slides.
for sq, sid in slides:
    w, h = (600, 600) if sq else (1280, 720)
    page = src.replace("</style>", f"""
  body{{background:transparent;margin:0}}
  .slide{{display:none;margin:0}}
  [id="{sid}"]{{display:block}}
</style>""", 1)
    tmp_html = html.with_name(f".render-{sid}.html")
    tmp_html.write_text(page, encoding="utf-8")
    target = out / f"{sid}.png"
    for attempt in range(3):
        target.unlink(missing_ok=True)
        profile = tempfile.mkdtemp(prefix="edge-")
        try:
            subprocess.run([EDGE, "--headless=new", "--disable-gpu", f"--user-data-dir={profile}", "--hide-scrollbars",
                            "--virtual-time-budget=6000", f"--window-size={w},{h}", f"--screenshot={target}",
                            tmp_html.as_uri()], capture_output=True, timeout=60)
        except subprocess.TimeoutExpired:
            subprocess.run(["taskkill", "/F", "/T", "/FI", f"COMMANDLINE eq *{profile}*"], capture_output=True)
        finally:
            shutil.rmtree(profile, ignore_errors=True)
        if target.exists():
            break
    print(target.name, "OK" if target.exists() else "FAILED")
    tmp_html.unlink(missing_ok=True)
