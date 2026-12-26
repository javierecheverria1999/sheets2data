"""Build the browser version of sheets2data: a folder of plain files that any web host can serve.

    python3 web/build.py            build into out/site
    python3 web/build.py --serve    build, then open it on this computer

The page is data/app.html, the same one the local app shows, with a first screen for choosing files added to it.
"""
import argparse
import base64
import hashlib
import io
import re
import sys
import tarfile
import urllib.request
import zipfile
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
REPO = "https://github.com/javierecheverria1999/sheets2data"
PYODIDE = "https://cdn.jsdelivr.net/pyodide/v314.0.8/full/"  # Python for the browser. The version is fixed
PYODIDE_BYTES = 12_262_519  # unpacked size of what that version downloads, for the progress bar

# Python packages that go in engine.zip. Their contents are checked against these hashes.
PYPI = "https://files.pythonhosted.org/packages/"
PACKAGES = [
    (PYPI + "c0/da/977ded879c29cbd04de313843e76868e6e13408a94ed6b987245dc7c8506/openpyxl-3.1.5-py2.py3-none-any.whl",
     "5282c12b107bffeef825f4617dc029afaf41d0ea60823bbb665ef3079dc79de2"),
    (PYPI + "c1/8b/5fe2cc11fee489817272089c4203e679c63b570a5aaeb18d852ae3cbba6a/et_xmlfile-2.0.0-py3-none-any.whl",
     "7a91720bc756843502c3b7504c77b8fe44217c85c537d85037f0f536151b2caa"),
    # rapidfuzz has no build for browsers. Its source includes a plain Python version of every function, which it
    # uses by itself when the fast one is missing. The scores are the same.
    (PYPI + "6a/17/033148c9d1e6564ddd13b942ede94ce389ec21c6034bfcdcc4589e6d3b81/rapidfuzz-4.0.1.tar.gz",
     "e8605966c19d216f498e28e8f52ff9f9446dfb2df75666869bf5a8140d50216a"),
]


def fetch(url, digest, cache):
    file = cache / url.rsplit("/", 1)[1]
    if not file.exists():
        with urllib.request.urlopen(url, timeout=60) as r:
            data = r.read()
        cache.mkdir(parents=True, exist_ok=True)
        file.write_bytes(data)
    data = file.read_bytes()
    if hashlib.sha256(data).hexdigest() != digest:
        file.unlink()
        raise SystemExit(f"{file.name} is not the expected file. Nothing was built")
    return file.name, data


def contents(name, data):
    """{path: bytes} of the Python files and licences in a wheel or source package."""
    if name.endswith(".whl"):
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            return {n: z.read(n) for n in z.namelist() if n.endswith(".py") or ".dist-info/" in n}
    out = {}
    with tarfile.open(fileobj=io.BytesIO(data)) as t:
        for m in t.getmembers():
            path = m.name.split("/", 1)[-1]
            if m.isfile() and path.startswith("src/") and path.endswith(".py") and "__pyinstaller" not in path:
                out[path[4:]] = t.extractfile(m).read()
            elif path == "LICENSE":
                out[name.split("-")[0] + "/LICENSE"] = t.extractfile(m).read()
    return out


def pack(files):
    """A zip that is the same every time for the same contents."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name in sorted(files):
            info = zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(info, files[name])
    return buf.getvalue()


def engine(cache):
    files = {f"sheets2data/{p.relative_to(ROOT / 'src/sheets2data').as_posix()}": p.read_bytes()
             for p in (ROOT / "src/sheets2data").rglob("*") if p.suffix in {".py", ".json"}}
    for url, digest in PACKAGES:
        files.update(contents(*fetch(url, digest, cache)))
    return pack(files)


def page(versions):
    """app.html with the first screen added, and a security policy that lets it contact this site and Pyodide's address only."""
    start = (HERE / "start.html").read_text("utf-8")
    for k, v in {"REPO": REPO, "PYODIDE_BYTES": str(PYODIDE_BYTES), "PYODIDE": PYODIDE, **versions}.items():
        start = start.replace("{{" + k + "}}", v)
    html = (ROOT / "src/sheets2data/data/app.html").read_text("utf-8")
    for mark, name in (("<!-- web: head -->", "head"), ("<!-- web: body -->", "body")):
        if html.count(mark) != 1:
            raise SystemExit(f"app.html should contain {mark} once")
        part = re.search(rf"<!-- {name} -->\n(.*?)<!-- end {name} -->", start, re.S)[1]
        html = html.replace(mark, part)
    scripts = [base64.b64encode(hashlib.sha256(s.encode()).digest()).decode() for s in re.findall(r"<script>(.*?)</script>", html, re.S)]
    policy = ("default-src 'none'; script-src " + " ".join(f"'sha256-{s}'" for s in scripts) + f" 'wasm-unsafe-eval' {PYODIDE}; "
              f"worker-src blob:; connect-src 'self' {PYODIDE}; style-src 'unsafe-inline'; img-src data:; base-uri 'none'; form-action 'none'")
    return html.replace("{{POLICY}}", policy)


def build(out, cache=ROOT / "out/cache"):
    out.mkdir(parents=True, exist_ok=True)
    files = {"engine.zip": engine(cache), "worker.js": (HERE / "worker.js").read_bytes(),
             "example.zip": pack({p.name: p.read_bytes() for p in (ROOT / "demo/company").glob("*.xlsx")})}
    # The address changes with the contents, so a browser never mixes an old engine with a new page.
    versions = {name.split(".")[0].upper(): f"{name}?v={hashlib.sha256(data).hexdigest()[:12]}" for name, data in files.items()}
    files["index.html"] = page({**versions, "ENGINE_BYTES": str(len(files["engine.zip"]))}).encode()
    for name, data in files.items():
        (out / name).write_bytes(data)
        print(f"{len(data):>9,}  {out / name}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--out", type=Path, default=ROOT / "out/site")
    ap.add_argument("--serve", action="store_true")
    ap.add_argument("--port", type=int, default=8000)
    a = ap.parse_args()
    build(a.out)
    if a.serve:
        server = ThreadingHTTPServer(("127.0.0.1", a.port), partial(SimpleHTTPRequestHandler, directory=str(a.out)))
        print(f"\nOpen http://localhost:{a.port} (Ctrl+C to stop)")
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            sys.exit()
