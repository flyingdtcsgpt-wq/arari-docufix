"""kordoc 엔진 실행 (Node.js)

배포판: <앱>/engine/node/node.exe + <앱>/engine/node_modules/kordoc/dist/cli.js
개발:   PATH 의 node + 저장소의 engine/node_modules/kordoc
"""
import json
import os
import shutil
import subprocess
import sys

_NO_WINDOW = 0x08000000 if sys.platform == "win32" else 0


def _base():
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


def node_exe():
    for p in (os.path.join(_base(), "engine", "node", "node.exe"),
              os.path.join(_base(), "engine", "node", "bin", "node"),
              os.environ.get("DOCUFIX_NODE", "")):
        if p and os.path.exists(p):
            return p
    return shutil.which("node")


def cli_js():
    for p in (os.environ.get("DOCUFIX_KORDOC", ""),
              os.path.join(_base(), "engine", "node_modules", "kordoc", "dist", "cli.js")):
        if p and os.path.exists(p):
            return p
    return None


class EngineError(RuntimeError):
    pass


def available():
    return bool(node_exe() and cli_js())


def run(args, cwd=None, timeout=600, ok_codes=(0,)):
    node, cli = node_exe(), cli_js()
    if not node or not cli:
        raise EngineError("문서 엔진(kordoc)을 찾을 수 없습니다")
    env = dict(os.environ, KORDOC_OFFLINE="1", NO_COLOR="1", FORCE_COLOR="0")
    r = subprocess.run([node, cli, *args], cwd=cwd, capture_output=True, timeout=timeout,
                       env=env, creationflags=_NO_WINDOW)
    out = r.stdout.decode("utf-8", "replace")
    err = r.stderr.decode("utf-8", "replace")
    if r.returncode not in ok_codes:
        msg = _error_message(out) or _error_message(err) or err.strip()[-800:] or f"종료 코드 {r.returncode}"
        raise EngineError(msg)
    return r.returncode, out, err


def _error_message(text):
    i = text.find("{")
    if i < 0:
        return None
    try:
        d = json.loads(text[i:])
        return d.get("error") if isinstance(d, dict) and not d.get("success", True) else None
    except Exception:
        return None


def _json_out(out):
    i = out.find("{")
    return json.loads(out[i:]) if i >= 0 else {}


# ---------------------------------------------------------------- 기능
def parse_json(path, workdir, password=None):
    """구조 데이터 (blocks·images·metadata …)"""
    out = os.path.join(workdir, "parsed.json")
    args = [path, "--format", "json", "-o", out, "--silent", "--no-ocr"]
    if password:
        args += ["--password", password]
    run(args, cwd=workdir)
    with open(out, encoding="utf-8") as f:
        return json.load(f)


def extract_edit_md(path, workdir, password=None):
    """서식 보존 편집용 Markdown (원본 표 구조 유지). 그림은 workdir/images/… 에 저장"""
    out = os.path.join(workdir, "edit.md")
    args = [path, "--keep-layout-tables", "--keep-empty-cols", "-o", out, "--silent", "--no-ocr"]
    if password:
        args += ["--password", password]
    run(args, cwd=workdir)
    with open(out, encoding="utf-8") as f:
        return f.read()


def to_markdown(path, workdir, html_tables=True):
    out = os.path.join(workdir, "view.md")
    args = [path, "-o", out, "--silent", "--no-ocr"] + (["--html-tables"] if html_tables else [])
    run(args, cwd=workdir)
    with open(out, encoding="utf-8") as f:
        return f.read()


def patch(original, edited_md_path, output, image_dir=None):
    """편집 Markdown 을 원본 HWP/HWPX 에 서식 그대로 반영 → 결과 dict
    (applied, skipped[], rewrite: 대체본 경로 또는 None)"""
    args = ["patch", original, edited_md_path, "-o", output, "--json", "--silent"]
    if image_dir:
        args += ["--image-dir", image_dir]
    code, out, _ = run(args, cwd=os.path.dirname(edited_md_path), ok_codes=(0, 2))
    res = _json_out(out)
    rw = os.path.splitext(output)[0] + ".rewrite.hwpx"
    res["rewrite"] = rw if code == 2 and os.path.exists(rw) else None
    res["exit"] = code
    return res


def render_svg(path, outdir, pages=None):
    """HWPX·HWP 쪽별 SVG → 파일 목록"""
    os.makedirs(outdir, exist_ok=True)
    args = ["render", path, "-d", outdir, "--silent"]
    if pages:
        args += ["--pages", pages]
    run(args, cwd=outdir)
    return sorted(os.path.join(outdir, f) for f in os.listdir(outdir) if f.endswith(".svg"))


def to_hwpx(path, output, engine="kordoc"):
    run(["to-hwpx", path, "-o", output, "--engine", engine, "--json"])
    return output


def any_to_hwpx(path, output, workdir):
    """PDF·DOCX 등 읽은 내용으로 HWPX"""
    run([path, "-o", output, "--silent", "--no-ocr"], cwd=workdir)
    return output


def generate(md_path, output, preset=None):
    args = ["generate", md_path, "-o", output, "--silent"]
    if preset:
        args += ["--preset", preset]
    run(args, cwd=os.path.dirname(md_path))
    return output


def compare(a, b):
    """두 문서 비교 → {stats, diffs}"""
    _, out, _ = run(["compare", a, b, "--json"], ok_codes=(0, 1))
    return _json_out(out)
