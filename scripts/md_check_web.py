"""
MD Check 网页版: 粘贴新 FPC (NI 模板格式) -> 选择 Type / PO -> MD Check -> MD Suggestion (NI)。
启动: 双击 run_md_check.bat (或 python scripts/md_check_web.py)，会自动打开浏览器。
"""
from __future__ import annotations

import csv
import io
import json
import os
import socket
import sys
import threading
import time
import webbrowser
from datetime import datetime
from pathlib import Path

import pandas as pd
from flask import Flask, jsonify, request, send_from_directory
from werkzeug.exceptions import HTTPException

import md_check as core

HOST, PORT = "127.0.0.1", 8765
app = Flask(__name__)


class MasterCache:
    """Keeps SKU Master in memory and reloads it when the file or the configured path changes."""

    def __init__(self):
        self.path: Path | None = None
        self.df: pd.DataFrame | None = None
        self.mtime: float | None = None
        self.loaded_at: str | None = None
        self.error: str | None = None
        self.loading = False
        self._lock = threading.Lock()

    def get(self) -> pd.DataFrame:
        with self._lock:
            path = core.master_path()
            if path != self.path:
                self.path, self.df, self.mtime = path, None, None
            if not path.is_file():
                self.error = f"找不到 SKU Master: {path}。请点右上角 ⚙ 设置，填写本机的 SKU Master 路径"
                raise FileNotFoundError(self.error)
            mtime = path.stat().st_mtime
            if self.df is None or mtime != self.mtime:
                self.loading = True
                try:
                    self.df = core.load_master(path)
                    self.mtime, self.error = mtime, None
                    self.loaded_at = datetime.now().strftime("%H:%M:%S")
                except PermissionError:
                    self.df, self.error = None, f"SKU Master 无法读取 (可能正在被同步或被独占打开): {path}"
                    raise PermissionError(self.error)
                except Exception as e:
                    self.df, self.error = None, f"SKU Master 读取失败: {e}"
                    raise
                finally:
                    self.loading = False
            return self.df

    def reset(self) -> None:
        with self._lock:
            self.path, self.df, self.mtime, self.error = None, None, None, None

    def status(self) -> dict:
        return {
            "path": str(core.master_path()),
            "exists": core.master_path().is_file(),
            "rows": None if self.df is None else len(self.df),
            "file_time": datetime.fromtimestamp(self.mtime).strftime("%Y-%m-%d %H:%M") if self.mtime else None,
            "loaded_at": self.loaded_at,
            "loading": self.loading,
            "error": self.error,
        }

    def warm_up(self) -> None:
        def run():
            try:
                self.get()
            except Exception:
                pass
        threading.Thread(target=run, daemon=True).start()


master = MasterCache()


def _body() -> dict:
    return request.get_json(silent=True) or {}


def _clean_path(p: str) -> Path:
    return Path(os.path.expandvars(str(p).strip().strip('"').strip("'"))).expanduser()


def _analyze(body: dict):
    """Parse pasted text, apply Type / PO chosen in the page (by row order), and run the full check."""
    ni, info = core.parse_pasted(body.get("text", ""))
    if ni.empty:
        raise ValueError("没有识别到任何数据行，请从 Excel 复制 NI 模板中的行后粘贴")
    for i, a in enumerate((body.get("assign") or [])[:len(ni)]):
        ni.at[i, "TYPE"] = core.normalize_type(a.get("type", ""))
        ni.at[i, "PO"] = str(a.get("po", "")).strip()
    return ni, info, core.analyze(ni, master.get(), core.load_attr_map())


@app.errorhandler(Exception)
def handle_error(e):
    if isinstance(e, HTTPException):
        return e
    return jsonify({"error": str(e)}), 400


@app.get("/")
def index():
    return send_from_directory(core.SCRIPT_DIR, "md_check_web.html")


GUIDE_PAGE = """<!DOCTYPE html><html lang="zh-CN"><head><meta charset="UTF-8"><title>MD Check 使用说明</title>
<style>body{font-family:"Segoe UI","Microsoft YaHei UI",sans-serif;max-width:900px;margin:0 auto;padding:30px 28px 80px;
color:#1f2937;line-height:1.7;font-size:14.5px}h1{font-size:24px}h2{margin-top:34px;border-bottom:1px solid #e5e7eb;padding-bottom:6px}
code{background:#f1f5f9;padding:1px 5px;border-radius:4px;font-family:Consolas,monospace;font-size:13px}
pre{background:#f8fafc;border:1px solid #e5e7eb;border-radius:8px;padding:12px;overflow:auto}pre code{background:none;padding:0}
table{border-collapse:collapse;margin:10px 0}th,td{border:1px solid #e5e7eb;padding:6px 10px;text-align:left;vertical-align:top}
th{background:#f8fafc}blockquote{margin:10px 0;padding:8px 14px;background:#fffbeb;border-left:4px solid #f59e0b;border-radius:4px}</style>
</head><body><div id="c"></div><script>
const md = __MD__;
const esc = s => s.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
const inl = s => esc(s).replace(/`([^`]+)`/g,"<code>$1</code>").replace(/\\*\\*([^*]+)\\*\\*/g,"<b>$1</b>")
  .replace(/!\\[([^\\]]*)\\]\\(([^)]+)\\)/g,'<a href="$2" target="_blank" title="点击在新窗口打开大图"><img src="$2" alt="$1" style="max-width:100%;border:1px solid #e5e7eb;border-radius:8px"></a>')
  .replace(/\\[([^\\]]+)\\]\\(([^)]+)\\)/g,'<a href="$2">$1</a>');
let h = "", L = md.split(/\\r?\\n/), i = 0;
while (i < L.length) {
  let l = L[i];
  if (/^```/.test(l)) { let b = []; i++; while (i < L.length && !/^```/.test(L[i])) b.push(esc(L[i++])); i++; h += "<pre><code>" + b.join("\\n") + "</code></pre>"; continue; }
  if (/^---+$/.test(l.trim())) { h += "<hr>"; i++; continue; }
  let m = l.match(/^(#{1,4}) (.*)/); if (m) { h += `<h${m[1].length}>${inl(m[2])}</h${m[1].length}>`; i++; continue; }
  if (/^\\|/.test(l)) { let rows = []; while (i < L.length && /^\\|/.test(L[i])) rows.push(L[i++]);
    rows = rows.filter(r => !/^\\|[\\s:|-]+\\|$/.test(r)).map(r => r.replace(/^\\||\\|$/g, "").split("|").map(c => inl(c.trim())));
    h += "<table><tr>" + rows[0].map(c => `<th>${c}</th>`).join("") + "</tr>" + rows.slice(1).map(r => "<tr>" + r.map(c => `<td>${c}</td>`).join("") + "</tr>").join("") + "</table>"; continue; }
  if (/^\\s*([-*]|\\d+\\.) /.test(l)) { let ol = /^\\s*\\d+\\./.test(l), it = [];
    while (i < L.length && /^\\s*([-*]|\\d+\\.) /.test(L[i])) it.push("<li>" + inl(L[i++].replace(/^\\s*([-*]|\\d+\\.) /, "")) + "</li>");
    h += (ol ? "<ol>" : "<ul>") + it.join("") + (ol ? "</ol>" : "</ul>"); continue; }
  if (/^> /.test(l)) { let b = []; while (i < L.length && /^> /.test(L[i])) b.push(inl(L[i++].slice(2))); h += "<blockquote>" + b.join("<br>") + "</blockquote>"; continue; }
  if (l.trim()) { let p = []; while (i < L.length && L[i].trim() && !/^(#|\\||```|> |\\s*([-*]|\\d+\\.) )/.test(L[i])) p.push(inl(L[i++])); h += "<p>" + p.join("<br>") + "</p>"; continue; }
  i++;
}
document.getElementById("c").innerHTML = h;
</script></body></html>"""


@app.get("/flowchart.svg")
def flowchart():
    return send_from_directory(core.DOCS_DIR, "flowchart.svg", mimetype="image/svg+xml")


@app.get("/guide")
def guide():
    guide_file = core.DOCS_DIR / "USER_GUIDE.md"
    text = guide_file.read_text(encoding="utf-8") if guide_file.is_file() else "# 找不到 USER_GUIDE.md"
    return GUIDE_PAGE.replace("__MD__", json.dumps(text, ensure_ascii=False).replace("</", "<\\/"))


@app.get("/api/status")
def status():
    out = core.output_dir()
    return jsonify({
        "master": master.status(),
        "output_dir": str(out), "output_exists": out.is_dir(),
        "default_master": str(core.DEFAULT_MASTER), "default_output": str(core.DEFAULT_OUTPUT),
        "config_file": str(core.CONFIG_FILE), "program_dir": str(core.PROGRAM_DIR),
        "attr_map": core.load_attr_map().to_dict("records"),
    })


@app.post("/api/settings")
def settings():
    body = _body()
    if body.get("master_path") is not None:
        if body["master_path"].strip():
            p = _clean_path(body["master_path"])
            if p.is_dir():
                raise ValueError(f"这是一个文件夹，请填写 SKU Master 文件的完整路径 (包含文件名 .xlsx): {p}")
            if not p.is_file():
                raise FileNotFoundError(f"文件不存在: {p}")
            core.save_config({"master": str(p)})
        else:
            core.save_config({"master": ""})
        master.reset()
        master.warm_up()
    if body.get("output_dir") is not None:
        p = _clean_path(body["output_dir"]) if body["output_dir"].strip() else core.DEFAULT_OUTPUT
        if p.suffix.lower() in (".xlsx", ".xls", ".xlsm"):
            raise ValueError("请填写文件夹路径，而不是文件路径")
        p.mkdir(parents=True, exist_ok=True)
        core.save_config({"output_dir": str(p) if body["output_dir"].strip() else ""})
    if body.get("attr_map_text") is not None:
        rows = [r for r in csv.reader(io.StringIO(body["attr_map_text"].strip()), delimiter="\t") if any(r)]
        if rows and rows[0][0].strip().lower() == "type":
            rows = rows[1:]
        df = pd.DataFrame([(r + ["", "", ""])[:3] for r in rows], columns=["Type", "Attribute", "Name in DSBP"])
        core.save_attr_map(df.apply(lambda s: s.str.strip()))
    if body.get("reload"):
        master.reset()
        master.warm_up()
    return status()


@app.post("/api/preview")
def preview():
    ni, info = core.parse_pasted(_body().get("text", ""))
    cols = ["TYPE", "PO", "FPC", "Description", "Brand", "Attribute1", "DFUKey", "GTIN IT", *core.ATTRS]
    return jsonify({"rows": ni[cols].to_dict("records"), **info})


def _records(df: pd.DataFrame) -> list[dict]:
    return df.astype(object).where(df.notna(), "").to_dict("records")


@app.post("/api/run")
def run():
    t0 = time.perf_counter()
    ni, info, a = _analyze(_body())
    rows = a["checks"]
    status_count = {s: sum(1 for r in rows if r["status"] == s) for s in ("PASS", "WARN", "FAIL")}
    return jsonify({
        "stats": {"total": len(rows), **status_count,
                  "changes": int((a["changes"]["Required"] == "Yes").sum()) if len(a["changes"]) else 0,
                  "combo_fix": sum(1 for r in rows if r["rec"] and r["rec"]["needed"]),
                  "suggestions": len(a["result"]), "seconds": round(time.perf_counter() - t0, 2)},
        "rows": rows,
        "changes": _records(a["changes"]), "change_columns": list(a["changes"].columns),
        "recommended": _records(a["recommended"]), "recommended_columns": list(a["recommended"].columns),
        "suggestions": _records(a["result"]), "suggestion_columns": list(a["result"].columns),
        "warnings": info["warnings"],
    })


@app.post("/api/export")
def export():
    body = _body()
    _, _, a = _analyze(body)
    folder = core.output_dir()
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / core.output_filename()
    core.write_output(a, path)
    if body.get("open_file"):
        os.startfile(path)
    return jsonify({"path": str(path), "folder": str(folder)})


@app.post("/api/open")
def open_path():
    """Open the output folder, or a file inside it, in Windows Explorer / Excel."""
    p = _clean_path(_body().get("path") or core.output_dir())
    out = core.output_dir().resolve()
    if p.resolve() != out and out not in p.resolve().parents:
        raise ValueError("只能打开输出文件夹中的文件")
    if not p.exists():
        raise FileNotFoundError(f"不存在: {p}")
    os.startfile(p)
    return jsonify({"ok": True})


def _port_in_use(port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        return s.connect_ex((HOST, port)) == 0


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    url = f"http://{HOST}:{PORT}"
    if _port_in_use(PORT):
        print(f"MD Check 已在运行，直接打开 {url}")
        webbrowser.open(url)
        return
    master.warm_up()
    print(f"MD Check 已启动: {url}")
    print("使用期间请保持此窗口打开；关闭此窗口即退出程序。")
    if "--no-browser" not in sys.argv:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    app.run(host=HOST, port=PORT, threaded=True)


if __name__ == "__main__":
    main()
