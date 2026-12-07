# -*- coding: utf-8 -*-
"""
本地服务：标准库 http.server 实现，零第三方依赖。
- 访问控制：演示账号登录后签发会话 Cookie（仅用于作品演示，非生产级鉴权）
- 数据接口：/api/* 返回巡检结果 JSON，前端为单文件 HTML
- 一键启动：python run.py serve  → 自动打开浏览器 http://127.0.0.1:8765
作者标识：学号 ________ / 姓名 ________
"""
import json
import mimetypes
import os
import secrets
import time
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from . import catalog, config, ledger, model

SESSIONS = {}          # token -> {user, expire}
HITS = {"v1": None, "v2": None, "rec": None, "diff": None}
LOGIN_LOG = []         # 登录审计（演示用，内存保留最近 50 条）


def _cached(key, fn):
    if HITS[key] is None:
        HITS[key] = fn()
    return HITS[key]


def payload(version="v1"):
    r = _cached(version, lambda: model.run(version))
    sc = r["scores"]
    return {
        "meta": r["meta"],
        "summary": {
            "tables": len(r["overview"]), "rows": sum(x["rows"] for x in r["overview"]),
            "fields": len(r["dictionary"]), "rules": r["meta"]["rule_count"],
            "overall": sc["overall"], "dim_score": sc["dim_score"],
            "weights": sc["weights"], "by_table": sc["by_table"],
            "cross_table": sc["cross_table"], "defects": r["defects"],
        },
        "overview": r["overview"], "nulls": r["nulls"], "enums": r["enums"],
        "date_formats": r["date_formats"], "referential": r["referential"],
        "amount": r["amount"], "cost": r["cost"], "dates": r["dates"],
        "channel_map": r["channel_map"],
        "rules": [{k: v for k, v in x.items() if k not in ("_row_refs", "evidence")}
                  | {"evidence": x["evidence"][:8]} for x in r["rules"]],
        "sensitivity": r["sensitivity"], "lineage": r["lineage"], "dictionary": r["dictionary"],
    }


class Handler(BaseHTTPRequestHandler):
    server_version = "DataAssetInspector/1.2"
    sys_version = ""

    # ---------- 工具 ----------
    def _send(self, code, body=b"", ctype="application/json; charset=utf-8", extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if body:
            self.wfile.write(body)

    def _json(self, obj, code=200, extra=None):
        self._send(code, json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8"),
                   "application/json; charset=utf-8", extra)

    def _cookie_token(self):
        raw = self.headers.get("Cookie") or ""
        for part in raw.split(";"):
            if "=" in part:
                k, v = part.strip().split("=", 1)
                if k == "dq_session":
                    return v
        return None

    def _user(self):
        t = self._cookie_token()
        s = SESSIONS.get(t)
        if s and s["expire"] > time.time():
            return s["user"]
        return None

    def log_message(self, fmt, *args):      # 静默访问日志，避免刷屏
        pass

    # ---------- 路由 ----------
    def do_GET(self):
        u = urlparse(self.path)
        path, qs = u.path, parse_qs(u.query)
        if path in ("/", "/index.html"):
            return self._page()
        if path.startswith("/static/"):
            return self._static(path[len("/static/"):])
        if path == "/api/health":
            return self._json({"ok": True, "time": datetime.now().isoformat(timespec="seconds")})
        if path == "/api/session":
            usr = self._user()
            return self._json({"logged_in": bool(usr), "user": usr, "demo": True})
        if path.startswith("/api/"):
            if not self._user():
                return self._json({"error": "未登录或会话已过期"}, 401)
            return self._api(path, qs)
        return self._send(404, b"Not Found", "text/plain; charset=utf-8")

    def do_POST(self):
        u = urlparse(self.path)
        if u.path == "/api/login":
            try:
                ln = int(self.headers.get("Content-Length") or 0)
                body = json.loads(self.rfile.read(ln) or b"{}")
            except Exception:
                return self._json({"error": "请求体不是合法 JSON"}, 400)
            user = (body.get("username") or "").strip()
            pwd = body.get("password") or ""
            if config.DEMO_USERS.get(user) == pwd:
                token = secrets.token_urlsafe(24)
                SESSIONS[token] = {"user": user, "expire": time.time() + config.SESSION_TTL}
                LOGIN_LOG.append({"user": user, "at": datetime.now().isoformat(timespec="seconds")})
                del LOGIN_LOG[:-50]
                return self._json({"ok": True, "user": user},
                                  extra={"Set-Cookie": f"dq_session={token}; Path=/; HttpOnly; SameSite=Lax; Max-Age={config.SESSION_TTL}"})
            return self._json({"error": "账号或密码不正确"}, 401)
        if u.path == "/api/logout":
            t = self._cookie_token()
            SESSIONS.pop(t, None)
            return self._json({"ok": True}, extra={"Set-Cookie": "dq_session=; Path=/; Max-Age=0"})
        return self._send(404, b"Not Found", "text/plain; charset=utf-8")

    # ---------- 具体接口 ----------
    def _api(self, path, qs):
        ver = (qs.get("version", ["v1"])[0] or "v1").lower()
        ver = "v2" if ver == "v2" else "v1"
        if path == "/api/overview":
            return self._json(payload(ver))
        if path == "/api/catalog":
            d = _cached(ver, lambda: model.run(ver))
            q = qs.get("q", [""])[0]
            ctx = model.build_ctx(ver)
            return self._json({"q": q, "result": catalog.search(q, ctx.tables, ver),
                               "summary": catalog.summary(ctx.tables, ver)})
        if path == "/api/rules":
            d = _cached(ver, lambda: model.run(ver))
            dim = qs.get("dim", [""])[0]
            rs = [x for x in d["rules"] if (not dim or x["dimension"] == dim)]
            return self._json({"rules": [{k: v for k, v in x.items() if k != "_row_refs"} for x in rs],
                               "dimensions": [x[0] for x in config.DIMENSIONS]})
        if path == "/api/evidence":
            d = _cached(ver, lambda: model.run(ver))
            rid = qs.get("rule", [""])[0]
            limit = int(qs.get("limit", ["50"])[0] or 50)
            for x in d["rules"]:
                if x["id"] == rid:
                    return self._json({"rule": {k: v for k, v in x.items() if k not in ("_row_refs", "evidence")},
                                       "total": x["hits"], "evidence": x["evidence"][:limit]})
            return self._json({"error": "规则不存在"}, 404)
        if path == "/api/reconcile":
            return self._json(_cached("rec", ledger.reconcile))
        if path == "/api/sensitivity":
            d = _cached(ver, lambda: model.run(ver))
            return self._json({"base": d["scores"]["overall"], "rows": d["sensitivity"],
                               "weights": d["scores"]["weights"]})
        if path == "/api/diff":
            return self._json(_cached("diff", model.diff_v1_v2))
        if path == "/api/dictionary":
            d = _cached(ver, lambda: model.run(ver))
            q = qs.get("q", [""])[0].strip().lower()
            rows = [r for r in d["dictionary"] if not q or q in " ".join(r).lower()]
            return self._json({"columns": ["表名", "字段名", "中文名称", "业务含义", "数据类型",
                                           "取值/单位", "是否必填", "来源系统"],
                               "rows": rows, "total": len(d["dictionary"])})
        if path == "/api/export":
            return self._export(qs.get("name", [""])[0])
        return self._json({"error": "接口不存在"}, 404)

    def _export(self, name):
        """按需导出 CSV（从内存结果生成，避免再跑一遍）。"""
        import csv, io
        buf = io.StringIO()
        w = csv.writer(buf)
        if name == "rules":
            r = _cached("v1", lambda: model.run("v1"))
            w.writerow(["规则编号", "维度", "规则名称", "适用表", "判定条件", "严重级别", "命中行数", "适用行数", "通过率%", "得分"])
            for x in r["rules"]:
                w.writerow([x["id"], x["dimension"], x["name"], x["table"], x["condition"],
                            x["severity"], x["hits"], x["base"], round(x["pass"] * 100, 2), x["score"]])
        elif name == "ledger":
            rows = ledger.build_ledger()
            w.writerow(list(rows[0].keys()))
            for r in rows:
                w.writerow(list(r.values()))
        elif name == "dictionary":
            r = _cached("v2", lambda: model.run("v2"))
            w.writerow(["表名", "字段名", "中文名称", "业务含义", "数据类型", "取值/单位", "是否必填", "来源系统"])
            for row in r["dictionary"]:
                w.writerow(row)
        else:
            return self._json({"error": "未知导出项"}, 400)
        data = ("\ufeff" + buf.getvalue()).encode("utf-8")
        fn = f"{name}.csv"
        self._send(200, data, "text/csv; charset=utf-8",
                   {"Content-Disposition": f'attachment; filename="{fn}"'})

    # ---------- 静态资源 ----------
    def _page(self):
        p = config.WEB_DIR / "index.html"
        if not p.exists():
            return self._send(500, "缺少 web/index.html".encode(), "text/plain; charset=utf-8")
        self._send(200, p.read_bytes(), "text/html; charset=utf-8")

    def _static(self, rel):
        rel = rel.split("?")[0]
        p = (config.WEB_DIR / rel).resolve()
        if not str(p).startswith(str(config.WEB_DIR.resolve())) or not p.exists():
            return self._send(404, b"Not Found", "text/plain; charset=utf-8")
        ctype = mimetypes.guess_type(str(p))[0] or "application/octet-stream"
        if ctype.startswith("text/") or ctype in ("application/javascript",):
            ctype += "; charset=utf-8"
        self._send(200, p.read_bytes(), ctype)


def serve(host="127.0.0.1", port=8765, open_browser=True):
    srv = ThreadingHTTPServer((host, port), Handler)
    url = f"http://{host}:{port}/"
    print(f"[数据资产巡检] 服务已启动: {url}")
    print("[数据资产巡检] 演示账号 admin / Dy2026#demo   （教师入口 teacher / 同密码）")
    print("[数据资产巡检] Ctrl+C 停止")
    if open_browser:
        import threading, webbrowser
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n[数据资产巡检] 已停止")
    finally:
        srv.server_close()


if __name__ == "__main__":
    serve()
