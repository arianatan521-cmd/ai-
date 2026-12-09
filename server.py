#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pathfinder AI — 简历解析本地服务（修改Prompt 学业画像 §5）

· 仅监听回环地址 127.0.0.1:8765，不做任何外发
· 提取引擎：macOS PDFKit（PDF，经 JXA 调用）、textutil（DOC/DOCX）、直接读取（UTF-8 TXT）
· 文件在系统临时目录中处理，请求结束后立即删除；日志不输出文件内容
· 限制：10 MB、白名单格式（pdf/doc/docx/txt）、单请求 30 秒超时
· 同时托管同目录 index.html：浏览器打开 http://127.0.0.1:8765 即为同源使用；
  file:// 直接打开页面也可以调用（已允许 CORS）

运行：python3 server.py
"""

import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HOST = "127.0.0.1"
PORT = 8765
MAX_SIZE = 10 * 1024 * 1024          # 10 MB
ALLOWED_EXT = {".pdf", ".doc", ".docx", ".txt"}
SUBPROCESS_TIMEOUT = 30              # 秒
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

JXA_PDF_TEXT = '''
ObjC.import("Quartz");
function run(argv) {
  var path = argv[0];
  var url = $.NSURL.fileURLWithPath(path);
  var doc = $.PDFDocument.alloc.initWithURL(url);
  if (doc.isNil()) return "___NO_DOC___";
  try {
    if (doc.isLocked && doc.isLocked()) return "___LOCKED___";
  } catch (e) { /* 老系统无 isLocked 时忽略 */ }
  var s = doc.string;
  if (!s || (s.isNil && s.isNil())) return "___NO_TEXT___";
  var out = ObjC.unwrap(s);
  if (!out || !out.trim()) return "___NO_TEXT___";
  return out;
}
'''


def log(msg):
    # 只记录方法、路径与文件名，绝不输出请求体或文件内容
    print(msg, flush=True)


def fail(code_zh, code_en, status=400):
    return status, {"error": {"zh": code_zh, "en": code_en}}


# ---------------- 文本提取 ----------------

def extract_txt(path):
    try:
        with open(path, "rb") as f:
            raw = f.read()
    except OSError:
        return None, fail("文件读取失败，请重试", "Failed to read the file, please retry")
    if not raw.strip():
        return None, fail("文件内容为空", "The file is empty")
    try:
        return raw.decode("utf-8"), None
    except UnicodeDecodeError:
        return None, fail("TXT 需为 UTF-8 编码，当前文件无法按 UTF-8 解码；请转码后重试或手填",
                          "TXT must be UTF-8 encoded; re-encode the file or fill the form manually")


def extract_textutil(path):
    try:
        out = subprocess.run(
            ["textutil", "-convert", "txt", "-stdout", path],
            capture_output=True, timeout=SUBPROCESS_TIMEOUT,
        )
    except subprocess.TimeoutExpired:
        return None, fail("文档转换超时，请重试或手填", "Document conversion timed out; retry or fill manually")
    text = out.stdout.decode("utf-8", errors="replace").strip()
    if out.returncode != 0:
        return None, fail("无法读取该文档（可能已损坏或为旧版加密格式）",
                          "Cannot read the document (it may be corrupted or an encrypted legacy format)")
    if not text:
        return None, fail("文档中没有可提取的文本", "No extractable text in the document")
    return text, None


def extract_pdf(path):
    try:
        out = subprocess.run(
            ["osascript", "-l", "JavaScript", "-e", JXA_PDF_TEXT, path],
            capture_output=True, timeout=SUBPROCESS_TIMEOUT,
        )
    except subprocess.TimeoutExpired:
        return None, fail("PDF 解析超时，请重试或手填", "PDF parsing timed out; retry or fill manually")
    text = out.stdout.decode("utf-8", errors="replace").strip()
    marker = None
    for m in ("___NO_DOC___", "___LOCKED___", "___NO_TEXT___"):
        if text.startswith(m):
            marker = m
            break
    if marker == "___NO_DOC___":
        return None, fail("无法打开该 PDF（文件损坏或不是有效 PDF）",
                          "Cannot open this PDF (corrupted or not a valid PDF)")
    if marker == "___LOCKED___":
        return None, fail("该 PDF 已加密，请先解除密码保护", "This PDF is password-protected; remove encryption first")
    if marker in ("___NO_TEXT___", ""):
        return None, fail("该 PDF 未包含可提取文本（可能是纯扫描件）。请手填或使用含文字的 PDF",
                          "No extractable text in this PDF (likely a pure scan). Fill manually or use a text PDF")
    return text, None


def extract_file(path, ext):
    if ext == ".txt":
        return extract_txt(path)
    if ext in (".doc", ".docx"):
        return extract_textutil(path)
    if ext == ".pdf":
        return extract_pdf(path)
    return None, fail("暂不支持该格式", "Unsupported format")


# ---------------- 字段规则匹配（中英文常见字段） ----------------

MONTH_RE = r"(20\d{2})\s*[./\-年]\s*(\d{1,2})\s*月?"


def to_month(y, m):
    try:
        y, m = int(y), int(m)
        if 2000 <= y <= 2040 and 1 <= m <= 12:
            return f"{y:04d}-{m:02d}"
    except ValueError:
        pass
    return None


def match_fields(text):
    fields, highlights = {}, []
    snippet = lambda m: text[max(0, m.start() - 24):m.end() + 24].replace("\n", " ").strip()

    def put(key, value, m):
        if value and key not in fields:
            fields[key] = {"value": value, "snippet": snippet(m)}

    # 学校：包含高校关键词的靠前行（取第一处）
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    school_pat = re.compile(r"(大学|学院|University|College|Institute|School of|Polytechnic)", re.I)
    exclude = re.compile(r"(学院奖|奖学金|商学院奖|College of Arts|成绩单|Transcript)", )
    for i, l in enumerate(lines[:12]):
        if school_pat.search(l) and not exclude.search(l):
            val = re.sub(r"^(curriculum vitae|resume|简历|个人简历)[:：\s]*", "", l, flags=re.I).strip()
            if val and len(val) <= 60:
                put("school", val, re.search(re.escape(val[:8]), text) or re.match(r".", text))
                break

    # 专业
    m = re.search(r"(?:专业|Major)[:：\s]*([\u4e00-\u9fa5A-Za-z][\u4e00-\u9fa5A-Za-z &·]+)", text, re.I)
    if m:
        put("major", m.group(1).strip()[:30], m)
    else:
        m = re.search(r"\b(B\.?S\.?|B\.?A\.?|Bachelor)[^\n]{0,60}?(in|of)\s+([A-Z][A-Za-z &]+)", text)
        if m:
            put("major", m.group(3).strip()[:30], m)

    # 年级
    m = re.search(r"(大一|大二|大三|大四|Freshman|Sophomore|Junior|Senior|Year\s*[1-5])", text, re.I)
    if m:
        put("year", m.group(1), m)

    # 预计毕业时间 → YYYY-MM
    m = re.search(r"(?:预计毕业|Expected\s*Graduation|Expected)[^0-9]{0,16}" + MONTH_RE, text, re.I)
    if not m:
        m = re.search(r"(?:毕业|Graduation)[^0-9]{0,12}" + MONTH_RE, text, re.I)
    if m:
        v = to_month(m.group(1), m.group(2))
        if v:
            put("grad", v, m)

    # GPA（数值 + 可选满分制）
    m = re.search(r"GPA[:：\s]*([0-4]\.\d{1,2})(?:\s*/\s*(4\.0|4\.3|5\.0|100))?", text, re.I)
    if m:
        put("gpa", m.group(1), m)
        if m.group(2):
            put("scale", m.group(2), m)

    # IELTS 总分（6.0–9.0 或整数）
    m = re.search(r"IELTS[:：\s]*([6-9](?:\.5|\.0)?)(?![\d])", text, re.I)
    if m:
        put("ielts", m.group(1), m)

    # TOEFL 总分
    m = re.search(r"TOEFL[:：\s]*(\d{2,3})(?![\d])", text, re.I)
    if m and 60 <= int(m.group(1)) <= 120:
        put("toefl", m.group(1), m)

    # GRE 总分（260–340）
    m = re.search(r"GRE[:：\s]*(3[0-2]\d|2[6-9]\d)(?![\d])", text, re.I)
    if m:
        put("gre", m.group(1), m)

    # 经历摘录（实习/项目/研究相关行，最多 5 条）
    hl_pat = re.compile(r"(实习|项目|研究|论文|竞赛|intern|research|project|thesis|competition)", re.I)
    for l in lines:
        if len(highlights) >= 5:
            break
        if hl_pat.search(l) and 8 < len(l) < 90:
            highlights.append(l)

    return fields, highlights


# ---------------- multipart 解析 ----------------

def parse_multipart(body, content_type):
    m = re.search(r'boundary="?([^";]+)"?', content_type)
    if not m:
        return None, fail("请求格式错误（缺少 multipart boundary）", "Bad request (missing multipart boundary)")
    boundary = ("--" + m.group(1)).encode()
    parts = body.split(boundary)
    for part in parts[1:-1]:
        part = part.strip(b"\r\n")
        if not part or part == b"--":
            continue
        head_sep = part.find(b"\r\n\r\n")
        if head_sep == -1:
            continue
        head, data = part[:head_sep], part[head_sep + 4:]
        name_m = re.search(rb'filename="([^"]+)"', head)
        if name_m:
            filename = name_m.group(1).decode("utf-8", errors="replace")
            return filename, data, None  # 第一个带 filename 的字段即文件
    return None, None, fail("未找到上传的文件字段（字段名应为 file）", "No file field found (expected field name: file)")


# ---------------- HTTP Handler ----------------

class Handler(BaseHTTPRequestHandler):
    server_version = "PathfinderResumeParser/1.0"

    def _cors(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def _send_json(self, status, obj):
        payload = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(payload)))
        self._cors()
        self.end_headers()
        self.wfile.write(payload)

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.end_headers()

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            try:
                with open(os.path.join(BASE_DIR, "index.html"), "rb") as f:
                    data = f.read()
            except OSError:
                return self._send_json(500, {"error": {"zh": "index.html 不存在", "en": "index.html not found"}})
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)
            return
        if self.path == "/health":
            return self._send_json(200, {"ok": True, "service": "resume-parser"})
        self._send_json(404, {"error": {"zh": "接口不存在", "en": "Not found"}})

    def do_POST(self):
        if self.path != "/api/parse-resume":
            return self._send_json(404, {"error": {"zh": "接口不存在", "en": "Not found"}})
        try:
            length = int(self.headers.get("Content-Length") or 0)
        except ValueError:
            length = 0
        if length <= 0:
            return self._send_json(*fail("请求体为空", "Empty request body"))
        if length > MAX_SIZE:
            return self._send_json(*fail("文件超过 10 MB 上限", "File exceeds the 10 MB limit", 413))
        body = self.rfile.read(length)
        ctype = self.headers.get("Content-Type", "")
        parsed = parse_multipart(body, ctype)
        if len(parsed) == 2:
            return self._send_json(*parsed[1])
        filename, data, err = parsed
        if err:
            return self._send_json(*err)
        ext = os.path.splitext(filename)[1].lower()
        if ext not in ALLOWED_EXT:
            return self._send_json(*fail(
                "暂不支持该格式。首版支持含文本的 PDF、DOC、DOCX 与 UTF-8 TXT",
                "Unsupported format. Supported: text-based PDF, DOC, DOCX, UTF-8 TXT"))
        if not data.strip():
            return self._send_json(*fail("文件内容为空，请重新选择有效文件", "The file is empty — choose a valid file"))

        tmpdir = tempfile.mkdtemp(prefix="pf-resume-")
        try:
            tmppath = os.path.join(tmpdir, "upload" + ext)
            with open(tmppath, "wb") as f:
                f.write(data)
            text, err = extract_file(tmppath, ext)
            if err:
                return self._send_json(*err)
            fields, highlights = match_fields(text)
            log(f"POST /api/parse-resume 200  file={filename} ext={ext} bytes={len(data)} fields={list(fields)}")
            return self._send_json(200, {
                "fileName": filename,
                "text": text[:20000],
                "fields": fields,
                "highlights": highlights,
            })
        except Exception as exc:  # 兜底：不泄漏正文
            log(f"POST /api/parse-resume 500  file={filename} err={type(exc).__name__}")
            return self._send_json(*fail("解析服务内部错误，请重试或手填", "Internal parsing error; retry or fill manually", 500))
        finally:
            shutil.rmtree(tmpdir, ignore_errors=True)

    def log_message(self, fmt, *args):
        log("%s - %s" % (self.address_string(), fmt % args))


def main():
    srv = None
    for port in range(PORT, PORT + 6):  # 8765 被占用时自动顺延到 8770
        try:
            srv = ThreadingHTTPServer((HOST, port), Handler)
            break
        except OSError:
            print(f"端口 {port} 被占用，尝试下一个…", flush=True)
    if srv is None:
        print("8765–8770 端口均被占用，退出。", flush=True)
        sys.exit(1)
    print(f"Pathfinder AI 简历解析服务已启动：http://{HOST}:{srv.server_address[1]}")
    print("仅监听本机回环地址；上传文件在临时目录处理并在请求结束后删除。Ctrl+C 退出。", flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止。")
        srv.server_close()


if __name__ == "__main__":
    main()
