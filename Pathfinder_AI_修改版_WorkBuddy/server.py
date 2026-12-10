#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pathfinder AI — 简历解析本地服务（第三版 · Windows / macOS 通用）

· 仅监听回环地址 127.0.0.1（8765 起被占用自动顺延至 8768），不做任何外发
· 提取引擎：pypdf（PDF）、python-docx（DOCX 正文与表格）、UTF-8 TXT（兼容 BOM）
  三种必需格式在未安装 Word / LibreOffice 的环境即可解析；
  旧 .doc 为可选支持：macOS 检测到 textutil 时自动转换，否则提示另存 .docx 或手填
· 文件在系统临时目录中处理，请求结束后立即删除
· 日志只记录方法、路径与字节数，不输出文件名、简历正文或成绩
· 限制：10 MB、白名单格式（pdf/doc/docx/txt）、子进程 30 秒超时
· 同时托管脚本所在目录的 index.html：从任何工作目录启动都按脚本位置找文件；
  浏览器打开打印的网址即为同源使用，file:// 直接打开页面也可以调用（已允许 CORS）

运行：python3 server.py（依赖见 requirements.txt：pip install -r requirements.txt）
"""

import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

HOST = "127.0.0.1"
PORT = 8765
MAX_SIZE = 10 * 1024 * 1024          # 10 MB
ALLOWED_EXT = {".pdf", ".doc", ".docx", ".txt"}
SUBPROCESS_TIMEOUT = 30              # 秒
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def log(msg):
    # 只记录方法、路径与字节数，不输出文件名、正文或成绩
    print(msg, flush=True)


def fail(code_zh, code_en, status=400):
    return status, {"error": {"zh": code_zh, "en": code_en}}


# ---------------- 文本提取（Windows / macOS 通用） ----------------

def extract_txt(path):
    try:
        with open(path, "rb") as f:
            raw = f.read()
    except OSError:
        return None, fail("文件读取失败，请重试", "Failed to read the file, please retry")
    if not raw.strip():
        return None, fail("文件内容为空", "The file is empty")
    try:
        return raw.decode("utf-8-sig"), None   # 兼容 UTF-8 BOM
    except UnicodeDecodeError:
        return None, fail("TXT 需为 UTF-8 编码，当前文件无法按 UTF-8 解码；请转码后重试或手填",
                          "TXT must be UTF-8 encoded; re-encode the file or fill the form manually")


def extract_pdf(path):
    try:
        from pypdf import PdfReader
    except ImportError:
        return None, fail("服务器缺少 pypdf 依赖，请运行 pip install -r requirements.txt",
                          "Server missing pypdf; run pip install -r requirements.txt")
    try:
        reader = PdfReader(path)
        if getattr(reader, "is_encrypted", False):
            try:
                if reader.decrypt("") == 0:   # 空口令解不开 → 视为加密
                    return None, fail("该 PDF 已加密，请先解除密码保护",
                                     "This PDF is password-protected; remove encryption first")
            except Exception:
                return None, fail("该 PDF 已加密，请先解除密码保护",
                                  "This PDF is password-protected; remove encryption first")
        pages = [p.extract_text() or "" for p in reader.pages]
    except Exception:
        return None, fail("无法打开该 PDF（文件损坏或不是有效 PDF）",
                          "Cannot open this PDF (corrupted or not a valid PDF)")
    text = "\n".join(pages).strip()
    if not text:
        return None, fail("该 PDF 未包含可提取文本（可能是纯扫描件）。请手填或使用含文字的 PDF",
                          "No extractable text in this PDF (likely a pure scan). Fill manually or use a text PDF")
    return text, None


def extract_docx(path):
    try:
        import docx  # python-docx
    except ImportError:
        return None, fail("服务器缺少 python-docx 依赖，请运行 pip install -r requirements.txt",
                          "Server missing python-docx; run pip install -r requirements.txt")
    try:
        d = docx.Document(path)
    except Exception:
        return None, fail("无法读取该 DOCX（可能已损坏）",
                          "Cannot read this DOCX (it may be corrupted)")
    parts = [p.text for p in d.paragraphs]
    for table in d.tables:                     # 读取表格正文
        for row in table.rows:
            parts.append("  ".join(c.text.strip() for c in row.cells if c.text.strip()))
    text = "\n".join(x for x in parts if x and x.strip()).strip()
    if not text:
        return None, fail("文档中没有可提取的文本", "No extractable text in the document")
    return text, None


def extract_doc(path):
    """旧 .doc：可选支持。macOS 检测到 textutil 则本机转换；否则提示另存 .docx 或手填。"""
    if sys.platform == "darwin" and shutil.which("textutil"):
        try:
            out = subprocess.run(["textutil", "-convert", "txt", "-stdout", path],
                                 capture_output=True, timeout=SUBPROCESS_TIMEOUT)
        except subprocess.TimeoutExpired:
            return None, fail(".doc 转换超时，请另存为 .docx 或手填",
                              ".doc conversion timed out; re-save as .docx or fill manually")
        text = out.stdout.decode("utf-8", errors="replace").strip()
        if out.returncode != 0 or not text:
            return None, fail("无法读取该 .doc（可能已损坏）。请另存为 .docx 后重试",
                              "Cannot read this .doc (it may be corrupted). Re-save as .docx and retry")
        return text, None
    return None, fail(
        "当前系统没有可用的 .doc 转换工具（macOS 自带 textutil；Windows 需安装 Word/LibreOffice 后手动另存为 .docx）。"
        "请将文件另存为 .docx 或 TXT 再上传，或直接在表单手填",
        "No .doc converter on this system (macOS ships textutil; on Windows re-save via Word/LibreOffice). "
        "Re-save the file as .docx or TXT, or fill the form manually")


def extract_file(path, ext):
    if ext == ".txt":
        return extract_txt(path)
    if ext == ".docx":
        return extract_docx(path)
    if ext == ".doc":
        return extract_doc(path)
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
    # 部分 PDF 生成器（如浏览器"打印为 PDF"）会把常用汉字写成 CJK 兼容表意文字 /
    # 部首补充区字符（例：⼤ → 大、⾦ → 金），导致字段正则匹配不到。
    # NFKC 归一化统一映射回标准汉字，同时兼容全角数字、连字（ﬁ → fi）等。
    text = unicodedata.normalize("NFKC", text)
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
        # 只去掉边界两侧的换行，不能用 strip(b"\r\n")：
        # 那会把空文件的空 body 一起剥掉，导致误报「未找到上传的文件字段」
        if part.startswith(b"\r\n"):
            part = part[2:]
        if part.endswith(b"\r\n"):
            part = part[:-2]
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
                "暂不支持该格式。本服务支持含文本的 PDF、DOCX、UTF-8 TXT（.doc 为可选支持）",
                "Unsupported format. Supported: text-based PDF, DOCX, UTF-8 TXT (.doc is optional)"))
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
            log(f"POST /api/parse-resume 200  ext={ext} bytes={len(data)} fields={list(fields)}")
            return self._send_json(200, {
                "fileName": filename,
                "text": text[:20000],
                "fields": fields,
                "highlights": highlights,
            })
        except Exception as exc:  # 兜底：不泄漏正文
            log(f"POST /api/parse-resume 500  ext={os.path.splitext(filename)[1].lower()} err={type(exc).__name__}")
            return self._send_json(*fail("解析服务内部错误，请重试或手填", "Internal parsing error; retry or fill manually", 500))
        finally:
            shutil.rmtree(tmpdir, ignore_errors=True)

    def log_message(self, fmt, *args):
        log("%s - %s" % (self.address_string(), fmt % args))


def main():
    srv = None
    for port in range(PORT, PORT + 4):  # 8765–8768（与前端探测范围一致）
        try:
            srv = ThreadingHTTPServer((HOST, port), Handler)
            break
        except OSError:
            print(f"端口 {port} 被占用，尝试下一个…", flush=True)
    if srv is None:
        print("8765–8768 端口均被占用，退出。", flush=True)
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
