#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Chạy tự động bộ câu hỏi TRỰC TIẾP trên nền tảng Agent Hải Phòng (qua VPN, API /api/v1/external).

Mỗi câu hỏi:
  1. POST {base}/threads                     -> lấy thread_id mới (mỗi câu 1 thread riêng)
  2. POST {base}/threads/{id}/runs/stream    -> gửi câu hỏi cho agent router, đọc SSE đến event "end"
  3. Ghi Excel (lưu sau mỗi câu) + log JSONL từng câu

Lấy được từ luồng SSE: câu trả lời, workflow router gọi + yêu cầu router chuyển cho workflow,
SQL sinh ra, kết quả SQL (số dòng), từng bước workflow kèm thời gian, model + token từng lần gọi LLM,
thời gian ra token trả lời đầu tiên, lỗi công cụ/SQL.

File đầu vào / thư mục / sheet Tóm tắt / chạy tiếp: giống run_hp_agent.py.
  dau_vao/   file câu hỏi        ket_qua/   Ket_qua_<file>_<môi trường>_<agent>_<ddmmyyyy>.xlsx
  logs/      log_...jsonl        .env       HP_NT_API_KEY=...  (KHÔNG gửi/commit file này)

Cần bật VPN (FortiClient) trước khi chạy.
Chạy:
  python code/run_hp_nentang.py --sheet "Giai phong mat bang" --limit 3
  python code/run_hp_nentang.py --sheet all
  python code/run_hp_nentang.py --tom-tat
  python code/run_hp_nentang.py --sheet all --chi-hoi-lai   (chỉ chạy lượt 2 cho câu đã chạy mà agent hỏi lại)
"""
import argparse
import ast
import json
import os
import re
import socket
import statistics
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from urllib.parse import urlparse

import requests

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(SCRIPT_DIR)   # thư mục gốc dự án (chứa dau_vao/, ket_qua/, logs/, .env)

# =====================================================================
#                         CẤU HÌNH (sửa ở đây)
# =====================================================================
# ---- File ----
INPUT_FILE = "Bo_cau_hoi_HaiPhong.xlsx"   # tên file trong dau_vao/ (hoặc đường dẫn đầy đủ); --file để đổi
SHEET = ""                     # "" = hỏi khi chạy; "all" = mọi sheet; hoặc tên sheet. --sheet để đổi
QUESTION_COL = "Câu hỏi"
STT_COL = "STT"
ENV_NAME = "NENTANG"           # dùng đặt tên file kết quả/log
INPUT_DIR = os.path.join(ROOT_DIR, "dau_vao")
OUTPUT_DIR = os.path.join(ROOT_DIR, "ket_qua")
LOG_DIR = os.path.join(ROOT_DIR, "logs")
ENV_FILE = os.path.join(ROOT_DIR, ".env")

# ---- API nền tảng (khóa lấy từ .env: HP_NT_API_KEY; đổi địa chỉ bằng HP_NT_BASE_URL) ----
DEFAULT_BASE_URL = "http://10.33.1.95:30001/api/v1/external"
DEFAULT_KEY_HEADER = "X-API-Key"     # tên header chứa khóa (đổi bằng HP_NT_KEY_HEADER nếu dev dùng header khác)
AGENT_NAME = "hpg-data-router-agent" # agent_name + assistant_id. --agent để đổi
THINKING_ENABLED = True
IS_PLAN_MODE = True
SUBAGENT_ENABLED = True
THREAD_BODY = {}
# Bỏ "values" (mỗi event chứa lại toàn bộ hội thoại, ~1MB/câu, không cần cho kết quả)
STREAM_MODE = ["messages", "updates", "custom"]
SQL_TOOL_PATTERN = r"query-database|query_database|dynamic.query|execute_sql|run_sql"  # tên công cụ chạy SQL

# ---- Chạy ----
MAX_WORKERS = 3                # số luồng chạy song song (--luong)
DELAY_BETWEEN_QUESTIONS = 5.0  # giây nghỉ sau mỗi câu, trong từng luồng
RATE_LIMIT_PER_MIN = 0         # >0: giãn cách chung mọi luồng để không quá N câu/phút; 0 = không giới hạn (--gioi-han)
TEST_LIMIT = 0                 # >0: chỉ chạy N câu chưa có kết quả (mỗi sheet). --limit để đổi
START_FROM = 1                 # bắt đầu từ dòng câu hỏi thứ mấy trong sheet. --start để đổi
RERUN_ALL = False              # True: chạy lại cả câu đã có kết quả. --rerun để bật

# ---- Thử lại / Timeout ----
MAX_RETRIES = 5                # số lần thử lại khi lỗi mạng / lỗi máy chủ / công cụ lỗi hạ tầng
RETRY_BACKOFF_SECONDS = 5      # chờ trước lần thử lại (tăng dần 5s, 10s, 15s)
MAX_RATE_LIMIT_WAITS = 10      # số lần tối đa chờ vì 429 cho 1 câu (không tính vào MAX_RETRIES)
CONNECT_TIMEOUT_SECONDS = 60
READ_TIMEOUT_SECONDS = 180     # tối đa bao lâu không nhận được byte nào (kể cả ": ping")
TOTAL_TIMEOUT_SECONDS = 600    # tối đa cho 1 câu
MAX_QUESTION_LENGTH = 4000

# Công cụ trả lỗi hạ tầng dù status vẫn success -> thử lại câu đó (tính vào MAX_RETRIES)
RETRY_ON_TOOL_ERROR = True
TOOL_ERROR_PATTERN = r"Connection error|Error calling|Traceback|timed out|ConnectTimeout|Internal Server Error"

# ---- Canh mạng / VPN ----
# Gặp lỗi kết nối -> thử mở kết nối tới máy chủ; không được = coi như VPN rớt:
# mọi luồng TẠM DỪNG, in cảnh báo + kêu bíp, tự kiểm tra lại mỗi NET_CHECK_SECONDS giây,
# VPN lên lại thì chạy tiếp (câu bị rớt mạng được gửi lại, KHÔNG tính vào số lần thử).
NET_CHECK_SECONDS = 10
NET_REMIND_SECONDS = 60        # nhắc lại cảnh báo mỗi N giây khi VPN vẫn chưa lên
NET_BEEP = True

# ---- Câu agent hỏi lại (đã chốt với dev) ----
# Agent trả lời bằng câu hỏi lại (không chạy SQL) -> tự gửi thêm 1 tin vào CÙNG thread rồi lấy kết quả lượt 2.
# Kết quả lượt 2 ghi vào các cột "... lượt 2" trên cùng dòng câu hỏi gốc. Tối đa 1 lượt bổ sung.
FOLLOWUP_ENABLED = True
FOLLOWUP_TEXT = ("Với mỗi điểm bạn vừa hỏi, bạn chọn phương án đầu tiên mà bạn đã đề xuất (nếu không có thì chọn "
                 "phương án mặc định hợp lý nhất: kỳ dữ liệu mới nhất, toàn thành phố, tất cả dự án/chỉ tiêu liên quan) "
                 "và trả lời luôn, ghi rõ giả định đã dùng.")
ASK_BACK_PATTERN = (r"bạn (muốn|cần|có thể cho|vui lòng|có đồng ý|đang hướng)|vui lòng (cho biết|cung cấp|xác nhận)|"
                    r"cần (làm rõ|xác định rõ)|xin (làm rõ|xác nhận)|bạn có đồng ý")

# Log: "gon" = bỏ token stream (messages chunk + custom workflow_token), vẫn đủ updates/bước/SQL (~vài trăm KB/câu)
#      "day-du" = lưu mọi event (~5–7MB/câu!)   "" = không lưu event
LOG_EVENTS = "gon"
EXCEL_CELL_LIMIT = 32000
SUMMARY_SHEET = "Tóm tắt"
# =====================================================================

RETRIABLE_HTTP_STATUS = {409, 500, 502, 503, 504}
STOP_HTTP_STATUS = {401: "sai/thiếu API key", 403: "không có quyền"}
ILLEGAL_XLSX = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
TOOL_ERROR_RE = re.compile(TOOL_ERROR_PATTERN, re.IGNORECASE)
SQL_TOOL_RE = re.compile(SQL_TOOL_PATTERN, re.IGNORECASE)
ASK_BACK_RE = re.compile(ASK_BACK_PATTERN, re.IGNORECASE)
NODE_LABELS = [("transform", "Chuẩn hóa yêu cầu"), ("extract", "Sinh SQL"), ("condition", "Kiểm tra điều kiện"),
               ("node_format", "Soạn câu trả lời"), ("format", "Soạn câu trả lời")]

API_KEY = ""
KEY_HEADER = DEFAULT_KEY_HEADER
BASE_URL = ""


class StopAll(Exception):
    """Lỗi phải dừng toàn bộ (401/403)."""


class RetriableError(Exception):
    pass


class RateLimited(Exception):
    def __init__(self, wait, msg):
        super().__init__(msg)
        self.wait = wait


# ---------------- Cấu hình từ .env ----------------
def load_env(path):
    if not os.path.exists(path):
        return
    with open(path, encoding="utf-8-sig") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            os.environ.setdefault(k.strip(), v.strip().strip('"').strip("'"))


def setup_api():
    global API_KEY, BASE_URL, KEY_HEADER
    load_env(ENV_FILE)
    API_KEY = os.getenv("HP_NT_API_KEY", "").strip()
    KEY_HEADER = os.getenv("HP_NT_KEY_HEADER", "").strip() or DEFAULT_KEY_HEADER
    BASE_URL = (os.getenv("HP_NT_BASE_URL", "").strip() or DEFAULT_BASE_URL).rstrip("/")
    if not API_KEY:
        sys.exit(f"Thiếu khóa: thêm dòng HP_NT_API_KEY=... vào {ENV_FILE}")


# ---------------- Tiện ích ----------------
def clean_cell(v):
    if not isinstance(v, str):
        return v
    return ILLEGAL_XLSX.sub("", v)[:EXCEL_CELL_LIMIT]


def to_num(v):
    try:
        return float(v) if v not in (None, "") else None
    except (TypeError, ValueError):
        return None


def percentile(ds, p):
    """Phân vị p (0–100), nội suy tuyến tính như Excel PERCENTILE.INC. ds đã sắp xếp tăng dần."""
    k = (len(ds) - 1) * p / 100
    f = int(k)
    c = min(f + 1, len(ds) - 1)
    return ds[f] + (ds[c] - ds[f]) * (k - f)




def to_text(content):
    """content có thể là chuỗi hoặc list block [{type:text,text:...}]."""
    if isinstance(content, str):
        return content
    if isinstance(content, list):
        return "".join((b.get("text", "") or "") if isinstance(b, dict) else str(b) for b in content)
    return ""


def tool_label(name):
    if re.search(r"example", name, re.I):
        return "Tìm câu mẫu"
    if re.search(r"schema", name, re.I):
        return "Tìm bảng dữ liệu"
    return name


def parse_md_result(text):
    """Kết quả SQL dạng markdown của subagent: trả [(id, status, row_count)] cho từng câu lệnh."""
    out = []
    parts = re.split(r"^## `results\[\d+\]`", text, flags=re.M)
    for part in parts[1:]:
        m_id = re.search(r'id:\s*"([^"]*)"', part)
        m_st = re.search(r'status:\s*"([^"]*)"', part)
        m_rc = re.search(r"### row_count\s+(\d+)", part)
        out.append((m_id.group(1) if m_id else "", m_st.group(1) if m_st else "",
                    int(m_rc.group(1)) if m_rc else None))
    return out


def node_label(node):
    for key, label in NODE_LABELS:
        if node.startswith(key):
            return label
    return node


# ---------------- API ----------------
def headers(accept="application/json"):
    return {"Accept": accept, "Content-Type": "application/json", KEY_HEADER: API_KEY}


def error_message(resp):
    try:
        j = resp.json()
        return str(j.get("detail") or j.get("error") or j)[:300], j
    except ValueError:
        return resp.text[:300], {}


def check_status(resp, what):
    code = resp.status_code
    if code < 400:
        return
    msg, j = error_message(resp)
    text = f"{what}: HTTP {code} {msg}"
    if code in STOP_HTTP_STATUS:
        raise StopAll(f"{text} ({STOP_HTTP_STATUS[code]})")
    if code == 429:
        wait = to_num(resp.headers.get("Retry-After")) or 60
        raise RateLimited(wait + 1, text)
    if code in RETRIABLE_HTTP_STATUS:
        raise RetriableError(text)
    raise RuntimeError(text)  # 404, 422...: không thử lại


def create_thread(session):
    r = session.post(f"{BASE_URL}/threads", headers=headers(), json=THREAD_BODY,
                     timeout=(CONNECT_TIMEOUT_SECONDS, 60))
    check_status(r, "Tạo thread")
    return r.json()["thread_id"]


def build_payload(question):
    return {
        "input": {"messages": [{"role": "user", "content": question}]},  # cũng dùng cho tin bổ sung lượt 2
        "config": {"configurable": {
            "agent_name": AGENT_NAME,
            "thinking_enabled": THINKING_ENABLED,
            "is_plan_mode": IS_PLAN_MODE,
            "subagent_enabled": SUBAGENT_ENABLED,
        }},
        "stream_mode": STREAM_MODE,
        "stream_subgraphs": True,
        "assistant_id": AGENT_NAME,
    }


def iter_lines_fast(resp):
    """Đọc theo gói ngay khi máy chủ gửi tới (chunk_size=None), tự tách dòng.
    Nhanh hơn nhiều so với chunk_size=1 với luồng ~7MB/câu mà vẫn đo đúng thời gian."""
    buf = b""
    for chunk in resp.iter_content(chunk_size=None):
        if not chunk:
            continue
        buf += chunk
        if b"\n" not in chunk:
            continue
        *lines, buf = buf.split(b"\n")
        for ln in lines:
            yield ln.rstrip(b"\r").decode("utf-8", errors="replace")
    if buf:
        yield buf.rstrip(b"\r").decode("utf-8", errors="replace")


def iter_sse(resp):
    """Tách luồng SSE thành (event, data_str); bỏ qua dòng ": ping"."""
    event, data_lines = None, []
    for line in iter_lines_fast(resp):
        if line == "":
            if event is not None or data_lines:
                yield event, "\n".join(data_lines)
            event, data_lines = None, []
            continue
        if line.startswith(":"):
            continue
        if line.startswith("event:"):
            event = line[6:].strip()
        elif line.startswith("data:"):
            data_lines.append(line[5:].lstrip())
    if event is not None or data_lines:
        yield event, "\n".join(data_lines)


def keep_in_log(event, data_str):
    if not LOG_EVENTS:
        return False
    if LOG_EVENTS == "day-du":
        return True
    base = (event or "").split("|")[0]
    if base == "values":
        return False
    if base == "messages":
        # chỉ giữ kết quả công cụ (subagent trả kết quả SQL qua đây), bỏ token
        return '"tool_call_id"' in data_str and '"type": "tool"' in data_str
    if base == "custom":
        # giữ mốc bắt đầu bước + bắt đầu/kết thúc/lỗi workflow; bỏ token và bản lặp của updates
        head = data_str[:60]
        if '"workflow_token"' in head or '"workflow_node_complete"' in head:
            return False
        if '"task_running"' in head and '"node_start"' not in data_str[:400]:
            return False
    return True


def parse_obj(s):
    if isinstance(s, (dict, list)):
        return s
    if not isinstance(s, str):
        return None
    for loader in (json.loads, ast.literal_eval):
        try:
            return loader(s)
        except Exception:  # noqa: BLE001
            continue
    return None


# ---------------- Theo dõi 1 lượt trả lời ----------------
class RunTracker:
    """Đọc SSE của agent router + workflow (messages / updates / custom)."""

    def __init__(self, t0):
        self.t0 = t0
        self.first_event_t = None
        self.first_token_t = None
        self.end_t = None
        self.run_id = ""
        self.title = ""
        self.answer = ""
        self.fallback_answer = ""
        self.progress = []          # (giây, text)
        self.llm = {}               # message id -> {model, node, total, input, output}
        self.llm_order = []
        self.workflows = []         # (tên workflow, prompt router chuyển xuống)
        self.tool_calls = []        # {name, args}
        self.seen_calls = set()
        self.seen_results = set()
        self.started_nodes = set()
        self.done_nodes = set()
        self.sqls = []
        self.sql_outputs = []
        self.row_counts = []
        self.errors = []
        self.tool_error = False
        self.got_end = False
        self.msg_first_text_t = {}  # id message -> lúc ra chữ đầu tiên
        self.answer_ids = set()     # id các message là câu trả lời cuối (router/subagent)
        self.notes = []             # nhận xét trung gian của agent (vd tự phát hiện SQL sai, lọc lại)

    def el(self, t):
        return round(t - self.t0, 2)

    def log(self, t, text):
        self.progress.append((self.el(t), text))

    # ---- LLM: gộp theo id message, lấy model từ metadata ----
    def _llm(self, mid, model=None, node=None, usage=None):
        if not mid:
            return
        rec = self.llm.get(mid) or {"model": None, "node": None, "total": 0, "input": 0, "output": 0}
        rec["model"] = rec["model"] or model
        rec["node"] = rec["node"] or node
        if usage:
            for k, uk in (("total", "total_tokens"), ("input", "input_tokens"), ("output", "output_tokens")):
                rec[k] = max(rec[k], usage.get(uk, 0) or 0)
        if mid not in self.llm and (rec["model"] or rec["total"]):
            self.llm_order.append(mid)
        if mid in self.llm or rec["model"] or rec["total"]:
            self.llm[mid] = rec

    def _tool_call(self, tc, t):
        tcid, name, args = tc.get("id"), tc.get("name"), tc.get("args") or {}
        if not name or (tcid and tcid in self.seen_calls):
            return
        if tcid:
            self.seen_calls.add(tcid)
        self.tool_calls.append({"name": name, "args": args})
        if name == "run_workflow":
            self.workflows.append((args.get("workflow_name", ""), args.get("prompt", "")))
            self.log(t, f"Router gọi workflow {args.get('workflow_name', '')}")
        elif name == "task":
            sub = args.get("subagent_type", "") or "?"
            self.workflows.append((f"subagent:{sub}", args.get("prompt", "")))
            self.log(t, f"Router giao cho subagent {sub}")
        elif SQL_TOOL_RE.search(name):
            stmts = [args["sql"]] if args.get("sql") else [
                (f"-- {st.get('id')}\n" if st.get("id") else "") + str(st.get("sql", ""))
                for st in (args.get("statements") or []) if isinstance(st, dict) and st.get("sql")]
            if not stmts:
                return
            self.sqls.append("\n\n".join(str(x).strip() for x in stmts))
            n = len(self.sqls)
            self.log(t, "Chạy SQL" + (f" (lần {n})" if n > 1 else "") + (f", {len(stmts)} câu lệnh" if len(stmts) > 1 else ""))
        else:
            self.log(t, f"Gọi công cụ: {tool_label(name)}")

    def _tool_result(self, tcid, name, result, error, status, t):
        key = tcid or f"{name}:{len(self.seen_results)}"
        if key in self.seen_results:
            return
        self.seen_results.add(key)
        text = result if isinstance(result, str) else json.dumps(result, ensure_ascii=False)
        bad = bool(error) or status == "error"
        if TOOL_ERROR_RE.search((text or "")[:500]):
            bad = True
            self.tool_error = True
        obj = parse_obj(text)
        if not isinstance(obj, dict) and SQL_TOOL_RE.search(name or "") and "## `results[" in (text or ""):
            res = parse_md_result(text)
            rcs = [rc for _, _, rc in res]
            self.row_counts.append(rcs[0] if len(rcs) == 1 else "+".join(str(x) for x in rcs))
            self.sql_outputs.append(re.sub(r'^- request_id:.*\n', "", text, flags=re.M).strip())
            bad_ids = [i for i, st, _ in res if st.lower() not in ("ok", "success")]
            if bad_ids or re.search(r'^- status:\s*"error"', text, re.M):
                bad = True
            self.log(t, "SQL lỗi" if bad else f"SQL trả {self.row_counts[-1]} dòng")
        elif isinstance(obj, dict) and SQL_TOOL_RE.search(name or ""):
            rows = obj.get("rows")
            rc = obj.get("row_count", len(rows) if isinstance(rows, list) else None)
            self.row_counts.append(rc)
            self.sql_outputs.append(json.dumps(rows if rows is not None else obj, ensure_ascii=False))
            if str(obj.get("status", "ok")).lower() not in ("ok", "success"):
                bad = True
            self.log(t, f"SQL trả {rc} dòng" if not bad else "SQL lỗi")
        if bad:
            self.errors.append(f"{name}: {str(error or text)[:300]}")
            if not SQL_TOOL_RE.search(name or ""):
                self.log(t, f"Công cụ lỗi: {name}")

    # ---- xử lý 1 event ----
    def handle(self, event, data_str, t):
        if self.first_event_t is None:
            self.first_event_t = t
        base = (event or "").split("|")[0]
        if base == "end":
            self.got_end = True
            self.end_t = t
            return
        if base == "error":
            self.errors.append(f"Agent lỗi: {data_str[:500]}")
            self.log(t, f"Lỗi: {data_str[:150]}")
            return
        if base not in ("metadata", "messages", "updates", "custom"):
            return
        try:
            data = json.loads(data_str)
        except ValueError:
            return
        if base == "metadata" and isinstance(data, dict):
            self.run_id = data.get("run_id", "")
        elif base == "messages":
            self._on_messages(data, t)
        elif base == "updates":
            self._on_updates(data, t)
        else:
            self._on_custom(data, t)

    def _on_messages(self, data, t):
        if not isinstance(data, list) or not data or not isinstance(data[0], dict):
            return
        chunk = data[0]
        meta = data[1] if len(data) > 1 and isinstance(data[1], dict) else {}
        node = meta.get("langgraph_node") or ""
        if chunk.get("type") in ("tool", "ToolMessage"):
            name = chunk.get("name") or ""
            if name not in ("task", "run_workflow"):   # kết quả công cụ của subagent / workflow
                self._tool_result(chunk.get("tool_call_id"), name, to_text(chunk.get("content")),
                                  None, chunk.get("status"), t)
            return
        if chunk.get("type") not in ("AIMessageChunk", "ai", "AIMessage"):
            return
        ns = meta.get("checkpoint_ns") or ""
        label = "subagent" if node == "model" and ns.startswith("tools:") else ("router" if node == "model" else node)
        self._llm(chunk.get("id"), meta.get("ls_model_name") or (chunk.get("response_metadata") or {}).get("model_name"),
                  label, chunk.get("usage_metadata"))
        if to_text(chunk.get("content")).strip() and chunk.get("id") and chunk["id"] not in self.msg_first_text_t:
            self.msg_first_text_t[chunk["id"]] = t
        # token đầu tiên của CÂU TRẢ LỜI ở workflow (bỏ token SQL ở bước extract)
        if (self.first_token_t is None and chunk.get("type") == "AIMessageChunk"
                and to_text(chunk.get("content")).strip() and "format" in node):
            self.first_token_t = t
            self.log(t, "Bắt đầu ra chữ câu trả lời")

    def _on_updates(self, data, t):
        if not isinstance(data, dict):
            return
        for node, val in data.items():
            if not isinstance(val, dict):
                continue
            if node.startswith("TitleMiddleware") and val.get("title"):
                self.title = val["title"]
                continue
            if "Middleware" in node:
                continue
            for tc in val.get("tool_calls") or []:
                if isinstance(tc, dict):
                    self._tool_call(tc, t)
            for tr in val.get("tool_results") or []:
                if isinstance(tr, dict) and tr.get("tool_name") and not str(tr.get("tool_name")).startswith("transform"):
                    self._tool_result(tr.get("tool_call_id"), tr.get("tool_name"), tr.get("result"),
                                      tr.get("error"), None, t)
            for m in val.get("messages") or []:
                if not isinstance(m, dict):
                    continue
                mtype = m.get("type")
                if mtype in ("ai", "AIMessage", "AIMessageChunk"):
                    self._llm(m.get("id"), (m.get("response_metadata") or {}).get("model_name"), node,
                              m.get("usage_metadata"))
                    tcs = m.get("tool_calls") or []
                    for tc in tcs:
                        self._tool_call(tc, t)
                    text = to_text(m.get("content"))
                    if text.strip() and not tcs:
                        if node == "model":
                            self.answer = text           # câu trả lời cuối của router
                            if m.get("id"):
                                self.answer_ids.add(m["id"])
                        elif "format" in node:
                            self.fallback_answer = text
                elif mtype in ("tool", "ToolMessage"):
                    if m.get("name") in ("run_workflow", "task"):
                        content = to_text(m.get("content"))
                        if content.startswith("Task Succeeded. Result:"):
                            content = content[len("Task Succeeded. Result:"):].strip()
                        self.fallback_answer = self.fallback_answer or content
                        if m.get("status") == "error" or content.startswith("Task Failed"):
                            self.errors.append(f"{m.get('name')}: {content[:300]}")
                    else:
                        self._tool_result(m.get("tool_call_id"), m.get("name"), to_text(m.get("content")),
                                          None, m.get("status"), t)
            # SQL do workflow sinh ở bước extract (dự phòng khi không thấy tool_calls)
            out = (val.get("node_outputs") or {}).get(node)
            if node.startswith("extract") and isinstance(out, dict) and out.get("max_reached"):
                self.errors.append(f"{node}: chạm max_iterations={out.get('max_iterations')}")
            if node not in self.done_nodes and node not in ("model", "tools"):
                self.done_nodes.add(node)

    def _on_custom(self, data, t):
        if not isinstance(data, dict):
            return
        typ = data.get("type")
        node = data.get("node_id") or ""
        msg = data.get("message")
        # subagent (router gọi công cụ "task"): mỗi lượt suy nghĩ của subagent tới qua task_running
        if typ == "task_running" and not node and isinstance(msg, dict) and msg.get("type") in ("ai", "AIMessage"):
            self._llm(msg.get("id"), (msg.get("response_metadata") or {}).get("model_name"), "subagent",
                      msg.get("usage_metadata"))
            text = to_text(msg.get("content")).strip()
            tcs = msg.get("tool_calls") or []
            if text and tcs:
                self.notes.append(text)
                self.log(t, f"Subagent nhận xét: {text[:120]}")
            for tc in tcs:
                if isinstance(tc, dict):
                    self._tool_call(tc, t)
            if text and not tcs and msg.get("id"):
                self.answer_ids.add(msg["id"])
            return
        if typ == "task_started" and not node:
            self.log(t, f"Subagent bắt đầu: {str(data.get('description', ''))[:80]}")
            return
        if typ == "task_completed" and not node:
            self.log(t, "Subagent hoàn tất")
            if isinstance(data.get("result"), str):
                self.fallback_answer = self.fallback_answer or data["result"]
            return
        if typ == "task_running" and data.get("status") == "node_start" and node not in self.started_nodes:
            self.started_nodes.add(node)
            if not node.startswith("execute"):   # bước execute được ghi qua tên công cụ
                self.log(t, f"Bước {node_label(node)} ({node})")
        elif typ == "workflow_node_complete":
            for tc in data.get("tool_calls") or []:
                if isinstance(tc, dict):
                    self._tool_call(tc, t)
            for tr in data.get("tool_results") or []:
                if isinstance(tr, dict) and tr.get("tool_name") and not str(tr.get("tool_name")).startswith("transform"):
                    self._tool_result(tr.get("tool_call_id"), tr.get("tool_name"), tr.get("result"),
                                      tr.get("error"), None, t)
        elif typ == "workflow_completed":
            self.log(t, "Workflow hoàn tất")
            if isinstance(data.get("result"), str):
                self.fallback_answer = self.fallback_answer or data["result"]
        elif typ in ("workflow_failed", "task_failed", "workflow_error", "task_error"):
            msg = data.get("error") or data.get("message") or data
            self.errors.append(f"{typ}: {str(msg)[:300]}")
            self.log(t, f"Lỗi workflow: {str(msg)[:150]}")

    # ---- tổng hợp ----
    def final_answer(self):
        return self.answer or self.fallback_answer

    def summary(self):
        if self.first_token_t is None:
            ts = [self.msg_first_text_t[i] for i in self.answer_ids if i in self.msg_first_text_t]
            if ts:
                self.first_token_t = min(ts)
        steps = [self.llm[k] for k in self.llm_order]
        models = list(dict.fromkeys(s["model"] or "unknown" for s in steps))
        end = self.end_t or time.perf_counter()
        rc = self.row_counts
        return {
            "runId": self.run_id,
            "Tiêu đề hội thoại": self.title,
            "Kết quả phản hồi": self.final_answer(),
            "Workflow/Subagent được gọi": ", ".join(w for w, _ in self.workflows) or "(router tự trả lời)",
            "Yêu cầu router chuyển xuống": "\n\n".join(p for _, p in self.workflows),
            "Nhận xét trung gian của agent": "\n\n".join(self.notes),
            "SQL sinh ra": "\n\n-- ----- lần sau -----\n".join(self.sqls),
            "Kết quả truy vấn SQL": "\n\n".join(self.sql_outputs),
            "Số dòng SQL trả về": rc[-1] if len(rc) == 1 else ", ".join(str(x) for x in rc),
            "Thời gian phản hồi đầu tiên (s)": self.el(self.first_event_t) if self.first_event_t else None,
            "Thời gian ra token trả lời đầu tiên (s)": self.el(self.first_token_t) if self.first_token_t else None,
            "Thời gian phản hồi kết thúc (s)": self.el(end),
            "Tiến trình xử lý (kèm thời gian)": "; ".join(f"{s}s - {txt}" for s, txt in self.progress),
            "Số bước xử lý (số step)": len(steps),
            "Số lần viết lại truy vấn": max(len(self.sqls) - 1, 0),
            "Các model đã dùng": ", ".join(models),
            "Chi tiết từng bước (model + tokens)": "; ".join(
                f"step{i} [{s['node'] or '?'}]: {s['model'] or 'unknown'} ({s['total']} tokens)"
                for i, s in enumerate(steps, 1)),
            "Tổng số tokens đã dùng": sum(s["total"] for s in steps),
            "Công cụ đã gọi": ", ".join(c["name"] for c in self.tool_calls),
        }


# ---------------- Canh mạng / VPN ----------------
NET_DOWN = threading.Event()
_net_lock = threading.Lock()
NET_ERRORS = (requests.exceptions.ConnectionError, requests.exceptions.ChunkedEncodingError,
              requests.exceptions.ConnectTimeout)


def server_reachable(timeout=5):
    u = urlparse(BASE_URL)
    port = u.port or (443 if u.scheme == "https" else 80)
    try:
        with socket.create_connection((u.hostname, port), timeout=timeout):
            return True
    except OSError:
        return False


def beep():
    if not NET_BEEP:
        return
    try:
        import winsound
        for _ in range(3):
            winsound.Beep(1000, 300)
    except Exception:  # noqa: BLE001  (không phải Windows)
        print("\a", end="", flush=True)


def wait_for_network():
    """Chặn tới khi máy chủ kết nối lại được. Chỉ 1 luồng kiểm tra, các luồng khác chờ."""
    if not NET_DOWN.is_set() and server_reachable():
        return
    with _net_lock:
        if not NET_DOWN.is_set() and server_reachable():
            return
        NET_DOWN.set()
        t_down = time.time()
        last_remind = 0.0
        while not STOP_EVENT.is_set():
            if server_reachable():
                break
            if time.time() - last_remind >= NET_REMIND_SECONDS:
                last_remind = time.time()
                mins = int((time.time() - t_down) // 60)
                print("\n" + "!" * 70 +
                      f"\n⚠️  [{datetime.now():%H:%M:%S}] MẤT KẾT NỐI tới {BASE_URL}"
                      + (f" (đã {mins} phút)" if mins else "") +
                      "\n    VPN (FortiClient) có thể đã bị down -> mở FortiClient và bấm Connect lại."
                      "\n    Script đang TẠM DỪNG, tự chạy tiếp khi kết nối lại (Ctrl+C để thoát)."
                      "\n" + "!" * 70, flush=True)
                beep()
            time.sleep(NET_CHECK_SECONDS)
        if not STOP_EVENT.is_set():
            print(f"\n✅ [{datetime.now():%H:%M:%S}] Đã kết nối lại (mất {time.time() - t_down:.0f}s) — chạy tiếp.\n",
                  flush=True)
        NET_DOWN.clear()


# ---------------- Chạy 1 câu hỏi ----------------
STOP_EVENT = threading.Event()


def run_once(session, question, log_events):
    row = {}
    t = time.perf_counter()
    row["threadId"] = create_thread(session)
    row["Thời gian tạo thread (s)"] = round(time.perf_counter() - t, 2)

    url = f"{BASE_URL}/threads/{row['threadId']}/runs/stream"
    t0 = time.perf_counter()
    tracker = RunTracker(t0)
    try:
        with session.post(url, headers=headers("text/event-stream"), json=build_payload(question), stream=True,
                          timeout=(CONNECT_TIMEOUT_SECONDS, READ_TIMEOUT_SECONDS)) as resp:
            check_status(resp, "Gửi câu hỏi")
            resp.encoding = "utf-8"
            for event, data_str in iter_sse(resp):
                now = time.perf_counter()
                if log_events is not None and keep_in_log(event, data_str):
                    log_events.append({"t": round(now - t0, 3), "event": event, "data": data_str})
                tracker.handle(event, data_str, now)
                if tracker.got_end:
                    break
                if now - t0 > TOTAL_TIMEOUT_SECONDS:
                    raise RetriableError(f"Quá {TOTAL_TIMEOUT_SECONDS}s chưa xong")
                if STOP_EVENT.is_set():
                    raise RuntimeError("Đã dừng")
        row.update(tracker.summary())
        if not tracker.final_answer():
            raise RetriableError(" | ".join(tracker.errors) or "Luồng kết thúc mà không có câu trả lời")
        # Lỗi công cụ hạ tầng -> cột Lỗi (sẽ chạy lại); lỗi SQL agent tự sửa được -> cột ghi chú
        errs = " | ".join(tracker.errors)
        row["Lỗi"] = errs if tracker.tool_error else ""
        row["Lỗi công cụ/SQL trong quá trình"] = "" if tracker.tool_error else errs
        row["_tool_error"] = tracker.tool_error
        return row
    except Exception as e:
        row.update(tracker.summary())
        e.partial = row
        raise


def is_ask_back(row):
    """Agent trả lời bằng câu hỏi lại: có câu trả lời, không lỗi, không chạy SQL, có dạng hỏi xác nhận."""
    if not row or row.get("Lỗi") or str(row.get("SQL sinh ra") or "").strip():
        return False
    ans = str(row.get("Kết quả phản hồi") or "")
    return bool(ans.strip()) and bool(ASK_BACK_RE.search(ans) or "?" in ans[-400:])


def stream_followup(session, thread_id, log_events):
    """Gửi FOLLOWUP_TEXT vào thread cũ. Trả về summary của lượt 2 (dict)."""
    url = f"{BASE_URL}/threads/{thread_id}/runs/stream"
    t0 = time.perf_counter()
    tracker = RunTracker(t0)
    with session.post(url, headers=headers("text/event-stream"), json=build_payload(FOLLOWUP_TEXT), stream=True,
                      timeout=(CONNECT_TIMEOUT_SECONDS, READ_TIMEOUT_SECONDS)) as resp:
        check_status(resp, "Gửi tin bổ sung")
        resp.encoding = "utf-8"
        for event, data_str in iter_sse(resp):
            now = time.perf_counter()
            if log_events is not None and keep_in_log(event, data_str):
                log_events.append({"t": round(now - t0, 3), "event": event, "data": data_str})
            tracker.handle(event, data_str, now)
            if tracker.got_end:
                break
            if now - t0 > TOTAL_TIMEOUT_SECONDS:
                raise RetriableError(f"Quá {TOTAL_TIMEOUT_SECONDS}s chưa xong")
            if STOP_EVENT.is_set():
                raise RuntimeError("Đã dừng")
    sm = tracker.summary()
    sm["_errors"] = " | ".join(tracker.errors)
    return sm


FOLLOWUP_COLS = ["Có hỏi lại", "Tin bổ sung đã gửi", "Kết quả phản hồi lượt 2", "Workflow/Subagent lượt 2",
                 "SQL lượt 2", "Kết quả truy vấn SQL lượt 2", "Số dòng SQL lượt 2", "Công cụ đã gọi lượt 2",
                 "Lỗi công cụ/SQL lượt 2", "Thời gian lượt 2 (s)", "Vẫn hỏi lại sau lượt 2", "Lỗi lượt 2"]


def do_followup(session, row, attempts):
    """Chạy lượt 2 cho câu agent hỏi lại. Ghi cột lượt 2 vào row, thêm attempt turn=2 vào attempts.
    Trả về True nếu gửi được (kể cả agent vẫn hỏi lại)."""
    thread_id = row.get("threadId")
    if not thread_id:
        return False
    row["Có hỏi lại"] = "Có"
    row["Tin bổ sung đã gửi"] = FOLLOWUP_TEXT
    last_err = ""
    for k in range(1, MAX_RETRIES + 2):
        if STOP_EVENT.is_set():
            break
        if NET_DOWN.is_set():
            wait_for_network()
        log_events = [] if LOG_EVENTS else None
        try:
            sm = stream_followup(session, thread_id, log_events)
            ans = sm.get("Kết quả phản hồi") or ""
            row.update({
                "Kết quả phản hồi lượt 2": ans,
                "Workflow/Subagent lượt 2": sm.get("Workflow/Subagent được gọi"),
                "SQL lượt 2": sm.get("SQL sinh ra"),
                "Kết quả truy vấn SQL lượt 2": sm.get("Kết quả truy vấn SQL"),
                "Số dòng SQL lượt 2": sm.get("Số dòng SQL trả về"),
                "Công cụ đã gọi lượt 2": sm.get("Công cụ đã gọi"),
                "Lỗi công cụ/SQL lượt 2": sm.get("_errors"),
                "Thời gian lượt 2 (s)": sm.get("Thời gian phản hồi kết thúc (s)"),
                "Lỗi lượt 2": "" if ans else (sm.get("_errors") or "Lượt 2 không có câu trả lời"),
            })
            row["Vẫn hỏi lại sau lượt 2"] = "Có" if is_ask_back(
                {"Kết quả phản hồi": ans, "SQL sinh ra": sm.get("SQL sinh ra")}) else "Không"
            attempts.append({"attempt": k, "turn": 2, "ok": bool(ans), "threadId": thread_id,
                             "runId": sm.get("runId"), "error": row["Lỗi lượt 2"] or None, "events": log_events})
            return True
        except StopAll:
            raise
        except Exception as e:  # noqa: BLE001
            last_err = f"{type(e).__name__}: {e}"
            attempts.append({"attempt": k, "turn": 2, "ok": False, "threadId": thread_id, "error": last_err,
                             "events": log_events})
            if isinstance(e, NET_ERRORS) and not server_reachable():
                wait_for_network()
                continue
            if isinstance(e, RuntimeError) and not isinstance(e, RetriableError):
                break   # 404/422: thread không dùng được nữa
            time.sleep(RETRY_BACKOFF_SECONDS * k)
    row["Lỗi lượt 2"] = last_err or "Không gửi được tin bổ sung"
    return False


def run_question(session, question):
    """Chạy 1 câu có thử lại. Trả về (row, log_record, lỗi_dừng_toàn_bộ hoặc None)."""
    attempts, row = [], {}
    attempt, rate_waits = 1, 0
    if len(question) > MAX_QUESTION_LENGTH:
        row = {"Lỗi": f"Câu hỏi dài {len(question)} ký tự (> {MAX_QUESTION_LENGTH}), không gửi", "Số lần thử": 0}
        return row, _log_record(question, row, []), None
    net_drops = 0
    while True:
        if STOP_EVENT.is_set():
            row = dict(row, **{"Lỗi": row.get("Lỗi") or "Đã dừng"})
            break
        if NET_DOWN.is_set():
            wait_for_network()
        log_events = [] if LOG_EVENTS else None
        t_start = time.time()
        try:
            row = run_once(session, question, log_events)
            tool_err = row.pop("_tool_error", False)
            attempts.append({"attempt": attempt, "ok": not tool_err, "threadId": row.get("threadId"),
                             "runId": row.get("runId"), "error": row.get("Lỗi") or None, "events": log_events})
            if tool_err and RETRY_ON_TOOL_ERROR and attempt <= MAX_RETRIES and not STOP_EVENT.is_set():
                wait = RETRY_BACKOFF_SECONDS * attempt
                print(f"    ↻ Công cụ lỗi hạ tầng ({row['Lỗi'][:100]}), thử lại sau {wait}s "
                      f"(lần {attempt + 1}/{MAX_RETRIES + 1})")
                time.sleep(wait)
                attempt += 1
                continue
            break
        except StopAll as e:
            row = dict(getattr(e, "partial", {}), **{"Lỗi": f"DỪNG: {e}"})
            attempts.append({"attempt": attempt, "ok": False, "error": str(e)})
            row["Số lần thử"] = attempt
            return row, _log_record(question, row, attempts), e
        except RateLimited as e:
            rate_waits += 1
            attempts.append({"attempt": attempt, "ok": False, "error": str(e), "events": log_events})
            row = dict(getattr(e, "partial", {}), **{"Lỗi": str(e)})
            if rate_waits > MAX_RATE_LIMIT_WAITS:
                break
            print(f"    ⏳ Hỏi quá nhanh (429), chờ {e.wait:.0f}s rồi gửi lại...")
            time.sleep(e.wait)
            continue
        except (RetriableError, requests.exceptions.ConnectionError,
                requests.exceptions.Timeout, requests.exceptions.ChunkedEncodingError) as e:
            err = f"{type(e).__name__}: {e}"
            # Rớt mạng/VPN: chờ kết nối lại rồi gửi lại câu này, không tính là 1 lần thử
            if isinstance(e, NET_ERRORS) and not STOP_EVENT.is_set() and not server_reachable():
                net_drops += 1
                attempts.append({"attempt": attempt, "ok": False, "error": "MẤT KẾT NỐI: " + err,
                                 "events": log_events})
                row = dict(getattr(e, "partial", {}), **{"Lỗi": "MẤT KẾT NỐI: " + err})
                wait_for_network()
                if net_drops <= 50:
                    continue
                break
            attempts.append({"attempt": attempt, "ok": False, "error": err,
                             "elapsed": round(time.time() - t_start, 2), "events": log_events,
                             "threadId": getattr(e, "partial", {}).get("threadId")})
            row = dict(getattr(e, "partial", {}), **{"Lỗi": err})
            if attempt <= MAX_RETRIES and not STOP_EVENT.is_set():
                wait = RETRY_BACKOFF_SECONDS * attempt
                print(f"    ↻ Lỗi ({err[:120]}), thử lại sau {wait}s (lần {attempt + 1}/{MAX_RETRIES + 1})")
                time.sleep(wait)
                attempt += 1
                continue
            break
        except Exception as e:  # 404, 422, lỗi không xác định: không thử lại
            err = f"{type(e).__name__}: {e}"
            attempts.append({"attempt": attempt, "ok": False, "error": err, "events": log_events})
            row = dict(getattr(e, "partial", {}), **{"Lỗi": err})
            break
    row.pop("_tool_error", None)
    row["Số lần thử"] = attempt
    if FOLLOWUP_ENABLED and is_ask_back(row) and not STOP_EVENT.is_set():
        print(f"    ↪ Agent hỏi lại – gửi thêm 1 tin vào thread {row.get('threadId')}")
        try:
            do_followup(session, row, attempts)
        except StopAll as e:
            return row, _log_record(question, row, attempts), e
    return row, _log_record(question, row, attempts), None


def _log_record(question, row, attempts):
    return {
        "time": datetime.now().isoformat(timespec="seconds"),
        "question": question,
        "threadId": row.get("threadId"),
        "runId": row.get("runId"),
        "request": build_payload(question),
        "result": row,
        "attempts": attempts,
    }


# ---------------- Excel ----------------
RESULT_COLUMNS = [
    ("threadId", 38),
    ("runId", 38),
    ("Tiêu đề hội thoại", 30),
    ("Kết quả phản hồi", 70),
    ("Workflow/Subagent được gọi", 22),
    ("Yêu cầu router chuyển xuống", 50),
    ("SQL sinh ra", 60),
    ("Kết quả truy vấn SQL", 40),
    ("Số dòng SQL trả về", 10),
    ("Nhận xét trung gian của agent", 40),
    ("Thời gian phản hồi đầu tiên (s)", 14),
    ("Thời gian ra token trả lời đầu tiên (s)", 14),
    ("Thời gian phản hồi kết thúc (s)", 14),
    ("Tiến trình xử lý (kèm thời gian)", 60),
    ("Số bước xử lý (số step)", 12),
    ("Số lần viết lại truy vấn", 12),
    ("Các model đã dùng", 22),
    ("Chi tiết từng bước (model + tokens)", 45),
    ("Tổng số tokens đã dùng", 14),
    ("Công cụ đã gọi", 30),
    ("Lỗi công cụ/SQL trong quá trình", 30),
    ("Thời gian tạo thread (s)", 12),
    ("Số lần thử", 10),
    ("Lỗi", 40),
    # câu agent hỏi lại: lượt 2 (script tự gửi tin bổ sung vào cùng thread)
    ("Có hỏi lại", 10),
    ("Tin bổ sung đã gửi", 40),
    ("Kết quả phản hồi lượt 2", 70),
    ("Workflow/Subagent lượt 2", 22),
    ("SQL lượt 2", 60),
    ("Kết quả truy vấn SQL lượt 2", 40),
    ("Số dòng SQL lượt 2", 10),
    ("Công cụ đã gọi lượt 2", 30),
    ("Lỗi công cụ/SQL lượt 2", 30),
    ("Thời gian lượt 2 (s)", 12),
    ("Vẫn hỏi lại sau lượt 2", 12),
    ("Lỗi lượt 2", 30),
]
RESULT_NAMES = [c for c, _ in RESULT_COLUMNS]


def read_sheet(ws):
    header = [str(c.value).strip() if c.value is not None else None for c in ws[1]]
    rows = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        if all(v is None or str(v).strip() == "" for v in r):
            continue
        rows.append(dict(zip(header, r)))
    return header, rows


def load_input(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    sheets = {}
    for ws in wb.worksheets:
        if ws.title == SUMMARY_SHEET:
            continue
        header, rows = read_sheet(ws)
        if QUESTION_COL not in header:
            print(f"  (bỏ qua sheet '{ws.title}': không có cột '{QUESTION_COL}')")
            continue
        base = [h for h in header if h and h not in RESULT_NAMES]
        sheets[ws.title] = {"header": base, "rows": rows}
    if not sheets:
        sys.exit(f"Không sheet nào có cột '{QUESTION_COL}' trong {path}")
    return sheets


def load_existing(path, sheets):
    """Đọc file kết quả cũ: {sheet: {i: {cột kết quả}}}, chỉ nhận dòng có câu hỏi khớp đầu vào."""
    results = {name: {} for name in sheets}
    if not os.path.exists(path):
        return results
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    for name, info in sheets.items():
        if name not in wb.sheetnames:
            continue
        _, old_rows = read_sheet(wb[name])
        for i, old in enumerate(old_rows):
            if i >= len(info["rows"]):
                break
            if str(old.get(QUESTION_COL) or "").strip() != str(info["rows"][i].get(QUESTION_COL) or "").strip():
                continue
            res = {c: old.get(c) for c in RESULT_NAMES}
            if any(v not in (None, "") for v in res.values()):
                results[name][i] = res
    return results


def is_done(res):
    return bool(res and res.get("Kết quả phản hồi") and not res.get("Lỗi"))


def compute_summary(sheets, results):
    """Thống kê theo từng sheet + dòng TỔNG. Thời gian tính trên mọi câu đã chạy có ghi nhận thời gian
    (kể cả câu lỗi, giống b4_chay_api.py)."""
    def blank():
        return {"tong": 0, "da_chay": 0, "loi": 0, "chua_chay": 0, "viet_lai": 0,
                "dau": [], "cuoi": []}
    out = {}
    total = blank()
    for name, info in sheets.items():
        s = blank()
        for i, r in enumerate(info["rows"]):
            if not str(r.get(QUESTION_COL) or "").strip():
                continue
            s["tong"] += 1
            res = results.get(name, {}).get(i)
            if not res or (not res.get("Kết quả phản hồi") and not res.get("Lỗi")):
                s["chua_chay"] += 1
                continue
            s["da_chay"] += 1
            if not is_done(res):
                s["loi"] += 1
            if (to_num(res.get("Số lần viết lại truy vấn")) or 0) > 0:
                s["viet_lai"] += 1
            for key, col in (("dau", "Thời gian phản hồi đầu tiên (s)"), ("cuoi", "Thời gian phản hồi kết thúc (s)")):
                v = to_num(res.get(col))
                if v is not None:
                    s[key].append(v)
        out[name] = s
        for k in total:
            total[k] += s[k]
    out["TỔNG"] = total
    return out


def stats(ds):
    if not ds:
        return [None] * 5
    ds = sorted(ds)
    return [round(statistics.mean(ds), 2), round(ds[0], 2), round(statistics.median(ds), 2),
            round(percentile(ds, 90), 2), round(ds[-1], 2)]


SUMMARY_HEADER = (["Lĩnh vực (sheet)", "Tổng câu", "Đã chạy", "Thành công", "Lỗi", "Chưa chạy",
                   "Tỷ lệ thành công", "Số câu phải viết lại truy vấn"]
                  + [f"Kết thúc (s) - {x}" for x in ("TB", "Nhỏ nhất", "Trung vị", "P90", "Lớn nhất")]
                  + [f"Đầu tiên (s) - {x}" for x in ("TB", "Nhỏ nhất", "Trung vị", "P90", "Lớn nhất")])


def summary_rows(summ):
    rows = []
    for name, s in summ.items():
        ok = s["da_chay"] - s["loi"]
        rate = round(ok / s["da_chay"], 4) if s["da_chay"] else None
        rows.append([name, s["tong"], s["da_chay"], ok, s["loi"], s["chua_chay"], rate, s["viet_lai"]]
                    + stats(s["cuoi"]) + stats(s["dau"]))
    return rows


def print_summary(summ):
    print("\n===== TÓM TẮT (toàn bộ file kết quả, gồm cả các lần chạy trước) =====")
    print(f"{'Lĩnh vực':<28}{'Tổng':>6}{'Đã chạy':>9}{'OK':>6}{'Lỗi':>6}{'Chưa':>6}"
          f"{'TB':>8}{'Min':>8}{'T.vị':>8}{'P90':>8}{'Max':>8}")
    for r in summary_rows(summ):
        name = str(r[0])[:27]
        t = ["" if v is None else f"{v:.2f}" for v in r[8:13]]
        print(f"{name:<28}{r[1]:>6}{r[2]:>9}{r[3]:>6}{r[4]:>6}{r[5]:>6}"
              f"{t[0]:>8}{t[1]:>8}{t[2]:>8}{t[3]:>8}{t[4]:>8}")
    print("(Cột thời gian = thời gian phản hồi kết thúc, giây; tính cả câu lỗi nếu có ghi nhận thời gian.")
    print(" Câu lỗi/chưa chạy sẽ được chạy ở lần sau.)")


def save_excel(path, sheets, results):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="1F4E78")
    err_fill = PatternFill("solid", fgColor="FDE2E1")
    total_fill = PatternFill("solid", fgColor="DDEBF7")

    def style_header(ws):
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = head_fill
            c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            c.border = border
        ws.row_dimensions[1].height = 45

    wb = Workbook()
    # --- Sheet Tóm tắt ---
    ws = wb.active
    ws.title = SUMMARY_SHEET
    ws.append(SUMMARY_HEADER)
    for r in summary_rows(compute_summary(sheets, results)):
        ws.append(r)
    style_header(ws)
    for idx in range(1, len(SUMMARY_HEADER) + 1):
        ws.column_dimensions[get_column_letter(idx)].width = 30 if idx == 1 else 13
    for row in ws.iter_rows(min_row=2):
        is_total = row[0].value == "TỔNG"
        for c in row:
            c.border = border
            c.alignment = Alignment(vertical="center")
            if is_total:
                c.font = Font(bold=True)
                c.fill = total_fill
        row[6].number_format = "0.0%"
    ws.append([])
    ws.append([f"Cập nhật lúc {datetime.now().strftime('%H:%M %d/%m/%Y')} | Môi trường {ENV_NAME} | Agent {AGENT_NAME or '(mặc định)'} | "
               f"API {BASE_URL or '-'} | Thời gian tính cả câu lỗi nếu có ghi nhận thời gian"])
    ws.freeze_panes = "B2"

    # --- Sheet từng lĩnh vực ---
    for name, info in sheets.items():
        ws = wb.create_sheet(name[:31])
        headers_all = info["header"] + RESULT_NAMES
        ws.append(headers_all)
        res_sheet = results.get(name, {})
        for i, r in enumerate(info["rows"]):
            res = res_sheet.get(i, {})
            ws.append([clean_cell(r.get(h)) for h in info["header"]] + [clean_cell(res.get(c)) for c in RESULT_NAMES])
        style_header(ws)
        widths = {h: (8 if str(h).upper() == "STT" else 18 if h != QUESTION_COL else 50) for h in info["header"]}
        widths.update(dict(RESULT_COLUMNS))
        for idx, h in enumerate(headers_all, 1):
            ws.column_dimensions[get_column_letter(idx)].width = widths.get(h, 20)
        err_idx = headers_all.index("Lỗi")
        for row in ws.iter_rows(min_row=2):
            has_err = bool(row[err_idx].value)
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
                c.border = border
                if has_err:
                    c.fill = err_fill
        q_idx = headers_all.index(QUESTION_COL) + 2
        ws.freeze_panes = ws.cell(row=2, column=min(q_idx, len(headers_all)))
        ws.auto_filter.ref = ws.dimensions

    tmp = path + ".tmp.xlsx"
    wb.save(tmp)
    os.replace(tmp, path)


def save_with_retry(path, sheets, results):
    for _ in range(6):
        try:
            save_excel(path, sheets, results)
            return True
        except PermissionError:
            print("    ⚠️ File kết quả đang mở trong Excel — đóng lại giúp mình (thử lại sau 5s)...")
            time.sleep(5)
    print("    ⚠️ Không lưu được file kết quả, kết quả vẫn có trong log JSONL; sẽ lưu lại ở câu sau.")
    return False


# ---------------- Chọn file / sheet ----------------
def resolve_input(name):
    for p in (name, os.path.join(INPUT_DIR, name), os.path.join(ROOT_DIR, name)):
        if os.path.isfile(p):
            return os.path.abspath(p)
    files = [f for f in os.listdir(INPUT_DIR) if f.lower().endswith(".xlsx") and not f.startswith("~$")] \
        if os.path.isdir(INPUT_DIR) else []
    sys.exit(f"Không thấy file '{name}'. Các file trong dau_vao/: {files or '(trống)'}")


def choose_sheets(arg, names):
    norm = {n.strip().lower(): n for n in names}
    if arg:
        if arg.strip().lower() == "all":
            return list(names)
        picked = []
        for part in arg.split(","):
            key = part.strip().lower()
            if key not in norm:
                sys.exit(f"Không có sheet '{part.strip()}'. Các sheet: {list(names)}")
            picked.append(norm[key])
        return picked
    print("Các sheet lĩnh vực trong file:")
    for i, n in enumerate(names, 1):
        print(f"  {i}. {n}")
    ans = input("Chọn số thứ tự sheet (vd 2, hoặc 1,3; 'all' = tất cả): ").strip().lower()
    if ans == "all":
        return list(names)
    try:
        return [names[int(x) - 1] for x in ans.split(",") if x.strip()]
    except (ValueError, IndexError):
        sys.exit("Lựa chọn không hợp lệ.")


def main():
    global AGENT_NAME
    ap = argparse.ArgumentParser(description="Chạy bộ câu hỏi trực tiếp trên nền tảng Agent Hải Phòng (qua VPN)")
    ap.add_argument("--file", default=INPUT_FILE, help="file Excel câu hỏi (trong dau_vao/)")
    ap.add_argument("--sheet", default=SHEET, help='tên sheet, nhiều sheet cách nhau dấu phẩy, hoặc "all"')
    ap.add_argument("--limit", type=int, default=TEST_LIMIT, help="chỉ chạy N câu chưa có kết quả mỗi sheet")
    ap.add_argument("--start", type=int, default=START_FROM, help="bắt đầu từ câu thứ mấy trong sheet")
    ap.add_argument("--rerun", action="store_true", default=RERUN_ALL, help="chạy lại cả câu đã có kết quả")
    ap.add_argument("--luong", type=int, default=MAX_WORKERS, help="số luồng chạy song song")
    ap.add_argument("--agent", default=AGENT_NAME, help="agent_name / assistant_id")
    ap.add_argument("--gioi-han", type=int, default=RATE_LIMIT_PER_MIN, help="tối đa N câu/phút (0 = không giới hạn)")
    ap.add_argument("--tom-tat", action="store_true", help="chỉ in tóm tắt + cập nhật sheet Tóm tắt, không gọi API")
    ap.add_argument("--chi-hoi-lai", action="store_true",
                    help="chỉ chạy lượt 2 cho các câu ĐÃ CHẠY mà agent hỏi lại (gửi tin bổ sung vào thread cũ)")
    a = ap.parse_args()
    AGENT_NAME = (a.agent or "").strip() or AGENT_NAME

    for d in (INPUT_DIR, OUTPUT_DIR, LOG_DIR):
        os.makedirs(d, exist_ok=True)
    input_path = resolve_input(a.file)
    stem = os.path.splitext(os.path.basename(input_path))[0]
    today = datetime.now().strftime("%d%m%Y")
    tag = f"{ENV_NAME}_{re.sub(r'[^A-Za-z0-9._-]', '_', AGENT_NAME)}" if AGENT_NAME else ENV_NAME
    output = os.path.join(OUTPUT_DIR, f"Ket_qua_{stem}_{tag}_{today}.xlsx")
    log_path = os.path.join(LOG_DIR, f"log_{stem}_{tag}_{today}.jsonl")

    sheets = load_input(input_path)
    results = load_existing(output, sheets)

    if a.tom_tat:
        summ = compute_summary(sheets, results)
        print_summary(summ)
        if os.path.exists(output):
            save_with_retry(output, sheets, results)
        return

    setup_api()
    chosen = choose_sheets(a.sheet, list(sheets))

    plan = []
    for name in chosen:
        rows = sheets[name]["rows"]
        if a.chi_hoi_lai:
            cand = [i for i in range(max(0, a.start - 1), len(rows))
                    if is_ask_back(results[name].get(i)) and not (results[name].get(i) or {}).get("Có hỏi lại")]
        else:
            cand = [i for i in range(max(0, a.start - 1), len(rows))
                    if str(rows[i].get(QUESTION_COL) or "").strip()
                    and (a.rerun or not is_done(results[name].get(i)))]
        if a.limit and a.limit > 0:
            cand = cand[:a.limit]
        plan.append((name, cand))
        done = sum(1 for r in results[name].values() if is_done(r))
        print(f"Sheet '{name}': {len(rows)} câu | đã có kết quả: {done} | sẽ chạy: {len(cand)}"
              + (" (câu agent hỏi lại – chạy lượt 2)" if a.chi_hoi_lai else ""))
    total = sum(len(c) for _, c in plan)

    print(f"\nĐọc: {input_path}\nGhi: {output}\nLog: {log_path}")
    print(f"API: {BASE_URL} | Agent: {AGENT_NAME or '(mặc định)'} | khóa ở header {KEY_HEADER} | nghỉ {DELAY_BETWEEN_QUESTIONS}s giữa 2 câu")
    if not total:
        print("\nKhông còn câu nào cần chạy.")
        print_summary(compute_summary(sheets, results))
        return

    # Kiểm tra kết nối + khóa bằng 1 lần tạo thread (không có API trạng thái trên nền tảng)
    try:
        create_thread(requests.Session())
        print(f"Kiểm tra kết nối + khóa: OK | {a.luong} luồng | "
              f"{('tối đa ' + str(a.gioi_han) + ' câu/phút') if a.gioi_han > 0 else 'không giới hạn câu/phút'}\n")
    except StopAll as e:
        sys.exit(f"⛔ {e}")
    except requests.exceptions.ConnectionError as e:
        sys.exit(f"⛔ Không kết nối được {BASE_URL} — đã bật VPN (FortiClient) chưa?\n   {e}")
    except Exception as e:  # noqa: BLE001
        sys.exit(f"⛔ Không tạo được thread: {e}")

    # Giãn cách giữa 2 lần gửi câu hỏi (tính chung mọi luồng) để không vượt giới hạn câu/phút
    min_gap = 60.0 / float(a.gioi_han) * 1.1 if a.gioi_han > 0 else 0.0
    pace = {"next": 0.0}
    pace_lock, write_lock = threading.Lock(), threading.Lock()
    stop_event = STOP_EVENT
    local = threading.local()
    counter = {"n": 0}
    stop_box = {"reason": None}
    tasks = [(name, i) for name, cand in plan for i in cand]

    def wait_turn():
        if NET_DOWN.is_set():
            wait_for_network()
        with pace_lock:
            now = time.monotonic()
            start = max(now, pace["next"])
            pace["next"] = start + min_gap
        if start > now:
            time.sleep(start - now)

    def work(task):
        name, i = task
        if stop_event.is_set():
            return
        if not hasattr(local, "session"):
            local.session = requests.Session()
        rows = sheets[name]["rows"]
        q = str(rows[i][QUESTION_COL]).strip()
        stt = rows[i].get(STT_COL, i + 1)
        wait_turn()
        if stop_event.is_set():
            return
        if a.chi_hoi_lai:
            # lượt 2 trên thread cũ; thread không dùng được nữa thì chạy lại cả câu (kèm lượt 2)
            row, attempts, stop = dict(results[name][i]), [], None
            print(f"    ↪ {name} STT {stt}: gửi tin bổ sung vào thread {row.get('threadId')}")
            try:
                ok = do_followup(local.session, row, attempts)
            except StopAll as e:
                ok, stop = False, e
            if ok or stop:
                log_rec = {"time": datetime.now().isoformat(timespec="seconds"), "question": q,
                           "threadId": row.get("threadId"), "followup_only": True, "result": row,
                           "attempts": attempts}
            else:
                print(f"    ↻ Thread cũ không dùng được ({row.get('Lỗi lượt 2')}) – chạy lại cả câu")
                row, log_rec, stop = run_question(local.session, q)
        else:
            row, log_rec, stop = run_question(local.session, q)
        log_rec.update({"sheet": name, "stt": stt, "dong_excel": i + 2, "agent": AGENT_NAME})
        with write_lock:
            results[name][i] = row
            counter["n"] += 1
            with open(log_path, "a", encoding="utf-8") as f:
                f.write(json.dumps(log_rec, ensure_ascii=False) + "\n")
            save_with_retry(output, sheets, results)
            err = row.get("Lỗi")
            print(f"[{counter['n']}/{total}] {name} | STT {stt} | {row.get('Thời gian phản hồi kết thúc (s)')}s | "
                  f"{row.get('Workflow/Subagent được gọi')} | SQL {row.get('Số dòng SQL trả về')} dòng | "
                  f"viết lại TV: {row.get('Số lần viết lại truy vấn')} | {row.get('Tổng số tokens đã dùng')} tokens | "
                  f"thread {row.get('threadId')}"
                  + (f"\n      LỖI: {str(err)[:200]}" if err else ""), flush=True)
            if stop and not stop_box["reason"]:
                stop_box["reason"] = str(stop)
                stop_event.set()
        if DELAY_BETWEEN_QUESTIONS > 0 and not stop_event.is_set():
            time.sleep(DELAY_BETWEEN_QUESTIONS)

    ex = ThreadPoolExecutor(max_workers=max(1, a.luong))
    try:
        futs = [ex.submit(work, t) for t in tasks]
        for f in futs:
            while not f.done():
                time.sleep(0.5)
            f.result()
    except KeyboardInterrupt:
        stop_event.set()
        print("\n⏹ Đang dừng (Ctrl+C) – chờ các câu đang chạy dở kết thúc... Các câu đã xong đều đã được lưu.")
    finally:
        ex.shutdown(wait=True, cancel_futures=True)
    stop_reason = stop_box["reason"]

    if stop_reason:
        print(f"\n⛔ Dừng toàn bộ: {stop_reason}")
    save_with_retry(output, sheets, results)
    print(f"\nXong: {output}\nLog: {log_path}")
    print_summary(compute_summary(sheets, results))


if __name__ == "__main__":
    main()