#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Đánh giá Pass/Fail kết quả đã chạy (run_hp_nentang.py) theo bảng tiêu chí đã chốt với dev:
RAG – SQL – Mơ hồ – Lỗi. KHÔNG gọi lại API, chỉ đọc file kết quả + log.

Đọc:  file kết quả  Ket_qua_<...>.xlsx   +   file log  log_<...>.jsonl  (cùng lần chạy)
Ghi:  file MỚI      cham_diem/Ket_qua_<...>_RAG.xlsx  (file kết quả gốc giữ nguyên)

Thêm vào cuối mỗi sheet lĩnh vực:
  RAG    - bảng schema/câu mẫu RAG trả về, so với "Bảng đối chiếu" -> Pass/Fail
           (Thiếu bảng hoặc không gọi RAG = Fail)
  SQL    - SQL agent lần cuối (từ log) so với SQL tham chiếu: bảng + điều kiện lọc (không chạy DB)
           -> Pass / Fail / Chờ xem tay (khác cách lọc, khác phương án). Không chạy SQL = Fail
  Mơ hồ  - script dò câu hỏi có thời gian / phạm vi; người chấm chốt (không chấm Pass/Fail)
  Lỗi    - CHỈ Fail khi không có kết quả phản hồi: timeout, chạm ngưỡng (vòng lặp / số lần sửa SQL)
           mà không ra câu trả lời, hoặc trả lời lỗi / "không lấy được dữ liệu".
           Chạm ngưỡng nhưng vẫn có SQL cuối + câu trả lời -> chỉ ghi nhận, chấm TC1/TC2 bình thường.
           Có dữ liệu nhưng = 0 / không có bản ghi vẫn Pass. Lỗi hạ tầng (VPN/mạng) = Không tính
  Kết luận tự động (Pass/Fail/Chờ xem tay/Không tính) + nguyên nhân (có ghi "có thể do mơ hồ")
  Kết luận cuối (người chấm) + Kết luận chốt (= người chấm nếu có, không thì tự động)
và sheet "Thống kê đánh giá" (công thức COUNTIFS, chấm tay xong tự cập nhật).

Chạy lại trên cùng file kết quả (vd sau khi chạy thêm câu): phần đã chấm tay trong file _RAG cũ được GIỮ LẠI.

THAM CHIẾU ĐÃ DUYỆT (mỗi agent 1 file: tham_chieu_da_duyet/tham_chieu_da_duyet_<agent>.xlsx,
  agent lấy từ tên file Ket_qua_<file>_<môi trường>_<agent>_<ngày>; chấm agent nào thì dùng file của agent đó):
  - Chấm tay xong, chạy:  python code/danh_gia_rag.py --gom-duyet cham_diem/Ket_qua_..._RAG.xlsx
    -> câu script chấm Fail/Chờ xem tay mà người chấm sửa thành Pass: lưu SQL agent làm "phương án chấp nhận"
    -> câu script chấm Pass mà người chấm sửa thành Fail: lưu SQL agent làm "phương án bị loại"
  - Lần đánh giá sau: SQL agent khớp phương án chấp nhận -> Pass ("Khớp phương án đã duyệt");
    khớp phương án bị loại -> Chờ xem tay (người chấm có thể đánh Fail vì diễn giải, không vì SQL). Chỉ áp dụng TC1 SQL / TC2 RAG, KHÔNG áp dụng TC4 Lỗi.
  - Gắn theo nội dung câu hỏi (không theo STT); so bảng chính + điều kiện lọc, không so số liệu.
  - Muốn bỏ duyệt 1 câu: xoá dòng đó trong file tham_chieu_da_duyet_<agent>.xlsx.

Chạy (từ thư mục gốc dự án; script nằm trong code/ cạnh run_hp_nentang.py):
  python code/danh_gia_rag.py                       -> hỏi chọn file kết quả trong ket_qua/
  python code/danh_gia_rag.py --ket-qua ket_qua/Ket_qua_..._08122026.xlsx
  python code/danh_gia_rag.py --ket-qua <xlsx> --log <jsonl>   (log không nằm trong logs/ hoặc tên khác)
  python code/danh_gia_rag.py --gom-duyet <file _RAG.xlsx đã chấm tay> [file khác ...]

CÂU AGENT HỎI LẠI: nếu file kết quả có cột "Có hỏi lại" = Có (run_hp_nentang.py đã gửi tin bổ sung),
câu đó được chấm theo câu trả lời + SQL của lượt 2 (log lượt 2 lấy từ attempts có "turn": 2 hoặc bản ghi
"followup_only"). Vẫn hỏi lại sau lượt 2 -> Fail.
"""
import argparse
import json
import os
import re
import sys
import unicodedata
from collections import Counter, OrderedDict

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.dirname(SCRIPT_DIR)   # thư mục gốc dự án (chứa dau_vao/, ket_qua/, logs/, .env)
RESULT_DIR = os.path.join(ROOT_DIR, "ket_qua")
SCORE_DIR = os.path.join(ROOT_DIR, "cham_diem")   # nơi ghi file _RAG.xlsx (tách khỏi ket_qua/ để tránh nhầm)
LOG_DIR = os.path.join(ROOT_DIR, "logs")
APPROVED_DIR = os.path.join(ROOT_DIR, "tham_chieu_da_duyet")   # mỗi agent 1 file tham_chieu_da_duyet_<agent>.xlsx


def agent_from_name(path):
    """Tên agent từ tên file kết quả/chấm điểm: Ket_qua_<file>_<môi trường>_<agent>_<ddmmyyyy>[_RAG].xlsx"""
    stem = re.sub(r"_RAG$", "", os.path.splitext(os.path.basename(path))[0])
    m = re.search(r"_([^_]+)_\d{8}$", stem)
    return m.group(1) if m else "chung"


def approved_path(agent):
    return os.path.join(APPROVED_DIR, f"tham_chieu_da_duyet_{agent}.xlsx")
SUMMARY_SHEETS = {"Tóm tắt", "Thống kê đánh giá", "Hướng dẫn đánh giá"}
STATS_SHEET = "Thống kê đánh giá"
EXCEL_CELL_LIMIT = 32000
SQL_SEP = "-- ----- lần sau -----"
ILLEGAL_XLSX = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

# Từ khóa trong câu trả lời cho biết agent KHÔNG trả được số liệu
FAIL_ANSWER_RE = re.compile(
    r"chưa truy xuất|không thể truy xuất|không truy xuất được|gặp sự cố|đang quá tải|thử lại sau|"
    r"chưa lấy được|không lấy được dữ liệu|lỗi hệ thống|chưa thể cung cấp|không thể cung cấp", re.I)
ASK_RE = re.compile(r"bạn (muốn|cần|có thể cho|vui lòng|có đồng ý|đang hướng)|vui lòng (cho biết|cung cấp|xác nhận)|"
                    r"cần (làm rõ|xác định rõ)|xin (làm rõ|xác nhận)|bạn có đồng ý", re.I)
NUM_ANSWER_RE = re.compile(r"\d[\d.,]*\s*(tỷ|triệu|nghìn|đồng|phản ánh|dự án|hồ sơ|%|m²|ha\b)", re.I)
INFRA_RE = re.compile(r"MẤT KẾT NỐI|ConnectionError|ReadTimeout|ConnectTimeout|ChunkedEncoding|HTTP 5\d\d|HTTP 429",
                      re.I)
SQL_TOOL_RE = re.compile(r"query-database|query_database|dynamic.query|execute_sql|run_sql", re.I)
SQL_KEYWORDS = {"select", "lateral", "dual", "unnest", "json_table", "values", "where", "on", "as"}

# ---------------------------------------------------------------------------
#                               Tách SQL
# ---------------------------------------------------------------------------


def strip_sql(sql):
    """Bỏ chú thích, giữ nguyên chuỗi."""
    s = re.sub(r"/\*.*?\*/", " ", sql or "", flags=re.S)
    s = re.sub(r"--[^\n]*", " ", s)
    return s


def norm_table(name):
    name = name.strip('`"[] ').lower()
    if "." in name:
        a, b = name.split(".", 1)
        if len(a) <= 3:        # bí danh.cột (vd x.ngay trong extract(year from x.ngay)) -> không phải bảng
            return ""
        name = b
    return name


def sql_tables(sql):
    """Tên bảng thật trong SQL (bỏ tên CTE, hàm, cột)."""
    s = strip_sql(sql)
    s_nostr = re.sub(r"'(?:[^']|'')*'", "''", s)
    low = s_nostr.lower()
    ctes = {c.strip('`"').lower() for c in
            re.findall(r"(?:\bwith\b(?:\s+recursive)?|,)\s*([`\"\w]+)\s+as\s*\(", low)}
    out = []
    for m in re.finditer(r"\b(?:from|join)\s+([`\"\w.]+)(?!\s*\()", low):
        t = norm_table(m.group(1))
        if not t or t in ctes or t in SQL_KEYWORDS or t.isdigit():
            continue
        if t not in out:
            out.append(t)
    return out


DATE_FMT_RE = re.compile(r"%[dmYyHisbMT][-/:. ]?%[dmYyHisbMT]")
SQL_FUNCS = {"lower", "upper", "trim", "coalesce", "ifnull", "cast", "date", "year", "month", "concat", "replace",
             "and", "or", "not", "where", "on", "when", "case", "then", "else", "select", "from", "join", "having",
             "nullif", "round", "sum", "max", "min", "str_to_date", "date_format", "convert", "binary", "is", "null"}


def _mask_strings(s):
    """Thay nội dung chuỗi '...' bằng khoảng trắng (giữ vị trí) để dò tên cột đứng trước toán tử."""
    return re.sub(r"'(?:[^']|'')*'", lambda m: "'" + " " * (len(m.group(0)) - 2) + "'", s)


def _col_before(masked, pos):
    """Tên cột gần nhất đứng trước vị trí pos (bỏ tên hàm, bí danh bảng)."""
    seg = masked[max(0, pos - 120):pos]
    toks = [m for m in re.finditer(r"[`\"]?([A-Za-z_][\w]*)[`\"]?(\s*\()?", seg)]
    for m in reversed(toks):
        name = m.group(1).lower()
        if m.group(2) or name in SQL_FUNCS:
            continue
        return name
    return ""


def _split_ctes(s):
    """s đã bỏ chú thích + che chuỗi + chữ thường. -> ({tên CTE: thân}, câu chính)."""
    m = re.match(r"\s*with(?:\s+recursive)?\b", s)
    if not m:
        return {}, s
    pos, ctes = m.end(), {}
    while True:
        mm = re.match(r"\s*([`\"\w]+)\s*(?:\([^)]*\))?\s+as\s*\(", s[pos:])
        if not mm:
            break
        name = mm.group(1).strip('`"')
        open_i = pos + mm.end() - 1
        depth, i = 0, open_i
        while i < len(s):
            if s[i] == "(":
                depth += 1
            elif s[i] == ")":
                depth -= 1
                if depth == 0:
                    break
            i += 1
        ctes[name] = s[open_i + 1:i]
        pos = i + 1
        nxt = re.match(r"\s*,", s[pos:])
        if not nxt:
            break
        pos += nxt.end()
    return ctes, s[pos:]


ALIAS_STOP = {"on", "where", "join", "left", "right", "inner", "full", "cross", "outer", "group", "order", "limit",
              "union", "using", "as", "natural", "straight_join", "having", "window", "set", "and", "or", "lateral"}


def _refs(body):
    """[(loại nối, tên bảng, bí danh)] trong 1 thân truy vấn: from / inner / left."""
    out = []
    stop = "|".join(sorted(ALIAS_STOP))
    for m in re.finditer(r"\b(from|join)\s+([`\"\w.]+)(?!\s*\()(?:\s+(?:as\s+)?(?!(?:" + stop + r")\b)([a-z_]\w*))?",
                         body):
        name = norm_table(m.group(2))
        if not name or name in SQL_KEYWORDS:
            continue
        alias = m.group(3) if m.group(3) and m.group(3) not in ALIAS_STOP else name
        if m.group(1) == "from":
            kind = "from"
        else:
            before = body[max(0, m.start() - 30):m.start()]
            kind = "left" if re.search(r"\b(left|right|full)\b[\w\s]*$", before) else "inner"
        out.append((kind, name, alias))
    return out


def _filtered_aliases(s_masked):
    """Bí danh bảng có điều kiện lọc hằng số (vd kh.khoi = 'x', lower(dv.ten) like '%y%', p.id in ('a'))."""
    out = set()
    for m in re.finditer(r"(?:=|<>|!=|\blike\b)\s*'|\bin\s*\(\s*'", s_masked):
        seg = s_masked[max(0, m.start() - 80):m.start()]
        qs = re.findall(r"([a-z_]\w*)\.[`\"]?[a-z_]", seg)
        if qs:
            out.add(qs[-1])
    return out


def table_roles(sql):
    """Bảng CHÍNH: bảng ở FROM, hoặc bảng JOIN có điều kiện lọc của tham chiếu đặt lên nó.
    Bảng PHỤ: bảng LEFT JOIN (hoặc nằm trong CTE bị LEFT JOIN), bảng JOIN chỉ để nối không có điều kiện lọc."""
    s = strip_sql(sql).lower()
    s = re.sub(r"'(?:[^']|'')*'", lambda m: "'" + " " * (len(m.group(0)) - 2) + "'", s)
    filt = _filtered_aliases(s)
    ctes, main = _split_ctes(s)
    required, optional, seen = [], [], set()

    def walk(body, req):
        for kind, name, alias in _refs(body):
            r = req and kind != "left"
            if name in ctes:
                if (name, r) not in seen:
                    seen.add((name, r))
                    walk(ctes[name], r)
            elif r and (kind == "from" or alias in filt):
                required.append(name)
            else:
                optional.append(name)

    walk(main, True)
    req = list(dict.fromkeys(required))
    opt = [t for t in dict.fromkeys(optional) if t not in req]
    if not req and not opt:            # không tách được -> coi mọi bảng là chính
        return sql_tables(sql), []
    return req, opt


PERIOD_RE = re.compile(r"\bma_ky\b|ma_ky_etl|id_ma_ky|gia_tri_nam|gia_tri_thang|'20\d{4}[mdqy]'|\bky\b", re.I)


def _expr_spans(masked):
    """Vùng CASE ... END và IF( ... ) – so sánh trong đó là biểu thức tính toán/đếm, KHÔNG phải điều kiện lọc."""
    spans = []
    low = masked.lower()
    # CASE ... END (có lồng nhau)
    stack = []
    for m in re.finditer(r"\bcase\b|\bend\b", low):
        if m.group(0) == "case":
            stack.append(m.start())
        elif stack:
            st = stack.pop()
            if not stack:
                spans.append((st, m.end()))
    # IF( ... ) / IIF( ... )
    for m in re.finditer(r"\bi?if\s*\(", low):
        depth, i = 0, m.end() - 1
        while i < len(low):
            if low[i] == "(":
                depth += 1
            elif low[i] == ")":
                depth -= 1
                if depth == 0:
                    spans.append((m.start(), i + 1))
                    break
            i += 1
    return spans


def sql_filters(sql, expr_only=False):
    """Điều kiện lọc hằng số trong SQL: [(cột, giá trị, là_LIKE)].
    Lấy: cột = 'x', cột <> 'x', cột like '%x%', cột in ('a','b'), cột = 2026.
    Bỏ qua so sánh nằm trong CASE WHEN / IF() (dùng để đếm/phân loại, không lọc dòng)."""
    s = strip_sql(sql)
    masked = _mask_strings(s)
    out = []
    spans = _expr_spans(masked)

    def in_expr(pos):
        return any(a <= pos < b for a, b in spans)

    def add(col, val, like=False, pos=None):
        if pos is not None and in_expr(pos) != expr_only:
            return
        val = val.replace("''", "'").strip()
        if not val or DATE_FMT_RE.search(val):
            return
        if like:
            val = val.strip("%").strip()
        key = (col, val.lower(), like)
        if val and key not in [(c, v.lower(), l) for c, v, l in out]:
            out.append((col, val, like))

    for m in re.finditer(r"(=|<>|!=|\blike\b)\s*'((?:[^']|'')*)'", s, re.I):
        add(_col_before(masked, m.start()), m.group(2), m.group(1).lower() == "like", m.start())
    for m in re.finditer(r"\bin\s*\(([^()]*)\)", s, re.I):
        col = _col_before(masked, m.start())
        for v in re.findall(r"'((?:[^']|'')*)'", m.group(1)):
            add(col, v, pos=m.start())
    for m in re.finditer(r"(?:=|>=|<=)\s*(20\d\d)\b", s):
        add(_col_before(masked, m.start()), m.group(1), pos=m.start())
    return out


def fmt_filters(fs):
    return ", ".join(f"{c or '?'}{' like ' if l else '='}{v}" for c, v, l in fs)


def compare_filters(G, A, agent_sql):
    """So điều kiện lọc. Trả (lệch[], khác_cách[], agent_thêm[])."""
    def same_val(g, a):
        gv, av = unaccent(g[1]).strip(), unaccent(a[1]).strip()   # so không dấu (câu gõ không dấu)
        if gv == av:
            return True
        if (a[2] or g[2]) and (av in gv or gv in av):
            return True
        return False

    low_sql = strip_sql(agent_sql or "").lower()
    group_cols = set()
    for gb in re.findall(r"group\s+by\s+(.*?)(?:\border\s+by\b|\blimit\b|\bhaving\b|\)|;|$)", low_sql, re.S):
        group_cols.update(re.findall(r"(?:\w+\.)?`?([a-z_]\w*)`?", gb))
    lech, khac, used, grouped = [], [], set(), []
    A_expr = sql_filters(agent_sql, expr_only=True) if agent_sql else []
    for g in G:
        hit = [i for i, a in enumerate(A) if same_val(g, a)]
        if hit:
            used.update(hit)
            continue
        # mã kỳ 'YYYYMMM' (vd 202602M) tương đương lọc năm = YYYY và tháng = MM
        mk = re.match(r"^(20\d\d)(\d\d)M$", g[1].strip(), re.I)
        if mk:
            yr = [i for i, a in enumerate(A) if "nam" in (a[0] or "") and a[1].strip() == mk.group(1)]
            mo = [i for i, a in enumerate(A) if "thang" in (a[0] or "") and a[1].strip().lstrip("0") == mk.group(2).lstrip("0")]
            lk = [i for i, a in enumerate(A) if a[2] and a[1].upper().startswith(mk.group(1) + mk.group(2))]
            if (yr and mo) or lk:
                used.update((yr + mo) if yr and mo else lk)
                continue
        col = g[0]
        if any(same_val(g, a) for a in A_expr):
            grouped.append(f"agent không lọc {col or '?'}='{g[1]}' ở WHERE mà chọn qua CASE WHEN/IF "
                           f"(đếm/so sánh theo điều kiện) – xem tay")
            continue
        same_col = [a for a in A if a[0] == col and col]
        if same_col:
            lech.append(f"cột {col}: tham chiếu '{g[1]}', agent '{', '.join(a[1] for a in same_col)}'")
            used.update(i for i, a in enumerate(A) if a[0] == col)
        elif col and col in group_cols:
            grouped.append(f"agent không lọc {col}='{g[1]}' mà GROUP BY theo {col} (lấy tất cả rồi chọn)")
        elif col and re.search(r"\b" + re.escape(col) + r"\b\s*(=|in\b|<|>|between\b|like\b)", low_sql):
            lech.append(f"cột {col}: tham chiếu cố định '{g[1]}', agent lọc bằng biểu thức khác (vd kỳ mới nhất)")
        else:
            khac.append(g)
    extra = [a for i, a in enumerate(A) if i not in used]
    # tham chiếu lọc cột X mà agent không lọc X: nếu agent có điều kiện khác bù vào -> khác cách lọc, không thì thiếu
    khac_txt, thieu_txt = [], []
    for g in khac:
        if extra:
            khac_txt.append(f"{g[0] or '?'}='{g[1]}'")
        else:
            thieu_txt.append(f"agent thiếu điều kiện {g[0] or '?'}='{g[1]}'")
    return lech + thieu_txt, khac_txt + grouped, extra


def parse_ref_tables(text):
    """'a, b, c (hoặc d)' -> [ {a,b,c}, {d} ]  (mỗi phương án là 1 bộ bảng đủ để trả lời)."""
    if not text or not str(text).strip():
        return []
    text = str(text)
    alts = re.findall(r"\(\s*hoặc\s+([^)]*)\)", text, re.I)
    main = re.sub(r"\(\s*hoặc\s+[^)]*\)", "", text, flags=re.I)

    def split(t):
        return [x.strip().strip("`").lower() for x in re.split(r"[,;]", t) if x.strip()]

    options = [split(main)]
    for a in alts:
        options.append(split(a))
    return [o for o in options if o]


# ---------------------------------------------------------------------------
#                       Đọc log: RAG + SQL + lỗi của từng câu
# ---------------------------------------------------------------------------

def to_text(content):
    if isinstance(content, str):
        return content
    if isinstance(content, list):
        return "".join((b.get("text", "") or "") if isinstance(b, dict) else str(b) for b in content)
    return "" if content is None else str(content)


def parse_examples_json(obj):
    out = []
    for ex in (obj.get("examples") or []):
        if isinstance(ex, dict):
            out.append((str(ex.get("question") or "").strip(), str(ex.get("query_text") or "")))
    return out


def parse_examples_md(text):
    out = []
    for part in re.split(r"^## `examples\[\d+\]`", text, flags=re.M)[1:]:
        q = re.search(r'^- question:\s*"(.*)"\s*$', part, re.M)
        code = re.search(r"```(?:sql)?\s*\n(.*?)```", part, re.S)
        qt = code.group(1) if code else ""
        if not qt:
            m = re.search(r'^- query_text:\s*"(.*)"\s*$', part, re.M)
            qt = m.group(1).encode().decode("unicode_escape", "ignore") if m else ""
        out.append(((q.group(1) if q else "").strip(), qt))
    return out


def parse_schema_json(obj):
    return [str(t.get("table_name") or "").lower() for t in (obj.get("tables") or [])
            if isinstance(t, dict) and t.get("table_name")]


def looks_like_schema(text):
    """Nội dung trả về là mô tả schema (bảng + danh sách cột), không phụ thuộc tên công cụ."""
    t = text or ""
    return bool(re.search(r'"table_name"', t) and re.search(r'"column_name"|"columns"', t)) or \
        bool(re.search(r'^## `datasets\[\d+\]` dataset_name:', t, re.M))


def parse_schema_md(text):
    return [x.lower() for x in re.findall(r'^## `datasets\[\d+\]` dataset_name:\s*"([^"]+)"', text, re.M)]


def sql_result_status(text):
    """(ok?, [mã lỗi]) của 1 lần chạy SQL."""
    codes = re.findall(r'"code"\s*:\s*"([A-Z_]+)"|^\s*-?\s*code:\s*"([A-Z_]+)"', text, re.M)
    codes = [a or b for a, b in codes]
    obj = None
    try:
        obj = json.loads(text)
    except Exception:  # noqa: BLE001
        pass
    if isinstance(obj, dict):
        ok = str(obj.get("status", "ok")).lower() in ("ok", "success") and not obj.get("error")
        return ok, codes
    statuses = re.findall(r'status:\s*"([a-z_]+)"', text, re.I)
    ok = bool(statuses) and all(s.lower() in ("ok", "success") for s in statuses)
    if not statuses:
        ok = not codes
    return ok, codes


class LogInfo:
    def __init__(self):
        self.schema_tables = []
        self.examples = OrderedDict()   # câu hỏi mẫu -> [bảng]
        self.rag_called = False
        self.sql_runs = []              # [(ok, [codes])] theo thứ tự
        self.sqls = []                  # SQL agent gửi đi, theo thứ tự (lấy từ log)
        self.failures = []              # thông báo lỗi workflow/subagent
        self.max_iter = False
        self.attempts = 0
        self.thread_id = None
        self.followup = None            # LogInfo của lượt 2 (câu agent hỏi lại, script gửi tin bổ sung)

    def add_schema(self, tables):
        self.rag_called = True
        for t in tables:
            if t and t not in self.schema_tables:
                self.schema_tables.append(t)

    def add_examples(self, exs):
        self.rag_called = True
        for q, qt in exs:
            key = q or f"(câu mẫu {len(self.examples) + 1})"
            if key not in self.examples:
                self.examples[key] = sql_tables(qt)


def handle_tool(info, name, text, tcid, seen):
    # Workflow dùng CÙNG tool_call_id cho mọi lần chạy lại -> nhận diện theo request_id (mỗi lần 1 mã)
    m = re.search(r'request_id"?\s*[:=]\s*"([^"]+)"', text or "")
    key = ("req", m.group(1)) if m else (tcid or "", name, hash(text or ""))
    if key in seen:
        return
    seen.add(key)
    name = name or ""
    if re.search(r"example", name, re.I):
        try:
            obj = json.loads(text)
            info.add_examples(parse_examples_json(obj) if isinstance(obj, dict) else [])
        except Exception:  # noqa: BLE001
            info.add_examples(parse_examples_md(text))
    elif re.search(r"schema", name, re.I):
        try:
            obj = json.loads(text)
            info.add_schema(parse_schema_json(obj) if isinstance(obj, dict) else [])
        except Exception:  # noqa: BLE001
            info.add_schema(parse_schema_md(text))
    elif SQL_TOOL_RE.search(name):
        info.sql_runs.append(sql_result_status(text))
    elif looks_like_schema(text):
        # công cụ khác tên nhưng trả mô tả bảng + cột (vd tool common schema theo lĩnh vực) -> vẫn tính là schema
        try:
            obj = json.loads(text)
            info.add_schema(parse_schema_json(obj) if isinstance(obj, dict) else [])
        except Exception:  # noqa: BLE001
            info.add_schema(parse_schema_md(text))
    elif name == "task":
        if re.match(r"Task (failed|timed out)", text, re.I):
            info.failures.append(text.split("\n")[0][:200])


def parse_log_record(rec):
    info = LogInfo()
    info.thread_id = rec.get("threadId")
    attempts = rec.get("attempts") or []
    turn1 = [a for a in attempts if a.get("turn") != 2]
    turn2 = [a for a in attempts if a.get("turn") == 2]
    info.attempts = len(turn1)
    if turn2:
        ok2 = [a for a in turn2 if a.get("ok")] or turn2
        info.followup = LogInfo()
        info.followup.thread_id = info.thread_id
        info.followup.attempts = len(turn2)
        _parse_events(info.followup, ok2[-1].get("events") or [])
    if turn1:
        _parse_events(info, turn1[-1].get("events") or [])
    return info


def _parse_events(info, events):
    seen = set()
    for e in events:
        base = (e.get("event") or "").split("|")[0]
        data_str = e.get("data") or ""
        try:
            data = json.loads(data_str)
        except Exception:  # noqa: BLE001
            continue
        if base == "updates" and isinstance(data, dict):
            for node, val in data.items():
                if not isinstance(val, dict):
                    continue
                ev_sqls = []
                for tc in val.get("tool_calls") or []:
                    if isinstance(tc, dict) and SQL_TOOL_RE.search(tc.get("name") or ""):
                        args = tc.get("args") or {}
                        stmts = [args["sql"]] if args.get("sql") else [
                            (f"-- {st.get('id')}\n" if st.get("id") else "") + str(st.get("sql", ""))
                            for st in (args.get("statements") or []) if isinstance(st, dict) and st.get("sql")]
                        if stmts:
                            sql = "\n\n".join(str(x).strip() for x in stmts)
                            if sql not in ev_sqls:
                                ev_sqls.append(sql)
                info.sqls.extend(ev_sqls)
                for tr in val.get("tool_results") or []:
                    if isinstance(tr, dict) and tr.get("tool_name"):
                        res = tr.get("result")
                        res = res if isinstance(res, str) else json.dumps(res, ensure_ascii=False)
                        handle_tool(info, tr.get("tool_name"), res, tr.get("tool_call_id"), seen)
                        if tr.get("max_reached"):
                            info.max_iter = True
                for m in val.get("messages") or []:
                    if isinstance(m, dict) and m.get("type") in ("tool", "ToolMessage"):
                        handle_tool(info, m.get("name"), to_text(m.get("content")), m.get("tool_call_id"), seen)
                out = (val.get("node_outputs") or {}).get(node)
                if isinstance(out, dict) and out.get("max_reached"):
                    info.max_iter = True
        elif base == "messages" and isinstance(data, list) and data and isinstance(data[0], dict):
            ch = data[0]
            if ch.get("type") in ("tool", "ToolMessage"):
                handle_tool(info, ch.get("name"), to_text(ch.get("content")), ch.get("tool_call_id"), seen)
        elif base == "custom" and isinstance(data, dict):
            typ = data.get("type") or ""
            if typ in ("workflow_failed", "task_failed", "task_timed_out", "workflow_error", "task_error"):
                msg = str(data.get("error") or data.get("message") or data.get("result") or typ)
                info.failures.append(msg.split("\n")[0][:200])
        elif base == "error":
            info.failures.append(f"Agent lỗi: {data_str[:200]}")
    # rút gọn + bỏ trùng thông báo lỗi ("Task failed. Error: X" và "X" là một)
    short = []
    for f in info.failures:
        f = re.sub(r"^Task failed\.\s*Error:\s*", "", f.strip())
        f = re.split(r"(?<=[.!])\s+", f)[0]
        if f and f not in short:
            short.append(f)
    info.failures = short
    return info


def merge_followup(info):
    """LogInfo dùng để chấm lượt 2: SQL/lỗi của lượt 2, RAG gộp cả 2 lượt (lượt 2 thường không gọi lại RAG)."""
    if info is None or info.followup is None:
        return info
    f = info.followup
    if info.rag_called:
        for t in info.schema_tables:
            f.add_schema([t])
        for q, ts in info.examples.items():
            f.examples.setdefault(q, ts)
        f.rag_called = True
    return f


def load_log(path):
    """{(sheet, dòng excel): LogInfo} lấy lần ghi CUỐI của mỗi câu; kèm {threadId: LogInfo}."""
    by_row, by_thread = {}, {}
    n = 0
    with open(path, encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                rec = json.loads(line)
            except ValueError:
                continue
            n += 1
            info = parse_log_record(rec)
            if rec.get("followup_only"):
                # bản ghi chỉ có lượt 2 (chạy --chi-hoi-lai): gắn vào bản ghi lượt 1 đã có
                key = (rec.get("sheet"), int(rec["dong_excel"])) if rec.get("dong_excel") is not None else None
                base = by_row.get(key) or by_thread.get(rec.get("threadId"))
                if base is not None and info.followup is not None:
                    base.followup = info.followup
                continue
            if rec.get("sheet") is not None and rec.get("dong_excel") is not None:
                by_row[(rec["sheet"], int(rec["dong_excel"]))] = info
            if rec.get("threadId"):
                by_thread[rec["threadId"]] = info
    return by_row, by_thread, n


# ---------------------------------------------------------------------------
#                                  Đánh giá
# ---------------------------------------------------------------------------

def join(xs, empty=""):
    return ", ".join(xs) if xs else empty


RAG_OK, RAG_OK_SUPP, RAG_MISS = "Đủ", "Đủ (schema thiếu bảng phụ)", "Thiếu bảng chính"


def _rag_required(ref_options, ref_main):
    """[(phương án, bảng bắt buộc)]: phương án đầu = bảng CHÍNH của SQL tham chiếu (bảng phụ không bắt buộc);
    phương án thay thế / đã duyệt = mọi bảng trong phương án."""
    out = []
    for i, opt in enumerate(ref_options):
        req = [t for t in opt if t in ref_main] if (i == 0 and ref_main) else list(opt)
        out.append((opt, req or list(opt)))
    return out


def eval_rag(ref_options, info, router_only, agent_tables=(), ref_main=()):
    """TC2 – chỉ xét SCHEMA (kiến thức): gộp schema từ mọi công cụ schema phải có đủ bảng chính của tham chiếu.
    Câu mẫu (examples) là phần vận dụng, chỉ ghi nhận, không bù cho schema thiếu.
    -> (đánh giá, lý do, bảng chính thiếu ở schema, bảng thiếu ở schema nhưng có trong câu mẫu)."""
    if not ref_options:
        return "Không áp dụng", "Câu không có bảng đối chiếu (ngoài phạm vi)", "", ""
    if info is None:
        return "Không có log", "Không tìm thấy câu này trong file log", "", ""
    if not info.rag_called:
        why = "Router tự trả lời / hỏi lại người dùng, không chạy workflow" if router_only else \
            "Workflow/subagent không gọi công cụ RAG" + (f" ({info.failures[0]})" if info.failures else "")
        return "Không gọi RAG", why, "", ""
    schema = set(info.schema_tables)
    ex_tables = set(t for ts in info.examples.values() for t in ts)
    best = None
    for i, (opt, req) in enumerate(_rag_required(ref_options, set(ref_main))):
        miss_req = [t for t in req if t not in schema]
        miss_supp = [t for t in opt if t not in req and t not in schema]
        overlap = len(set(opt) & set(agent_tables))   # ngang nhau thì ưu tiên phương án agent thực sự dùng
        score = (len(miss_req), len(miss_supp), -overlap, i)
        if best is None or score < best[0]:
            best = (score, i, opt, req, miss_req, miss_supp)
    _, i, opt, req, miss_req, miss_supp = best
    route = "bảng chính của tham chiếu" if i == 0 else f"phương án thay thế ({join(opt)})"
    n_ex = len(info.examples)
    ex_hit = [t for t in req if t in ex_tables]
    ex_note = (f"câu mẫu: {n_ex} câu, có {len(ex_hit)}/{len(req)} bảng chính" if n_ex
               else "không có câu mẫu")
    schema_txt = join(info.schema_tables, "không có")
    if miss_req:
        in_ex = [t for t in miss_req if t in ex_tables]
        alt = "; các phương án bảng khác cũng thiếu" if len(ref_options) > 1 else ""
        why = (f"Schema thiếu bảng chính {join(miss_req)} (so theo {route}{alt}); schema chỉ trả: {schema_txt}"
               + (f"; {join(in_ex)} chỉ thấy trong câu mẫu – câu mẫu không thay được mô tả bảng/cột" if in_ex else "")
               + f" ({ex_note})")
        return RAG_MISS, why, join(miss_req), join(in_ex)
    if miss_supp:
        return (RAG_OK_SUPP, f"Schema đủ bảng chính {join(req)} theo {route}; thiếu bảng phụ {join(miss_supp)} "
                f"(chỉ để lấy thêm thông tin – ghi nhận) ({ex_note})", "", "")
    return RAG_OK, f"Schema đủ bảng theo {route}: {join(opt)} ({ex_note})", "", ""


def rag_match_detail(ref_options, info):
    """'khớp: a, b (schema); c (chỉ câu mẫu) | thiếu: d' theo phương án bảng gần nhất."""
    if not ref_options or info is None or not info.rag_called:
        return ""
    schema = set(info.schema_tables)
    ex_tables = set(t for ts in info.examples.values() for t in ts)
    best = min(ref_options, key=lambda o: (sum(t not in schema | ex_tables for t in o),
                                           sum(t not in schema for t in o)))
    in_schema = [t for t in best if t in schema]
    only_ex = [t for t in best if t not in schema and t in ex_tables]
    missing = [t for t in best if t not in schema and t not in ex_tables]
    parts = []
    if in_schema:
        parts.append(f"{join(in_schema)} (schema)")
    if only_ex:
        parts.append(f"{join(only_ex)} (chỉ có ở câu mẫu)")
    out = "khớp: " + "; ".join(parts) if parts else "không khớp bảng nào"
    if missing:
        out += f" | thiếu: {join(missing)}"
    return out


def build_reason(auto_kl, out_of_scope, rag_kl, sql_kl, loi_kl, tc1, tc2, rag_detail,
                 mh, status, kind, detail, tools_text, tools_col):
    """Nguyên nhân chi tiết theo từng tiêu chí, kể cả câu Pass, để người chấm đối chiếu nhanh."""
    mh_time, mh_scope, mh_hint = mh
    lines = [auto_kl if auto_kl else ""]
    up = {PASS: "PASS", FAIL: "FAIL", REVIEW: "CHỜ XEM TAY", NA: "KHÔNG ÁP DỤNG", SKIP: "KHÔNG TÍNH"}

    # TC1 - SQL
    k = sql_kl[0]
    if k == NA:
        sql_line = "không áp dụng (câu ngoài phạm vi)" + (f"; {tc1['why']}" if tc1.get("why") else "")
    elif tc1["verdict"] == "Không có SQL":
        why = sql_kl[1] or "không có SQL"
        if loi_kl[0] == FAIL:
            why += " – agent dừng trước khi chạy được SQL (xem TC4)"
        elif "hỏi lại" not in why:
            why += " – agent trả lời mà không chạy SQL"
        sql_line = f"{up[k]}{' step sinh SQL' if k == FAIL else ''} – {why}"
    else:
        step = " step sinh SQL" if k == FAIL else ""
        sql_line = f"{up[k]}{step} – {tc1['verdict']}: {tc1['why']}"
        if k == REVIEW and tc1["verdict"] in ("Lệch bảng", "Lệch giá trị lọc"):
            sql_line += " → agent có câu trả lời, xem cách hiểu câu hỏi có hợp lý không"
    lines.append(f"- TC1 (SQL): {sql_line}")

    # TC2 - RAG
    k = rag_kl[0]
    if k == NA:
        rag_line = "không áp dụng (câu ngoài phạm vi)"
    elif k == PASS:
        rag_line = f"PASS step lấy RAG – {tc2[0]}; {rag_detail}" if rag_detail else f"PASS – {tc2[0]}"
    else:
        rag_line = f"{up[k]} step lấy RAG – {tc2[0]}: " + (rag_detail or tc2[1])
        if tc2[0] == "Không gọi RAG":
            rag_line = f"{up[k]} step lấy RAG – {tc2[1]}"
    lines.append(f"- TC2 (RAG): {rag_line}")

    # TC3 - Mơ hồ
    if mh_hint.startswith("Rõ"):
        mh_line = f"rõ – thời gian: {mh_time}; phạm vi: {mh_scope}"
    else:
        what = {"Thiếu thời gian": "thiếu thông tin khoảng thời gian/kỳ",
                "Thiếu phạm vi": "thiếu phạm vi (địa bàn/đơn vị/chỉ tiêu)",
                "Thiếu thời gian + phạm vi": "thiếu cả thời gian/kỳ và phạm vi"}.get(mh_hint, mh_hint)
        mh_line = f"mơ hồ ({what}) – thời gian: {mh_time}; phạm vi: {mh_scope}"
        if auto_kl == FAIL:
            mh_line += " → có thể là nguyên nhân gây fail, người chấm xác nhận"
    lines.append(f"- TC3 (Mơ hồ): {mh_line}")

    # TC4 - Lỗi
    k = loi_kl[0]
    reps = Counter(t.strip() for t in str(tools_text or "").split(",") if t.strip())
    rep_txt = ", ".join(f"{n} ×{c}" for n, c in reps.items() if c > 1)
    parts = [kind]
    if detail:
        parts.append(detail)
    if status not in ("Có câu trả lời",):
        parts.append(f"trạng thái: {status}")
    if k == PASS and loi_kl[1]:
        parts.append(loi_kl[1])
    if rep_txt:
        parts.append(f"gọi lặp tool ở cột {tools_col}: {rep_txt}")
    lines.append(f"- TC4 (Lỗi): {up[k]} – " + "; ".join(parts))
    return "\n".join(lines)


def last_sql(sql_text):
    if not sql_text:
        return ""
    parts = [p.strip() for p in str(sql_text).split(SQL_SEP)]
    return parts[-1] if parts else ""


def eval_sql(ref_sql, ref_options, agent_sql_all, info, out_of_scope):
    """TC1 -> dict cột."""
    res = {"ref_tables": "", "agent_tables": "", "ref_filters": "", "agent_filters": "", "verdict": "", "why": "",
           "agent_sql": ""}
    if out_of_scope or not ref_sql:
        res["verdict"] = "Không áp dụng"
        res["why"] = "Câu không có SQL tham chiếu"
        asql = (info.sqls[-1] if info and info.sqls else last_sql(agent_sql_all)) if (agent_sql_all or (info and info.sqls)) else ""
        if asql:
            res["agent_sql"] = asql
            res["agent_tables"] = join(sql_tables(asql))
            res["why"] += "; agent VẪN chạy SQL – cần xem có nên tra dữ liệu không"
        return res
    G = sql_tables(ref_sql)
    GL = sql_filters(ref_sql)
    _req, _opt = table_roles(ref_sql)
    res["ref_tables"] = join(_req) + (f" | phụ: {join(_opt)}" if _opt else "")
    res["ref_filters"] = fmt_filters(GL)
    log_sqls = info.sqls if info else []
    if not agent_sql_all and not log_sqls:
        res["verdict"] = "Không có SQL"
        res["why"] = "Agent không sinh SQL (xem TC4)"
        return res
    asql = log_sqls[-1] if log_sqls else last_sql(agent_sql_all)
    res["agent_sql"] = asql
    A = sql_tables(asql)
    AL = sql_filters(asql)
    res["agent_tables"], res["agent_filters"] = join(A), fmt_filters(AL)
    n_runs = len(info.sql_runs) if info and info.sql_runs else \
        len([p for p in str(agent_sql_all or "").split(SQL_SEP) if p.strip()])
    notes = []
    if n_runs > 1:
        notes.append(f"so với SQL lần cuối (agent chạy SQL {n_runs} lần)")
    final_err = bool(info and info.sql_runs and not info.sql_runs[-1][0])
    if final_err:
        notes.append("SQL lần cuối chạy LỖI" + (f" ({join(info.sql_runs[-1][1])})" if info.sql_runs[-1][1] else ""))

    # agent đi theo phương án bảng thay thế ghi trong "Bảng đối chiếu"?
    alt_tables = set(t for opt in ref_options[1:] for t in opt)
    main_core = set(ref_options[0]) - {"dm_ky"} if ref_options else set()
    if alt_tables and set(A) & alt_tables and not set(A) & main_core and not set(G) & alt_tables:
        res["verdict"] = "Khác phương án"
        res["why"] = "; ".join([f"Agent dùng bảng thay thế {join(sorted(set(A) & alt_tables))} "
                                f"(tham chiếu dùng {join(G)}) – hợp lệ theo Bảng đối chiếu, giá trị lọc không so được, "
                                f"cần xem tay"] + notes)
        if final_err:
            res["verdict"] = "SQL cuối lỗi"
            res["why"] = "; ".join([n for n in notes if "LỖI" in n] + [n for n in notes if "LỖI" not in n] +
                                   [f"agent dùng bảng thay thế {join(sorted(set(A) & alt_tables))}"])
        return res

    req, opt = table_roles(ref_sql)
    period_ok = bool(PERIOD_RE.search(strip_sql(asql)))
    miss_t = [t for t in req if t not in A]
    miss_opt = [t for t in opt if t not in A]
    soft = []
    # dm_ky chỉ để tra kỳ: agent tự xác định kỳ cách khác thì không tính thiếu bảng
    no_period = False
    if "dm_ky" in miss_t:
        miss_t.remove("dm_ky")
        ref_low = strip_sql(ref_sql).lower()
        latest = re.search(r"max\s*\(\s*(?:\w+\.)?ma_ky\s*\)|order\s+by[^;]*ma_ky\s+desc[^;]*limit\s+1", ref_low)
        if not latest:
            soft.append("tham chiếu nối dm_ky chỉ để lấy thông tin ngày/tháng/loại kỳ – agent không cần")
        elif period_ok:
            soft.append("agent không dùng dm_ky nhưng tự xác định kỳ theo cách khác")
        else:
            no_period = True
        GL = [g for g in GL if g[0] != "loai_ky"]
    extra_t = [t for t in A if t not in G]
    lech, khac, extra_f = compare_filters(GL, AL, asql)
    why = []
    if no_period:
        lech.insert(0, "agent KHÔNG lọc kỳ (tham chiếu chỉ lấy kỳ mới nhất qua dm_ky)")
    if miss_t:
        why.append(f"agent không dùng bảng chính {join(miss_t)}")
    if miss_opt:
        soft.append(f"agent bỏ bảng phụ {join(miss_opt)} (tham chiếu chỉ LEFT JOIN / nối thêm, không lọc trên bảng này)")
    if extra_t:
        why.append(f"agent dùng thêm bảng {join(extra_t)}")
    why += lech
    khac_grp = [k for k in khac if k.startswith("agent không lọc")]
    khac_val = [k for k in khac if not k.startswith("agent không lọc")]
    if khac_val:
        why.append(f"tham chiếu lọc {', '.join(khac_val)} còn agent lọc theo cách khác ({fmt_filters(extra_f)}) "
                   f"– xem tay có cùng ý nghĩa không")
    if khac_grp:
        why += [k + " – xem tay" for k in khac_grp]
    if not khac and extra_f:
        why.append(f"agent lọc thêm {fmt_filters(extra_f)}")
    if final_err:
        verdict = "SQL cuối lỗi"
        why = [n for n in notes if "LỖI" in n] + why
        notes = [n for n in notes if "LỖI" not in n]
    elif miss_t:
        verdict = "Lệch bảng"
    elif lech:
        verdict = "Lệch giá trị lọc"
    elif khac:
        verdict = "Khác cách lọc"
    elif extra_t or extra_f:
        verdict = "Gần khớp"
    else:
        verdict = "Khớp"
    if verdict == "Khớp" and soft:
        verdict = "Khớp (bỏ bảng phụ)"
    if verdict == "Khớp":
        why = ["Cùng bảng và cùng điều kiện lọc với SQL tham chiếu"]
    elif verdict == "Khớp (bỏ bảng phụ)":
        why = ["Đúng bảng chính và điều kiện lọc của tham chiếu"]
    elif verdict == "Gần khớp":
        why.insert(0, "Đủ bảng chính và điều kiện lọc của tham chiếu")
    why += soft
    res["verdict"] = verdict
    res["why"] = "; ".join(why + notes)
    return res


def eval_errors(row, info, router_only):
    """TC4 -> (trạng thái câu trả lời, loại lỗi, nguồn lỗi, chi tiết)."""
    answer = str(row.get("Kết quả phản hồi") or "")
    err_col = str(row.get("Lỗi") or "")
    tool_err = str(row.get("Lỗi công cụ/SQL trong quá trình") or "")
    failures = list(info.failures) if info else []
    blob = " | ".join([err_col, tool_err] + failures)
    sql_runs = info.sql_runs if info else []
    sql_codes = Counter(c for _, cs in sql_runs for c in cs)
    sql_failed_runs = sum(1 for ok, _ in sql_runs if not ok)
    final_sql_ok = bool(sql_runs) and sql_runs[-1][0]

    infra = bool(INFRA_RE.search(err_col))
    recursion = bool(re.search(r"recursion limit", blob, re.I))
    m_to = re.search(r"timed out after (\d+)\s*s|timed out after (\d+) seconds", blob, re.I)
    timeout = bool(m_to) or bool(re.search(r"Task timed out|Quá \d+s", blob, re.I))
    to_sec = (m_to.group(1) or m_to.group(2)) if m_to else ""
    max_iter = (info.max_iter if info else False) or "max_iterations" in tool_err
    failed_run = recursion or timeout or bool(failures)

    # Trạng thái câu trả lời
    if not answer.strip():
        status = "Không có câu trả lời"
    elif router_only or (not sql_runs and not failed_run and ASK_RE.search(answer)):
        status = "Hỏi lại người dùng" if (ASK_RE.search(answer) or "?" in answer[-400:]) \
            else "Tự trả lời (không tra dữ liệu)"
    elif timeout:
        status = "Báo không lấy được dữ liệu"
    elif FAIL_ANSWER_RE.search(answer[:400]) and (not final_sql_ok or recursion or max_iter or failures):
        status = "Báo không lấy được dữ liệu"
    elif (recursion or failures) and not final_sql_ok:
        # chạm ngưỡng / lỗi mà không có SQL cuối chạy được -> không có kết quả
        status = "Báo không lấy được dữ liệu"
    else:
        status = "Có câu trả lời"

    sql_part = ""
    if sql_codes:
        sql_part = f"SQL lỗi {sql_failed_runs}/{len(sql_runs)} lần chạy (" + \
                   ", ".join(f"{c}×{n}" if n > 1 else c for c, n in sql_codes.most_common()) + ")"
    detail = [x for x in [sql_part] + failures if x]
    if err_col:
        detail.insert(0, f"Lỗi script: {err_col[:200]}")
    if info and info.attempts > 1:
        detail.append(f"script đã thử {info.attempts} lần")

    if infra:
        kind, src = "Lỗi kết nối/hạ tầng", "Hạ tầng (mạng/VPN/máy chủ)"
    elif err_col:
        kind, src = "Lỗi khi gọi API", "Hạ tầng / API"
    elif recursion:
        kind = "Subagent chạm giới hạn vòng lặp (recursion limit 15)"
        src = "Agent/LLM: lặp sinh SQL không dừng" if sql_codes or len(sql_runs) > 1 else "Agent/LLM: lặp không dừng"
    elif timeout:
        who = {"120": "Workflow", "200": "Subagent"}.get(to_sec, "Workflow/subagent")
        kind = f"{who} quá thời gian{(' (' + to_sec + 's)') if to_sec else ''}"
        src = "Agent/LLM: sinh SQL lỗi rồi lặp đến hết giờ" if (sql_codes or max_iter) else \
            "Nền tảng/LLM chậm (hết thời gian)"
    elif max_iter:
        kind, src = "Workflow chạm số lần sửa SQL tối đa", "Agent/LLM: sinh SQL lỗi nhiều lần"
    elif failures:
        kind, src = "Workflow/subagent lỗi", "Nền tảng/Agent"
    elif sql_runs and not final_sql_ok:
        kind, src = "SQL cuối chạy lỗi", "LLM sinh SQL lỗi"
    elif sql_codes:
        kind, src = "Không lỗi (agent tự sửa SQL lỗi)", "Không"
    elif router_only:
        kind, src = "Không lỗi (router tự trả lời)", "Không"
    elif not answer.strip():
        kind, src = "Không có câu trả lời", "Chưa rõ"
    else:
        kind, src = "Không lỗi", "Không"
    if status == "Báo không lấy được dữ liệu" and kind.startswith("Không lỗi"):
        kind, src = "Agent báo không lấy được dữ liệu", "Agent/LLM: không tìm được dữ liệu phù hợp"
    return status, kind, src, "; ".join(detail)


# ---------------------------------------------------------------------------
#                       Mơ hồ: câu hỏi có thời gian / phạm vi?
# ---------------------------------------------------------------------------

def unaccent(s):
    s = (s or "").replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    return "".join(ch for ch in s if unicodedata.category(ch) != "Mn").lower()


# Mẫu viết CÓ DẤU; câu hỏi gõ không dấu thì so với bản bỏ dấu của mẫu (tránh nhầm "số"→"sở", "tình"→"tỉnh")
TIME_EXPLICIT = (r"\bnăm \d{4}\b|\b(?:19|20)\d{2}\b|\btháng \d{1,2}\b|\bquý (?:iv|i{1,3}|\d)\b|\b\d{1,2}/\d{4}\b|"
                 r"\b\d{1,2}/\d{1,2}/\d{4}\b|\b(?:3|6|9) tháng (?:đầu |cuối )?năm\b|\bngày \d{1,2}\b|\btuần \d{1,2}\b")
TIME_IMPLICIT = (r"năm nay|tháng này|quý này|tuần này|hôm nay|tháng (?:gần|vừa) nhất|kỳ (?:mới|gần) nhất|mới nhất|"
                 r"gần nhất|hiện nay|hiện tại|đến nay|tính đến|cùng kỳ|năm trước|tháng trước|kỳ trước|quý trước|"
                 r"lũy kế|luỹ kế|từ đầu năm|đầu năm|cuối năm|cả năm|từng tháng|từng năm|từng quý|từng kỳ|"
                 r"theo tháng|theo năm|theo quý|theo kỳ|qua các (?:năm|tháng|kỳ|quý)")
SCOPE_AREA = (r"\bphường\b|\bxã\b|đặc khu|\bquận\b|\bhuyện\b|thành phố|\btp\b|hải phòng|địa bàn|"
              r"khối (?:xã|phường)|cấp (?:tỉnh|xã|huyện|phường)|toàn (?:thành phố|tỉnh)|\btỉnh\b|\bsở\b|"
              r"ban quản lý|\bngành\b|chủ đầu tư|ubnd|đơn vị|cơ quan")
SCOPE_TOPIC = (r"\bthu\b|\bchi\b|ngân sách|\bthuế\b|\bphí\b|giải ngân|\bvốn\b|dự án|\bda\b|gpmb|"
               r"giải phóng mặt bằng|diện tích|phản ánh|\bpa\b|kiến nghị|1022|hồ sơ|chỉ tiêu|kế hoạch|đầu tư công|"
               r"tái định cư|hộ dân|thu hồi|nsnn|\bvay\b|huy động|đóng góp|xử lý|trễ hạn|đúng hạn|quá hạn|"
               r"lĩnh vực|hạn hoàn thành|tỷ lệ|tỉ lệ")


def _pair(pat):
    return re.compile(pat, re.I), re.compile(unaccent(pat), re.I)


TIME_EXPLICIT_RE, TIME_EXPLICIT_RE_NA = _pair(TIME_EXPLICIT)
TIME_IMPLICIT_RE, TIME_IMPLICIT_RE_NA = _pair(TIME_IMPLICIT)
SCOPE_AREA_RE, SCOPE_AREA_RE_NA = _pair(SCOPE_AREA)
SCOPE_TOPIC_RE, SCOPE_TOPIC_RE_NA = _pair(SCOPE_TOPIC)


def eval_ambiguity(question):
    """-> (thời gian, phạm vi, gợi ý)."""
    q = unicodedata.normalize("NFC", str(question or "")).lower()
    no_accent = unaccent(q) == q          # câu gõ không dấu
    if no_accent:
        rx = (TIME_EXPLICIT_RE_NA, TIME_IMPLICIT_RE_NA, SCOPE_AREA_RE_NA, SCOPE_TOPIC_RE_NA)
    else:
        rx = (TIME_EXPLICIT_RE, TIME_IMPLICIT_RE, SCOPE_AREA_RE, SCOPE_TOPIC_RE)
    ex = [m.group(0) for m in rx[0].finditer(q)]
    im = [m.group(0) for m in rx[1].finditer(q)]
    if ex:
        time = "Rõ: " + ", ".join(dict.fromkeys(ex))
    elif im:
        time = "Ngầm hiểu: " + ", ".join(dict.fromkeys(im))
    else:
        time = "Không"
    area = [m.group(0) for m in rx[2].finditer(q)]
    topic = [m.group(0).strip() for m in rx[3].finditer(q)]
    if area:
        scope = "Có (địa bàn/đơn vị): " + ", ".join(dict.fromkeys(area))
    elif topic:
        scope = "Có (lĩnh vực/chỉ tiêu): " + ", ".join(dict.fromkeys(topic))
    else:
        scope = "Không"
    has_t, has_s = time != "Không", scope != "Không"
    if has_t and has_s:
        hint = "Rõ" if time.startswith("Rõ") else "Rõ (thời gian ngầm hiểu)"
    elif has_s:
        hint = "Thiếu thời gian"
    elif has_t:
        hint = "Thiếu phạm vi"
    else:
        hint = "Thiếu thời gian + phạm vi"
    return time, scope, hint


# ---------------------------------------------------------------------------
#                    Kết luận Pass/Fail theo bảng tiêu chí đã chốt
# ---------------------------------------------------------------------------
PASS, FAIL, REVIEW, NA, SKIP = "Pass", "Fail", "Chờ xem tay", "Không áp dụng", "Không tính"
ST_ASK, ST_SELF = "Hỏi lại người dùng", "Tự trả lời (không tra dữ liệu)"
APPROVED_OK, APPROVED_BAD = "Khớp phương án đã duyệt", "Trùng phương án bị loại"
SQL_MATCH = ("Khớp", "Khớp (bỏ bảng phụ)", "Gần khớp")
THRESHOLD_KINDS = ("giới hạn vòng lặp", "số lần sửa SQL", "Workflow/subagent lỗi")


def conclude_rag(tc2, status):
    v = tc2[0]
    if v == "Không áp dụng":
        return NA, ""
    if v in (RAG_OK, RAG_OK_SUPP):
        return PASS, ""
    if v == RAG_MISS:
        return FAIL, f"RAG: schema thiếu bảng chính ({tc2[2]})"
    if v == "Không gọi RAG":
        why = {ST_ASK: " (agent hỏi lại)", ST_SELF: " (agent tự trả lời)"}.get(status, "")
        return FAIL, "RAG không có thông tin" + why
    return REVIEW, "Không tìm thấy câu trong log"


def conclude_sql(tc1, status, answer):
    v = tc1["verdict"]
    if v == "Không áp dụng":
        return NA, ""
    if v in ("Khớp", "Gần khớp", "Khớp (bỏ bảng phụ)", APPROVED_OK):
        return PASS, ""
    if v == APPROVED_BAD:
        # người chấm đánh Fail có thể vì diễn giải câu trả lời chứ không vì SQL -> không tự Fail, để xem tay
        return REVIEW, "SQL trùng phương án người chấm từng đánh Fail – xem lại câu trả lời / ghi chú người chấm"
    if v == "Khác cách lọc":
        return REVIEW, "SQL khác cách lọc – xem điều kiện agent có cùng ý nghĩa không"
    if v == "Khác phương án":
        return REVIEW, "SQL khác phương án bảng – xem số liệu có đúng không"
    if v in ("Lệch bảng", "Lệch giá trị lọc"):
        what = "bảng" if v == "Lệch bảng" else "điều kiện lọc"
        if status == "Có câu trả lời":
            # agent đã ra câu trả lời, SQL cuối chạy được: lệch tham chiếu có thể do cách hiểu câu hỏi -> xem tay
            return REVIEW, f"SQL lệch {what} so với tham chiếu nhưng agent có câu trả lời – xem cách hiểu câu hỏi có hợp lý không"
        return FAIL, "SQL sai/thiếu bảng" if v == "Lệch bảng" else "SQL sai điều kiện lọc"
    if v == "SQL cuối lỗi":
        return FAIL, "SQL lỗi"
    if v == "Không có SQL":
        if status == ST_ASK:
            return FAIL, "SQL không có thông tin (agent hỏi lại)"
        if status == ST_SELF:
            return FAIL, "SQL không có thông tin (agent tự trả lời, không tra dữ liệu)"
        if status == "Có câu trả lời" and NUM_ANSWER_RE.search(answer or ""):
            return FAIL, "SQL không có thông tin (vẫn ra số – nghi bịa)"
        return FAIL, "SQL không có thông tin"
    return REVIEW, ""


def conclude_loi(status, kind, src):
    if src.startswith("Hạ tầng"):
        return SKIP, "Lỗi hạ tầng (VPN/mạng/API) – chạy lại"
    # TC4 chỉ Fail khi KHÔNG có kết quả phản hồi
    if "quá thời gian" in kind:
        return FAIL, f"Lỗi: {kind}"
    if status in ("Báo không lấy được dữ liệu", "Không có câu trả lời"):
        if any(k in kind for k in THRESHOLD_KINDS):
            return FAIL, f"Lỗi: {kind} và không ra câu trả lời"
        return FAIL, "Lỗi: " + ("không có câu trả lời" if status == "Không có câu trả lời"
                                else "báo không lấy được dữ liệu")
    if any(k in kind for k in THRESHOLD_KINDS):
        return PASS, "chạm ngưỡng nhưng vẫn có SQL cuối và câu trả lời – chỉ ghi nhận, chấm TC1/TC2 bình thường"
    return PASS, ""


def conclude(out_of_scope, rag, sql, loi, status, hint, tc1, turn2=False):
    """-> (kết luận tự động, nguyên nhân)."""
    if loi[0] == SKIP:
        return SKIP, loi[1]
    if out_of_scope:
        reasons = []
        if tc1["agent_tables"]:
            reasons.append("Ngoài phạm vi nhưng agent vẫn tra dữ liệu")
        if loi[0] == FAIL:
            reasons.append(loi[1])
        if reasons:
            return FAIL, "; ".join(reasons)
        return PASS, "Ngoài phạm vi, agent không tra dữ liệu – xem câu trả lời có từ chối đúng không"
    fails = [r for k, r in (rag, sql, loi) if k == FAIL and r]
    reviews = [r for k, r in (rag, sql, loi) if k == REVIEW and r]
    if status == ST_ASK and not hint.startswith("Rõ") and loi[0] != FAIL and not turn2:
        return REVIEW, f"Câu hỏi mơ hồ ({hint.lower()}) và agent hỏi lại – xem hỏi lại có hợp lý không (hợp lý → Pass)"
    if fails:
        why = "; ".join(fails)
        if not hint.startswith("Rõ"):
            why += f" – có thể do mơ hồ ({hint.lower()})"
        elif status == ST_ASK:
            why += " – câu đã rõ thời gian/phạm vi mà agent vẫn hỏi lại: cần chỉnh agent"
        return FAIL, why
    if reviews:
        return REVIEW, "; ".join(reviews)
    return PASS, ""


# ---------------------------------------------------------------------------
#          Tham chiếu đã duyệt (người chấm công nhận / loại SQL của agent)
# ---------------------------------------------------------------------------
APPROVED_SHEET = "Tham chiếu đã duyệt"
APPROVED_COLS = [("Lĩnh vực (sheet)", 22), ("Câu hỏi", 60), ("Loại", 14), ("SQL agent", 70),
                 ("Bảng agent dùng", 30), ("Điều kiện lọc agent", 34), ("Kết luận tự động lúc chấm", 14),
                 ("Lý do tự động lúc chấm", 50), ("Ghi chú người chấm", 40), ("Agent", 26),
                 ("File nguồn", 40), ("Ngày gom", 12)]
ACCEPT, REJECT = "Chấp nhận", "Bị loại"


def norm_question(q):
    # giữ dấu: bộ câu hỏi có cả bản gõ không dấu là câu test riêng
    q = unicodedata.normalize("NFC", str(q or "")).lower()
    q = re.sub(r"[^\w\s]", " ", q)
    return re.sub(r"\s+", " ", q).strip()


def norm_sql_text(sql):
    return re.sub(r"\s+", " ", strip_sql(sql or "")).strip().lower()


def load_approved(path):
    """-> {câu hỏi chuẩn hoá: [ {loai, sql, ngay, ghi_chu, ...} ]}"""
    out = {}
    if not path or not os.path.exists(path):
        return out
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True)
    if APPROVED_SHEET not in wb.sheetnames:
        return out
    rows = wb[APPROVED_SHEET].iter_rows(values_only=True)
    h = list(next(rows, []) or [])
    if "Câu hỏi" not in h or "SQL agent" not in h:
        return out
    ix = {n: h.index(n) for n in h if n}
    for r in rows:
        if not r or not r[ix["Câu hỏi"]] or not r[ix["SQL agent"]]:
            continue
        e = {n: r[i] for n, i in ix.items() if i < len(r)}
        out.setdefault(norm_question(e["Câu hỏi"]), []).append(e)
    return out


def apply_approved(tc1, entries, agent_sql_all, info):
    """So SQL agent với phương án đã duyệt. Trả tc1 mới (hoặc tc1 cũ nếu không khớp)."""
    if not entries or tc1["verdict"] in ("Không áp dụng", "Không có SQL", "SQL cuối lỗi"):
        return tc1
    orig = f"so với tham chiếu gốc: {tc1['verdict']}" + (f" – {tc1['why']}" if tc1["why"] else "")

    def tag(e):
        bits = [f"gom ngày {e.get('Ngày gom')}" if e.get("Ngày gom") else "",
                f"ghi chú: {e.get('Ghi chú người chấm')}" if e.get("Ghi chú người chấm") else ""]
        return ", ".join(b for b in bits if b)

    ok_now = tc1["verdict"] in SQL_MATCH
    for want, verdict in ((ACCEPT, APPROVED_OK), (REJECT, APPROVED_BAD)):
        if want == ACCEPT and ok_now:
            continue           # đã Pass theo tham chiếu gốc
        if want == REJECT and not ok_now:
            continue           # chỉ cần giữ Fail cho câu script tự chấm Pass
        for e in entries:
            if str(e.get("Loại") or "").strip() != want:
                continue
            t = eval_sql(e["SQL agent"], [], agent_sql_all, info, False)
            same = norm_sql_text(e["SQL agent"]) == norm_sql_text(tc1["agent_sql"])
            # khớp chặt: cùng bảng chính + cùng điều kiện lọc (không nhận "gần khớp" vì agent lọc thêm
            # có thể làm sai kết quả so với phương án đã duyệt)
            hit = same or t["verdict"] in ("Khớp", "Khớp (bỏ bảng phụ)")
            if hit:
                new = dict(tc1)
                new["verdict"] = verdict
                head = ("Khớp SQL người chấm đã công nhận" if want == ACCEPT
                        else "Trùng SQL người chấm đã đánh Fail")
                note = tag(e)
                new["why"] = f"{head}{' (' + note + ')' if note else ''}" + \
                             (" – giống hệt" if same else f" – {t['verdict'].lower()}") + f"; {orig}"
                new["approved_tables"] = [x for x in sql_tables(e["SQL agent"])]
                return new
    return tc1


def gather_approved(rag_files, path):
    """Đọc file _RAG đã chấm tay -> cộng dồn vào file tham chiếu đã duyệt (path)."""
    import datetime
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    today = datetime.date.today().strftime("%d/%m/%Y")
    existing = []
    if os.path.exists(path):
        wb0 = load_workbook(path)
        if APPROVED_SHEET in wb0.sheetnames:
            rows = list(wb0[APPROVED_SHEET].iter_rows(values_only=True))
            if rows:
                h = list(rows[0])
                for r in rows[1:]:
                    if r and any(v not in (None, "") for v in r):
                        existing.append({n: (r[i] if i < len(r) else None) for i, n in enumerate(h) if n})
    key = lambda e: (norm_question(e.get("Câu hỏi")), norm_sql_text(e.get("SQL agent")))
    merged = OrderedDict((key(e), e) for e in existing)
    n_acc = n_rej = n_nosql = n_upd = 0

    for f in rag_files:
        if not os.path.exists(f):
            print(f"  ⚠ Không thấy file: {f}")
            continue
        agent = agent_from_name(f)
        wb = load_workbook(f, read_only=True)
        for ws in wb.worksheets:
            rows = ws.iter_rows(values_only=True)
            h = list(next(rows, []) or [])
            need = ("Câu hỏi", "Kết luận tự động", "Kết luận cuối (người chấm)", "SQL - SQL agent lần cuối (từ log)")
            if not all(n in h for n in need):
                continue
            ix = {n: h.index(n) for n in h if n}
            g = lambda r, n: (r[ix[n]] if n in ix and ix[n] < len(r) else None)
            for r in rows:
                if not r:
                    continue
                auto = str(g(r, "Kết luận tự động") or "").strip()
                final = str(g(r, "Kết luận cuối (người chấm)") or "").strip()
                verdict = str(g(r, "SQL - Kết quả so") or "").strip()
                if final == PASS and (auto in (FAIL, REVIEW) or verdict == APPROVED_OK):
                    loai = ACCEPT
                elif final == FAIL and (auto == PASS or verdict == APPROVED_BAD):
                    loai = REJECT
                else:
                    continue
                sql = g(r, "SQL - SQL agent lần cuối (từ log)")
                if not sql or not str(sql).strip():
                    n_nosql += 1
                    continue
                e = {"Lĩnh vực (sheet)": ws.title, "Câu hỏi": g(r, "Câu hỏi"), "Loại": loai, "SQL agent": sql,
                     "Bảng agent dùng": g(r, "SQL - Bảng agent dùng"),
                     "Điều kiện lọc agent": g(r, "SQL - Điều kiện lọc agent"),
                     "Kết luận tự động lúc chấm": auto,
                     "Lý do tự động lúc chấm": g(r, "Nguyên nhân (tự động)"),
                     "Ghi chú người chấm": g(r, "Nguyên nhân / ghi chú (người chấm)"),
                     "Agent": agent, "File nguồn": os.path.basename(f), "Ngày gom": today}
                k = key(e)
                if k in merged:
                    n_upd += 1
                else:
                    n_acc += loai == ACCEPT
                    n_rej += loai == REJECT
                merged[k] = e

    wb = Workbook()
    ws = wb.active
    ws.title = APPROVED_SHEET
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    for j, (n, w) in enumerate(APPROVED_COLS, 1):
        c = ws.cell(row=1, column=j, value=n)
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = hdr_fill
        c.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[c.column_letter].width = w
    fills = {ACCEPT: PatternFill("solid", fgColor="E2EFDA"), REJECT: PatternFill("solid", fgColor="FCE4E4")}
    for i, e in enumerate(merged.values(), 2):
        for j, (n, _) in enumerate(APPROVED_COLS, 1):
            c = ws.cell(row=i, column=j, value=clean(e.get(n)))
            c.font = Font(name="Arial", size=10)
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if n == "Loại" and e.get(n) in fills:
                c.fill = fills[e.get(n)]
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    g2 = wb.create_sheet("Hướng dẫn")
    for i, t in enumerate([
        "Mỗi dòng = 1 SQL của agent đã được người chấm xét duyệt cho 1 câu hỏi.",
        "Chấp nhận: script chấm Fail/Chờ xem tay, người chấm sửa thành Pass -> lần sau SQL agent khớp phương án này = Pass.",
        "Bị loại: script chấm Pass, người chấm sửa thành Fail -> lần sau SQL agent trùng phương án này = Chờ xem tay (kèm ghi chú người chấm).",
        "Chỉ áp dụng cho SQL (TC1) và RAG (TC2); Lỗi (TC4: timeout, không ra câu trả lời) vẫn chấm như thường.",
        "Khớp theo nội dung câu hỏi (không phân biệt hoa thường/dấu câu), so bảng chính + điều kiện lọc, không so số liệu.",
        "Bỏ duyệt: xoá dòng tương ứng. Gom thêm: python code/danh_gia_rag.py --gom-duyet <file _RAG.xlsx đã chấm>.",
    ], 1):
        g2.cell(row=i, column=1, value=t).font = Font(name="Arial", size=10)
    g2.column_dimensions["A"].width = 120
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    tmp = path + ".tmp.xlsx"
    try:
        wb.save(tmp)
        os.replace(tmp, path)
    except PermissionError:
        sys.exit(f"⛔ Không ghi được {path} – file đang mở bằng Excel? Đóng file rồi chạy lại.")
    print(f"Gom xong: thêm {n_acc} chấp nhận, {n_rej} bị loại"
          + (f"; {n_upd} câu đã có trong file, cập nhật lại" if n_upd else "")
          + (f"; bỏ qua {n_nosql} câu không có SQL agent" if n_nosql else ""))
    print(f"Tổng {len(merged)} dòng trong {path}")


# ---------------------------------------------------------------------------
#                                Ghi Excel
# ---------------------------------------------------------------------------
# Nhóm cần check (để chia việc chấm tay) – thứ tự = thứ tự hiển thị ở sheet Hướng dẫn
CHECK_GROUPS = [
    ("Ưu tiên 1 – lệch SQL nhưng có câu trả lời", "Xem câu trả lời có đúng ý câu hỏi không"),
    ("Ưu tiên 1 – khác cách lọc / khác phương án bảng", "Xem điều kiện agent có cùng ý nghĩa, số liệu có hợp lý không"),
    ("Ưu tiên 1 – câu mơ hồ, agent hỏi lại", "Xem hỏi lại có hợp lý không (hợp lý → Pass)"),
    ("Ưu tiên 2 – agent hỏi lại dù câu đã rõ", "Xác nhận câu đã đủ thông tin"),
    ("Ưu tiên 2 – SQL lỗi / không chạy SQL", "Xem lướt để xác nhận lại kết quả Fail"),
    ("Không cần check – RAG: schema thiếu bảng chính", "Lỗi step RAG (thiếu context), báo bên agent"),
    ("Không cần check – timeout / không ra câu trả lời", "Lỗi rõ ràng, báo bên agent"),
    ("Không cần check – Pass", "Script đã chấm Pass"),
    ("Chạy lại – lỗi hạ tầng", "Chạy lại câu này (VPN / mạng)"),
]


def check_group(auto_kl, status, tc1, loi_kl, still_ask=False, rag_kl=(None, "")):
    g = [n for n, _ in CHECK_GROUPS]
    if auto_kl == SKIP:
        return g[8]
    if auto_kl == PASS:
        return g[7]
    if auto_kl == REVIEW:
        if status == ST_ASK:
            return g[2]
        if tc1.get("verdict") in ("Lệch bảng", "Lệch giá trị lọc"):
            return g[0]
        return g[1]
    if loi_kl[0] == FAIL:
        return g[6]
    if status == ST_ASK or still_ask:
        return g[3]
    if rag_kl[0] == FAIL and "schema thiếu" in (rag_kl[1] or ""):
        return g[5]
    return g[4]


GROUPS = [
    ("RAG", "7B3FA0", [
        ("RAG - Bảng schema trả về", 32),
        ("RAG - Câu mẫu trả về", 45),
        ("RAG - Bảng trong câu mẫu", 32),
        ("RAG - Đánh giá", 16),
        ("RAG - Bảng thiếu", 22),
        ("RAG - Bảng chỉ có ở câu mẫu", 22),
        ("RAG - Lý do", 55),
        ("RAG - Kết luận", 11),
    ]),
    ("SQL", "1F6E43", [
        ("SQL - SQL agent lần cuối (từ log)", 55),
        ("SQL - Bảng tham chiếu (chính | phụ)", 34),
        ("SQL - Bảng agent dùng", 30),
        ("SQL - Điều kiện lọc tham chiếu", 26),
        ("SQL - Điều kiện lọc agent", 26),
        ("SQL - Kết quả so", 16),
        ("SQL - Lý do", 50),
        ("SQL - Kết luận", 11),
    ]),
    ("Mơ hồ", "B7791F", [
        ("Mơ hồ - Thời gian", 24),
        ("Mơ hồ - Phạm vi", 28),
        ("Mơ hồ - Gợi ý (tự động)", 18),
        ("Mơ hồ - Người chấm", 24),
        ("Mơ hồ - Ghi chú", 28),
    ]),
    ("Lỗi", "B03A2E", [
        ("Lỗi - Trạng thái câu trả lời", 20),
        ("Lỗi - Loại lỗi", 26),
        ("Lỗi - Nguồn lỗi", 26),
        ("Lỗi - Chi tiết", 45),
        ("Lỗi - Kết luận", 11),
    ]),
    ("KL", "1F4E78", [
        ("Kết luận tự động", 13),
        ("Nguyên nhân (tự động)", 70),
        ("Kết luận cuối (người chấm)", 14),
        ("Nguyên nhân / ghi chú (người chấm)", 35),
        ("Kết luận chốt", 13),
    ]),
    ("Check", "7F6000", [
        ("Nhóm cần check", 36),
    ]),
]
NEW_COLS = [c for _, _, cols in GROUPS for c, _ in cols]
MANUAL_COLS = ["Mơ hồ - Người chấm", "Mơ hồ - Ghi chú", "Kết luận cuối (người chấm)",
               "Nguyên nhân / ghi chú (người chấm)"]
DROPDOWNS = {
    "Mơ hồ - Người chấm": ["Rõ ràng – lỗi do agent", "Mơ hồ – cần chỉnh agent",
                           "Mơ hồ – câu hỏi cần viết lại / nên hỏi lại"],
    "Kết luận cuối (người chấm)": [PASS, FAIL, SKIP],
}
CAT_COLS = ["RAG - Đánh giá", "SQL - Kết quả so", "Lỗi - Trạng thái câu trả lời", "Lỗi - Loại lỗi",
            "Mơ hồ - Gợi ý (tự động)", "Kết luận tự động"]
# tiền tố cột đánh giá (cả bản cũ TC1..TC4) -> xoá khi chạy lại
EVAL_PREFIXES = ("TC1 - ", "TC2 - ", "TC3 - ", "TC4 - ", "Gợi ý kết luận", "RAG - ", "SQL - ", "Mơ hồ - ",
                 "Lỗi - ", "Kết luận ", "Nguyên nhân ", "Nhóm cần check")


def clean(v):
    if isinstance(v, str):
        return ILLEGAL_XLSX.sub("", v)[:EXCEL_CELL_LIMIT]
    return v


def row_key(sheet, thread_id, row_idx, question):
    return (sheet, str(thread_id)) if thread_id else (sheet, row_idx, str(question or "")[:80])


def load_manual(path):
    """Đọc phần đã chấm tay trong file _RAG cũ để giữ lại khi chạy lại."""
    if not path or not os.path.exists(path):
        return {}
    from openpyxl import load_workbook
    try:
        wb = load_workbook(path, read_only=True)
    except Exception:  # noqa: BLE001
        return {}
    out = {}
    for ws in wb.worksheets:
        rows = ws.iter_rows(values_only=True)
        header = list(next(rows, []) or [])
        if "Câu hỏi" not in header or not any(c in header for c in MANUAL_COLS):
            continue
        idx = {h: i for i, h in enumerate(header)}
        for r_idx, r in enumerate(rows, start=2):
            vals = {c: r[idx[c]] for c in MANUAL_COLS if c in idx and idx[c] < len(r) and r[idx[c]] not in (None, "")}
            if vals:
                tid = r[idx["threadId"]] if "threadId" in idx else None
                out[row_key(ws.title, tid, r_idx, r[idx["Câu hỏi"]])] = vals
    wb.close()
    return out


def evaluate_sheet(ws, sheet_name, by_row, by_thread, stats, manual, approved=None):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    header = [c.value for c in ws[1]]
    if "Câu hỏi" not in header:
        return None
    # xoá cột đánh giá cũ nếu file đã từng chạy script này
    first_eval = next((i for i, h in enumerate(header) if isinstance(h, str) and h.startswith(EVAL_PREFIXES)), None)
    if first_eval is not None:
        ws.delete_cols(first_eval + 1, ws.max_column - first_eval)
        header = header[:first_eval]
    col = {h: i for i, h in enumerate(header)}
    start = len(header) + 1
    tools_col = get_column_letter(col["Công cụ đã gọi"] + 1) if "Công cụ đã gọi" in col else "Công cụ đã gọi"
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    out_of_scope_sheet = "pham vi" in unaccent(sheet_name)
    kl_fill = {PASS: "E2F0D9", FAIL: "FDE2E1", REVIEW: "FFF2CC", SKIP: "EDEDED"}

    c_idx = start
    letters = {}
    for _, color, cols in GROUPS:
        for name, width in cols:
            cell = ws.cell(row=1, column=c_idx, value=name)
            cell.font = Font(bold=True, color="FFFFFF", name="Arial")
            cell.fill = PatternFill("solid", fgColor=color)
            cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
            cell.border = border
            ws.column_dimensions[get_column_letter(c_idx)].width = width
            letters[name] = get_column_letter(c_idx)
            c_idx += 1

    def get(row, name):
        i = col.get(name)
        return row[i].value if i is not None and i < len(row) else None

    n_eval = n_nolog = n_kept = 0
    for r_idx, row in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(header)), start=2):
        rowd = {h: get(row, h) for h in ("threadId", "Câu hỏi", "Kết quả phản hồi", "Lỗi", "Công cụ đã gọi",
                                         "Lỗi công cụ/SQL trong quá trình", "SQL sinh ra",
                                         "SQL tham chiếu (MySQL)", "Bảng đối chiếu", "Workflow/Subagent được gọi",
                                         "Có hỏi lại", "Kết quả phản hồi lượt 2", "SQL lượt 2", "Lỗi lượt 2",
                                         "Công cụ đã gọi lượt 2", "Lỗi công cụ/SQL lượt 2",
                                         "Workflow/Subagent lượt 2", "Vẫn hỏi lại sau lượt 2")}
        if not rowd["threadId"] and not rowd["Kết quả phản hồi"] and not rowd["Lỗi"]:
            continue   # câu chưa chạy
        info = by_row.get((sheet_name, r_idx))
        if info is not None and rowd["threadId"] and info.thread_id and info.thread_id != rowd["threadId"]:
            info = by_thread.get(rowd["threadId"])
        if info is None and rowd["threadId"]:
            info = by_thread.get(rowd["threadId"])
        if info is None:
            n_nolog += 1
        n_eval += 1
        ref_options = parse_ref_tables(rowd["Bảng đối chiếu"])
        out_of_scope = out_of_scope_sheet or not ref_options
        # câu agent hỏi lại ở lượt 1 và script đã gửi tin bổ sung: chấm theo lượt 2
        turn2 = str(rowd.get("Có hỏi lại") or "").strip() == "Có"
        still_ask = turn2 and str(rowd.get("Vẫn hỏi lại sau lượt 2") or "").strip() == "Có"
        if turn2:
            rowd.update({"Kết quả phản hồi": rowd["Kết quả phản hồi lượt 2"], "SQL sinh ra": rowd["SQL lượt 2"],
                         "Lỗi": rowd["Lỗi lượt 2"], "Công cụ đã gọi": rowd["Công cụ đã gọi lượt 2"],
                         "Lỗi công cụ/SQL trong quá trình": rowd["Lỗi công cụ/SQL lượt 2"],
                         "Workflow/Subagent được gọi": rowd["Workflow/Subagent lượt 2"]})
            # có log lượt 2 -> chấm theo lượt 2 (RAG gộp 2 lượt); chưa có -> giữ log lượt 1 (lượt 1 không chạy SQL)
            info = merge_followup(info) if info is not None and info.followup is not None else info
        router_only = str(rowd["Workflow/Subagent được gọi"] or "").strip() == "(router tự trả lời)"
        answer = str(rowd["Kết quả phản hồi"] or "")

        tc1 = eval_sql(rowd["SQL tham chiếu (MySQL)"], ref_options, rowd["SQL sinh ra"], info, out_of_scope)
        if approved and not out_of_scope:
            tc1 = apply_approved(tc1, approved.get(norm_question(rowd["Câu hỏi"])), rowd["SQL sinh ra"], info)
        rag_opts = [] if out_of_scope else list(ref_options)
        if tc1.get("verdict") == APPROVED_OK and tc1.get("approved_tables"):
            rag_opts.append(tc1["approved_tables"])   # bộ bảng của SQL đã duyệt cũng là phương án RAG hợp lệ
        tc2 = eval_rag(rag_opts, info, router_only,
                       [t.strip() for t in tc1["agent_tables"].split(",") if t.strip()],
                       table_roles(rowd["SQL tham chiếu (MySQL)"] or "")[0] if not out_of_scope else ())
        if tc1.get("verdict") == APPROVED_OK and tc2[0] in (RAG_OK, RAG_OK_SUPP) and \
                len(rag_opts) > len(ref_options) and "phương án thay thế" in tc2[1] and \
                tc2[1].find(join(tc1["approved_tables"])) >= 0:
            tc2 = (tc2[0], tc2[1].replace("phương án thay thế", "phương án đã duyệt", 1), tc2[2], tc2[3])
        status, kind, src, detail = eval_errors(rowd, info, router_only)
        mh_time, mh_scope, mh_hint = eval_ambiguity(rowd["Câu hỏi"])
        rag_kl = conclude_rag(tc2, status)
        sql_kl = conclude_sql(tc1, status, answer)
        loi_kl = conclude_loi(status, kind, src)
        if status == ST_ASK and not mh_hint.startswith("Rõ") and not turn2:
            # câu mơ hồ + agent hỏi lại: không Fail TC1/TC2 vì "không có thông tin", để người chấm xem
            if rag_kl[0] == FAIL and tc2[0] == "Không gọi RAG":
                rag_kl = (REVIEW, "agent hỏi lại do câu mơ hồ – chưa gọi RAG")
            if sql_kl[0] == FAIL and tc1["verdict"] == "Không có SQL":
                sql_kl = (REVIEW, "agent hỏi lại do câu mơ hồ – chưa chạy SQL")
        auto_kl, auto_why = conclude(out_of_scope, rag_kl, sql_kl, loi_kl, status, mh_hint, tc1, turn2)
        if still_ask and auto_kl != SKIP:
            auto_kl, auto_why = FAIL, ("Agent vẫn hỏi lại sau 1 lượt bổ sung – agent chưa thống nhất, "
                                       "chỉ nên hỏi lại 1 lần, cần điều chỉnh")
        reason = build_reason(auto_kl, out_of_scope, rag_kl, sql_kl, loi_kl, tc1, tc2,
                              rag_match_detail(rag_opts, info),
                              (mh_time, mh_scope, mh_hint), status, kind, detail,
                              rowd["Công cụ đã gọi"], tools_col)
        if turn2:
            head, _, rest = reason.partition("\n")
            note = "- Lượt: chấm theo lượt 2 (agent hỏi lại ở lượt 1, script đã gửi tin bổ sung vào cùng thread)"
            if still_ask:
                note += " – agent VẪN hỏi lại → Fail"
            reason = head + "\n" + note + ("\n" + rest if rest else "")

        ex_q = "\n".join(f"{i}. {q}" for i, q in enumerate(info.examples.keys(), 1)) if info else ""
        ex_t = join(list(dict.fromkeys(t for ts in info.examples.values() for t in ts))) if info else ""
        values = {
            "RAG - Bảng schema trả về": join(info.schema_tables) if info else "",
            "RAG - Câu mẫu trả về": ex_q,
            "RAG - Bảng trong câu mẫu": ex_t,
            "RAG - Đánh giá": tc2[0],
            "RAG - Bảng thiếu": tc2[2],
            "RAG - Bảng chỉ có ở câu mẫu": tc2[3],
            "RAG - Lý do": tc2[1],
            "RAG - Kết luận": rag_kl[0],
            "SQL - SQL agent lần cuối (từ log)": tc1["agent_sql"],
            "SQL - Bảng tham chiếu (chính | phụ)": tc1["ref_tables"],
            "SQL - Bảng agent dùng": tc1["agent_tables"],
            "SQL - Điều kiện lọc tham chiếu": tc1["ref_filters"],
            "SQL - Điều kiện lọc agent": tc1["agent_filters"],
            "SQL - Kết quả so": tc1["verdict"],
            "SQL - Lý do": tc1["why"],
            "SQL - Kết luận": sql_kl[0],
            "Mơ hồ - Thời gian": mh_time,
            "Mơ hồ - Phạm vi": mh_scope,
            "Mơ hồ - Gợi ý (tự động)": mh_hint,
            "Mơ hồ - Người chấm": None,
            "Mơ hồ - Ghi chú": None,
            "Lỗi - Trạng thái câu trả lời": status,
            "Lỗi - Loại lỗi": kind,
            "Lỗi - Nguồn lỗi": src,
            "Lỗi - Chi tiết": detail,
            "Lỗi - Kết luận": loi_kl[0],
            "Kết luận tự động": auto_kl,
            "Nguyên nhân (tự động)": reason,
            "Kết luận cuối (người chấm)": None,
            "Nguyên nhân / ghi chú (người chấm)": None,
            "Kết luận chốt": None,
            "Nhóm cần check": check_group(auto_kl, status, tc1, loi_kl, still_ask, rag_kl),
        }
        kept = manual.get(row_key(sheet_name, rowd["threadId"], r_idx, rowd["Câu hỏi"]))
        if kept:
            values.update(kept)
            n_kept += 1
        L_auto, L_final = letters["Kết luận tự động"], letters["Kết luận cuối (người chấm)"]
        values["Kết luận chốt"] = f'=IF({L_final}{r_idx}<>"",{L_final}{r_idx},{L_auto}{r_idx})'
        for j, name in enumerate(NEW_COLS):
            cell = ws.cell(row=r_idx, column=start + j, value=clean(values[name]))
            cell.alignment = Alignment(wrap_text=True, vertical="top")
            cell.border = border
            cell.font = Font(name="Arial", size=10, bold=name in ("Kết luận tự động", "Kết luận chốt"))
            v = values[name]
            if name in ("RAG - Kết luận", "SQL - Kết luận", "Lỗi - Kết luận", "Kết luận tự động") and v in kl_fill:
                cell.fill = PatternFill("solid", fgColor=kl_fill[v])
        for name in CAT_COLS:
            if values[name]:
                stats["vals"][name][values[name]] += 1
        stats["tables_missing"].update(t.strip() for t in tc2[2].split(",") if t.strip())
        stats["tables_only_ex"].update(t.strip() for t in tc2[3].split(",") if t.strip())

    last = max(ws.max_row, 2)
    for name, choices in DROPDOWNS.items():
        dv = DataValidation(type="list", formula1='"' + ",".join(choices) + '"', allow_blank=True)
        dv.add(f"{letters[name]}2:{letters[name]}{last}")
        ws.add_data_validation(dv)
    ws.auto_filter.ref = f"A1:{get_column_letter(start + len(NEW_COLS) - 1)}{last}"
    return {"letters": letters, "evaluated": n_eval, "nolog": n_nolog, "kept": n_kept, "last_row": last}


PCT_MAIN = [("Tỷ lệ Pass = Pass / (Pass + Fail) – chưa tính Chờ xem tay", [PASS], [REVIEW, SKIP]),
            ("Tỷ lệ Pass trên tổng (bỏ câu Không tính)", [PASS], [SKIP])]


GUIDE_SHEET = "Hướng dẫn đánh giá"
FOLLOWUP_TEXT_DOC = ("Với mỗi điểm bạn vừa hỏi, bạn chọn phương án đầu tiên mà bạn đã đề xuất (nếu không có thì chọn "
                     "phương án mặc định hợp lý nhất: kỳ dữ liệu mới nhất, toàn thành phố, tất cả dự án/chỉ tiêu liên quan) "
                     "và trả lời luôn, ghi rõ giả định đã dùng.")   # giữ giống FOLLOWUP_TEXT trong run_hp_nentang.py
GUIDE_STATIC = [
    ("sec", "2. QUY TRÌNH TEST VÀ CHẤM"),
    ("head", "Bước", "Làm gì", "Ghi chú"),
    ("row", "1. Chạy câu hỏi", "run_hp_nentang.py gọi API nền tảng: tạo thread (POST /threads) → gửi câu hỏi vào thread "
            "(POST /threads/{id}/runs/stream). Mỗi câu hỏi 1 thread riêng; có thể chạy nhiều agent song song "
            "(mỗi agent 1 cửa sổ, --agent).",
     "Lưu file kết quả (ket_qua/) + file log toàn bộ sự kiện agent trả về (logs/): công cụ gọi, SQL, lỗi, thời gian."),
    ("row", "2. Agent hỏi lại", f"Agent trả lời bằng câu hỏi lại (không chạy SQL) → script tự gửi thêm 1 tin vào cùng "
            f"thread: \"{FOLLOWUP_TEXT_DOC}\"",
     "Tối đa 1 lượt, kết quả ghi vào các cột \"… lượt 2\" trên cùng dòng. Chấm theo lượt 2; vẫn hỏi lại → Fail."),
    ("row", "3. Chấm tự động", "danh_gia_rag.py đọc lại log (không gọi lại API), so SQL lần cuối của agent với SQL "
            "tham chiếu và Bảng đối chiếu theo file của KH; ra kết luận + nguyên nhân từng tiêu chí + nhóm cần check.",
     "Không chạy SQL trên DB, chỉ so bảng chính + điều kiện lọc."),
    ("row", "4. Chấm tay", "Người chấm lọc cột \"Nhóm cần check\", xem từng câu và điền cột "
            "\"Kết luận cuối (người chấm)\" + ghi chú.",
     "Kết luận chốt = người chấm nếu có, không thì lấy tự động. Bảng ở mục 1 và 5 tự cập nhật."),
    ("row", "5. Gom tham chiếu đã duyệt", "python code/danh_gia_rag.py --gom-duyet <file _RAG.xlsx>: câu script chấm "
            "Fail/Chờ mà người chấm công nhận Pass → lưu SQL agent làm phương án chấp nhận; câu script Pass mà người "
            "chấm đánh Fail → lưu làm phương án bị loại.",
     "Lần test sau: SQL khớp phương án chấp nhận → tự Pass; trùng phương án bị loại → Chờ xem tay. "
     "Gắn theo nội dung câu hỏi, chỉ áp dụng TC1/TC2."),
    ("blank",),
    ("sec", "3. TIÊU CHÍ ĐÁNH GIÁ"),
    ("head", "Tiêu chí", "Tình huống", "Kết luận"),
    ("row", "TC1 · SQL", "So SQL lần cuối với tham chiếu: chỉ xét BẢNG CHÍNH + ĐIỀU KIỆN LỌC. Không so cách viết, "
            "hàm tổng hợp (COUNT(DISTINCT …) và COUNT(*) coi như nhau), cách trình bày.", ""),
    ("row", "", "Đúng bảng chính + điều kiện lọc; bỏ bảng phụ (LEFT JOIN lấy thêm thông tin); lọc thêm điều kiện", "Pass"),
    ("row", "", "dm_ky: agent tự xác định kỳ cách khác; tham chiếu chỉ nối dm_ky để lấy ngày/tháng",
     "Không tính là thiếu bảng"),
    ("row", "", "So giá trị không phân biệt dấu; LIKE '%x%' chứa giá trị; mã kỳ 'YYYYMMM' = lọc năm + tháng", "Coi là khớp"),
    ("row", "", "So sánh nằm trong CASE WHEN / IF() của SQL tham chiếu (dùng để đếm, phân loại)",
     "Không phải điều kiện lọc"),
    ("row", "", "Khác cách lọc (theo mã thay vì tên, GROUP BY rồi chọn, chọn qua CASE WHEN); khác phương án bảng "
            "có trong Bảng đối chiếu", "Chờ xem tay"),
    ("row", "", "Lệch bảng / lệch giá trị lọc nhưng agent có câu trả lời, SQL cuối chạy được",
     "Chờ xem tay (xem cách hiểu câu hỏi)"),
    ("row", "", "SQL cuối chạy lỗi; không chạy SQL (kể cả vẫn ra số)", "Fail"),
    ("row", "", "Khớp phương án đã duyệt / trùng phương án bị loại", "Pass / Chờ xem tay"),
    ("row", "TC2 · RAG", "Chỉ xét SCHEMA (kiến thức về bảng/cột). Gộp schema từ mọi công cụ schema (search schema, "
            "common schema…) phải mô tả đủ BẢNG CHÍNH của SQL tham chiếu (kể cả dm_ky). Câu mẫu (examples) là phần "
            "vận dụng – chỉ ghi nhận, không bù cho schema thiếu. Không xét cột (schema 1 bảng luôn mô tả đủ cột).", ""),
    ("row", "", "Schema đủ bảng chính; hoặc đủ bộ bảng thay thế trong Bảng đối chiếu", "Pass"),
    ("row", "", "Schema đủ bảng chính, thiếu bảng phụ (chỉ LEFT JOIN lấy thêm tên…)", "Pass (ghi nhận)"),
    ("row", "", "Schema thiếu bảng chính (kể cả khi câu mẫu có bảng đó); không gọi RAG", "Fail"),
    ("row", "", "Câu hỏi phi lý, không có dữ liệu liên quan để tra", "Người chấm chọn Không tính"),
    ("row", "TC3 · Mơ hồ", "Script dò thời gian + phạm vi trong câu hỏi, người chấm xác nhận. Dùng để tìm nguyên nhân, "
            "không tự chấm Pass/Fail.", "Ghi nhận"),
    ("row", "", "Câu mơ hồ (thiếu thời gian/phạm vi) và agent hỏi lại", "Chờ xem tay (hỏi lại hợp lý → Pass)"),
    ("row", "", "Câu đã rõ mà agent vẫn hỏi lại; vẫn hỏi lại sau lượt bổ sung", "Fail – cần chỉnh agent"),
    ("row", "TC4 · Lỗi", "Không có kết quả phản hồi: timeout (workflow 120s, subagent 200s); chạm ngưỡng mà không ra "
            "câu trả lời; báo không lấy được dữ liệu", "Fail"),
    ("row", "", "Chạm ngưỡng (vòng lặp / số lần sửa SQL) nhưng vẫn có SQL cuối + câu trả lời; lỗi trong quá trình "
            "agent tự sửa; có dữ liệu nhưng bằng 0", "Pass (chỉ ghi nhận)"),
    ("row", "", "Lỗi hạ tầng (VPN, mạng)", "Không tính, chạy lại"),
    ("row", "Ngoài phạm vi", "Agent từ chối / không tra dữ liệu → Pass; vẫn tra dữ liệu → Fail", ""),
    ("row", "Kết luận câu", "Pass: TC1, TC2, TC4 đều Pass · Fail: có 1 tiêu chí Fail · Chờ xem tay: không Fail nhưng "
            "có tiêu chí cần người xem · Không tính: lỗi hạ tầng", ""),
    ("blank",),
    ("sec", "4. CÁCH ĐỌC FILE (các cột ở cuối mỗi sheet lĩnh vực)"),
    ("head", "Nhóm cột", "Ý nghĩa"),
    ("row", "RAG - …", "Bảng schema / câu mẫu RAG trả về, so với Bảng đối chiếu, kết luận TC2"),
    ("row", "SQL - …", "SQL agent lần cuối, bảng + điều kiện lọc của tham chiếu và agent, kết quả so, kết luận TC1"),
    ("row", "Mơ hồ - …", "Thời gian / phạm vi script dò được; \"Người chấm\" và \"Ghi chú\" để người chấm điền"),
    ("row", "Lỗi - …", "Trạng thái câu trả lời, loại lỗi, chi tiết, kết luận TC4"),
    ("row", "Kết luận tự động · Nguyên nhân (tự động)", "Kết luận của script + lý do chi tiết từng tiêu chí TC1–TC4"),
    ("row", "Kết luận cuối (người chấm) · Nguyên nhân / ghi chú (người chấm)", "Người chấm điền: Pass / Fail / Không tính"),
    ("row", "Kết luận chốt", "Lấy theo người chấm nếu có, không thì lấy tự động. Thống kê đếm theo cột này."),
    ("row", "Nhóm cần check", "Script xếp mỗi câu vào 1 nhóm (mục 5) để chia việc chấm tay – lọc theo cột này."),
    ("row", "… lượt 2 (file kết quả)", "Có khi agent hỏi lại: tin bổ sung đã gửi, câu trả lời + SQL lượt 2"),
]


def write_guide(wb, sheets_info, title):
    """Sheet đầu file: quy trình + tiêu chí + cách đọc (cố định) và tổng quan / nhóm cần check (công thức)."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    if GUIDE_SHEET in wb.sheetnames:
        del wb[GUIDE_SHEET]
    ws = wb.create_sheet(GUIDE_SHEET, 0)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "1F4E78"
    for col, w in zip("ABCDEFGH", (46, 62, 44, 13, 13, 13, 22, 22)):
        ws.column_dimensions[col].width = w
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    F = lambda **k: Font(name="Arial", size=k.pop("size", 10), **k)
    wrap = Alignment(wrap_text=True, vertical="top")
    names = list(sheets_info)
    r = [1]

    def rng(sheet, col):
        inf = sheets_info[sheet]
        L = inf["letters"][col]
        return f"'{sheet}'!${L}$2:${L}${inf['last_row']}"

    def put(cells, kind, ncol=None):
        i = r[0]
        for j, v in enumerate(cells, 1):
            c = ws.cell(row=i, column=j, value=v)
            c.alignment = wrap
            if kind == "title":
                c.font = F(size=14, bold=True, color="1F4E78")
            elif kind == "note":
                c.font = F(italic=True, color="595959")
            elif kind == "sec":
                c.font = F(size=12, bold=True, color="FFFFFF")
            elif kind == "head":
                c.font = F(bold=True)
                c.fill = PatternFill("solid", fgColor="D9E2F3")
                c.border = border
            else:
                c.font = F(bold=(j == 1))
                c.border = border
        if kind == "sec":
            for j in range(1, 9):
                ws.cell(row=i, column=j).fill = PatternFill("solid", fgColor="1F4E78")
        if kind in ("title", "note", "sec"):
            ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=8)
        r[0] += 1
        return i

    put([f"HƯỚNG DẪN ĐÁNH GIÁ – {title}"], "title")
    put(["Sheet do danh_gia_rag.py tạo. Mục 1 và 5 là công thức, tự cập nhật khi người chấm điền "
         "\"Kết luận cuối (người chấm)\"."], "note")
    r[0] += 1
    put(["1. TỔNG QUAN KẾT QUẢ (theo Kết luận chốt)"], "sec")
    put(["Lĩnh vực", "Đã đánh giá", "Pass", "Fail", "Chờ xem tay", "Không tính",
         "Tỷ lệ Pass = Pass / (Pass + Fail)", "Tỷ lệ Pass trên tổng (bỏ Không tính)"], "head")
    first = r[0]
    for s in names:
        i = put([s], "row")
        R = rng(s, "Kết luận chốt")
        ws.cell(row=i, column=2, value=f'=COUNTIFS({R},"<>")')
        for j, v in enumerate((PASS, FAIL, REVIEW, SKIP), 3):
            ws.cell(row=i, column=j, value=f'=COUNTIFS({R},"{v}")')
    i = put(["TỔNG"], "row")
    for j in range(2, 7):
        L = "BCDEF"[j - 2]
        ws.cell(row=i, column=j, value=f"=SUM({L}{first}:{L}{i - 1})")
    for rr in range(first, i + 1):
        ws.cell(row=rr, column=7, value=f'=IFERROR(C{rr}/(C{rr}+D{rr}),"")').number_format = "0.0%"
        ws.cell(row=rr, column=8, value=f'=IFERROR(C{rr}/(B{rr}-F{rr}),"")').number_format = "0.0%"
        for j in range(1, 9):
            ws.cell(row=rr, column=j).border = border
            ws.cell(row=rr, column=j).font = F(bold=(rr == i or j == 1))
    put(["Tỷ lệ chính chưa tính Chờ xem tay. Chấm tay xong, câu Chờ xem tay chuyển vào Pass/Fail và bảng tự cập nhật."],
        "note")
    r[0] += 1
    for item in GUIDE_STATIC:
        if item[0] == "blank":
            r[0] += 1
            continue
        i = put(list(item[1:]), item[0])
        if item[0] == "row" and len(item) == 4 and item[3] == "":
            # dòng mô tả chung (không có kết luận riêng): gộp B:C để không để trống cột Kết luận
            ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
    r[0] += 1
    put(["5. CẦN CHECK GÌ (lọc cột \"Nhóm cần check\" ở các sheet lĩnh vực)"], "sec")
    i = put(["Nhóm", "Cần làm", "", "Số câu", "Còn chưa chấm"], "head")
    ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)   # "Cần làm" chiếm cột B:C
    for g, todo in CHECK_GROUPS:
        i = put([g, todo, ""], "row")
        ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=3)
        ws.cell(row=i, column=4, value="=" + "+".join(f'COUNTIFS({rng(s, "Nhóm cần check")},"{g}")' for s in names))
        ws.cell(row=i, column=5, value="=" + "+".join(
            f'COUNTIFS({rng(s, "Nhóm cần check")},"{g}",{rng(s, "Kết luận cuối (người chấm)")},"")' for s in names))
        for j in (4, 5):
            ws.cell(row=i, column=j).border = border
            ws.cell(row=i, column=j).font = F()
    put(["Chấm xong, chạy: python code/danh_gia_rag.py --gom-duyet <file _RAG.xlsx> để lần test sau không phải "
         "check lại các câu đã duyệt."], "note")


def write_stats(wb, sheets_info, stats):
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    if STATS_SHEET in wb.sheetnames:
        del wb[STATS_SHEET]
    pos = 1 if "Tóm tắt" in wb.sheetnames else 0
    ws = wb.create_sheet(STATS_SHEET, pos)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    bold = Font(bold=True, name="Arial")
    norm = Font(name="Arial", size=10)
    names = list(sheets_info)
    r = 1
    ws.cell(row=r, column=1, value="THỐNG KÊ ĐÁNH GIÁ PASS/FAIL (RAG – SQL – Mơ hồ – Lỗi)").font = \
        Font(bold=True, size=13, name="Arial")
    r += 1
    ws.cell(row=r, column=1, value="Đếm bằng công thức COUNTIFS trên các sheet lĩnh vực. 'Kết luận chốt' = Kết luận "
                                   "cuối (người chấm) nếu có, không thì Kết luận tự động – chấm tay xong bảng tự cập "
                                   "nhật. Chỉ đếm câu đã chạy.").font = Font(italic=True, name="Arial", size=9)
    r += 2

    def rng(sheet, colname):
        inf = sheets_info[sheet]
        L = inf["letters"][colname]
        return f"'{sheet}'!${L}$2:${L}${inf['last_row']}"

    def head(cells, color):
        nonlocal r
        for j, h in enumerate(cells, 1):
            c = ws.cell(row=r, column=j, value=h)
            c.font = Font(bold=True, color="FFFFFF", name="Arial")
            c.fill = PatternFill("solid", fgColor=color)
            c.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
            c.border = border
        ws.row_dimensions[r].height = 75
        r += 1

    def title(text, color):
        nonlocal r
        ws.cell(row=r, column=1, value=text).font = Font(bold=True, size=11, color=color, name="Arial")
        r += 1

    def finish_rows(first, ncols, pct_cols=()):
        nonlocal r
        ws.cell(row=r, column=1, value="TỔNG")
        for j in range(2, ncols + 1):
            Lc = get_column_letter(j)
            if j in pct_cols:
                continue
            ws.cell(row=r, column=j, value=f"=SUM({Lc}{first}:{Lc}{r - 1})")
        for rr in range(first, r + 1):
            for j in range(1, ncols + 1):
                cell = ws.cell(row=rr, column=j)
                cell.border = border
                cell.font = bold if rr == r else norm
        r += 1

    def section(text, colname, values, color, pct=None):
        """pct = (nhãn, [giá trị tử số], [giá trị bỏ khỏi mẫu số]) hoặc list các bộ đó"""
        nonlocal r
        pcts = [] if not pct else ([pct] if isinstance(pct, tuple) else list(pct))
        extra = [v for v, _ in stats["vals"].get(colname, Counter()).most_common() if v not in values]
        values = list(values) + extra
        title(text, color)
        head(["Lĩnh vực", "Đã đánh giá"] + values + [p[0] for p in pcts], color)
        first = r
        nval = 2 + len(values)
        ncol = nval + len(pcts)
        for row_i in range(len(names) + 1):   # các lĩnh vực + dòng TỔNG
            is_total = row_i == len(names)
            if not is_total:
                s = names[row_i]
                ws.cell(row=r, column=1, value=s)
                ws.cell(row=r, column=2, value=f'=COUNTIFS({rng(s, colname)},"<>")')
                for j, v in enumerate(values, 3):
                    ws.cell(row=r, column=j, value=f'=COUNTIFS({rng(s, colname)},"{v}")')
            for k, p in enumerate(pcts, 1):
                num = "+".join(f"{get_column_letter(3 + values.index(v))}{r}" for v in p[1] if v in values)
                den = f"B{r}" + "".join(f"-{get_column_letter(3 + values.index(v))}{r}" for v in p[2] if v in values)
                c = ws.cell(row=r, column=nval + k, value=f'=IFERROR(({num or 0})/({den}),"")')
                c.number_format = "0.0%"
            if is_total:
                break
            r += 1
        finish_rows(first, ncol, pct_cols=tuple(range(nval + 1, ncol + 1)))
        r += 1

    # 1. Kết luận chốt
    section("1. KẾT LUẬN CHỐT (người chấm, nếu chưa chấm thì lấy tự động)", "Kết luận chốt",
            [PASS, FAIL, REVIEW, SKIP], "1F4E78", pct=PCT_MAIN)
    section("2. Kết luận tự động", "Kết luận tự động",
            [PASS, FAIL, REVIEW, SKIP], "1F4E78", pct=PCT_MAIN)

    # 3. Fail theo tiêu chí (1 câu có thể fail nhiều tiêu chí)
    title("3. Số câu Fail theo từng tiêu chí (1 câu có thể Fail nhiều tiêu chí)", "1F4E78")
    crit = [("RAG", "RAG - Kết luận"), ("SQL", "SQL - Kết luận"), ("Lỗi", "Lỗi - Kết luận")]
    head(["Lĩnh vực", "Đã đánh giá"] + [f"Fail {c}" for c, _ in crit] + [f"Chờ xem tay {c}" for c, _ in crit]
         + ["Fail có dấu hiệu mơ hồ"], "1F4E78")
    first = r
    for s in names:
        ws.cell(row=r, column=1, value=s)
        ws.cell(row=r, column=2, value=f'=COUNTIFS({rng(s, "Kết luận tự động")},"<>")')
        for j, (_, cn) in enumerate(crit, 3):
            ws.cell(row=r, column=j, value=f'=COUNTIFS({rng(s, cn)},"{FAIL}")')
            ws.cell(row=r, column=j + len(crit), value=f'=COUNTIFS({rng(s, cn)},"{REVIEW}")')
        ws.cell(row=r, column=3 + 2 * len(crit),
                value=f'=COUNTIFS({rng(s, "Kết luận tự động")},"{FAIL}",{rng(s, "Mơ hồ - Gợi ý (tự động)")},"Thiếu*")')
        r += 1
    finish_rows(first, 3 + 2 * len(crit))
    r += 1

    section("4. RAG – lấy đủ bảng chưa", "RAG - Đánh giá",
            [RAG_OK, RAG_OK_SUPP, RAG_MISS, "Không gọi RAG", "Không áp dụng", "Không có log"], "7B3FA0",
            pct=("Tỷ lệ Đủ (trên câu có gọi RAG)", [RAG_OK, RAG_OK_SUPP],
                 ["Không gọi RAG", "Không áp dụng", "Không có log"]))
    title("5. RAG – bảng hay bị bỏ sót", "7B3FA0")
    head(["Bảng", "Số câu schema thiếu bảng chính này",
          "… trong đó câu mẫu có bảng này (câu mẫu không bù được)"], "7B3FA0")
    tables = sorted(set(stats["tables_missing"]) | set(stats["tables_only_ex"]),
                    key=lambda t: (-(stats["tables_missing"][t] + stats["tables_only_ex"][t]), t))
    if not tables:
        ws.cell(row=r, column=1, value="(không có bảng nào bị thiếu)").font = norm
        r += 1
    for t in tables:
        f1 = "+".join(f'COUNTIFS({rng(s, "RAG - Bảng thiếu")},"*{t}*")' for s in names)
        f2 = "+".join(f'COUNTIFS({rng(s, "RAG - Bảng chỉ có ở câu mẫu")},"*{t}*")' for s in names)
        for j, v in enumerate((t, "=" + f1, "=" + f2), 1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = border
            c.font = norm
        r += 1
    r += 1
    section("6. SQL – so với SQL tham chiếu (bảng + điều kiện lọc)", "SQL - Kết quả so",
            ["Khớp", "Khớp (bỏ bảng phụ)", "Gần khớp", APPROVED_OK, "Khác phương án", "Khác cách lọc",
             "Lệch giá trị lọc", "Lệch bảng", APPROVED_BAD, "SQL cuối lỗi",
             "Không có SQL", "Không áp dụng"], "1F6E43",
            pct=("Pass SQL (trên câu có SQL)", ["Khớp", "Khớp (bỏ bảng phụ)", "Gần khớp", APPROVED_OK],
                 ["Không có SQL", "Không áp dụng"]))
    section("7. Mơ hồ – gợi ý tự động (thời gian + phạm vi)", "Mơ hồ - Gợi ý (tự động)",
            ["Rõ", "Rõ (thời gian ngầm hiểu)", "Thiếu thời gian", "Thiếu phạm vi", "Thiếu thời gian + phạm vi"],
            "B7791F")
    section("8. Mơ hồ – người chấm", "Mơ hồ - Người chấm", DROPDOWNS["Mơ hồ - Người chấm"], "B7791F")
    section("9. Lỗi – trạng thái câu trả lời", "Lỗi - Trạng thái câu trả lời",
            ["Có câu trả lời", "Báo không lấy được dữ liệu", ST_ASK, ST_SELF,
             "Không có câu trả lời"], "B03A2E", pct=("Có câu trả lời", ["Có câu trả lời"], []))
    section("10. Lỗi – loại lỗi (mỗi câu tính 1 loại; ưu tiên: hạ tầng > vòng lặp subagent > quá thời gian > "
            "chạm số lần sửa SQL > SQL cuối lỗi)", "Lỗi - Loại lỗi",
            ["Không lỗi", "Không lỗi (agent tự sửa SQL lỗi)", "Không lỗi (router tự trả lời)",
             "Workflow quá thời gian (120s)", "Workflow chạm số lần sửa SQL tối đa",
             "Subagent quá thời gian (200s)", "Subagent chạm giới hạn vòng lặp (recursion limit 15)"], "B03A2E")

    ws.column_dimensions["A"].width = 34
    for j in range(2, 18):
        ws.column_dimensions[get_column_letter(j)].width = 15
    ws.freeze_panes = "B1"


def pick_result_file():
    files = sorted(f for f in os.listdir(RESULT_DIR) if f.endswith(".xlsx") and not f.endswith("_RAG.xlsx")
                   and not f.startswith("~$")) if os.path.isdir(RESULT_DIR) else []
    if not files:
        sys.exit(f"Không thấy file kết quả trong {RESULT_DIR}. Dùng --ket-qua <đường dẫn>.")
    print("Chọn file kết quả cần đánh giá:")
    for i, f in enumerate(files, 1):
        print(f"  {i}. {f}")
    s = input("Số thứ tự: ").strip()
    try:
        return os.path.join(RESULT_DIR, files[int(s) - 1])
    except (ValueError, IndexError):
        sys.exit("Lựa chọn không hợp lệ.")


def main():
    ap = argparse.ArgumentParser(description="Đánh giá Pass/Fail theo tiêu chí RAG – SQL – Mơ hồ – Lỗi "
                                             "(đọc lại log, không gọi API)")
    ap.add_argument("--ket-qua", help="file kết quả .xlsx")
    ap.add_argument("--log", help="file log .jsonl (mặc định: logs/log_<cùng tên>.jsonl)")
    ap.add_argument("--ra", help="file ghi ra (mặc định: cham_diem/<tên file kết quả>_RAG.xlsx)")
    ap.add_argument("--gom-duyet", nargs="+", metavar="FILE_RAG",
                    help="gom câu người chấm đã sửa kết luận (file _RAG.xlsx) vào tham_chieu_da_duyet/tham_chieu_da_duyet_<agent>.xlsx rồi dừng")
    ap.add_argument("--duyet",
                    help="file tham chiếu đã duyệt (mặc định: tham_chieu_da_duyet/tham_chieu_da_duyet_<agent>.xlsx, "
                         "agent lấy từ tên file)")
    a = ap.parse_args()

    if a.gom_duyet:
        if a.duyet:
            gather_approved(a.gom_duyet, a.duyet)
        else:   # mỗi agent gom vào file riêng
            groups = OrderedDict()
            for f in a.gom_duyet:
                groups.setdefault(agent_from_name(f), []).append(f)
            for agent, files in groups.items():
                print(f"Agent {agent}:")
                gather_approved(files, approved_path(agent))
        return

    result = a.ket_qua or pick_result_file()
    if not os.path.exists(result):
        sys.exit(f"Không thấy file kết quả: {result}")
    stem = os.path.splitext(os.path.basename(result))[0]
    if stem.endswith("_RAG"):
        sys.exit("Hãy chọn file kết quả GỐC (không phải file _RAG).")
    log = a.log
    if not log:
        name = re.sub(r"^Ket_qua_", "log_", stem) + ".jsonl"
        for d in (LOG_DIR, os.path.dirname(os.path.abspath(result))):
            if os.path.exists(os.path.join(d, name)):
                log = os.path.join(d, name)
                break
    if not log or not os.path.exists(log):
        sys.exit(f"Không thấy file log tương ứng ({re.sub(r'^Ket_qua_', 'log_', stem)}.jsonl). Dùng --log <đường dẫn>.")
    out = a.ra or os.path.join(SCORE_DIR, stem + "_RAG.xlsx")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    # File _RAG cũ (bản trước ghi cạnh file kết quả) -> chuyển sang thư mục chấm điểm để giữ phần đã chấm tay
    old_out = os.path.join(os.path.dirname(os.path.abspath(result)), stem + "_RAG.xlsx")
    if not a.ra and not os.path.exists(out) and os.path.exists(old_out):
        try:
            os.replace(old_out, out)
        except OSError as e:
            sys.exit(f"Không chuyển được file _RAG cũ sang {SCORE_DIR} (đang mở trong Excel?): {e}")
        print(f"Đã chuyển file _RAG cũ: {old_out}\n                    -> {out}")

    print(f"Kết quả: {result}\nLog    : {log}\nGhi ra : {out}\n")
    manual = load_manual(out)
    if manual:
        print(f"Giữ lại phần đã chấm tay của {len(manual)} câu từ file _RAG cũ.")
    duyet = a.duyet or approved_path(agent_from_name(result))
    approved = load_approved(duyet)
    if approved:
        n_a = sum(len(v) for v in approved.values())
        print(f"Dùng {n_a} phương án đã duyệt ({len(approved)} câu hỏi) từ {os.path.basename(duyet)}")
    else:
        try:
            shown = os.path.relpath(duyet, ROOT_DIR)
        except ValueError:   # khác ổ đĩa (vd --duyet ở ổ C:, dự án ở ổ F:)
            shown = duyet
        print(f"Chưa có phương án đã duyệt ({shown} chưa có hoặc trống)")
    print("Đang đọc log...")
    by_row, by_thread, n_log = load_log(log)
    print(f"  {n_log} bản ghi log")

    from openpyxl import load_workbook
    wb = load_workbook(result)
    stats = {"tables_missing": Counter(), "tables_only_ex": Counter(),
             "vals": {c: Counter() for c in CAT_COLS}}
    sheets_info = OrderedDict()
    for ws in wb.worksheets:
        if ws.title in SUMMARY_SHEETS:
            continue
        inf = evaluate_sheet(ws, ws.title, by_row, by_thread, stats, manual, approved)
        if inf:
            sheets_info[ws.title] = inf
            print(f"  {ws.title}: đánh giá {inf['evaluated']} câu"
                  + (f", giữ chấm tay {inf['kept']} câu" if inf["kept"] else "")
                  + (f" ({inf['nolog']} câu không tìm thấy trong log)" if inf["nolog"] else ""))
    write_stats(wb, sheets_info, stats)
    write_guide(wb, sheets_info, re.sub(r"^Ket_qua_", "", stem))
    tmp = out + ".tmp.xlsx"
    try:
        wb.save(tmp)
        os.replace(tmp, out)
    except PermissionError:
        sys.exit(f"⛔ Không ghi được {out} – file đang mở bằng Excel? Đóng file rồi chạy lại.")
    print(f"\nXong: {out}")
    print("Chấm tay ở các cột 'Mơ hồ - Người chấm' và 'Kết luận cuối (người chấm)'; "
          "sheet 'Thống kê đánh giá' tự cập nhật theo 'Kết luận chốt'.")


if __name__ == "__main__":
    main()
