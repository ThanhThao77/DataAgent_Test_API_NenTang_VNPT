# Test & chấm điểm Agent IOC trên API nền tảng

Bộ script chạy bộ câu hỏi trực tiếp trên API nền tảng Agent (qua VPN), lưu kết quả + log,
rồi chấm Pass/Fail tự động theo bộ tiêu chí đã chốt với dev (RAG – SQL – Mơ hồ – Lỗi).
Dùng lại được cho các lần test sau và các agent khác trên cùng nền tảng.

```
Test_API_NenTang/
├── code/
│   ├── run_hp_nentang.py        # B1. chạy câu hỏi qua API (threads + runs/stream), tự gửi lượt 2 khi agent hỏi lại
│   └── danh_gia_rag.py          # B2. chấm Pass/Fail từ log (không gọi API), gom tham chiếu đã duyệt
├── 1_chay_cau_hoi.bat           # chạy 1 agent (Windows) – mở 2 cửa sổ để chạy 2 agent song song
├── 2_chay_luot2_cau_hoi_lai.bat # chỉ chạy lượt 2 cho câu đã chạy mà agent hỏi lại
├── 3_cham_diem.bat              # chấm điểm → cham_diem/..._RAG.xlsx
├── 4_gom_tham_chieu_da_duyet.bat# kéo thả file _RAG.xlsx đã chấm tay vào đây
├── .env.example                 # mẫu khai báo khóa API → đổi tên thành .env
├── requirements.txt
├── dau_vao/                     # đặt file bộ câu hỏi ở đây
├── ket_qua/                     # file kết quả chạy câu hỏi (file gốc)
├── cham_diem/                   # file _RAG.xlsx (chấm điểm) – tự tạo
├── logs/                        # log toàn bộ sự kiện agent trả về (dùng để chấm)
└── tham_chieu_da_duyet/         # mỗi agent 1 file tham_chieu_da_duyet_<agent>.xlsx (tự tạo khi gom lần đầu)
```

## 1. Cài đặt (1 lần)

1. Cài Python 3.10+ rồi chạy: `pip install -r requirements.txt`
2. Copy `.env.example` thành `.env`, điền `HP_NT_API_KEY=...`.
   Khóa API **chỉ để trong .env**, không ghi vào code, không gửi file .env cho ai.
3. Đổi địa chỉ API / tên header khóa (nếu dev đổi): thêm `HP_NT_BASE_URL`, `HP_NT_KEY_HEADER` vào `.env`.

## 2. Chuẩn bị bộ câu hỏi (`dau_vao/`)

File Excel, **mỗi lĩnh vực 1 sheet**. Cột cần có:

| Cột | Bắt buộc | Dùng cho |
|---|---|---|
| `STT` | nên có | in tiến trình, log |
| `Câu hỏi` | **có** | gửi cho agent |
| `SQL tham chiếu (MySQL)` | để chấm TC1 | so bảng chính + điều kiện lọc |
| `Bảng đối chiếu` | để chấm TC2 | bảng cần có; phương án thay thế ghi `(hoặc bảng_x)` |

- Sheet có tên chứa "phạm vi" (vd `Ngoai pham vi`) được chấm theo luật câu ngoài phạm vi.
- Tên file mặc định: `Cau_hoi_HaiPhong.xlsx` (sửa `INPUT_FILE` đầu `run_hp_nentang.py` hoặc dùng `--file`).
- SQL tham chiếu và Bảng đối chiếu lấy theo file cấu trúc dữ liệu / kịch bản của khách hàng.

## 3. Chạy câu hỏi (cần VPN FortiClient)

```
python code/run_hp_nentang.py --sheet all --agent hpg-data-router-agent --luong 10
python code/run_hp_nentang.py --sheet all --agent hpg-data-subagent-router --luong 10   # cửa sổ thứ 2
```

- Mỗi câu hỏi 1 thread riêng: `POST /threads` → `POST /threads/{id}/runs/stream`.
- Kết quả: `ket_qua/Ket_qua_<file>_NENTANG_<agent>_<ngày>.xlsx`, log: `logs/log_<...>.jsonl`.
- **Chạy tiếp được**: dừng giữa chừng (Ctrl+C, mất mạng) rồi chạy lại cùng lệnh → chỉ chạy câu chưa có kết quả.
  `--rerun` chạy lại tất cả, `--limit N` chạy thử N câu, `--start N` bắt đầu từ câu N.
- **VPN rớt**: script tự tạm dừng mọi luồng, kêu bíp + in cảnh báo; kết nối lại VPN là chạy tiếp
  (câu đang chạy dở được gửi lại, không tính là lỗi). Tài khoản VPN dùng chung 1 người – báo dev trước khi chạy.
- **Agent hỏi lại** (không chạy SQL, hỏi xác nhận): script tự gửi thêm 1 tin vào cùng thread
  (`FOLLOWUP_TEXT` trong `run_hp_nentang.py`) và ghi kết quả vào các cột "… lượt 2" trên cùng dòng.
  Tắt bằng `FOLLOWUP_ENABLED = False`.
- File kết quả cũ (chạy trước khi có tính năng này): `--chi-hoi-lai` để chạy lượt 2 cho các câu đã bị hỏi lại.

## 4. Chấm điểm

```
python code/danh_gia_rag.py --ket-qua ket_qua/Ket_qua_..._<ngày>.xlsx
```

- Đọc file kết quả + log cùng tên, **không gọi API, không chạy SQL trên DB**.
- Ghi ra file mới `cham_diem/..._RAG.xlsx` (file kết quả gốc trong `ket_qua/` giữ nguyên). Trong đó:
  - **Hướng dẫn đánh giá** (sheet đầu): quy trình, bảng tiêu chí, cách đọc cột, tổng quan kết quả
    và "Cần check gì" – phần số liệu là công thức, tự cập nhật khi chấm tay.
  - **Thống kê đánh giá**: tỷ lệ Pass = Pass/(Pass+Fail) (chưa tính Chờ xem tay) và Pass trên tổng; thống kê từng tiêu chí.
  - Mỗi sheet lĩnh vực thêm các cột `RAG - …`, `SQL - …`, `Mơ hồ - …`, `Lỗi - …`, `Kết luận tự động`,
    `Nguyên nhân (tự động)`, `Kết luận cuối (người chấm)`, `Kết luận chốt`, `Nhóm cần check`.
- Chạy lại lệnh chấm trên cùng file: phần đã chấm tay trong file `_RAG.xlsx` cũ được **giữ lại**.

## 5. Chấm tay

1. Mở `..._RAG.xlsx` (hoặc đưa lên Google Sheets), lọc cột **Nhóm cần check**:
   - Ưu tiên 1: Chờ xem tay (lệch SQL nhưng có câu trả lời / khác cách lọc / câu mơ hồ agent hỏi lại)
   - Ưu tiên 2: Fail cần xác nhận lại (hỏi lại dù câu đã rõ; SQL lỗi / không chạy SQL)
   - Không cần check: RAG schema thiếu bảng chính; Fail do timeout / không ra câu trả lời; Pass
2. Điền **Kết luận cuối (người chấm)** (Pass / Fail / Không tính) + ghi chú. "Kết luận chốt" và các bảng tự cập nhật.

## 6. Gom tham chiếu đã duyệt (để lần sau không check lại)

```
python code/danh_gia_rag.py --gom-duyet cham_diem/Ket_qua_..._RAG.xlsx
```

- Câu script chấm Fail/Chờ mà người chấm sửa thành Pass → SQL của agent thành **phương án chấp nhận**.
- Câu script chấm Pass mà người chấm sửa thành Fail → **phương án bị loại**.
- Lưu cộng dồn vào `tham_chieu_da_duyet/tham_chieu_da_duyet_<agent>.xlsx` (agent lấy từ tên file; chấm agent nào dùng file của agent đó). Lần chấm sau: SQL agent khớp phương án chấp nhận → tự Pass;
  trùng phương án bị loại → Chờ xem tay. Gắn theo nội dung câu hỏi; chỉ áp dụng TC1/TC2. Bỏ duyệt: xoá dòng.
- Chấm trên Google Sheets: tải về dạng .xlsx (Tệp → Tải xuống → Microsoft Excel) rồi gom.

## 7. Tiêu chí (tóm tắt – bản đầy đủ ở sheet "Hướng dẫn đánh giá")

| Tiêu chí | Pass | Chờ xem tay | Fail |
|---|---|---|---|
| TC1 SQL | đúng bảng chính + điều kiện lọc (bỏ bảng phụ, lọc thêm vẫn Pass) | khác cách lọc / khác phương án bảng; lệch nhưng có câu trả lời | SQL cuối lỗi; không chạy SQL |
| TC2 RAG | schema (gộp từ mọi tool trả schema) đủ bảng chính của SQL tham chiếu, kể cả `dm_ky`; hoặc đủ bộ bảng thay thế | – | schema thiếu bảng chính (câu mẫu có cũng không bù); không gọi RAG |
| TC3 Mơ hồ | ghi nhận, không tự chấm | câu mơ hồ + agent hỏi lại (lần chưa có lượt 2) | câu đã rõ mà vẫn hỏi lại; vẫn hỏi lại sau lượt bổ sung |
| TC4 Lỗi | có câu trả lời (kể cả chạm ngưỡng nhưng vẫn có SQL cuối; dữ liệu = 0) | – | timeout; không ra câu trả lời; báo không lấy được dữ liệu |

Câu mẫu (examples) chỉ ghi nhận, không ảnh hưởng Pass/Fail; không so cột (schema 1 bảng luôn mô tả đủ cột).
Lỗi hạ tầng (VPN, mạng) = Không tính, chạy lại. Câu ngoài phạm vi: agent không tra dữ liệu = Pass.
Câu phi lý, không tra được dữ liệu liên quan: người chấm chọn "Không tính".

## 8. Dùng cho agent / tỉnh khác

- Đổi `AGENT_NAME` (hoặc `--agent`), `INPUT_FILE`, `ENV_NAME` ở đầu `run_hp_nentang.py`.
- Đổi tin bổ sung lượt 2: `FOLLOWUP_TEXT`. Đổi thời gian chờ: `READ_TIMEOUT_SECONDS`, `TOTAL_TIMEOUT_SECONDS`.
- Tiêu chí / nội dung sheet hướng dẫn: `GUIDE_STATIC`, `CHECK_GROUPS` trong `danh_gia_rag.py` (sửa 1 chỗ, mọi lần chấm sau đều theo).

## 9. Lỗi thường gặp

| Hiện tượng | Cách xử lý |
|---|---|
| `Không kết nối được … đã bật VPN chưa?` | bật FortiClient, kiểm tra tài khoản VPN không bị người khác dùng |
| `Thiếu khóa` / `401 sai/thiếu API key` | kiểm tra `.env` có `HP_NT_API_KEY` đúng |
| `Không ghi được … file đang mở bằng Excel?` | đóng file Excel rồi chạy lại |
| `Không thấy file log tương ứng` | log phải nằm trong `logs/` cùng tên file kết quả (`log_` thay cho `Ket_qua_`), hoặc dùng `--log` |
| Nhiều câu `Fail – timeout` | lỗi phía agent/nền tảng, không phải do chấm; báo dev |
