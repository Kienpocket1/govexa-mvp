# GOVEXA MVP – lõi kỹ năng cho UBND xã

Bản lõi để chạy thử. Không kèm tài liệu thật, chỉ có dữ liệu giả (code tự sinh).

## Thành phần

- `app/`: logic dùng chung (đọc tệp, đối chiếu, xuất Word/Excel).
  - KN1 Tổng hợp báo cáo: `app/skills/bao_cao/`
  - KN3 Chuẩn bị tiếp công dân: `app/skills/tiep_cong_dan/`
- `skill/`: gói skill (SKILL.md + CLI `scripts/kn1.py`, `scripts/kn3.py`) cho nền tảng agent có sandbox.
  - `tro-ly-cuoc-hop` chỉ có SKILL.md, không có script.
- `tools/`: sinh dữ liệu mẫu giả, đóng gói skill (`build_skill.py`), đo đánh giá.
- `tests/`: unittest KN1, KN3.
- `main.py` + `frontend/index.html`: app FastAPI demo (cổng 8100, cần PostgreSQL).

## Nguyên tắc

- LLM chỉ đọc đề cương, chọn ô hoặc câu trích, viết lời. Số liệu do code đọc từ nguồn và tính.
- Mọi số có nguồn (tệp + vị trí). Thiếu thì ghi "Chưa có"; số chưa chắc chắn ghi "Cần xác minh".
- Chỉ xuất tệp sau khi cán bộ duyệt (`--approved`).
- `rules.py` (KN1 tháng) và hạn giải quyết KN3 là GIẢ ĐỊNH.

## Chạy thử

```bash
python -m venv .venv
.venv/Scripts/pip install -r requirements.txt          # Linux/macOS: .venv/bin/...
.venv/Scripts/python tools/make_samples.py             # sinh dữ liệu giả vào data/samples/
.venv/Scripts/python tools/make_samples_pctn.py
.venv/Scripts/python tools/make_samples_kn3.py
.venv/Scripts/python tools/build_skill.py              # chép app/ vào skill/*/scripts/app, đóng gói dist/*.zip (cần trước khi test CLI)
.venv/Scripts/python -m unittest tests.test_kn1 tests.test_kn3
```

App demo (tùy chọn):
1. `cp .env.example .env` và điền giá trị.
2. Chạy PostgreSQL.
3. `.venv/Scripts/python -m uvicorn main:app --port 8100`

`MOCK_MODE=1` chạy không cần LLM.

Không sửa `skill/*/scripts/app/`: `build_skill.py` chép `app/` vào đó khi đóng gói.

Giao diện chat (fork LibreChat) nằm ở repo `govexa-librechat`.
