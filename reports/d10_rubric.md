# D10: tiêu chí chấm lần đo cuối trên toàn bộ bộ workbook chưa dùng để sửa (viết trước khi chạy, 2026-12-03)

## Mục đích
Đo một lần, trên **mọi trang** của `data/holdout_excel` (20 workbook, 20 PDF xuất từ Excel, 20 bản scan), đúng luồng sẽ đề xuất trong báo cáo kiến trúc D10. Số của lần này là số cuối cho báo cáo tổng kết.

## Luồng (giữ nguyên, không chỉnh cho D10)
- **Định tuyến từng trang** (D9, `ingest/pdf_classify.py`): native → lớp chữ; scan / mixed → OCR; trống → không đọc. Trang scan bị phân loại thành native thì không OCR (đúng như luồng); lỗi đó hiện ra trong điểm.
- **Excel**: luồng D8 (`bench/d8_arms.py excel`): python-calamine, openpyxl, ks-xlsx-parser, LibreOffice. `.xls` được LibreOffice lưu thành `.xlsx` trước.
- **PDF có lớp chữ**: luồng D8 (`bench/d8_arms.py pdf` → `ingest/pdf_store.py`: Camelot + pdfplumber, chỉ các trang được định tuyến sang lớp chữ). Không đưa file Excel vào để đối soát.
- **Scan**: code RAG của LocalAI trong container `localai-embedding` (`ui/localai_ocr.py`, như trang demo). Code này render trang ở 200 dpi (`ai.vision_toc`) và đọc bằng OvisOCR3 qua vLLM của LocalAI (`localai-vllm`, `--gpu-memory-utilization 0.3 --max-num-seqs 2 --max-model-len 32768`, min/max pixels 200704 / 8294400). Mỗi trang là một PDF một trang. Chữ LocalAI giữ được đổi dạng bằng `ingest/scan_store.py`.
- **Khác D8 đúng một chỗ**: D8 thay OvisOCR3 vào code LocalAI bằng biến môi trường (`HY_SWAP=ovis`, server riêng). D10 dùng bản LocalAI đã tích hợp OvisOCR3 (nhánh `ocr-hunyuan-improve`): dừng khi lặp, chạy lại, đọc lại ảnh chụp màn hình. Cấu hình vLLM và DPI giống D8.
- Code chạy: `bench/run_d10.py`.

## Bộ đo
- **Bộ ba (96 trang)**: mọi trang có đủ Excel, PDF và scan. Trang scan N ứng với trang PDF N.
- **Bộ hai (145 trang)**: các trang PDF không có bản scan (B4 trang 13–143, C5 trang 13–26). Chỉ chấm Excel và PDF; cột scan không đọc, không báo.
- **Phân loại trang**: 337 trang (241 trang PDF, 96 trang scan). Nhãn lấy theo cách tạo file: mọi trang trong `pdf/` là native, mọi trang trong `scan/` là scan.
- **Tách trang đã dùng / chưa dùng.** Trang "đã dùng" là trang có số trang nằm trong ít nhất một danh sách sau:
  - `bench/d7_holdout_pages.txt`;
  - `bench/d8_holdout_pages.txt`;
  - `bench/d8_holdout_pages_more.txt`;
  - các trang lấy từ `holdout_excel` trong `out/d9h/set/picks.json`.

  Báo số trên toàn bộ trang, cộng thêm một dòng riêng cho các trang chưa dùng. Không có trang nào bị bỏ.

## Chỉ số
1. **Sáu tiêu chí D8**: chấm bằng `out/d8h/score_holdout.py` (bản v2: khớp nguyên token) và các hàm của `bench/eval_d8.py`, không sửa. Chạy riêng cho `out/d10/three` và `out/d10/two`. Các tiêu chí:
   - chữ; ký tự đặc biệt; số tiền;
   - bảng tìm thấy; ô dưới đúng tiêu đề; ô gộp; dòng tổng;
   - công thức;
   - nhóm lỗi 1 / 2.

   Trang thuộc sheet rộng hơn khổ giấy báo trong nhóm riêng, như D8.
2. **Phân loại trang**: số trang đúng loại trên 337 trang, số file mà mọi trang đều đúng loại, ms / trang.
3. **Excel cả workbook** (không giới hạn ở ô in ra). Agent chấm tự viết bộ chấm từ đáp án `data/_answer_key/excel_holdout/expected/`. Trường nào đáp án không có thì ghi "không chấm được", không suy đoán.
   - (a) Giá trị từng ô có giá trị, kể cả sheet / dòng / cột ẩn:
     - giá trị luồng Excel trả (`values`) bằng giá trị lưu của đáp án;
     - số so bằng `Decimal`; ngày so theo ngày.
   - (b) Biểu thức công thức đúng chuỗi (bỏ `{}` của công thức mảng, như D8).
   - (c) Giá trị tính lại (LibreOffice, `recalculated`) bằng `value_if_recalculated` của đáp án.
   - (d) Bảng: mỗi bảng của đáp án có một khối ks-xlsx-parser (`blocks`) phủ ≥ 90 % bảng, thừa ≤ 25 % diện tích khối, trùng ≤ 10 % với bảng khác. Đây là luật D3 (phụ lục 8 của `reports/d3_complex_rubric.md`).
   - (e) Tham chiếu ô → ô của công thức (`relations`) so với `refs` của đáp án: đúng, thiếu, thừa.
   - (f) Cờ ẩn của sheet / dòng / cột.
4. **Hiệu năng**:
   - giây / file (Excel, PDF), giây / trang (PDF, OCR, đổi dạng scan);
   - RAM đỉnh của tiến trình;
   - VRAM: phần vLLM của LocalAI giữ sẵn, đỉnh khi đọc.

## Không làm
- Không chạy lại luồng nào sau lần chạy này. Nếu một bước hạ tầng lỗi (container, thư viện) thì chạy lại riêng bước đó, ghi vào đây; code đọc không đổi.
- Không đổi chỉ số, ngưỡng, chuẩn hoá hay luật phân nhóm sau khi chạy. Lỗi của bộ chấm, nếu có, ghi ở mục riêng, giữ bản cũ, báo cả hai.
- Nhóm phát triển không xem đáp án. Agent chấm riêng đọc đáp án.

## Khoá
- Băm sha256 các file code của luồng và bộ chấm, kèm HEAD và cây git của thư mục làm việc. Ghi vào `out/d10h/lock.txt` trước khi chạy.

## Sửa số trong báo cáo (2026-12-07)
Rà lại toàn bộ báo cáo D10 bằng 4 agent kiểm độc lập (agent chấm được đọc đáp án). Báo cáo đổi sang số thay thế ở mục 8 của `out/d10h/score.md`, vì các mục bị loại không chấm được hoặc là lỗi bộ chấm (kiểm tay 60 mục, hạt giống 20261207: 0/30 mục "đúng" là sai; mọi lỗi bộ chấm đều kéo số xuống):
- Giá trị đúng cột, bộ ba: bỏ 405 mục ở trang nối không in tiêu đề và 32 mục ô gán cho 2 trang → mẫu số chung 2.756 cho cả ba luồng: Excel 2.630, PDF 1.498, scan 1.811. Theo nhóm A/B/C/D và bộ 241 trang (Excel 15.330, PDF 1.657 / 15.456) tính bằng cùng cách loại.
- Dòng tổng tính cả `summary` (35/16/16 trên 41; 56/16 trên 62); số tiền bỏ lỗi gán trang (381/383, 381/381; 494/498); ô gộp bỏ 5 mục B3 (14/14, 3/14); phân loại trang 337/337 (trang A2 p2 thật sự trắng).
- Ô ẩn 326 (398 cũ gộp 72 ô ngoài vùng in). Thời gian nạp DB 0,8 s và tạo đoạn + vector 18,5 s đo lại 2026-12-07 (số 1,4 s / 16 s cũ không có file kết quả).
Số gốc của bộ chấm giữ nguyên trong `out/d10h/score.md`.
