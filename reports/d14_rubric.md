# D14: tiêu chí so sánh cách đọc file của LocalAI Business Agent với phương án nghiên cứu (viết trước khi chạy, 2026-12-14)

## Mục đích
Đặt các hàm đọc file đang chạy trong LocalAI Business Agent cạnh phương án D10, trên **cùng bộ file** (`data/holdout_excel`: 20 workbook, 20 PDF xuất từ Excel), với **cùng tiêu chí chấm**. Bộ này đã dùng để đo phương án nghiên cứu ở D10 và để chỉnh sửa nó; phía LocalAI chưa từng thấy bộ này. Báo cáo ghi rõ điều đó.

## Phía LocalAI: đọc nguyên trạng
- Chạy các hàm của LocalAI **không sửa**, trong container `localai-business-agent` (mã trong container trùng byte với `~/LocalAI/business_agent`, nhánh `experiment/business-agent-flow`, kiểm md5 `documents.py`, `master_source.py`, `formula.py` trước khi chạy).
- Excel (.xlsx), bốn hàm, mỗi hàm chạy độc lập:
  - `documents.read_xlsx_table` (đường Know-how / tài liệu cũ: bảng của sheet đầu);
  - `master_source.read_upload` (đường Master: bảng của sheet đầu, bỏ ô công thức);
  - `master_source.workbook_sheets` (sheet được đọc và sheet bị bỏ);
  - `documents.xlsx_text` (chữ phẳng của mọi sheet).
- `.xls`: LocalAI chỉ nhận `.xlsx`, `.csv`, `.pdf`, `.txt` (`UCCreateBusinessKnowledge.EXTENSIONS`). File `.xls` ghi là "không nhận", không chạy hàm đọc, không chuyển đổi hộ.
- PDF: `documents.pdf_page_texts` cho từng trang; trang không có chữ ghi lại (đường LocalAI sẽ đưa sang OCR).
- Scan: không chạy lại. Ở D10, phía scan đã đọc bằng chính mã OCR của LocalAI (OvisOCR3), nên hai phía giống nhau. Ghi lại cấu hình OCR của container Business Agent như đang có.
- Không chạy bước dùng LLM của LocalAI (học tài liệu cũ, đọc quy tắc, điền mẫu). Phép so sánh này chỉ nói về bước đọc file.

## Phía nghiên cứu
Dùng lại nguyên số D10 (`out/d10/three`, `out/d10/two`, `out/d10h/*`); không chạy lại, không chỉnh.

## Chỉ số (cùng định nghĩa D10, viết bởi agent chấm, không đổi sau khi thấy đầu ra)
Excel, cả workbook (theo `out/d10h/score_excel_book.py`):
1. Giá trị ô: số ô có giá trị mà đầu ra chứa đúng giá trị (đủ mọi sheet, kể cả sheet / dòng / cột ẩn). Đầu ra phẳng của LocalAI được tính là "có" nếu giá trị xuất hiện nguyên token trong chữ của đúng sheet; quy tắc này ghi vào `decisions` trước khi chấm.
2. Công thức: biểu thức công thức còn giữ.
3. Bảng: mỗi bảng của đáp án có một khối phủ ≥ 90 %, thừa ≤ 25 %, trùng ≤ 10 % (luật D3). Đầu ra của LocalAI là một bảng cho sheet đầu; sheet khác không có bảng.
4. Giá trị đúng cột: ô nằm dưới đúng tiêu đề cột. Chỉ tính cho phần LocalAI trả dạng bảng; mẫu số vẫn là toàn workbook, và ghi riêng số trong sheet đầu.
5. Sheet và vùng bị bỏ: số sheet có dữ liệu mà hàm đọc không đọc.
PDF (theo `out/d8h/score_holdout.py` + `bench/eval_d8.py`): chữ, ký tự đặc biệt, số tiền, bảng tìm thấy, ô dưới đúng tiêu đề, ô gộp, dòng tổng. Đầu ra của LocalAI là chữ phẳng nên các tiêu chí cấu trúc (bảng, ô dưới tiêu đề, ô gộp, dòng tổng) được chấm theo đúng định nghĩa: đầu ra không có cấu trúc thì chấm 0. Báo cáo nêu rõ đây là đầu ra chữ phẳng và bước LLM phía sau phải tự suy ra cấu trúc; bước đó không nằm trong phép đo này.
Hiệu năng: giây / file (Excel), giây / trang (PDF).

## Không làm
- Không chỉnh hàm đọc của LocalAI, không chọn tuỳ chọn riêng cho bộ này.
- Không đổi chỉ số hay luật sau khi chạy. Lỗi của bộ chấm ghi ở mục riêng, giữ bản cũ, báo cả hai.
- Nhóm phát triển không xem đáp án. Agent chấm riêng đọc đáp án.

## Khoá
Băm sha256 của rubric, mã chạy và HEAD của repo này, kèm md5 mã LocalAI trong container, ghi vào `out/d14/lock.txt` trước khi chạy.
