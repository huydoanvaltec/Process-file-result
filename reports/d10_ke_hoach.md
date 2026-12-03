# Kế hoạch Day 10: Kiến trúc đề xuất và báo cáo tổng kết

Viết ngày 2026-12-03, sau khi 3 agent review lại D1–D9 (Excel, PDF/scan, kiến trúc và lưu trữ). Đây là tài liệu nội bộ, không phải báo cáo cho PM.

## 1. Đề bài và sản phẩm

Có hai sản phẩm:
1. **Document Extraction Architecture Proposal**: trả lời 5 câu hỏi.
   - (a) Dùng một pipeline chung hay tách nhánh Excel / PDF?
   - (b) Khi nào bật OCR, layout, nhận dạng bảng trên scan?
   - (c) Chuẩn hoá bảng thành Master Tables / Relational DB thế nào?
   - (d) Dữ liệu nào vào RAG, dữ liệu nào vào Structured DB?
   - (e) Giữ metadata và nguồn (File, Sheet, Cell, Page, BBox) ra sao?
2. **Final Research Report**: đủ chỉ số đối soát trên **toàn bộ** bộ dữ liệu.

## 2. Review cho thấy gì

### 2.1 Phương án đã chọn và số đo hiện có

| Ngày | Phương án | Số chính | Bộ đo |
|---|---|---|---|
| D2 | calamine (giá trị) + openpyxl (công thức, cờ) | 2928/2928 ô; bẫy 505/506 | dev |
| D3 | ks-xlsx-parser (khối) + calamine + openpyxl | giữ chữ 771/771, ô gộp 787/787 | dev |
| D4 | + LibreOffice tính lại, cờ | 333/333 tính lại; cờ đúng hết, 6 cờ thừa | dev |
| D5 | đồ thị ô / bảng / sheet, cây tổng | ô→ô 196/196; bảng→bảng 11/28 khi tự chia | dev (bộ đơn giản) |
| D6 | Camelot + pdfplumber, giữ bbox | ô bảng 1717/1768, gán ô Excel 3816/4283 | dev |
| D7 | OvisOCR3 | ô bảng 217/228 (6 trang) | holdout |
| D8 | Excel / PDF / scan, 41 trang | tiền 72/72, 67/68, 68/68; ô đúng cột 740 / 501 / 466 (trên 820); dòng tổng 3 / 0 / 0 (trên 10) | holdout |
| D9 | phân loại trang bằng code | 48/48 trang | holdout (trang tự dựng) |

Số Excel trên holdout hiện chỉ có luồng Excel của D8. Mọi số riêng của D2–D6 đều đo trên bộ dev.

### 2.2 Phải sửa trước khi viết báo cáo cuối

- **Code chưa commit.**
  - Toàn bộ D8/D9 chưa commit: `pdf_classify.py`, `scan_store.py`, bộ chấm D8/D9, và các sửa ở `pdf_pages.py`, `pdf_store.py`, `pdf_excel.py`.
  - Code đã đổi sau lần chạy holdout D9: hash hiện tại khác `out/d9h/lock.txt`.
- **`days.json` lệch với báo cáo.**
  - D6 còn số của cấu hình cũ: ô bảng 1642 thay vì 1717, đúng cột 2391/2794 thay vì 2942/3062, và cờ hai nguồn hiện gần như không bật.
  - D1 đếm sai số file.
  - D2 có các số 1377/1377, 21/21, 6/6 mà agent không tìm được nguồn.
  - D4 trộn hai mẫu số (99,7 và 96,4); mục "Vai trò" lấy nhầm số 101 (đúng là 108).
  - D4 và D7 vẫn để trạng thái "đang".
  - D9: `days.json` ghi "Còn yếu" là Table-heavy 12/20, báo cáo lại ghi "Ovis lệch cột".
- **DPI không thống nhất**: code để 300, D7/D8 đo ở 200.
- **Hai luồng Excel chưa hợp nhất.**
  - Luồng "store" (dùng cho hỏi đáp) vẫn lấy giá trị bằng openpyxl, nên lỗi ngày 令和 của D2 còn đó.
  - Luồng `relations --all` chỉ có ô công thức, giá trị là float, không phải Decimal.
- **Thiếu phép kiểm trên PDF/scan.** Phép kiểm nguồn gốc, độ phủ và thuế suất (`quote_checks`) chưa nối vào luồng PDF/scan.
- **Thiếu nguồn ở scan.** Scan chỉ có số trang, không có bbox. Từng giá trị không ghi công cụ đọc, phiên bản hay lần chạy.
- **Chưa có DB và vector store.** Mọi thứ đang là file JSON.

D3 (19/29) và D5 (bộ khó) không đưa lại vào báo cáo, vì anh đã quyết bỏ. Lần đo cuối trên holdout (mục 4) sẽ cho số chia bảng mới, đo trên file chưa dùng để sửa.

## 3. Câu trả lời dự kiến cho 5 câu hỏi

Đây là giả thuyết dựa trên số đã có. Bản cuối dùng số của lần đo ở mục 4.

**(a) Đọc tách nhánh, từ schema trở đi đi chung.**
- Mỗi loại file có bộ đọc riêng:
  - Excel: calamine, openpyxl, ks, LibreOffice;
  - PDF: phân loại từng trang, rồi đọc lớp chữ hoặc chạy OvisOCR3;
  - docx và email: bộ đọc văn bản.
- Sau bước đọc, mọi nhánh đổ về một schema chung (khối, dòng, ô, nguồn), dùng chung phép kiểm và chung kho lưu.
- Bằng chứng D8: cùng nội dung, Excel giữ được công thức (183/183) và dòng tổng (3/10), còn PDF và scan thì 0. Vì vậy có file Excel thì đọc từ Excel, PDF và scan dùng để đối soát.

**(b) Bật OCR theo từng trang, không theo cả file.**
- Trang không có ký tự, hơn 10% ký tự hỏng, hoặc chữ ẩn dưới ảnh: OCR bằng OvisOCR3.
- Trang còn lại đọc lớp chữ. Lớp chữ nhanh hơn khoảng 18 lần, không dùng GPU, và ký tự đặc biệt đúng hơn (307/311 so với 281/311).
- Không dùng model layout cho trang native: Docling chậm hơn và đọc ô kém hơn Camelot.
- Bảng có kẻ khung dùng Camelot lattice. Bảng không kẻ khung dùng Camelot network và gắn cờ cho người kiểm.
- Không dùng chỉ số "table-heavy" để định tuyến (chỉ đúng 12/20).

**(c) Master tables lấy từ store chung, có người duyệt.**
- Thứ tự: khối → cột → dòng (có loại dòng: chi tiết, tiểu kế, tổng) → giá trị Decimal có trạng thái và cờ.
- Ô công thức và các cạnh quan hệ nằm ở bảng riêng.
- Map vào bảng nghiệp vụ theo khái niệm trong `config/<domain>/`: LLM đề xuất, code kiểm, người duyệt.

**(d) Structured DB là nguồn sự thật cho mọi con số.**
- Structured DB giữ: số, dòng bảng, công thức, quan hệ, cờ, phiên bản.
- RAG giữ: đoạn văn (manual, điều khoản), cùng một "document dựng từ store" cho mỗi thực thể (báo giá, bảng giá) để tìm kiếm. Document này trỏ ngược về id của store.
- Không lấy số từ RAG để tính.
- Bằng chứng: hỏi đáp Estimate, document + hàm cố định 90/90, đọc thẳng 84, SQL tự do 74 (dev).

**(e) Một `source_ref` chung gắn lên mọi giá trị và mọi chunk.**
- Gồm: `doc_id` (md5), `file`, `sheet` hoặc `page`, `cell`, `range` hoặc `bbox`, `reader`, `reader_version`, `run_id`.
- Scan chưa có bbox thì gắn cờ "nguồn chỉ tới cấp trang".
- Milvus của LocalAI hiện chỉ giữ `file_path` và `page`. Đề xuất thêm các trường trên, chỉ viết thành đề xuất, không sửa LocalAI.

## 4. Các bước làm

### B0. Dọn nền (khoảng 0,5 ngày, không đo gì)
1. Commit D8/D9 hiện tại (cần anh cho phép).
2. Sửa `days.json` và các file `.md` theo mục 2.2.
3. Thống nhất DPI ở 200, đúng điều kiện đã đo ở D7/D8.

### B1. Nối thành một luồng (khoảng 1 ngày, chỉ nối code, không thêm luật)
1. Viết `ingest(path)`: định tuyến theo loại file, PDF thì phân loại từng trang, kết quả về schema chung.
2. Hợp nhất hai luồng Excel:
   - store lấy giá trị bằng calamine và khối bằng ks (theo D3);
   - `--all` thêm ô hằng, tiền dùng Decimal;
   - bỏ `DOMAIN="sales"` viết cứng.
3. Gắn `source_ref` lên mọi giá trị. Nối `quote_checks` (nguồn gốc, độ phủ, thuế suất) vào luồng PDF/scan.
4. Kiểm hồi quy trên bộ dev: số của D2–D9 không tụt, và `load.check` cho 0 ô mất.

### B2. Lưu trữ (khoảng 0,5–1 ngày)
1. Dựng SQLite theo `docs/mo_hinh_du_lieu.md`, cập nhật theo mục 3(c) và 3(e).
2. Thêm bảng `chunk` cho RAG: mỗi chunk mang danh sách `source_ref`.
3. Đo tất định:
   - JSON → DB → JSON không mất giá trị nào;
   - mỗi chunk và mỗi giá trị mở được đúng chỗ gốc trong file.

### B3. Rubric và khoá code (trước khi chạy)
1. Một agent khác xem **cấu trúc** của `data/_answer_key/excel_holdout/` (chỉ tên trường, không xem giá trị) để biết chỉ số nào chấm được.
2. Viết `reports/d10_rubric.md` trước khi chạy.
3. Khoá code bằng commit hash.

### B4. Đo một lần trên toàn bộ bộ dữ liệu (máy local; GPU chỉ dùng cho scan, khoảng 4,5 GB)

| Bộ | Phạm vi | Chỉ số | Hiện có |
|---|---|---|---|
| `holdout_excel` xlsx | 20 workbook | giá trị và kiểu, chia bảng, cờ công thức, quan hệ, 6 tiêu chí D8 (phần chấm được) | 16 file, chỉ 6 tiêu chí D8 |
| `holdout_excel/pdf` | 241 trang | 6 tiêu chí D8, đối soát với Excel, phép kiểm | 41 trang |
| `holdout_excel/scan` | 96 trang (khoảng 18 phút GPU) | 6 tiêu chí D8, phép kiểm | 67 trang |
| Phân loại trang | mọi PDF ở trên, cộng manual holdout (134 PDF) và doc_types (15) | phân bố loại trang, thời gian; trên trang dựng thì so với nhãn | 48 trang |

- **Scan**: báo tách 29 trang chưa đọc lần nào và 67 trang đã đọc ở D7/D8.
- **Chấm**: agent khác chấm. Báo cả số tốt lẫn số xấu.

### B4+. Tuỳ chọn (mỗi mục khoảng 0,5–1 ngày, anh chọn)

**PDF thật có nhãn.**
- Bốc khoảng 30 trang có bảng từ nhóm holdout của manual, hạt giống cố định.
- Agent khác gán nhãn từ ảnh trang: số, dòng tổng, ô.
- Hiện chưa có số trích xuất nào trên PDF thật.

**So RAG với structured.**
- Khoảng 30 câu tiếng Nhật trên một công ty giả chưa mở (ví dụ `wholesale_ja`), gồm câu hỏi số, câu hỏi văn bản và câu hỏi kết hợp.
- So hai cấu hình:
  1. chỉ dùng chunk RAG;
  2. store + document dựng sẵn + hàm cố định.
- Cùng model, mỗi cấu hình chạy 1 lần.
- Đây là cách duy nhất để câu (d) có số đo trên dữ liệu chưa dùng.

### B5. Viết (khoảng 1 ngày)
1. Một doc Claude Docs gồm 2 phần:
   - **Kiến trúc đề xuất**: sơ đồ luồng, trả lời (a)–(e), mỗi câu kèm số đo;
   - **Báo cáo tổng kết**: bảng chỉ số theo bộ dữ liệu × luồng, chỗ còn yếu kèm ví dụ thật.
2. Giữ `reports/d10_bao_cao.md` cùng nội dung với doc.
3. Viết theo mục 7 của CLAUDE.md: mở đầu 3 dòng, không thuật ngữ nội bộ, ảnh có link Drive.
4. Cập nhật `days.json` mục D10 và trang `/days`: bảng tổng hợp chỉ số, rồi viewer.

## 5. Hai cách làm

| | Gọn (khoảng 2 ngày) | Đủ (khoảng 4–5 ngày) |
|---|---|---|
| Bước | B0, B3, B4, B5 | B0 → B5, cộng tuỳ chọn |
| Code | dùng nguyên luồng D8 hiện có, khoá commit | luồng `ingest()` chung và SQLite có `source_ref` |
| (c), (d), (e) | viết thành thiết kế, dựa trên số cũ | có code và số đo tất định; (d) có số đo trên dữ liệu chưa dùng nếu làm tuỳ chọn |

Đề xuất: **làm cách Gọn trước** để có ngay chỉ số trên toàn bộ dữ liệu, rồi thêm B1 + B2 nếu PM cần kiến trúc chạy được.

## 5b. Cập nhật sau khi có trang demo (2026-12-03, chiều)

Kiểm lại code sau khi bản kế hoạch trên được viết:

- **Đã có một luồng định tuyến chung: `ui/demo_run.py`.**
  - Luồng này nhận loại file từ nội dung byte, rồi đi tiếp:
    - Excel → luồng Excel D8;
    - PDF → phân loại từng trang → native thì đọc lớp chữ, scan hoặc mixed thì chạy OvisOCR3 qua code RAG của LocalAI;
    - ảnh → coi là trang scan.
  - Vì vậy B1.1 không cần viết `ingest()` mới. Chỉ cần chuyển phần định tuyến của `demo_run` vào `ingest/` (cho demo và bench gọi chung), không đổi luật.
- **Lệch DPI phải chốt trước khi khoá code.**
  - Ở `pdf_pages.py`, ghi chú nói D7/D8 đo ở 300 dpi "như LocalAI render".
  - `demo_run.py` lại ghi LocalAI render ở 200 dpi.
  - Cần đọc lại `bench/run_d7_holdout.sh`, `bench/d8_arms.py` và `ai.vision_toc` để biết số đã báo được đo ở mức nào. Lần đo cuối dùng đúng mức đó.
- **Đường OCR cho lần đo cuối: dùng đúng đường của demo** (code RAG của LocalAI + OvisOCR3), vì đây là đường sẽ triển khai. Mọi thứ khác giữ nguyên như D8, để chỉ có một thay đổi so với D8.
- **Phép kiểm trên PDF/scan:** phép tính (`page_checks`) đã được nối. Còn thiếu phép kiểm nguồn gốc, độ phủ và thuế suất của `quote_checks`, như mục 2.2 đã ghi.
- **Code vẫn chưa commit** (D8, D9, demo). Hash hiện tại khác `out/d9h/lock.txt`.

**Trang đã xem trong `holdout_excel` (để báo tách khi đo toàn bộ):**
- **Scan, 96 trang:**
  - 67 trang đã đọc ở D7/D8 (26 + 30 + 11);
  - 29 trang chưa đọc lần nào.
- **PDF, 241 trang:** 41 trang đã đọc ở D8.
- **Trang có người đã xem ảnh hoặc đầu ra:** liệt kê trong `data/_usage.md`. Số đo trên các trang này báo riêng.

**Thứ tự đề xuất (cách Gọn + phần nối luồng tối thiểu, khoảng 2,5–3 ngày):**
1. B0: commit, sửa `days.json`, chốt DPI.
2. Chuyển định tuyến của `demo_run` vào `ingest/`; nối `quote_checks` vào PDF/scan; kiểm hồi quy trên bộ dev.
3. B3: rubric viết trước + khoá commit.
4. B4: chạy 1 lần trên toàn bộ `holdout_excel` (xlsx 20, PDF 241 trang, scan 96 trang, phân loại trang cộng manual holdout); agent khác chấm.
5. B5: doc Claude Docs + md + `/days`.

Câu (c), (d), (e) viết thành thiết kế, dựa trên số đo đã có. SQLite + `source_ref` (B2) và các mục tuỳ chọn ở B4+ để sau, nếu PM cần.

## 6. Cần anh chốt

1. Cho phép commit D8/D9 hiện tại chưa (bước B0)?
2. Làm cách Gọn hay Đủ? Có làm tuỳ chọn nào ở B4+ không?
3. Doc kiến trúc và báo cáo tổng kết là 1 doc hay 2 doc?
4. Với các bộ công ty giả Haiku còn chưa mở (`wholesale_ja`, `renovation_ja`, `rental_ja`, `itservices_en`, `parts_ja`): giữ lại cho sau, hay dùng một bộ cho tuỳ chọn so RAG với structured?
