# Lưu trữ dữ liệu theo ô và hỏi đáp

2026-12-09 · Huy Doan

Thiết kế lại cách lưu dữ liệu Excel, PDF và scan vào DB và RAG, và thêm bước trả lời câu hỏi bằng gpt-oss-20b. Phép đo dùng 30 câu hỏi tiếng Nhật về 12 file Excel của 2 công ty; mỗi câu hỏi chạy trên 3 bản: Excel, PDF in từ Excel và bản scan.

**Kết quả.** Mọi ô bộ đọc trả về đều được lưu, không qua bước đoán dòng tiêu đề. Nguồn của đáp án nằm trong 10 kết quả tìm kiếm đầu ở 93% lượt với bản Excel, 83% với bản scan, 73% với bản PDF; câu trả lời đúng ở 67/90 lượt (74%).

**Hạn chế.** 5/10 lượt trả lời sai hoặc đúng một phần không có cờ cảnh báo; 13/90 lượt không có câu trả lời; câu hỏi liệt kê theo điều kiện đúng 7/15 lượt.

## 1. Phạm vi và phương pháp đánh giá

**Mục tiêu.** Lưu dữ liệu của file Excel, PDF và scan sao cho không mất ô nào và mọi số dẫn về đúng ô gốc; tìm đúng nguồn khi nhân viên kinh doanh hỏi về một mặt hàng, một khách hàng hay một điều khoản; trả lời kèm ô nguồn.

**Phạm vi.**

- 2 công ty: cho thuê thiết bị sự kiện và bán buôn thực phẩm; 12 file Excel gồm bảng giá, danh sách khách hàng, điều khoản và báo giá cũ.
- Mỗi file có thêm bản PDF in từ Excel và bản scan của PDF đó (25 trang scan).
- 30 câu hỏi tiếng Nhật soạn từ file gốc trước khi chạy, mỗi câu hỏi chạy một lần trên mỗi bản, tổng 90 lượt.

| Loại câu hỏi | Số câu |
| --- | --- |
| Tra cứu một mặt hàng, khách hàng theo tên hoặc mã | 10 |
| Tên hoặc mã viết khác cách ghi trong file (chữ toàn khổ 全角, bỏ gạch nối, katakana) | 5 |
| Một thuộc tính của một dòng | 5 |
| Liệt kê, so sánh theo điều kiện | 5 |
| Quy định, điều khoản | 5 |

**Công cụ thử nghiệm.**

- python-calamine: đọc giá trị đã lưu của mọi ô Excel.
- openpyxl: đọc công thức, ô gộp, comment, chữ gạch ngang, dòng và sheet ẩn.
- ks-xlsx-parser: chia mỗi sheet thành vùng bảng và vùng chữ.
- LibreOffice: tính lại mọi công thức để so với giá trị đã lưu.
- Camelot: tìm bảng trong PDF, cho lưới ô và toạ độ từng ô.
- pdfplumber: đọc chữ ngoài bảng và đọc lại từng ô của PDF.
- OvisOCR3 (trong LocalAI): đọc trang scan thành bảng và chữ.
- SQLite: lưu ô, vùng và chỉ mục chữ.
- bge-m3, bge-reranker-v2-m3 (trong LocalAI): tìm kiếm theo nghĩa và xếp lại kết quả.
- gpt-oss-20b: đọc bằng chứng và trả lời, chỉ qua các hàm đọc cố định.

## 2. Kết luận

**Phương án đề xuất:** lưu từng ô như file có vào DB; chia mỗi dòng bảng thành một đơn vị tìm trong RAG; tìm theo chữ và theo nghĩa rồi xếp lại; gpt-oss-20b trả lời bằng cách trích ô, hệ thống kiểm lại từng số với ô trong DB.

**Lý do lưu theo ô.** Cách lưu trước dựng bảng bằng cách đoán dòng tiêu đề, và đoán sai làm mất dòng dữ liệu mà không có cảnh báo.

- Trên 60 file của đợt đo trước, 26/35 bảng có nhiều dòng tiêu đề bị đoán sai; khoảng 52 dòng dữ liệu bị gộp vào tên cột và không tìm được nữa.
- Ví dụ: bảng lịch thu gom rác của tài liệu hướng dẫn cư dân, hai dòng “燃やすゴミ” và “燃やさないゴミ” trở thành một phần của tên cột.
- Lưu theo ô không có bước đoán này: 102.824 ô của 60 file đều được lưu, mỗi ô nằm đúng một đơn vị tìm. Tên cột do bước trả lời đọc từ các dòng đầu bảng, luôn gửi kèm dòng tìm được.

| Tiêu chí | Kết quả | Đánh giá |
| --- | --- | --- |
| Lưu đủ mọi ô bộ đọc trả về | Excel 1.216, PDF 772, scan 837 ô; không mất ô nào | Đáp ứng |
| Tìm đúng nguồn trong 10 kết quả đầu | Excel 93%, scan 83%, PDF 73% | Một phần |
| Trả lời đúng | 67/90 lượt (74%) | Một phần |
| Lượt sai hoặc đúng một phần có cờ | 5/10 lượt | Không đáp ứng |
| Tốc độ | 7 giây một câu | Đáp ứng |

## 3. Kết quả đo

Bản Excel tìm đúng nguồn nhiều nhất; bản PDF thấp nhất ở cả tìm kiếm lẫn trả lời. Mỗi bản chạy một lần trên 30 câu, nên chênh lệch vài câu giữa hai bản không đủ để kết luận.

**Tìm kiếm.** Tỉ lệ câu hỏi có ô chứa đáp án nằm trong kết quả tìm kiếm.

| Bản | Ở kết quả đầu tiên | Trong 10 kết quả đầu |
| --- | --- | --- |
| Excel | 73% | 93% |
| PDF | 53% | 73% |
| Scan | 60% | 83% |

**Trả lời.**

| Bản | Đúng | Đúng một phần | Sai | Không trả lời |
| --- | --- | --- | --- | --- |
| Excel | 24 | 1 | 1 | 4 |
| PDF | 20 | 2 | 2 | 6 |
| Scan | 23 | 2 | 2 | 3 |
| Tổng (90 lượt) | 67 (74%) | 5 | 5 | 13 |

**Theo loại câu hỏi** (số lượt đúng, cả 3 bản).

| Loại câu hỏi | Đúng |
| --- | --- |
| Tra cứu theo tên hoặc mã | 24/30 |
| Tên hoặc mã viết khác cách ghi trong file | 14/15 |
| Một thuộc tính của một dòng | 13/15 |
| Quy định, điều khoản | 9/15 |
| Liệt kê, so sánh theo điều kiện | 7/15 |

## 4. Lỗi ghi nhận

### Trả lời sai hoặc đúng một phần không có cờ (5/10 lượt)

- Báo giá, bản scan: mô hình tự cộng các dòng ra 43.500 yên, trong khi tài liệu in tổng 44.935 yên.
- Báo giá, bản PDF: mô hình tự tính thuế ra 29.192 yên, tài liệu in 30.292 yên.
- Báo giá, bản Excel: mô hình trả tiểu kế 43.000 yên thay cho tổng.
- Điều khoản, bản PDF: mô hình trả lời đặt được 3 thùng vì không tìm ra quy định chỉ nhận đặt theo bội số 2 thùng.
- Danh sách khách hàng, bản scan: câu liệt kê chỉ ra 1/2 mục.

Nguyên nhân: phép kiểm chỉ so số với ô được trích và kiểm phép tính; nó không so với ô tổng in trên tài liệu, và không biết câu trả lời thiếu quy định hay thiếu mục.

Hướng xử lý: gắn cờ mọi con số do mô hình tự tính mà không có trên tài liệu (bắt được 2 trong 5 trường hợp trên); ưu tiên trích ô tổng, thuế, tiểu kế in sẵn; với câu liệt kê, đọc cả vùng.

### Không có câu trả lời (13/90 lượt)

- 8 lượt: mô hình tìm lặp lại cùng một truy vấn đến hết số lượt mà không trả lời.
- 5 lượt: máy chủ mô hình trả về rỗng hoặc báo lỗi; 3 trong số đó là câu liệt kê trên danh sách khách hàng.

Hướng xử lý: chặn truy vấn trùng, bắt buộc trả lời ở lượt cuối, gọi lại một lần khi máy chủ lỗi.

### Câu liệt kê theo điều kiện (7/15 đúng)

- 4/8 lượt không đạt là không có câu trả lời: 3 lượt do máy chủ mô hình lỗi, 1 lượt do lặp truy vấn.
- Ở bản PDF và scan, tìm kiếm chỉ ra nguồn ở 20% câu loại này; tên khách bị cắt hoặc dính chữ ô bên cạnh khi in, ví dụ “ホクト電工” đọc thành “ホクト電工要相談”.
- Mô hình dựa vào vài dòng tìm được thay vì đọc cả bảng, nên thiếu mục.

Hướng xử lý: với câu hỏi về mọi mục thỏa điều kiện, đọc cả vùng hoặc lọc theo số.

### Bản PDF in từ Excel

- Sheet rộng hơn khổ giấy bị in tách cột sang trang sau: mã hàng ở một trang, giá ở trang khác.
- Ô ngày quá hẹp in ra “###”, nên bản PDF và scan không có ngày.

Hướng xử lý: kèm các vùng cùng trang và trang trước, sau vào kết quả tìm kiếm để mô hình đọc tiếp phần bị tách.

### Cờ báo nhầm (24/29 lượt có cờ là lượt đúng)

- Riêng bản Excel, 15/24 lượt đúng bị gắn cờ.
- Nhóm lớn nhất là số không tìm thấy nguồn (11 lượt): mô hình ghi địa chỉ ô theo nhiều kiểu khác mẫu, nên phép kiểm không dò ra ô.
- Ô công thức không lưu sẵn kết quả trong file cũng bị gắn cờ, dù giá trị tính lại đúng.

Hướng xử lý: đọc được mọi cách ghi địa chỉ ô; tách cờ thành mức cần kiểm tra và mức ghi chú.

### Các trường hợp đúng

- Tên hoặc mã viết khác cách ghi trong file (chữ toàn khổ 全角, bỏ gạch nối, katakana): 14/15 lượt đúng.
- Hỏi một thuộc tính của một dòng: 13/15 lượt đúng, dù không có bước đặt tên cột lúc lưu.

## 5. Phương án kết hợp

Dữ liệu đi qua đọc, ghép, lưu vào DB, chia đơn vị tìm cho RAG; câu hỏi đi qua tìm kiếm, trả lời và kiểm số.

1. Đọc: Excel do 4 công cụ đọc song song (giá trị; công thức và định dạng; vùng; giá trị tính lại). PDF được phân loại từng trang: trang có chữ đọc bằng Camelot và pdfplumber, trang chỉ có ảnh đọc bằng OvisOCR3.
2. Ghép: Excel ghép theo địa chỉ ô; giá trị lưu khác giá trị tính lại thì gắn cờ. PDF ghép lưới ô của Camelot với chữ ngoài bảng; ô hai công cụ đọc khác nhau thì gắn cờ.
3. Lưu vào DB: từng ô với chữ như file hiện, số thập phân chính xác, công thức, comment, vị trí và cờ.
4. RAG: mỗi dòng bảng là một đơn vị tìm; chữ ngoài bảng gộp thành đoạn tối đa 500 ký tự; chỉ mục chữ đã chuẩn hoá và vector bge-m3.
5. Hỏi đáp: tìm theo chữ và theo nghĩa, xếp lại kèm các dòng đầu của bảng; gpt-oss-20b trả lời và trích ô; hệ thống kiểm số với ô trong DB, sai thì gắn cờ, không sửa số.

![Luồng đưa Excel, PDF, scan vào DB và RAG](d11_images/luong_tong_the.png)

![Đọc Excel: 4 công cụ và cách ghép](d11_images/excel_4_cong_cu.png)

![Schema DB và RAG](d11_images/schema_db_rag.png)

![Luồng hỏi đáp trên DB và RAG](d11_images/luong_hoi_dap.png)

## 6. Tài nguyên và cấu hình chạy

- Đọc Excel và lớp chữ PDF chạy trên CPU; OCR, vector và xếp lại chạy trên GPU qua LocalAI; gpt-oss-20b chạy trên một máy GPU riêng qua vLLM.
- Lưu vào DB và RAG không dùng mô hình ngôn ngữ; chỉ bước trả lời dùng gpt-oss-20b.

| Bước | Thời gian trung bình |
| --- | --- |
| Đọc một file Excel | 1,3 giây |
| Đọc một file PDF có lớp chữ | 1,0 giây |
| OCR một trang scan | 8,3 giây |
| Trả lời một câu hỏi (tìm kiếm và mô hình) | 7,0 giây |

Máy đọc và lưu: RTX 4060 Ti 16 GB, LocalAI dùng dưới 12 GB; máy trả lời: RTX 5060 Ti 16 GB. Phiên bản: python-calamine 0.9.1, openpyxl 3.1.5, ks-xlsx-parser 0.2.1, Camelot 2.0.0, pdfplumber 0.11.10, LibreOffice 26.2, OvisOCR3, bge-m3, bge-reranker-v2-m3, gpt-oss-20b.
