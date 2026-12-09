# D10: Báo cáo tổng kết nghiên cứu trích xuất tài liệu

Bản chính: doc Claude Docs https://claude.ai/artifact/8ptkEtE1C1mxKr51u3jWtg (2026-12-04). File này giữ cùng nội dung; sơ đồ luồng chỉ có trong doc.

Báo cáo tổng kết 10 ngày nghiên cứu trích xuất dữ liệu từ Excel, PDF và ảnh scan. Kiến trúc đề xuất được đánh giá trên bộ dữ liệu cuối gồm 20 workbook, 241 trang PDF và 96 trang scan.

**Kết quả.** Mỗi loại file dùng một bộ đọc riêng rồi đưa về một cấu trúc bảng chung; OCR chỉ áp dụng cho trang không có lớp chữ dùng được; số liệu lưu trong DB, văn bản lưu trong RAG. Excel đạt 51.894/51.894 ô, PDF đạt 99,9% và scan đạt 98,9% ký tự; 99.423 giá trị được nạp vào DB, không giá trị nào bị mất hoặc bị đổi.

**Hạn chế.** Với PDF và scan, chữ và số được đọc đúng nhưng vị trí cột thường sai: chỉ 54% (PDF) và 66% (scan) giá trị nằm đúng cột, so với 95% ở Excel. Lỗi tập trung ở bảng dài không kẻ khung và bảng in tràn sang trang sau.

## 1. Phạm vi

Mục tiêu là trích xuất được dữ liệu dùng cho hỏi đáp, DB và rule từ file Excel, PDF và scan của một doanh nghiệp bất kỳ, kể cả ngành chưa gặp, mà không cần cấu hình riêng cho từng doanh nghiệp.

Trong D1–D9, nhóm xây dựng bộ dữ liệu có đáp án và chọn công cụ cho từng định dạng (mục 3). D10 hoàn thiện kiến trúc, nạp dữ liệu vào DB và RAG, và đánh giá lại trên bộ dữ liệu cuối gồm 20 workbook của 20 doanh nghiệp, mỗi doanh nghiệp một ngành (nha khoa, điều dưỡng, chế biến thực phẩm, phụ tùng ô tô, bán buôn rượu, xây dựng, điện, cho thuê thiết bị…). Mỗi workbook có bản in PDF và bản scan của bản in (với hai file dài nhất, chỉ scan 12 trang đầu); tài liệu chia thành 4 nhóm, mỗi nhóm 5 file:

| Nhóm | Ví dụ |
|---|---|
| Văn bản | FAQ, quy trình, nội quy, hướng dẫn |
| Bảng dữ liệu | Master hàng, danh sách khách hàng, lịch sử xuất hàng |
| Chứng từ | Báo giá, hoá đơn, đơn đặt hàng |
| Bảng giá kèm điều khoản | Bảng phí, điều kiện áp dụng |

## 2. Kiến trúc đề xuất

Kiến trúc gồm ba bộ đọc riêng, một cấu trúc bảng chung, một bước kiểm tra và ba nơi lưu trữ. Số liệu ở các ô DB, RAG và rule trong sơ đồ là kết quả nạp 60 file của bộ dữ liệu cuối.

*(Sơ đồ luồng trong doc: File vào → Excel / PDF (phân loại từng trang: lớp chữ hoặc OCR, trang trống bỏ qua) / Ảnh scan → Cấu trúc bảng chung → Kiểm tra → DB / RAG / Rule.)*

Tóm tắt đề xuất cho 5 câu hỏi; chi tiết tại mục 2.1–2.5.

| Câu hỏi | Đề xuất | Căn cứ |
|---|---|---|
| Pipeline chung hay tách nhánh | Tách ở bước đọc, dùng chung từ cấu trúc bảng trở đi | Excel 95% giá trị đúng cột; chuyển sang PDF còn 54% |
| Tiêu chí OCR, bố cục, nhận dạng bảng | Quyết định theo từng trang dựa trên lớp chữ; không dùng mô hình bố cục riêng | 337/337 trang đúng loại, 41 ms/trang |
| Chuẩn hoá master table | Hai tầng: cấu trúc chung cho mọi bảng; master table cho một số khái niệm nghiệp vụ, có người duyệt | 99.423 giá trị vào DB, không mất giá trị nào |
| Lưu trữ: RAG, DB hay rule | Số liệu vào DB, văn bản vào RAG, điều kiện thành rule sau khi duyệt | Mọi giá trị trong DB dẫn được về ô hoặc trang gốc; hỏi đáp trên 10 file báo giá đúng 90/90 câu khi lấy số theo cấu trúc báo giá |
| Metadata và nguồn | Mỗi giá trị và mỗi đoạn văn đều dẫn được về ô hoặc toạ độ trong file gốc | 1.043/1.043 đoạn RAG dẫn được về ô hoặc trang gốc |

### 2.1 Tách nhánh theo loại file hay dùng một pipeline chung

Đề xuất tách nhánh ở bước đọc và dùng chung từ bước cấu trúc bảng trở đi. Mỗi định dạng giữ lại lượng thông tin khác nhau nên cần bộ đọc riêng; các bước sau (kiểm tra, lưu trữ, hỏi đáp) chỉ cần xây dựng một lần.

**Các phương án đã xem xét**

| Phương án | Cách thực hiện | Kết quả |
|---|---|---|
| Một pipeline chung | Chuyển mọi file sang PDF hoặc ảnh rồi đọc bằng một công cụ | Đúng cột còn 54% (PDF), 66% (ảnh); mất 5.918 công thức, 326 ô ẩn và 72 ô ngoài vùng in; ảnh 12,9 giây/trang trên GPU |
| Đọc trực tiếp nội dung dạng văn bản | Đưa toàn bộ sheet dưới dạng văn bản vào bước hỏi đáp, không dựng bảng | 84/90 câu trên 10 file báo giá; lấy số theo cấu trúc báo giá đúng 90/90 |
| Tách nhánh đọc, dùng chung cấu trúc bảng (đề xuất) | Mỗi định dạng một bộ đọc, sau đó đưa về cấu trúc bảng chung | Excel đúng 51.894/51.894 ô, 96% giá trị đúng cột; 1,9 giây/file trên CPU |

Phần thông tin mất đi khi chuyển từ Excel sang PDF không thể khôi phục bằng một công cụ đọc tốt hơn, vì bản PDF không chứa công thức, sheet ẩn, ghi chú và tên vùng.

Ví dụ, báo giá cho thuê thiết bị khi in ra chiếm hai trang. Trang thứ hai chỉ còn các cột bên phải (金額, 備考) và số của khối tổng tiền; nhãn của các số này nằm ở trang trước.

![Trang thứ hai của báo giá cho thuê thiết bị: cột 金額 và khối tổng tiền](d10_images/d10_c5_trang_noi_tong.png)

Nguồn: [C5_イベント機材_レンタル見積_scan.pdf](https://drive.google.com/file/d/1X8nEfnq8IHI-mAxlvLKRlX7C3KRuhHeM/view), trang 6.

So sánh cùng năm ô khi đọc từ Excel và từ bản in:

| Ô | Nhãn (bản in: ở trang trước) | Công thức (chỉ có trong Excel) | Bản in (trang sau) |
|---|---|---|---|
| E19 | 小計 | =SUM(E10:E17) | 281,200 |
| E20 | 長期割引(3日以上10%) | =IF(B7>=3,-ROUNDDOWN(E19*0.1,0),0) | ▲28,120 |
| E21 | 税抜合計 | =E19+E20 | 253,080 |
| E22 | 消費税(10%) | =ROUNDDOWN(E21*0.1,0) | 25,308 |
| E23 | 総合計 | =E21+E22 | 278,388 |

Excel giữ đầy đủ cách tính: giảm 10% khi thuê từ 3 ngày, thuế làm tròn xuống, tổng được cộng từ các ô cụ thể. Bản in không còn công thức, và nhãn với số nằm ở hai trang khác nhau, nên phải ghép hai trang mới biết mỗi số là gì.

**Phân luồng file**

1. File Excel (.xlsx, .xlsm) đi vào nhánh Excel; file .xls được chuyển sang .xlsx bằng LibreOffice trước khi đọc.
2. File PDF được phân loại theo từng trang (mục 2.2). Trang có lớp chữ đi vào nhánh lớp chữ, trang scan và trang mixed đi vào nhánh OCR, trang trống được bỏ qua. Một file có thể đi qua cả hai nhánh.
3. Ảnh chụp (PNG, JPG, TIFF nhiều trang) đi vào nhánh OCR, mỗi ảnh là một trang.

**Bộ đọc theo nhánh**

| Nhánh | Công cụ | Thời gian, thiết bị |
|---|---|---|
| Excel | python-calamine (giá trị), openpyxl (công thức, ô gộp, định dạng, phần ẩn), ks-xlsx-parser (ranh giới bảng), LibreOffice (tính lại công thức) | 1,9 giây/file, CPU |
| PDF có lớp chữ | Camelot (bảng), pdfplumber (văn bản ngoài bảng, toạ độ) | 0,6 giây/trang, CPU |
| Scan, ảnh | OvisOCR3 trong bước đọc ảnh của LocalAI | 12,9 giây/trang, GPU 5,3 GB |

**Thành phần dùng chung sau bước đọc**

- Cấu trúc bảng chung gồm khối, cột, dòng và giá trị; mỗi giá trị kèm nguồn (mục 2.3).
- Kiểm tra số học (số lượng × đơn giá = thành tiền, tổng các dòng = tổng cộng) dùng chung cho cả ba nhánh. Trên 96 trang có đủ ba định dạng, phép nhân khớp 487/487 dòng ở PDF và 486/486 dòng ở scan.
- Cờ cảnh báo (mục 2.2) và lưu trữ (mục 2.3, 2.4).

**Trường hợp có cả Excel và PDF của cùng tài liệu**

Dữ liệu được đọc từ Excel, bản PDF dùng để đối chiếu. Kết quả đo ở D6 trên 37 PDF có kèm file Excel:

- 3.816/4.283 ô bảng được gán về ô Excel, cả 3.816 ô đều đúng;
- phát hiện 20/20 ô Camelot đọc sai;
- phát hiện 12 ô mà file Excel còn lưu giá trị cũ trong khi bản PDF in giá trị mới.

### 2.2 Tiêu chí dùng OCR, phân tích bố cục và nhận dạng bảng

Cách đọc được chọn riêng cho từng trang, dựa trên lớp chữ của trang đó. OCR chỉ chạy khi trang không có lớp chữ dùng được. Hệ thống không dùng mô hình phân tích bố cục hay bước nhận dạng bảng riêng: với trang có chữ, Camelot đọc bảng; với trang scan, OvisOCR3 trả về bảng trực tiếp.

**Bước 1. Phân loại trang (41 ms/trang, CPU)**

| Loại trang | Dấu hiệu | Ngưỡng | Xử lý |
|---|---|---|---|
| Trống | Không có ký tự; chuyển trang thành ảnh thì trắng hoàn toàn | – | Bỏ qua |
| Scan | Không có lớp chữ, hoặc nhiều ký tự không đổi được thành chữ | Trên 10% ký tự lỗi | OCR |
| Mixed | Lớp chữ bị ẩn hoặc nằm dưới ảnh; chuyển trang thành ảnh, có hay bỏ lớp chữ đều ra cùng một hình | Trên 50% ký tự bị ẩn | OCR, bỏ lớp chữ |
| Có chữ | Các trường hợp còn lại | – | Camelot + pdfplumber |

- Ngưỡng 10% và 50% chừa chỗ cho trường hợp thường gặp: vài ký hiệu lạ trên trang có chữ, hoặc vài chữ bị con dấu che. Lớp chữ do máy quét tạo thì hỏng hoặc bị ẩn gần như toàn bộ.
- Các dấu hiệu chỉ dựa trên ký tự và việc chữ có hiện ra hay không, nên không phụ thuộc vào ngành hay ngôn ngữ của tài liệu.
- Không dùng diện tích ảnh làm tiêu chí. Trang hướng dẫn có ảnh chụp màn hình chiếm 50–70% diện tích nhưng chữ vẫn nằm ngoài ảnh; trên bộ tài liệu hướng dẫn dùng ở D9, tiêu chí này chuyển nhầm 91 trang như vậy sang OCR.
- Phân loại đúng 48/48 trang trên bộ kiểm tra gồm đủ các trường hợp (trang xoay 90°, ảnh đè lên chữ, ảnh quét có lớp chữ ẩn) và 337/337 trang đúng trên bộ dữ liệu cuối.

Bốn trang mẫu và kết quả phân loại của từng trang:

![Bốn loại trang và kết quả phân loại](d10_images/d10_page_kinds.png)

Nguồn: [d9h_01.pdf](https://drive.google.com/file/d/1zpK4TLHCGTJjtaYFmOgQ1CtFKBBryMB9/view), trang 15 (có chữ, kèm sơ đồ lớn), trang 12 (scan), trang 14 (trống); [d9h_02.pdf](https://drive.google.com/file/d/10OwfltUZYoSTd-3VlRZt5RlgarYlbhNY/view), trang 2 (mixed, ảnh quét có lớp chữ ẩn).

Trang thứ nhất có sơ đồ chiếm gần nửa trang nhưng chữ vẫn hiển thị nên được đọc từ lớp chữ. Trang mixed trông giống trang có chữ, nhưng nội dung thực nằm trong ảnh và lớp chữ phía trên bị ẩn.

**Bước 2. OCR cho trang scan và trang mixed**

- OvisOCR3 chạy trong bước đọc ảnh của LocalAI. Mỗi trang được chuyển thành ảnh 200 dpi và gửi cho mô hình; vùng ảnh trong trang được đọc thêm một lần, và trang bị lặp chữ được đọc lại.
- OvisOCR3 trả về văn bản theo thứ tự đọc và giữ cấu trúc bảng. Trên 6 trang bảng, OvisOCR3 đúng 217/228 ô, trong khi HunyuanOCR (mô hình mặc định của LocalAI) đúng 113/228 ô và bỏ sót một phần trang mà không cảnh báo.
- OCR mất 12,7 giây/trang (12,9 giây/trang tính cả bước đưa về cấu trúc bảng); mô hình chiếm 5,3 GB bộ nhớ GPU, trong giới hạn 10–12 GB.

**Lý do không dùng bước phân tích bố cục riêng**

- Với trang có chữ, Camelot và pdfplumber đã cho biết vị trí từng ô và từng dòng. Docling, công cụ có mô hình bố cục, chậm hơn khoảng 6 lần và đọc ô bảng kém hơn Camelot (1.552 so với 1.717 trên 1.768 ô).
- Với trang scan, OvisOCR3 đã trả về thứ tự đọc và bảng ngay trong kết quả đọc trang.

**Đọc bảng theo loại trang**

- Với trang có chữ, Camelot tự chọn cách dựng ô: theo đường kẻ nếu có, nếu không thì dựa vào các cột chữ thẳng hàng. Với bảng không kẻ khung, Camelot đúng 192/222 ô, pdfplumber chỉ đúng 20/222.
- Với trang scan, bảng do OvisOCR3 trả về được chuyển sang cấu trúc bảng chung.

**Tiêu chí chuyển cho người kiểm tra**

Hệ thống gắn cờ cảnh báo và không tự sửa số. Trên 60 file của bộ dữ liệu cuối có 615 cờ:

| Lý do gắn cờ | Excel | PDF | Scan |
|---|---|---|---|
| Giá trị khác kiểu với các ô còn lại trong cột (chữ trong cột số) | 4 | 287 | 3 |
| Không xác định được dòng tiêu đề | 33 | 147 | 5 |
| Camelot và pdfplumber đọc ra nội dung khác nhau | – | 40 | – |
| Dòng tổng không khớp tổng các dòng | 0 | 6 | 4 |
| Chữ gạch ngang, phần bị ẩn, công thức không có kết quả lưu sẵn | 71 | – | – |
| Lý do khác (cột lẫn phần trăm và số thường, công thức khác các ô cùng cột…) | 11 | 2 | 2 |

Khi có file Excel, ô trên PDF không khớp với ô Excel nào cũng được gắn cờ (mục 2.1).

### 2.3 Chuẩn hoá bảng và lưu vào cơ sở dữ liệu

Đề xuất chuẩn hoá theo hai tầng. Tầng 1 đưa mọi bảng về một cấu trúc chung, chạy tự động hoàn toàn và giống nhau cho mọi ngành. Tầng 2 đưa một số loại dữ liệu nghiệp vụ (hàng hoá và giá, dòng báo giá, khách hàng) vào master table theo danh mục khái niệm trong cấu hình; các trường hợp không khớp do người duyệt quyết định. Không chuyển mọi bảng thành bảng quan hệ riêng, vì mỗi doanh nghiệp mới sẽ cần một schema mới.

Bước 1–4 dưới đây đã chạy cho cả ba nhánh: kết quả đọc 60 file của bộ dữ liệu cuối đã được nạp vào cơ sở dữ liệu SQLite. Bước 5 (master table) ở mức thiết kế.

**Quy trình từ file đến master table**

1. Bộ đọc của từng nhánh trả về ô, bảng và vị trí (mục 2.1).
2. Dựng cấu trúc bảng chung: xác định dòng tiêu đề, ghép tiêu đề nhiều tầng, phân loại từng dòng và chuẩn hoá giá trị.
3. Chạy kiểm tra và gắn cờ; hệ thống không tự sửa số.
4. Lưu vào DB tầng 1 kèm nguồn của từng giá trị.
5. Với bảng thuộc khái niệm nghiệp vụ (hàng hoá và giá, dòng báo giá, khách hàng), ghép từng cột với một trường của master table theo danh mục khái niệm, kiểm tra phép tính, chuyển các trường hợp chưa chắc chắn cho người duyệt, sau đó ghi vào master table.

**Quy tắc chuẩn hoá giá trị**

| Loại | Cách chuẩn hoá | Ví dụ |
|---|---|---|
| Tiền, số | Giữ nguyên độ chính xác, không làm tròn; bỏ dấu phân cách hàng nghìn; hiểu đúng số âm viết bằng ▲, △, (…) | "▲ 3,000" thành −3000 |
| Ngày | Định dạng năm-tháng-ngày; đổi số seri ngày của Excel và lịch 令和 | 令和6年08月07日 thành 2024-08-07 |
| Phần trăm | Số thập phân | 8% thành 0.08 |
| Chữ | Giữ nguyên, không đổi hoa thường, không đổi ký tự toàn góc | 鶏もも肉 2kg※ |
| Tiêu đề nhiều tầng | Nối bằng " / " | 価格(円/枚) / 工務店 / 税込 |
| Loại dòng | Dữ liệu, nhóm, tổng, dòng dưới tổng, ghi chú; dòng tổng nhận theo nhãn (小計, 合計, Total…) đi kèm số hoặc công thức | Dòng 小計 là dòng tổng; 消費税, 総合計 ngay dưới là dòng dưới tổng |

Chữ gốc luôn được lưu cạnh giá trị đã chuẩn hoá để đối chiếu với file.

**Các bảng trong DB tầng 1 sau khi nạp 60 file**

| Bảng | Mỗi dòng là | Nội dung | Số dòng |
|---|---|---|---|
| File, sheet / trang | Một file, một sheet hoặc trang | Tên, md5, công cụ đọc, lần chạy | 60 file, 396 sheet / trang |
| Khối, cột, dòng | Một bảng, một cột, một dòng | Vị trí, tiêu đề, kiểu dữ liệu, loại dòng | 438 khối, 2.950 cột, 13.649 dòng |
| Giá trị | Một ô | Chữ gốc, giá trị chuẩn hoá, công thức, nguồn, trạng thái, cờ | 99.423 |
| Ô gộp, quan hệ | Một vùng gộp, một quan hệ giữa hai ô | Vùng gộp; ô nào lấy số từ ô nào | 721 vùng gộp, 12.258 quan hệ |
| Cờ | Một điểm cần kiểm tra | Lý do, các ô liên quan | 615 |
| Rule đề xuất, đoạn RAG | Một câu điều kiện, một đoạn tìm kiếm | Câu gốc, công thức, ô nguồn | 79 rule đề xuất, 1.043 đoạn |

Schema chỉ mô tả cấu trúc chung (khối, cột, dòng, giá trị), giống nhau cho mọi ngành. Ý nghĩa riêng của từng ngành nằm trong cấu hình khái niệm.

**Trạng thái giá trị trong DB**

| Trạng thái | Ý nghĩa | Excel | PDF | Scan |
|---|---|---|---|---|
| Chắc chắn | Đọc trực tiếp từ Excel hoặc lớp chữ PDF, không phải đoán | 50.782 | 41.198 | 0 |
| Suy ra | Hệ thống tự suy ra hoặc đọc qua OCR; dùng để tính được nhưng kèm ghi chú cần xác nhận | 231 | 8 | 6.554 |
| Không chắc chắn | Phần bị ẩn, chữ gạch ngang, công thức không có kết quả lưu sẵn, giá trị khác kiểu với cột; không dùng để tính | 357 | 290 | 3 |

Giá trị đọc qua OCR không được xếp mức "chắc chắn", vì OCR có thể đọc sai hoặc gán sai cột mà không cảnh báo (mục 5.1).

**Ví dụ: dòng đầu tiên của hoá đơn bán buôn thực phẩm ở ba định dạng**

| Cột | Excel | PDF | Scan |
|---|---|---|---|
| 日付 | 2025-10-02 (kiểu ngày) | 10/2 (kiểu chuỗi) | 10/2 (kiểu chuỗi) |
| 品名 | 鶏もも肉 2kg※ | 鶏もも肉 2kg※ | 鶏もも肉 2kg※ |
| 数量 × 単価 | 6 × 2380 | 6 × 2380 | 6 × 2380 |
| 金額 | 14280, công thức =E14*G14 | 14280 | 14280 |
| Nguồn | Sheet 請求書, ô H14 | Trang 1, toạ độ ô | Trang 1 |

Cả ba định dạng cho cùng con số. Khác biệt nằm ở trường ngày (PDF chỉ in "10/2", không có năm), công thức (chỉ có trong Excel) và mức chi tiết của nguồn.

**Tầng 2: ghép vào master table (thiết kế)**

1. Hệ thống ghép cột với trường theo danh mục khái niệm của ngành trong cấu hình (単価, 価格, Unit price đều là đơn giá; 金額 là thành tiền; 品番 là mã hàng). Cột không khớp khái niệm nào được để trống và gắn cờ.
2. Hệ thống kiểm tra kiểu dữ liệu, phép tính số lượng × đơn giá = thành tiền, tổng các dòng, và một mã hàng không có hai giá khác nhau.
3. Người duyệt xác nhận. Quyết định được lưu theo bố cục file và tự áp dụng cho các file cùng mẫu về sau.
4. Khi tải lên phiên bản mới của cùng file, hệ thống tạo phiên bản mới; phiên bản cũ hết hiệu lực nhưng không bị xoá.

**Số liệu đánh giá**

- 99.423 giá trị được nạp vào DB, không giá trị nào bị mất, bị đổi hoặc thiếu nguồn.
- Cả 51.894 ô Excel đều có chỗ trong DB, trong bảng hoặc dưới dạng văn bản. Một ô ghi chú nằm dưới vùng gộp, không thuộc bảng nào, được lưu dạng văn bản và gắn cờ.
- Ở D6, trên 37 PDF, bước đọc PDF đổi đúng 1.791/1.791 số từ chữ sang dạng số và phân loại đúng 3.264/3.270 dòng.
- Điểm yếu lớn nhất của bước này là tiêu đề cột ở PDF và scan (mục 4.1, 5.1).

### 2.4 Chia dữ liệu vào DB, RAG và rule

Dữ liệu được chia theo từng phần nội dung trong file, không theo cả file. Số liệu và bảng lưu trong DB có cấu trúc, đoạn văn lưu trong RAG, câu điều kiện được chuyển thành rule sau khi người phụ trách duyệt. Số liệu để tính chỉ lấy từ DB; RAG chỉ dùng để tìm kiếm.

**Nơi lưu theo loại nội dung**

| Nội dung | Nơi lưu | Lý do |
|---|---|---|
| Bảng có số liệu: bảng giá, master hàng, báo giá, hoá đơn, lịch sử giao dịch | DB | Cần tra đúng ô và tính toán |
| Thông tin đầu chứng từ: số báo giá, ngày, khách hàng, hạn thanh toán | DB | Là thuộc tính của chứng từ, dùng để lọc và tra cứu |
| Đoạn văn: FAQ, quy trình, hướng dẫn, điều khoản | RAG | Dùng cho câu hỏi về cách làm, không cần tính toán |
| Câu điều kiện: chiết khấu theo số lượng, phụ phí, làm tròn, thời hạn hiệu lực | Rule; câu gốc vẫn lưu trong RAG | Rule chỉ chạy sau khi được duyệt; trước đó hệ thống trả lời dựa trên câu gốc |
| Phần bị ẩn, chữ gạch ngang, giá cũ | DB, gắn cờ | Lưu để tra cứu, không dùng để tính khi chưa được xác nhận |

**Ví dụ trên bộ dữ liệu cuối (đọc từ Excel)**

| File | DB | Rule đề xuất | RAG |
|---|---|---|---|
| FAQ phòng khám nha khoa | Bảng FAQ (phân loại, ngày cập nhật) | – | Mỗi cặp hỏi đáp một đoạn |
| Lịch sử xuất hàng vật tư nông nghiệp | 5.200 dòng xuất hàng, 2 bảng tổng hợp | Ghi chú ※ về cách tính tiền | Ghi chú cách tính, mô tả các bảng |
| Hoá đơn bán buôn thực phẩm | Đầu chứng từ, dòng hàng, thuế 8% và 10%, tổng | Thuế từng mức làm tròn xuống; comment giảm 3.000 yên khi tiền thịt tháng 10 từ 50.000 yên | Mô tả các bảng, comment |
| Bảng giá vật liệu xây dựng | 2 bảng giá, bảng thuế suất và hệ số | 6 nhóm công thức (giá có thuế, giá đại lý 78%); miễn phí giao hàng cho đơn từ 100.000 yên | Đầu trang, ghi chú, giá cũ trong comment |
| Báo giá cho thuê thiết bị sự kiện | 12 báo giá, dòng thiết bị, tổng | Giảm 10% khi thuê từ 3 ngày (công thức IF); thuế làm tròn xuống; ghi chú ※ về phí vận chuyển và huỷ do mưa | Phí vận chuyển, điều kiện huỷ do mưa |

Hệ thống trích được 79 rule đề xuất: 51 từ Excel (26 nhóm công thức có IF, ROUND, MIN, MAX và 25 ghi chú, comment), 15 từ PDF và 13 từ scan. PDF và scan chỉ có ghi chú vì bản in không còn công thức. Toàn bộ rule đề xuất ở trạng thái chờ duyệt và không chạy trước khi được duyệt.

Sheet ẩn 旧価格 (giá cũ) trong master nhạc cụ vẫn được lưu vào DB kèm cờ và không được dùng để báo giá khi chưa có xác nhận.

Mỗi hình dưới đây gồm trang scan và dữ liệu đã lưu cho trang đó. Ô nền vàng là giá trị ở mức "suy ra" do đọc qua OCR.

Hình 1. Hướng dẫn dành cho người thuê căn hộ (nhóm văn bản). Đoạn văn được lưu vào RAG, hai bảng tra cứu (lịch thu gom rác, số liên lạc) được lưu vào DB. Cả hai bảng bị gộp hai dòng dữ liệu đầu vào tiêu đề cột, lỗi tiêu đề cột nêu ở mục 4.2.

![Hướng dẫn người thuê căn hộ, trang scan](d10_images/d10_db_A4_goc.png)

Nguồn: [A4_賃貸マンション_入居のしおり_scan.pdf](https://drive.google.com/file/d/1qLwx9l2iuqlEqxTUpZwVmYePTZBvoW4l/view), trang 1.

![Hướng dẫn người thuê căn hộ, dữ liệu đã lưu](d10_images/d10_db_A4_kq.png)

Hình 2. Bảng giá vật liệu xây dựng. Hai bảng giá được lưu vào DB, điều kiện miễn phí giao hàng được trích thành rule đề xuất. Câu "税込価格は1円未満切捨て" ở đầu trang chỉ được lưu dạng văn bản, không thành rule đề xuất (mục 5.3).

![Bảng giá vật liệu xây dựng, trang scan](d10_images/d10_db_B3_goc.png)

Nguồn: [B3_建材卸_価格表_scan.pdf](https://drive.google.com/file/d/1PDq1YCcptoIRvwt_PAH8S3XYg5wR8cVj/view), trang 1.

![Bảng giá vật liệu xây dựng, dữ liệu đã lưu](d10_images/d10_db_B3_kq.png)

Hình 3. Hoá đơn bán buôn thực phẩm. Khối tổng tiền, 18 dòng hàng và khối tổng cộng được lưu vào DB. Phần đầu chứng từ không dựng được thành bảng nên được lưu vào RAG; khi đọc từ Excel, phần này nằm trong DB. Chú thích "※印は軽減税率（8%）対象品目です" được trích thành rule đề xuất.

![Hoá đơn bán buôn thực phẩm, trang scan](d10_images/d10_db_C3_goc.png)

Nguồn: [C3_食品卸_請求書_scan.pdf](https://drive.google.com/file/d/1ciKnkWyHxAIP78ZUjHHUoofEN6HTBar_/view), trang 1.

![Hoá đơn bán buôn thực phẩm, dữ liệu đã lưu](d10_images/d10_db_C3_kq.png)

**Nội dung kho RAG**

Bộ dữ liệu cuối tạo ra 1.043 đoạn, tìm bằng cả vector (bge-m3) lẫn từ khoá:

- 388 đoạn văn bản ngoài bảng, mỗi đoạn tối đa 500 ký tự;
- 438 đoạn mô tả bảng (tên cột, số dòng, một số dòng đầu) để tìm ra bảng bằng câu hỏi thông thường, mỗi đoạn trỏ về bảng của nó trong DB;
- 203 đoạn dòng bảng, lấy từ các bảng có cột văn bản dài (FAQ, quy trình);
- 14 đoạn ghi chú và comment.

Số liệu trong đoạn RAG chỉ dùng để tìm đúng chứng từ; số liệu dùng để tính toán luôn lấy từ DB.

**Các bước làm rule (bước 1 đã chạy, bước 2–4 là thiết kế)**

1. Hệ thống trích câu gốc và ô nguồn từ công thức có điều kiện hoặc làm tròn, ghi chú ※ và comment (ví dụ "長期割引(3日以上10%)").
2. Người phụ trách viết rule có cấu trúc gồm điều kiện (số ngày ≥ 3), phạm vi (các dòng thiết bị của báo giá) và mức giảm (10%). Nếu file Excel đã có công thức cho điều kiện đó (ví dụ =IF(B7>=3,…) ở mục 2.1), rule lấy luôn từ công thức này.
3. Người duyệt xác nhận, đặc biệt ở ranh giới điều kiện (以上 hay 超) và phạm vi áp dụng.
4. Chỉ rule đã duyệt mới được đưa vào chạy. Đơn giá và tỷ lệ mà rule sử dụng vẫn lấy từ DB.

**Lý do không lưu toàn bộ vào RAG**

Khi bảng bị chia thành các đoạn văn bản, dễ lấy nhầm dòng hoặc cột. Trong thử nghiệm hỏi đáp trên 10 file báo giá với 90 câu hỏi, lấy số theo cấu trúc dựng riêng cho báo giá đúng 90/90 câu, đọc thẳng toàn bộ sheet dạng văn bản đúng 84/90 câu, còn tra bằng SQL trên bảng có nhãn cột chỉ đúng 74/90 câu. Cách lấy số theo cấu trúc báo giá được điều chỉnh trên chính 90 câu này.

### 2.5 Metadata và nguồn dữ liệu

Mỗi giá trị trong DB và mỗi đoạn trong RAG đều có bản ghi nguồn, nhờ đó từ bất kỳ câu trả lời nào cũng mở được đúng vị trí trong file gốc. Với Excel và PDF có lớp chữ, nguồn ghi tới từng ô hoặc toạ độ; với scan, nguồn chỉ ghi tới trang.

**Các trường nguồn (ví dụ: ô thành tiền ở dòng đầu hoá đơn thực phẩm)**

| Trường | Excel | PDF có lớp chữ | Scan |
|---|---|---|---|
| File | Tên file và mã md5 | Như Excel | Tên file, mã md5 của từng trang |
| Sheet / trang | Sheet 請求書 | Trang 1 | Trang 1 |
| Ô | H14 | G2 (ô trên lưới bảng của trang) | Không có |
| Toạ độ trên trang | Không có | (382.8, 193.1)–(435.6, 204.4) pt | Không có |
| Công cụ đọc | calamine, openpyxl, ks-xlsx-parser, LibreOffice | Phân loại trang, Camelot, pdfplumber | Phân loại trang, OvisOCR3 |
| Lần chạy | Thời điểm chạy, phiên bản mã nguồn, phiên bản từng thư viện | Như Excel | Như Excel |

Ngoài nguồn, mỗi giá trị còn lưu chữ gốc, giá trị chuẩn hoá, công thức (nếu có), trạng thái và danh sách cờ (mục 2.3). Công cụ đọc và lần chạy được ghi theo file; mọi giá trị của cùng một file trỏ về cùng một lần chạy.

**Công dụng của thông tin nguồn**

- Từ một con số, người dùng mở được đúng ô trong Excel hoặc đúng vùng trên trang PDF; trang xem dữ liệu khoanh vùng đó trên ảnh trang.
- Kiểm tra và cờ chỉ ra chính xác ô cần xem, thay vì chỉ báo lỗi ở cấp trang.
- Khi có cả Excel và PDF của cùng tài liệu, nguồn theo ô cho phép đối chiếu hai bản. Ở D6, trên 37 PDF, 3.816/4.283 ô được gán về ô Excel và cả 3.816 ô đều đúng; ô không chắc chắn được để trống, không đoán.
- Mỗi đoạn RAG lưu danh sách nguồn của các giá trị và dòng chữ trong đoạn. Cả 1.043 đoạn có nguồn (tổng 11.609 nguồn); mọi nguồn mở được và nội dung tại nguồn có trong đoạn.

## 3. Kết quả các ngày trước

Phương án chọn ở từng ngày, đánh giá trên bộ file có đáp án; chi tiết trong các doc D2–D9.

- Excel (D2–D5): calamine, openpyxl, ks-xlsx-parser và LibreOffice; trên bộ kiểm tra, đúng toàn bộ quan hệ ô, chỉ sai 1 ô giá trị (ngày đặc biệt của hệ ngày 1904, mọi công cụ đều sai) và 1/363 công thức tính lại (hàm LAMBDA).
- PDF có lớp chữ (D6): Camelot và pdfplumber; đúng 1.717/1.768 ô bảng.
- Scan (D7, D9): OvisOCR3, đúng 217/228 ô bảng; phân loại trang bằng luật cố định, không dùng mô hình, đúng 48/48 trang.
- Ba định dạng (D8): ưu tiên Excel khi có; số giá trị đúng cột lần lượt 740, 501 và 466 trên 820 ở Excel, PDF và scan.

## 4. Đánh giá trên bộ dữ liệu cuối

Cả ba định dạng đều đọc gần đầy đủ chữ và số. PDF và scan kém Excel ở cấu trúc bảng, cụ thể là vị trí cột của giá trị và việc nhận ra dòng tổng.

### 4.1 96 trang có đủ Excel, PDF và scan

| Tiêu chí | Excel | PDF | Scan |
|---|---|---|---|
| Chữ | 4.481/4.481 | 4.477/4.481 | 4.433/4.481 |
| Số tiền | 396/396 | 381/383 | 381/381 |
| Bảng phát hiện được | 97/97 | 89/97 | 92/97 |
| Giá trị đúng cột | 2.630/2.756 (95%) | 1.498/2.756 (54%) | 1.811/2.756 (66%) |
| Ô gộp | 36/36 | 14/14 | 3/14 |
| Dòng tổng | 35/41 | 16/41 | 16/41 |

- Giá trị đúng cột tính trên các trang có in dòng tiêu đề cột. Trên các trang nối không in lại dòng tiêu đề (437 giá trị), PDF và scan gần như không gắn được tiêu đề cột cho giá trị nào.
- Ký tự đặc biệt (▲, ¥, ㎡, chữ toàn góc): Excel 1.494/1.494, PDF 1.486/1.494, scan 1.441/1.494.
- Trên các bảng đọc được, kiểm tra số lượng × đơn giá = thành tiền khớp 487/487 dòng ở PDF và 486/486 dòng ở scan.

### 4.2 Theo nhóm tài liệu

Tỷ lệ giá trị đúng cột trên các trang của mục 4.1:

| Nhóm | Excel | PDF | Scan |
|---|---|---|---|
| Văn bản | 71% | 89% | 56% |
| Bảng dữ liệu | 100% | 35% | 58% |
| Chứng từ | 100% | 91% | 89% |
| Bảng giá kèm điều khoản | 86% | 91% | 87% |

- Báo giá, hoá đơn và bảng giá đọc từ PDF hoặc scan vẫn đạt 87–91% giá trị đúng cột.
- Điểm yếu tập trung ở bảng dữ liệu dài không kẻ khung (mục 5.1).
- Ở nhóm văn bản, Excel chỉ đạt 71% vì ở bảng có tiêu đề hai tầng và ở hai bảng đặt cạnh nhau, bộ tách bảng gộp nhầm một đến hai dòng dữ liệu đầu vào tiêu đề.

### 4.3 241 trang PDF so với Excel

Bao gồm 145 trang không có bản scan.

| Tiêu chí | Excel | PDF |
|---|---|---|
| Chữ | 24.906/24.906 | 24.902/24.906 |
| Số tiền | 520/520 | 494/498 |
| Bảng phát hiện được | 242/242 | 234/242 |
| Giá trị đúng cột | 15.330/15.456 (99%) | 1.657/15.456 (11%) |
| Dòng tổng | 56/62 | 16/62 |

Tỷ lệ 11% chủ yếu do một file: danh sách xuất hàng 143 trang chiếm 13.761/15.456 giá trị và chỉ đúng 56, do mọi trang đều sai theo cùng một kiểu. 19 file còn lại đạt 1.601/1.695 (94%).

### 4.4 Excel trên toàn bộ workbook

Bao gồm cả phần không in ra: sheet, dòng và cột ẩn.

| Chỉ số | Kết quả |
|---|---|
| Giá trị ô | 51.894/51.894 |
| Công thức đúng nguyên văn | 5.838/5.918 |
| Công thức tính lại đúng | 5.917/5.918 |
| Tham chiếu từ công thức tới ô nguồn | 11.795/11.795 |
| Bảng tách đúng | 61/70 |
| Sheet, dòng, cột ẩn nhận ra được | 9/9 sheet, 10/10 dòng, 2/2 cột |

### 4.5 Phân loại trang

337/337 trang đúng loại, 40/40 file đúng toàn bộ các trang, thời gian trung bình 41 ms/trang.

### 4.6 Nạp dữ liệu vào DB và RAG

Mỗi file được xử lý riêng, nên một tài liệu có đủ ba định dạng thành ba file trong DB.

| Dữ liệu lưu | Excel | PDF | Scan |
|---|---|---|---|
| Giá trị trong bảng | 51.370 | 41.496 | 6.557 |
| Vùng ô gộp | 665 | 40 | 16 |
| Đoạn RAG | 297 | 519 | 227 |
| Rule đề xuất | 51 | 15 | 13 |
| Cờ cần kiểm tra | 119 | 482 | 14 |

- Không giá trị nào bị mất, bị đổi hoặc thiếu nguồn khi chuyển từ bộ đọc vào DB; toàn bộ 721 vùng ô gộp được giữ nguyên.
- PDF tạo nhiều đoạn RAG nhất vì văn bản ngoài bảng và các khối không dựng được thành bảng đều được lưu dưới dạng đoạn văn.

## 5. Hạn chế

Hạn chế dưới đây gom từ cả 10 ngày, xếp theo mức ảnh hưởng. Nghiêm trọng nhất là cấu trúc bảng ở PDF và scan khi bảng không kẻ khung: số liệu vẫn đọc đúng nên kiểm tra số lượng × đơn giá không phát hiện được lỗi.

### 5.1 Bảng không kẻ khung: giá trị lệch cột

Danh sách xuất hàng dài 143 trang khi in, khoảng 37 dòng mỗi trang, không có đường kẻ. Trang 1 của bản scan:

![Trang 1 bản scan của danh sách xuất hàng](d10_images/d10_b4_p1_scan.png)

Nguồn: [B4_農業資材_出荷実績_scan.pdf](https://drive.google.com/file/d/158EO2486BU6WZ7BbC9aud23xkwd21fCU/view), trang 1.

Dòng đầu tiên trong kết quả của OvisOCR3:

| Cột trên trang | Giá trị trên trang | Giá trị OvisOCR3 gán vào cột |
|---|---|---|
| 出荷日時 | 2025/4/1 8:30 | 2025/4/1 8:30 C0012 |
| 得意先コード | C0012 | みどり野ファーム |
| 数量 | 50 | 165 |
| 単価 | 165 | 8,250 |
| 金額 | 8,250 | (trống) |

- Với bản scan, OvisOCR3 gộp ngày giờ và mã khách hàng vào một ô, khiến các giá trị phía sau lệch sang trái một cột. Bản thân các con số vẫn đúng (50 × 165 = 8,250).
- Với bản PDF của cùng file, Camelot gộp ba cột 出荷日時, 得意先コード, 得意先名 thành một ô ("陽だまり果樹園 2025/9/8 8:30 C0103"). Dòng đầu trang "出荷明細 2025年度上期" cũng lọt vào bảng nên dòng tiêu đề bị coi là dữ liệu, chỉ 56/13.761 giá trị đúng cột.
- Hướng xử lý: so sánh số ô của mỗi dòng với số cột tiêu đề và gắn cờ khi lệch; dòng lặp lại ở đầu mọi trang được coi là đầu trang và loại khỏi bảng.

### 5.2 Dòng tổng và bảng in tràn trang

- Sheet rộng khi in bị tách thành hai trang: nhãn 小計, 総合計 ở trang trước, số liệu ở trang sau. PDF và scan đọc đúng số (báo giá đầu tiên trong file cho thuê thiết bị: 総合計 58,300) nhưng không nhận ra đó là dòng tổng; kết quả 16/41.
- Excel đạt 35/41. 6 dòng còn lại có nhãn tổng không theo dạng quen thuộc (ví dụ 材料費計) nên bị xếp là dòng dữ liệu.

Hình 4 là báo giá này khi đọc từ bản scan, cùng dữ liệu đã lưu cho hai trang:

- Bảng thiết bị bị tách thành hai bảng trong DB: 品目, 数量, 単価, 日数 ở trang 3 và 金額 ở trang 4.
- Năm nhãn tổng (trang 3) và năm số tổng (trang 4) không được lưu vào DB mà thành hai đoạn RAG riêng, nên không tra cứu được giá trị 総合計.
- Câu ghi chú bị cắt giữa hai trang nên rule đề xuất chỉ chứa nửa đầu câu.

Khi đọc từ Excel, toàn bộ khối tổng nằm trong một bảng, đầy đủ nhãn, số liệu và công thức.

Hình 4. Báo giá cho thuê thiết bị, trang 3–4 bản scan và dữ liệu đã lưu.

![Báo giá cho thuê thiết bị, trang 3–4, trang scan](d10_images/d10_db_C5_goc.png)

Nguồn: [C5_イベント機材_レンタル見積_scan.pdf](https://drive.google.com/file/d/1X8nEfnq8IHI-mAxlvLKRlX7C3KRuhHeM/view), trang 3–4.

![Báo giá cho thuê thiết bị, trang 3–4, dữ liệu đã lưu](d10_images/d10_db_C5_kq.png)

### 5.3 Các hạn chế khác

1. Điều kiện viết trong ô bảng hoặc ở đầu trang không được trích thành rule đề xuất, ví dụ "2頭目以降は1泊料金の20%引き" và "ケージ持参の場合は1泊500円引き" trong bảng phí khách sạn thú cưng, hay "税込価格は1円未満切捨て" ở đầu bản PDF và scan của bảng giá vật liệu. Các câu này vẫn được lưu dạng văn bản (trong DB hoặc RAG).
2. Ranh giới bảng trong Excel: 61/70 bảng được tách đúng. Khi hai bảng đặt sát nhau hoặc một ô gộp kéo dài qua hai bảng, ks-xlsx-parser gộp hai bảng làm một; khi bảng có tiêu đề hai tầng hoặc có dòng tên bảng ngay trên tiêu đề, dòng tiêu đề bị lấy sai. Tổng cộng 133 ô nhận sai hoặc không có tiêu đề cột.
3. Với scan, nguồn chỉ ghi tới trang, và OCR không giữ được ô gộp theo chiều dọc (3/14, PDF giữ được 14/14). Nội dung ô gộp, ví dụ "産業廃棄物" trải trên 8 dòng, bị lặp lại ở từng dòng.
4. OCR thay đổi một số ký tự (1.441/1.494 đúng): ㎡ thành m^2, 〜 thành ～, số toàn góc thành số thường (令和７年 thành 令和7年), chữ Hán hiếm bị đọc nhầm (澪蒼ホテル thành 濤蒼ホテル).
5. Công thức: số nhập tay ở ô đầu một cột công thức bị gắn nhầm cờ "ghi đè". Liên kết sang file khác chỉ được ghi lại, không phát hiện được khi file nguồn thay đổi giá.
6. Định dạng hiển thị: không công cụ Excel nào trả về đúng chuỗi hiển thị trên màn hình (¥1,990, 令和7年…). PDF chỉ in "10/2", không có năm, nên ngày đọc từ PDF và scan là chuỗi ký tự thay vì giá trị ngày.
7. Với trang trắng trong bản scan, OvisOCR3 trả về câu tiếng Anh "Based on the image provided, there is no readable text…" thay vì để trống.
8. File .xls: khi chuyển sang .xlsx, 80 công thức bị đổi FALSE thành FALSE(); giá trị không thay đổi.
9. Ô nằm ngoài vùng in của sheet (46 ô trong bộ dữ liệu cuối) được lưu như ô thường, không gắn cờ.

## 6. Tài nguyên tính toán

Excel, PDF có lớp chữ và bước nạp DB chạy trên CPU; OCR cho scan cần GPU.

| Bước | Thời gian trung bình | Thiết bị |
|---|---|---|
| Phân loại trang | 41 ms/trang | CPU |
| Excel | 1,9 giây/file (file lớn nhất, 143 trang khi in: 9,1 giây) | CPU, RAM tối đa 0,3 GB |
| PDF có lớp chữ | 0,6 giây/trang | CPU, RAM tối đa 1,8 GB (file 143 trang) |
| Scan | 12,9 giây/trang (OCR 12,7 giây) | GPU, mô hình chiếm 5,3 GB VRAM |
| Nạp DB | 0,8 giây cho 60 file | CPU |
| Tạo đoạn và vector cho RAG | 18,5 giây cho 1.043 đoạn | bge-m3 qua LocalAI |

Cấu hình máy: Intel Core i5-14400F, 32 GB RAM, NVIDIA RTX 4060 Ti 16 GB. Phiên bản công cụ: python-calamine 0.9.1, openpyxl 3.1.5, ks-xlsx-parser 0.2.1, LibreOffice 26.2, Camelot 2.0.0, pdfplumber 0.11.10, pypdfium2 5.14.0, OvisOCR3 trên vLLM 0.32.0, SQLite, bge-m3.
