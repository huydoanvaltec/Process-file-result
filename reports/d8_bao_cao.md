# D8: So sánh Excel, PDF và scan

Bản chính: doc Claude Docs https://claude.ai/artifact/LrUUNnuoSy2Snr2oatFGoB (2026-12-02). File này giữ cùng nội dung.

**Làm gì:** đọc cùng 41 trang ở 3 dạng (Excel, PDF có lớp chữ, bản scan), so trên 6 tiêu chí, xếp mỗi lỗi vào nhóm "định dạng không lưu" hoặc "công cụ đọc sai", và thay HunyuanOCR bằng OvisOCR3 trong LocalAI.

**Kết quả:** có Excel thì dùng Excel. PDF đọc chữ và số gần như đúng như Excel (chữ 1166/1166, số tiền 67/68). Scan đọc đúng 98% chữ nhưng chậm hơn PDF 18 lần và cần thêm 4 GB VRAM.

**Còn yếu:** chỉ khoảng 60% ô của PDF và scan nằm đúng dưới tiêu đề cột (Excel 90%), nhất là ở bảng không kẻ khung và trang nối không in lại dòng tiêu đề. PDF và scan không nhận ra dòng tổng nào (0/10).

## 1. Phạm vi

**Mục tiêu:** cùng một nội dung có ở 3 dạng (file Excel, PDF xuất từ Excel, bản scan của PDF đó). Đọc cả 3 bằng các luồng của D3–D7, so trên 6 tiêu chí, và xếp mỗi lỗi vào một trong hai nhóm: định dạng không lưu thông tin, hoặc công cụ đọc sai.

**Bộ đo:** 41 trang của 16 file thuộc 16 công ty, mỗi công ty một ngành.

- 19 trang hoá đơn, báo giá, bảng giá, bảng tính.
- 22 trang văn bản, danh sách, bảng dữ liệu.
- Trang được bốc ngẫu nhiên trước khi chạy, tối đa 3 trang mỗi file.
- 30 trang đầu có ít ô gộp và dòng tổng, nên bốc thêm 11 trang từ hoá đơn, báo giá và văn bản dạng lưới để đo hai tiêu chí này.

**Sáu tiêu chí:** chữ (gồm ký tự đặc biệt), số tiền, cấu trúc bảng, quan hệ vùng (tiêu đề cột, dòng tổng), công thức, hiệu năng.

**Công cụ:**

- Excel: python-calamine (giá trị), openpyxl (công thức, ô gộp), ks-xlsx-parser (ranh giới bảng), LibreOffice (tính lại công thức).
- PDF: Camelot (bảng), pdfplumber (chữ và toạ độ).
- Scan: OvisOCR3, chạy trong bước đọc ảnh của LocalAI.

Cả 3 luồng đổi về cùng một dạng bảng (khối, tên cột, dòng, loại dòng) rồi chấm như nhau.

## 2. Kết luận

**Thứ tự nên dùng:** Excel → PDF có lớp chữ → scan. PDF giữ đúng chữ và số như Excel nhưng mất công thức và một phần cấu trúc bảng. Scan mất thêm khoảng 2% chữ và 7% ký tự đặc biệt.

| Tiêu chí (trên 41 trang) | Excel | PDF | Scan |
|---|---|---|---|
| Chữ đọc đủ | 1166/1166 | 1166/1166 | 1144/1166 |
| Ký tự đặc biệt giữ nguyên | 311/311 | 307/311 | 281/311 |
| Số tiền đúng | 72/72 | 67/68 | 68/68 |
| Bảng tìm thấy | 41/41 | 35/41 | 37/41 |
| Ô nằm đúng dưới tiêu đề cột | 740/820 | 501/820 | 466/820 |
| Công thức giữ được | 183/183 | 0/183 | 0/183 |

- **Số tiền:** ở PDF và scan chỉ chấm những số xác định được thuộc dòng nào. PDF sai 1 số: mất dấu âm của khoản giảm giá (4.5). Phép kiểm số lượng × đơn giá = thành tiền đạt 74/74 dòng ở cả PDF và scan.
- **Dòng tổng:** 10 dòng tổng. Excel nhận ra 3, PDF và scan không nhận ra dòng nào. 6 dòng nằm ở trang nối của báo giá, nơi chỉ in khối số tổng còn nhãn in ở trang trước (4.5).
- **Ô gộp:** Excel đúng 8/8. PDF và scan đúng 4/4 ô gộp chấm được trên trang in.
- **Sheet rộng:** 34/41 trang thuộc sheet rộng hơn khổ giấy, tức một dòng Excel in sang 2 trang. Các trang này vẫn được chấm như trang thường.

**Hiệu năng:** Excel 2,1 giây/file, PDF 0,6 giây/trang, scan 11,1 giây/trang trên GPU (chi tiết ở mục 5c).

## 3. Hai nhóm lỗi

Ở PDF và scan, gần một nửa số lỗi là do định dạng không lưu thông tin; phần còn lại phần lớn nằm ở tiêu đề cột.

| Nhóm lỗi | Excel | PDF | Scan |
|---|---|---|---|
| 1. Định dạng không lưu | 0 | 338 | 338 |
| 2. Công cụ đọc sai | 88 | 357 | 436 |

**Nhóm 1: định dạng không lưu** (giống hệt nhau ở PDF và scan, không công cụ nào lấy lại được)

- 183 ô công thức: PDF chỉ in kết quả, không in biểu thức.
- 138 công thức không phải phép cộng hay nhân (tra bảng, điều kiện, ghép chữ…), nên không kiểm lại được từ số in ra.
- 17 công thức có thành phần nằm ở trang khác.

**Nhóm 2: công cụ đọc sai**, tách theo bước gây lỗi

| Loại lỗi | Excel | PDF | Scan |
|---|---|---|---|
| Ô không nằm đúng dưới tiêu đề cột | 80 | 319 | 354 |
| Chữ, ký tự đặc biệt | 0 | 4 | 52 |
| Bảng không tìm thấy | 0 | 6 | 4 |
| Phép tính có đủ số nhưng không kiểm lại được | 0 | 17 | 16 |
| Dòng tổng không nhận ra | 7 | 10 | 10 |
| Số tiền sai dấu | 0 | 1 | 0 |

Excel còn 1 lỗi: hai vùng bị gộp vào một khối.

- **Lỗi tiêu đề ở PDF** tập trung ở 2 file:
    - danh sách không kẻ khung 143 trang: 183 ô (4.1);
    - trang nối của bảng mã hàng: 54 ô. Dòng tiêu đề chỉ in ở trang trước, nên trên trang này cả PDF và scan đều không có tiêu đề để gắn.
- **Bước OCR** thêm 48 lỗi chữ và ký tự so với PDF, và lấy nhầm dòng dữ liệu vào tiêu đề ở bảng toàn chữ (4.2). Bù lại, scan tìm được nhiều bảng hơn PDF (37 so với 35).
- **Excel:** 80 lỗi tiêu đề đều ở 2 file văn bản có tiêu đề gộp ô (4.2).

## 4. Lỗi ghi nhận: tiêu đề cột và cấu trúc bảng

### 4.1 Bảng không kẻ khung: giá trị lệch sang cột bên cạnh

Danh sách xuất hàng (143 trang, mỗi trang khoảng 37 dòng, không kẻ khung). Chữ và số đọc đúng hết, phép kiểm số lượng × đơn giá = thành tiền vẫn đạt, nhưng giá trị nằm sai cột.

- **PDF (Camelot):** gộp 3 cột 出荷日時, 得意先コード, 得意先名 thành một. Dòng tiêu đề trang (出荷明細 · 2025年度上期) bị lấy làm dòng đầu bảng, nên cả bảng không có tiêu đề.
- **Scan (OvisOCR3):** ghi ngày giờ cùng mã khách vào một ô và mã hàng cùng tên hàng vào một ô. Các ô sau dịch sang trái một cột: trên trang này 17 ô 金額 nằm dưới 単価.
- Nguyên nhân: các cột đặt sát nhau, không có đường kẻ để tách cột.
- Hướng xử lý: so số ô của từng dòng với số tiêu đề cột; khác nhau thì gắn cờ cho người kiểm, không tự dời ô.

Link file: B4_農業資材_出荷実績: [Excel](https://drive.google.com/file/d/1A1HlAa-7bEOt7VqjpQDYiWFKsvM71A4I/view) · [PDF chữ](https://drive.google.com/file/d/1jfq09FHrYL1mVu23TQzU_96t1JspQrvN/view) · [PDF scan](https://drive.google.com/file/d/158EO2486BU6WZ7BbC9aud23xkwd21fCU/view), trang 9.

![Trang scan danh sách xuất hàng, phần đầu bảng](d8_images/d8_b4_bang_dai_scan.png)

Dòng hàng đầu tiên trên trang và đầu ra thật:

| Cột trên trang | Trên trang | PDF | Scan |
|---|---|---|---|
| 出荷日時 | 2025/4/27 9:15 | みどり野ファーム 2025/4/27 9:15 C0012 | 2025/4/27 9:15 C0012 |
| 得意先名 | みどり野ファーム | (gộp vào ô trên) | みどり野ファーム, dưới 得意先コード |
| 数量 | 2 | 2, cột không tiêu đề | 2, dưới 品目名 |
| 単価 | 165 | 165, cột không tiêu đề | 165, dưới 数量 |
| 金額 | 330 | 330, cột không tiêu đề | 330, dưới 単価 |

Đầu ra thật của PDF (bảng không có tiêu đề, dòng tiêu đề trang và dòng tiêu đề cột nằm trong dữ liệu):

![Bảng PDF đọc ra, trang 9](d8_images/d8_b4_out_pdf.png)

Đầu ra thật của scan (giá trị dịch sang trái một cột, cột 金額 trống):

![Bảng scan đọc ra, trang 9](d8_images/d8_b4_out_scan.png)

### 4.2 Bảng toàn chữ: dòng dữ liệu bị lấy làm tiêu đề (Excel và scan)

Bảng lịch đổ rác trong sổ tay cư dân: tiêu đề chỉ là 種別 · 曜日 · 時間. Excel và scan lấy thêm 2 dòng dữ liệu đầu vào tiêu đề, thành "種別 / 燃やすゴミ / 燃やさないゴミ"; PDF đọc đúng. Lỗi này cũng gặp ở bảng quy định vệ sinh (Excel, scan) và bảng quy định của tiệm giặt (scan).

- Nguyên nhân: bảng không có số, nên tiêu đề chỉ dừng được khi định dạng đổi (chữ đậm, màu nền). PDF thấy định dạng đổi ở dòng dữ liệu đầu nên dừng đúng. Scan không có thông tin định dạng. Ở Excel, dòng tiêu đề là ô gộp nên bước so định dạng bị bỏ qua.
- Hướng xử lý: Excel vẫn so định dạng khi tiêu đề là ô gộp; scan với bảng toàn chữ chỉ lấy 1 dòng tiêu đề và gắn cờ.

Link file: A4_賃貸マンション_入居のしおり: [Excel](https://drive.google.com/file/d/12US2cQ2C442hwH9qwFdLtWRus3B2b05P/view) · [PDF chữ](https://drive.google.com/file/d/1_5pss6IkVqcQkbY6if4KFaTjLELEO-gm/view) · [PDF scan](https://drive.google.com/file/d/1qLwx9l2iuqlEqxTUpZwVmYePTZBvoW4l/view), trang 1.

![Trang scan sổ tay cư dân, bảng ゴミ収集日](d8_images/d8_a4_tieu_de_scan.png)

| Cột | Tiêu đề trên trang | Excel và scan đọc ra |
|---|---|---|
| A | 種別 | 種別 / 燃やすゴミ / 燃やさないゴミ |
| B | 曜日 | 曜日 / 月・木 / 第2水曜 |
| C | 時間 | 時間 / 8:30まで |

Đầu ra thật của PDF (tiêu đề đúng) và của scan (Excel đọc ra giống hệt scan):

![Bảng PDF đọc ra](d8_images/d8_a4_out_pdf.png)

![Bảng scan đọc ra](d8_images/d8_a4_out_scan.png)

### 4.3 Bảng không tìm thấy

PDF không ra 6/41 bảng, scan 4/41.

- **2 trang nối chỉ còn phần nhỏ của bảng:** PDF không ra bảng, scan ra đúng. Trang cuối của đơn đặt hàng chỉ có bảng 1 cột (内容 và 6 điều khoản); trang nối của danh sách khách hàng chỉ có 1 dòng. PDF vẫn ra đủ chữ.
- **3 bảng không kẻ khung, trông như danh sách chữ** (điều khoản giao hàng, ghi chú báo giá): cả PDF và scan đều không ra bảng; chữ vẫn đủ.
- **1 cột số thứ tự (1–6) của danh sách 2 cột**, cột chữ in sang trang sau: cả PDF và scan không ra bảng.
- Nguyên nhân: Camelot không nhận phần bảng quá nhỏ (1 cột hoặc 1 dòng). Bảng không khung thì không có dấu hiệu nào để tách cột.
- Hướng xử lý: khi một trang có chữ mà không có bảng nào, gắn cờ để người kiểm xem cấu trúc.

Link file: C2_精密板金_注文書: [Excel](https://drive.google.com/file/d/1nf9uKtyteQaBEuV42-XaxsYSszTZY1Uc/view) · [PDF chữ](https://drive.google.com/file/d/1C3LaRE6S7V6ivFUXpOl50pF4-wLBJEKC/view) · [PDF scan](https://drive.google.com/file/d/10Q3I-96tw_6tlW0hapZzEWJpRBxYU2gz/view), trang 4.

![Trang scan cuối của đơn đặt hàng, bảng một cột 内容](d8_images/d8_c2_trang_noi_scan.png)

Đầu ra thật: PDF chỉ có dòng chữ, scan ra bảng 1 cột:

![PDF đọc ra, trang 4](d8_images/d8_c2_out_pdf.png)

![Scan đọc ra, trang 4](d8_images/d8_c2_out_scan.png)

### 4.4 Scan: ký tự đặc biệt sai

Scan sai 30/311 ô có ký tự đặc biệt (14 ô bị đổi dạng ký tự, 16 ô không đọc ra) và đọc thiếu hoặc sai ở 22 ô chữ.

| Trên trang | Scan đọc ra | Loại lỗi |
|---|---|---|
| 原料受入（冷蔵品） | 原料受入（冷藏品） | chữ Hán thành chữ Trung |
| ４０℃ (chữ số toàn góc) | 40℃ | đổi sang chữ số thường |

- Nguyên nhân: model OCR chuẩn hoá ký tự theo thói quen của nó.
- Hướng xử lý: so với lớp chữ khi có PDF; chỉ có scan thì người kiểm xem các ô có ký tự đặc biệt.

### 4.5 Trang nối của báo giá: khối số tổng không có nhãn

Báo giá cho thuê thiết bị rộng hơn khổ giấy nên in sang 2 trang. Trang trước có tên hàng, số lượng, đơn giá, số ngày và nhãn các dòng tổng; trang sau chỉ có cột 金額, 備考 và khối 5 số tổng không nhãn.

- **Số tiền:** PDF và scan đọc đúng mọi số in trên trang, đúng dòng.
- **Dòng tổng:** không luồng nào nhận ra 6 dòng tổng trên 2 trang nối này, vì nhãn của chúng in ở trang trước; Excel cũng bỏ sót 4/6.
- **Dấu giảm giá:** trang in ▲28,120. Scan đọc đúng; lớp chữ PDF ghi "28,120 ▲" (dấu đứng sau số) nên PDF lưu thành +28.120, mất dấu âm.
- Nguyên nhân: nhãn và số tổng nằm ở hai trang khác nhau; trong lớp chữ PDF, ký tự ▲ đứng sau con số.
- Hướng xử lý: ghép trang nối với trang trước theo dòng Excel trước khi xác định dòng tổng; khi ▲ đứng sau số thì gắn cờ cho người kiểm, không tự đổi dấu.

Link file: C5_イベント機材_レンタル見積: [Excel](https://drive.google.com/file/d/19SJqo_Cw7Ux1RrujzSt9eAzJOJ7E2Srj/view) · [PDF chữ](https://drive.google.com/file/d/1pVrzyw8vI8XwxVtsOiA14iSdes3hD9hb/view) · [PDF scan](https://drive.google.com/file/d/1X8nEfnq8IHI-mAxlvLKRlX7C3KRuhHeM/view), trang 6.

![Trang nối của báo giá: cột 金額 và khối số tổng](d8_images/d8_c5_trang_noi_tong.png)

Khối số tổng trên trang và đầu ra thật (cả hai luồng để khối này ở dạng chữ rời, không thành dòng tổng):

| Trên trang | PDF đọc ra | Scan đọc ra |
|---|---|---|
| 281,200 | 281,200 | 281,200 |
| ▲28,120 | 28,120 ▲ (lưu +28.120) | ▲28,120 (lưu −28.120) |
| 253,080 | 2 53,080 (lưu 253.080) | 253,080 |
| 25,308 | 25,308 | 25,308 |
| 278,388 | 278,388 | 278,388 |

### Các trường hợp đọc đúng

- Số tiền: PDF đúng 67/68, scan 68/68 số đặt được vào dòng; phép kiểm số lượng × đơn giá = thành tiền đạt 74/74 dòng ở cả hai.
- Chữ ở PDF: 1166/1166, kể cả trên trang nối của sheet rộng.
- OCR không bị cắt trang nào (41/41 trang đọc hết).
- Ô gộp: cả 3 luồng đúng mọi ô gộp chấm được.

## 5b. Phương án kết hợp

Cả 3 dạng được đổi về cùng một dạng bảng (khối, tên cột, dòng, loại dòng, nguồn của từng số), nên các bước sau dùng chung một cách đọc.

1. **Có file Excel:** đọc Excel. Đây là dạng duy nhất giữ công thức, và tiêu đề cột đúng 90%.
2. **Chỉ có PDF có lớp chữ:** Camelot kết hợp pdfplumber. Chữ và số đúng như Excel; phần tiêu đề cột, trang không ra bảng và dấu ▲ đứng sau số thì gắn cờ cho người kiểm.
3. **Chỉ có scan:** OvisOCR3, rồi kiểm phép tính theo dòng. Người kiểm xem thêm các ô có ký tự đặc biệt.
4. **Có cả PDF và scan của cùng tài liệu:** dùng PDF, không cần chạy OCR.

Kết quả từng trang (ảnh trang, bảng của cả 3 dạng, lỗi theo nhóm) xem ở mục D8 trên trang /days.

## 5c. Tài nguyên

Excel và PDF chạy trên CPU. Scan cần GPU và chậm hơn PDF khoảng 18 lần tính theo trang.

| | Excel | PDF | Scan |
|---|---|---|---|
| Thời gian trung bình | 2,1 giây/file | 0,6 giây/trang (9,4 giây/file) | 11,1 giây/trang |
| RAM đỉnh | 337 MB | 1,45 GB | 50 MB (ngoài máy chủ OCR) |
| GPU | không | không | 4,0 GB VRAM giữ sẵn, đỉnh 4,5 GB |

Số trong bảng đo trên 30 trang đầu; 11 trang bổ sung: PDF 0,5 giây/trang, scan 8,3 giây/trang, cùng mức VRAM. 30 trang scan đọc hết trong 5,5 phút. File PDF dài nhất (143 trang) mất 95 giây và dùng 1,45 GB RAM; các file khác dưới 13 giây và khoảng 340 MB.

Máy: RTX 4060 Ti 16 GB, chạy cạnh LocalAI. Phiên bản: python-calamine 0.9.1, openpyxl 3.1.5, ks-xlsx-parser 0.2.1, LibreOffice 26.2, Camelot 2.0.0, pdfplumber 0.11.10, OvisOCR3 trên vLLM 0.32.0.

## 6. Đưa OvisOCR3 vào LocalAI

**Kết luận:** đã thay. LocalAI đang chạy dùng OvisOCR3 thay HunyuanOCR cho cả luồng chat và RAG; 41/41 trang scan đọc xong, không trang nào bị cắt; 41/41 ảnh chụp màn hình trong tài liệu hướng dẫn ra chữ; GPU của dịch vụ đọc ảnh giảm từ 6,9 GB xuống 4,9 GB.

**Kết quả trong luồng LocalAI (41 trang scan, cột Scan của báo cáo này):**

| | OvisOCR3 |
|---|---|
| Chữ đọc đủ | 1144/1166 |
| Số tiền đúng | 68/68 |
| Trang bị cắt giữa chừng | 0/41 |
| Thời gian | 8,3–11,1 giây/trang (mục 5c) |
| GPU | giữ 4,0 GB, đỉnh 4,5 GB |

Kết quả này đo bằng cách đặt OvisOCR3 vào đúng chỗ đọc ảnh của LocalAI, với lời nhắc và thiết lập riêng của OvisOCR3; các bước trước và sau (chuyển trang thành ảnh, làm sạch chữ) giữ nguyên của LocalAI.

**Kết quả trên LocalAI sau khi thay (cùng 41 trang, chạy qua code đang chạy của cả hai luồng):**

| | Chat | RAG |
|---|---|---|
| Trang đọc xong | 41/41 | 41/41 |
| Trang bị cắt giữa chừng | 0 | 0 |
| Trang phải đọc lại vì lặp | 0 | 0 |
| Thời gian trung bình | 5,8 giây/trang | 5,9 giây/trang |
| Trang lâu nhất | 31 giây | 32 giây |

Chữ đọc ra giống lần đo ở bảng trên 97,5% (không tính định dạng bảng): 40/41 trang giống từ 90% trở lên, trang còn lại là trang trắng.

**Tài liệu hướng dẫn có ảnh chụp màn hình (10 trang của 8 tài liệu, chạy qua cả hai luồng):** 41 ảnh chụp màn hình được cắt ra đọc riêng, cả 41 ra chữ, không còn thẻ ảnh nào trong đầu ra. Chữ nhỏ trong giao diện đôi khi sai vài ký tự. Thời gian trung bình 6,6 giây/trang (chat) và 7,1 giây/trang (RAG), gồm cả phần đọc ảnh.

**Vấn đề khi chỉ đổi model trong LocalAI hiện tại:**

1. **Lời nhắc ghi cứng cho model cũ:** luồng chat và RAG đều gửi lời nhắc của model cũ (có câu "bỏ đầu và chân trang"). OvisOCR3 chưa được đo với lời nhắc này.
2. **Thiếu thiết lập riêng của OvisOCR3:** không giới hạn độ dài câu trả lời và không tắt chế độ suy nghĩ của model; một trang bị lặp sẽ chạy tới hết ngữ cảnh của máy chủ.
3. **Đọc lại khi lặp không có tác dụng:** code gửi lại đúng yêu cầu cũ nên nhận lại đúng câu trả lời cũ, rồi chỉ cắt phần lặp.
4. **Mất chữ trong ảnh chụp màn hình:** OvisOCR3 để lại một thẻ ảnh thay cho chữ trong ảnh; bước làm sạch của LocalAI không xử lý thẻ này nên nó đi thẳng vào đoạn RAG. Trên 21 file hướng dẫn đã thử có 128 chỗ như vậy.
5. **Chưa có chỗ chạy OvisOCR3:** cấu hình docker của LocalAI chưa có dịch vụ OvisOCR3; địa chỉ model OCR là một cài đặt chung cho chat và RAG; code nằm trong image nên phải build lại.

**Bản sửa LocalAI đã có** (đã đưa vào bản đang chạy):

| Vấn đề | Bản sửa |
|---|---|
| 1, 2: lời nhắc, thiết lập | đã sửa: chọn model bằng một biến cấu hình, mỗi model dùng lời nhắc và thiết lập của nó |
| 3: đọc lại khi lặp | đã sửa: dừng ngay khi lặp, đọc lại 1 lần với thiết lập chống lặp |
| 4: ảnh chụp màn hình | đã sửa: cắt ảnh ra đọc riêng; 41/41 ảnh ra chữ |
| 5: triển khai | đã làm: thêm dịch vụ OvisOCR3 vào cấu hình docker, build lại, bật bằng biến cấu hình |

**Không phải đổi:** đầu ra là Markdown với bảng HTML, đúng dạng bước làm sạch chữ và chia đoạn RAG đang nhận; giấy phép Apache 2.0; vừa giới hạn 10–12 GB GPU cho một giải pháp; tắt chỉ cần đổi biến cấu hình.

**Rủi ro còn lại khi dùng bản sửa:**

- **Đầu và chân trang:** OvisOCR3 đọc cả đầu và chân trang (số trang, dòng bản quyền); các dòng này vào đoạn RAG.
- **Ký tự và bảng:** đổi vài chữ Hán sang chữ Trung, chữ số toàn góc thành chữ số thường (mục 4.4); bảng không kẻ khung bị lệch cột (mục 4.1).
- **Trang trắng:** OvisOCR3 trả về một câu tiếng Anh ("There is no content in the provided image"); câu này được lưu làm nội dung trang và vào đoạn RAG.

**Bật / tắt:** đổi một biến cấu hình và khởi động lại; HunyuanOCR vẫn giữ trên máy để quay lại.
