# Báo cáo D3: Tách bảng trong sheet Excel chứa nhiều bảng

> Chỗ có dòng **[KÉO ẢNH: tên_file]** là nơi dán ảnh cùng tên trong thư mục `reports/d3_images/`.

## 1. Phạm vi và phương pháp đánh giá

- Mục tiêu: đánh giá khả năng tách các bảng nằm chung một sheet của 8 công cụ đọc Excel. Khối do từng công cụ trả về được đối chiếu với vùng của từng bảng trong đáp án (đáp án được ghi cùng lúc với file).
- Tiêu chí chấm được xác lập trước khi chạy (`reports/d3_complex_rubric.md`).
- Phạm vi: 13 file `.xlsx` mức khó 3–4, gồm 29 bảng (có bảng xếp dọc và bảng đặt cạnh nhau theo chiều ngang) và 935 vùng ô gộp.
- Mỗi công cụ chạy một lần với cấu hình mặc định. Các công cụ thử nghiệm:
  - **python-calamine** (0.9.1, MIT): thư viện đọc Excel viết bằng Rust, gọi từ Python; chỉ trả giá trị từng ô, tốc độ rất cao.
  - **openpyxl** (3.1.5, MIT): thư viện Python đọc và ghi `.xlsx`; đọc được công thức, ô gộp, định dạng và vùng in.
  - **pandas** (3.1.1, BSD-3): thư viện xử lý dữ liệu dạng bảng; `read_excel` đọc mỗi sheet thành một DataFrame và chỉ giữ giá trị.
  - **ks-xlsx-parser** (0.2.1, MIT): chia sheet thành các khối (bảng, đoạn chữ), mỗi khối có địa chỉ vùng ô.
  - **docling** (2.150.1, MIT): bộ chuyển đổi tài liệu của IBM sang HTML / Markdown; với `.xlsx`, công cụ nhận diện vùng ô liền kề thành bảng và không cung cấp địa chỉ ô.
  - **unstructured** (0.18.32, Apache-2.0): tách tài liệu thành các phần tử (tiêu đề, đoạn văn, bảng).
  - **markitdown** (0.1.9, MIT): chuyển Excel sang Markdown, mỗi sheet thành một bảng.
  - **ExStruct** (0.9.1, BSD-3): đọc Excel thành JSON có cấu trúc, kèm danh sách vùng bảng ứng viên.

## 2. Kết luận

**Phương án đề xuất:** Kết hợp ks-xlsx-parser (xác định ranh giới khối) với calamine và openpyxl (nội dung, công thức), ghép theo địa chỉ ô. Cách đọc của Ngày 2 (calamine + openpyxl) trích xuất đủ nội dung nhưng không tách được bảng, nên cần bổ sung một công cụ tách bảng.

**Tại sao cần kết hợp?** ks-xlsx-parser tách được bảng nhưng không giữ công thức. Ô tổng `E6` của file C4 có công thức `=F20+J20`; ks chỉ trả `371140 [=]` (đánh dấu ô công thức, không kèm biểu thức), và cả 19 công thức của file đều như vậy. docling chỉ trả `371140`, không có công thức lẫn địa chỉ ô. Cả hai công cụ đều không cung cấp danh sách vùng ô gộp (C4 có 18 vùng). Ngược lại, calamine + openpyxl giữ đủ công thức, vùng gộp và địa chỉ từng ô nhưng không tách được bảng. Ghép ba công cụ giữ được đồng thời cấu trúc bảng và công thức.

- Khả năng tách bảng: ks-xlsx-parser đáp ứng; docling và unstructured đáp ứng một phần và không có địa chỉ ô; ExStruct, calamine + openpyxl, pandas và markitdown không đáp ứng.
- Độ chính xác của phương án kết hợp: giữ đủ chữ trong ô (771/771) và ô gộp (787/787); không có ô nào nằm ngoài mọi khối hoặc thuộc hai khối.
- Tốc độ: ks-xlsx-parser 0,4 s mỗi file; calamine + openpyxl 0,08 s mỗi file (trung bình 13 file).
- Hạn chế: **bảng có đường nối chưa xử lý được.** Khi một ô gộp trải qua cả hai bảng hoặc nằm sát bảng, ks-xlsx-parser đưa ô đó vào khối và hai bảng bị gộp thành một (C5, C6, C7). Các trường hợp này cần người rà soát.
- Hạn chế: **nhãn nhóm dùng chung cho hai bảng cạnh nhau chỉ nằm ở bảng bên trái.** Dòng nhóm (ví dụ tên chi nhánh) chỉ lưu chữ ở ô đầu dòng, nên khi tách bảng, nhãn luôn thuộc khối bên trái. Bảng bên phải mất thông tin dòng nào thuộc nhóm nào (Estimate_03).

**[KÉO ẢNH: 01_D3_xep_hang_chia_bang.png]**

## 3. Xếp hạng công cụ

| Hạng | Công cụ | Khả năng tách bảng | Ưu điểm | Hạn chế |
|---|---|---|---|---|
| 1 | ks-xlsx-parser | **Đáp ứng** | Khối có địa chỉ vùng ô; tách đúng bảng đứng riêng và bảng xếp dọc; 0,4 s mỗi file | Gộp bảng có đường nối; không trả vùng ô gộp; không kèm biểu thức công thức |
| 2 | docling | Đáp ứng một phần | Nhận diện bảng, xuất HTML; chữ trong ô 771/771 | Không có địa chỉ ô; không trả vùng gộp; cắt thành nhiều bảng nhỏ; 2,2 s mỗi file |
| 3 | unstructured | Đáp ứng một phần | Tách phần tử tiêu đề, đoạn văn, bảng | Không có địa chỉ ô; 2,8 s mỗi file |
| 4 | ExStruct | Không đáp ứng | Danh sách vùng bảng ứng viên; 0,2 s mỗi file (2,7 s khi có LibreOffice) | Chỉ trả 0–2 vùng mỗi file |
| 5 | calamine + openpyxl (cách của Ngày 2) | Không đáp ứng | Chữ trong ô 771/771; vùng gộp 935/935; 0,08 s mỗi file | Không tách bảng: toàn sheet là một khối |
| 5 | pandas (calamine, openpyxl) | Không đáp ứng | Chữ trong ô 771/771 | Không tách bảng; không trả vùng gộp |
| 5 | markitdown | Không đáp ứng | Chuyển toàn sheet sang Markdown; 0,6 s mỗi file | Không tách bảng |

## 4. Lỗi ghi nhận: bảng có đường nối bị gộp thành một khối

**Lỗi chính: bảng có đường nối bị ks-xlsx-parser gộp thành một khối.** Công cụ xác định khối theo vùng ô liền kề, nên ô gộp rộng khiến vùng giữa hai bảng liền mạch.

- Trường hợp ô gộp trải qua cả hai bảng:
  - File C5: hai bảng `A19:W63` và `Y19:AP63`, cách nhau cột X trống. Bốn ô gộp rộng trải qua cả hai bảng (`A20:AP20`, `A31:AP31`, `A42:AP42`, `A51:AP51`, ví dụ `A：本社 5F 執務室`). ks trả một khối `A18:AP63`.
  - File C6: hai bảng giá bán `A29:W64` và `Y29:AP64`, cách nhau cột X trống. Ba ô gộp trải qua cả hai bảng (`A30:AP30`, `A43:AP43`, `A52:AP52`). ks trả một khối `A28:AP64`.
- Trường hợp ô gộp nằm sát bảng bị đưa vào khối:
  - File C6: bảng phí tháng `H16:AP21` có nhãn gộp `A16:G21` sát bên trái. ks trả khối `A15:AP22`.
  - File C7: bảng `A29:AP35` có các ô gộp `A28:AP28` (sát phía trên) và `A36:AP37` (sát phía dưới). ks trả khối `A28:AP37`.

**Nguyên nhân cốt lõi:** Excel chỉ lưu từng ô, không lưu khái niệm "bảng". Ô gộp rộng làm vùng giữa hai bảng liền mạch nên công cụ không còn ranh giới để cắt.

**Hướng xử lý khuyến nghị:** Rà soát thủ công các khối rộng bất thường, nhất là khối chứa ô gộp rộng hơn từng bảng bên trong. Không xây dựng quy tắc tách bảng riêng cho từng bố cục.

**Hình ảnh minh họa** (mỗi trường hợp gồm ảnh file Excel gốc và đầu ra sau khi kết hợp ks-xlsx-parser, calamine và openpyxl, có công thức và định dạng số):

File C5: hai bảng bị nối bằng các ô gộp `A20:AP20`, `A31:AP31`; ks trả một khối `A18:AP63`.
File Excel gốc (dòng 17–34):
**[KÉO ẢNH: 02_D3_C5_file_goc.png]**
Đầu ra sau khi kết hợp ks-xlsx-parser, calamine và openpyxl (có công thức và định dạng số):
**[KÉO ẢNH: 03_D3_C5_dau_ra_ket_hop.png]**

File C6: hai bảng giá bán bị nối bằng các ô gộp `A30:AP30`, `A43:AP43`; ks trả một khối `A28:AP64`.
File Excel gốc (dòng 27–46):
**[KÉO ẢNH: 04_D3_C6_file_goc.png]**
Đầu ra sau khi kết hợp ks-xlsx-parser, calamine và openpyxl:
**[KÉO ẢNH: 05_D3_C6_dau_ra_ket_hop.png]**

File C6: nhãn gộp `A16:G21` sát bảng `H16:AP21` bị kéo vào khối `A15:AP22`.
File Excel gốc (dòng 13–24):
**[KÉO ẢNH: 06_D3_C6_nhan_gop_file_goc.png]**
Đầu ra sau khi kết hợp ks-xlsx-parser, calamine và openpyxl:
**[KÉO ẢNH: 07_D3_C6_nhan_gop_dau_ra_ket_hop.png]**

**Nhãn nhóm dùng chung bị kẹt ở bảng bên trái (Estimate_03).**
- Estimate_03 có hai bảng cạnh nhau: 機器代金 `A30:W65` và 工事・設定代金 `Y30:AP65`, cách nhau cột X trống. Dòng nhóm 「A：弊社DC（ハウジング）」 (hàng 32) và 「B：本社」 (hàng 39) có màu nền và viền trải từ cột A đến AP, nhìn như một dải chung cho cả hai bảng.
- Dòng nhóm này không phải ô gộp: chữ chỉ nằm ở ô A32 và A39, các ô còn lại trống. ks-xlsx-parser xác định khối theo giá trị ô, không theo màu nền hay viền, nên cột X vẫn là khoảng trống và hai bảng được tách đúng. Cùng bố cục này, khi dòng nhóm là ô gộp trải từ A đến AP thì hai bảng bị gộp thành một khối (C5, C6).
- Dù tách đúng, nhãn nhóm chỉ thuộc khối bên trái. Trong khối `Y30:AP65`, hàng 32 và 39 là hàng trống, nên không còn biết dòng công việc nào thuộc chi nhánh A, dòng nào thuộc chi nhánh B.
- Nguyên nhân: mỗi ô chỉ được đưa vào một khối, trong khi nhãn nhóm là ngữ cảnh theo hàng, dùng chung cho mọi bảng nằm trên các hàng đó. Vì vậy, kết quả "không có ô nào thuộc hai khối" ở mục 2 không phát hiện được lỗi này.

File Estimate_03: dòng nhóm trải qua hai bảng nhưng không phải ô gộp; ks tách đúng hai khối, nhãn nhóm chỉ nằm ở khối bên trái.
File Excel gốc (dòng 29–45):
Link file: https://drive.google.com/file/d/1vP6-zHrym7UqNVcMolAk62kMPO_0w5Tq/view
**[KÉO ẢNH: 12_D3_Estimate03_file_goc.png]**
Đầu ra sau khi kết hợp ks-xlsx-parser, calamine và openpyxl: khối 3 `A30:W65` chứa nhãn nhóm, khối 4 `Y30:AP65` trống ở hàng 32 và 39:
Link file: https://drive.google.com/file/d/1vP6-zHrym7UqNVcMolAk62kMPO_0w5Tq/view
**[KÉO ẢNH: 13_D3_Estimate03_dau_ra_ket_hop.png]**

**Các trường hợp nhận diện chính xác:**
- File C6, hai bảng giá vốn `AR29:BB64` và `BD29:BN64`: cách nhau một cột trống và không có ô gộp trải qua; ks tách thành hai khối đúng.
- File B5, hai bảng xếp dọc (lịch làm việc `A4:Q15`, bảng giờ `A18:Q22`): ks tách đúng, dòng tiêu đề phía trên thành khối riêng.

File C6, hai bảng giá vốn tách đúng.
File Excel gốc (cột AO–BO):
**[KÉO ẢNH: 08_D3_C6_gia_von_file_goc.png]**
Đầu ra sau khi kết hợp ks-xlsx-parser, calamine và openpyxl:
**[KÉO ẢNH: 09_D3_C6_gia_von_dau_ra_ket_hop.png]**

File B5, hai bảng xếp dọc tách đúng thành ba khối (tiêu đề, lịch làm việc, bảng giờ).
File Excel gốc:
**[KÉO ẢNH: 10_D3_B5_file_goc.png]**
Đầu ra sau khi kết hợp ks-xlsx-parser, calamine và openpyxl (có công thức `=COUNTA(...)`):
**[KÉO ẢNH: 11_D3_B5_dau_ra_ket_hop.png]**

## 5. Ghi chú về phương pháp đo

- Dữ liệu gồm 13 file `.xlsx`; đáp án được ghi cùng lúc với file.
- Mỗi công cụ chạy một lần với tham số mặc định, không xử lý bổ sung.
- Tiêu chí "sạch": có một đơn vị bảng chứa đủ tên cột, từ 90% giá trị bản ghi trở lên, và không chứa tên cột của bảng khác cùng sheet.
- **Hiệu chỉnh thang chấm.** Lần đo đầu cho kết luận "không công cụ nào tách được bảng". Khi kiểm tra bằng đáp án hoàn hảo (đúng chữ trong vùng từng bảng), thang chấm không cho điểm tối đa, tức là thang chấm sai. Ba nguyên nhân: tên cột nhiều tầng được ghép bằng "/" trong khi file lưu thành hai ô riêng; giá trị đáp án được điền xuống ô gộp trong khi file chỉ có chữ ở ô trên cùng; tên cột chung của nhiều bảng bị tính nhầm. Thang đã được sửa: đáp án hoàn hảo được chấm đúng toàn bộ, đáp án chỉ gồm chữ của bảng khác không được tính.
- **Hai cặp bảng sát nhau hoàn toàn, không có cột trống ngăn (B4 T1 và T2, C4 T1 và T2).** ks-xlsx-parser và ExStruct gộp cả hai cặp thành một khối. Hai cặp này không thuộc nhóm "đường nối" nêu ở mục 4.

## 5b. Phương án kết hợp

- Phân chia vai trò: ks-xlsx-parser xác định ranh giới khối; python-calamine cung cấp giá trị từng ô; openpyxl cung cấp công thức, định dạng số, màu nền và vùng ô gộp. Dữ liệu được ghép theo địa chỉ ô.
- Quy trình ghép: với mỗi khối do ks trả về, lấy toàn bộ ô trong vùng của khối, nối giá trị (calamine) với thuộc tính (openpyxl). Quy trình không chỉnh sửa giá trị và không thay đổi ranh giới khối. Phần ghép là mã tự viết, chỉ nối theo địa chỉ ô.
- Kết quả thực nghiệm trên 13 file: chữ trong ô 771/771; ô gộp 787/787; không có ô nào nằm ngoài mọi khối hoặc thuộc hai khối.
- Hai bảng cạnh nhau theo chiều ngang mà ks tách đúng: C6 T4 và T5.
- Xem kết quả trên trang `/days`: mục D3, phần "Chi tiết kỹ thuật", tab "ks-xlsx-parser + openpyxl + calamine", nút "JSON thô" để xem đầu ra ghép.

## 5c. Tài nguyên và cấu hình chạy

Yêu cầu phần cứng: Không dùng GPU, LLM hay OCR. Toàn bộ công cụ chỉ đọc cấu trúc file `.xlsx` hoàn toàn bằng CPU.

| Cách đọc | Thời gian mỗi file (13 file) |
|---|---|
| calamine + openpyxl (đọc giá trị và công thức) | 0,08 s (trung bình) |
| ExStruct (light) | 0,2 s (trung bình) |
| ks-xlsx-parser | 0,4 s (trung bình, gồm khởi động tiến trình) |
| markitdown | 0,6 s (trung bình) |
| docling | 2,2 s (trung bình) |
| unstructured | 2,8 s (trung bình) |
| ExStruct (có LibreOffice) | 2,7 s (trung bình) |

Cấu hình máy kiểm tra: Intel Core i5-14400F (16 luồng), 30 GB RAM, OS Linux 7.0, môi trường Python 3.14.4.

Phiên bản công cụ: python-calamine 0.9.1 (MIT), openpyxl 3.1.5 (MIT), pandas 3.1.1 (BSD-3), ks-xlsx-parser 0.2.1 (MIT), docling 2.150.1 (MIT), unstructured 0.18.32 (Apache-2.0), markitdown 0.1.9 (MIT), ExStruct 0.9.1 (BSD-3).

Cấu hình chi tiết:
- calamine sử dụng `to_python(skip_empty_area=False)` (để duy trì tọa độ ô).
- openpyxl đọc hai lần: `data_only=False` lấy công thức, `data_only=True` lấy giá trị.
- pandas `read_excel(sheet_name=None, header=None)`.
- ks-xlsx-parser `parse_workbook(path)`.
- docling mặc định; đơn vị bảng là bảng HTML xuất ra.
- unstructured `partition_xlsx(find_subtable=True)`.
- ExStruct chạy ở chế độ light và chế độ libreoffice.
