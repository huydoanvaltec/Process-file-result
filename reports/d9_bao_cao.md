# D9: Phân loại trang PDF và luồng xử lý

Bản chính: doc Claude Docs https://claude.ai/artifact/HjJCzJ5AkSU5L3n45ihj5X (2026-12-02). File này giữ cùng nội dung; sơ đồ luồng chỉ có trong doc.

**Làm gì:** phân loại từng trang PDF thành Native, Scan, Mixed hoặc trang trống chỉ bằng chỉ số đo trong file (không model), rồi đưa mỗi loại tới bộ đọc của nó.

**Kết quả:** loại trang đúng 48/48, file đúng 10/10, 43 ms/trang, không cần GPU. Native đọc lớp chữ; Scan và Mixed đọc bằng OvisOCR3.

**Còn yếu:** sau phân loại, OvisOCR3 đọc bảng không kẻ khung trên trang Mixed đúng số nhưng dồn giá trị sang trái một cột (37/37 dòng ở ví dụ mục 4.5).

## 1. Phạm vi

**Mục tiêu:** biết mỗi trang là loại gì trước khi đọc, để trang có lớp chữ không phải chạy OCR, và trang scan không bị đọc nhầm từ một lớp chữ sai.

**Bộ đo:** 48 trang ghép thành [10 file PDF](https://drive.google.com/drive/folders/1mQ5gaKIJ1QYlcOew39B9bqnYDNw0cVfz), lấy từ tài liệu của 9 công ty, mỗi công ty một ngành. Mỗi file trộn nhiều loại trang, như một file thật vừa xuất từ máy tính vừa quét thêm vài trang.

| Loại trang | Số trang | Gồm |
|---|---|---|
| Native | 20 | trang thường, trang xoay 90°, trang có ảnh lớn đè lên một phần chữ |
| Scan | 16 | trang quét, giấy đặt ngang, ảnh quét tờ giấy trắng |
| Mixed | 10 | ảnh quét vẽ đè lên lớp chữ; lớp chữ ẩn đặt trên ảnh quét như phần mềm OCR để lại |
| Trống | 2 | trang không có gì |

**Chỉ số dùng để phân loại:**

- **Lớp chữ:** số ký tự trong file, và tỷ lệ ký tự không đổi được thành chữ (font hỏng).
- **Chữ có hiện ra không:** chữ bị ảnh vẽ đè lên hoặc đặt ở chế độ ẩn, và vẽ trang có chữ với không có chữ không khác gì nhau.
- **Trang trống:** vẽ trang ra không có điểm mực nào.

**Công cụ:**

- pdfplumber: đọc ký tự và bảng có đường kẻ.
- pypdfium2: thứ tự vẽ, chế độ hiện chữ, vẽ trang thành ảnh.

## 2. Kết luận

**Phương án đề xuất:** phân loại theo lớp chữ và việc chữ có hiện ra trên trang hay không.

| Loại trang | Nhận ra khi | Đúng |
|---|---|---|
| Native | có lớp chữ và chữ hiện trên trang | 20/20 |
| Scan | không có lớp chữ, hoặc lớp chữ toàn ký tự hỏng | 16/16 |
| Mixed | quá nửa chữ bị ảnh che hoặc đặt ẩn | 10/10 |
| Trống | không có lớp chữ, vẽ ra không có mực | 2/2 |
| **Tổng** | | **48/48** |

- Trang xoay 90° (3 native, 2 scan) và trang ảnh quét tờ giấy trắng đều đúng.
- Tốc độ: 43 ms/trang trên CPU; 48 trang xong trong 2 giây.
- Khả năng: phân loại Native / Scan / Mixed / trống **đáp ứng**.

**Vì sao không dựa vào diện tích ảnh:** trang manual có ảnh chụp màn hình lớn phủ 50–70% trang nhưng chữ vẫn nằm ngoài ảnh và đọc được từ lớp chữ. Một trang chỉ là Mixed khi chính chữ của nó bị che hoặc ẩn. Ví dụ ở bộ đo: trang native có sơ đồ mặt bằng chiếm gần nửa trang vẫn là Native (mục 4.2).

## 3. Luồng xử lý đề xuất

| Loại trang | Đọc bằng | Thời gian |
|---|---|---|
| Native | Camelot (bảng) + pdfplumber (chữ ngoài bảng) | 0,6 giây/trang, CPU |
| Scan | OvisOCR3 đọc ảnh trang | 11,1 giây/trang, 4 GB VRAM |
| Mixed | OvisOCR3 đọc ảnh trang, bỏ lớp chữ | như Scan |
| Trống | bỏ qua | 0 |

1. Mở file, phân loại từng trang (43 ms/trang).
2. Đưa mỗi trang tới bộ đọc theo bảng trên. Một file có cả trang native lẫn trang scan thì mỗi trang đi đường riêng.
3. Đổi kết quả về cùng một dạng bảng như Excel (khối, tên cột, dòng, nguồn của từng số), rồi chạy phép kiểm tính tiền và dòng tổng.

Thời gian đọc lấy từ lần đo D8 trên cùng máy. Kết quả từng trang (ảnh trang, loại trang, lý do, JSON thô) xem ở mục D9 trên trang /days.

## 4. Cách phân loại và ví dụ

Mỗi trang đi qua 4 bước theo thứ tự và dừng ở bước đầu tiên khớp. Chỉ dùng thông tin có sẵn trong file, không dùng model.

1. **Lớp chữ không có ký tự nào:** vẽ trang ra, không có điểm mực → **Trống**; có mực → **Scan**.
2. **Hơn 10% ký tự không đổi được thành chữ** (font hỏng) → **Scan**.
3. **Hơn 50% ký tự không hiện ra** (đặt ở chế độ ẩn, hoặc nằm dưới một ảnh vẽ sau), và vẽ trang có chữ với không có chữ ra giống hệt nhau → **Mixed**.
4. Còn lại → **Native**.

Hai ngưỡng được đặt trước khi chạy bộ đo:

- **10% ký tự hỏng:** vài ký hiệu lạ trên một trang là bình thường; một phần mười số ký tự không thành chữ thì lớp chữ không còn đọc được.
- **50% chữ không hiện:** lớp chữ do máy quét có OCR để lại thì ẩn toàn bộ; trang native chỉ có vài chữ bị con dấu hay ảnh nhỏ che.

Trên bộ đo 48 trang: bước 1 nhận 18 trang (16 Scan, 2 Trống), bước 3 nhận 10 trang Mixed (9 trang ẩn 100% chữ, 1 trang ẩn 70%), 20 trang còn lại là Native. Cả 48 trang đúng loại.

### 4.1 Native: chữ hiện trên trang

Danh sách xuất hàng khoảng 37 dòng, không kẻ khung. Lớp chữ có 2764 ký tự, không ký tự hỏng, chữ nào cũng hiện trên trang, nên trang dừng ở bước 4 và đọc lớp chữ.

Link file: [d9h_09.pdf](https://drive.google.com/file/d/1ANjr9B6TWc3VwUU0Eb7sU8WKCsz4w2fy/view), trang 1.

![Danh sách xuất hàng không kẻ khung](d9_images/d9h_09_p1_bang_khong_ke_khung.png)

| | Đầu ra |
|---|---|
| Loại trang | Native → đọc lớp chữ |
| Ký tự trong lớp chữ | 2764 |
| Chữ bị ẩn | 0% |

### 4.2 Native có ảnh lớn

Danh sách thiết bị 5 dòng, bên cạnh là sơ đồ mặt bằng dạng ảnh chiếm gần nửa trang. Lớp chữ có 178 ký tự và không chữ nào nằm dưới ảnh, nên trang là Native và đọc lớp chữ. Nếu xét theo diện tích ảnh, trang này sẽ bị đưa nhầm sang OCR.

Link file: [d9h_01.pdf](https://drive.google.com/file/d/1zpK4TLHCGTJjtaYFmOgQ1CtFKBBryMB9/view), trang 15.

![Danh sách thiết bị và sơ đồ dạng ảnh](d9_images/d9h_01_p15_anh_so_do.png)

| | Đầu ra |
|---|---|
| Loại trang | Native → đọc lớp chữ |
| Ký tự trong lớp chữ | 178 |
| Chữ bị ẩn | 0% |

### 4.3 Mixed: ảnh quét vẽ đè lên lớp chữ

Lớp chữ còn 2640 ký tự nhưng toàn bộ nằm dưới ảnh quét: vẽ trang có chữ hay không có chữ ra giống hệt nhau. Trang dừng ở bước 3 và đi OCR.

Link file: [d9h_01.pdf](https://drive.google.com/file/d/1zpK4TLHCGTJjtaYFmOgQ1CtFKBBryMB9/view), trang 7.

![Trang quét có lớp chữ bên dưới](d9_images/d9h_01_p7_mixed_anh_de_len_chu.png)

| | Đầu ra |
|---|---|
| Loại trang | Mixed → OCR |
| Ký tự trong lớp chữ | 2640 |
| Chữ bị ẩn | 100% |

### 4.4 Mixed: lớp chữ ẩn kiểu phần mềm OCR

Ảnh quét nằm dưới, lớp chữ 2696 ký tự đặt ở chế độ ẩn bên trên, như máy quét có OCR để lại. Không chữ nào hiện ra, nên trang dừng ở bước 3 và đi OCR thay vì tin lớp chữ.

Link file: [d9h_02.pdf](https://drive.google.com/file/d/10OwfltUZYoSTd-3VlRZt5RlgarYlbhNY/view), trang 2.

![Trang quét có lớp chữ ẩn kiểu phần mềm OCR](d9_images/d9h_02_p2_mixed_lop_chu_an.png)

| | Đầu ra |
|---|---|
| Loại trang | Mixed → OCR |
| Ký tự trong lớp chữ | 2696 |
| Chữ bị ẩn | 100% |

### 4.5 Chạy hết luồng: trang Mixed đọc bằng OvisOCR3

Trang Mixed có lớp chữ ẩn ở trên (danh sách xuất hàng không kẻ khung) được đọc bằng OvisOCR3 trong 33 giây (trang dày chữ; trung bình 30 trang ở D8 là 11,1 giây/trang): 3 dòng tiêu đề trang, 1 bảng 37 dòng, số trang.

- Số đọc đúng: phép số lượng × đơn giá = thành tiền khớp 37/37 dòng.
- Giá trị dịch sang trái một cột ở cả 37 dòng: ngày giờ gộp với mã khách, mã hàng gộp với tên hàng, nên 金額 nằm dưới 単価. Đây là lỗi bảng không kẻ khung đã gặp ở D8.

Link file: [d9h_02.pdf](https://drive.google.com/file/d/10OwfltUZYoSTd-3VlRZt5RlgarYlbhNY/view), trang 2 (ảnh trang ở mục 4.4).

Dòng đầu của bảng, trên trang và đầu ra thật:

| Cột trên trang | Trên trang | OvisOCR3 đọc ra |
|---|---|---|
| 得意先コード | C0103 | 陽だまり果樹園 (C0103 gộp vào ô ngày giờ) |
| 得意先名 | 陽だまり果樹園 | 14560804503150 培養土 25L |
| 品目名 | 培養土 25L | 50 |
| 数量 | 50 | 780 |
| 単価 | 780 | 39,000 |
| 金額 | 39,000 | (trống) |

## 5b. Phương án kết hợp

1. Phân loại từng trang bằng pdfplumber + pypdfium2 (mục 2).
2. Native: Camelot + pdfplumber. Scan và Mixed: OvisOCR3. Trống: bỏ qua.
3. Cùng dạng bảng và cùng phép kiểm như các ngày trước.

Phép kiểm: loại trang đúng 48/48 và file đúng 10/10. Ảnh trang và đầu ra của 7 trang đại diện xem ở mục D9 trên trang /days.

## 5c. Tài nguyên

Phân loại chạy trên CPU, không GPU: 43 ms/trang. Đọc trang native 0,6 giây/trang trên CPU; đọc trang scan và Mixed 11,1 giây/trang, 4 GB VRAM.

Máy: RTX 4060 Ti 16 GB. Phiên bản: pdfplumber 0.11.10, pypdfium2 5.14.0, Camelot 2.0.0, OvisOCR3 trên vLLM 0.32.0.
