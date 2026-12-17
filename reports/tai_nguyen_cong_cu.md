# Tài nguyên của các công cụ đọc file

Bộ công cụ đọc Excel, PDF có lớp chữ và PDF scan.

**Kết quả.** Khi chạy tất cả công cụ đọc file cùng lúc: RAM khoảng 6,5 GB (Excel, PDF 143 trang và OCR), VRAM 5,3 GB (OCR cho scan), ổ đĩa khoảng 2 GB.

**Còn yếu.** OCR scan chậm (12,9 giây/trang) và là phần duy nhất cần GPU; PDF lớn dùng nhiều RAM nhất.

## 1. RAM, VRAM và thời gian

| Công cụ | Việc | Thiết bị | RAM tối đa | VRAM | Thời gian |
|---|---|---|---|---|---|
| python-calamine, openpyxl, ks-xlsx-parser | Đọc Excel, tách bảng | CPU | 0,3 GB | – | 1,9 giây/file (file lớn nhất 9,1 giây) |
| pdfplumber, pypdfium2 | Phân loại trang | CPU | – | – | 41 ms/trang |
| Camelot, pdfplumber | Đọc PDF có lớp chữ | CPU | 1,8 GB (file 143 trang) | – | 0,6 giây/trang |
| OvisOCR3 (0,8B) trên vLLM | Đọc PDF scan, ảnh | GPU | 4,4 GB | 5,3 GB | 12,9 giây/trang |

Mô hình OCR được cấu hình giữ 30% VRAM của card. Số 5,3 GB đo trên card 16 GB. RAM 4,4 GB là bộ nhớ của hai tiến trình vLLM (khoảng 2,2 GB và 2,0 GB), không đổi khi đọc trang. Ngoài ra file mô hình 1,7 GB được hệ điều hành đệm tạm khi nạp, phần này thu hồi được và không tính vào.

## 2. Ổ đĩa

| Thành phần | Dung lượng |
|---|---|
| Mô hình OvisOCR3 | 1,7 GB |
| Thư viện Python (OpenCV 72 MB, pandas 83 MB, numpy 43 MB, ks-xlsx-parser 41 MB, còn lại khoảng 35 MB) | 0,3 GB |
| Image business-agent hiện tại (chưa gồm Camelot và OpenCV) | 0,4 GB |

## 3. Tổng cho phần đọc file

| Tài nguyên | Mức dùng |
|---|---|
| RAM | 6,5 GB khi Excel, PDF và OCR chạy cùng lúc (Excel 0,3 GB, PDF 1,8 GB, OCR 4,4 GB) |
| VRAM | 5,3 GB, chỉ khi có trang scan |
| Ổ đĩa | khoảng 2 GB |
| CPU | Excel và PDF có lớp chữ chạy trên CPU; OCR dùng GPU và khoảng 0,3 lõi CPU |

Máy đo: Intel Core i5-14400F (16 luồng), 32 GB RAM, RTX 4060 Ti 16 GB. Phiên bản: openpyxl 3.1.5, python-calamine 0.9.1, ks-xlsx-parser 0.2.1, Camelot 2.0.0, pdfplumber 0.11.10, pypdfium2 5.14.0, OvisOCR3 trên vLLM 0.32.0.
