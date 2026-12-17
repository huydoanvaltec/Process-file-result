# Đánh giá hệ thống hỏi đáp

2026-12-10 · Huy Doan

Báo cáo đánh giá chất lượng hệ thống hỏi đáp trên dữ liệu Excel, PDF và scan: tầng truy xuất, câu trả lời của model và mức độ bám bằng chứng.

**Kết quả:** trên 180 lượt hỏi, 87% câu trả lời đúng (94% đúng hoặc đúng một phần); RAGAS cho điểm bám bằng chứng 0,89 và ngữ cảnh đủ 0,94.

**Còn yếu:** model chọn nhầm dòng hoặc bảng dù ngữ cảnh đã đủ (10/23 câu chưa đúng), cờ kiểm tra chỉ bắt được 12/23 câu chưa đúng, câu hỏi liệt kê.

## 1. Tổng quan

Mỗi câu hỏi đi qua ba bước, và mỗi bước được đánh giá bằng một cách riêng.

```
Câu hỏi → Truy xuất (DB + RAG) → Model trả lời (gpt-oss-20b) → Kiểm tra số liệu, gắn cờ
          ngữ cảnh: các bảng      câu trả lời kèm ô nguồn        cờ "Cần kiểm tra"
```

| Lớp đánh giá | Câu hỏi đặt ra | Cách chấm | Kết quả |
| --- | --- | --- | --- |
| Truy xuất | Có tìm ra ô chứa đáp án không? | So tự động với ô đáp án chuẩn | Top 10: 89% |
| Câu trả lời | Câu trả lời có đúng không? | LLM-as-a-judge (Claude) theo đáp án chuẩn | Đúng: 87% |
| Ngữ cảnh | Ngữ cảnh có đủ thông tin không? | RAGAS (giám khảo gpt-oss-20b) | 0,94 |
| Bám bằng chứng | Model có nói ngoài ngữ cảnh không? | RAGAS (giám khảo gpt-oss-20b) | 0,89 |

## 2. Phương pháp đánh giá

### 2.1 Quy trình

Quy trình đánh giá gồm 6 bước. Tài liệu, câu hỏi, đáp án và phần chấm đều do LLM tạo hoặc thực hiện, mỗi việc do một agent riêng, tách khỏi nhóm phát triển hệ thống.

```
1. Tạo tài liệu → 2. Chọn bộ đo → 3. Tạo bản PDF, scan → 4. Soạn câu hỏi, đáp án → 5. Chạy hệ thống → 6. Chấm
   (Claude Haiku)    (ngẫu nhiên)    (LibreOffice, mô phỏng)   (agent Claude riêng)     (code khoá)       (tự động + 2 LLM)
```

1. **Tạo tài liệu.** Claude Haiku tạo tài liệu Excel cho nhiều công ty mô phỏng ở các ngành khác nhau, mỗi công ty khoảng 6 tệp: bảng giá, danh sách khách hàng, báo giá, quy định. Agent tạo tài liệu chỉ thấy tệp do nó tạo, không thấy code hay dữ liệu khác.
2. **Chọn bộ đo.** 3 công ty tiếng Nhật (cho thuê thiết bị sự kiện, bán buôn thực phẩm, thi công nội thất) được chọn ngẫu nhiên với hạt giống cố định trong số các bộ chưa ai trong nhóm phát triển mở. Tổng cộng 18 tệp Excel.
3. **Tạo bản PDF và scan.** Bản PDF xuất từ Excel bằng LibreOffice. Bản scan được tạo bằng cách chuyển trang PDF thành ảnh 200 dpi rồi mô phỏng lỗi scan: nghiêng khoảng 1°, mờ, nhiễu, giảm tương phản, ánh sáng không đều, nén JPEG.
4. **Soạn câu hỏi và đáp án.** Một agent Claude riêng đọc tài liệu và soạn 60 câu hỏi tiếng Nhật theo cách hỏi của nhân viên kinh doanh. Mỗi câu có đáp án chuẩn, vị trí các ô chứa đáp án và thang chấm. Bộ này được soạn trước khi chạy hệ thống; nhóm phát triển không xem đáp án.
5. **Chạy hệ thống.** Code được khoá trước khi chạy. Mỗi câu chạy 1 lần trên bản Excel, PDF và scan, tổng cộng 180 lượt.
6. **Chấm.** Ba lớp chấm độc lập (bảng dưới).

### 2.2 Bộ câu hỏi

| Loại câu hỏi | Số câu | Nội dung |
| --- | --- | --- |
| Tra cứu theo mã, tên | 20 | Giá, khách hàng, số tiền của một mặt hàng hoặc báo giá |
| Diễn đạt khác với tệp | 10 | Cùng nội dung nhưng dùng từ khác với chữ trong tệp |
| Thuộc tính | 10 | Quy cách, đơn vị, ghi chú của một mặt hàng |
| Liệt kê, lọc | 10 | Mọi mục thoả một điều kiện |
| Quy định, điều khoản | 10 | Nội dung quy định, cách tính, điều kiện áp dụng |

Ví dụ câu hỏi: 「顧客ID C-040 ってどこの会社でしたっけ？」 (mã khách hàng C-040 là công ty nào?).

### 2.3 Cách chấm

| Lớp | Đo gì | Cách chấm |
| --- | --- | --- |
| Truy xuất | Ô đáp án có trong 10 kết quả tìm kiếm đầu không | So tự động với ô chuẩn: Top 1, Top 10, Recall@10, MRR@10 |
| Câu trả lời | Đúng / Một phần / Sai / Không trả lời | LLM-as-a-judge: agent Claude riêng, chấm theo đáp án chuẩn và thang chấm |
| Ngữ cảnh, bám bằng chứng | Ngữ cảnh đủ thông tin không; model có nói ngoài ngữ cảnh không | RAGAS (framework đánh giá RAG), giám khảo gpt-oss-20b |

- **Một phần:** thiếu một phần đáp án, hoặc kèm thông tin sai về cùng mục.
- **Ngữ cảnh đủ (context recall):** tỉ lệ ý của đáp án chuẩn có trong ngữ cảnh gửi cho model.
- **Bám bằng chứng (faithfulness):** tỉ lệ ý trong câu trả lời có căn cứ trong ngữ cảnh. Điểm dưới 1 nghĩa là model nói thêm điều không có trong ngữ cảnh.

### 2.4 Đo lại sau khi sửa

Lần đo đầu, chạy trước khi xem lỗi, cho 71% câu trả lời đúng. Sau khi xem lỗi của lần này, bước trả lời được sửa, trong đó có cách đưa ngữ cảnh cho model (mục 3.5), rồi đo lại trên cùng bộ câu hỏi: 87%. Các số trong báo cáo là của lần đo lại.

## 3. Kết quả

### 3.1 Câu trả lời

| Định dạng | Đúng | Đúng + một phần | Sai |
| --- | --- | --- | --- |
| Excel | 90% | 93% | 4 |
| PDF | 83% | 90% | 6 |
| Scan | 88% | 98% | 1 |
| **Tổng (180 lượt)** | **87%** | **94%** | **11** |

Không có lượt nào không trả lời. Thời gian trung bình 8 giây mỗi câu.

| Loại câu hỏi | Số lượt | Đúng | Đúng + một phần |
| --- | --- | --- | --- |
| Tra cứu theo mã, tên | 60 | 85% | 90% |
| Diễn đạt khác với tệp | 30 | 93% | 93% |
| Thuộc tính | 30 | 100% | 100% |
| Liệt kê, lọc | 30 | 77% | 93% |
| Quy định, điều khoản | 30 | 83% | 97% |

### 3.2 RAGAS

| Định dạng | Ngữ cảnh đủ | Bám bằng chứng |
| --- | --- | --- |
| Excel | 0,96 | 0,90 |
| PDF | 0,92 | 0,83 |
| Scan | 0,93 | 0,95 |
| **Tổng (180 lượt)** | **0,94** | **0,89** |

### 3.3 Nguyên nhân của 23 câu chưa đúng

Đối chiếu nhãn chấm với điểm RAGAS của từng câu chia 23 câu sai hoặc đúng một phần thành ba nhóm:

| Nhóm | Số câu | Ví dụ |
| --- | --- | --- |
| Ngữ cảnh thiếu thông tin | 8 | Câu liệt kê 2 khách hàng, ngữ cảnh chỉ có 1 nên câu trả lời thiếu 1 mục |
| Ngữ cảnh đủ, model nói thêm ngoài ngữ cảnh | 5 | Nêu đủ 2 mục, kèm một mốc thời gian sai không có trong tệp |
| Ngữ cảnh đủ, model chọn nhầm dòng hoặc bảng | 10 | Trả giá theo bảng đơn giá 2025 thay vì bảng 2026 đang áp dụng |

- Nhóm lớn nhất là chọn nhầm khi ngữ cảnh đã đủ. RAGAS không phát hiện được nhóm này: câu trả lời vẫn có căn cứ trong ngữ cảnh, nên điểm bám bằng chứng vẫn là 1.
- 31/180 câu có điểm bám bằng chứng dưới 1, trong đó 24 câu vẫn được chấm đúng.

### 3.4 Cờ kiểm tra

- 12/23 câu chưa đúng có cờ "Cần kiểm tra"; 11 câu không có cờ, trong đó 5 câu thuộc nhóm chọn nhầm dòng hoặc bảng.
- 59/157 câu đúng cũng có cờ, phần lớn do câu trả lời trích một ô ngoài ngữ cảnh hoặc ghi một số không gắn với ô nào.

### 3.5 Đưa nguyên bảng nhỏ vào ngữ cảnh

Trước đây ngữ cảnh chỉ gồm các dòng đầu bảng và các dòng tìm được. Phương án hiện tại đưa nguyên cả bảng nếu bảng đủ nhỏ. So trên 90 lượt của công ty thi công nội thất:

| Chỉ số | Trước | Hiện tại |
| --- | --- | --- |
| Đúng | 67% | 83% |
| Sai | 18 | 8 |
| Ngữ cảnh đủ (RAGAS) | 0,74 | 0,93 |
| Bám bằng chứng (RAGAS) | 0,84 | 0,88 |
| Thời gian mỗi câu | 7,7 giây | 9,8 giây |

24 lượt tốt lên, 8 lượt xấu đi. Lượt xấu đi gồm câu hỏi quy định trả lời thiếu hoặc sai kết luận (5 lượt) và lấy giá theo bảng 2025 khi bảng 2026 nằm cạnh trong cùng ngữ cảnh (2 lượt).

## 4. Hạn chế

- **Chọn nhầm khi có nhiều bảng giống nhau.** Bảng giá năm cũ và năm mới cùng nằm trong ngữ cảnh, model có lúc lấy giá năm cũ. Lỗi này thường không có cờ.
- **Câu hỏi liệt kê.** 77% đúng, thấp nhất trong các loại câu; câu trả lời hay thiếu mục khi ngữ cảnh không chứa đủ các dòng thoả điều kiện.
- **Cờ kiểm tra.** Bắt được 12/23 câu chưa đúng, trong khi 59/157 câu đúng cũng bị gắn cờ.
- **Giám khảo là LLM.** Cả hai giám khảo đều là LLM; giám khảo RAGAS là chính gpt-oss-20b, model sinh câu trả lời. Mỗi lượt chạy 1 lần, nên chênh lệch vài câu giữa hai định dạng chưa đủ để kết luận.

**Tài nguyên:** gpt-oss-20b trên máy GPU nội bộ; bge-m3, bge-reranker-v2-m3 trên LocalAI; RAGAS 0.4.
