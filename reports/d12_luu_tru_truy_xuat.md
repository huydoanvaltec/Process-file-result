# Lưu trữ DB, RAG và tầng truy xuất

2026-12-10 · Huy Doan

Báo cáo mô tả cách lưu dữ liệu từ Excel, PDF và bản scan vào cơ sở dữ liệu (DB) và chỉ mục tìm kiếm (RAG), và cách hệ thống tìm dữ liệu khi có câu hỏi.

**Kết quả:** trên 180 lượt tìm (60 câu hỏi, mỗi câu trên bản Excel, PDF và scan), ô chứa đáp án nằm trong 10 kết quả đầu ở 89% số lượt và đứng đầu ở 62% số lượt.

**Còn yếu:** câu hỏi liệt kê (73% trong 10 kết quả đầu), bảng in bị chia sang hai trang, nhầm giữa các mã hàng gần giống nhau.

## 1. Cấu trúc lưu trữ

DB lưu dữ liệu gốc của từng ô. RAG lưu bản dùng để tìm kiếm, được dựng hoàn toàn từ DB. Cả hai nằm chung một tệp SQLite.

![Schema DB và RAG](d11_images/schema_db_rag.png)

| Bảng | Phần | Nội dung |
| --- | --- | --- |
| file | DB | Tên và loại tệp (Excel, PDF, scan) |
| region | DB | Các bảng và khối văn bản trong tệp |
| cell | DB | Từng ô: giá trị, công thức, ghi chú, vị trí trên trang |
| flag | DB | Ô cần kiểm tra: gạch ngang, bị ẩn, công thức lỗi |
| unit | RAG | Mỗi dòng bảng: văn bản và vector để tìm theo nghĩa |
| unit_fts | RAG | Chỉ mục để tìm theo từ khoá |

Bảng unit_cell nối mỗi dòng tìm được về các ô gốc trong DB.

## 2. Ví dụ lưu trữ một dòng dữ liệu

Ví dụ là dòng mã GB-1251 (tấm thạch cao cường lực) trong bảng giá vật liệu xây dựng (Excel). Dòng này có giá bán lẻ (一般) và giá cho nhà thầu (工務店), mỗi loại gồm giá trước thuế và sau thuế.

**Hình 1.** Tệp gốc: bảng 合板・ボード類 (ván ép và tấm).

![Tệp gốc: bảng giá ván ép và tấm](d12_images/b3_goc.png)

**Hình 2.** Dữ liệu đã lưu cho dòng GB-1251, trích trực tiếp từ DB.

![Dữ liệu đã lưu cho dòng GB-1251](d12_images/b3_da_luu.png)

Dòng GB-1251 được lưu như sau:

- **DB:** 9 ô của dòng thành 9 bản ghi. Ô H15 lưu giá 920 cùng công thức gốc của ô.
- **RAG:** cả dòng thành một đơn vị tìm kiếm, gồm văn bản và vector. Mã hàng được chuẩn hoá thành GB1251 để tìm theo từ khoá.
- **Cờ cảnh báo:** dòng PW-3005 bị gạch ngang (ngừng kinh doanh), nên các ô của dòng có cờ. Câu trả lời dùng các ô này sẽ được đánh dấu để kiểm tra.

## 3. Cơ chế truy xuất

Hệ thống tìm theo 3 bước chính: tìm theo từ khoá, tìm theo nghĩa, xếp hạng lại. Sau đó hệ thống lấy các ô gốc từ DB làm ngữ cảnh cho bước trả lời.

```
Câu hỏi → Chuẩn hoá, tách từ khoá → [Tìm theo từ khoá (50) | Tìm theo ngữ nghĩa (50)]
        → Hợp nhất → Xếp hạng lại → Gộp theo vùng (4 vùng)
        → Lấy ô từ DB → Ngữ cảnh trả lời: các bảng kèm mã ô
```

### Ví dụ thực tế

Câu hỏi 「GB1251の工務店の価格はいくら？」 (giá cho nhà thầu của mã GB1251 là bao nhiêu?), chạy trên kho Excel gồm 17 tệp, 889 đơn vị tìm kiếm.

1. **Tách từ khoá.** Câu hỏi được tách thành `GB1251`, `工務店` (nhà thầu) và `価格` (giá).
2. **Tìm theo từ khoá.** Tìm các dòng chứa đúng các từ này. Dòng GB-1251 xếp thứ 2.
3. **Tìm theo nghĩa.** So câu hỏi với cả 889 dòng theo nghĩa. Dòng GB-1251 xếp thứ 1, mã liền kề GB-1250 xếp thứ 2.
4. **Hợp nhất và xếp hạng lại.** Hai danh sách được trộn lại. Mô hình xếp hạng đọc kỹ 50 kết quả đầu và giữ 4 bảng phù hợp nhất.
5. **Lấy ô từ DB.** Các ô của những bảng này được gửi cho bước trả lời, mỗi ô kèm mã vị trí:

```
[R28] B3_建材卸_価格表.xlsx / 価格表
 r6:  F6=一般 | H6=工務店
 r7:  F7=税抜 | G7=税込 | H7=税抜 | I7=税込
 r14: A14=GB-1250 | B14=石膏ボード 準不燃 | ... | H14=499
   コメント F14: 旧価格 598円（2025年9月まで）
 r15: A15=GB-1251 | B15=強化石膏ボード | ... | H15=920 | I15=1012
```

Bước trả lời cho kết quả 920 yên, nguồn ô R28:H15. Hệ thống đối chiếu lại giá trị ô H15 trong DB trước khi trả kết quả. Tổng thời gian xử lý: 3,9 giây.

**Hình 3.** Màn hình hỏi đáp: câu trả lời kèm ô nguồn (trái) và kết quả của từng bước truy xuất (phải), cùng câu hỏi trên toàn bộ kho 60 tệp.

![Màn hình hỏi đáp và các bước truy xuất](d12_images/man_hinh_truy_xuat.png)

## 4. Lựa chọn kỹ thuật

- **Lưu theo từng ô.** Cách lưu này dùng được cho tệp của mọi công ty mà không cần cấu hình riêng. Mỗi con số trong câu trả lời trỏ về đúng một ô.
- **Mỗi dòng bảng là một đơn vị tìm kiếm.** Câu hỏi của bộ phận kinh doanh thường nhắm tới một mặt hàng, tức một dòng. Một ô đơn lẻ như “920” không đủ nghĩa để tìm.
- **Số liệu luôn lấy từ DB.** RAG chỉ xác định ô cần đọc. Con số trả lời được đối chiếu lại với giá trị gốc của ô.
- **Kết hợp tìm theo từ khoá và theo nghĩa.** Tìm theo từ khoá khớp đúng mã hàng, kể cả khi gõ khác kiểu (GB1251, gb-1251, ＧＢ－１２５１). Tìm theo nghĩa hiểu được câu hỏi diễn đạt khác với tệp.
- **Xếp hạng lại bằng bge-reranker-v2-m3.** Mô hình đọc kỹ 50 kết quả đầu và đưa kết quả đúng lên trên (số đo ở mục 5).
- **Chạy cục bộ.** SQLite, bge-m3 và bge-reranker-v2-m3 chạy trên máy nội bộ, dữ liệu không gửi ra ngoài.

## 5. Kết quả đo tầng truy xuất

Đo trên 60 câu hỏi tiếng Nhật của 3 công ty (cho thuê thiết bị sự kiện, bán buôn thực phẩm, thi công nội thất). Mỗi câu chạy trên bản Excel, PDF và scan, tổng cộng 180 lượt.

| Định dạng | Top 1 | Top 10 | Recall@10 | MRR@10 |
| --- | --- | --- | --- | --- |
| Excel | 70% | 93% | 92% | 0,80 |
| PDF | 57% | 85% | 84% | 0,68 |
| Scan | 60% | 90% | 87% | 0,72 |
| **Tổng (180 lượt)** | **62%** | **89%** | **88%** | **0,73** |

- **Top 1 / Top 10:** ô chứa đáp án đứng đầu / nằm trong 10 kết quả đầu.
- **Recall@10:** tỉ lệ ô đáp án tìm được trong 10 kết quả đầu, tính cả câu cần nhiều ô.
- **MRR@10:** điểm theo vị trí của kết quả đúng đầu tiên: 1 nếu đứng đầu, 0,5 nếu đứng thứ hai, 0 nếu không có trong 10 kết quả đầu.

Đánh giá thêm bằng RAGAS: ngữ cảnh gửi cho bước trả lời chứa đủ thông tin của đáp án ở mức 0,80 (Excel 0,88; PDF 0,74; scan 0,76).

| Loại câu hỏi | Số lượt | Top 1 | Top 10 |
| --- | --- | --- | --- |
| Tra cứu theo mã, tên | 60 | 62% | 88% |
| Diễn đạt khác với tệp | 30 | 60% | 93% |
| Thuộc tính | 30 | 63% | 93% |
| Liệt kê, lọc | 30 | 57% | 73% |
| Quy định, điều khoản | 30 | 70% | 100% |

Bước xếp hạng lại được đo riêng trên bộ thử 154 lượt (17 tài liệu, 3 định dạng):

| Cách tìm | Top 1 | Top 10 |
| --- | --- | --- |
| Từ khoá + ngữ nghĩa | 34% | 73% |
| Từ khoá + ngữ nghĩa + xếp hạng lại | 62% | 85% |

Ba định dạng cho kết quả gần nhau. Bản scan sau OCR đạt gần bằng bản Excel.

## 6. Hạn chế

- **Câu hỏi liệt kê.** Hệ thống trả về các dòng phù hợp nhất, trong khi câu hỏi liệt kê cần mọi dòng thoả điều kiện. Đây là loại câu hỏi thấp nhất: 73% trong 10 kết quả đầu.
- **Bảng in bị chia sang hai trang.** Với câu hỏi liệt kê của công ty cho thuê thiết bị, bản Excel đạt 5/5 câu, bản PDF và scan chỉ đạt 1/5.
- **Mã hàng gần giống nhau.** Ở ví dụ mục 3, GB-1250 được xếp trên GB-1251 ở bước xếp hạng lại. Kết quả cuối vẫn đúng vì cả hai dòng đều được gửi cho bước trả lời.

**Tài nguyên:** SQLite; bge-m3 và bge-reranker-v2-m3 chạy cục bộ trên LocalAI; mỗi lượt tìm khoảng 0,7 giây; RAGAS 0.4, giám khảo gpt-oss-20b.
