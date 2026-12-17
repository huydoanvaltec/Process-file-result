# Hệ thống hỏi đáp trên tài liệu Excel, PDF và scan

2026-12-10 · Huy Doan

Hệ thống trả lời câu hỏi tiếng Nhật của nhân viên kinh doanh từ tài liệu Excel, PDF và scan; mỗi câu trả lời kèm ô nguồn trong tệp gốc để kiểm tra.

**Kết quả:** 87% câu trả lời đúng trên 180 lượt hỏi, riêng câu tra cứu giá, khách hàng, quy cách đạt 90%; bản Excel, PDF và scan cho kết quả gần nhau (83–90%).

**Còn yếu:** câu hỏi liệt kê (77%), chọn nhầm dòng dù context đã đủ, câu hỏi theo chi nhánh khi hai bảng đặt cạnh nhau bị tách, 11/180 lượt trả lời chưa đúng mà không có flag cảnh báo.

## 1. Tổng quan

Nhân viên kinh doanh hỏi bằng tiếng Nhật như khi hỏi đồng nghiệp. Hệ thống tìm trong các tài liệu đã nạp, trả lời, và chỉ ra ô chứa từng con số. Mỗi con số trong câu trả lời phải trích từ một ô trong DB; trước khi trả kết quả, code so lại từng số với ô gốc và gắn flag khi không khớp.

```
Ingestion:     Tệp Excel / PDF / scan → 1. Parsing → 2. Storage (DB + RAG)
Mỗi câu hỏi:   Câu hỏi → 3. Retrieval → 4. Answer generation + validation → Câu trả lời, ô nguồn, flag
```

| Layer | Chức năng | Công cụ chính |
| --- | --- | --- |
| 1. Parsing | Đọc từng ô, region, công thức, ghi chú | ks-xlsx-parser, Camelot, OvisOCR3 |
| 2. Storage | DB giữ dữ liệu gốc của từng ô; RAG giữ index để tìm kiếm | SQLite, bge-m3 |
| 3. Retrieval | Tìm 4 bảng liên quan nhất đến câu hỏi | Keyword search, semantic search, bge-reranker-v2-m3 |
| 4. Answer generation | Đọc context, trả lời, trích ô nguồn; code kiểm tra lại số | gpt-oss-20b |

Hai layer đầu chạy một lần khi nạp tài liệu, hai layer sau chạy cho mỗi câu hỏi. Chi tiết từng layer ở mục 5.

### Ví dụ một câu hỏi

- **Câu hỏi:** 「GB1251の工務店価格は？」 (giá cho nhà thầu của mã GB1251 là bao nhiêu?)
- **Câu trả lời:** 920 yên (chưa thuế), nguồn: bảng giá vật liệu xây dựng, sheet 価格表, ô H15. Không có flag.
- **Thời gian:** 3,9 giây (trung bình trên toàn test set: 8 giây).

**Hình 1.** Màn hình hỏi đáp: câu trả lời kèm ô nguồn (trái) và kết quả của từng bước retrieval (phải). Bấm vào ô nguồn sẽ mở đúng ô đó trong tệp; với PDF, ô được tô trên trang gốc.

![Màn hình hỏi đáp và các bước retrieval](d12_images/man_hinh_truy_xuat.png)

## 2. Kết quả

Test set gồm 60 câu hỏi trên tài liệu của 3 công ty. Mỗi câu chạy trên bản Excel, PDF và scan, tổng cộng 180 lượt. Cách đánh giá và định nghĩa các chỉ số ở mục 3.

### 2.1 Kết quả chính

| Định dạng | Accuracy | Hit@10 | Context recall | Faithfulness |
| --- | --- | --- | --- | --- |
| Excel | 90% | 93% | 0,96 | 0,90 |
| PDF | 83% | 85% | 0,92 | 0,83 |
| Scan | 88% | 90% | 0,93 | 0,95 |
| **Tổng (180 lượt)** | **87%** | **89%** | **0,94** | **0,89** |

- **Accuracy 87%:** gần 9/10 câu được trả lời đúng; tính cả câu đúng một phần là 94%. Lượt nào cũng có câu trả lời, trung bình mất 8 giây.
- **Hit@10 89%:** ở 9/10 lượt, ô chứa đáp án nằm trong 10 kết quả tìm kiếm đầu.
- **Context recall 0,94 và faithfulness 0,89:** context gửi cho model gần như luôn chứa đủ thông tin, và phần lớn nội dung câu trả lời có căn cứ trong context.
- Bản scan sau OCR đạt gần bằng bản Excel. Bản PDF thấp nhất; một số lỗi của bản PDF đến từ bảng in bị chia sang hai trang (mục 4).

### 2.2 Theo loại câu hỏi

| Loại câu hỏi | Số lượt | Hit@1 | Accuracy |
| --- | --- | --- | --- |
| Tra cứu (mã, tên, thuộc tính) | 90 | 62% | 90% |
| Diễn đạt khác với tệp | 30 | 60% | 93% |
| Liệt kê, lọc | 30 | 57% | 77% |
| Quy định, điều khoản | 30 | 70% | 83% |

Tra cứu và câu hỏi diễn đạt khác với tệp đạt 90–93%. Câu liệt kê thấp nhất, vì retrieval trả về các dòng phù hợp nhất, còn câu hỏi cần mọi dòng thoả điều kiện.

### 2.3 Retrieval

| Định dạng | Hit@1 | Hit@10 | Recall@10 | MRR@10 |
| --- | --- | --- | --- | --- |
| Excel | 70% | 93% | 92% | 0,80 |
| PDF | 57% | 85% | 84% | 0,68 |
| Scan | 60% | 90% | 87% | 0,72 |
| **Tổng (180 lượt)** | **62%** | **89%** | **88%** | **0,73** |

Ô đáp án đứng đầu kết quả ở 62% số lượt. Model đọc cả 4 bảng đầu chứ không chỉ kết quả số 1, nên Hit@1 thấp không có nghĩa là câu trả lời sai. Mức đủ thông tin của context được đo trực tiếp bằng context recall (0,94).

### 2.4 Nguyên nhân của 23 lượt chưa đúng

Hai nhóm đầu được xác định theo điểm RAGAS của từng lượt: context recall thấp nghĩa là context thiếu thông tin, faithfulness thấp nghĩa là model nói ngoài context. Nhóm còn lại có cả hai điểm cao, nhưng model chọn nhầm dòng hoặc bảng.

| Nhóm | Số lượt | Ví dụ |
| --- | --- | --- |
| Context thiếu thông tin | 8 | Câu liệt kê 2 khách hàng, context chỉ có 1 |
| Context đủ, model nói thêm ngoài context | 5 | Nêu đủ 2 mục, kèm một mốc thời gian sai không có trong tệp |
| Context đủ, model chọn nhầm dòng hoặc bảng | 10 | Trả đơn giá 3.000 yên thay vì 2.900 yên, dù dòng đúng có trong context |

Nhóm lớn nhất là chọn nhầm dù context đã đủ. RAGAS không phát hiện được nhóm này, vì câu trả lời vẫn có căn cứ trong context.

### 2.5 Flag cảnh báo

- Flag có ở 12/23 lượt chưa đúng. Như vậy 11/180 lượt (6%) trả lời chưa đúng mà người dùng không được cảnh báo.
- 59/157 lượt đúng cũng bị gắn flag, phần lớn vì câu trả lời trích một ô ngoài context hoặc ghi một số không gắn với ô nào.

## 3. Cách đánh giá

### 3.1 Quy trình

Tài liệu, test set và phần chấm câu trả lời đều do LLM làm. Test set gồm các câu hỏi được tạo dựa trên chính các tài liệu này.

```
1. Tạo tài liệu → 2. Chọn bộ đo → 3. Tạo bản PDF, scan → 4. Tạo test set → 5. Chạy hệ thống → 6. Evaluation
   (Claude Haiku)    (3 công ty)     (LibreOffice, mô phỏng)   (agent Claude)     (code khoá)       (tự động + 2 LLM judge)
```

1. **Tạo tài liệu.** Claude Haiku tạo tài liệu Excel cho nhiều công ty mô phỏng ở các ngành khác nhau, mỗi công ty khoảng 6 tệp: bảng giá, danh sách khách hàng, báo giá, quy định.
2. **Chọn bộ đo.** 3 công ty tiếng Nhật (cho thuê thiết bị sự kiện, bán buôn thực phẩm, thi công nội thất) được chọn ngẫu nhiên. Tổng cộng 18 tệp Excel.
3. **Tạo bản PDF và scan.** Bản PDF xuất từ Excel bằng LibreOffice. Bản scan được tạo bằng cách chuyển trang PDF thành ảnh 200 dpi rồi mô phỏng lỗi scan: nghiêng khoảng 1°, mờ, nhiễu, giảm tương phản, ánh sáng không đều, nén JPEG.
4. **Tạo test set.** Một agent Claude đọc các tài liệu này và soạn 60 câu hỏi tiếng Nhật theo cách hỏi của nhân viên kinh doanh. Mỗi câu có ground truth, vị trí các ô chứa đáp án và rubric.
5. **Chạy hệ thống.** Code được khoá trước khi chạy; mỗi câu chạy 1 lần trên bản Excel, PDF và scan.
6. **Evaluation.** Chấm ở ba lớp riêng (mục 3.3).

### 3.2 Test set

| Loại câu hỏi | Số câu | Nội dung |
| --- | --- | --- |
| Tra cứu (mã, tên, thuộc tính) | 30 | Giá, khách hàng, số tiền, quy cách của một mặt hàng hoặc báo giá |
| Diễn đạt khác với tệp | 10 | Cùng nội dung nhưng dùng từ khác với chữ trong tệp |
| Liệt kê, lọc | 10 | Mọi mục thoả một điều kiện |
| Quy định, điều khoản | 10 | Nội dung quy định, cách tính, điều kiện áp dụng |

Ví dụ câu hỏi: 「顧客ID C-040 ってどこの会社でしたっけ？」 (mã khách hàng C-040 là công ty nào?).

### 3.3 Metrics

| Lớp | Đo gì | Chỉ số | Cách chấm |
| --- | --- | --- | --- |
| Retrieval | Ô đáp án có trong kết quả tìm kiếm không | Hit@1, Hit@10, Recall@10, MRR@10 | So tự động với ô ground truth |
| Câu trả lời | Đúng / Một phần / Sai / Không trả lời | Accuracy | LLM-as-a-judge: agent Claude, theo ground truth và rubric |
| Context và grounding | Context có đủ thông tin không; câu trả lời có căn cứ trong context không | Context recall, Faithfulness | RAGAS, judge gpt-oss-20b |

- **Hit@k:** tỉ lệ lượt có ô đáp án nằm trong k kết quả tìm kiếm đầu.
- **Recall@10:** tỉ lệ ô đáp án tìm được trong 10 kết quả đầu, trung bình trên các lượt. Khác Hit@10 ở các câu cần nhiều ô.
- **MRR@10:** trung bình của 1 / vị trí kết quả đúng đầu tiên: 1 nếu đứng đầu, 0,5 nếu đứng thứ hai, 0 nếu không có trong 10 kết quả đầu.
- **Accuracy:** tỉ lệ câu trả lời được chấm Đúng. Câu Một phần là câu thiếu một phần đáp án hoặc kèm thông tin sai về cùng mục.
- **Context recall:** tỉ lệ ý của ground truth có trong context gửi cho model.
- **Faithfulness:** tỉ lệ ý trong câu trả lời có căn cứ trong context. Điểm dưới 1 nghĩa là model nói thêm điều không có trong context.

## 4. Hạn chế

- **Câu hỏi liệt kê.** Hit@1 57% và accuracy 77%, thấp nhất trong các loại câu (mục 2.2).
- **Hai bảng đặt cạnh nhau, dùng chung nhãn nhóm.** Khi parsing tách hai bảng, câu hỏi theo chi nhánh trả sai mà không có flag (mục 4.1).
- **Bảng in bị chia sang hai trang.** Với 5 câu liệt kê trên tài liệu công ty cho thuê thiết bị, bản PDF và bản scan mỗi bản chỉ có 1 câu đạt Hit@10, vì mỗi trang in thành một region thiếu cột.
- **Flag chưa đủ tin cậy.** Bỏ sót 11 lượt chưa đúng và gắn nhầm cho 59 lượt đúng (mục 2.5).
- **Judge là LLM, cỡ mẫu nhỏ.** Judge của RAGAS chính là gpt-oss-20b, model sinh câu trả lời; agent chấm accuracy cùng họ model Claude với agent soạn test set. Test set có 60 câu và mỗi cấu hình chỉ chạy 1 lần, nên chênh lệch vài câu giữa các định dạng chưa đủ để kết luận.

### 4.1 Hai bảng đặt cạnh nhau, dùng chung nhãn nhóm

Một số báo giá đặt hai bảng cạnh nhau, 機器代金 bên trái và 工事・設定代金 bên phải, và dùng chung các dòng nhãn nhóm như tên chi nhánh. Nhãn này chỉ nằm ở cột A, tức thuộc bảng bên trái (Hình 5). Các câu hỏi dưới đây được thử riêng trên 2 tệp, không nằm trong test set ở mục 2.

| Bố cục sau parsing | Tệp | Câu hỏi có điều kiện chi nhánh |
| --- | --- | --- |
| Hai bảng bị tách thành hai region | Estimate_03 | 0/6 đúng |
| Hai bảng nằm chung một region | Estimate_05 | 3/4 đúng |

- **Khi bị tách,** các dòng của bảng bên phải không còn liên kết với nhãn chi nhánh. Hỏi tổng 工事・設定代金 của 本社 (đúng là 266.000 yên), hệ thống trả 415.800 yên, là tiểu kế của cả hai chi nhánh, và không gắn flag (Hình 6). Hỏi một mục thuộc chi nhánh nào thì hệ thống đoán sai chi nhánh hoặc lấy nhầm địa chỉ ở phần đầu báo giá.
- **Khi nằm chung một region,** model thấy nhãn ngay trên các dòng nên gán đúng nhóm. Câu sai duy nhất là khi hỏi tổng theo nhóm, model lấy dòng tiểu kế chung của cả bảng.

**Hình 5.** Tệp gốc Estimate_03: nhãn 「A：弊社DC（ハウジング）」 và 「B：本社」 nằm ở cột A, dải màu kéo qua cả hai bảng. Link tệp gốc: https://drive.google.com/file/d/1vP6-zHrym7UqNVcMolAk62kMPO_0w5Tq/view

![Tệp gốc Estimate_03: hai bảng cạnh nhau dùng chung nhãn chi nhánh](d12_images/est03_goc.png)

**Hình 6.** Câu trả lời cho câu hỏi về 本社: 415.800 yên, trích ô AM64 (tiểu kế của cả hai chi nhánh), không có flag.

![Câu trả lời sai cho câu hỏi về 本社, không có flag](d12_images/est03_chat_answer.png)

## 5. Thiết kế kỹ thuật

### 5.1 Parsing

Cả ba loại tệp được đọc về cùng một dạng: các ô kèm vị trí, các region (bảng hoặc khối văn bản), và flag của parser.

- **Excel:** 4 công cụ đọc song song rồi ghép theo địa chỉ ô. python-calamine lấy giá trị; openpyxl lấy công thức, ô gộp, ghi chú, gạch ngang và dòng ẩn; ks-xlsx-parser xác định region; LibreOffice tính lại công thức.
- **PDF:** từng trang được phân loại theo lớp chữ. Trang có chữ đọc bằng Camelot (bảng) và pdfplumber (chữ ngoài bảng, đọc lại từng ô); ô mà hai công cụ đọc khác nhau được gắn flag.
- **Scan:** OvisOCR3 đọc ảnh trang thành bảng và chữ, sau đó dựng thành lưới ô.

**Hình 2.** Luồng đưa Excel, PDF và scan vào DB và RAG.

![Luồng đưa Excel, PDF, scan vào DB và RAG](d11_images/luong_tong_the.png)

### 5.2 Storage: DB và RAG

DB lưu dữ liệu gốc của từng ô. RAG lưu chunk, embedding và index để tìm kiếm, được dựng hoàn toàn từ DB. Cả hai nằm chung một tệp SQLite và nối với nhau qua bảng unit_cell.

![Schema DB và RAG](d11_images/schema_db_rag.png)

#### Schema DB

| Bảng | Mỗi dòng là | Trường chính |
| --- | --- | --- |
| file | Một tệp | name, kind (excel / pdf / scan), md5 |
| region | Một bảng hoặc khối văn bản | sheet, page, ref, range, kind (table / text), tool |
| cell | Một ô | addr, row, col, raw, norm, formula, comment, bbox, flags |
| flag | Một cảnh báo của parser | cells, kind, level, reason |

- **raw / norm:** raw giữ chữ đúng như tệp hiển thị; norm lưu số dạng thập phân chính xác (không làm tròn) để code so lại số trong câu trả lời.
- **formula:** công thức gốc của ô. Nếu tệp không lưu kết quả công thức, giá trị do LibreOffice tính lại và ô được gắn flag.
- **bbox:** toạ độ của ô trên trang PDF, dùng để tô ô nguồn trên trang gốc.
- **flags:** cảnh báo của parser gắn thẳng vào ô: gạch ngang, dòng hoặc sheet ẩn, công thức lỗi, hai parser đọc khác nhau. Bảng flag chứa cùng thông tin dưới dạng danh sách để người kiểm tra duyệt.

#### Cách lưu RAG

| Bảng | Nội dung |
| --- | --- |
| unit | Chunk: mỗi dòng bảng là một chunk; khối văn bản được cắt thành chunk tối đa 500 ký tự. Mỗi chunk có text và embedding bge-m3 (1.024 chiều) |
| unit_fts | Full-text index (SQLite FTS5, trigram) trên text đã normalize |
| unit_cell | Nối mỗi chunk với các ô tạo nên nó; mỗi ô thuộc đúng một chunk |

- **Text của chunk:** dòng đầu là “tên tệp / sheet”, sau đó là các ô theo thứ tự cột, nối bằng “ | ”. Ghi chú của ô được thêm vào cuối; ô bị gạch ngang hoặc ẩn được đánh dấu 「［取消線］」, 「［非表示］」 để cả search lẫn model đều thấy.
- **Normalization trước khi đánh index:** NFKC (chữ toàn khổ về nửa khổ), chữ hoa, hiragana thành katakana, bỏ gạch nối cạnh chữ Latin và số. Trigram tìm được mọi chuỗi con từ 3 ký tự, hợp với tiếng Nhật vốn không có khoảng trắng giữa các từ.
- **unit_cell:** khi retrieval tìm ra một chunk, hệ thống đi qua unit_cell để đọc lại các ô gốc trong DB. Con số đưa cho model luôn lấy từ bảng cell, không lấy từ text của chunk.

Chunk thật của dòng GB-1251, cùng dạng đã normalize trong full-text index:

```
text:      B3_建材卸_価格表.xlsx / 価格表
           GB-1251 | 強化石膏ボード | 12.5 | 910 | 1820 | 1180 | 1298 | 920 | 1012
index:     …GB1251| 強化石膏ボード |12.5|910|1820|1180|1298|920|1012
embedding: 1.024 số (4 KB)
unit_cell: 9 ô, A15–I15
```

#### Ví dụ: một dòng bảng giá

Dòng mã GB-1251 (tấm thạch cao cường lực) trong bảng giá vật liệu xây dựng có giá bán lẻ (一般) và giá cho nhà thầu (工務店), mỗi loại gồm giá trước và sau thuế.

- **DB:** 9 ô của dòng thành 9 bản ghi trong bảng cell. Ô H15 có raw = 920, norm = 920 và formula = `=ROUNDDOWN(F15*工務店掛率,0)`.
- **RAG:** cả dòng thành một chunk như trên. Mã hàng được normalize thành GB1251, nên gõ “gb-1251” hay “ＧＢ－１２５１” đều tìm ra.
- **Flag:** dòng PW-3005 bị gạch ngang (ngừng kinh doanh). Các ô của dòng có flag struck, và chunk của dòng kết thúc bằng 「［取消線］」.

**Hình 3.** Tệp gốc: bảng giá ván ép và tấm.

![Tệp gốc: bảng giá ván ép và tấm](d12_images/b3_goc.png)

**Hình 4.** Dữ liệu đã lưu cho dòng GB-1251, trích trực tiếp từ DB.

![Dữ liệu đã lưu cho dòng GB-1251](d12_images/b3_da_luu.png)

#### Lý do chọn

- Lưu theo từng ô để không phải viết cấu hình riêng cho từng công ty, và để mỗi con số trỏ về đúng một ô.
- Mỗi dòng bảng là một chunk, vì nhân viên kinh doanh thường hỏi về một mặt hàng, tức một dòng. Một ô đơn lẻ như “920” không đủ nghĩa để tìm.
- DB và RAG nằm chung một tệp SQLite, nên index được dựng lại từ đúng dữ liệu gốc và không cần máy chủ cơ sở dữ liệu riêng.

### 5.3 Retrieval

Retrieval kết hợp keyword search và semantic search, sau đó reranking. Kết quả là 4 bảng phù hợp nhất, đọc từ DB và gửi cho model làm context.

```
Câu hỏi → Normalization → [Keyword search (50) | Semantic search (50)]
        → Fusion (RRF) → Reranking → 4 bảng → Lấy ô từ DB → Context
```

| Bước | Vai trò | Ví dụ |
| --- | --- | --- |
| Keyword search | Khớp đúng mã hàng, tên | 「GB1251」 chỉ khớp dòng GB-1251, không khớp mã liền kề GB-1250 |
| Semantic search | Hiểu câu hỏi diễn đạt khác với tệp | 「燃えにくい」 (khó cháy) tìm ra dòng 「準不燃」 (bán không cháy) |
| Reranking | Đọc kỹ 50 kết quả đầu kèm phần đầu bảng, đưa kết quả đúng lên trên | Đọc kèm đầu bảng nên biết cột 工務店 là giá cho nhà thầu |

- Normalization đưa chữ toàn khổ, nửa khổ và dấu gạch nối về một dạng ở cả dữ liệu và câu hỏi, nên “GB1251”, “gb-1251” và “ＧＢ－１２５１” cho cùng kết quả.
- Bảng nhỏ được gửi nguyên bảng; bảng lớn gửi các dòng đầu và các dòng tìm được. Mỗi ô trong context kèm mã vị trí để model trích dẫn:

```
[R28] B3_建材卸_価格表.xlsx / 価格表
 r6:  F6=一般 | H6=工務店
 r7:  F7=税抜 | G7=税込 | H7=税抜 | I7=税込
 r15: A15=GB-1251 | B15=強化石膏ボード | ... | H15=920 | I15=1012
```

Lý do chọn: keyword search bắt đúng mã hàng nhưng bỏ sót câu hỏi dùng từ khác; semantic search hiểu cách diễn đạt khác nhưng dễ nhầm các mã gần giống. Hai cách tìm bù cho nhau; reranking sau đó đưa kết quả đúng lên đầu.

### 5.4 Answer generation và validation

gpt-oss-20b chạy trên máy GPU nội bộ, nên dữ liệu không gửi ra ngoài. Với context nhận từ retrieval, model có tối đa 5 lượt để tìm lại bằng từ khác, đọc cả một bảng, lọc dòng theo điều kiện số, hoặc trả lời. Câu trả lời gồm nội dung, các ô trích dẫn (vị trí và giá trị) và phép tính nếu có.

Sau đó code đối chiếu câu trả lời với DB. Code không sửa số, chỉ gắn flag “Cần kiểm tra” khi:

- ô trích dẫn không có trong context, hoặc giá trị trích khác giá trị trong ô;
- câu trả lời có số không thuộc ô nào đã trích;
- ô nguồn có flag của parser (gạch ngang, bị ẩn, công thức không lưu kết quả);
- model chỉ trả lời khi bị buộc ở lượt cuối.

**Tài nguyên:** gpt-oss-20b (vLLM) trên máy GPU nội bộ; bge-m3, bge-reranker-v2-m3, OvisOCR3 trên LocalAI; SQLite; RAGAS 0.4. Retrieval khoảng 0,7 giây mỗi lượt.
