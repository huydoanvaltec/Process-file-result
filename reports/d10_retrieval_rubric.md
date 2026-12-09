# D10 tìm kiếm: tiêu chí chấm (viết trước khi có câu hỏi, 2026-12-07)

## Mục đích
Đo tầng tìm kiếm của kho DB + RAG đã nạp từ đầu ra D10 (`out/d10/db/d10.sqlite`, 60 file): hỏi một câu thì kết quả tìm có chỉ tới ô chứa đáp án không. Chưa có agent, chưa có LLM trả lời.

Bộ D10 đã được nhóm phát triển xem khi làm phần lưu, nên đây là số đo trên dữ liệu đã dùng để sửa, dùng để tìm lỗi. Số báo cáo cuối cần một bộ mới.

## Bộ câu hỏi
- 30 câu. Workbook và dạng file của từng câu chọn trước bằng hạt giống 20261207 (`bench/retrieval_eval.py slots` → `out/d10_retrieval/slots.json`): mỗi workbook ít nhất 1 câu; 18 câu Excel, 6 câu PDF, 6 câu scan.
- Một agent khác soạn câu hỏi và đáp án, chỉ đọc file gốc trong `data/holdout_excel/` (xlsx, `pdf/`, `scan/`). Agent này không đọc DB, đầu ra D10, code `store/`, hay `data/_answer_key/`.
- Câu hỏi bằng tiếng Nhật, như nhân viên kinh doanh hỏi. Loại câu (đặt trước, agent gán cho từng câu sao cho khớp nội dung file):
  - `exact`: hỏi bằng đúng tên hoặc mã có trong file (6 câu);
  - `paraphrase`: hỏi bằng từ khác với chữ trong ô đáp án và dòng của nó (6 câu);
  - `deep_row`: đáp án nằm ở hàng sau hàng thứ 20 của một bảng (4 câu);
  - `header_info`: thông tin đầu tài liệu như khách, ngày, số chứng từ, người phụ trách (5 câu);
  - `note`: ghi chú, điều kiện, quy định viết thành câu (4 câu);
  - `list`: câu có 3–6 đáp án, ví dụ mọi mặt hàng thoả một điều kiện trong một tài liệu (5 câu); dùng để đo Recall.
- Đáp án: `file` (tên file đúng dạng của câu), `sheet` (tên sheet với Excel, số trang với PDF và scan), `answer` (chuỗi ngắn nằm trong một ô hoặc một dòng chữ: một số, một ngày, một tên, hoặc một đoạn ngắn đặc trưng của câu ghi chú). Câu `list` ghi `answers`: danh sách các {file, sheet, answer}, đủ mọi đáp án đúng. Nếu cùng một thông tin còn được ghi ở chỗ khác trong cùng file (ví dụ sheet tổng hợp chép lại tổng tiền của từng báo giá), ghi thêm `alt`: danh sách {sheet, answer}; tìm ra một trong các chỗ đó đều tính là đúng. Không chọn đáp án quá chung (số một chữ số, có/không).
- Câu hỏi lưu ở `out/d10_retrieval/questions.jsonl` (chỉ `id`, `q`); đáp án ở `bench/rubrics/d10_retrieval/gold.jsonl`, nhóm phát triển không mở.

## Chạy
- `store.rag.search` với k = 10, chạy 1 lần cho mỗi câu, code khoá theo hash (`out/d10_retrieval/lock.txt`).
- Mỗi kết quả "phủ" các ô nó được dựng từ đó: đoạn RAG phủ các ô và dòng chữ ghi trong `chunk_source` (thẻ bảng chỉ phủ vài hàng đầu nó chép); hàng tìm được phủ mọi ô của hàng đó.

## Đơn vị và mức liên quan
- **Đơn vị kết quả**: thứ `search` trả về, một đoạn RAG hoặc một hàng bảng. Mỗi đơn vị phủ các ô nó được dựng từ đó (mục Chạy).
- **Ô đáp án**: ô hoặc dòng chữ trong DB khớp một đáp án của câu (khớp theo `matches`, đúng nơi theo `same_place`). Một câu có 1 đáp án, riêng loại `list` có nhiều đáp án.
- **Đơn vị liên quan** (nhị phân): đơn vị phủ ít nhất một ô đáp án. Tập liên quan của câu là mọi đơn vị trong kho phủ một ô đáp án: hàng chứa ô đó, và các đoạn RAG có ô đó trong `chunk_source`.

## Chỉ số (chuẩn đo tìm kiếm, nhị phân, trung bình đều trên các câu), tại k = 1, 3, 5, 10
- **Hit rate@k**: tỉ lệ câu có ít nhất một đơn vị liên quan trong top k.
- **Recall@k**: số đáp án của câu có ô được phủ bởi top k, chia cho số đáp án của câu. Với câu 1 đáp án, Recall@k = Hit@k; khác nhau ở câu `list`.
- **Precision@k**: số đơn vị liên quan trong top k, chia cho k. Trần của chỉ số bị giới hạn bởi số đơn vị liên quan trong kho (thường 1–3 với câu 1 đáp án), nên Precision@10 thấp là bình thường; báo kèm số đơn vị liên quan trung bình.
- **MRR@10**: trung bình 1/hạng của đơn vị liên quan đầu tiên (0 nếu không có trong top 10).
- **nDCG@k**: DCG nhị phân (1/log2(hạng+1)) chia cho DCG lý tưởng, với số đơn vị liên quan lý tưởng = min(k, số đơn vị liên quan trong kho).
- Hai cách tính nơi đúng:
  - `strict`: đúng file và sheet/trang của đáp án (số chính);
  - `family`: cùng workbook, dạng nào cũng được (Excel, PDF, scan cùng nội dung).
- **Đáp án có trong DB**: số câu mà mọi đáp án có ô khớp trong DB ở đúng nơi. Câu không có là lỗi tầng đọc; số chính tính trên cả 30 câu, kèm một dòng chỉ tính các câu có đáp án trong DB.
- Khớp đáp án (`bench/retrieval_eval.py matches`): chuẩn hoá NFKC, bỏ khoảng trắng, dấu phẩy, ¥, $; số so bằng `Decimal` (ô chữ thì số phải đứng riêng, không là một phần của số khác); ngày so theo ngày; chữ thì đáp án nằm trong ô.
- Báo theo loại câu và theo dạng file. Không bỏ câu nào.

## Chấm
Agent soạn câu hỏi chấm bằng `bench/retrieval_eval.py score`, rồi xem lại từng câu trượt và từng câu khớp nghi ngờ (khớp nhờ một ô khác có cùng giá trị). Ghi nhận xét vào `out/d10_retrieval/score.md`. Không sửa câu hỏi hay đáp án sau khi đã chạy.
