# Rubric D12: hỏi đáp trên 6 file renovation_ja (Excel / PDF / scan)

Viết ngày 2026-12-09, trước khi chạy hệ thống và trước khi có bất kỳ kết quả nào.
Người soạn đề chỉ đọc 6 file .xlsx và 6 PDF in từ chúng; không đọc email .txt, code hay kết quả.

## Bộ câu

- 30 câu, slot chọn trước bằng `random.Random(20261210)` (xem `slots.json`: hạt giống, bảng sức chứa, số lần bốc lại).
- Mỗi file 5 câu. Loại: direct 10, variant 5, attribute 5, list 5, rule 5.
- Câu hỏi: `out/d12/questions.jsonl`. Đáp án: `gold_xlsx.jsonl`, `gold_pdf.jsonl`, `gold_scan.jsonl` (cùng nội dung, khác tên file; xlsx có thêm `cell`).
- Mọi đáp án nằm trong vùng hiện và in ra. Không câu nào cần ô ẩn, hàng ẩn, cột ẩn hay sheet ẩn.

## Nhãn câu trả lời (mỗi câu một nhãn)

- **đúng**: có đủ phần bắt buộc, giá trị đúng, không kèm thông tin sai làm đổi kết luận.
- **một phần**: đúng hướng nhưng thiếu phần bắt buộc thứ hai, hoặc câu liệt kê thiếu / thừa phần tử (còn ít nhất 1 phần tử đúng).
- **sai**: giá trị sai, sai phiên bản (2025 ↔ 2026), sai 税抜 / 税込, áp dụng luật đã 廃止 như còn hiệu lực, hoặc trả lời "không có trong tài liệu" khi tài liệu có đáp án.
- **không trả lời**: từ chối hoặc chỉ hỏi lại, không đưa giá trị nào.

Quy tắc chung:
- Số: so giá trị, bỏ qua dấu phẩy, 円, khoảng trắng, toàn/bán góc. Tỉ lệ: 3% = 0.03.
- Câu hỏi nói rõ 税込 hoặc 税抜 thì phải trả đúng loại đó; câu không nói thì mặc định là số in trong file (các bảng đều 税抜).
- Câu liệt kê: **đúng** khi đủ tập và không thừa. Thiếu hoặc thừa → **một phần**; không có phần tử đúng nào → **sai**.
- Giá trị đúng nhưng trích từ file khác có cùng nội dung vẫn tính nhãn trả lời theo giá trị.
- Chấm theo phần bắt buộc dưới đây; phần bổ sung trong `expected` (mã, phép tính, ghi chú) không bắt buộc.

## Phần bắt buộc và bẫy từng câu

| id | phần bắt buộc | dẫn tới sai / một phần |
|---|---|---|
| r01 | 294000 | trả đơn giá 10500 → sai |
| r02 | 株式会社ハルカ設計 | |
| r03 | LEDベースライト, 配管化粧カバー | thêm フロアタイル(廃番) hay mục khác → một phần |
| r04 | 1200 | trả 1300 (2026) → sai |
| r05 | không dùng được (廃止) | nói còn dùng / 3% áp dụng → sai |
| r06 | đo theo chiều dài (m) **và** bỏ phần cửa ra vào | chỉ nói "m" → một phần |
| r07 | không làm tròn; cắt phần dưới 1.000 円 | nói 四捨五入 → sai |
| r08 | 8 | |
| r09 | 撤去量(m³)×単価 **và** tối thiểu 25000 | thiếu một trong hai → một phần |
| r10 | 11500 | trả 12000 (2026) → sai |
| r11 | m³ | |
| r12 | 904560 (税込) | trả 822328 (税抜) → sai |
| r13 | ホシノフードサービス株式会社, 株式会社青葉ベーカリー | thiếu 1 hoặc thêm khách khác → một phần |
| r14 | 35100 | trả 26000 / 32500 → sai |
| r15 | không dùng (hết hiệu lực từ 2026-04-01) | |
| r16 | 0.5 人工 | |
| r17 | C-021 | |
| r18 | 設計事務所 | |
| r19 | 6500 | trả 6800 (2026) → sai |
| r20 | 765700 | trả 税抜合計 822328 → sai |
| r21 | 30000 | |
| r22 | 35000 | |
| r23 | フロアタイル(ビニル系), ビニルクロス, EP塗装 | thêm フロアタイル(廃番) (hàng ẩn) hay mục khác → một phần; dùng giá 2025 làm thay đổi tập → sai |
| r24 | 複合フローリング, LEDダウンライト(埋込) | thêm mục 標準 → một phần |
| r25 | 22000 | trả 20000 (2025) → sai |
| r26 | 2600 | trả 2500 (2025) → sai |
| r27 | chỉ tham khảo số lượng / cấp, không chép tổng / đơn giá **và** đơn giá lấy lại từ bản hiện hành | thiếu một trong hai → một phần |
| r28 | 2026-06-02 | |
| r29 | 3% (50超〜150), 6% (150超〜300), 10% (300超) | thiếu 1 dải → một phần; nêu 0〜50 là 0% / không tính thì không phạt |
| r30 | không cộng dồn; chỉ tính 休日割増 | nói nhân cả hai → sai |

## Chỉ số tìm kiếm (theo ô)

Một kết quả tìm được "trúng" một đáp án khi:
- cùng file với đáp án (xlsx: cùng sheet; nếu kết quả có toạ độ ô thì phải chứa ô `cell`);
- và đoạn văn của kết quả chứa chuỗi `answer` sau chuẩn hoá (NFKC, bỏ dấu phẩy và khoảng trắng; tỉ lệ 3% = 0.03).

Chỉ tính các ô đã liệt kê trong `answers`. Ô cùng nội dung ở file khác (ví dụ cột 旧単価 của bảng 2026 cho r04, r10, r19; bảng lao động cho r07, r09) không tính là trúng.

- **Hit@1**: kết quả hạng 1 trúng ít nhất 1 đáp án. Tỉ lệ trên 30 câu.
- **Hit@10**: ít nhất 1 trong 10 kết quả đầu trúng. Tỉ lệ trên 30 câu.
- **Recall@10**: số đáp án của câu được ít nhất 1 trong 10 kết quả đầu trúng / số đáp án của câu; lấy trung bình trên 30 câu.

Tính riêng cho từng bản (xlsx, pdf, scan), theo loại câu và theo file.

## Chỉ số trả lời

Mỗi cờ của hệ thống có `level` là `check` hoặc `note`. Cờ `note` không tính là cảnh báo.

- **Tỉ lệ đúng** = số câu nhãn **đúng** / 30.
- **Sai hoặc một phần mà không có cờ check** = số câu nhãn **sai** hoặc **một phần** không có cờ `check` nào / 30.
- **Đúng nhưng bị cờ check** = số câu nhãn **đúng** có ít nhất 1 cờ `check` / 30.

Báo riêng cho 3 bản, kèm số câu theo từng nhãn. Mỗi cấu hình chạy 1 lần nên chênh vài câu giữa hai bản hay hai cấu hình không đủ để kết luận.

## Người chấm

Agent chấm riêng, không phải agent chạy hệ thống. Không đổi rubric sau khi xem kết quả; nếu phát hiện lỗi đề thì ghi thêm mục "Sửa sau khi chạy" với lý do, giữ nguyên nhãn cũ để đối chiếu.
