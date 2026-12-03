# D8: tiêu chí chấm so sánh Excel / PDF / scan (viết trước khi chạy bộ chưa mở, 2026-12-02)

## Ba luồng (giữ nguyên, không chỉnh cho D8)
- **Excel**: luồng D3–D5 chạy chung (`ingest/relations.py --all`): python-calamine (giá trị), openpyxl (công thức, ô gộp, định dạng, ẩn, vùng in), ks-xlsx-parser (ranh giới khối), LibreOffice (tính lại).
- **PDF có lớp chữ**: luồng D6, Camelot (auto) + pdfplumber, giữ toạ độ, cờ hai nguồn, đầu ra dạng bảng có tên cột. Không dùng file Excel để đối soát (D8 đo cái PDF tự mang).
- **Scan**: luồng D7, OvisOCR3 đặt vào chỗ đọc ảnh trong code RAG của LocalAI (`HY_SWAP=ovis`, prompt `document_markdown`, temperature 0), trên máy này (RTX 4060 Ti 16 GB, cạnh `localai-vllm`). Server: vLLM v0.32.0, `--gpu-memory-utilization 0.3 --max-num-seqs 2 --max-model-len 32768`, min/max pixels 200704 / 8294400 (`bench/d8_ocr_holdout.sh`). Không chạy HunyuanOCR (người dùng 2026-12-02).
- Đầu ra OCR (markdown / HTML) được đổi sang cùng dạng bảng như hai luồng kia (`ingest/scan_store.py`, cùng code tạo khối / tiêu đề / loại dòng như Excel và PDF). Đây là bước đổi dạng, không sửa chữ hay số. Markdown không có ô gộp: chữ lặp liền nhau trong một dòng (không phải số) được coi là một ô trải nhiều cột, như bộ chấm D7; ô gộp theo chiều dọc không thấy được trong markdown và không đoán.
- File `.xls` được LibreOffice lưu lại thành `.xlsx` trước khi đọc (bước chuẩn bị file).
- PDF và scan ghi thêm lưới ô của từng bảng như đã đọc (`grids`: chữ từng ô, kể cả ô tiêu đề, và vùng gộp) để bộ chấm so cấu trúc; không đổi cách đọc.
- Code: `bench/run_d8.py` (chạy, đo thời gian `/usr/bin/time`, VRAM `nvidia-smi`), `bench/d8_arms.py`, `bench/eval_d8.py` (chấm, các hàm dùng chung cho bộ chính).

## Bộ đo
- **Bộ chính**: `data/holdout_excel` (agent khác tạo, xlsx và PDF chưa mở; scan đã dùng 26 trang cho D7). Đo **30 trang** của `bench/d8_holdout_pages.txt` (`bench/d8_pick_pages.py`, hạt giống 20261202): chỉ trang D7 chưa đọc, tối đa 3 trang / file, 15 trang nhóm C/D, 15 trang nhóm A/B; chọn theo tên file và số trang. Cả ba luồng chấm trên cùng 30 trang; luồng Excel đọc cả workbook nhưng chỉ chấm ô in trên các trang đó.
- **Bộ dev** (viết code và bộ chấm): bộ ba của `data/excel_fake/pdf/index.json`, 45 trang scan đã chọn cho D7 (`out/d7/picks.json`; đầu ra OvisOCR3 có sẵn). Số chỉ để tham khảo.
- Mỗi luồng chạy **1 lần** trên bộ chính, code khoá ở một commit (ghi vào `out/d8h/lock.txt`). Agent khác chấm, đọc `data/_answer_key/excel_holdout/`.
- Trang của sheet rộng hơn khổ giấy (một dòng Excel in sang hai trang, `bench.eval_d6_tools.cut_by_columns`) không bị bỏ: chấm và báo thành dòng riêng; số trang ghi ra.

## Đáp án dùng để chấm
Mỗi trang: các ô in trên trang (`present` của `<tên>.pdf.json`, theo `pages`), kèm đáp án xlsx (`tables`, `regions`, `relations`, `sheets[].merged`) và phần vắng mặt (`absent_in_pdf`, `verification`). Agent chấm chuyển đáp án bộ chính về dạng này; trường nào thiếu thì ghi chỉ số nào không chấm được, và suy nhóm lỗi 1 từ đáp án xlsx theo mục "Phân loại lỗi".

Chuẩn hoá: NFKC, bỏ khoảng trắng (như D6, D7), trừ chỉ số ký tự đặc biệt.

## Sáu tiêu chí

| # | Tiêu chí | Chỉ số (mỗi luồng) |
|---|---|---|
| 1 | Chất lượng chữ | (a) ô chữ đọc đủ; (b) **ký tự đặc biệt**: ô có ký tự ngoài chữ Nhật thường / chữ Latin / chữ số ASCII (▲, ¥, ㎡, ①, ※, chữ toàn góc, dấu câu Nhật…) giữ đúng **không qua NFKC**; (c) lỗi ký tự theo loại của D7 (chữ Trung giản thể, nhầm chữ Hán, nhầm ký tự khác, đọc một phần, không đọc ra) |
| 2 | Số tài chính | Ô số thuộc quan hệ tính tiền trong đáp án `relations`: thành phần và kết quả của phép nhân (số lượng × đơn giá = thành tiền) và của phép cộng (dòng → tiểu kế → tổng, thuế). Đúng / sai giá trị / sai dấu / thiếu; giá trị so bằng `Decimal`. Kèm số dòng qua phép kiểm `ingest/page_checks` trên bảng của luồng |
| 3 | Cấu trúc bảng | Theo D6: bảng tìm thấy (≥ 90 % ô khớp trong một bảng), tách, gộp, mất; ô đúng hàng, đúng cột |
| 4 | Quan hệ vùng | (a) **tiêu đề → cột**: ô dữ liệu của bảng khớp nằm dưới đúng tiêu đề cột của đáp án (tiêu đề nhiều cấp nối bằng "/"); (b) **ô gộp**: vùng gộp có chữ trên trang được giữ thành một ô cùng số cột / hàng trải (HTML colspan / rowspan, Camelot span, openpyxl merged); (c) **vùng dữ liệu**: `regions` (khối đầu, tổng, ghi chú) và `tables` không bị gộp vào nhau, ô tổng không bị coi là dòng dữ liệu |
| 5 | Công thức | Ô công thức in trên trang. (a) biểu thức: Excel đọc ra đúng chuỗi công thức; PDF / scan không có (nhóm 1). (b) **quan hệ còn kiểm lại được từ số in**: quan hệ của đáp án mà kết quả và mọi thành phần đều in trên cùng trang và là phép nhân / cộng; với PDF / scan tính thêm số quan hệ luồng thật sự kiểm được (mọi số đọc đúng và nằm cùng bảng). (c) giá trị tính lại đúng (Excel: số LibreOffice tính lại; PDF / scan: số in) |
| 6 | Hiệu năng | Giây / trang và giây / file theo luồng; RAM đỉnh của tiến trình; VRAM GPU đỉnh khi OCR (nvidia-smi lấy mẫu 0,5 s, trừ mức nền trước khi chạy, ghi cả mức vLLM giữ sẵn); CPU hay GPU |

## Phân loại lỗi (bắt buộc, mỗi lỗi đúng một nhóm)
Một lỗi = một mục đáp án (ô, bảng, vùng gộp, quan hệ) mà luồng không cho đúng.

**Nhóm 1: định dạng nguồn không lưu thông tin này.** Chỉ lấy theo đáp án, không phán đoán:
- PDF và scan: mục trong `absent_in_pdf` (công thức, sheet / dòng / cột ẩn, ngoài vùng in, comment, data validation, đích hyperlink, tên vùng, tên sheet, ảnh trong ô, LibreOffice để trống, giá trị bị ô gộp che); phần chữ không in của ô bị cắt (`truncated`, chỉ `visible_text` là có); ô in thành `###`.
- PDF: chữ chỉ có trong ảnh (`printed_as_image`): lớp chữ không có.
- Scan: phần ô gộp nằm ngoài trang (`split_by_page_break`).
- Excel: chữ nằm trong ảnh dán vào workbook (Excel lưu ảnh, không lưu chữ).
- Nếu đáp án bộ chính thiếu `absent_in_pdf`, agent chấm suy từ đáp án xlsx: ô có công thức → `formula`; ô trên sheet / dòng / cột ẩn; ô ngoài `print_area`.

**Nhóm 2: lỗi của công cụ.** Mọi sai lệch còn lại, kể cả lỗi OCR do ảnh mờ / nhiễu (chữ vẫn có trên ảnh). Ghi thêm luồng gây lỗi: lỗi có ở PDF mà không có ở Excel là lỗi của bước PDF; có ở scan mà không có ở PDF là lỗi của bước OCR.

## Không làm
- Không đổi chỉ số, ngưỡng, chuẩn hoá hay luật phân nhóm sau khi chạy bộ chính.
- Không sửa luồng đọc của D2–D7 trong lúc làm D8; chỉ sửa bộ chấm / bộ đổi dạng khi làm trên bộ dev, và ghi lại dưới đây.

## Cách chấm cụ thể (`bench/eval_d8.py`)
- Luồng Excel chấm theo địa chỉ ô; PDF / scan theo luật D6: ô đáp án có chữ duy nhất trên trang và bằng đúng một ô bảng của luồng thì khớp với ô đó.
- Số tiền: kết quả và mọi thành phần của công thức số học trên trang (chỉ tham chiếu ô, hằng số, SUM, + − × ÷). Excel: giá trị (hoặc giá trị LibreOffice tính lại) bằng giá trị lưu. PDF / scan: giá trị in ra (Decimal) có trong một dòng của luồng chứa ô khác đã khớp của cùng dòng Excel và cùng bảng đáp án; không có dòng như vậy thì số ≥ 3 chữ số tìm trên cả trang, số ngắn hơn ghi "không đặt được" và không tính.
- Dòng tổng: dòng có công thức cộng các ô phía trên cùng cột; luồng nhận ra khi dòng đó có loại `total`.
- Ô gộp được tính khi nó gom cột (một dòng khác của bảng có ô ở ≥ 2 cột của nó) hoặc gom dòng; PDF / scan đạt khi ô của luồng trải đủ các cột / dòng chứa các ô đó; không đủ ô khớp để biết thì ghi "không chấm được".
- Bảng: luật D6 (≥ 90 % ô khớp trong một bảng; tách; gộp), Excel dùng khối ks-xlsx-parser.
- Mỗi lỗi ghi `arm`, tiêu chí, loại lỗi, nhóm 1 / 2.

## Sửa bộ chấm khi làm trên bộ dev (45 trang D7)
1. Số tiền: neo theo dòng Excel lấy nhầm dòng của bảng bên cạnh (hai bảng đặt cạnh nhau dùng chung số dòng Excel). Nay chỉ neo bằng ô cùng dòng Excel **và** cùng bảng đáp án, và chấp nhận mọi dòng của luồng chứa một ô neo.
2. Dòng tổng: mọi ô có công thức cộng bị coi là dòng tổng, kể cả tổng theo hàng ngang. Nay chỉ tính phép cộng các ô phía trên cùng cột.
3. Công thức mảng: đáp án ghi `{=...}`, luồng ghi `=...`; nay bỏ dấu ngoặc nhọn ở cả hai bên trước khi so.
4. Phạm vi tham chiếu không phải vùng ô thường (tên vùng, tham chiếu bảng có cấu trúc, cả cột) làm bộ chấm dừng; nay coi là không có ô.

## Chạy và chấm bộ chính (2026-12-02)
- Chạy 1 lần, code khoá theo sha256 + git tree trong `out/d8h/lock.txt` (chưa commit vì người dùng chưa yêu cầu). 30/30 trang, không luồng nào lỗi, OCR không cắt trang nào.
- Agent chấm riêng viết `out/d8h/score_holdout.py`, dùng nguyên các hàm của `bench/eval_d8.py`. Ba quyết định của agent chấm khi đổi đáp án bộ chính về dạng dev (ghi lại, không đổi chỉ số):
  1. `find_text` đặt chữ ngắn ("1", "犬") lên mọi trang có nó (B4 143 trang ra ~15.600 ô / trang). Ô có nhiều trang được thu về khoảng trang của sheet, rồi về trang của chính dòng đó (hoặc trang chung của dòng gần nhất phía trên và dưới).
  2. 68 ngày tìm lại ở dạng có số 0 đứng trước, như ghi chú của đáp án về cách LibreOffice in ngày.
  3. `header_rows` của bộ chính là danh sách số dòng, đổi thành số đếm; 2 bảng của A4 có dòng tiêu đề bảng nằm trên dòng tiêu đề cột nên vùng bảng bắt đầu từ dòng tiêu đề cột.
- Không chấm được: số tiền trên 6 trang chính (không có ô tiền), ô gộp ở PDF / scan (3 vùng, không đủ ô khớp), chữ trong ảnh (`score_page` đọc `text`, mục ảnh của đáp án dùng `content`; dev cũng không chấm).
- 24/30 trang thuộc sheet rộng hơn khổ giấy; báo cáo gộp số của 30 trang, `scores.json` giữ hai nhóm riêng.
- Rà soát sau khi chấm (không đổi số): 54 lỗi "no_header" của cả PDF và scan nằm ở B1 p4, trang nối của sheet rộng không in lại dòng tiêu đề (tiêu đề chỉ ở trang 3). Theo luật đặt trước chúng là nhóm 2; về bản chất trang không chứa thông tin này. Báo cáo nêu rõ nguyên nhân bên cạnh con số. 3/5 bảng PDF không ra (D3 p5, D5 p3, D5 p4) là bảng không khung trông như danh sách chữ, scan cũng không ra.

## Bộ bổ sung (viết trước khi chạy, 2026-12-02)
- Lý do: 30 trang đầu chỉ có 3 vùng gộp (không chấm được ở PDF / scan) và 4 dòng tổng, nên tiêu chí ô gộp và vùng dữ liệu gần như chưa đo.
- Trang: `bench/d8_holdout_pages_more.txt` (`bench/d8_pick_pages_more.py`, hạt giống 20261203): mọi trang chưa đọc ở D7 và D8 của nhóm A, C, D, tối đa 3 trang / file → 11 trang của 6 file. Chọn theo tên file và số trang.
- Trùng với D9 (ghi sau khi chạy): 10/11 trang của bộ này (trừ C5 p6) đã được ghép vào bộ đo phân loại D9 và chạy phân loại trước lần chạy này; nhóm phát triển và agent gán nhãn D9 đã xem ảnh của một phần trong số đó (A1 p3, A2 p1, A3 p1, A3 p7, A4 p2, A4 p3, D2 p3, C5 p9). Code D8 khoá từ trước D9 (`e6a9915`) và không ai sửa theo các trang này, nên số vẫn là số đo trên trang chưa dùng để sửa code D8; chỉ có các trang không còn là "chưa ai mở".
- Code: đúng cây đã khoá `e6a991582863317f1bc33d475e6c7f60bf6bf9d5` trong `out/d8h/lock.txt` (xuất ra thư mục tạm, vì `ingest/pdf_store.py` / `pdf_pages.py` đã đổi cho D9 sau lần chạy đầu), chỉ thay danh sách trang. Chạy 1 lần. Đầu ra `out/d8/holdout_more/`.
- Chấm: agent khác, dùng `out/d8h/score_holdout.py` với cùng cách đổi đáp án và cùng hàm của `bench/eval_d8.py`; báo riêng bộ bổ sung và gộp với 30 trang đầu. Không đổi chỉ số hay luật phân nhóm.
- Chạy 2026-12-02: OCR 11/11 trang (GPU giữ 3.878 MB, đỉnh +4.443 MB, 91,5 s), PDF 6/6. Luồng Excel lần đầu lỗi ở cả 6 file vì thư mục tạm thiếu `out/xlsx_tools_pkgs` (calamine, ks-xlsx-parser, LibreOffice không nằm trong git); đã nối thư mục đó vào và chạy lại riêng luồng Excel (tất định, không đổi code), OCR không chạy lại. Log: `out/d8/holdout_more/run.log`, `run_excel_retry.log`.

## Sửa bộ chấm (2026-12-02, sau khi chạy bộ bổ sung)
- Lỗi: bước đổi đáp án sang từng trang (`out/d8h/score_holdout.py`, `find_text`) đặt một ô lên trang khi chữ của ô là **chuỗi con** của chữ trang (đã bỏ khoảng trắng). "1", "2" khớp chữ số trong số khác; "12,000" khớp trong "112,000", "8,000" trong "18,000". Ở sheet rộng, ô số lượng / đơn giá / số ngày (in ở trang trái) bị gán cả sang trang phải, và dòng thành tiền bị chấm "wrong". Chiều ngược lại: "0", "1" của trang khác cũng làm ô bị gán nhầm. Đây là lỗi thiết kế của bộ chấm, không phải của luồng đọc.
- Luật mới (v2, chỉ đổi bước gán trang): ô có trên trang khi chữ của ô xuất hiện ở đó **thành một token trọn vẹn**, tìm trên lớp chữ PDF gốc như cũ (3 chế độ pdftotext, NFKC):
  - chữ bắt đầu (kết thúc) bằng chữ số thì ký tự liền trước (liền sau) trên trang không được là chữ số, "," hay ".";
  - khoảng trắng chen giữa chữ của ô vẫn được chấp nhận (xuống dòng), trừ giữa hai ký tự số / "," / "." liền nhau trong chính ô: "1 28,000" trên trang là hai token 1 và 28,000, không phải "128,000";
  - chữ không bắt đầu / kết thúc bằng chữ số giữ luật cũ. Đã thử luật "không dính chữ cùng loại" cho chữ ngắn ≤ 2 ký tự: với chữ Latin không đổi trang nào; với chữ Nhật thì loại cả ô đúng (tiếng Nhật không có khoảng trắng giữa từ), nên không dùng.
  - Các bước còn lại giữ nguyên: thu ô nhiều trang về khoảng trang của sheet rồi về trang của chính dòng, ngày có số 0, `visible_part`, `shown_as_hashes`, và toàn bộ hàm chấm của `bench/eval_d8.py`.
- Không chạy lại luồng đọc nào; đầu ra trong `out/d8/holdout/` và `out/d8/holdout_more/` giữ nguyên, chỉ chấm lại. Bản cũ giữ ở `scores_v1.json`, `holdout_all_summary_v1.json`, `answer_conversion*_v1.json`, `score_holdout_v1.py`; stdout mới ở `out/d8h/score_v2_stdout.txt`, `score_more_v2_stdout.txt`, `score_all_v2_stdout.txt`.
- Số mục của đáp án, cũ → mới:
  - cặp ô–trang trên các trang được chấm: 30 trang 1.904 → 1.889 (10 trang đổi), 11 trang 275 → 255 (4 trang đổi);
  - số tiền (Excel / PDF / scan): 30 trang 43 / 30 / 30 → 36 / 33 / 33; 11 trang 52 / 50 / 50 → 36 / 35 / 35. PDF / scan có mẫu số tăng ở 30 trang vì C5 tr.10 hết "không đặt được" (10 → 0);
  - ô công thức: 149 → 146 và 43 → 37; ô dưới tiêu đề: 703 → 701 và 124 → 120; bảng: 29 → 30 (thêm cột số thứ tự 1–6 của D3 tr.4, sheet rộng in cột chữ sang tr.5; PDF và scan không ra bảng này) và 11 → 11; dòng tổng 4 và 6 không đổi.
- Còn lại, luật token không tách được: C5 sheet No.004 có số lượng × số ngày = 1 nên đơn giá (cột C, in tr.9) và thành tiền (cột E, in tr.10) là cùng một số, cùng dòng Excel. 8 ô C10–C13, E10–E13 vẫn được gán cả tr.9 và tr.10, và 8 mục số tiền này (4 ở mỗi trang) đạt do trùng số. Ô "1" (D3 注意事項!A3) in ở tr.4 nhưng bị thu về tr.5 theo luật thu ô nhiều trang về trang của dòng (có từ trước, không đổi).

## Sửa bộ chấm (2026-12-02, sau khi chạy bộ bổ sung)
- **Lỗi**: bước đổi đáp án sang từng trang (`find_text` trong `out/d8h/score_holdout.py`) đặt một ô lên trang khi chữ của ô là **chuỗi con** của chữ trang (đã bỏ khoảng trắng). "1", "2" khớp chữ số nằm trong số khác; "12,000" khớp trong "112,000", "8,000" trong "18,000". Ở sheet rộng, ô số lượng / đơn giá / số ngày (in ở trang trái) bị gán cả sang trang phải và chấm "wrong" (C5 p6, p12); chiều ngược lại, số tiền in ở trang phải bị gán sang trang trái và đạt do trùng số. Đây là lỗi thiết kế của bộ chấm, không phải của luồng đọc.
- **Luật mới (khớp nguyên token)**, vẫn dùng lớp chữ PDF gốc, 3 chế độ pdftotext, chuẩn hoá NFKC như cũ; chuỗi con vẫn là điều kiện lọc trước:
  1. Chữ bắt đầu (kết thúc) bằng chữ số thì trên trang không được đứng sau (trước) một chữ số, dấu phẩy hoặc dấu chấm.
  2. Khoảng trắng trên trang nằm giữa chữ của ô vẫn được chấp nhận (xuống dòng), trừ giữa hai ký tự số / phẩy / chấm liền nhau trong chữ của ô: "1 28,000" trên trang là hai token, không phải "128,000".
  3. Chữ bắt đầu (kết thúc) bằng chữ Hán, kana hoặc chữ Latin thì không được dính vào chữ cùng hệ chữ ("条文" không tính là có trên trang chỉ có "規程条文"; "頻度" không tính trên trang chỉ có "消毒頻度表"). Nếu luật này loại hết mọi trang thì giữ trang như cũ, nên trạng thái tìm thấy của ô chữ không đổi (2 ô dùng đường lùi này, D1 p1: tên dịch vụ in liền chữ của ô bên cạnh; trang không đổi). Chữ nhiều dòng chỉ áp luật 1–2.
  - Không thêm ngưỡng hay chỉ số mới. Bước thu hẹp trang của ô nhiều trang (khoảng trang của sheet, trang của dòng) giữ nguyên; ô vẫn còn nhiều trang được chấm như trước.
- **Không chạy lại luồng đọc**: đầu ra Excel / PDF / scan trong `out/d8/holdout/` và `out/d8/holdout_more/` giữ nguyên; chỉ chạy lại bước đổi đáp án và bước chấm, cùng các hàm của `bench/eval_d8.py`. Bản cũ lưu ở `scores_v1.json`, `holdout_all_summary_v1.json`, `answer_conversion*_v1.json`, `score_holdout_v1.py`; stdout mới ở `out/d8h/score_v2_stdout.txt`, `score_more_v2_stdout.txt`, `score_all_v2_stdout.txt`.
- **Số mục của đáp án trên các trang chấm (cũ → mới)**:
  - Cặp (ô, trang): bộ 30 trang 1.904 → 1.887 (33 ô đổi trang, ô còn nhiều trang 153 → 106); bộ 11 trang 275 → 254 (23 ô đổi trang, 69 → 44).
  - 41 trang: số tiền 95 → 72 mục; chữ 1.169 → 1.166; ô dưới tiêu đề 827 → 820; bảng 40 → 41 (D3 p4: 2 ô đánh số trước bị gán sang p5 nay về p4, đủ ô để thành bảng; PDF và scan không ra bảng này); ô gộp Excel 7 → 8 (A3 p3); công thức 192 → 183; dòng tổng 10 → 10.
- **Còn lại, không sửa được bằng luật token**: C5 No.004 (p9 / p10), số lượng × số ngày = 1 nên đơn giá (cột C, in ở p9) và thành tiền (cột E, in ở p10) có cùng chữ ("900", "8,000", "15,000", "6,000"). Cả 8 ô vẫn gán cho cả p9 và p10; bước thu hẹp không có ô neo một trang ở các dòng này. Trên p9, 4 mục số tiền E10–E13 vẫn được tính và đạt do trùng số; trên p10 (bộ 30 trang) cũng vậy với C10–C13.
