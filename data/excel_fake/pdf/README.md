# Bộ PDF từ Excel giả (D6, D7, D8, D9)

Sinh bằng `bench/make_excel_fake_pdf.py` từ các workbook trong `data/excel_fake/**` (file `.xlsx` có `<tên>.json` hoặc `<tên>.xlsx.json` đáp án cùng tên). **Dev**: dữ liệu do agent phát triển tạo, cùng nguồn với bộ Excel giả (xem `data/_usage.md`). Chạy lại toàn bộ (thư mục `pdf/` được tạo lại từ đầu):

```
.venv/bin/python -m bench.make_excel_fake_pdf data/excel_fake
```

Lần chạy này: 56 workbook, 11 bỏ qua, 56 PDF native (190 trang), 168 PDF quét giả lập, 15 PDF D9 (64 trang).

## D6 – PDF native

- Xuất bằng LibreOffice (`calc_pdf_Export`), hồ sơ riêng mỗi lần chạy, ngôn ngữ hệ thống ja-JP, **luôn tính lại công thức** khi mở (giống `--check` của `make_excel_fake.py`). Vùng in được tôn trọng; sheet / dòng / cột ẩn không in; comment không in; không có header/footer.
- Khổ giấy: file có vùng in (xlsxwriter ghi `fitToPage` nhưng không ghi khổ giấy) ra Letter theo chuẩn OOXML; file khác ra A4. Ghi trong `page_sizes`.
- `<tên>.pdf.json`:
  - `present[]`: chữ phải có trong lớp chữ của PDF (`sheet`, `addr`, `text`, `source` = cell / textbox, `content` = table / text / other theo `tables[]` và `regions[]` của đáp án Excel). Ngày định dạng 58: `text` là chữ LibreOffice in (tháng/ngày có số 0), `excel_display` là chữ Excel hiển thị.
  - Chữ của ô lấy từ chính LibreOffice (xuất CSV "như hiển thị" cùng cấu hình, tính lại công thức). Chỗ khác Excel thì `text` là chữ trong PDF, `excel_display` là chữ Excel hiển thị, `note` ghi lý do: định dạng ngày 58 (số 0 ở tháng/ngày), định dạng LibreOffice không hỗ trợ (vd. `[$-ja-JP-x-gannen]` in ra số seri), hàm không hỗ trợ (LAMBDA → Err:509), pivot do LibreOffice dựng lại ("Total Result" thay cho 総計), ảnh trong ô (in #VALUE!), và công thức TODAY/NOW (`volatile`: PDF in giá trị lúc xuất, `built_at`).
  - Ngoài ô: text box, chữ trong shape, tiêu đề biểu đồ (`chart_title`; nhãn trục / dữ liệu của biểu đồ cũng có trong lớp chữ nhưng không liệt kê), chữ cố định của header/footer (`header` / `footer`; số trang &P/&N có in).
  - `printed_as_image[]`: ảnh trong workbook có in ra, nhưng chữ của ảnh chỉ là điểm ảnh, không có trong lớp chữ (cần OCR / VLM).
  - `absent_in_pdf{lý do: [...]}`: thứ có trong workbook nhưng không có trong PDF. Dùng cho D8 để tách "định dạng không có thông tin này" với "đọc sai". Lý do:
    - `formula`: chuỗi công thức (PDF chỉ có kết quả)
    - `hidden_sheet`: nằm trên sheet ẩn (không in)
    - `hidden_row_col`: nằm trên dòng / cột ẩn (không in)
    - `outside_print_area`: nằm ngoài vùng in
    - `comment`: comment (mặc định không in)
    - `validation`: danh sách data validation (không in; giá trị đang chọn thì có trong ô)
    - `hyperlink_target`: đích của hyperlink (chỉ chữ hiển thị được in)
    - `named_range`: tên named range (không in)
    - `sheet_name`: tên sheet (không in, trừ khi header/footer có &A)
    - `cell_image_not_rendered`: ảnh nằm trong ô (IMAGE / Place in cell): LibreOffice không vẽ, Excel thì in
    - `libreoffice_blank`: Excel hiển thị chữ nhưng LibreOffice để trống ô
    - `covered_by_merge`: giá trị lưu trong vùng gộp nhưng không ở ô trái-trên: Excel không hiển thị, không in
    - Mỗi mục có `checkable`: chữ quá ngắn (< 2 ký tự) hoặc trùng với một chữ có in thì không kiểm được vắng mặt.
  - `verification`: kết quả kiểm bằng pdftotext (3 chế độ raw / mặc định / layout, bỏ khoảng trắng, NFKC). `found` = exact (liền một chuỗi trên 1 trang), lines (chữ xuống dòng trong ô: từng dòng có trên cùng trang), split_pages (bị cắt qua 2 trang), truncated (chỉ in một phần chữ vì ô hẹp, `visible_text`), shown_as_hashes (số / ngày rộng hơn cột nên in '###' – Excel cũng vậy; chỉ nhận khi số chuỗi ### trong PDF bằng số ô số không tìm thấy), missing. `pages` là trang đo được. `split_by_page_break`: ô gộp vắt qua ranh giới trang – lớp chữ có đủ chuỗi ở trang đầu nhưng hình in chỉ hiện phần trong trang, nên bản quét có thể thiếu chữ. `unexplained_text`: chữ trong PDF không khớp chữ nào phải có.
- Những trường hợp truncated / shown_as_hashes / split_by_page_break là **PDF thật sự in thiếu**, không phải lỗi đọc: khi chấm D8 phải tính theo `visible_text`, coi ô ### là không có giá trị.

## D7 – PDF quét **giả lập**

Đây là bản quét **mô phỏng** bằng xử lý ảnh, không phải in rồi quét thật. Mỗi trang PDF native được render bằng pdftoppm rồi làm xấu theo 3 mức; PDF chỉ có ảnh (không lớp chữ). Tham số cố định trước khi chạy, không chỉnh theo kết quả đọc. Hạt giống: `[SEED, crc32("<thư mục con>/<tên>"), mức]`, các giá trị bốc ngẫu nhiên (góc nghiêng, dịch, hướng ánh sáng, vị trí nếp gấp) ghi theo từng trang trong `<tên>.scan_<mức>.pdf.json` → `scan.pages`.

| Mức | dpi | Màu | Nghiêng (°) | Mờ (Gauss) | Nhiễu σ | Tương phản | Ánh sáng không đều | Nếp gấp | JPEG q |
|---|---|---|---|---|---|---|---|---|---|
| light | 300 | xám | 0.1–0.5 | 0.3 | 3.0 | 0.95 | 0.0 | 0.0 | 85 |
| medium | 200 | RGB ngả vàng | 0.8–1.2 | 0.8 | 8.0 | 0.85 | 0.08 | 0.0 | 60 |
| heavy | 200 | RGB ngả vàng | 1.5–2.5 | 1.3 | 14.0 | 0.72 | 0.25 | 0.35 | 35 |

Đáp án của bản quét = đáp án của PDF native (cùng nội dung) + khối `scan`. Mọi chữ trong `present` chỉ còn là điểm ảnh.

### Nên in và quét thật (cần người và máy quét)

- `data/excel_fake/core/C4_空調保守見積書_方眼紙.xlsx` (Semi-structured, mức 4): 方眼紙, 2 bảng cạnh nhau cùng dòng, text box, logo ảnh: lỗi gộp khối dễ lộ nhất khi quét
- `data/excel_fake/core/C3_造園工事見積書.xlsx` (Semi-structured, mức 3): ô gộp, 2 bảng xếp chồng có tiểu kế, số âm (giảm giá): dấu '-' và '¥' dễ mất khi quét
- `data/excel_fake/core/A4_経費精算規程.xlsx` (Knowledge/Text, mức 4): 方眼紙 chữ dày, ảnh sơ đồ, text box: chữ nhỏ và chữ trong ảnh
- `data/excel_fake/core/B4_アパレル在庫表.xlsx` (Structured, mức 4): bảng rộng nhiều cột số, 2 bảng cạnh nhau, ô lỗi #N/A
- `data/excel_fake/core/D4_家具製作見積ルールブック.xlsx` (Mixed, mức 4): 5 loại nội dung trong 1 sheet, ảnh có chữ, text box
- `data/excel_fake/core/B2_顧客リスト.xlsx` (Structured, mức 2): ngày 和暦, số 0 ở đầu, nhiều trang: kiểm OCR số và ngày

Đề nghị: in khổ A4 từ PDF native, quét 200 và 300 dpi, một lần đặt thẳng và một lần hơi nghiêng; đặt cùng tên `<tên>.scan_real_<dpi>.pdf` cạnh các file trong `pdf/`.

## D8 – bộ ba so sánh

`index.json` → `triplets[]`: mỗi workbook có `xlsx` + `xlsx_expected`, `native_pdf` + `native_expected`, `scans{light, medium, heavy}` (`pdf`, `expected`). Một vòng lặp qua `triplets` là đủ để chạy so sánh Excel ↔ PDF native ↔ PDF quét. `skipped[]` liệt kê file không xử lý được và lý do.

## D9 – bộ phân loại PDF (`d9_classify/`)

Mỗi `<tên>.pdf` có `<tên>.labels.json`: `class` (native / scanned / mixed), `content_class` (table_heavy / text_heavy / mixed_content), `edge_cases`, và `page_labels[]` theo từng trang:
- `kind`: native / scanned / scanned_with_text_layer / blank / blank_scanned — **theo cách dựng**.
- `has_text_layer`: **đo** bằng pdftotext (có ký tự khác khoảng trắng); `has_text_layer_construction` là theo cách dựng; hai giá trị phải trùng (lệch thì ghi trong `index.json` → `d9_problems`).
- `image_coverage`: **đo** bằng `pdfimages -list` (diện tích ảnh = điểm ảnh / ppi, chia diện tích trang, tối đa 1).
- `content`: table / text / mixed / other / blank — tính từ chữ của trang PDF native gốc: ký tự của các ô nằm trong bảng (tuyến DB / JSON / Rules) so với văn bản (tuyến RAG, text box); ≥ 2/3 là table hoặc text, còn lại mixed; ngưỡng 2/3 (đa số rõ) đặt trước. Trang quét lấy nhãn của trang native gốc.
- `rotation`: góc nội dung hiển thị bị xoay (theo chiều kim đồng hồ); `rotate_attr` là /Rotate của trang (theo cách dựng), `rotate_attr_measured` đo bằng pdfinfo.
- Trường hợp biên: trang native có ảnh lớn (`native_big_image`), trang quét có lớp chữ ẩn (`sandwich`: ảnh quét phủ lên trang native, lớp chữ là chữ gốc nên đúng 100% — lớp OCR thật sẽ có lỗi), trang native /Rotate 90 (`native_rot90`), ảnh quét giấy đặt ngang (`scan_sideways`), trang trống (`blank`) và ảnh quét giấy trắng (`blank_scan`).

| File | Trang | Class | Content | Trường hợp biên |
|---|---|---|---|---|
| `d9_01_native_table.pdf` | 4 | native | table_heavy | – |
| `d9_02_native_text.pdf` | 6 | native | text_heavy | – |
| `d9_03_native_mixed_content.pdf` | 4 | native | mixed_content | – |
| `d9_04_native_quotes.pdf` | 3 | native | table_heavy | – |
| `d9_05_scan_table_light.pdf` | 5 | scanned | table_heavy | – |
| `d9_06_scan_text_medium.pdf` | 7 | scanned | text_heavy | – |
| `d9_07_scan_quotes_heavy.pdf` | 3 | scanned | table_heavy | – |
| `d9_08_scan_mixed_medium.pdf` | 4 | scanned | table_heavy | – |
| `d9_09_mixed_native_scan.pdf` | 3 | mixed | table_heavy | – |
| `d9_10_mixed_native_scan.pdf` | 5 | mixed | text_heavy | – |
| `d9_11_edge_large_image.pdf` | 3 | native | table_heavy | native_big_image |
| `d9_12_edge_scan_text_layer.pdf` | 3 | scanned | mixed_content | sandwich |
| `d9_13_edge_rotated.pdf` | 3 | mixed | table_heavy | native_rot90, scan_sideways |
| `d9_14_edge_blank.pdf` | 4 | native | text_heavy | blank, blank_scan |
| `d9_15_edge_all.pdf` | 7 | mixed | table_heavy | blank, native_big_image, native_rot90, sandwich, scan_sideways |

## Kết quả kiểm PDF native (pdftotext)

| Workbook | Trang | Chữ phải có | Tìm thấy đủ | Bị cắt | In thành ### | Thiếu | Vắng mặt kiểm được | Lộ ra | Chữ thừa |
|---|---|---|---|---|---|---|---|---|---|
| `core/A1_社内FAQ.xlsx` | 2 | 65 | 65 | 0 | 0 | 0 | 1 | 0 | 0 |
| `core/A2_倉庫業務マニュアル.xlsx` | 6 | 79 | 79 | 0 | 0 | 0 | 10 | 0 | 0 |
| `core/A3_コーヒーマシンお手入れガイド.xlsx` | 4 | 45 | 45 | 0 | 0 | 0 | 3 | 0 | 9 |
| `core/A4_経費精算規程.xlsx` | 1 | 25 | 25 | 0 | 0 | 0 | 4 | 0 | 0 |
| `core/B1_文具商品マスタ.xlsx` | 1 | 246 | 246 | 0 | 0 | 0 | 1 | 0 | 0 |
| `core/B2_顧客リスト.xlsx` | 2 | 116 | 116 | 0 | 0 | 0 | 13 | 0 | 0 |
| `core/B3_園芸資材卸価格表.xlsx` | 3 | 109 | 108 | 1 | 0 | 0 | 46 | 0 | 0 |
| `core/B4_アパレル在庫表.xlsx` | 3 | 231 | 231 | 0 | 0 | 0 | 37 | 0 | 0 |
| `core/C1_印刷簡易見積書.xlsx` | 1 | 50 | 49 | 1 | 0 | 0 | 8 | 0 | 0 |
| `core/C2_ケータリング請求書.xlsx` | 2 | 74 | 74 | 0 | 0 | 0 | 17 | 0 | 0 |
| `core/C3_造園工事見積書.xlsx` | 1 | 90 | 90 | 0 | 0 | 0 | 13 | 0 | 0 |
| `core/C4_空調保守見積書_方眼紙.xlsx` | 1 | 81 | 81 | 0 | 0 | 0 | 115 | 0 | 0 |
| `core/D1_写真スタジオ料金表.xlsx` | 1 | 25 | 25 | 0 | 0 | 0 | 1 | 0 | 0 |
| `core/D2_配送料ルール.xlsx` | 3 | 77 | 77 | 0 | 0 | 0 | 9 | 0 | 0 |
| `core/D3_学習塾料金と割引.xlsx` | 3 | 97 | 97 | 0 | 0 | 0 | 22 | 0 | 0 |
| `core/D4_家具製作見積ルールブック.xlsx` | 1 | 61 | 61 | 0 | 0 | 0 | 22 | 0 | 0 |
| `d2_basic/A1_動物病院ご案内.xlsx` | 2 | 33 | 33 | 0 | 0 | 0 | 1 | 0 | 0 |
| `d2_basic/A2_ホテル館内案内.xlsx` | 4 | 66 | 66 | 0 | 0 | 0 | 0 | 0 | 0 |
| `d2_basic/A3_グループホーム運営規程.xlsx` | 4 | 83 | 83 | 0 | 0 | 0 | 2 | 0 | 0 |
| `d2_basic/B2_試薬マスタ.xlsx` | 3 | 118 | 118 | 0 | 0 | 0 | 28 | 0 | 0 |
| `d2_basic/B3_ベーカリー月次損益.xlsx` | 13 | 494 | 494 | 0 | 0 | 0 | 168 | 0 | 0 |
| `d2_basic/B4_清掃作業記録.xlsx` | 2 | 310 | 310 | 0 | 0 | 0 | 51 | 0 | 0 |
| `d2_basic/C1_Translation_Invoice.xlsx` | 1 | 48 | 48 | 0 | 0 | 0 | 9 | 0 | 0 |
| `d2_basic/C2_リフォーム見積書.xlsx` | 7 | 155 | 155 | 0 | 0 | 0 | 33 | 0 | 0 |
| `d2_basic/C3_貸会議室利用明細.xlsx` | 1 | 60 | 58 | 1 | 1 | 0 | 15 | 0 | 0 |
| `d2_basic/D2_フィットネス勤務集計.xlsx` | 14 | 628 | 628 | 0 | 0 | 0 | 133 | 0 | 0 |
| `d2_basic/D3_車検整備見積.xlsx` | 4 | 129 | 129 | 0 | 0 | 0 | 33 | 0 | 0 |
| `d2_basic/D4_マンション管理費按分.xlsx` | 2 | 72 | 72 | 0 | 0 | 0 | 32 | 0 | 0 |
| `d3_complex/A3_農薬散布作業基準.xlsx` | 2 | 38 | 38 | 0 | 0 | 0 | 1 | 0 | 69 |
| `d3_complex/A4_ホテル客室清掃マニュアル.xlsx` | 2 | 36 | 36 | 0 | 0 | 0 | 11 | 0 | 5 |
| `d3_complex/B3_部品寸法検査記録.xlsx` | 2 | 131 | 131 | 0 | 0 | 0 | 20 | 0 | 11 |
| `d3_complex/B4_生徒名簿_部活動.xlsx` | 2 | 87 | 84 | 3 | 0 | 0 | 0 | 0 | 0 |
| `d3_complex/B5_ビル清掃_年間作業計画表.xlsx` | 1 | 168 | 168 | 0 | 0 | 0 | 27 | 0 | 0 |
| `d3_complex/C3_動物病院_診療明細書.xlsx` | 1 | 61 | 61 | 0 | 0 | 0 | 13 | 0 | 0 |
| `d3_complex/C4_設備定期点検見積書.xlsx` | 2 | 90 | 90 | 0 | 0 | 0 | 19 | 0 | 2 |
| `d3_complex/C5_オフィス移転_御見積書.xlsx` | 2 | 133 | 133 | 0 | 0 | 0 | 44 | 0 | 0 |
| `d3_complex/C6_厨房機器リース_御見積書.xlsx` | 2 | 149 | 149 | 0 | 0 | 0 | 142 | 0 | 0 |
| `d3_complex/C7_展示会ブース施工_御見積書.xlsx` | 2 | 189 | 189 | 0 | 0 | 0 | 36 | 0 | 0 |
| `d3_complex/D3_農産物出荷実績_ピボット.xlsx` | 3 | 140 | 140 | 0 | 0 | 0 | 28 | 0 | 0 |
| `d3_complex/D4_外来予約枠ルール.xlsx` | 3 | 75 | 75 | 0 | 0 | 0 | 2 | 0 | 0 |
| `d3_complex/D5_福祉用具レンタル_料金表と規約.xlsx` | 1 | 114 | 114 | 0 | 0 | 0 | 31 | 0 | 0 |
| `d4_formula/A1_団体傷害保険_保険料のご案内.xlsx` | 1 | 30 | 30 | 0 | 0 | 0 | 24 | 0 | 0 |
| `d4_formula/A2_低圧電力需給約款_料金編.xlsx` | 2 | 21 | 21 | 0 | 0 | 0 | 14 | 0 | 18 |
| `d4_formula/B1_送風機_部品構成表.xlsx` | 1 | 126 | 126 | 0 | 0 | 0 | 41 | 0 | 0 |
| `d4_formula/B2_給与計算一覧_2026年6月.xlsx` | 2 | 132 | 132 | 0 | 0 | 0 | 67 | 0 | 0 |
| `d4_formula/B3_電力使用量_上期集計.xlsx` | 8 | 128 | 128 | 0 | 0 | 0 | 44 | 0 | 0 |
| `d4_formula/B4_保険契約台帳_集計.xlsx` | 3 | 115 | 115 | 0 | 0 | 0 | 13 | 0 | 7 |
| `d4_formula/C1_工事出来高請求書_第3回.xlsx` | 2 | 66 | 66 | 0 | 0 | 0 | 13 | 0 | 0 |
| `d4_formula/C2_電気料金請求書_2026年4月分.xlsx` | 2 | 55 | 54 | 1 | 0 | 0 | 21 | 0 | 0 |
| `d4_formula/C2s_電力料金単価表.xlsx` | 1 | 18 | 18 | 0 | 0 | 0 | 0 | 0 | 0 |
| `d4_formula/C3_団体所得補償保険_見積書.xlsx` | 1 | 39 | 39 | 0 | 0 | 0 | 9 | 0 | 0 |
| `d4_formula/C4_工事原価管理表_東町公民館.xlsx` | 4 | 125 | 125 | 0 | 0 | 0 | 34 | 0 | 0 |
| `d4_formula/D1_部門別予算実績_2026年度上期.xlsx` | 1 | 44 | 44 | 0 | 0 | 0 | 1 | 0 | 0 |
| `d4_formula/D3_販管費_予算実績ダッシュボード_Q1.xlsx` | 7 | 244 | 244 | 0 | 0 | 0 | 103 | 0 | 0 |
| `d4_formula/D4_製品原価計算ブック.xlsx` | 4 | 114 | 114 | 0 | 0 | 0 | 17 | 0 | 6 |
| `formats/F1_店舗別日次売上_300列.xlsx` | 34 | 1851 | 1550 | 0 | 301 | 0 | 307 | 0 | 0 |

## File bỏ qua

- `data/excel_fake/formats/A3_コーヒーマシンお手入れガイド.xls`: định dạng .xls không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/formats/B2_顧客リスト.xls`: định dạng .xls không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/formats/B4_アパレル在庫表.xls`: định dạng .xls không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/formats/B4_アパレル在庫表_lo-roundtrip.xlsx`: cùng nội dung với `B4_アパレル在庫表.xlsx`, PDF đã có từ file đó
- `data/excel_fake/formats/C4_空調保守見積書_方眼紙.xls`: định dạng .xls không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/formats/C4_空調保守見積書_方眼紙_lo-roundtrip.xlsx`: cùng nội dung với `C4_空調保守見積書_方眼紙.xlsx`, PDF đã có từ file đó
- `data/excel_fake/formats/D2_配送料ルール.xlsm`: định dạng .xlsm không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/formats/D3_学習塾料金と割引.xls`: định dạng .xls không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/formats/D4_家具製作見積ルールブック.xls`: định dạng .xls không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/formats/F1_店舗別日次売上_300列.xls`: định dạng .xls không thuộc phạm vi (chỉ xuất PDF từ .xlsx; nội dung trùng bản .xlsx gốc)
- `data/excel_fake/d2_basic/B1_太陽光発電量ログ.xlsx`: PDF native có 2084 trang > 40 (workbook đo tốc độ / dung lượng): không đưa vào bộ PDF

## Giới hạn

- Bản quét là mô phỏng; nhiễu thật của máy quét (moiré, bóng gáy sách, giấy cong) không có đủ.
- PDF do LibreOffice tạo, không phải Excel: khác Excel ở định dạng ngày 58 (số 0 ở tháng/ngày), khổ giấy mặc định và cách ngắt trang; ghi rõ trong đáp án.
- Chỉ xử lý `.xlsx`; `.xlsm` (VBA), `.xls`, `.ods`, `.csv` không xuất PDF ở đây.
- Lớp chữ ẩn của trang `sandwich` là chữ gốc, không phải kết quả OCR.
