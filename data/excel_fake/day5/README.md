# Bộ Excel giả: công thức (D4) và quan hệ (D5)

Sinh bằng `bench/make_excel_fake_d4.py` (dùng bộ ghi của `bench/make_excel_fake.py`). **Dev**: do agent phát triển tạo (xem `data/_usage.md`). Đáp án của mỗi file ở `<tên file>.json`, ghi cùng lúc với file nên khớp chính xác. `--check` mở từng file trong LibreOffice 2 lần: **luôn tính lại** (so với `display_if_recalculated` / `recalc_rule`, nếu không có thì `display`) và **không tính lại** (so với `display` = giá trị lưu), và đọc giá trị lưu + chữ công thức bằng openpyxl.

Mức độ khó và nơi đưa dữ liệu giống bộ chính (`data/excel_fake/core/README.md`).

## Ngày trong kế hoạch

- **D4** – D4: đọc công thức, kiểm giá trị lưu so với tính lại (tất định)
- **D5** – D5: quan hệ giữa các ô / bảng (ô tổng ← nguồn, chuỗi phụ thuộc, bảng tra cứu)

## Danh sách file

| File | Nhóm | Mức | Ngày | Nơi đưa | Sheet | Ô | Công thức | Stale | Volatile | Liên kết ngoài | Độ sâu max | Nội dung |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| `S1_看板製作_御見積書.xlsx` | Semi-structured | 2 | D5 | JSON | 1 | 47 | 12 | 0 | 0 | 0 | 7 | Báo giá 1 sheet: 5 dòng hàng (số lượng × đơn giá), 2 tiểu kế, 諸経費 10% và 消費税 10% tính từ tiểu kế, tổng; ô thuế suất đặt tên 税率; các dòng tổng nằm ngay dưới bảng hàng. |
| `S2_ビル清掃_作業見積.xlsx` | Semi-structured | 2 | D5 | JSON | 1 | 41 | 11 | 0 | 0 | 0 | 3 | Báo giá 1 sheet: bảng đơn giá theo loại việc (A3:B6) và bảng chi tiết (A7:E12) nằm sát nhau, không có dòng trống, số cột khác nhau; đơn giá từng dòng tra từ bảng đơn giá bằng VLOOKUP; dòng 13 là tổng, ngay dưới bảng. |
| `S3_印刷_請求書.xlsx` | Semi-structured | 2 | D5 | JSON | 2 | 60 | 19 | 0 | 0 | 0 | 6 | Hoá đơn 2 sheet: tên hàng và đơn giá trên hoá đơn tra từ sheet 商品マスタ bằng VLOOKUP theo mã hàng; tiểu kế, thuế 10%, tổng. |
| `S4s_共通単価表.xlsx` | Semi-structured | 1 | D5 | JSON | 1 | 15 | 0 | 0 | 0 | 0 | 0 | File bảng giá chung: 1 bảng mã hàng / tên / đơn giá. Báo giá S4 lấy đơn giá từ file này qua liên kết ngoài. |
| `S4_事務用品_御見積書.xlsx` | Semi-structured | 2 | D5 | JSON | 1 | 27 | 11 | 0 | 0 | 1 | 5 | Báo giá 1 sheet: đơn giá từng dòng lấy từ file bảng giá chung 「S4s_共通単価表.xlsx」 (có trong bộ) qua liên kết ngoài; tiểu kế, thuế 10%, tổng. |
| `S5_カフェ_第1四半期売上.xlsx` | Semi-structured | 3 | D5 | JSON | 4 | 48 | 8 | 0 | 0 | 0 | 2 | 4 sheet: 四半期集計 và 3 sheet tháng giống nhau (doanh thu 3 cửa hàng + tổng). Tổng quý theo cửa hàng = SUM('4月:6月'!B4) (một công thức cộng cùng ô của 3 sheet); ô B9 chọn tháng, B10 lấy tổng tháng đó bằng INDIRECT. |
| `S6_文具卸_注文書.xlsx` | Semi-structured | 3 | D5 | JSON | 3 | 59 | 16 | 0 | 0 | 0 | 6 | 3 sheet: 設定 (2 mức chiết khấu), 一般 và 特約店 có cùng bảng và cùng công thức =-ROUND(D7*割引率,0). Tên 割引率 cấp file trỏ 設定!B2 (5%); sheet 特約店 có tên 割引率 riêng trỏ 設定!B3 (12%), nên cùng công thức ra số khác. |
| `S7_イベント運営_実施予算.xlsx` | Semi-structured | 3 | D5 | JSON | 1 | 44 | 7 | 0 | 0 | 0 | 4 | 1 sheet: bảng chi tiết chi phí (A3:C11) và bảng tổng theo nhóm (E3:F7) bên phải, cách 1 cột trống; mỗi nhóm = SUMIF trên bảng chi tiết. 予備費 = 5% của 総予算, mà 総予算 = 小計 + 予備費 (tham chiếu vòng, file bật tính lặp). |
| `S8_賃貸管理_オーナー報告_10月.xlsx` | Semi-structured | 3 | D5 | JSON | 3 | 78 | 23 | 0 | 0 | 0 | 6 | 3 sheet nối nhau: 入金明細 (tiền thuê từng phòng) → 物件別集計 (cộng theo toà nhà bằng SUMIF, trừ phí quản lý 5% và sửa chữa) → オーナー報告 (lấy 3 số tổng, ra số chuyển khoản). |

## Khó khăn cho công cụ trích xuất, theo file (hành vi đã chạy thử)

### S1_看板製作_御見積書.xlsx (Semi-structured, mức 2, D5)

Tính năng: cây Tổng → Tiểu kế → Dòng 3 tầng, phí và thuế tính từ tiểu kế, tên đặt cho ô (税率), dòng tổng sát dưới bảng


### S2_ビル清掃_作業見積.xlsx (Semi-structured, mức 2, D5)

Tính năng: tra bảng trong cùng sheet, hai bảng sát nhau không dòng trống, dòng tổng sát dưới bảng


### S3_印刷_請求書.xlsx (Semi-structured, mức 2, D5)

Tính năng: tra bảng ở sheet khác, thuế 10%


### S4s_共通単価表.xlsx (Semi-structured, mức 1, D5)

Tính năng: nguồn của liên kết ngoài, 1 bảng từ A1


### S4_事務用品_御見積書.xlsx (Semi-structured, mức 2, D5)

Tính năng: lấy số từ file khác (liên kết ngoài thật), thuế 10%


### S5_カフェ_第1四半期売上.xlsx (Semi-structured, mức 3, D5)

Tính năng: một công thức cộng cùng ô của 3 sheet, chọn tháng trong ô (INDIRECT)


### S6_文具卸_注文書.xlsx (Semi-structured, mức 3, D5)

Tính năng: tên cấp sheet trùng tên cấp file, cùng công thức khác kết quả, tham chiếu sheet khác qua tên


### S7_イベント運営_実施予算.xlsx (Semi-structured, mức 3, D5)

Tính năng: bảng → bảng trên cùng sheet (SUMIF), ô tự tham chiếu (vòng), tính lặp


### S8_賃貸管理_オーナー報告_10月.xlsx (Semi-structured, mức 3, D5)

Tính năng: chuỗi 3 sheet, cộng theo điều kiện từ sheet khác, trang báo cáo chép số tổng


## Trường mới trong file đáp án (.json) so với bộ chính

- `plan_days`: ngày trong kế hoạch (D4 công thức, D5 quan hệ).
- `calc`: `mode` (auto / manual: file lưu ở chế độ tính tay), `iterate` (bật tính lặp cho tham chiếu vòng).
- `names[]`: mọi tên, có `scope` (workbook hoặc tên sheet), `kind` (range / constant / formula), `depends_on`. `named_ranges[]` chỉ giữ tên cấp workbook như bộ chính.
- `external_links[]`: `target` (tên file nguồn), `sheet`, `present_in_set` (file nguồn có trong thư mục không), `cached_values` (bảng cache trong `xl/externalLinks/externalLinkN.xml`), `source_values_now` (giá trị hiện tại trong file nguồn khi khác cache).
- `shared_formulas[]`: các nhóm `<f t="shared">` (sheet, vùng, ô chủ, si).
- `cells[]` thêm: `stale` + `value_if_recalculated` / `display_if_recalculated` (giá trị lưu ≠ tính lại); `volatile` + `recalc_rule` (TODAY / NOW: kết quả tính lại phụ thuộc ngày kiểm; `value_if_recalculated` = null); `resolved_refs` (ô INDIRECT / OFFSET / CHOOSE thật sự dùng; `refs` là kết quả phân tích tĩnh); `value_if_link_updated` (nếu cập nhật liên kết ngoài từ file nguồn hiện tại); `shared_formula` (si, vai master / child; `formula` của ô con là công thức đã dịch, như Excel hiển thị và openpyxl trả); `dynamic_array.spill_range`, `spilled_from`, `formula_as_shown_in_excel` (không có tiền tố `_xlfn.`); `formula_inconsistency` (số gõ đè lên cột công thức: công thức của cột và giá trị nếu theo công thức); `libreoffice_recalc_display` (LibreOffice cho kết quả khác Excel, vd LAMBDA → Err:509).
- `relations[]`: mọi ô công thức (target ← sources, meaning, formula) với `dependency_depth` (1 = chỉ phụ thuộc hằng số; n = 1 + độ sâu lớn nhất của các ô công thức nguồn), `resolved_at_run_time`, `circular`, `external`; thêm quan hệ không có công thức (`relation_without_formula: true`, `holds`, `difference`), `subtotal_check`, `kind: reference_copy` (cùng một số được tham chiếu lại: không cộng đôi).
- `table_relations[]`: bảng tra cứu → bảng giao dịch (khoá, cột khoá, cách tra, khoá không khớp).
