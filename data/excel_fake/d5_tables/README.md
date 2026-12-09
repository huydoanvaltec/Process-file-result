# Bộ Excel giả: công thức (D4) và quan hệ (D5)

Sinh bằng `bench/make_excel_fake_d4.py` (dùng bộ ghi của `bench/make_excel_fake.py`). **Dev**: do agent phát triển tạo (xem `data/_usage.md`). Đáp án của mỗi file ở `<tên file>.json`, ghi cùng lúc với file nên khớp chính xác. `--check` mở từng file trong LibreOffice 2 lần: **luôn tính lại** (so với `display_if_recalculated` / `recalc_rule`, nếu không có thì `display`) và **không tính lại** (so với `display` = giá trị lưu), và đọc giá trị lưu + chữ công thức bằng openpyxl.

Mức độ khó và nơi đưa dữ liệu giống bộ chính (`data/excel_fake/core/README.md`).

## Ngày trong kế hoạch

- **D4** – D4: đọc công thức, kiểm giá trị lưu so với tính lại (tất định)
- **D5** – D5: quan hệ giữa các ô / bảng (ô tổng ← nguồn, chuỗi phụ thuộc, bảng tra cứu)

## Danh sách file

| File | Nhóm | Mức | Ngày | Nơi đưa | Sheet | Ô | Công thức | Stale | Volatile | Liên kết ngoài | Độ sâu max | Nội dung |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| `E1_受託開発_見積書.xlsx` | Semi-structured | 3 | D5 | JSON | 1 | 65 | 21 | 0 | 0 | 0 | 7 | Báo giá phát triển phần mềm: bảng đơn giá theo vai trò nằm bên phải bảng công số (cách 2 cột trống); đơn giá của từng dòng tra từ bảng đó bằng VLOOKUP; 3 tiểu kế theo giai đoạn, tổng = cộng 3 tiểu kế; ô tóm tắt đầu trang lấy tổng. |
| `E2_美容室_月次歩合計算.xlsx` | Structured | 3 | D5 | JSON | 1 | 85 | 12 | 0 | 0 | 0 | 4 | Tính hoa hồng nhân viên salon: bảng nhân viên (tỷ lệ hoa hồng, lương cơ bản) ở trên; bảng doanh thu từng ngày ở dưới; bảng hoa hồng bên phải bảng ngày, cộng doanh thu bằng SUMIF và tra tỷ lệ bằng VLOOKUP từ bảng nhân viên. |
| `E3_運送_運賃計算.xlsx` | Structured | 3 | D5 | JSON | 2 | 99 | 19 | 0 | 0 | 0 | 3 | Tính cước vận chuyển: sheet 運賃表 là bảng cước theo dải khoảng cách × dải trọng lượng; sheet 出荷明細 có bảng lô hàng (cước tra bằng INDEX vào bảng cước) và bên phải là bảng tổng theo chủ hàng (COUNTIF, SUMIF từ bảng lô hàng). |
| `E4_研修会社_予算実績.xlsx` | Structured | 4 | D5 | JSON | 1 | 51 | 11 | 0 | 0 | 0 | 3 | Ngân sách và thực tế các khoá đào tạo: bảng ngân sách (4 cột) và bảng thực tế (5 cột) nằm sát nhau, không có dòng trống ở giữa, lưới cột khác nhau; cột 予算差異 của bảng thực tế tra ngân sách bằng VLOOKUP từ bảng phía trên. |
| `E5_洋菓子工房_製造原価.xlsx` | Structured | 4 | D5 | JSON | 1 | 68 | 17 | 0 | 0 | 0 | 6 | Giá thành sản xuất bánh: bảng chi phí có cây tổng 3 tầng (生地 小計, クリーム 小計 → 材料費計; 加工費計; 総原価 = 材料費計 + 加工費計); bảng phân bổ theo sản phẩm bên dưới lấy 総原価 × tỷ lệ. |

## Khó khăn cho công cụ trích xuất, theo file (hành vi đã chạy thử)

### E1_受託開発_見積書.xlsx (Semi-structured, mức 3, D5)

Tính năng: 2 bảng cạnh nhau trên 1 sheet, VLOOKUP sang bảng bên cạnh, tiểu kế theo nhóm, tổng = cộng tiểu kế, ô tóm tắt tham chiếu tổng


### E2_美容室_月次歩合計算.xlsx (Structured, mức 3, D5)

Tính năng: 3 bảng trên 1 sheet, SUMIF từ bảng ngày, VLOOKUP từ bảng nhân viên, dòng tổng của bảng hoa hồng


### E3_運送_運賃計算.xlsx (Structured, mức 3, D5)

Tính năng: bảng 2 chiều (ma trận), INDEX sang sheet khác, COUNTIF / SUMIF sang bảng bên cạnh, 2 bảng trên 1 sheet


### E4_研修会社_予算実績.xlsx (Structured, mức 4, D5)

Tính năng: 2 bảng sát nhau không dòng trống, số cột khác nhau, VLOOKUP sang bảng phía trên, dòng tổng của mỗi bảng, chênh lệch tổng = tổng thực tế − tổng ngân sách


### E5_洋菓子工房_製造原価.xlsx (Structured, mức 4, D5)

Tính năng: cây tổng 3 tầng, tiểu kế của tiểu kế, bảng dưới lấy tổng của bảng trên, giá 1 sản phẩm có 1 chữ số thập phân


## Trường mới trong file đáp án (.json) so với bộ chính

- `plan_days`: ngày trong kế hoạch (D4 công thức, D5 quan hệ).
- `calc`: `mode` (auto / manual: file lưu ở chế độ tính tay), `iterate` (bật tính lặp cho tham chiếu vòng).
- `names[]`: mọi tên, có `scope` (workbook hoặc tên sheet), `kind` (range / constant / formula), `depends_on`. `named_ranges[]` chỉ giữ tên cấp workbook như bộ chính.
- `external_links[]`: `target` (tên file nguồn), `sheet`, `present_in_set` (file nguồn có trong thư mục không), `cached_values` (bảng cache trong `xl/externalLinks/externalLinkN.xml`), `source_values_now` (giá trị hiện tại trong file nguồn khi khác cache).
- `shared_formulas[]`: các nhóm `<f t="shared">` (sheet, vùng, ô chủ, si).
- `cells[]` thêm: `stale` + `value_if_recalculated` / `display_if_recalculated` (giá trị lưu ≠ tính lại); `volatile` + `recalc_rule` (TODAY / NOW: kết quả tính lại phụ thuộc ngày kiểm; `value_if_recalculated` = null); `resolved_refs` (ô INDIRECT / OFFSET / CHOOSE thật sự dùng; `refs` là kết quả phân tích tĩnh); `value_if_link_updated` (nếu cập nhật liên kết ngoài từ file nguồn hiện tại); `shared_formula` (si, vai master / child; `formula` của ô con là công thức đã dịch, như Excel hiển thị và openpyxl trả); `dynamic_array.spill_range`, `spilled_from`, `formula_as_shown_in_excel` (không có tiền tố `_xlfn.`); `formula_inconsistency` (số gõ đè lên cột công thức: công thức của cột và giá trị nếu theo công thức); `libreoffice_recalc_display` (LibreOffice cho kết quả khác Excel, vd LAMBDA → Err:509).
- `relations[]`: mọi ô công thức (target ← sources, meaning, formula) với `dependency_depth` (1 = chỉ phụ thuộc hằng số; n = 1 + độ sâu lớn nhất của các ô công thức nguồn), `resolved_at_run_time`, `circular`, `external`; thêm quan hệ không có công thức (`relation_without_formula: true`, `holds`, `difference`), `subtotal_check`, `kind: reference_copy` (cùng một số được tham chiếu lại: không cộng đôi).
- `table_relations[]`: bảng tra cứu → bảng giao dịch (khoá, cột khoá, cách tra, khoá không khớp).
