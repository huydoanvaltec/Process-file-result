# Mô hình dữ liệu chuẩn hoá (bước 0, bản đề xuất chờ duyệt)

Ngày: 2026-10-30. Đây là đầu ra của phần A (xử lý input) và đầu vào của phần B (agent báo giá), theo slide 7–8 của PM.

## 1. Nguyên tắc

1. **Không mất gốc.** Mỗi giá trị giữ cả bản gốc (như trong ô) lẫn bản đã chuẩn hoá, kèm địa chỉ `file!sheet!ô`.
2. **Mỗi thứ có trạng thái.** Bảng, cột, dòng, giá trị, quy tắc, quan hệ đều mang một trạng thái (mục 3). Không có gì được coi là đúng chỉ vì code đã đọc ra.
3. **Ai quyết định thì ghi lại.** Mỗi kết luận ghi rõ nguồn gốc: `code`, `llm` hay `admin`.
4. **Cờ và quyết định là dữ liệu riêng.** Code gắn cờ, admin quyết định. Quyết định được nhớ theo bố cục file để lần sau tự áp dụng.
5. **Không ghi đè.** Tải lên bản mới của file thì tạo phiên bản mới. Bản cũ được đóng hiệu lực, không bị xoá.
6. **Không có từ của ngành nào trong schema.** Vai trò cột là loại chung (mã, tên, giá, số lượng…). Ý nghĩa nghiệp vụ nằm trong dữ liệu và cấu hình của admin.

Ô gốc (giá trị, công thức, ẩn, gạch, comment, ô gộp) vẫn nằm trong file IR của parser (`ingest/excel.py`). Database chỉ lưu phần đã hiểu, và trỏ về ô gốc bằng địa chỉ.

## 2. Các bảng

```mermaid
flowchart LR
  F[source_file] --> S[sheet] --> B[block]
  B --> C[col] & R[record]
  R --> V[value]
  C --> V
  F --> RU[rule]
  F --> K[knowledge]
  V --- REL[relation] --- V
  FL[flag] -.gắn vào.-> B & C & R & V & RU & REL
  D[decision] -.áp cho.-> FL
```

| Bảng | Một dòng là | Cột chính |
|---|---|---|
| `source_file` | Một file đã tải lên | `name`, `md5`, `kind`, `received_at`, `layout_fp` (dấu vân tay bố cục), `family` (các phiên bản của cùng một file), `edition`, `valid_from`, `valid_to` |
| `sheet` | Một sheet | `file_id`, `name`, `index`, `state` (visible / hidden / veryHidden) |
| `block` | Một vùng trên sheet | `sheet_id`, `range`, `kind` (table / form / note / text / title), `status`, `origin` |
| `col` | Một cột của bảng | `block_id`, `letter`, `header` (chữ của tiêu đề, nhiều tầng nối bằng ` / `), `header_cells`, `role`, `value_type`, `status`, `origin` |
| `record` | Một dòng của bảng | `block_id`, `row_no`, `kind` (data / section / total / note), `status`, `origin` |
| `value` | Một ô trong một dòng | `record_id`, `col_id`, `cell`, `raw` (chữ như trong ô), `formula`, `norm_type`, `norm` (giá trị chuẩn, dạng chữ), `unit`, `status` |
| `rule` | Một câu quy định / ghi chú / điều kiện | `cells`, `text` (nguyên văn), `mark` (ký hiệu nếu có), `scope_kind` + `scope_id` (áp cho file / sheet / bảng / cột / dòng), `draft` (bản có cấu trúc do LLM soạn, có thể trống), `status`, `origin` |
| `knowledge` | Một đoạn văn để đưa sang RAG | `cells` hoặc `range`, `text` |
| `relation` | Một liên kết | `kind` (same_key / note_ref / formula_ref), `from_ref`, `to_ref`, `status`, `origin` |
| `flag` | Một chỗ không chắc | `kind` (mục 4), `level` (warn / block), `target_table` + `target_id`, `cells`, `reason`, `suggestion`, `status` (open / accepted / rejected / auto) |
| `decision` | Một quyết định của admin | `layout_fp`, `locator` (sheet + vùng + loại cờ, không dùng id), `action`, `by`, `at` |

**Vai trò cột (`col.role`):** `key` (mã), `name`, `price`, `quantity`, `unit`, `percent`, `date`, `period` (kỳ tính phí), `text`, `other`, `unknown`. Danh sách cố định, không theo ngành.

**Kiểu chuẩn (`value.norm_type`):** `decimal`, `percent` (lưu 0.1 cho 10%), `date` (ISO), `text`, `bool`, `empty`. Tiền và số đều lưu dạng chữ của Decimal, không dùng float.

## 3. Trạng thái và cách dùng

| Trạng thái | Nghĩa | Phần B được làm gì |
|---|---|---|
| `certain` | Lấy thẳng từ sự thật trong file, không phải đoán | Dùng để tính |
| `inferred` | Code hoặc LLM suy ra, chưa ai xác nhận | Dùng được, nhưng báo giá ghi "cần xác nhận" |
| `uncertain` | Có cờ đang mở | Không dùng để tính; hiện ra kèm lý do |
| `conflict` | Có hai giá trị ứng viên trở lên | Không tính; hỏi lại |
| `approved` | Admin đã duyệt | Dùng để tính |
| `rejected` | Admin bảo sai | Không dùng |

## 4. Các loại cờ

Bước 1 làm nhóm **A**: chỉ dựa vào sự thật trong file và so sánh trong cùng file. Nhóm **B** cần biết vai trò cột/dòng (do LLM hoặc admin chốt) nên làm sau bước 3.

| Mã cờ | Nhóm | Code nhận ra khi |
|---|---|---|
| `hidden` | A | Dòng / cột / sheet bị ẩn |
| `struck` | A | Chữ gạch ngang |
| `formula_odd` | A | Công thức khác dáng với đa số công thức cùng cột trong bảng |
| `typed_over` | A | Ô gõ số tay nằm giữa một cột đa số là công thức |
| `uncached` | A | Công thức không có kết quả đã lưu |
| `type_odd` | A | Ô khác kiểu với đa số cột (chữ trong cột số, số trong cột chữ) |
| `number_as_text` | A | Số được lưu dạng chữ |
| `percent_mixed` | A | Cùng cột có ô định dạng % và ô không |
| `layout_ambiguous` | A | Có hai dòng cùng giống header, bảng dính nhau, hoặc dòng lệch số cột |
| `mark_unpaired` | A | Ký hiệu ở ô này không thấy xuất hiện ở ô khác, hoặc ngược lại |
| `total_mismatch` | B | Dòng tổng khác tổng các dòng (cần biết dòng nào là tổng) |
| `key_conflict` | B | Cùng mã nhưng khác giá, ở hai nơi |
| `key_dangling` | B | Mã được nhắc ở nơi khác nhưng không có trong bảng master |
| `expired` | B | Ngày hiệu lực đã qua (cần biết cột nào là ngày hiệu lực) |

## 5. Ví dụ một dòng giá

Sheet `料金表_クロノ勤怠Cloud_2026年度.xlsx!ライセンス`, bảng A3:L8:

- Dòng 6 (`PR-01`): `value` cột C (role `price`) raw `600`, norm `600`, type `decimal`, status `certain`.
- Dòng 7 (`EN-01`): `value` cột C raw `要見積`. Cột này đa số là số, nên code gắn cờ `type_odd`, status `uncertain`. Code không cần hiểu chữ đó nghĩa là gì; phần B sẽ không tính tiền từ ô này mà hiện lý do.
- Cột L (dòng 4–7) đều là `=$C$5*(1-K…)`: cùng một dáng, nên **không** có cờ `formula_odd`. Tiêu đề cột cho biết đây là giá tham khảo theo gói Standard, tức là cố ý. Ví dụ này cho thấy: so dáng với cả cột tránh được báo nhầm, còn đoán theo nghĩa (LLM từng nghi ô L6 trỏ sai) thì có thể nhầm.
- `rule`: câu ※1 ở A9, `mark` = `※1`, `scope_kind` = `record` nếu có ô nào trong bảng mang `※1`, nếu không thì `block` kèm cờ `mark_unpaired`. Text giữ nguyên văn, `draft` trống cho tới khi LLM soạn.

## 6. Khớp với tiêu chí của PM (slide 9)

| Tiêu chí | Đo bằng |
|---|---|
| Độ chính xác khi trích xuất | `value.raw` và `norm` so với đáp án |
| Giữ nguyên cấu trúc | `block`, `col`, `record`, `relation` so với đáp án |
| Dùng được dữ liệu | Phần B tra và tính được từ database, không đọc lại file |
| Truy vết nguồn | Mọi dòng của mọi bảng đều có `cell` / `cells` trỏ về ô gốc |
| Độ tin cậy | Cờ: bắt được bao nhiêu lỗi thật, bao nhiêu cờ thừa, **bao nhiêu giá trị sai mà không có cờ** (mục tiêu 0) |
| Tái sử dụng | Chạy nguyên code trên bộ dữ liệu mù ngành mới, không sửa schema |

## 7. Cần duyệt

1. Lưu bằng **SQLite**, mỗi bộ file một database. Sau này chuyển sang PostgreSQL khi nối với LocalAI, schema giữ nguyên.
2. Danh sách vai trò cột và các trạng thái ở mục 2–3.
3. Danh sách cờ nhóm A ở mục 4 làm trước, ở bước 1.

Lưu ý: parser hiện nhận dòng tổng bằng danh sách từ trong cấu hình domain (`total_labels`). Đây là danh sách từ, nên dễ overfit. Ở bước 2 sẽ đổi thành: code đề xuất dòng tổng theo dấu hiệu chung (in đậm, có công thức SUM, nằm cuối bảng), còn LLM hoặc admin chốt.

## 8. DB thực tế (D10, cập nhật 2026-12-07)

Code: `store/db.py` (DB), `store/rag.py` (RAG). Một file SQLite cho mỗi bộ file. Khác bản đề xuất ở trên:

| Bảng / view | Một dòng là | Ghi chú |
|---|---|---|
| `file` | Một file (Excel, PDF, scan) | `replaced_by`: bản mới của cùng tên (bản cũ giữ lại) |
| `sheet` | Một sheet hoặc một trang | `print_area` của sheet Excel |
| `block`, `col`, `record`, `value` | Bảng, cột, dòng, ô | `col.header_from`: tiêu đề mượn từ bảng trang trước; `record.label`: chữ đầu dòng; `value.placement` |
| `text` | Chữ ngoài bảng | `formula`, `recalculated` cho ô công thức ngoài bảng |
| `field` | Cặp nhãn → giá trị trong bảng không có dòng tiêu đề | phần đầu báo giá / hoá đơn, sheet thiết lập |
| `flag`, `value_flag` | Cờ, và ô nào bị cờ đó giữ lại | `flag.status`: open / ok / wrong |
| `relation` | Liên kết | thêm `continues` (bảng chạy sang trang sau), `mark` (ghi chú ※ → ô mang dấu ※) |
| `rule_candidate`, `decision` | Đề xuất rule; quyết định của người duyệt | quyết định lưu ở `<db>.decisions.json`, áp lại mỗi lần dựng DB |
| `chunk`, `chunk_source`, `chunk_fts`, `value_fts` | Đoạn RAG và chỉ mục chữ | `value_fts`: tìm tên, mã trong mọi ô bảng |
| `v_table` | Bảng xếp như trên sheet: mỗi hàng 1 dòng, cột A…AZ, dòng tiêu đề đứng đầu | để người mở DB (DBeaver) xem bảng, lọc theo file và sheet |
| `v_value`, `v_total`, `v_formula`, `v_field`, `v_flag` | Các bảng trên với tên thay cho id | để người và agent đọc thẳng |

**DB và RAG: vì sao nội dung giống nhau.**
- Đoạn RAG không đọc lại file gốc. Code chép chính các dòng đã lưu trong DB ra thành chữ (`store/rag.py`), và mỗi đoạn ghi các ô hoặc dòng nó lấy từ đâu (`chunk_source`).
- Hai bên làm hai việc:
  - RAG để **tìm**: câu hỏi tự nhiên, không cần biết tên cột hay tên sheet.
  - DB để **lấy số**: có trạng thái, công thức, nguồn. Câu trả lời luôn lấy số từ ô DB mà đoạn RAG trỏ tới.
- Không lấy số từ đoạn RAG:
  - đoạn có thể bị cắt (thẻ bảng chỉ chép vài dòng đầu);
  - đoạn không mang trạng thái của ô, nên số bị chặn chỉ có dấu "[không dùng]".
- Không phải gì cũng có ở cả hai bên. Bảng dài phần lớn chỉ có trong DB (tìm dòng bằng `value_fts`). Chữ ngoài bảng lưu ở bảng `text` để trỏ nguồn, còn việc tìm thì qua RAG.

**Hai thông tin tách riêng trên mỗi ô:**
- `status`: chữ/số đọc đúng chưa.
  - `certain`: lấy từ ô Excel hoặc lớp chữ PDF.
  - `inferred`: đọc qua OCR.
  - `uncertain`: có cờ chặn (ẩn, gạch, chưa có kết quả, kết quả công thức cũ hoặc lỗi).
  - `approved` / `rejected`: người duyệt đã quyết định.
- `placement`: biết ô thuộc cột nào chưa.
  - `header`: cột có tiêu đề.
  - `header_prev_page`: tiêu đề mượn từ bảng trang trước.
  - `no_header`, `no_column`: không biết.

Ô `certain` + `no_header` là số đọc đúng nhưng chưa biết nghĩa.

**Cách dùng ở các bước sau:**
- **Hỏi đáp.**
  - Agent đọc `store/doc.py`:
    - `document`: mỗi file một tài liệu gồm cặp nhãn → giá trị, bảng (cả bảng nối trang), dòng tổng, ghi chú và các ô không được dùng kèm lý do;
    - `find`: tìm dòng theo tên hoặc mã;
    - `read`: đọc một ô hoặc vùng, có trạng thái, công thức và nguồn.
    Không cho agent tự viết SQL.
  - Tìm bằng `rag.search`: trả về đoạn RAG và cả dòng bảng có chứa tên/mã trong câu hỏi.
  - Lấy số từ `v_value` / `v_total` / `v_field`, không lấy từ đoạn RAG.
  - Chỉ tính bằng ô `certain` / `approved`. Ô `inferred` thì ghi "cần xác nhận". Ô `uncertain` / `rejected` thì không tính, chỉ nêu lý do (cột `flags`).
  - Mặc định bỏ file đã có bản mới (`file_current`).
- **Người duyệt.**
  - Xem `v_flag` có `status = 'open'`, rồi chạy `store.db decide … flag <id> ok|wrong`.
  - Ô có mọi cờ chặn đã `ok` thì thành `approved`. Đổi ý (`wrong` rồi `ok`) thì trạng thái tính lại từ trạng thái lúc đọc (`read_status`).
  - Làm được trên trang /db bằng nút.
  - Đoạn RAG của file được dựng lại ngay. Nếu dịch vụ embedding ngừng thì giữ đoạn cũ.
  - Trong đoạn RAG, ô `uncertain` / `rejected` có dấu "[không dùng]".
- **Rule.** `rule_candidate` chỉ là đề xuất. Người duyệt dùng `decide … rule <id> approve|reject` và ghi câu rule vào note. Code không chạy rule. Rule đã duyệt hiện trong tài liệu agent đọc (`store/doc.py`), kèm câu người duyệt ghi.
- **Nạp thêm file.**
  - `store.db add`, rồi `store.rag add`.
  - File trùng md5 thì bỏ qua. File trùng tên nhưng khác nội dung là bản mới: bản cũ giữ lại và có `replaced_by`.
- **Xoá file** (nạp nhầm, hoặc chủ file yêu cầu):
  - `store.db remove` xoá mọi dòng của file, kể cả đoạn RAG và chỉ mục chữ.
  - Bản cũ mà file này thay thế lại thành bản hiện hành.
- **Khi dịch vụ embedding ngừng**, `rag.search` vẫn tìm bằng chữ (đoạn RAG và dòng bảng).
- **Phép kiểm khi dựng DB.** Kết quả ghi ở `<db>.check.json` và `<db>.rag_check.json`:
  - JSON → DB không mất, không đổi giá trị;
  - đủ công thức;
  - mọi số đọc được bằng Decimal, mọi ngày theo ISO;
  - mã cờ của ô trỏ được tới cờ;
  - khoá ngoại;
  - mọi đoạn RAG trỏ về dòng có thật.
