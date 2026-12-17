# Danh sách tính năng — LocalAI Business Agent

Cập nhật: 2026-12-14 (đến hết Đợt 3b)

## 1. Chuẩn bị tài nguyên trong Topic

| Tính năng | Mô tả |
|---|---|
| File nghiệp vụ trong Topic | Upload Master, Knowhow, tài liệu quá khứ vào Topic. Member chỉ xem, admin/sub-admin mới sửa. |
| Học từ tài liệu quá khứ | AI đọc tài liệu cũ, đề xuất Master, Knowhow, Mẫu kèm dẫn chứng; admin chọn thêm hay bỏ. |
| Sửa dòng Master | Admin/sub-admin sửa trực tiếp các dòng Master; có lịch sử sửa và khôi phục. |
| Quy tắc Knowhow | AI đọc từng đoạn Knowhow thành quy tắc (thêm dòng, chữ cố định). Admin xác nhận thì mới dùng. |
| Dùng trong chat | Mỗi file có công tắc「チャットでも使う」để chat thường cũng dùng được. |
| Cài đặt giá vốn (原価の設定) | Admin chọn cột giá vốn; mọi member xem được giá vốn/lợi nhuận trong case. Giá vốn không bao giờ gửi cho AI. |

## 2. Mẫu (テンプレート)

| Tính năng | Mô tả |
|---|---|
| Upload và trích xuất mẫu | Upload file mẫu (Excel…), AI đọc ra trường thông tin chung và bảng chi tiết. |
| Xem lại mẫu | Admin xem, sửa, xác nhận trường; xem công thức trong mẫu. |
| Gắn mẫu với Topic | Mỗi mẫu chọn các Topic chứa tài nguyên mà nó dùng. |
| Mục hay bị sửa | Thống kê các mục người dùng hay sửa; admin ẩn/hiện. |

## 3. Màn yêu cầu (業務リクエスト)

| Tính năng | Mô tả |
|---|---|
| Topic tuỳ chọn | Không chọn Topic thì AI đề xuất Topic và mẫu phù hợp từ hội thoại. |
| Chọn nhiều Topic | Chọn tối đa 5 Topic; AI dùng mẫu và tài liệu của tất cả. AI có thể đề xuất dùng kết hợp. |
| Không lẫn ngữ cảnh | Đổi sang Topic khác thì nội dung đã gõ ở Topic cũ không gửi cho AI nữa. |
| Hỏi đáp có trích dẫn | Câu trả lời kèm nguồn (file, đoạn trích). |
| AI đọc yêu cầu | Thẻ「AIが読み取った内容」cho sửa giá trị đọc được trước khi tạo case. |
| Lịch sử hội thoại | Mở lại, xoá hội thoại cũ (`?chat=`). |
| Hỏi lại khi thiếu | Giá trị không được nói rõ (số lượng…) thì hỏi người dùng, không tự điền. |

## 4. Case và tài liệu đầu ra

| Tính năng | Mô tả |
|---|---|
| Danh sách case | Lọc, mini stepper tiến độ, bộ lọc「自分の回答待ち」. |
| Tạo tài liệu từ mẫu | Điền trường và bảng chi tiết từ yêu cầu, Master, quy tắc đã bật. |
| Đề xuất chờ xác nhận | Mọi thay đổi của AI là đề xuất (cũ → mới); xác nhận từng dòng hoặc cả loạt, hoặc trả lại. |
| Căn cứ (根拠) | Mỗi giá trị có nguồn: dòng Master (kèm ngày), quy tắc, tin nhắn chat. |
| Ứng viên (候補) | Chọn mặt hàng Master khác cho một dòng. |
| Trợ lý AI trong case | Chat để sửa theo ý muốn; AI áp dụng và báo chỗ khác với Knowhow hay Master. |
| Nhiều hội thoại trong case | 会話履歴, tạo hội thoại mới, mở tin nhắn gốc từ căn cứ. |
| Ảnh hưởng giá vốn | Thay đổi đang chờ hiển thị giá vốn/lợi nhuận「nếu xác nhận」. |
| Lệch giá Master | Báo khi giá trong case khác Master hiện hành; tính lại theo giá hiện hành. |
| Kiểm tra tên người | Tên người lấy từ yêu cầu phải được xác nhận trước khi xuất. |
| Xuất file | Hộp「出力前の確認」liệt kê điểm chưa ổn; ghi lại trạng thái đã xuất. |
| Phiên bản và hoàn tác | Lưu phiên bản, so sánh, hoàn tác. |
| Tạo case từ case cũ | 「この案件を元に作成」: copy case, giá đưa về đề xuất theo giá hiện hành. |
| Xoá case | Chỉ admin/sub-admin xoá. |

## 5. Báo lỗi và cải thiện (Đợt 3, 3b)

| Tính năng | Mô tả |
|---|---|
| Member báo sai | Báo sai ở nguồn của dòng, mục mẫu, nguồn trích dẫn, file trong Topic. |
| Duyệt báo cáo | Admin/sub-admin: 改善の報告, tab 未対応/承認/却下; từ chối phải ghi lý do. |
| AI soạn bản sửa | Báo cáo về Master/quy tắc: AI soạn cũ → mới; admin bấm「確定して反映」mới lưu. Không đoán giá trị thiếu, không sửa đối tượng mơ hồ, không đổi điều kiện quy tắc. |
| Chống ghi đè | Dữ liệu đổi sau khi AI soạn thì không cho áp dụng, phải soạn lại. |
| Theo dõi của member | 自分の報告: trạng thái, lý do, nhãn「反映済み」và nội dung đã sửa. |

## 6. Quản trị

| Tính năng | Mô tả |
|---|---|
| Nhật ký (監査ログ) | Lịch sử thao tác, tab AI処理ログ, lọc lỗi. Member không xem được. |
| Phân quyền | Admin/sub-admin sửa; member dùng và xem. Mọi dữ liệu tách theo org. |
| License | Org không có Business Agent thì không thấy khối file nghiệp vụ và bị chặn API. |

---

## Luồng tổng thể

```mermaid
flowchart LR
  A[Admin chuẩn bị Topic<br/>Master · Knowhow · Tài liệu cũ · Mẫu] --> B[Member gửi yêu cầu<br/>chọn Topic hoặc để AI đề xuất]
  B --> C[AI đọc yêu cầu<br/>hỏi lại khi thiếu]
  C --> D[Tạo case<br/>điền mẫu thành đề xuất]
  D --> E[Member xác nhận / sửa<br/>trợ lý AI · căn cứ · ứng viên]
  E --> F[Kiểm tra trước khi xuất]
  F --> G[Xuất file]
  E -. thấy sai .-> R[Báo sai]
  R --> S[Admin duyệt / AI soạn bản sửa]
  S -. cập nhật .-> A
```

## Luồng chuẩn bị tài nguyên

```mermaid
flowchart TD
  U[Upload vào Topic] --> K{Loại file}
  K -->|Tài liệu quá khứ| L[AI học: đề xuất Master/Knowhow/Mẫu kèm dẫn chứng]
  L --> M[Admin chọn thêm / bỏ]
  K -->|Master| N[Gán vai trò cột: mã, giá, giá vốn]
  K -->|Knowhow / tài liệu| O[AI đọc thành quy tắc]
  O --> P[Admin xác nhận quy tắc → bật]
  K -->|Mẫu| Q[AI trích trường và bảng → admin xem lại, gắn Topic]
  M --> Z[Sẵn sàng dùng]
  N --> Z
  P --> Z
  Q --> Z
```

## Luồng yêu cầu → case → xuất

```mermaid
flowchart TD
  A[Màn yêu cầu] --> B{Đã chọn Topic?}
  B -->|Chưa| C[AI đề xuất Topic và mẫu<br/>có thể đề xuất kết hợp]
  C --> D[Người dùng chọn]
  B -->|Rồi, 1–5 Topic| E[AI trả lời / đọc yêu cầu<br/>chỉ dùng tài nguyên các Topic đã chọn]
  D --> E
  E --> F{Thiếu giá trị?}
  F -->|Có| G[Hỏi lại người dùng]
  G --> E
  F -->|Không| H[Tạo case: điền mẫu thành đề xuất]
  H --> I[Xác nhận đề xuất<br/>từng dòng hoặc cả loạt]
  I --> J[Sửa bằng trợ lý AI<br/>báo khác Knowhow/Master]
  J --> I
  I --> K{Kiểm tra trước khi xuất<br/>thiếu mục · tên người · lệch giá}
  K -->|Còn vấn đề| I
  K -->|Ổn| L[Xuất file · lưu trạng thái]
```

## Luồng báo sai và sửa

```mermaid
flowchart TD
  A[Member bấm 報告<br/>dòng · mục mẫu · trích dẫn · file] --> B[Báo cáo 未対応]
  B --> C{Admin / sub-admin}
  C -->|Từ chối + lý do| D[却下 → member thấy lý do]
  C -->|Chỉ duyệt| E[承認 → 修正する: tự sửa]
  C -->|Master / quy tắc| F[AI soạn bản sửa cũ → mới]
  F --> G{Báo cáo đủ rõ?}
  G -->|Thiếu giá trị / mơ hồ| H[Không sửa, ghi điểm thiếu]
  G -->|Rõ| I[Admin xem trước → 確定して反映]
  I --> J{Dữ liệu đổi sau khi soạn?}
  J -->|Có| F
  J -->|Không| K[Lưu như sửa tay, có lịch sử<br/>承認・反映済み]
```
