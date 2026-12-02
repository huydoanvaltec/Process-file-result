# Nguyên tắc làm việc trong repo này

Đọc trước khi đề xuất giải pháp, sửa code, sửa prompt hoặc báo số đo.

- Quy trình đầy đủ: `docs/quy_trinh_chong_overfit.md`.
- Sổ theo dõi dev / holdout: `data/_usage.md`.

## 1. Mục tiêu

Hệ thống phải xử lý được file của **một công ty, một ngành chưa từng thấy**, không cần ai viết cấu hình riêng.

Số báo cho PM phải đo trên dữ liệu **chưa từng dùng để sửa**. Điểm cao trên file đã soi không chứng minh gì.

## 2. Trước khi đề xuất một cách sửa: 5 câu hỏi

Một câu trả lời "không" thì không sửa: gắn cờ và ghi vào danh sách chờ.

1. **Mô tả được mà không cần tên file, tên công ty, mã hàng, số tiền hay câu chữ của file nào?**
2. **Loại lỗi đã gặp ở ≥ 2 file thuộc ≥ 2 nguồn khác nhau** (công ty hoặc bộ dữ liệu), hoặc là lỗi thiết kế rõ ràng?
3. **Vẫn đúng với công ty ngành khác không?**
   - Ví dụ: "phí hàng tháng / phí ban đầu" chỉ là một trường hợp của khái niệm chung "khối giá có kỳ tính tiền".
   - Giải pháp phải dựa vào khái niệm chung, không dựa vào trường hợp cụ thể.
4. **Có ngưỡng hoặc hằng số mới không?**
   - Đặt trước, kèm lý do không dựa vào dữ liệu đang đo.
   - Không đổi ngưỡng để một case đạt.
5. **Có che lỗi khác không?** Nếu có thì phải đi kèm cờ hoặc ghi chú hạn chế.

## 3. Prompt và schema

- **Không đưa vào prompt** tên, số, bố cục, câu chữ lấy từ file dev hoặc test.
  - Few-shot nếu cần thì tự tạo ví dụ giả, ở ngành khác.
- **Khái niệm ngành nằm trong `config/<domain>/`.**
  - Chỉ thêm khi đã gặp ở ≥ 2 công ty.
  - Prompt đọc khái niệm từ config, không viết cứng.
- **Schema mô tả cấu trúc chung**: khối, dòng, ô tổng, kỳ tính tiền, nguồn của từng số. Không mô tả mẫu báo giá của một công ty.
- **Không chỉnh prompt để một file cụ thể ra đúng.**

## 4. Kiểm trước, chỉnh model sau

Model đọc file (OCR, VLM, LLM) có thể sai, không ổn định giữa các lần chạy, và không tự biết khi mình sai. Ở phần PDF, chỉ 1/33 file có model tự ghi [?].

**Ưu tiên phép kiểm tất định trước khi chỉnh prompt hay đổi model:**
- **Phép tính:**
  - số lượng × đơn giá = thành tiền;
  - cộng dòng = tiểu kế;
  - thuế tính theo thuế suất in trên trang, không cố định 10%.
- **Nguồn gốc:** mọi số tổng, thuế, tiểu kế trích ra phải có trong file gốc (lớp chữ, OCR, hoặc một lần đọc ảnh độc lập).
  - Phép này bắt được lỗi gộp khối: số bịa ra nhưng vẫn khớp phép tính.
- **Độ phủ:** mọi ô tổng in trên trang phải thuộc một khối đã trích. Phép này bắt được lỗi bỏ sót khối.
- **Hai nguồn:** lớp chữ so với ảnh, hoặc 2 lần chạy so với nhau. Chỗ lệch là chỗ cần người kiểm.

**Khi một phép kiểm báo sai:**
- Gắn cờ cho người kiểm.
- Không tự sửa số.
- Không chọn bên "đúng hơn" bằng luật riêng.
- Không dựa vào việc model tự báo nghi ngờ.

**Lỗi ở bước chuẩn bị file** (thiếu font, trang xoay, PDF có mật khẩu, lớp chữ ẩn bị sai) thì sửa bằng tiền xử lý chung, không bằng prompt.

## 5. Đo và báo số

- **Dữ liệu đã soi là dev.** Hiện các bộ PDF sau là dev. Việc phân loại này chỉ ghi ở `data/_usage.md`; khi viết báo cáo thì theo mục 7:
  - 23 file trong `~/Downloads/data_test_doc_file/02_PDF` và `data/input_ladder/pdf_hard`;
  - 10 file Estimate của anh Tuấn: nguồn ở `~/Downloads/estimate10_src`, kết quả ở `out/est10`.
- **Kết quả cuối đo trên holdout mới**:
  - file chưa ai mở, tốt nhất của công ty và ngành khác;
  - chạy 1 lần, với code và prompt đã khoá (ghi commit hash);
  - rubric viết trước khi chạy, do agent khác chấm.
- **Mỗi cấu hình chạy 1 lần, trên bộ khoảng 30 câu** (người dùng quyết định 2026-11-17, để đo nhanh).
  - Bộ 30 câu chọn trước khi xem câu trả lời (bốc ngẫu nhiên, hạt giống cố định, ghi lại danh sách).
  - LLM không xác định, nên 1 lần chạy không cho biết mức dao động. Chênh lệch vài câu giữa hai cấu hình không đủ để kết luận; khi báo số phải ghi rõ điều này.
- **So trong cùng điều kiện.**
  - Khi so nguồn đầu vào (ảnh, OCR, lớp chữ) thì bước LLM dùng cùng một model.
  - Giữ cùng prompt và cùng số lần chạy.
- **Mỗi lần đo chỉ một thay đổi.** Thay đổi nào không cải thiện thì bỏ.
- **Báo trung thực:**
  - báo cả số tốt lên lẫn số xấu đi;
  - không bỏ file khó khỏi bộ đo;
  - không thêm chỉ số mới chỉ để một thay đổi trông tốt hơn.
- **Trước khi kết luận "đã hết cách"**, tách bạch giới hạn của model với giới hạn của cách mình hỏi và kiểm.
  - Ví dụ: file sai ở lần chạy này nhưng đúng ở lần khác nghĩa là model làm được; giới hạn nằm ở bước chọn và kiểm.

## 6. Ràng buộc chung

**Dữ liệu và đáp án**
- Không mở `data/_answer_key/`, `bench/rubrics/`, hay các bộ holdout chưa mở trong `data/_usage.md`. Chỉ agent chấm riêng mới được đọc.
- Không có luật riêng cho từng file. Từ nghiệp vụ chỉ nằm trong `config/<domain>/`.
- Trước khi commit, chạy `.venv/bin/python -m bench.check_no_overfit`.
  - Công cụ này mới quét chuỗi của `data/raw/`; chuỗi trong các bộ PDF và Estimate phải tự kiểm.

**Code**
- Tiền dùng `Decimal`, không dùng float.
- Không thêm phụ thuộc GPL / AGPL / NC. Không dùng PyMuPDF.
- Không sửa code LocalAI (`~/LocalAI`), chỉ đọc và chạy để đo.

**Bảo mật**
- Không in token hay API key (`llm.env`, `~/.config/vastai/vast_api_key`).
- Không đoán mật khẩu của file.

**Vast**
- Tắt máy khi không dùng. Destroy thì phải hỏi trước.
- Kiểm đúng tên model trên server trước khi gửi file, vì IP và cổng có thể đã thuộc máy khác.

**Git**
- Chỉ commit khi được yêu cầu.
- Commit local, không push.

## 7. Viết báo cáo (cho PM và người đọc)

Áp dụng cho mọi báo cáo, bản tóm tắt, trang `/days`, `reports/days/days.json`. Không áp dụng cho sổ theo dõi `data/_usage.md` và rubric.

1. **Không dùng thuật ngữ nội bộ** như "số dev", "holdout". Không bao giờ nhắc rằng đây là dữ liệu giả, cần thử trên file thật, hay "số là mức tối đa kỳ vọng". Bộ test nằm trên chính dữ liệu này, nên báo số thẳng, nói rõ đo trên bao nhiêu file và bao nhiêu mục.
2. **Chỉ nêu việc đã làm.** Không viết việc chưa làm, chưa đo, chưa chấm, chưa có, "việc tiếp theo". Công cụ chưa chạy được hoặc chưa chấm lại thì bỏ khỏi báo cáo, không ghi "chưa".
3. Vẫn báo trung thực những gì đã đo: số xấu cũng báo, lỗi của công cụ cũng báo. Thang chấm từng sai và đã sửa thế nào thì ghi trong rubric, không ghi trong báo cáo.
4. **Chỉ viết kết quả cuối cùng.** Người đọc cần biết: đã thử gì, kết quả ra sao (số đo), chọn phương án nào, còn yếu ở đâu (kèm ví dụ thật). Không viết:
   - mục "Ghi chú về phương pháp đo", chi tiết cách chấm, điều kiện đo, các lần sửa bộ chấm;
   - tên file code, đường dẫn, tên hàm, tuỳ chọn trong code, lệnh chạy, venv, script kiểm tra;
   - lỗi cài đặt hay môi trường trên máy (locale, thư viện không cài được) và các lỗi đã sửa trong lúc làm;
   - đoạn code hoặc JSON mẫu.
   Phiên bản công cụ và cấu hình máy chỉ ghi một dòng ở mục tài nguyên.
5. **Không viết cách cấu hình hay tinh chỉnh công cụ.** Không nêu tuỳ chọn, các cấu hình đã thử rồi bỏ, hay so sánh giữa các cấu hình. Gọi công cụ bằng tên của nó ("Camelot"). Chi tiết cấu hình ghi trong rubric.
6. **Chỉ giữ phần còn tác dụng.** Một bước kiểm hay cơ chế không còn đổi kết quả (ví dụ một loại cờ gần như không bật) thì bỏ khỏi báo cáo. Không giải thích những gì phương án không làm.
7. **Viết để đọc lướt.** Người đọc nhìn một đoạn mà thấy dày đặc thì sẽ bỏ qua, nên:
   - mở đầu đúng 3 dòng: làm gì, **Kết quả** (phương án và 2–3 con số chính), **Còn yếu**;
   - bảng tối đa khoảng 6 hàng và 5 cột; bỏ cột mà mọi công cụ đều đạt như nhau; ô bảng ngắn, không viết câu dài trong ô;
   - công cụ bị loại gom vào một dòng dưới bảng, không mỗi công cụ một hàng;
   - liệt kê từ 3 ý trở lên thì dùng gạch đầu dòng, không viết thành một câu dài nối bằng dấu chấm phẩy;
   - mỗi gạch đầu dòng, mỗi ý "nguyên nhân", "hướng xử lý" chỉ 1–2 câu;
   - ảnh minh hoạ là cặp: trang PDF/file gốc và **đầu ra thật** (bảng dữ liệu), không dùng bản vẽ lại trang.
8. **Báo cáo giao bằng doc Claude Docs** (xuất được .docx), không tạo trang HTML. Giữ `reports/dN_bao_cao.md` cùng nội dung với doc.
9. **Ảnh chụp file trong báo cáo phải có link thẳng tới file gốc trên Drive** (ngay trên hoặc dưới ảnh). Ảnh biểu đồ xếp hạng không cần.
10. **Trang `/days`**: phần chi tiết kỹ thuật (viewer, JSON thô) đứng trước, phần viết gấp lại bên dưới. Viewer mới đọc dữ liệu từ `out/<thư mục>/` thì phải thêm `!out/<thư mục>/` vào `.gitignore`, nếu không bản push thiếu dữ liệu.
