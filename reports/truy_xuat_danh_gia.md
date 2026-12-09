# Đánh giá tầng truy xuất: Hit rate, Recall, MRR

Đo khả năng tìm ra đúng ô chứa câu trả lời trong dữ liệu đã lưu: 52 câu hỏi tiếng Nhật trên 17 tài liệu, mỗi tài liệu có 3 bản (Excel, PDF chữ, scan), tổng 154 lần tìm.

**Kết quả.** Phương án chọn: tìm theo nghĩa và theo từ khoá, rồi xếp hạng lại bằng bge-reranker-v2-m3. Ô đáp án nằm trong 10 kết quả đầu ở 85% lần tìm và đứng đầu ở 62% lần tìm (chưa xếp hạng lại: 73% và 34%).

**Hạn chế.** Câu hỏi liệt kê theo điều kiện chỉ tìm ra khoảng một nửa số mục. Khi nhãn và giá trị nằm ở hai trang PDF khác nhau, bản PDF và bản scan không tìm ra đáp án.

## 1. Cách đánh giá

**Nơi lưu dữ liệu.**

- **DB (SQLite):** mỗi ô của file là một dòng, gồm giá trị, công thức, trạng thái và vị trí trong file. Con số để trả lời luôn lấy từ đây.
- **RAG:** các đoạn chữ chép từ DB (tóm tắt bảng, ghi chú, chữ ngoài bảng). Mỗi đoạn trỏ về các ô DB mà nó được chép từ đó.
- **Rule đề xuất:** quy tắc tổng hợp từ công thức và ghi chú, chờ người kiểm tra duyệt. Phần này không thuộc phạm vi đo.

**Phần được đo.** Với mỗi câu hỏi, hệ thống tìm theo nghĩa trên RAG và theo từ khoá trên cả RAG lẫn từng ô DB, rồi trả về 10 kết quả. Một kết quả được tính đúng khi nó dẫn về ô chứa đáp án gốc.

**Bộ câu hỏi.**

- Hai bộ, 25 và 27 câu, do một mô hình AI khác soạn chỉ từ file gốc và cố định trước khi chạy.
- Mỗi câu có đáp án gốc gồm giá trị và vị trí (sheet và ô trong Excel, trang trong PDF và scan), đã kiểm lại trên file gốc.
- Mỗi câu được tìm trên cả 3 bản. Bản scan của một tài liệu thiếu trang chứa đáp án của 2 câu, nên tổng là 154 lần tìm.

**Sáu nhóm câu hỏi, mỗi nhóm một ví dụ.** Thứ hạng là vị trí của ô đáp án trong 10 kết quả, ghi “chưa xếp hạng lại → sau xếp hạng lại”.

- **Đúng tên hoặc mã (11 câu).** 「料金表で、引火性廃油の最低料金はいくら？」 (Phí tối thiểu của dầu thải dễ cháy?) Đáp án 15000, sheet 料金表 ô F14. Thứ hạng: Excel 9 → 1, PDF 7 → 1, scan 8 → 1.
- **Diễn đạt khác (12 câu).** 「大型の不用品を運び出してもらった作業の単価はいくら？」 (Đơn giá chở đồ bỏ cỡ lớn?) Đáp án 8500 ở dòng 粗大ゴミ搬出. Cả ba bản: không thấy → 1.
- **Hàng nằm sâu (5 câu).** 「ファンベルトの適合車種がコンパクト 2017- のものの品番は？」 (Mã dây curoa quạt cho xe コンパクト 2017-?) Đáp án BLT-4806, hàng 46 trong 60 hàng. Thứ hạng: Excel không thấy → 1, PDF 2 → 1, scan 2 → 1.
- **Thông tin đầu tài liệu (9 câu).** 「見積No EV-25-005 の担当者は誰？」 (Người phụ trách báo giá EV-25-005?) Đáp án 千葉, sheet No.005 ô F5. Excel 1 → 1; PDF và scan không thấy (mục 4).
- **Ghi chú, điều kiện (6 câu).** 「産廃の収集って土曜日にもお願いできる？」 (Có thu gom vào thứ Bảy không?) Đáp án 土曜は追加料金（1回 8,000円）で対応. Thứ hạng: Excel 6 → 1, PDF 4 → 1, scan 4 → 1.
- **Liệt kê (9 câu).** 「2名で対応する作業を全部教えて。」 (Mọi việc cần 2 người làm?) Đáp án gồm 3 việc. Cả ba bản chỉ tìm ra 1 trong 3 việc.

Danh sách đủ 52 câu nằm ở tab **Phụ lục: 52 câu hỏi**.

**Chỉ số** (tính cho từng lần tìm, rồi lấy trung bình trên 154 lần tìm):

| Chỉ số | Ý nghĩa |
|---|---|
| Hit rate@k | Tỉ lệ lần tìm có ô đáp án trong k kết quả đầu |
| Recall@10 | Tỉ lệ số đáp án tìm ra trong 10 kết quả đầu; khác Hit rate ở câu liệt kê |
| MRR@10 | Trung bình của 1 chia cho thứ hạng đáp án đầu tiên: đứng đầu được 1, đứng thứ 9 được 0,11 |
| nDCG@10 | Cao khi mọi đáp án nằm ở các vị trí đầu; tối đa là 1 |
| Đúng bảng@10 | Kết quả thuộc đúng bảng chứa đáp án, chưa cần đúng hàng |

## 2. Kết quả

**Chỉ số tổng** (154 lần tìm):

| Chỉ số | Chưa xếp hạng lại | Sau xếp hạng lại |
|---|---|---|
| Hit rate@1 | 0,34 | 0,62 |
| Hit rate@10 | 0,73 | 0,85 |
| Recall@10 | 0,70 | 0,81 |
| MRR@10 | 0,47 | 0,69 |
| nDCG@10 | 0,44 | 0,67 |
| Đúng bảng@10 | 0,91 | 0,95 |

- Precision@10 chỉ đạt 0,09 → 0,13, vì mỗi câu trung bình chỉ có khoảng 2 kết quả đúng trong toàn bộ dữ liệu.
- Tốc độ trung bình là 0,7 giây mỗi câu hỏi, gồm cả bước xếp hạng lại.

**Theo nhóm câu hỏi** (sau xếp hạng lại; đáp ứng khi Hit rate@10 từ 0,9, đáp ứng phần lớn khi từ 0,8):

| Nhóm | Hit rate@10 | Mức đáp ứng |
|---|---|---|
| Đúng tên hoặc mã | 1,00 | Đáp ứng |
| Ghi chú, điều kiện | 0,94 | Đáp ứng |
| Diễn đạt khác | 0,86 | Đáp ứng phần lớn |
| Thông tin đầu tài liệu | 0,81 | Đáp ứng phần lớn |
| Liệt kê | 0,73 (Recall@10 0,49) | Một phần |
| Hàng nằm sâu | 0,67 | Một phần |

**Theo bản tài liệu** (sau xếp hạng lại):

| Bản | Hit rate@1 | Hit rate@10 | MRR@10 |
|---|---|---|---|
| Excel | 0,71 | 0,81 | 0,74 |
| PDF chữ | 0,58 | 0,88 | 0,66 |
| Scan | 0,56 | 0,86 | 0,66 |

Bản Excel có nhiều lần đáp án đứng đầu nhất, nhưng thấp hơn ở 10 kết quả đầu vì 3 đáp án Excel không có trong đoạn chữ nào (mục 4). Bản scan gần bằng bản PDF chữ.

## 3. So sánh phương án

| Phương án | Hit rate@1 | Hit rate@10 | MRR@10 |
|---|---|---|---|
| Nghĩa + từ khoá, xếp hạng lại (chọn) | 0,62 | 0,85 | 0,69 |
| Mỗi hàng bảng một đoạn, xếp hạng lại, gộp theo bảng | 0,64 | 0,84 | 0,72 |
| Mỗi hàng bảng một đoạn | 0,41 | 0,82 | 0,53 |
| Nghĩa + từ khoá, chưa xếp hạng lại | 0,34 | 0,73 | 0,47 |

Phương án thứ hai ngang phương án được chọn: chênh lệch 4–5 lần tìm nằm trong mức dao động của một lần chạy. Tuy vậy, ở phương án này câu liệt kê giảm còn Recall@10 0,26 và số đoạn chữ tăng 3–5 lần.

## 4. Lỗi còn lại

23/154 lần tìm không có ô đáp án trong 10 kết quả đầu, chia thành 7 loại:

- **Liệt kê theo điều kiện.** Câu “mã vật liệu cách nhiệt có giá trên 8.000 yên” không tìm ra mã nào, vì tìm kiếm không lọc được theo số. Hướng xử lý: tìm ra bảng, rồi lọc trên DB theo cột và điều kiện.
- **Mã viết liền với chữ.** Câu hỏi viết 「取引先コード001766」, nên từ khoá tìm cả cụm và không ra hàng có mã 001766. Hướng xử lý: tách mã và số khỏi chữ đứng trước khi tìm.
- **Đáp án Excel không có trong đoạn chữ nào.** 夜間割増 nằm trong hộp chữ của sheet; 森下 và RF-25-1051 bị lưu thành tên cột. Hướng xử lý: đọc chữ trong hộp chữ, gắn cờ bảng có tên cột là số hoặc mã.
- **Nhãn và giá trị ở hai trang PDF.** Mã BAT-9331 ở trang 2, đơn giá ở trang 4; bản Excel tìm đúng, bản PDF và scan không. Hướng xử lý: nối phần đầu tài liệu và bảng bị cắt ngang qua trang trước khi lưu.
- **Từ gần nghĩa.** Câu hỏi dùng 羽毛 (lông vũ), file ghi ダウン, nên hàng 羽毛布団 được xếp trên hàng ダウンジャケット. Hướng xử lý: thêm từ đồng nghĩa của ngành vào cấu hình ngành.
- **Khối đầu tài liệu bị xếp thấp.** Số hoá đơn INV-2510-0087 đứng thứ 1 trước khi xếp hạng lại, nhưng ra khỏi 10 kết quả sau đó (bản Excel). Hướng xử lý: giữ khối chứa nhãn mà câu hỏi nhắc tới.
- **Đoạn tóm tắt chỉ chép vài hàng đầu.** Dòng 鍵の紛失 của bảng liên hệ khẩn cấp không có trong đoạn tóm tắt, nên bản Excel và scan không tìm ra. Hướng xử lý: tìm ra bảng, rồi đọc mọi hàng của bảng đó trong DB.

## 5b. Các bước của phương án

1. Tìm theo nghĩa (bge-m3) trên RAG, và tìm theo từ khoá trên RAG và từng ô DB.
2. Gộp hai danh sách theo thứ hạng; bge-reranker-v2-m3 chấm lại và xếp lại 50 kết quả đầu.
3. Mỗi kết quả dẫn về ô gốc trong DB; con số để trả lời lấy từ ô đó.

## 5c. Tài nguyên

bge-m3 và bge-reranker-v2-m3 chạy trên LocalAI; tìm theo từ khoá bằng SQLite; không dùng LLM.

# Phụ lục: 52 câu hỏi

**Cách đọc ba cột Excel, PDF, Scan.** Mỗi câu hỏi được tìm ba lần: trên bản Excel, bản PDF và bản scan của cùng tài liệu. Ô trong bảng cho biết ô đáp án đứng thứ mấy trong 10 kết quả, theo dạng “chưa xếp hạng lại → sau xếp hạng lại”.

- “thứ 1”: ô đáp án đứng đầu. “không thấy”: ô đáp án không có trong 10 kết quả.
- Câu liệt kê ghi thêm số đáp án tìm được trong 10 kết quả sau xếp hạng lại, ví dụ “(1/3)” là tìm ra 1 trong 3 mục.
- “không có bản scan”: bản scan của tài liệu chỉ có 12 trang đầu, không chứa trang có đáp án.
- “†”: kết quả được tính đúng chỉ là đoạn chữ liệt kê cả cột số tiền mà không có tên hàng.
- Số thứ tự câu giữ như bản gốc; các câu thuộc 3 tài liệu có nội dung không phải tiếng Nhật đã được bỏ.

## Bộ 1 (25 câu)

| Câu | Nhóm | Tài liệu | Câu hỏi | Đáp án gốc | Vị trí | Excel | PDF | Scan |
|---|---|---|---|---|---|---|---|---|
| q01 | Thông tin đầu tài liệu | hoá đơn bán sỉ thực phẩm | ことぶき亭さん宛ての10月分の請求書、請求書番号って何番だっけ？ (Hoá đơn tháng 10 gửi ことぶき亭 có số hoá đơn là gì?) | INV-2510-0087 | sheet 請求書, ô I4; PDF/scan tr. 1 | thứ 2 → thứ 5 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q02 | Liệt kê | bảng giá khách sạn thú cưng | ペットホテルで、宿泊とは別に追加で頼めるオプションって何がある？全部教えて。 (Ngoài lưu trú, có thể đặt thêm những dịch vụ tùy chọn nào? Liệt kê hết.) | シャンプー; お迎え送迎; 投薬 | sheet 料金表, ô B10, B11, B12; tr. 1 | thứ 7 (1/3) → thứ 1 (3/3) | không thấy → thứ 2 (3/3) | không thấy → thứ 2 (3/3) |
| q03 | Hàng nằm sâu | danh mục mã phụ tùng ô tô | 品番 BAT-9331 の標準単価はいくら？ (Đơn giá chuẩn của mã hàng BAT-9331 là bao nhiêu?) | 19800 (PDF/scan in ¥19,800) | sheet 品番マスタ, ô F51 (dòng dữ liệu thứ 50); giá ở tr. 4, mã ở tr. 2 | thứ 4 → thứ 1 | không thấy → không thấy | không thấy → không thấy |
| q04 | Thông tin đầu tài liệu | đơn đặt hàng gia công kim loại tấm | 桐ヶ丘精密板金さん宛ての注文書、注文番号は何番？ (Đơn đặt hàng gửi công ty Kirigaoka có số đơn là gì?) | PO-2025-0418 | sheet 注文書, ô B3; tr. 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q05 | Đúng tên hoặc mã | sổ tay quy trình chăm sóc tại nhà | 訪問介護の手順書で、「緊急時対応」の備考欄には何て書いてある？ (Ở bước "xử lý khẩn cấp", cột ghi chú viết gì?) | AED設置場所を事前確認 | sheet 手順一覧, ô J21; tr. 3 | thứ 3 → thứ 1 | thứ 3 → thứ 1 | thứ 2 → thứ 1 |
| q07 | Ghi chú, điều kiện | quy định vệ sinh nhà máy thực phẩm | 食品工場の衛生関係の記録って、何年間取っておかないといけない？ (Hồ sơ vệ sinh phải lưu giữ bao nhiêu năm?) | …製造日から2年間保存する。 (lưu 2 năm kể từ ngày sản xuất) | sheet 衛生管理規程, ô D15 (Điều 10); tr. 3 | thứ 3 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q09 | Diễn đạt khác | sổ tay cư dân chung cư cho thuê | 入居者さんが部屋のキーを落としちゃったとき、どこに電話すればいい？番号を教えて。 (Cư dân làm rơi chìa khoá phòng thì gọi số nào?) | 000-555-6666 (dòng 鍵の紛失) | sheet 入居のしおり, ô X20; tr. 1 | không thấy → không thấy | thứ 9 → thứ 1 | không thấy → không thấy |
| q10 | Thông tin đầu tài liệu | báo giá cho thuê thiết bị sự kiện (12 báo giá) | 若葉台スポーツクラブさんの記念式典の機材レンタル見積（EV-25-007）、見積日はいつ？ (Báo giá EV-25-007 lập ngày nào?) | 2025-07-26 (PDF in 2025/7/26) | sheet No.007, ô F3; PDF tr. 16 | thứ 1 → thứ 1 | thứ 9 → thứ 9 | không có bản scan |
| q11 | Liệt kê | danh mục sản phẩm cửa hàng nhạc cụ | 楽器店の商品マスタで、入荷予定が「未定」になっている商品を全部挙げて。 (Liệt kê mọi sản phẩm có ngày nhập hàng là "chưa định".) | エレキギター ST-300; フルート FL-300; クラリネット CL-150; リード アルトサックス 10枚 | sheet ギター D5, 管楽器 D6 và D7, 周辺機器 D12; tên ở tr. 2, 4, 4, 6 | thứ 7 (2/4) → thứ 1 (4/4) | thứ 10 (1/4) → thứ 8 (3/4) | thứ 10 (1/4) → thứ 8 (3/4) |
| q12 | Diễn đạt khác | FAQ lễ tân phòng khám nha khoa | 歯医者さんに車で行く患者さんがいるんだけど、停めるところってある？ (Bệnh nhân đi ô tô có chỗ đỗ xe không?) | 医院裏に3台分あります… (có 3 chỗ sau phòng khám) | sheet FAQ, ô D14; tr. 2 | thứ 1 → thứ 1 | thứ 1 → thứ 3 | thứ 1 → thứ 3 |
| q13 | Diễn đạt khác | bảng giá và quy định tiệm giặt | 羽毛入りの冬物アウターを急ぎ仕上げでクリーニングに出すと、いくらかかる？ (Giặt gấp áo khoác mùa đông nhồi lông vũ hết bao nhiêu?) | 4460 (ダウンジャケット, giá giặt gấp; PDF/scan 4,460) | sheet 料金表, ô E9; tr. 1 | không thấy → không thấy | không thấy → không thấy | không thấy → không thấy |
| q14 | Liệt kê | báo giá cho thuê thiết bị sự kiện | 北町自治会さんの防災訓練のレンタル見積に入っている機材を全部教えて。 (Liệt kê mọi thiết bị trong báo giá cho buổi diễn tập phòng chống thiên tai của hội dân phố Kitamachi.) | トランシーバー; スクリーン 120インチ; テント 2間×3間; PAスピーカー（ペア）; 発電機 2.8kVA | sheet No.009, ô A10–A14; PDF tr. 19 | không thấy → không thấy (0/5) | không thấy → thứ 9 (5/5) | không có bản scan |
| q15 | Ghi chú, điều kiện | sổ tay cư dân chung cư cho thuê | マンションの宅配ボックスに届いた荷物、何時間以内に取り出さないといけない決まり？ (Hàng trong tủ nhận hàng phải lấy ra trong bao nhiêu giờ?) | 48時間以内 | sheet 入居のしおり, ô B23 (mục 2); tr. 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q16 | Đúng tên hoặc mã | chi tiết hoá đơn vệ sinh tòa nhà | ビル清掃の10月分請求で、ブラインド清掃の金額はいくら？ (Trong hoá đơn tháng 10, tiền vệ sinh rèm lá là bao nhiêu?) | 25200 (PDF/scan 25,200) | sheet 請求明細, ô F6; số ở tr. 2, tên hàng ở tr. 1 | không thấy → thứ 1 | thứ 1† → thứ 3† | thứ 1† → thứ 3† |
| q17 | Thông tin đầu tài liệu | báo giá sửa nhà (3 báo giá) | 二宮様のキッチン入替工事の見積、見積番号は何番？ (Báo giá thay bếp cho ông/bà Ninomiya có số báo giá là gì?) | RF-25-1051 | sheet 見積_キッチン, ô AC5; tr. 2 | không thấy → không thấy | thứ 3 → thứ 5 | thứ 3 → thứ 5 |
| q18 | Đúng tên hoặc mã | hoá đơn bán sỉ thực phẩm | 食品卸の請求書で、揚げ油 16.5kg の単価はいくら？ (Đơn giá dầu chiên 16,5 kg là bao nhiêu?) | 7480 (PDF/scan 7,480) | sheet 請求書, ô G26; tr. 1 | thứ 1 → thứ 1 | thứ 2 → thứ 1 | thứ 2 → thứ 1 |
| q19 | Hàng nằm sâu | danh sách khách hàng sỉ rượu | 酒類卸の取引先一覧で、取引先コード001766 のお店の名前は？ (Cửa hàng có mã khách hàng 001766 tên là gì?) | 朔楓酒場 本店 | sheet 取引先一覧, ô B50 (dòng dữ liệu thứ 46); tr. 2 | không thấy → không thấy | không thấy → không thấy | không thấy → không thấy |
| q20 | Diễn đạt khác | FAQ lễ tân phòng khám nha khoa | 歯医者さんって家まで来て診てくれるみたいだけど、どのくらいの範囲まで来てもらえる？ (Nha sĩ đến khám tại nhà trong phạm vi bao xa?) | 半径16km以内 | sheet FAQ, ô D16; tr. 2 (câu hỏi ở tr. 1) | thứ 5 → thứ 1 | thứ 2 → thứ 1 | thứ 2 → thứ 1 |
| q21 | Đúng tên hoặc mã | bảng giá vật liệu xây dựng | 建材の価格表で、IN-XPS50 の一般向け税込価格はいくら？ (Giá đã gồm thuế cho khách thường của mã IN-XPS50 là bao nhiêu?) | 9856 (PDF/scan 9,856) | sheet 価格表, ô G28; tr. 1 | không thấy → thứ 1 | thứ 5 → thứ 1 | thứ 6 → thứ 1 |
| q22 | Liệt kê | sổ tay quy trình chăm sóc tại nhà | 訪問介護の手順で、2名で対応することになっている作業を全部教えて。 (Liệt kê mọi công việc phải làm 2 người.) | 入浴介助（一般浴）; 移乗介助; 緊急時対応 | sheet 手順一覧, ô C8, C10, C21 (cột 2名対応 = TRUE); tr. 3 | không thấy → thứ 7 (1/3) | không thấy → thứ 9 (1/3) | không thấy → thứ 9 (1/3) |
| q23 | Đúng tên hoặc mã | bảng phí xử lý chất thải công nghiệp | 産廃の料金表で、がれき類を収集運搬込みで頼むと単価はいくら？ (Đơn giá xà bần khi gồm cả thu gom vận chuyển là bao nhiêu?) | 9800 (PDF/scan 9,800) | sheet 料金表, ô E13; tr. 1 | thứ 5 → thứ 1 | thứ 5 → thứ 1 | thứ 6 → thứ 1 |
| q24 | Ghi chú, điều kiện | bảng phí xử lý chất thải công nghiệp | 産廃の収集って土曜日にもお願いできる？何か条件ある？ (Có thu gom vào thứ Bảy không? Điều kiện gì?) | 土曜は追加料金（1回 8,000円）で対応 | sheet 注意事項, ô B6; tr. 5 | thứ 6 → thứ 1 | thứ 4 → thứ 1 | thứ 4 → thứ 1 |
| q27 | Diễn đạt khác | chi tiết hoá đơn vệ sinh tòa nhà | ビル清掃の請求で、便器にこびりついた石みたいな黄ばみを落とす作業はいくら請求されてる？ (Việc tẩy lớp cặn vàng cứng như đá trong bồn cầu bị tính bao nhiêu?) | 21000 (dòng トイレ尿石除去; PDF/scan 21,000) | sheet 請求明細, ô F8; số ở tr. 2 | không thấy → thứ 1 | thứ 1† → thứ 3† | thứ 1† → thứ 3† |
| q28 | Diễn đạt khác | bảng giá và quy định tiệm giặt | クリーニングに出した服をなかなか受け取りに行けない場合、お店で何日くらい置いといてもらえる？ (Nếu chưa đến lấy đồ được, tiệm giữ đồ bao nhiêu ngày?) | 90 (dòng 保管期限（日）) | sheet 規定, ô C7; tr. 4 | thứ 1 → thứ 1 | thứ 2 → thứ 4 | thứ 4 → thứ 4 |
| q29 | Diễn đạt khác | bảng dự toán công trình điện | 北町の店舗改装の電気工事、職人さんの人件費は合計でいくらになってる？ (Tổng chi phí nhân công thợ của công trình điện cải tạo cửa hàng ở Kitamachi là bao nhiêu?) | 481200 (労務費計; PDF/scan 481,200) | sheet 積算, ô I9 (lặp ở B26); tr. 2 (lặp ở tr. 1) | thứ 2 → thứ 2 | thứ 2 → thứ 2 | thứ 2 → thứ 2 |

## Bộ 2 (27 câu)

| Câu | Nhóm | Tài liệu | Câu hỏi | Đáp án gốc | Vị trí | Excel | PDF | Scan |
|---|---|---|---|---|---|---|---|---|
| q01 | Đúng tên hoặc mã | bảng giá khách sạn thú cưng | 犬の「超大型」って、1泊いくらでしたっけ？ (Chó cỡ "siêu lớn" ở 1 đêm giá bao nhiêu?) | 9000 (PDF/scan 9,000) | sheet 料金表, ô D6; tr. 1 | thứ 2 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q02 | Đúng tên hoặc mã | báo giá sửa nhà (3 báo giá) | 見積番号 RF-25-1051 の工事場所はどこ？ (Báo giá số RF-25-1051 thi công ở đâu?) | 白鷺市本町1-14-2 | sheet 見積_キッチン, ô B10; tr. 2 | thứ 3 → thứ 2 | thứ 5 → thứ 4 | thứ 5 → thứ 2 |
| q03 | Thông tin đầu tài liệu | sổ tay cư dân chung cư | 入居のしおりの発行日はいつ？ (Sổ tay cư dân phát hành ngày nào?) | 令和7年4月1日 | sheet 入居のしおり, ô B50; tr. 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q04 | Diễn đạt khác | hỏi đáp lễ tân phòng khám nha | 診察の日を取り消したり別の日に動かしたいとき、いつまでに電話すればいい？ (Muốn huỷ hoặc dời ngày khám thì phải gọi trước khi nào?) | 前日の診療終了時刻 | sheet FAQ, ô D3; tr. 2 | thứ 1 → thứ 1 | thứ 2 → thứ 1 | thứ 2 → thứ 1 |
| q05 | Đúng tên hoặc mã | danh mục hàng cửa hàng nhạc cụ | 商品コード 0100007 の販売価格はいくら？ (Mã hàng 0100007 giá bán bao nhiêu?) | 83600 (PDF/scan 83,600) | sheet ギター, ô G10; tr. 3 | thứ 6 → thứ 1 | thứ 4 → thứ 4 | thứ 2 → thứ 4 |
| q06 | Thông tin đầu tài liệu | đơn đặt hàng gia công kim loại tấm | 注文番号 PO-2025-0418 の注文書で、発注元の担当者は誰？ (Đơn PO-2025-0418, người phụ trách bên đặt hàng là ai?) | 森下 | sheet 注文書, ô H4; tr. 2 | không thấy → không thấy | thứ 2 → thứ 2 | thứ 2 → thứ 2 |
| q08 | Diễn đạt khác | bảng kê phí vệ sinh toà nhà | 大型の不用品を運び出してもらった作業の単価はいくら？ (Đơn giá của việc chở đồ bỏ cỡ lớn đi là bao nhiêu?) | 8500 (PDF/scan 8,500) | sheet 請求明細, ô E11; tr. 1 | không thấy → thứ 1 | không thấy → thứ 1 | không thấy → thứ 1 |
| q09 | Hàng nằm sâu | danh mục mã phụ tùng ô tô (60 hàng) | LEDヘッドランプバルブ H4 で、適合車種がコンパクト 2017- の品番は？ (Bóng đèn pha LED H4 dùng cho xe "コンパクト 2017-" có mã gì?) | LMP-4144 | sheet 品番マスタ, ô A48; tr. 2 | thứ 2 → thứ 1 | thứ 2 → thứ 1 | thứ 1 → thứ 1 |
| q10 | Liệt kê | bảng kê phí vệ sinh toà nhà | 請求明細で、単価が3万円を超えている作業を全部教えて。 (Liệt kê mọi việc có đơn giá trên 30.000 yên.) | 床洗浄ワックス 1F; 床洗浄ワックス 2F; 排水管高圧洗浄 | sheet 請求明細, ô B3, B4, B9; tr. 1 | thứ 1 → thứ 1 (2/3) | thứ 1 → thứ 1 (2/3) | thứ 1 → thứ 1 (2/3) |
| q11 | Diễn đạt khác | sổ tay cư dân chung cư | 部屋を出ていくときは、何か月前までに管理会社へ知らせる必要がある？ (Khi chuyển đi phải báo công ty quản lý trước mấy tháng?) | 1か月前 | sheet 入居のしおり, ô B42; tr. 1 | thứ 1 → thứ 1 | thứ 2 → thứ 1 | thứ 1 → thứ 1 |
| q12 | Hàng nằm sâu | danh mục mã phụ tùng ô tô (60 hàng) | 品番マスタで、ファンベルトの適合車種がコンパクト 2017- のものの品番は？ (Dây curoa quạt dùng cho xe "コンパクト 2017-" có mã gì?) | BLT-4806 | sheet 品番マスタ, ô A47; tr. 2 | không thấy → thứ 1 | thứ 2 → thứ 1 | thứ 2 → thứ 1 |
| q13 | Liệt kê | bảng giá xử lý rác công nghiệp | 産廃の料金表で、最低料金が8,000円以上の廃棄物の種類を全部挙げて。 (Liệt kê mọi loại rác có phí tối thiểu từ 8.000 yên.) | 廃酸; 廃アルカリ; 引火性廃油; 感染性廃棄物 | sheet 料金表, ô B8, B9, B14, B15; tr. 1 | thứ 2 → thứ 1 (3/4) | thứ 1 → thứ 1 (3/4) | thứ 2 → thứ 1 (3/4) |
| q14 | Đúng tên hoặc mã | bảng giá xử lý rác công nghiệp | 料金表で、引火性廃油の最低料金はいくら？ (Dầu thải dễ cháy có phí tối thiểu bao nhiêu?) | 15000 (PDF/scan 15,000) | sheet 料金表, ô F14; tr. 1 | thứ 9 → thứ 1 | thứ 7 → thứ 1 | thứ 8 → thứ 1 |
| q15 | Liệt kê | bảng giá vật liệu xây dựng | 断熱材のうち、一般向けの税込価格が8,000円を超えるものの品番を全部教えて。 (Trong nhóm vật liệu cách nhiệt, liệt kê mã có giá khách lẻ đã gồm thuế trên 8.000 yên.) | IN-XPS30; IN-XPS50; IN-PF45 | sheet 価格表, ô A27, A28, A29; tr. 1 | không thấy → không thấy (0/3) | không thấy → không thấy (0/3) | không thấy → không thấy (0/3) |
| q16 | Hàng nằm sâu | danh sách khách hàng bán buôn rượu (80 hàng) | 取引先一覧で、灯凪酒場 本店 の郵便番号は？ (Mã bưu điện của khách 灯凪酒場 本店 là gì?) | 181-7893 | sheet 取引先一覧, ô D75; tr. 2 | thứ 2 → thứ 1 | thứ 2 → thứ 1 | thứ 2 → thứ 1 |
| q17 | Diễn đạt khác | quy trình chăm sóc tại nhà | 利用者の目薬を手伝ってよいのは、どういうときだけ？ (Chỉ khi nào mới được giúp người dùng nhỏ thuốc mắt?) | 看護師の指示がある場合のみ | sheet 手順一覧, ô J12; tr. 3 | thứ 7 → thứ 1 | thứ 7 → thứ 1 | thứ 7 → thứ 1 |
| q18 | Đúng tên hoặc mã | quy định vệ sinh nhà máy thực phẩm | 衛生管理規程の表3で、冷凍庫の下限は何℃？ (Theo bảng 3, mức dưới của tủ đông là bao nhiêu độ?) | -25 | sheet 衛生管理規程, ô B32; tr. 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q19 | Ghi chú, điều kiện | đơn đặt hàng gia công kim loại tấm | 注文書の取引条件では、支払いはどうなっている？ (Theo điều kiện giao dịch, thanh toán thế nào?) | 月末締め翌月末払い | sheet 注意事項, ô B7; tr. 4 | thứ 1 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q20 | Thông tin đầu tài liệu | hoá đơn bán buôn thực phẩm | ことぶき亭宛ての10月分の請求書の番号は？ (Số hoá đơn tháng 10 gửi ことぶき亭 là gì?) | INV-2510-0087 | sheet 請求書, ô I4; tr. 1 | thứ 1 → không thấy | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q21 | Liệt kê | quy trình chăm sóc tại nhà | 訪問介護の手順で、2名で対応するものの作業名を全部教えて。 (Liệt kê mọi việc cần 2 người làm.) | 入浴介助; 移乗介助; 緊急時対応 | sheet 手順一覧, ô C8, C10, C21; tr. 3 | không thấy → thứ 6 (1/3) | không thấy → thứ 6 (1/3) | không thấy → thứ 8 (1/3) |
| q22 | Thông tin đầu tài liệu | báo giá thuê thiết bị sự kiện (12 báo giá) | 見積No EV-25-005 の担当者は誰？ (Người phụ trách báo giá EV-25-005 là ai?) | 千葉 | sheet No.005, ô F5; tr. 12 | thứ 1 → thứ 1 | không thấy → không thấy | không thấy → không thấy |
| q23 | Ghi chú, điều kiện | bảng dự toán công trình điện | 夜に作業する場合、労務費はどう扱われる？ (Nếu làm ban đêm thì chi phí nhân công tính thế nào?) | 夜間割増 | sheet 積算, trong hộp chữ "注記" (không nằm trong ô); tr. 2 | không thấy → không thấy | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q25 | Ghi chú, điều kiện | bảng giá vật liệu xây dựng | 建材の注文で、配送が無料になる条件は？ (Đặt vật liệu thế nào thì được miễn phí giao hàng?) | 市内配送無料 | sheet 価格表, ô A37; tr. 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q26 | Đúng tên hoặc mã | danh mục hàng cửa hàng nhạc cụ | アルトサックス AS-500 の定価はいくら？ (Giá niêm yết của kèn alto sax AS-500 là bao nhiêu?) | 168000 (PDF/scan 168,000) | sheet 管楽器, ô E4; tr. 5 | thứ 1 → thứ 1 | thứ 2 → thứ 2 | thứ 3 → thứ 3 |
| q27 | Diễn đạt khác | bảng giá và quy định tiệm giặt | 取りに行かずに放置した洗濯物は、何日たつと店側で片付けられてしまうことがある？ (Đồ giặt bỏ không lấy sau bao nhiêu ngày thì tiệm có thể xử lý?) | 90 | sheet 規定, ô C7; tr. 4 | không thấy → thứ 1 | không thấy → thứ 1 | không thấy → thứ 2 |
| q29 | Thông tin đầu tài liệu | báo giá sửa nhà (3 báo giá) | 外壁塗装工事（第２期）の見積書の担当者は誰？ (Người phụ trách báo giá sơn tường ngoài (giai đoạn 2) là ai?) | 大森 (in là 担当：大森) | sheet 見積_外壁, ô U8; tr. 3 | thứ 1 → thứ 1 | thứ 1 → thứ 1 | thứ 1 → thứ 1 |
| q30 | Liệt kê | bảng giá và quy định tiệm giặt | クリーニングで、仕上がりまで10日以上かかる品目は何？ (Món nào cần từ 10 ngày trở lên mới giặt xong?) | 着物（正絹）; 羽毛布団（シングル）; ぬいぐるみ | sheet 料金表, ô C11, C13, C15; tr. 1 | không thấy → không thấy (0/3) | không thấy → không thấy (0/3) | không thấy → không thấy (0/3) |
