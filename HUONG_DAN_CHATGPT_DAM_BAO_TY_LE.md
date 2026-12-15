# ChatGPT — Đảm bảo tỷ lệ xuất hiện (18/11/2026)

## Thiết lập

Trong **Thiết lập chạy**:

- **Bật đảm bảo tỷ lệ xuất hiện**: mặc định tắt. Khi tắt, tool chạy theo luồng hiện có.
- **Chạy lại khi dưới**: ngưỡng kích hoạt, chọn 10, 20, … 100%.
- **Tỷ lệ mục tiêu**: mức cần đạt sau kiểm tra lại, chọn 10, 20, … 100%; không thấp hơn ngưỡng kích hoạt.
- **Số vòng tối đa**: 1–100 vòng cho mỗi prompt, mặc định 3.

Ví dụ: 10 check/prompt, ngưỡng 30%, mục tiêu 70%. Prompt có 2/10 lượt Xuất hiện (20%) sẽ được kiểm tra lại các lượt chưa xuất hiện. Mỗi lượt chạy lại Xuất hiện thay thế đúng kết quả cũ; mẫu số vẫn là 10. Khi đủ 7/10, tool dừng sớm và chuyển prompt khác. Nếu một lượt thử vẫn Không xuất hiện hoặc lỗi, kết quả cũ được giữ và lần thử được ghi vào lịch sử.

Điều kiện kích hoạt là **nhỏ hơn** ngưỡng: bằng 30% sẽ không kích hoạt khi chọn ngưỡng 30%. Sau khi đã kích hoạt, prompt tiếp tục được xử lý tới mục tiêu 70%, kể cả khi tỷ lệ đã vượt ngưỡng kích hoạt 30%. Nếu muốn kiểm tra lại tất cả prompt chưa đạt 70%, đặt cả ngưỡng và mục tiêu là 70%.

Với số check không chia hết cho phần trăm, tool yêu cầu số lượt Xuất hiện tối thiểu đủ mức mục tiêu (ví dụ 3 check và mục tiêu 70% cần 3/3).

## Luồng chạy

Tool hoàn thành các check thông thường trước, sau đó kiểm tra tỷ lệ theo từng prompt. Pha đảm bảo dùng **Check / prompt** làm số lượt tối đa mỗi vòng và **Tab / batch** làm số tab mở mỗi đợt. Mỗi kết quả được lưu ngay trước khi xử lý tab kế tiếp.

Ví dụ Check / prompt = 10, Tab / batch = 10, tỷ lệ đang 70%, ngưỡng kích hoạt = 100%, mục tiêu = 100%: tool mở 10 lượt kiểm tra lại trong vòng 1. Khi có đủ 3 kết quả Xuất hiện để thay 3 lượt cũ còn thiếu, tỷ lệ lên 100%, tool đóng mọi tab còn chờ trong đợt và chuyển prompt tiếp theo. Không cần xử lý hết 10 tab. Nếu đạt ở vòng 2 hoặc vòng sau cũng dừng như vậy.

Tab đã gửi có thể đã được dịch vụ tính lượt trước khi bị đóng; đóng tab chỉ dừng xử lý phía tool. Những tab chưa được xử lý sẽ không thay dữ liệu Excel. Nếu một slot cũ đã được thay bởi kết quả trước trong cùng batch, kết quả đạt tiếp theo sẽ thay slot khác còn thiếu của cùng prompt.

Một vòng có tối đa số lượt bằng Check / prompt, kể cả chỉ còn ít slot chưa xuất hiện. Nếu Tab / batch nhỏ hơn Check / prompt, vòng được chia thành nhiều đợt tab. Dừng sớm khi đủ mục tiêu; chỉ bắt đầu vòng mới khi hết ngân sách lượt của vòng hiện tại. Các check đã Xuất hiện được giữ. Hết vòng mà vẫn chưa đủ, UI và bảng tỷ lệ ghi **Hết vòng, chưa đạt**; không báo prompt đạt giả. Mục tiêu là điều kiện chạy lại, không phải cam kết ChatGPT chắc chắn tạo ra kết quả mong muốn.

Khi gặp limit, tool dùng cơ chế đổi user hiện có. Hết user thì dừng, giữ checkpoint và ảnh backup.

## Resume

Chọn Excel kết quả ở **Resume Excel**, bật chức năng, chọn hai tỷ lệ và số vòng rồi bấm **Bắt đầu**. File checkpoint cũ chưa có thông tin đảm bảo tỷ lệ vẫn dùng được; không cần chạy lại những lượt đã Xuất hiện.

- Nếu dừng giữa vòng và giữ nguyên thiết lập, Resume tiếp tục phần còn lại của vòng đó, không tính lại từ đầu.
- Nếu lượt trước đã hết số vòng, Resume cho phép một đợt mới theo số vòng vừa chọn. Prompt từng được kích hoạt nhưng chưa đạt mục tiêu vẫn được tiếp tục, kể cả đã vượt ngưỡng kích hoạt.
- Nếu thay đổi thiết lập đảm bảo, tool đánh giá đợt mới theo thiết lập đó. Lịch sử trước vẫn được giữ.
- Tắt chức năng khi Resume thì không chạy pha đảm bảo. Quy tắc Resume thông thường vẫn áp dụng.
- Các file rất cũ không có checkpoint/JSON vẫn theo giới hạn Resume trước đây; không suy đoán dữ liệu bị thiếu từ báo cáo Excel thuần.

## Kết quả và lịch sử

Sheet **Kết quả** giữ số check cố định, hiển thị các kết quả được giữ sau thay thế. Bảng UI cập nhật đúng hàng, không cộng trùng số lượt.

Sheet **Ty_le_dam_bao** ghi số/tỷ lệ Xuất hiện trước đợt chạy lại, hiện tại, ngưỡng, mục tiêu, số vòng và trạng thái theo prompt. Tỷ lệ hiện tại là tỷ lệ của bộ kết quả đã được chọn sau chạy lại, không phải tỷ lệ trên mọi lần gửi prompt.

Sheet **Lich_su_check_lai** ghi từng lần thử, kết quả trước/sau, có thay thế hay không, URL ảnh và ảnh offline. Checkpoint ẩn/JSON lưu đủ dữ liệu kết quả cũ/mới, gồm keyword, nguồn và lỗi. Các ảnh của cả lần thử không được chọn vẫn được giữ trong thư mục backup theo prompt.

## Kiểm thử bản trước

96 bài: 94 đạt, 2 bỏ qua theo điều kiện có sẵn. Có 17 bài mới cho ngưỡng/mục tiêu, giới hạn vòng, thay thế đúng lượt, giữ lịch sử thất bại, Resume bị ngắt/hết user, checkpoint cũ, báo chưa đạt, tham số giao diện và không cộng trùng thống kê. Chưa chạy end-to-end với tài khoản ChatGPT thật.

Mở lại `dist/ToolSEO/ToolSEO.exe` hoặc dùng Setup mới trong `release` để cập nhật bản đã cài.

## Cập nhật vòng/batch 18/11/2026

Kiểm thử bổ sung xác nhận 70% lên 100% thì đóng các tab còn chờ, mỗi vòng đủ ngân sách Check / prompt, chia batch, chuyển prompt, thay đúng slot và giữ tiến độ khi bị ngắt/limit. Checkpoint đang chạy từ bản cũ được bổ sung ngân sách còn thiếu của vòng hiện tại; các lần thử đã lưu không bị phát lại.
