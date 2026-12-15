# ToolSEO v18.4.6 — Liệt kê từ khóa GPT trong Excel

## Đầu ra của GPT

Mở **Keyword Checker (GPT)**, nhập danh sách từ khóa cần tìm và chạy kiểm tra.
Nhấn **Mở Excel mới nhất** hoặc mở `GPT_Search_Result_*.xlsx`.
Trong sheet `Kết quả`:

- **Cột A:** Prompt.
- **Cột B:** URL ảnh bằng chứng theo từng lượt check.
- **Cột C:** Trạng thái (Xuất hiện / Không xuất hiện / lỗi).
- **Cột D:** Link nguồn.
- **Cột E:** `GPT - Từ khóa bắt được`.
- **Cột F:** `GPT - Số lần từng keyword`.

Ví dụ có hai lần check cùng prompt, lần đầu GPT nhắc MB 2 lần và BIDV 1 lần, lần hai không thấy keyword:

| Prompt | E — GPT - Từ khóa bắt được | F — GPT - Số lần từng keyword |
| --- | --- | --- |
| Ngân hàng nào có ứng dụng? | `1. MB, BIDV` + xuống dòng + `2. Không có` | `1. MB: 2; BIDV: 1` + xuống dòng + `2. Không có` |

Nếu một lượt check chưa xác minh được do lỗi, ghi `Chưa xác định` thay vì `Không có`.
Kết quả được ghi ngay sau mỗi lượt, trong cùng một dòng với prompt tương ứng.

## Quy tắc nhận diện

Tool dùng đúng matcher GPT hiện hữu để đếm từ khóa trong câu trả lời (không đếm lại prompt).
Không phân biệt `MB` là ngân hàng nào nếu không có trong danh sách keyword.
Chỉ đếm những keyword bạn **nhập vào UI**; không tự suy luận hoặc liệt kê toàn bộ ngân hàng trong câu trả lời.
Không thay đổi cơ chế khoanh đỏ, zoom, chụp ảnh, upload hoặc lựa chọn Chrome user.

## Kiểm thử

Chạy sau khi cài dependency:

```powershell
py -3.12 -m unittest discover -s tests -p "test_gpt_keyword_excel_v1846.py" -v
```

Bộ test dùng workbook mô phỏng; chưa kiểm chứng Chrome trực tiếp trên Windows.
