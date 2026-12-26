# Trang tra cứu lịch khám bác sĩ – Hoàn Mỹ Sài Gòn

## Các file trong gói

| File | Dùng để |
|---|---|
| `index.html` | Trang hoàn chỉnh, đã chứa sẵn lịch tuần 07/12 – 13/12/2026. Chỉ cần đưa file này lên hosting là chạy được. |
| `logo-hoan-my-sai-gon.svg` | Logo ngang dạng vector, dùng ở chỗ khác nếu cần. |
| `cong-cu/parse.py` | Đọc file Excel lịch tuần, xuất ra `schedule.json`. |
| `cong-cu/template.html` | Khung trang. Muốn sửa giao diện hoặc chữ thì sửa file này. |
| `cong-cu/build.py` | Ghép `schedule.json` vào `template.html` để tạo lại `index.html`. |
| `cong-cu/schedule.json` | Dữ liệu lịch tuần hiện tại, đã chuyển từ Excel. |

## Đưa lên website

`index.html` là một file duy nhất, không cần server hay database. Bạn có thể:

- Tải lên hosting hoặc website có sẵn, ví dụ `benhvien.vn/lich-kham/index.html`.
- Hoặc dùng dịch vụ miễn phí như Netlify, Vercel hay GitHub Pages: kéo thả thư mục là có link.
- Hoặc nhúng vào trang khác bằng iframe:
  `<iframe src="/lich-kham/index.html" style="width:100%;height:100vh;border:0"></iframe>`

Trang cần Internet để tải font chữ Be Vietnam Pro từ Google Fonts. Nếu không có mạng, trang vẫn chạy nhưng dùng font của máy.

## Cập nhật lịch mỗi tuần

Máy cần có Python 3 và thư viện openpyxl (cài bằng `pip install openpyxl`). Sau đó:

```
cd cong-cu
python3 parse.py "duong-dan/lich-tuan-moi.xlsx" schedule.json
python3 build.py
```

Lệnh trên tạo lại `index.html` ở thư mục ngoài. Tải file mới lên đè file cũ là xong.

File Excel mới phải **giữ đúng mẫu** như hiện nay. Cụ thể:

- Tên sheet giữ nguyên: `PK 245`, `L12`, `TT TẦNG M`, `PHÒNG KHÁM`.
- Dòng 3 có ngày bắt đầu tuần (công thức `=DATE(...)`), dòng 4 có "Thứ Hai … Chủ Nhật".
- Ô gộp qua 2 dòng Sáng và Chiều được hiểu là bác sĩ khám cả ngày.
- Các chữ `OFF`, `RT`, `ĐI HỌC`, `PHÉP` được hiểu là không khám.
- Các sheet có tên khác (ví dụ "BẢN CẬP NHẬT…") sẽ bị bỏ qua.

Nếu thêm sheet hoặc khu khám mới, sửa bảng `LOC` ở đầu `parse.py`. Nếu thêm chuyên khoa mới, sửa bảng `SPEC` trong cùng file.

## Về trợ lý gợi ý khám (nút góc phải)

Trên website riêng, trợ lý chạy bằng **bộ từ khóa triệu chứng có sẵn** trong trang, gọi là bảng `RULES` trong `template.html`. Bộ này không cần AI, không tốn phí, ai vào cũng dùng được. Muốn thêm triệu chứng thì thêm từ khóa (viết không dấu) vào bảng đó.

Phần gọi AI Claude chỉ hoạt động khi trang mở trên claude.ai. Muốn có AI trên website riêng, cần một server nhỏ gọi Claude API bằng API key của bệnh viện. Key phải nằm trên server, không được đặt trong file HTML, vì ai xem trang cũng đọc được.

Dòng lưu ý "chỉ là gợi ý tham khảo" và hotline 1800 6381 luôn hiện dưới khung chat. Khi khách mô tả dấu hiệu cấp cứu, trợ lý khuyên gọi Cấp cứu Hoàn Mỹ Sài Gòn (028) 3995 9860 (hoặc 115) hoặc đến khoa Cấp cứu. Muốn đổi số: sửa ER_TEL và ER_TXT trong cong-cu/template.html rồi chạy lại build.py.

## Nhạc nền
- Bài đang dùng: **Hành khúc Hoàn Mỹ** (Phan Ngọc Luân), file `nhac-nen.mp3`.
- Khi đưa trang lên mạng phải tải **cả `index.html` lẫn `nhac-nen.mp3`** vào cùng một thư mục. Thiếu file nhạc thì trang tự phát nhạc piano nhẹ có sẵn.
- Muốn đổi bài: thay file `nhac-nen.mp3` bằng bài khác, giữ nguyên tên file.
- Muốn chỉnh âm lượng: trong `cong-cu/template.html` sửa `VOL=20` (0–100), rồi chạy lại `build.py`.

## Lịch Chủ nhật (file riêng)
Excel tuần thường không có đủ lịch Chủ nhật, nên lịch CN để ở `cong-cu/chu-nhat.json`.
- Mỗi Chủ nhật thêm một khối theo ngày, ví dụ `"2026-12-20": [ ... ]`, mỗi dòng gồm phòng, bác sĩ, khoa, giờ (để trống là 7h–11h30) và ghi chú.
- Có khối cho ngày nào thì trang lấy lịch CN ngày đó từ file này, bỏ lịch CN trong Excel.
- Chủ nhật chỉ khám buổi sáng ở Khu vực khám. Lầu 12, Tầng M, Gold nghỉ.
- Hoặc chụp ảnh tờ lịch CN gửi mình nhập.

## Ẩn tên bác sĩ
Repo để công khai nên tên bác sĩ được ẩn thành "BS Xxxx 01, 02…".
- `cong-cu/parse.py` có `AN_TEN = True`: mỗi lần tạo lịch từ Excel sẽ tự ẩn tên.
- `cong-cu/chu-nhat.json`: cột `bs` ghi "BS Xxxx", không ghi tên thật.
- Muốn hiện lại tên thật: đổi `AN_TEN = False` rồi chạy lại parse/build (chỉ nên làm khi repo để Private).
