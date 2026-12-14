---
name: lich-kham-hmsg
description: Dựng và cập nhật trang tĩnh tra cứu lịch khám bác sĩ theo tuần (một file index.html) từ file Excel lịch trực, kèm lịch Chủ nhật bổ sung, trợ lý gợi ý chuyên khoa, nút Cấp cứu ngoài giờ, trang trí theo mùa, rồi đưa lên GitHub + Netlify. Dùng khi cần cập nhật lịch tuần mới, thêm hoặc đổi quy tắc hiển thị, hoặc làm một trang lịch tương tự cho đơn vị khác.
---

# lich-kham-hmsg · Trang tra cứu lịch khám bác sĩ: bảng tổng quan

## 1. Dự án gồm những gì

| Thành phần | File | Vai trò |
|---|---|---|
| Trang cho khách | `index.html` | Một file duy nhất: HTML, CSS, JS và dữ liệu nằm chung. Mở bằng trình duyệt là chạy. |
| Nhạc nền | `nhac-nen.mp3` | Đặt cạnh `index.html`. Thiếu file thì trang tự phát piano tổng hợp. |
| Đọc Excel | `cong-cu/parse.py` | Đọc file Excel lịch tuần, chuẩn hoá rồi ghi ra `schedule.json`. |
| Lịch Chủ nhật | `cong-cu/chu-nhat.json` | Lịch CN nhập tay (Excel thường thiếu). Có khối cho ngày nào thì khối đó thay lịch CN của Excel. |
| Dữ liệu | `cong-cu/schedule.json` | Kết quả của `parse.py`. |
| Giao diện | `cong-cu/template.html` | Khuôn trang, chứa chỗ trống `__DATA__`. |
| Dựng trang | `cong-cu/build.py` | Chèn `schedule.json` vào khuôn rồi ghi ra `index.html`. |
| Đưa lên mạng | `netlify.toml`, `.nojekyll` | Netlify phát thẳng thư mục gốc. GitHub Pages phát nguyên trạng. |

**Cập nhật mỗi tuần:** chạy `python3 cong-cu/parse.py <file.xlsx>`, sửa `cong-cu/chu-nhat.json` nếu có lịch CN, chạy `python3 cong-cu/build.py`, rồi `git push`. Netlify tự cập nhật sau khoảng 1 phút.

## 2. Các mô hình đã vay mượn, tham khảo (theo nền tảng)

Mọi thứ trong trang đều **tự viết**. Bảng dưới đây ghi các **ý tưởng, chuẩn hoặc mẫu thiết kế** đã tham khảo, và chúng nằm ở đâu trong trang. Không chép mã nguồn, ảnh hay thư viện nào từ bên ngoài.

### 2.1 Thiết kế giao diện (UI/UX)

| Mô hình | Tham khảo từ | Dùng ở đâu trong trang | Ghi chú |
|---|---|---|---|
| Thang cỡ chữ tỉ lệ vàng (modular scale φ = 1,618, bậc giữa √φ ≈ 1,272) | Khái niệm *modular scale* trong typography (Tim Brown, công cụ kiểu typescale) | Biến `--f-1 … --f4` gốc 16px; cả trang chỉ dùng 5 cỡ chữ | Đo bằng Playwright: 12,6 / 16 / 20,4 / 25,9 / 41,9px |
| Nút nổi góc phải để mở chat (FAB) | Material Design (Google), *Floating action button* | Nút “Hỏi trợ lý” | Trên Netlify bản miễn phí, nút được đẩy lên khỏi nhãn “Powered by Netlify” |
| Nút chọn một trong nhiều (segmented control) | Apple Human Interface Guidelines | Bộ lọc Cả ngày / Sáng / Chiều | Chủ nhật ẩn nút “Chiều” |
| Dãy chip chọn ngày | Ứng dụng đặt lịch, đặt vé (dải ngày nằm ngang) | T2 … CN, Cả tuần, nhãn “Hôm nay” | Có nón Noel trên ngày hôm nay |
| Danh sách theo nhóm có tiêu đề dính | Dạng *agenda view* của lịch (Google Calendar) | Chuyên khoa → khu khám → thẻ phòng | Thứ tự khoa: theo ABC, cộng luật `AFTER` / `BEFORE` để xếp khoa liên quan đứng cạnh nhau |
| Thẻ phòng có icon cửa + số + tầng | Biển chỉ dẫn phòng (wayfinding) trong bệnh viện | Ô `rm` bên trái mỗi thẻ | Tầng suy ra từ số phòng: M → Tầng M, 4 chữ số → Lầu XX |
| Biểu tượng buổi: mặt trời / hoàng hôn / nửa vàng nửa cam | Kiểu icon thời tiết | Sáng, Chiều, Cả ngày | Cả ngày = Sáng – Chiều, 7h–16h |
| Nút khẩn cấp đỏ phát sáng ngoài giờ | Mẫu “after-hours CTA” trên trang dịch vụ y tế | Sau 16h (Chủ nhật sau 12h): ẩn lịch hôm nay, hiện thẻ Cấp cứu | Có nút gọi `tel:`, chỉ đường Google Maps, xem lịch ngày kế |
| Slogan dưới tên khoa | Bảng chấm cuộc thi “Sáng tạo Khẩu hiệu – Kiến tạo Chất lượng” của bệnh viện | Bảng `SLOGAN` | Khoa chưa có slogan thì để trống, không tự đặt |
| Nhóm “Chưa xếp được” tô đỏ, đứng cuối | Mẫu “cần xử lý” (to-do) | Hiện đang **ẩn** (`SHOW_UNK=false`) | Bật lại khi biết thuộc khoa nào |
| Trang trí Giáng sinh (dây đèn, tuyết, cây thông, bác sĩ đội nón Noel đu dây) | Trang trí theo mùa (seasonal theming) của các website thương mại | Khối cuối `template.html` | Tự bật 1/12 – 6/1, `?giangsinh=0/1` để thử. Hình SVG tự vẽ |
| Màu sáng / tối tự động | CSS `light-dark()` + `color-scheme` (MDN) | Toàn bộ màu | |
| Tôn trọng người ngại chuyển động | `prefers-reduced-motion` (MDN, WCAG) | Dây đu, tuyết | |

### 2.2 Kỹ thuật trình duyệt (Web API)

| Mô hình | Tham khảo từ | Dùng ở đâu | Ghi chú |
|---|---|---|---|
| Giờ Việt Nam bất kể máy người xem | `Intl.DateTimeFormat` + `timeZone: 'Asia/Ho_Chi_Minh'` (MDN) | `nowVN()` | Thử bằng `?gio=17`, `?ngay=2026-12-13` |
| Tìm không dấu | `String.normalize('NFD')` bỏ dấu (MDN) | Ô tìm, chat | Trùng tên bác sĩ thì chỉ khớp tên, cộng thêm từ khoá nguyên từ của khoa/phòng |
| Nhạc piano tổng hợp | Web Audio API: Oscillator, Gain, Convolver reverb (MDN) | Dự phòng khi thiếu `nhac-nen.mp3` | Vòng hợp âm Cmaj7 – Am7 – Fmaj7 – G7 |
| Phát MP3 lặp | `HTMLAudioElement` (MDN) | Nhạc nền chính | Trình duyệt chỉ cho phát sau lần chạm đầu tiên. Lưu bật/tắt vào `localStorage` |
| Nhạc YouTube (đã bỏ) | YouTube IFrame Player API | Bản đầu | Bị chặn ở nhiều mạng, vướng bản quyền, nên thay bằng MP3 |
| Tuyết rơi | Canvas 2D (MDN) | Chỉ trong dải tiêu đề | |
| Gọi điện, chỉ đường | Liên kết `tel:`, Google Maps URLs API (`/maps/search/?api=1&query=`) | Thẻ Cấp cứu | |
| Nút Gửi chat trong khung sandbox | Không dùng `form submit`, dùng `click` + Enter | Chat | Sửa lỗi “bấm Gửi không gửi” |

### 2.3 Trợ lý gợi ý chuyên khoa

| Mô hình | Tham khảo từ | Ghi chú |
|---|---|---|
| Luật từ khoá → chuyên khoa (`RULES`) | Mẫu *triage* đơn giản của tổng đài y tế | Luôn chạy được, không cần mạng |
| Gọi AI khi có | Claude (`claude.use('sample')` khi chạy trong artifact) | Hết 12 giây chưa trả lời thì dùng luật từ khoá. Không chẩn đoán, chỉ gợi ý khoa và hotline |
| Câu cảnh báo cấp cứu | Khuyến cáo chung: dấu hiệu nguy hiểm thì gọi cấp cứu ngay | Số cấp cứu bệnh viện, kèm 115 |

### 2.4 Dữ liệu và công cụ dựng trang

| Mô hình | Tham khảo từ | Ghi chú |
|---|---|---|
| Đọc Excel có ô gộp | Thư viện `openpyxl` (PyPI) | `merged_lookup()`, `day_columns()` |
| Khuôn + dữ liệu JSON → một file HTML | Mẫu *static site generator* tối giản | `build.py` thay `__DATA__` |
| Bổ sung dữ liệu tay bằng JSON | Mẫu *override file* | `chu-nhat.json` |
| Kiểm thử tự động bằng trình duyệt thật | Playwright + Chromium | Chụp màn hình, đo cỡ chữ, đo chồng lấn, thử giờ 6h/10h/17h, Chủ nhật, chat |

### 2.5 Nền tảng đưa lên mạng

| Nền tảng | Dùng để | Trạng thái | Ghi chú |
|---|---|---|---|
| GitHub (`nguyenminhtri3425/lich-kham-hmsg`) | Lưu mã nguồn, lịch sử thay đổi | **Đang dùng** | Repo công khai. Không đưa ghi chú nội bộ (`CAN-XAC-NHAN.md`) và file Excel lên |
| Netlify (nối Git) | Trang cho khách: `lich-kham-hmsg.netlify.app` | **Đang dùng** | Mỗi lần push lên `main` tự cập nhật. Bản miễn phí có nhãn “Powered by Netlify” |
| Netlify Drop | Kéo thả thư mục để có link nhanh | Phương án dự phòng | Phải kéo thả lại mỗi tuần |
| GitHub Pages | `nguyenminhtri3425.github.io/lich-kham-hmsg` | Dự phòng, đã có `.nojekyll` | Settings → Pages → `main` / root |
| Cloudflare Pages | Tương tự Netlify | Dự phòng | Build command để trống, output `/` |
| Claude artifact | Bản demo ẩn danh “Bệnh viện XXXX” để giới thiệu | Đã tạo | Không có tên, logo, địa chỉ, số điện thoại, tên bác sĩ, slogan, nhạc thật |
| Google Drive | Hộp chứa file Excel hằng tuần | Đề xuất | Thả file vào thư mục cố định rồi nhắn cập nhật |
| Website bệnh viện, Zalo OA, mã QR | Kênh chính thức tới khách | Đề xuất | Nhờ IT và truyền thông duyệt |

## 3. Quy tắc nghiệp vụ đang áp dụng

| Quy tắc | Nằm ở |
|---|---|
| Giờ khám: sáng 7h00–11h30, chiều 12h30–16h00. Không có ca tối (ca “Tối” trong Excel gộp vào Chiều) | `template.html` (`OPEN`, `CLOSE`) |
| **Chủ nhật** chỉ khám sáng ở Khu vực khám (khoảng 10–15 bác sĩ, chuyên khoa lẻ). Lầu 12, Tầng M, Tầng 6 và chiều CN nghỉ | `parse.py`, `template.html` (`CLOSE_SUN=12`) |
| Phòng khám Gold (245) làm tới hết thứ 7. Hiện **ẩn** vì là lịch hội chẩn nội viện | `parse.py` (`HIDE_LOCS`) |
| Sau 16h (CN sau 12h): hiện nút Cấp cứu, ẩn lịch hôm nay | `template.html` |
| Số cấp cứu bệnh viện (028) 3995 9860, hotline 1800 6381 | `template.html` (`ER_TEL`, `ER_TXT`) |
| Cơ xương khớp = CTCH (gộp làm một khoa) | `parse.py` (`SPEC`) |
| Tầng 6 = Khu Nội soi, đi cùng tiêu hoá gan mật tuỵ | `parse.py` (`ROOM_LOC`) |
| “Khám Vú” đổi thành “Khám Nhũ” (tìm “vú” vẫn ra) | `parse.py`, `template.html` |
| Không hiện số bác sĩ, số ca, số nơi khám | `template.html` |
| Khoa đứng cạnh nhau: PHCN → Cơ xương khớp → Ngoại thần kinh; Da liễu → Nội thận; Hô hấp → Nội tổng quát; Ngoại tiêu hoá → Nội tiêu hoá; Nội thần kinh → Tâm lý → Can thiệp mạch não; Nội tim mạch → Ngoại tim mạch; Sản → Nhi | `template.html` (`AFTER`, `BEFORE`) |

## 4. Bài học, lỗi đã gặp

| Lỗi | Cách sửa |
|---|---|
| Nút Gửi chat không chạy trong khung sandbox | Bỏ `form submit`, dùng sự kiện click + phím Enter |
| Dùng hằng số trước khi khai báo (lỗi TDZ) | Khai báo `AD` ngay sau khi đọc dữ liệu |
| Hai bác sĩ cùng buổi, khác giờ bị gộp thành một giờ | Tách dòng theo giờ trong cùng buổi |
| Tìm “vú” ra cả các phòng Lầu 12 (vì có chữ “dịch vụ”) | Từ khoá chỉ khớp nguyên từ, không tính tên khu |
| Ông già Noel / bác sĩ đè tiêu đề ở màn hình vừa | 601–1239px: chuyển sang mép phải, dây ngắn, ẩn cây thông |
| Netlify hiện “private”, nút Publish mờ | Link `*.netlify.app` vẫn mở được ở chế độ ẩn danh. Nhãn chỉ thuộc khung xem trước |
| Nhãn “Powered by Netlify” che nút trợ lý | Đẩy nút lên 62px khi chạy trên `*.netlify.app` |
| Excel thiếu hoặc sai lịch Chủ nhật | Dùng `chu-nhat.json`. Ca CN ngoài giờ hoặc ngoài Khu vực khám thì tự bỏ và in ra để báo |

## 5. Còn treo

- Phòng 2xx gọi là **Tầng 2** hay **Tầng 3 (lầu 2)**? Nếu là Tầng 3 thì phải đổi nhãn tầng cho tất cả phòng.
- Khám sớm (Tầng M) và Phòng B1 (CAM): thuộc khoa nào? Hiện đang ẩn.
- Khoa “Nội nhiễm” (BS phòng 211, Chủ nhật) chưa có trên trang, chỉ ghi chú cạnh số phòng.
