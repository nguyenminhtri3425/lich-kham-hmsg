# Tra cứu lịch khám bác sĩ – Hoàn Mỹ Sài Gòn

Trang tĩnh một file (`index.html`) để người bệnh tra cứu lịch khám theo ngày, chuyên khoa, khu khám; có trợ lý gợi ý chuyên khoa, nút Cấp cứu ngoài giờ và nhạc nền (`nhac-nen.mp3`).

- **Xem trang:** mở `index.html`, hoặc link Netlify (tự cập nhật mỗi lần đẩy lên nhánh `main`).
- **Cập nhật lịch hằng tuần:** xem `HUONG-DAN.md` (`cong-cu/parse.py` đọc Excel, `cong-cu/chu-nhat.json` cho lịch Chủ nhật, `cong-cu/build.py` dựng lại `index.html`).
- **Thử giờ/ngày:** thêm `?gio=17` hoặc `?ngay=2026-12-13&gio=10` vào link.
