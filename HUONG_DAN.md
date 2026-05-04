# 📖 HƯỚNG DẪN — BKE HR Dashboard

> Hướng dẫn cho người KHÔNG BIẾT CODE, không cần terminal, không cần Git.

## 🎯 Tổng quan: Bạn chỉ làm 3 việc

```
1. Thay file Excel mới vào folder inputs/
        ↓
2. Bảo Cowork: "cập nhật dashboard"
        ↓
3. Kéo file index.html lên https://app.netlify.com/drop
```

Hết. Mỗi tháng làm 3 bước này = dashboard có data mới.

---

## 🛠 Setup ban đầu (làm 1 lần duy nhất)

### Cần cài

1. **Python 3** — tải tại https://www.python.org/downloads/ (Windows: nhớ tích "Add Python to PATH" khi cài)
2. **Cowork desktop app** — tải từ trang Anthropic
3. **2 thư viện Python**: mở Cowork và bảo *"Cài pandas và openpyxl"* — Cowork tự làm.

### Đặt folder dự án

1. Giải nén file `bke_dashboard_simple.zip` ra folder cố định trên máy, vd:
   - Windows: `C:\Users\<tên>\Documents\BKE-Dashboard\`
   - Mac: `~/Documents/BKE-Dashboard/`

2. Mở Cowork → tạo phiên làm việc mới với folder này

3. Copy toàn bộ nội dung file `COWORK.md` vào ô chat đầu tiên với Cowork. Đây là cách "dạy" Cowork hiểu dự án.

### Setup Netlify (lần đầu)

1. Vào https://app.netlify.com/drop
2. Kéo file `index.html` từ folder `BKE-Dashboard` vào khung
3. Sau ~10 giây site sẽ live, vd `https://random-xyz.netlify.app`
4. Lưu URL này lại (bookmark trong trình duyệt)

> 💡 **Đổi tên cho dễ nhớ**: Sau khi deploy, vào Netlify → Site settings → Change site name → đặt vd `bke-hr`. URL mới sẽ là `https://bke-hr.netlify.app`.

---

## 📅 Hằng tháng: Cách cập nhật data

### Bước 1: Thay file Excel mới

Mở folder `BKE-Dashboard\inputs\` trên máy. Bên trong có 7 file:

| Tên file | Là gì |
|---|---|
| `nhan_su.csv` | Master danh sách nhân sự |
| `hop_dong.csv` | Hợp đồng lao động |
| `bang_luong_2025.xlsx` | Bảng lương 2025 |
| `bang_luong_2026.xlsx` | Bảng lương 2026 |
| `checkin_thang_3.xlsx` | Check-in tháng gần thứ 2 |
| `checkin_thang_4.xlsx` | Check-in tháng gần nhất |
| `form_tam_the.xlsx` | Khảo sát tâm thế |

**Quy tắc QUAN TRỌNG**:
- Khi có file mới → **xóa file cũ** trong folder, **đổi tên file mới** thành đúng tên trong bảng
- Ví dụ: bạn có bảng lương tháng 4 mới export → đổi tên thành `bang_luong_2026.xlsx` (đè lên file cũ)

**Đặc biệt với check-in** (vì có 2 file):

```
Khi qua tháng mới (vd vào tháng 6, đã có data đến tháng 5):

1. Xóa file checkin_thang_3.xlsx (cũ nhất)
2. Đổi tên checkin_thang_4.xlsx → checkin_thang_3.xlsx
3. Đặt file mới của tháng 5 vào, đổi tên → checkin_thang_4.xlsx
```

> 💡 **Logic**: Tên `checkin_thang_4.xlsx` = "file gần nhất", `checkin_thang_3.xlsx` = "file gần thứ 2". KHÔNG phải tháng cụ thể.

### Bước 2: Bảo Cowork cập nhật

Mở Cowork → gõ:

> *"Cập nhật dashboard"*

Cowork sẽ:
- Đọc các file trong `inputs/`
- Chạy script xử lý
- Tạo lại `index.html` mới với data mới
- Báo bạn: *"Đã xong, kéo `index.html` lên Netlify"*

### Bước 3: Deploy lên Netlify

1. Mở https://app.netlify.com/drop trên trình duyệt (hoặc vào https://app.netlify.com → site của bạn → tab Deploys)
2. Kéo file `index.html` từ folder vào khung **"Drag and drop your site folder here"**
3. ~10 giây sau, refresh URL của bạn — data mới đã hiện

✅ Xong!

---

## 🎨 Khi muốn sửa giao diện hoặc nội dung

Bạn không cần biết code — bảo Cowork bằng tiếng Việt thông thường, vd:

| Bạn nói | Cowork làm |
|---|---|
| *"Đổi màu chính sang xanh dương"* | Cowork sửa palette trong template |
| *"Thêm chart hiển thị NS theo khu vực"* | Cowork thêm chart mới |
| *"Đổi tên module 5 thành 'Tâm thế nhân sự'"* | Cowork sửa text |
| *"Insight module 2 chưa đúng, sửa thành ABC"* | Cowork sửa insight |
| *"Bỏ phần NS không check-in"* | Cowork ẩn section đó |

Sau khi sửa, Cowork tự chạy script lại, bạn chỉ cần kéo `index.html` lên Netlify.

---

## ❓ Hỏi đáp thường gặp

### Tôi không biết Cowork đã làm xong chưa?

Cowork luôn báo lại sau mỗi yêu cầu. Nếu thấy thông báo *"Đã cập nhật xong. Kéo `index.html` lên Netlify"* nghĩa là OK.

### Site Netlify hiển thị data cũ?

Vào https://app.netlify.com → site của bạn → tab **Deploys** → click **Trigger deploy** → **Clear cache and deploy**.

### Tôi đổi tên file Excel sai?

Cowork sẽ báo lỗi *"thiếu file xxx.csv"*. Đổi lại tên đúng theo bảng ở trên.

### Tôi muốn xem dashboard local trước khi deploy?

Bảo Cowork: *"Mở dashboard local cho tôi xem trước"*. Cowork sẽ chạy server local và đưa link `http://localhost:8000` cho bạn xem.

### Có cần backup không?

Có. Hằng tháng nên copy folder `BKE-Dashboard` ra ổ ngoài hoặc Google Drive làm backup. Trước khi thay file mới, copy file cũ ra chỗ khác (vd folder `backup/`).

### Site nhân sự nội bộ nhạy cảm — làm sao bảo mật?

Vào Netlify dashboard → Site settings → Visitor access → bật **Password protection** (cần plan Pro $19/tháng).

Hoặc miễn phí: dùng **Cloudflare Access** — Cowork có thể hướng dẫn chi tiết khi bạn cần.

---

## 🆘 Khi gặp vấn đề

Cứ chụp screenshot và gửi Cowork, kèm câu hỏi bằng tiếng Việt thường. Cowork sẽ tự đọc và xử lý.

Nếu Cowork không xử lý được, gửi screenshot cho người setup ban đầu (kèm file zip dự án).
