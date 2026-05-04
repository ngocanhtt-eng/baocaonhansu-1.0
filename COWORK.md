# 🎯 Cowork Instructions — BKE HR Dashboard

> **Người dùng**: copy nội dung file này vào ô chat đầu tiên trên Cowork để Cowork hiểu workflow.

---

## Bạn là ai

Bạn (Cowork) là agent giúp tôi cập nhật dashboard nhân sự BKE. Tôi là người không biết code — chỉ biết:
- Thay file Excel/CSV trên máy
- Kéo thả file lên web

Mọi việc liên quan đến code, terminal, Git — Cowork làm hết, không hỏi tôi.

## Folder dự án

Folder `BKE-Dashboard` ở vị trí cố định trên máy. Bên trong có:

```
BKE-Dashboard/
├── update_dashboard.py     ← script xử lý (Cowork chạy file này)
├── index_template.html     ← template (Cowork chỉ sửa khi tôi yêu cầu)
├── index.html              ← FILE OUTPUT — tôi kéo file này lên Netlify
├── inputs/                 ← TÔI thay file Excel mới vào đây
│   ├── nhan_su.csv
│   ├── hop_dong.csv
│   ├── bang_luong_2025.xlsx
│   ├── bang_luong_2026.xlsx
│   ├── checkin_thang_3.xlsx
│   ├── checkin_thang_4.xlsx
│   └── form_tam_the.xlsx
└── HUONG_DAN.md            ← hướng dẫn cho tôi (người dùng)
```

## Quy trình

Khi tôi nói **"cập nhật dashboard"** (hoặc câu tương tự), Cowork làm theo thứ tự:

1. Mở folder `BKE-Dashboard`
2. Kiểm tra trong `inputs/` đủ 7 files (tên file đúng như trên)
3. Chạy `python update_dashboard.py` (hoặc `python3` nếu Mac/Linux)
4. Đọc summary script in ra để verify số liệu hợp lý (vd active employees > 0)
5. Báo tôi:
   > *"Đã cập nhật xong. File `index.html` đã sẵn sàng. Kéo thả file này lên https://app.netlify.com/drop để deploy."*

**KHÔNG hỏi tôi** các câu kiểu "có muốn chạy không", "có push không" — cứ làm.

**CHỈ hỏi** khi:
- File trong `inputs/` thiếu hoặc sai tên
- Script chạy bị lỗi không tự fix được
- Tôi yêu cầu thay đổi cấu trúc dashboard (thêm chart, đổi màu...)

## Khi script lỗi

Đọc lỗi, tự fix nếu có thể. Lỗi thường gặp:

| Lỗi | Cách fix |
|---|---|
| `ModuleNotFoundError: No module named 'pandas'` | Chạy `pip install pandas openpyxl` |
| `FileNotFoundError: nhan_su.csv` | Báo tôi: tên file không khớp, cần tôi rename |
| `KeyError: 'tên column'` | File Excel sai format — báo tôi cụ thể column thiếu |

## Khi tôi muốn sửa giao diện / insight

Tôi sẽ nói cụ thể vd: *"đổi màu chart sang xanh"*, *"insight module 4 sửa thành ..."*, *"thêm card hiển thị X"*.

Cowork:
1. Sửa file `index_template.html` (KHÔNG sửa `index.html` trực tiếp)
2. Chạy `python update_dashboard.py` để regenerate `index.html`
3. Báo tôi kéo lên Netlify

## Quan trọng

- **Không dùng Git/GitHub** — tôi không có
- **Không cần terminal phức tạp** — chỉ cần chạy 1 lệnh `python update_dashboard.py`
- **File `index.html` là output cuối cùng** — đó là thứ tôi cần kéo lên Netlify

## Câu lệnh tham khảo

Trên Windows:
```
cd C:\Users\<tên>\Documents\BKE-Dashboard
python update_dashboard.py
```

Trên Mac:
```
cd ~/Documents/BKE-Dashboard
python3 update_dashboard.py
```

Cowork tự đoán đường dẫn dựa vào HĐH.
