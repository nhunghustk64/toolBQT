# 🌬️ Tool Báo Giá Ống Gió v8.0

Web app Streamlit tính giá ống gió, van & cửa gió từ file BOQ Excel.
Giá van/cửa gió tra tự động từ Google Sheets qua Apps Script Proxy.

---

## 🚀 Deploy lên Streamlit Cloud (miễn phí, 5 phút)

### Bước 1 — Đưa code lên GitHub
1. Tạo tài khoản [GitHub](https://github.com) nếu chưa có
2. Tạo **New repository** (đặt tên, ví dụ `baogiaonggiot`)
3. Upload 3 file vào repo:
   - `app.py`
   - `requirements.txt`
   - `README.md`

   *(Kéo thả file vào trang repo là xong)*

### Bước 2 — Deploy trên Streamlit Cloud
1. Vào [share.streamlit.io](https://share.streamlit.io) → đăng nhập bằng GitHub
2. Click **"New app"**
3. Chọn:
   - **Repository**: `tên-github/baogiaonggiot`
   - **Branch**: `main`
   - **Main file path**: `app.py`
4. Click **"Deploy!"**
5. Sau ~2 phút → có link dạng `https://xxx.streamlit.app`

✅ **Chia sẻ link đó cho toàn team. Ai cũng dùng được, không cần cài gì.**

---

## 📁 Cấu trúc project

```
baogiaonggiot/
├── app.py           ← Toàn bộ ứng dụng
├── requirements.txt ← Thư viện cần cài
└── README.md        ← File này
```

---

## ⚙️ Cấu hình

Trong `app.py`, 2 hằng số quan trọng (đã được set sẵn):

```python
# URL Apps Script Proxy (đã deploy)
PROXY_URL = "https://script.google.com/macros/s/AKfycby.../exec"
```

Khi cần đổi giá vật tư → chỉ cần sửa Google Sheets, **không cần sửa code**.

---

## 🔄 Cập nhật code

Khi cần sửa code → push lên GitHub → Streamlit Cloud tự động deploy lại.

---

## 🛠️ Chạy local (để test)

```bash
pip install -r requirements.txt
streamlit run app.py
```

Mở `http://localhost:8501` trên trình duyệt.

---

## 📋 Luồng sử dụng

1. **Upload** file BOQ (`.xlsx`)
2. Xem kết quả **phân tích tự động** (ống gió / van / cửa gió)
3. **Nhập đơn giá** tôn và hệ số lợi nhuận
4. Bấm **"Tạo File Báo Giá"**
5. **Tải file** Excel kết quả (gồm sheet BOQ mở rộng + sheet Tổng hợp)

---

## ❓ Hỏi đáp

**Q: Nhiều người dùng cùng lúc có bị lỗi không?**  
A: Mỗi user submit → gọi proxy riêng lẻ. Nếu 2 người submit cùng lúc có thể ghi đè ô Sheets → giá sai. Giải pháp: thêm queue hoặc dùng nhiều Spreadsheet (nâng cấp sau).

**Q: Muốn đổi proxy URL (nếu redeploy Apps Script)?**  
A: Sửa biến `PROXY_URL` trong `app.py`, push lên GitHub.

**Q: Giới hạn file BOQ bao nhiêu dòng?**  
A: Streamlit Cloud miễn phí cho phép xử lý file vài trăm dòng bình thường. File lớn (1000+ dòng van/cửa gió) sẽ chậm vì mỗi item cần ~1-2s gọi Sheets.
