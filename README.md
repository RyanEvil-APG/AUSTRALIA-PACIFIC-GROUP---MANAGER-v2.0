# APG Manager - Australia Pacific Group

Phần mềm quản lý hợp đồng, dòng tiền và công nợ cho công ty xuất nhập khẩu Australia ↔ Vietnam.

## Tính năng

- Quản lý hợp đồng mua (từ NCC Úc) và bán (về VN)
- Theo dõi dòng tiền đa tiền tệ AUD / USD / VND
- Tự tính công nợ phải thu, phải trả
- Báo cáo P&L theo lô hàng (liên kết HĐ mua ↔ HĐ bán)
- Xuất báo cáo Excel cho kế toán bên ngoài
- Sao lưu / phục hồi dữ liệu qua Excel
- Tỷ giá tùy chỉnh, lưu lại theo người dùng

---

## 🚀 Cách deploy lên Vercel (10 phút)

### Bước 1: Tạo tài khoản

- Truy cập **github.com** → đăng ký tài khoản (miễn phí)
- Truy cập **vercel.com** → đăng ký tài khoản, **chọn "Continue with GitHub"**

### Bước 2: Đẩy code lên GitHub

**Cách dễ nhất (qua giao diện web, không cần cài Git):**

1. Trên GitHub, click nút **+** góc phải trên → **New repository**
2. Đặt tên: `apg-manager` → click **Create repository**
3. Trong trang repo mới, click **uploading an existing file**
4. Kéo thả **toàn bộ thư mục giải nén** (trừ `node_modules` nếu có) vào trang
5. Click **Commit changes**

### Bước 3: Deploy lên Vercel

1. Vào **vercel.com/new**
2. Chọn repo `apg-manager` vừa tạo → click **Import**
3. Để mặc định mọi thứ → click **Deploy**
4. Chờ ~1 phút → có URL kiểu `apg-manager-abc123.vercel.app`

### Bước 4: Dùng app

- Mở URL Vercel cấp → app chạy ngay
- Bookmark URL hoặc tạo shortcut desktop:
  - **Chrome/Edge:** Mở app → menu ⋮ → **Cast, save and share** → **Install APG Manager** → app chạy như native
  - **iPhone/Android:** Mở Safari/Chrome → Share → **Add to Home Screen**

---

## 💾 Lưu ý quan trọng về dữ liệu

**Dữ liệu được lưu ở đâu:**
- App lưu data trong **localStorage của trình duyệt** (mỗi máy/trình duyệt 1 bản riêng)
- **Không tự đồng bộ giữa các máy** — máy ở văn phòng và laptop sẽ có dữ liệu khác nhau
- Xóa cache trình duyệt = mất data nếu chưa backup

**Quy trình backup khuyến nghị:**
1. Mỗi cuối tuần: bấm **"Tải Excel xuống"** ở sidebar
2. Lưu file `.xlsx` vào Google Drive thư mục `APG Backups`
3. Khi đổi máy / cài lại trình duyệt: bấm **"Tải Excel lên"** → chọn file backup

**Nếu sau này muốn đồng bộ giữa nhiều máy:**
- Cần thêm database backend (Supabase/Firebase miễn phí)
- Nói với Claude để nâng cấp lên kiến trúc multi-device

---

## 🛠️ Chạy local trên máy (tùy chọn)

Nếu muốn chạy trên máy mình mà không cần internet:

```bash
# Cài Node.js từ nodejs.org trước
npm install
npm run dev
# Mở http://localhost:5173
```

Build production:
```bash
npm run build
# Output trong thư mục dist/
```

---

## 🔄 Cập nhật phần mềm sau này

Khi nhờ Claude thêm tính năng mới:
1. Claude trả về file `App.jsx` mới
2. Trên GitHub, vào repo → mở file `src/App.jsx` → click biểu tượng bút chì (Edit)
3. Xóa toàn bộ → paste code mới → **Commit changes**
4. Vercel sẽ tự động deploy phiên bản mới trong ~1 phút

---

## ❓ Hỗ trợ

Có vấn đề gì cứ chat với Claude, đính kèm:
- Mô tả lỗi
- Screenshot màn hình (nếu có)
- File backup Excel (nếu liên quan đến data)
