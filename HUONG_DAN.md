# 🎯 Hướng Dẫn Sử Dụng - Phân Tích Tổng Hợp (Total Change Analysis)

## ✨ Tính năng mới

### 1. **Xử lý lỗi thông minh**
- Nếu 1 file bị lỗi → Bỏ qua, tiếp tục xử lý file khác
- Cuối cùng hiển thị danh sách file bị lỗi

### 2. **Màu cột "Loại"**
- Giá trị "B" (mua) → Nền xám nhạt (`#D3D3D3`)
- Dễ dàng nhận diện lệnh mua

### 3. **Phân Tích Tổng Hợp** (Tính năng chính)

#### **Safe Zone là gì?**
"Vùng an toàn" giữa 2 lần thay đổi bước giá liên tiếp.

**Ví dụ:**
```
Dòng 10: Thay đổi bước giá = 1  ← Điểm đánh dấu trước
Dòng 11-25: Dữ liệu bình thường  ← Safe Zone (15 dòng)
Dòng 26: Thay đổi bước giá = 1  ← Điểm đánh dấu hiện tại
```

#### **Khi nào phân tích chạy?**
Chỉ chạy khi: **Safe Zone > 12 dòng**

#### **Kết quả là gì?**
Chèn **3 dòng tổng hợp** ngay sau điểm đánh dấu hiện tại:

| Dòng | Nội dung |
|------|----------|
| **+1** | Tổng các thay đổi **âm** (< 0) |
| **+2** | Tổng các thay đổi **dương** (> 0) |
| **+3** | Công thức: `(Dòng+1) + (Dòng+2) + Giá_Hiện_Tại - (Giá_Trước + 1)` |

#### **6 cột mới:**
```
TotalChangeMua1, TotalChangeBán1
TotalChangeMua2, TotalChangeBán2
TotalChangeMua3, TotalChangeBán3
```

---

## 🎨 Hệ thống màu sắc

### Màu theo giá (Pastel)
Mỗi giá unique → 1 màu riêng, áp dụng cho **4 cột**:
1. Cột giá (Giá chờ mua/bán)
2. Cột khối lượng (Chờ mua/bán)
3. Cột biến động (Tăng/giảm chờ mua/bán)
4. Cột tổng hợp (TotalChange) ← **MỚI!**

### Màu cột "Loại"
- Giá trị "B" → Nền xám nhạt

### Màu dòng (như cũ)
- Vàng: Giá giảm
- Xanh nhạt: Giá tăng
- Đỏ đậm: Phát hiện bán quét

---

## 🚀 Cách sử dụng

```bash
python main.py
```

Nhập đường dẫn:
```
e:\First project\Final file\03-12-2025_10-00-23
```

---

## 📊 Xem kết quả trong Excel

### Tìm dòng tổng hợp:
1. Mở file Excel
2. Cuộn qua phải đến các cột `TotalChange...`
3. Tìm các bộ 3 dòng có dữ liệu chỉ ở cột TotalChange
4. Chúng xuất hiện sau các dòng có "Thay đổi bước giá = 1"

### Kiểm tra màu sắc:
- **Cột "Loại"**: Các ô có "B" phải màu xám nhạt
- **Cột giá**: Mỗi giá khác nhau có màu pastel khác nhau
- **Cột TotalChange**: 3 dòng tổng hợp cùng màu với giá tương ứng

---

## 📈 Ví dụ thực tế

**Giả sử:**
- Dòng 100: Thay đổi bước giá = 1, Giá chờ mua 1 = 25.60
- Dòng 101-119: Safe Zone (19 dòng) với các thay đổi:
  - Dòng 105: -200
  - Dòng 110: +500
  - Dòng 115: -300
  - Dòng 118: +100
- Dòng 120: Thay đổi bước giá = 1, Giá chờ mua 1 = 25.80

**Kết quả tại dòng 121-123:**

| Dòng | TotalChangeMua1 | Giải thích |
|------|-----------------|------------|
| 121 | -500 | Tổng âm: -200 + (-300) |
| 122 | +600 | Tổng dương: +500 + +100 |
| 123 | -0.80 | Công thức: -500 + 600 + 25.80 - (25.60 + 1) |

---

## ⚠️ Lưu ý quan trọng

1. **Safe Zone phải > 12 dòng** mới có phân tích
2. **3 dòng tổng hợp** xuất hiện ngay sau điểm đánh dấu
3. Các dòng tổng hợp **chỉ có dữ liệu** ở cột TotalChange
4. Màu của TotalChange **khớp với màu giá** tương ứng

---

## ✅ Hoàn tất!

Script bây giờ có:
- ✅ Xử lý lỗi tự động
- ✅ Màu cột "Loại" cho giá trị "B"
- ✅ Phân tích Safe Zone thông minh
- ✅ 6 cột TotalChange với tính toán tự động
- ✅ Màu sắc nhất quán cho tất cả cột liên quan

**Sẵn sàng sử dụng ngay!** 🎉
