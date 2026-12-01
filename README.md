# Slide Cắt Giảm Generator (Excel → PPTX)

Web App tự động đọc bảng đầu tư từ file Excel (cấu trúc chuẩn theo sheet `4.STL`), tạo bảng PowerPoint chuẩn nhận diện Viettel Networks và dán trực tiếp vào slide mẫu (`Template cat giam.pptx`).

## Tính năng
- Tự động nhận diện các sheet thị trường đúng cấu trúc (`1.MVT`, `2.MYT`, `3.NCM`, `4.STL`, `5.VTB`, `6.VTC`, `7.VTL`, `8.VTP`, `9.VTZ`...).
- Hỗ trợ xuất 1 hoặc nhiều sheet thị trường vào cùng 1 file `.pptx`.
- Tự động tính chiều cao dòng và chia trang chống tràn khung, không tách rời tiêu đề nhóm.
- Nhân bản trực tiếp Slide mẫu 1 (*Phương án cắt giảm*) và Slide mẫu 2 (*Ảnh hưởng, rủi ro*) từ `Template cat giam.pptx`, giữ nguyên banner, logo, font chữ và số trang.
- Xem trước từng slide và chỉnh sửa trực tiếp nội dung văn bản ngay trên trình duyệt trước khi xuất.

## Cài đặt & Chạy ứng dụng

```bash
pip install -r requirements.txt
python -m uvicorn app:app --host 127.0.0.1 --port 8080
```

Hoặc trên Windows, bấm đúp vào `start_app.bat` và truy cập: http://127.0.0.1:8080

## Deploy Online (Miễn phí trên Render.com)

[![Deploy to Render](https://render.com/images/deploy-to-render-button.svg)](https://render.com/deploy?repo=https://github.com/hntna/taoslidetonghopqhdc)

Hoặc vào [render.com](https://render.com) → **New + → Blueprint** → chọn repo `hntna/taoslidetonghopqhdc` → **Apply**. Sau ~2 phút sẽ có link web công khai để tải file Excel lên, xem trước và tải file `.pptx` về máy.

