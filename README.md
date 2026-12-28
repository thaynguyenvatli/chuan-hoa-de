# Chuẩn hóa đề trắc nghiệm cho Word (Windows)

Add-in một nút: đánh số "Câu 1." tự động và canh đáp án A, B, C, D thẳng cột.

**Cài đặt:** tải [Add-in Chuan hoa de Word.zip](ban/Add-in%20Chuan%20hoa%20de%20Word.zip), giải nén, đóng Word rồi chạy `Cai dat.bat`.

**Ra bản mới:** sửa số trong `src/phien-ban.txt`, chạy `python3 phat-hanh.py "Ghi chú"`, rồi push lên `main`. Nút Cập nhật đọc `ban/moi-nhat.json`.

**Kiểm tra:** `python3 test/cases.py` (chạy mã VBA trên Word giả lập, cần Pillow và font Liberation).
