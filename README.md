# Chuẩn hóa đề trắc nghiệm cho Word (Windows, Mac)

Chuẩn hóa đề (đánh số "Câu 1." tự động, canh đáp án A, B, C, D thẳng cột), kiểm tra lỗi đề và trộn đề thành nhiều mã.

**Cài đặt:** tải [Add-in Chuan hoa de Word.zip](ban/Add-in%20Chuan%20hoa%20de%20Word.zip), giải nén, đóng Word rồi chạy `Cai dat.bat`.

**Cài trên Mac:** tải [Add-in Chuan hoa de cho Mac.zip](ban/Add-in%20Chuan%20hoa%20de%20cho%20Mac.zip), làm theo `Huong dan.txt`.

**Ra bản mới:** sửa số trong `src/phien-ban.txt`, chạy `python3 phat-hanh.py "Ghi chú"`, rồi push lên `main`. Nút Cập nhật đọc `ban/moi-nhat.json`. Chỉ đóng gói bản Mac: `python3 phat-hanh.py --mac`.

**Kiểm tra:** trong thư mục `test`, chạy `cases.py` (chuẩn hóa), `thu_tron.py` (trộn), `thu_kiem_tra.py` (kiểm tra). Các bản này dịch mã VBA sang Python và chạy trên Word giả lập.
