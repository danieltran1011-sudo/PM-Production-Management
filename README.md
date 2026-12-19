# PM Production Management

Workflow chuẩn bị mã hàng từ ETA đến START (ライン投入, vào chuyền), dùng để thảo luận mốc giao nguyên phụ liệu với TIJ.

**Chuẩn mới:** ETA (về cảng) trước START 28 ngày, tương đương 工場着 trước START 21 ngày.
**Chuẩn cũ:** ETA trước START 21 ngày, 工場着 trước START 14 ngày.
**START** = ライン投入 (chuẩn bị xong, vào chuyền). Triển khai chuyền đến 5 pcs đầu diễn ra sau START.

Số ngày chuẩn lấy từ file rà soát 20260722, cập nhật theo cuộc họp rà soát lead time (in gia công ngoài sau khi cắt, thêu làm trong nhà máy, rập + sơ đồ trên 12.000 giây tối thiểu 3 ngày).

## Nội dung

| Đường dẫn | Mô tả |
|---|---|
| `workflow/flowchart.html` | Flowchart lead time song ngữ Nhật–Việt (生産工程リードタイム): so sánh chuẩn cũ và mới, flowchart theo bộ phận, thời gian từng bước đã xác nhận trong họp, khả năng làm trong 10–12 ngày, lý do thay đổi, đề nghị gửi TIJ, cải tiến phía nhà máy. |
| `workflow/planner.html` | Công cụ lập lịch từng mã hàng: nhập ETA, SAH, mã mới/lặp lại, in (gia công ngoài tại Hạnh Đan / Vĩnh Phát), thêu (trong nhà máy) → ngày của từng bước, Gantt, tính ngược ETA muộn nhất, danh sách nhiều mã, sửa số ngày chuẩn. |
| `workflow/schedule.js` | Phần tính lịch dùng chung cho hai trang. |
| `workflow/schedule.test.js` | Test đối chiếu với file Excel rà soát và các quy tắc đã xác nhận trong họp. |
| `docs/Leadtime-TIJ.xlsx` | File Excel song ngữ Nhật–Việt: 概要 (tổng hợp, so sánh chuẩn), フロー (Gantt chọn được điều kiện), 理由・依頼 (lý do, đề nghị TIJ), 標準日数 (thời gian chuẩn, sửa được), 計算 (công thức tính). Tạo lại bằng `python3 scripts/xuat_excel.py`. |
| `docs/Leadtime-TIJ.pdf` | Bản PDF A4 ngang (6 trang) của trang flowchart, dùng để gửi hoặc in cho buổi thảo luận với TIJ. Tạo lại: `NODE_PATH=<thư mục có playwright-core> node scripts/chup_flowchart.js <thư_mục_ảnh>` rồi `python3 scripts/xuat_pdf.py <thư_mục_ảnh> docs/Leadtime-TIJ.pdf`. |
| `docs/Leadtime-TIJ-excel.pdf` | Bản PDF của file Excel (không gồm sheet công thức 計算). |
| `scripts/kiemtra_ke_hoach.py` | Kiểm tra file 生産計画表 của TIJ theo chuẩn mới (ETA→START 28 ngày, trừ CN và ngày lễ): từng mã có trễ không, trễ có nằm trong thời gian dư (END − START − ngày may) không, ETA cần có, tải may theo tuần. Ô TIJ còn ghi chữ (vd "確認中") được ghi chú "chưa chốt". `--so-sanh <file_cũ> <sheet>` thêm sheet 前回比較 (TIJ đổi gì so với bản trước). Chạy `python3 -I scripts/kiemtra_ke_hoach.py <file.xlsx> [sheet] [file_ra] [ngày giao mới mã giặt] [--so-sanh <file_cũ> <sheet>]`; kết quả ghi vào `out/` (không đưa lên git vì là dữ liệu khách hàng). |
| `scripts/tonghop_dat_truoc.py` | Tổng hợp file 先行発注明細 (chi tiết theo SKU) thành bảng theo mã, màu, tháng lên kệ: phần 超先行, SKU発注 (vải + phụ liệu), カラー発注 (chỉ vải), phần chưa đặt; gộp được nhiều file; sheet 確認事項 liệt kê chỗ lệch cần hỏi TIJ. Chỉ tính mã may tại APIC; `--them-nha-may <tên>` để tính cả mã đang chuyển sang APIC. Chạy `python3 -I scripts/tonghop_dat_truoc.py <file1.xlsx> [file2.xlsx ...] [-o file_ra.xlsx] [--them-nha-may <tên>]`; kết quả ghi vào `out/`. |
| `docs/quy-trinh-lead-time.md` | Tài liệu quy trình, bảng thời gian chuẩn, bảng so sánh, việc cần làm sau họp, các điểm còn mở. |
| `data/nguon/` | Hai file Excel gốc. |

## Sử dụng

Mở `workflow/flowchart.html` hoặc `workflow/planner.html` bằng trình duyệt (không cần cài đặt). Số ngày chuẩn và ngày nghỉ sửa ở trang lập lịch được dùng chung cho trang flowchart trên cùng trình duyệt.

Chạy test:

```
npm test
```
