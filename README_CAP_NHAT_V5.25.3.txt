QUẢN LÝ THI TRỰC TUYẾN — GÓI CẬP NHẬT V5.25.3 (TRÊN NỀN V5.25.2)

Đây là gói cập nhật (patch), không phải bộ cài website mới. Hãy áp dụng lên website V5.25.2 đang chạy, giữ nguyên các thư mục và cơ sở dữ liệu hiện có. Không lấy gói này để chạy riêng từ một thư mục trống.

THAY ĐỔI:
1. PDF Hóa học: không chuyển cả câu văn ngắn có Δ / dấu bằng thành công thức LaTeX; phân loại lại chữ nghiêng Times New Roman trong phần hướng dẫn; xử lý chỉ số dưới của công thức hóa học dạng SO2, H2O, Fe(NO3)3; gộp ký hiệu mũi tên phản ứng; bổ sung dấu cách giữa công thức và câu văn. Quan trọng: khung vectơ trang trí nằm đè lên một dòng Câu 1/A–D sẽ không còn khiến hệ thống nuốt toàn bộ chữ của câu đó.
2. Xem đề (Giáo viên): có nút “Xuất bản đề” sát nút “Lưu phương án chấm”. Khi bấm sẽ lưu phương án đã chọn trước rồi dùng cùng route xuất bản cũ. Nếu đề Ngân hàng vừa đổi phương án chấm, cần thực hiện “Kiểm tra” lại trước khi xuất bản. Không cho tài khoản giáo viên A lưu/xuất bản đề của giáo viên B qua việc sửa ID.
3. Không đổi cấu trúc cơ sở dữ liệu, ảnh nguồn hay công thức MathType gốc của file DOCX; giữ nguyên cơ chế Word→Word và PDF→Word LaTeX hiện tại.

CÁCH CẬP NHẬT TRÊN WINDOWS / VPS:
A. Sao lưu cơ sở dữ liệu và toàn bộ thư mục uploads/documents/media trước khi cập nhật. Dừng dịch vụ web.
B. Giải nén NỘI DUNG file ZIP vào CHÍNH thư mục chứa app.py của website V5.25.2, cho phép ghi đè app.py, templates/add_question.html. Không xóa hoặc ghi đè cơ sở dữ liệu hay thư mục static/mathjax, font, tài liệu, đề cũ.
C. Khởi động lại website. Mở lại trang giáo viên để thấy hai nút nằm cạnh nhau.
D. Upload lại riêng đề PDF Hóa học đã từng bị lỗi để các câu được phân tích theo bộ đọc mới; đề cũ trong DB không tự chuyển theo mã nguồn mới. Kiểm tra trực quan từng câu, công thức và đáp án trước khi xuất bản cho học sinh.

ĐÃ THỬ Ở ĐÂY:
- Kiểm tra cú pháp Python, template nút cạnh nhau.
- Chạy bộ đọc PDF và tách câu độc lập trên đúng file PDF Hóa học người dùng cung cấp: Phần I 12 câu, II 2 câu, III 2 câu, IV 1 câu; Câu 9 Phần I còn đầy đủ bốn lựa chọn, đáp án B, câu văn có dấu cách và ký hiệu Δ được tách thành công thức.
- Chạy bộ đọc hình vectơ trên một trang PDF giả lập có đường bao chồng lên nhãn câu: nhãn và phương án được giữ lại.
- Chưa chạy end-to-end HTTP/Flask hoặc kiểm thử Word/MathType, do môi trường kiểm tra hiện không có Flask và không phải máy Windows/VPS của bạn. Bộ test đi kèm để chạy tại máy/VPS có đủ requirements.txt.

KIỂM THỬ TRÊN VPS:
  python -m pip install -r requirements.txt
  python -m pytest tests/test_v5253_regressions.py -q
Sau đó thử upload file Hóa học, xem đề, kiểm tra đáp án, Lưu phương án chấm và Xuất bản đề với một tài khoản giáo viên; thử một tài khoản giáo viên thứ hai không được xuất bản đề của người thứ nhất.

GIỚI HẠN:
PDF vốn không lưu MathType/OMML; những công thức có glyph hỏng hoặc lớp văn bản PDF không đầy đủ vẫn cần đối chiếu ảnh trang PDF nguồn. Với đề Hóa học có sẵn DOCX chuẩn, nên ưu tiên upload DOCX để giữ cấu trúc và hình ảnh của Word nguồn.
