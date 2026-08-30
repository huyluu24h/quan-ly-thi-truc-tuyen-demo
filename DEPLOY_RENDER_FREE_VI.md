# TRIỂN KHAI V5.23.1 LÊN RENDER FREE

## Mục đích
Bản này dùng để thử website trên Internet mà không cần Persistent Disk
và không cần cấu hình dịch vụ trả phí.

Có thể thử:
- Admin
- Giáo viên/Học sinh
- Upload Word/PDF
- Làm bài/Nộp bài
- Kết quả/Excel
- AI
- Ngân hàng đề
- Tài liệu/Tin tức

## Cảnh báo
Render Free dùng filesystem tạm. SQLite và file upload có thể mất
sau restart/redeploy/spin down. Không dùng bản này cho kỳ thi thật.

## Cập nhật GitHub
Upload/replace các file sau trong repository:
- render.yaml
- Dockerfile
- start.sh
- app.py
- DEPLOY_RENDER_FREE_VI.md

Sau đó Commit changes.

## Tạo Blueprint lại
1. Render -> New -> Blueprint.
2. Chọn repository quan-ly-thi-truc-tuyen.
3. Render đọc render.yaml.
4. Bản này phải có:
   plan: free
5. Không được có block disk:
6. Không có DATA_DIR=/var/data.
7. Khi được hỏi ADMIN_PASSWORD, nhập mật khẩu mạnh.
8. SECRET_KEY để Render tự sinh.

## Kiểm tra sau deploy
- /
- /healthz
- /admin/login

Admin:
- username: admin
- password: giá trị ADMIN_PASSWORD bạn nhập.

Nếu Render vẫn hỏi Payment Information, hãy kiểm tra render.yaml trên GitHub
đã là bản mới và không còn disk:/plan: starter.
