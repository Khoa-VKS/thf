# Kế hoạch: Lấy và tích hợp nhánh `module/tong-hop-qua-han` vào dự án hiện tại

## 1. Mục tiêu
Đưa mã nguồn từ nhánh `module/tong-hop-qua-han` về máy và tích hợp an toàn vào dự án `d:\THF` (hiện đang ở nhánh `main`, remote `origin` là `https://github.com/Khoa-VKS/thf.git`) mà không làm mất các thay đổi đang làm dở.

> [!WARNING]
> **Rủi ro mất/xung đột dữ liệu hiện tại**: Nhánh `main` trong `d:\THF` hiện đang có nhiều tệp đã chỉnh sửa nhưng chưa commit (`GEMINI.md`, `qlahs_app/hsksdt/core.py`, `qlahs_app/hsksdt/dialog.py`, `qlahs_app/hsksdt/excel_enhancer.py`, `qlahs_app/hsksdt/poster_generator.py`, `tests/test_hsksdt_unified.py`, `walkthrough.md`). Tuyệt đối **không** chuyển nhánh hoặc merge trực tiếp trước khi xử lý các thay đổi này.

---

## 2. Chuỗi phụ thuộc & Điều kiện tiên quyết
1. Xác định vị trí của nhánh `module/tong-hop-qua-han`:
   - **Trường hợp A**: Nhánh thuộc cùng repository `origin` (`https://github.com/Khoa-VKS/thf.git`).
   - **Trường hợp B**: Nhánh thuộc một repository Git khác (cần URL repo đó).
2. Xác định cách sử dụng mong muốn trong dự án hiện tại:
   - **Phương án 1 (Worktree song song)**: Tách nhánh ra một thư mục riêng cạnh `d:\THF` để chạy/tham khảo độc lập, không ảnh hưởng nhánh `main`.
   - **Phương án 2 (Lấy riêng file/thư mục module)**: Giữ nguyên nhánh `main`, chỉ chép phần code của module từ nhánh `module/tong-hop-qua-han` vào `main`.
   - **Phương án 3 (Merge toàn bộ nhánh)**: Gộp toàn bộ lịch sử và thay đổi của `module/tong-hop-qua-han` vào nhánh hiện tại.

---

## 3. Kế hoạch triển khai theo từng giai đoạn

### Giai đoạn 1: Bảo toàn trạng thái làm việc hiện tại
- **Bước 1.1**: Kiểm tra lại danh sách tệp đang sửa bằng `git status`.
- **Bước 1.2**: Chọn 1 trong 2 cách để cất an toàn thay đổi hiện tại:
  - Commit tạm lên nhánh `main` (nếu công việc đã ổn định một phần), hoặc
  - Lưu tạm vào stash: `git stash push -u -m "wip-before-pull-tong-hop-qua-han"` (lưu ý `-u` để giữ cả các file mới chưa track trong `docs/plans/`).

### Giai đoạn 2: Fetch riêng nhánh `module/tong-hop-qua-han`
- **Nếu thuộc cùng repo `origin` (Trường hợp A)**:
  - Chỉ tải dữ liệu của đúng nhánh cần dùng (không kéo thừa các nhánh khác):
    ```powershell
    git fetch origin module/tong-hop-qua-han
    ```
- **Nếu thuộc repo khác (Trường hợp B)**:
  - Thêm remote phụ và fetch riêng nhánh đó:
    ```powershell
    git remote add source-module <URL_REPO_NGUON>
    git fetch source-module module/tong-hop-qua-han
    ```
  - *(Nếu chỉ muốn clone độc lập ra một thư mục hoàn toàn mới ngoài `d:\THF`)*:
    ```powershell
    git clone --branch module/tong-hop-qua-han --single-branch <URL_REPO_NGUON> d:\THF-tong-hop-qua-han
    ```

### Giai đoạn 3: Đưa nhánh vào sử dụng trong dự án hiện tại
Chọn **1** trong 3 phương án phù hợp nhất với nhu cầu:

- **Phương án 1 — Chạy song song bằng Git Worktree (Khuyên dùng nếu muốn giữ `main` sạch)**:
  ```powershell
  git worktree add ../thf-tong-hop-qua-han origin/module/tong-hop-qua-han
  ```
  - Có thể mở `d:\thf-tong-hop-qua-han` như một thư mục riêng hoặc copy phần cần thiết sang `d:\THF` mà không đụng chạm nhánh `main`.

- **Phương án 2 — Chỉ trích xuất riêng thư mục/file của module vào `main`**:
  - Kiểm tra cấu trúc file có trong nhánh trước:
    ```powershell
    git ls-tree -r --name-only origin/module/tong-hop-qua-han
    ```
  - Lấy riêng thư mục/file mong muốn vào nhánh hiện tại:
    ```powershell
    git checkout origin/module/tong-hop-qua-han -- <duong-dan-module>
    ```

- **Phương án 3 — Merge toàn bộ nhánh vào nhánh hiện tại (hoặc nhánh tích hợp mới)**:
  - Tạo nhánh tích hợp từ `main` để đảm bảo an toàn:
    ```powershell
    git checkout -b feat/tich-hop-tong-hop-qua-han
    git merge origin/module/tong-hop-qua-han
    ```
  - *(Nếu khác repo và khác lịch sử Git, thêm cờ `--allow-unrelated-histories` khi merge).*

> [!IMPORTANT]
> Nếu ở Giai đoạn 1 đã dùng `git stash`, nhớ khôi phục lại thay đổi sau khi hoàn tất thao tác nhánh bằng `git stash pop` và xử lý xung đột nếu có.

---

## 4. Kế hoạch kiểm tra & xác minh
- **Kiểm tra tự động / CLI**:
  - Chạy `git status` và `git diff --stat` để xác nhận không có file thừa hoặc xung đột chưa giải quyết.
  - Chạy bộ test hiện có (ví dụ `pytest`) để đảm bảo tích hợp module mới không làm hỏng chức năng `hsksdt` hoặc các module khác trên `main`.
- **Kiểm tra thủ công**:
  - Import và chạy thử luồng chính của module `tong-hop-qua-han` trong môi trường dự án `d:\THF` (kiểm tra các thư viện phụ thuộc trong `requirements.txt` / `pyproject.toml` nếu module mới có thêm package).
