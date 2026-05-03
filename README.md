# Tool chuyển ảnh sang PowerPoint

Tool này tạo file `.pptx` từ nhiều ảnh, mỗi ảnh thành một slide riêng.

## Chạy giao diện

```bash
cd /Users/kieuthang/Study/VinGroupWay/Tool_convest_image_to_pptx
python3 app.py
```

Trên macOS nên double-click `Image to PPTX.app` để mở GUI mà không hiện Terminal. File `run_tool.command` vẫn có thể dùng như phương án dự phòng.

## Cách dùng

1. Chọn `Chọn nhiều file ảnh` hoặc `Chọn folder chứa ảnh`.
2. Nếu cần lấy ảnh trong thư mục con, bật `Bao gồm thư mục con`.
3. Chọn `Folder output`.
4. Đặt tên file PowerPoint đầu ra.
5. Bấm `Generate PowerPoint` và theo dõi thanh trạng thái từ `0%` đến `100%`.

Tool sẽ tự ghi nhớ các folder input/output đã chọn gần đây. Mặc định `Folder output` sẽ giống folder input hiện tại; nếu chưa có lịch sử thì input và output mặc định là folder `VinGroupWay`.

Trên macOS, file cấu hình được lưu tại:

```bash
~/Library/Application Support/ImageToPptxTool/config.json
```

## Định dạng ảnh hỗ trợ

`png`, `jpg`, `jpeg`, `gif`, `bmp`, `tif`, `tiff`, `webp`.

Các ảnh `bmp`, `tif`, `tiff`, `webp` sẽ được chuyển sang PNG bên trong file PowerPoint.

## Chạy bằng dòng lệnh

```bash
python3 image_to_pptx.py "/path/to/folder_anh" "/path/to/output.pptx"
```

Tùy chọn:

```bash
python3 image_to_pptx.py "/path/to/folder_anh" "/path/to/output.pptx" --recursive --slide-mode match_first
```

`--slide-mode` nhận một trong ba giá trị:

- `match_first`: kích thước slide theo tỉ lệ ảnh đầu tiên.
- `wide`: slide 16:9.
- `standard`: slide 4:3.

## Cài thư viện nếu máy thiếu Pillow

```bash
python3 -m pip install -r requirements.txt
```
