# GMAT Practice (ZA Test)

Trang tĩnh (GitHub Pages) để luyện đề ZA Test. Mỗi sheet Excel trong `data/` là một đề. Chọn đề (hoặc bấm **Làm đề ngẫu nhiên**) là vào thi luôn. Lịch sử lưu trong trình duyệt (localStorage).

| Section | Nội dung | Thời gian |
|---|---|---|
| Section 1 | 20 câu Quantitative | 45 phút |
| Section 2 | 10 câu Data Insights + 10 câu Verbal | 45 phút |

Hết giờ hoặc bấm "Kết thúc section" thì chuyển sang section sau (không quay lại được). Section 2 bắt đầu tính giờ khi bấm nút "Bắt đầu Section 2". Thời gian mỗi section chỉnh ở hằng `SECTIONS` đầu file `app.js`.

## Chạy thử trên máy

```bash
python3 -m http.server 8000
# mở http://localhost:8000
```

## Thêm đề

1. Copy `template/ZA_Test_template.xlsx`, điền đề vào sheet `De_01` (sheet `_HuongDan` và `_ViDu` trong template có hướng dẫn và ví dụ đầy đủ).
2. Thêm đề khác: chuột phải sheet `De_01` → Move or Copy → Create a copy → đổi tên (`De_02`...). Tên sheet là tên đề trên web.
3. Lưu file vào `data/`, thêm tên file vào `data/manifest.json`, ví dụ `["de_mau.xlsx", "za_test_1.xlsx"]`.
4. Commit + push. Dòng soạn sai sẽ được báo trên trang chủ: file › sheet › dòng.

Muốn bỏ đề mẫu thì xoá `"de_mau.xlsx"` khỏi manifest.

### Quy tắc sheet

- Sheet có cột `type` và `question`, tên **không** bắt đầu bằng `_` → là một đề.
- Sheet `stimuli` → bài đọc RC, các tab MSR (cột `group`, `title`, `content`). Dùng chung cho các đề trong cùng file, nên đặt group có tiền tố đề: `d01_rc1`.
- Các sheet còn lại → bảng số liệu, chèn vào câu hỏi bằng `[table:tên_sheet]`.
- Dòng có `question` trống bị bỏ qua; đề chưa có câu nào không hiện.

### Cột của sheet đề

| Cột | Ý nghĩa |
|---|---|
| `no` | Số thứ tự câu (không trùng trong một đề). Lịch sử làm bài dùng cột này để tìm lại câu |
| `section` | `1` hoặc `2` |
| `type` | `PS`, `DS`, `CR`, `RC`, `TPA`, `TA`, `GI`, `MSR` |
| `group` | RC/MSR: tên group trong sheet `stimuli` |
| `question` | Nội dung câu hỏi |
| `A`–`F` | Lựa chọn (tuỳ dạng) |
| `parts` | Nhãn phụ, cách nhau bởi `\|` (tuỳ dạng) |
| `answer` | Đáp án (tuỳ dạng) |
| `explanation` | Lời giải, hiện khi xem lại bài |

| Dạng | `A`–`F` | `parts` | `answer` |
|---|---|---|---|
| PS, CR, RC, MSR trắc nghiệm | các đáp án | — | `C` |
| DS | để trống (tự thêm 5 đáp án DS). Viết `(1)…` `(2)…` trong `question` | — | `C` |
| TPA | các lựa chọn (hàng) | `Cột 1\|Cột 2` | `B\|D` |
| TA, MSR Yes/No | các mệnh đề | `True\|False` / `Yes\|No` | `False\|True\|False` |
| GI | mỗi cột là lựa chọn cho một chỗ trống `[[1]]`, `[[2]]`: `March\|April\|June` | — | `June\|twice` |

### Định dạng trong ô

| Cú pháp | Ý nghĩa |
|---|---|
| Alt+Enter | Xuống dòng |
| `**chữ**` | In đậm |
| `\( x^2 \)` / `$$ \frac{a}{b} $$` | Công thức trong dòng / riêng dòng (`$` đơn dùng cho tiền tệ) |
| `[img:chart.png]` | Hình trong thư mục `images/` (hoặc URL) |
| `[table:tên_sheet]` | Bảng từ sheet khác (bấm tiêu đề cột để sắp xếp) |
| `[[1]]` | Chỗ trống dropdown (GI) |

## Lịch sử

Trang **Lịch sử**: điểm từng lần làm (tổng, từng section), tỷ lệ đúng theo dạng, xem lại bài cũ. Nút Xuất/Nhập JSON để sao lưu hoặc chuyển máy.
