# GMAT Practice

Trang tĩnh (GitHub Pages) để luyện GMAT Focus: đọc đề từ file Excel trong `data/`, xáo đề, bấm giờ, chấm điểm, lưu lịch sử trong trình duyệt (localStorage).

## Chạy thử trên máy

```bash
python3 -m http.server 8000
# mở http://localhost:8000
```

(Không mở trực tiếp `index.html` bằng `file://` được vì trình duyệt chặn tải file Excel.)

## Đưa lên GitHub Pages

Repo → **Settings → Pages** → Source: *Deploy from a branch* → Branch `main`, thư mục `/ (root)` → Save.
Vài phút sau trang có ở `https://<username>.github.io/gmat/`.

> GitHub Pages miễn phí yêu cầu repo **public**, nghĩa là file đề trong `data/` ai cũng tải được.

## Thêm đề

1. Tạo file `.xlsx` trong `data/` (copy `data/sample.xlsx` làm mẫu).
2. Thêm tên file vào `data/manifest.json`, ví dụ `["sample.xlsx", "quant-01.xlsx"]`.
3. Commit + push. Nếu có dòng soạn sai, trang sẽ hiện khung lỗi ghi rõ file › sheet › dòng.

Muốn bỏ đề mẫu thì xoá `"sample.xlsx"` khỏi manifest.

### Các loại sheet trong một file

| Sheet | Nhận diện | Dùng cho |
|---|---|---|
| Sheet câu hỏi | dòng đầu có cột `id` và `type` | mỗi dòng là một câu. Một file có thể có nhiều sheet câu hỏi |
| `stimuli` | tên sheet là `stimuli` | bài đọc RC, các tab của MSR |
| Sheet bảng | mọi sheet còn lại | bảng số liệu, chèn vào câu hỏi bằng `[table:tên_sheet]` |

### Cột của sheet câu hỏi

| Cột | Ý nghĩa |
|---|---|
| `id` | Mã câu, **không được trùng** giữa các file (lịch sử làm bài lưu theo id) |
| `type` | `PS`, `DS` (Quant/DI), `CR`, `RC` (Verbal), `TPA`, `TA`, `GI`, `MSR` (Data Insights). Section tự suy ra từ type |
| `difficulty` | Tuỳ ý (`easy`/`medium`/`hard`, hay `1`–`5`…), dùng để lọc |
| `tags` | Cách nhau bởi dấu phẩy, dùng để lọc |
| `group` | Với RC/MSR: trỏ tới group trong sheet `stimuli`. Các câu cùng group luôn được xếp liền nhau |
| `question` | Nội dung câu hỏi |
| `A`–`F` | Lựa chọn (ý nghĩa tuỳ dạng, xem bảng dưới) |
| `parts` | Nhãn phụ, cách nhau bởi `\|` (xem bảng dưới) |
| `answer` | Đáp án (xem bảng dưới) |
| `explanation` | Lời giải, hiện khi xem lại bài |

### Cách điền theo từng dạng

| Dạng | `A`–`F` | `parts` | `answer` |
|---|---|---|---|
| PS, CR, RC | các đáp án | — | `C` |
| DS | để trống (5 đáp án DS tự thêm). Viết 2 statement `(1)…` `(2)…` ngay trong `question` | — | `C` |
| TPA | các lựa chọn (hàng) | `Tên cột 1\|Tên cột 2` | `B\|D` (cột 1 chọn B, cột 2 chọn D) |
| TA | các mệnh đề | `True\|False` hoặc `Yes\|No`… | `False\|True\|False` (mỗi mệnh đề một giá trị) |
| GI | mỗi cột là lựa chọn cho một chỗ trống: `A` = `March\|April\|June` cho `[[1]]`, `B` cho `[[2]]`… | — | `June\|twice` |
| MSR (trắc nghiệm) | các đáp án | — | `C` |
| MSR (Yes/No) | các mệnh đề | `Yes\|No` | `Yes\|No\|No` |

### Định dạng trong ô

- Xuống dòng trong ô Excel: **Alt+Enter**
- In đậm: `**chữ đậm**`
- Công thức: `\( x^2 + 1 \)` (trong dòng), `$$ \frac{a}{b} $$` (riêng một dòng). Dấu `$` đơn dùng thoải mái cho tiền tệ.
- Hình: `[img:ten-file.png]` (file đặt trong `images/`) hoặc `[img:https://...]`
- Bảng: `[table:ten_sheet]`. Bảng bấm tiêu đề cột để sắp xếp như đề thật
- Chỗ trống GI: `[[1]]`, `[[2]]`

### Sheet `stimuli`

| group | title | content |
|---|---|---|
| rc1 | Passage | Nội dung bài đọc… |
| msr1 | Memo | Nội dung tab 1… |
| msr1 | Suppliers | `[table:msr1_suppliers]` |

Nhiều dòng cùng `group` thì thành nhiều tab (MSR).

## Cách xáo đề

- Lọc theo section, dạng, độ khó, tag.
- "Ưu tiên câu chưa làm": câu chưa làm lên trước, rồi câu sai lần gần nhất, cuối cùng là câu đã đúng.
- Thứ tự đáp án chỉ xáo với CR/RC. PS, MSR giữ nguyên (đáp án số xếp tăng dần), DS cố định.

## Lịch sử

Lưu trong localStorage của trình duyệt đang dùng. Trang **Lịch sử** có nút Xuất/Nhập JSON để sao lưu hoặc chuyển máy.
