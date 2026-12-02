# Công thức toán học (KaTeX / LaTeX → Word OMML)

Hỗ trợ chèn công thức toán học bản địa của Word (**OOXML OMML**: `<m:oMath>` / `<m:oMathPara>`) từ cú pháp **KaTeX / LaTeX** chuẩn, chỉnh sửa được trực tiếp trong Microsoft Word và LibreOffice Writer mà không cần cài thêm thư viện ngoài.

## 1. Xem trước trong chat vs. xuất file `.docx`

- **Trả text/Markdown trong chat:** dùng KaTeX `$...$` (inline) và `$$...$$` (block), đặt `$$...$$` trên dòng riêng. Escape ký hiệu tiền tệ bằng `\$` (ví dụ `\$100`) khi cần tránh mở nhầm khối toán.
- **Xuất file `.docx`:** dùng `scripts/math_omml.py` (tích hợp sẵn vào `scripts/build_docx.py`, `scripts/generate_docx.py` và CLI `vndocs math`). Mặc định `parse_math=True` tự động chuyển các đoạn có `$...$`, `\(...\)`, `$$...$$`, `\[...\]` sang OMML.
- **An toàn tiền tệ:** dấu `$` đứng trước khoảng trắng hoặc số tiền như `$100`, `$50 và $100`, `$100-$200` được giữ nguyên là văn bản thường. Nếu muốn tắt hoàn toàn phân tích `$...$` cho một văn bản hoặc một khối, đặt `"parse_math": false`.

## 2. Dùng qua JSON (`vndocs generate`) và Python (`build_docx`)

### JSON (`assets/schemas/document-input.schema.json`)

- **Công thức xen kẽ trong đoạn văn / tiêu đề / danh sách / bảng:**
  `{"type": "paragraph", "text": "Nghiệm của $ax^2 + bx + c = 0$ là $x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}$."}`
- **Khối công thức độc lập (`type: "math"`):**
  `{"type": "math", "latex": "\\hat{y}_i = \\frac{e^{z_i}}{\\sum_{j=1}^K e^{z_j}}", "display": true, "number": "(1)", "align": "center"}`
- Hoặc dùng `\tag{1}` trực tiếp bên trong `$$...$$` hoặc trường `latex`.

### Python (`scripts/build_docx.py`)

```python
from docx import Document
from scripts.build_docx import setup_document, add_body, add_math

doc = Document()
setup_document(doc, profile="academic")
add_body(doc, "Với hàm mất mát $L(\\theta)$, ta tối thiểu hóa:")
add_math(doc, r"\mathcal{L}(\theta) = -\frac{1}{N}\sum_{i=1}^N y_i \log(\hat{y}_i)", number="(1)")
doc.save("output.docx")
```

## 3. CLI kiểm tra & chuyển đổi nhanh (`vndocs math`)

```bash
python scripts/cli.py math "x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}" --display --number "(1)"
python scripts/cli.py math "\sum_{i=1}^n x_i^2" --display --check
python scripts/cli.py math "f(x) = \begin{cases} x^2 & \text{nếu } x \ge 0 \\ -x & \text{nếu } x < 0 \end{cases}" --display --docx formula.docx
```

## 4. Cú pháp KaTeX / LaTeX được hỗ trợ

- **Phân số, tổ hợp, căn thức:** `\frac`, `\dfrac`, `\tfrac`, `\cfrac`, `{a \over b}`, `\binom`, `{n \choose k}`, `\genfrac`, `\sqrt{x}`, `\sqrt[n]{x}`.
- **Chỉ số trên/dưới & đạo hàm:** `x^2`, `x_i`, `x_i^2`, `f'(x)`, `f''(x)`, `y'_0`.
- **Toán tử lớn & giới hạn:** `\sum`, `\prod`, `\coprod`, `\int`, `\iint`, `\iiint`, `\oint`, `\bigcup`, `\bigcap`, `\bigoplus`, `\bigotimes`, `\lim`, `\limsup`, `\liminf`, `\sup`, `\inf`, `\max`, `\min`, `\argmax`, `\argmin`, `\limits`, `\nolimits`.
- **Dấu ngoặc & môi trường:** `\left...\right` (kể cả `.` rỗng và `\middle|`), `\big`/`\Big`/`\bigg`/`\Bigg`, `matrix`, `smallmatrix`, `pmatrix`, `bmatrix`, `Bmatrix`, `vmatrix`, `Vmatrix`, `cases`, `dcases`, `rcases`, `array` (`{lcr}`), `aligned`, `align`, `align*`, `gathered`, `split`, `equation`.
- **Chữ tiếng Việt & kiểu chữ trong công thức:** `\text{...}`, `\textrm{...}`, `\textbf{...}`, `\textit{...}`, `\mathrm`, `\mathbf`, `\boldsymbol`, `\bm`, `\mathit`, `\mathbb` (`\R`, `\N`, `\Z`, `\Q`, `\C`), `\mathcal`, `\mathfrak`, `\mathsf`, `\mathtt`, `\operatorname`, `\textcolor{color}{...}`.
- **Dấu phụ & xếp chồng:** `\hat`, `\widehat`, `\tilde`, `\widetilde`, `\bar`, `\vec`, `\overrightarrow`, `\overleftarrow`, `\dot`, `\ddot`, `\acute`, `\grave`, `\breve`, `\check`, `\overline`, `\underline`, `\overbrace`, `\underbrace`, `\overset`, `\underset`, `\stackrel`, `\xrightarrow`, `\xleftarrow`, `\boxed`, `\phantom`.
- **Ký hiệu chuẩn:** Hy Lạp (`\alpha`–`\Omega`), quan hệ (`\le`, `\ge`, `\ne`, `\approx`, `\equiv`, `\in`, `\notin`, `\subset`, `\subseteq`), phép toán (`\times`, `\div`, `\cdot`, `\pm`, `\mp`, `\otimes`, `\oplus`), mũi tên (`\to`, `\rightarrow`, `\mapsto`, `\implies`, `\iff`), logic & tập hợp (`\forall`, `\exists`, `\emptyset`, `\infty`, `\partial`, `\nabla`).

## 5. Giới hạn & kiểm tra

- Không hỗ trợ macro tự định nghĩa (`\newcommand`, `\def`), gói vẽ hình (`TikZ`), hóa học (`\ce` của `mhchem`) hoặc căn chỉnh LaTeX tùy biến quá phức tạp.
- `scripts/inspect_docx.py` thống kê số công thức trong tài liệu qua trường `math_equations` (`inline`, `display`, `total`).
- Khi tài liệu có nhiều ma trận, hệ phương trình `cases`/`aligned` hoặc công thức đánh số `(1)`, kiểm tra hiển thị thực tế bằng `vndocs render out.docx --png` trước khi bàn giao.
