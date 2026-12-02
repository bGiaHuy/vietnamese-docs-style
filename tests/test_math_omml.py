"""Tests for KaTeX/LaTeX -> OOXML OMML conversion, DOCX integration, and LibreOffice render."""
import json
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document
from lxml import etree

import build_docx
import cli
import generate_docx
import inspect_docx
import map_docx
import math_omml
import ooxml_order
import package_skill
import render_docx
import validate_docx


M = math_omml.M


def _m_text(el):
    return ''.join(t.text or '' for t in el.iter(f'{{{M}}}t'))


def test_split_math_segments_delimiters_and_currency_safety():
    assert math_omml.split_math_segments('Văn bản thuần tiếng Việt.') == [
        ('text', 'Văn bản thuần tiếng Việt.')
    ]
    assert math_omml.split_math_segments('Chi phí là $100 và $200 hoặc $50-$100.') == [
        ('text', 'Chi phí là $100 và $200 hoặc $50-$100.')
    ]
    assert math_omml.split_math_segments('Lương $ 500 hoặc $100 + $200.') == [
        ('text', 'Lương $ 500 hoặc $100 + $200.')
    ]
    assert math_omml.split_math_segments(r'Biến môi trường \$HOME giữ nguyên.') == [
        ('text', r'Biến môi trường \$HOME giữ nguyên.')
    ]
    assert math_omml.split_math_segments(r'Giá \$100, công thức $x = 2$ và $50.') == [
        ('text', 'Giá $100, công thức '),
        ('inline', 'x = 2'),
        ('text', ' và $50.'),
    ]
    assert math_omml.split_math_segments(r'Inline \(a^2 + b^2\) và display \[E = mc^2\]') == [
        ('text', 'Inline '),
        ('inline', 'a^2 + b^2'),
        ('text', ' và display '),
        ('display', 'E = mc^2'),
    ]
    multiline = 'Trước:\n$$\n\\sum_{i=1}^n x_i\n$$\nSau.'
    assert math_omml.split_math_segments(multiline) == [
        ('text', 'Trước:\n'),
        ('display', '\\sum_{i=1}^n x_i'),
        ('text', '\nSau.'),
    ]
    # Unclosed delimiter stays literal text
    assert math_omml.split_math_segments('Thiếu dấu $x + 1') == [
        ('text', 'Thiếu dấu $x + 1')
    ]


def test_latex_to_omml_core_constructs_and_ecma376_order():
    expressions = [
        r'x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}',
        r'\dfrac{a}{b} + \tfrac{c}{d} + {x + 1 \over y - 1}',
        r'\binom{n}{k} + {m \choose j} + \genfrac{[}{]}{0pt}{}{p}{q}',
        r'\sqrt[3]{x_i^2 + y^2_i}',
        r'f^{\prime\prime}(x) + y^\prime_0 + \left(\frac{x}{y}\right)^2',
        r'\sum_{i=1}^n x_i^2 \cdot \prod_{k=1}^m a_k + \int_0^\infty e^{-x}\,dx',
        r'\iint_\Omega f(x,y)\,dA + \oint_C \mathbf{F}\cdot d\mathbf{r}',
        r'\lim_{x \to 0} \frac{\sin x}{x} = 1, \quad \argmax_\theta \mathcal{L}(\theta)',
        r'\left\{ x \in \mathbb{R} \middle| x > 0 \right\} + \left. F(x) \right|_{a}^{b} + \bigl(a + b\bigr)',
        r'\hat{y}_i + \bar{x} + \overline{AB} + \underline{u} + \vec{v} + \tilde{z} + \dot{x} + \ddot{x}',
        r'\overbrace{a + \cdots + a}^{n\text{ lần}} + \underbrace{x_1 + \cdots + x_k}_{k}',
        r'\overset{H_0}{\approx} + \underset{x \to 0}{\lim} + \boxed{E = mc^2} + \xrightarrow[b]{a}',
        r'\begin{pmatrix} a & b \\ c & d \end{pmatrix} + \begin{bmatrix} 1 & 0 \\ 0 & 1 \end{bmatrix}',
        r'\begin{Bmatrix} x \\ y \end{Bmatrix} + \begin{vmatrix} 1 & 2 \\ 3 & 4 \end{vmatrix} + \begin{Vmatrix} u \\ v \end{Vmatrix}',
        r'f(x) = \begin{cases} x^2 & \text{nếu } x \ge 0 \\ -x & \text{nếu } x < 0 \end{cases}',
        r'\begin{array}{l|c|r} a & b & c \\ 1 & 2 & 3 \end{array}',
        r'\begin{aligned} a &= b + c \\ &= d + e \end{aligned}',
        r'\text{Độ chính xác} = \operatorname{softmax}(z_i) + \textcolor{red}{\boldsymbol{\theta}}',
    ]
    for expr in expressions:
        omath = math_omml.latex_to_omml(expr, display=True, size_pt=13)
        assert etree.QName(omath).localname == 'oMath'
        assert ooxml_order.check_element_order(omath) == []

        para = math_omml.latex_to_omml_para(expr, align='center', size_pt=13)
        assert etree.QName(para).localname == 'oMathPara'
        assert ooxml_order.check_element_order(para) == []

    # Check specific OMML node structures
    frac = math_omml.latex_to_omml(r'\frac{a}{b}')
    assert frac.find(f'{{{M}}}f') is not None
    assert _m_text(frac.find(f'.//{{{M}}}num')) == 'a'
    assert _m_text(frac.find(f'.//{{{M}}}den')) == 'b'

    rad = math_omml.latex_to_omml(r'\sqrt[3]{x}')
    assert rad.find(f'.//{{{M}}}degHide').get(f'{{{M}}}val') == '0'
    assert _m_text(rad.find(f'.//{{{M}}}deg')) == '3'

    sum_disp = math_omml.latex_to_omml(r'\sum_{i=1}^n x_i', display=True)
    assert sum_disp.find(f'.//{{{M}}}limLoc').get(f'{{{M}}}val') == 'undOvr'
    sum_inline = math_omml.latex_to_omml(r'\sum_{i=1}^n x_i', display=False)
    assert sum_inline.find(f'.//{{{M}}}limLoc').get(f'{{{M}}}val') == 'subSup'
    int_disp = math_omml.latex_to_omml(r'\int_0^1 f(x)\,dx', display=True)
    assert int_disp.find(f'.//{{{M}}}limLoc').get(f'{{{M}}}val') == 'subSup'

    # \lim followed by fraction wraps in <m:func>
    lim_omath = math_omml.latex_to_omml(r'\lim_{x \to 0}\frac{\sin x}{x}', display=True)
    assert lim_omath.find(f'{{{M}}}func') is not None

    # \| renders double vertical bar ‖
    norm_omath = math_omml.latex_to_omml(r'\|\mathbf{x}\|_2')
    assert '‖' in _m_text(norm_omath)

    # Vietnamese text inside \text{...} uses normal run + text font
    vn_omath = math_omml.latex_to_omml(r'\text{Độ chính xác}')
    assert vn_omath.find(f'.//{{{M}}}nor') is not None
    assert 'Độ chính xác' in _m_text(vn_omath)

    # \tag extraction
    cleaned, tag = math_omml.extract_tag(r'E = mc^2 \tag{1}')
    assert cleaned == 'E = mc^2' and tag == '(1)'
    cleaned_star, tag_star = math_omml.extract_tag(r'E = mc^2 \tag*{Eq. 2}')
    assert cleaned_star == 'E = mc^2' and tag_star == 'Eq. 2'


def test_latex_parse_errors():
    for bad in ('', '   ', r'\frac{1}', r'\begin{pmatrix} a \end{bmatrix}', r'{a + b', r'\left( a + b'):
        with pytest.raises(math_omml.LatexParseError):
            math_omml.latex_to_omml(bad)
    with pytest.raises(math_omml.LatexParseError):
        math_omml.latex_to_omml(r'\unknowncmd', strict=True)


def test_build_docx_math_helpers_and_profiles(tmp_path):
    for profile in ('academic', 'administrative', 'office', 'party'):
        doc = Document()
        build_docx.setup_document(doc, profile=profile)
        build_docx.add_h1(doc, '1. Công thức hàm $f(x)$')
        build_docx.add_body(doc, 'Cho phương trình $ax^2 + bx + c = 0$ với $a \\ne 0$ và chi phí $100.')
        build_docx.add_body(doc, 'Công thức khối xen kẽ: $$\\sum_{i=1}^n x_i = S$$ và kết quả $S$.')
        build_docx.add_math(doc, r'x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}', number='(1)')
        build_docx.add_math(doc, r'\int_0^\infty e^{-x}\,dx = 1 \tag{2}', align='center')
        build_docx.add_bullet(doc, 'Mục chứa toán $x_i \\in \\mathbb{R}$', profile=profile)
        build_docx.add_numbered(doc, ['Bước 1: tính $\\Delta = b^2 - 4ac$.'])
        build_docx.add_table(
            doc,
            ['Ký hiệu', 'Công thức', 'Ý nghĩa'],
            [['$\\mu$', '$\\frac{1}{n}\\sum_{i=1}^n x_i$', 'Giá trị trung bình']],
            profile=profile,
        )

        out = tmp_path / f'{profile}-math.docx'
        doc.save(out)

        report = validate_docx.inspect_doc(out, profile=profile)
        assert report['status'] == 'pass', (profile, report)

        insp = inspect_docx.inspect_file(out)
        assert insp['math_equations']['display'] == 3
        assert insp['math_equations']['inline'] >= 5
        assert insp['math_equations']['total'] == (
            insp['math_equations']['inline'] + insp['math_equations']['display']
        )

        with ZipFile(out) as zf:
            doc_xml = etree.fromstring(zf.read('word/document.xml'))
        assert ooxml_order.check_element_order(doc_xml) == []

        mapped = map_docx.map_document(out)
        assert mapped['tables'] and 'Giá trị trung bình' in str(mapped['tables'][0]['preview_rows'])
        assert any('∑' in p['text_preview'] for p in mapped['paragraphs'])


def test_generate_docx_with_math_blocks_and_opt_out(tmp_path):
    spec = {
        'profile': 'academic',
        'title': 'BÁO CÁO MÔ HÌNH TOÁN HỌC',
        'body': [
            {'type': 'heading', 'level': 1, 'text': '1. Hàm mất mát $L(\\theta)$'},
            {'type': 'paragraph', 'text': 'Với đầu vào $\\mathbf{x} \\in \\mathbb{R}^d$, giá trị dự đoán là $\\hat{y} = \\sigma(\\mathbf{w}^\\top \\mathbf{x} + b)$.'},
            {
                'type': 'math',
                'latex': r'\mathcal{L}(\theta) = -\frac{1}{N}\sum_{i=1}^N \left[y_i \log(\hat{y}_i) + (1-y_i)\log(1-\hat{y}_i)\right]',
                'display': True,
                'number': '(1)',
            },
            {'type': 'paragraph', 'text': 'Chuỗi thô giữ nguyên $x^2$ khi tắt.', 'parse_math': False},
        ],
    }
    out = tmp_path / 'gen-math.docx'
    generate_docx.generate_from_spec(spec, out)
    assert validate_docx.inspect_doc(out, 'academic')['status'] == 'pass'

    insp = inspect_docx.inspect_file(out)
    assert insp['math_equations'] == {'inline': 3, 'display': 1, 'total': 4}
    loaded = Document(out)
    assert any('$x^2$' in p.text for p in loaded.paragraphs)

    # Global parse_math: false disables parsing across prose blocks
    spec_off = {
        'profile': 'office',
        'parse_math': False,
        'body': [{'type': 'paragraph', 'text': 'Giữ nguyên $a + b$ và $$c + d$$.'}],
    }
    out_off = tmp_path / 'gen-off.docx'
    generate_docx.generate_from_spec(spec_off, out_off)
    assert inspect_docx.inspect_file(out_off)['math_equations']['total'] == 0


def test_cli_math_and_package_includes_math_files(tmp_path, capsys):
    assert cli.main(['math', r'\frac{a}{b}', '--display', '--check']) == 0
    check_out = json.loads(capsys.readouterr().out)
    assert check_out['ok'] is True and check_out['tag'] == 'oMathPara'

    assert cli.main(['math', r'\frac{a}', '--check']) == 1
    bad_out = json.loads(capsys.readouterr().out)
    assert bad_out['ok'] is False

    docx_out = tmp_path / 'cli-math.docx'
    assert cli.main([
        'math', r'x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}',
        '--display', '--number', '(1)', '--docx', str(docx_out),
    ]) == 0
    assert docx_out.is_file()
    assert validate_docx.inspect_doc(docx_out, 'academic')['status'] == 'pass'

    root = Path(__file__).resolve().parents[1]
    zip_out = tmp_path / 'pkg.zip'
    package_skill.package_skill(root, zip_out)
    with ZipFile(zip_out) as zf:
        names = set(zf.namelist())
    assert 'vietnamese-docx/scripts/math_omml.py' in names
    assert 'vietnamese-docx/references/math-formulas.md' in names


def test_libreoffice_renders_vietnamese_math_docx(tmp_path):
    if render_docx.find_renderer() is None:
        pytest.skip('LibreOffice renderer not installed')

    spec = {
        'profile': 'academic',
        'title': 'TÀI LIỆU KIỂM THỬ CÔNG THỨC TOÁN HỌC KATEX / LATEX',
        'subtitle': 'Kiểm chứng kết xuất OMML bản địa trên LibreOffice Writer',
        'body': [
            {'type': 'heading', 'level': 1, 'text': '1. Đại số, Giải tích và Xác suất'},
            {
                'type': 'paragraph',
                'text': 'Phương trình bậc hai $ax^2 + bx + c = 0$ ($a \\ne 0$) có nghiệm tổng quát và tích phân Gaussian hội tụ như sau:',
            },
            {'type': 'math', 'latex': r'x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}', 'number': '(1)'},
            {'type': 'math', 'latex': r'\int_{-\infty}^{+\infty} e^{-x^2}\,dx = \sqrt{\pi}', 'number': '(2)'},
            {'type': 'heading', 'level': 1, 'text': '2. Hàm kích hoạt, Ma trận và Hàm từng khúc tiếng Việt'},
            {
                'type': 'math',
                'latex': r'\hat{y}_i = \operatorname{softmax}(z_i) = \frac{e^{z_i}}{\sum_{j=1}^K e^{z_j}}',
                'number': '(3)',
            },
            {
                'type': 'math',
                'latex': r'f(x) = \begin{cases} x^2 & \text{nếu } x \ge 0 \\ -x & \text{nếu } x < 0 \end{cases}',
                'number': '(4)',
            },
            {
                'type': 'math',
                'latex': r'A = \begin{pmatrix} \cos\theta & -\sin\theta \\ \sin\theta & \cos\theta \end{pmatrix}, \quad \lim_{x \to 0}\frac{\sin x}{x} = 1',
            },
            {
                'type': 'math',
                'latex': r'\begin{aligned} a &= b + c \\ &= d + e \end{aligned}',
            },
            {
                'type': 'table',
                'headers': ['Tên công thức', 'Biểu thức', 'Ghi chú'],
                'rows': [
                    ['Kỳ vọng', '$E[X] = \\sum_{i=1}^n x_i p_i$', 'Biến rời rạc'],
                    ['Chuẩn Euclid', '$\\|\\mathbf{x}\\|_2 = \\sqrt{\\sum_{i=1}^d x_i^2}$', 'Không gian $\\mathbb{R}^d$'],
                ],
            },
        ],
    }
    docx_path = tmp_path / 'math-render-test.docx'
    generate_docx.generate_from_spec(spec, docx_path)
    assert validate_docx.inspect_doc(docx_path, 'academic')['status'] == 'pass'

    render_res = render_docx.render_doc(docx_path, output_dir=tmp_path / 'render', png=True)
    assert render_res['status'] == 'rendered'
    assert Path(render_res['pdf']).is_file()
    assert len(render_res['pages']) >= 1
    assert all(Path(p).is_file() and Path(p).stat().st_size > 1000 for p in render_res['pages'])
