"""
Generate slides.pptx — Reweighted-Boosting analysis (24 slides).

Style: academic, navy + gray on white, Times New Roman, 16:9.
Speaker notes (\note in slides.tex) are mapped to PowerPoint notes pages.
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_CONNECTOR

NAVY = RGBColor(0x1F, 0x49, 0x7D)
NAVY_LIGHT = RGBColor(0x4E, 0x6F, 0x9D)
GRAY = RGBColor(0x78, 0x78, 0x78)
GRAY_LIGHT = RGBColor(0xD9, 0xDD, 0xE3)
BLACK = RGBColor(0x10, 0x10, 0x10)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
TABLE_HEAD_BG = NAVY
FONT = "Times New Roman"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
TOTAL = 24  # filled in once all slides created


def slide_title(slide, text, size=26):
    tb = slide.shapes.add_textbox(Inches(0.6), Inches(0.32), Inches(12.1), Inches(0.7))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = text
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = NAVY
    line = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(0.6), Inches(1.08), Inches(12.7), Inches(1.08))
    line.line.color.rgb = NAVY
    line.line.width = Pt(1.25)


def page_num(slide, n):
    tb = slide.shapes.add_textbox(Inches(11.8), Inches(7.12), Inches(1.4), Inches(0.3))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    r = p.add_run()
    r.text = f"{n} / {TOTAL}"
    r.font.name = FONT
    r.font.size = Pt(10)
    r.font.color.rgb = GRAY


def textbox(slide, x, y, w, h, paragraphs, default_size=18):
    """Each entry in `paragraphs` is either a string, or a tuple (text, opts).
    `text` may itself be a list of (chunk_text, chunk_opts) tuples for inline formatting.
    """
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    for para in paragraphs:
        if isinstance(para, str):
            text = para
            opts = {}
        else:
            text = para[0]
            opts = para[1] if len(para) > 1 else {}
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.alignment = opts.get("align", PP_ALIGN.LEFT)
        if "line_spacing" in opts:
            p.line_spacing = opts["line_spacing"]
        else:
            p.line_spacing = 1.25
        if opts.get("space_before"):
            p.space_before = Pt(opts["space_before"])
        if opts.get("space_after"):
            p.space_after = Pt(opts["space_after"])

        if isinstance(text, list):
            chunks = text
        else:
            prefix = ""
            if opts.get("bullet"):
                prefix = "•  "
            chunks = [(prefix + text, opts)]

        for chunk in chunks:
            if isinstance(chunk, str):
                ctext = chunk
                copts = opts
            else:
                ctext = chunk[0]
                copts = {**opts, **(chunk[1] if len(chunk) > 1 else {})}
            run = p.add_run()
            run.text = ctext
            run.font.name = FONT
            run.font.size = Pt(copts.get("size", default_size))
            run.font.bold = copts.get("bold", False)
            run.font.italic = copts.get("italic", False)
            run.font.color.rgb = copts.get("color", BLACK)
    return tb


def add_table(slide, x, y, w, h, data, col_widths=None, head_size=14, body_size=13,
              header_rows=1):
    """Adds a styled table. `data` is list of rows; each row is list of cell texts."""
    rows = len(data)
    cols = len(data[0])
    tbl_shape = slide.shapes.add_table(rows, cols, Inches(x), Inches(y),
                                       Inches(w), Inches(h))
    tbl = tbl_shape.table
    if col_widths:
        total = sum(col_widths)
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = Inches(w * cw / total)

    for r, row in enumerate(data):
        is_head = r < header_rows
        for c, cell_text in enumerate(row):
            cell = tbl.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = TABLE_HEAD_BG if is_head else (
                GRAY_LIGHT if r % 2 == 0 else WHITE)
            tf = cell.text_frame
            tf.word_wrap = True
            tf.margin_left = Inches(0.08)
            tf.margin_right = Inches(0.08)
            tf.margin_top = Inches(0.04)
            tf.margin_bottom = Inches(0.04)
            p = tf.paragraphs[0]
            r0 = p.add_run()
            r0.text = cell_text
            r0.font.name = FONT
            r0.font.size = Pt(head_size if is_head else body_size)
            r0.font.bold = is_head
            r0.font.color.rgb = WHITE if is_head else BLACK
    return tbl


def note(slide, text):
    slide.notes_slide.notes_text_frame.text = text


def add_slide():
    return prs.slides.add_slide(BLANK)


# ====================================================================
# Slide 1 — Title
# ====================================================================
s = add_slide()
textbox(s, 0.5, 2.0, 12.3, 1.4, [
    ("Reweighted-Boosting:", {"size": 40, "bold": True, "color": NAVY,
                              "align": PP_ALIGN.CENTER}),
    ("A Gradient-Based Boosting Optimization Framework",
     {"size": 28, "bold": True, "color": NAVY, "align": PP_ALIGN.CENTER,
      "space_before": 8}),
])
textbox(s, 0.5, 3.8, 12.3, 0.5, [
    ("Phân tích bài báo — He và cộng sự, IEEE TNNLS Vol. 36 No. 7 (2025)",
     {"size": 18, "color": GRAY, "italic": True, "align": PP_ALIGN.CENTER}),
])
# decorative thin line
line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                              Inches(4.5), Inches(4.55),
                              Inches(8.8), Inches(4.55))
line.line.color.rgb = NAVY
line.line.width = Pt(0.75)
textbox(s, 0.5, 4.8, 12.3, 1.6, [
    ("Lý Kim Long  ·  Nguyễn Hoàng Anh  ·  Nguyễn Quốc Anh  ·  Nguyễn Đặng Nhật Minh",
     {"size": 17, "align": PP_ALIGN.CENTER}),
    ("HCMUS — Khoa Công nghệ Thông tin",
     {"size": 15, "color": GRAY, "align": PP_ALIGN.CENTER, "space_before": 10}),
    ("Học máy nâng cao — K35   ·   Tháng 03, 2026",
     {"size": 15, "color": GRAY, "align": PP_ALIGN.CENTER}),
])
note(s, "Slide mở đầu. Giới thiệu ngắn: bài báo của He và cộng sự đăng IEEE TNNLS "
        "7/2025, nhóm 4 người phân tích trong khuôn khổ môn Học máy nâng cao. "
        "Không đọc tên từng thành viên, dẫn vào nội dung chính.")

# ====================================================================
# Slide 2 — Outline
# ====================================================================
s = add_slide()
slide_title(s, "Nội dung trình bày")
outline_items = [
    "1.  Đóng góp chính của bài báo",
    "2.  Động lực nghiên cứu",
    "3.  Bài báo gốc liên quan",
    "4.  Lý giải hướng giải quyết",
    "5.  Nền tảng kiến thức",
    "6.  Hệ thống công thức và thuật toán",
    "7.  Thực nghiệm của tác giả",
    "8.  Kết quả: ưu & nhược",
    "9.  Abstract vs. Conclusion",
    "10. Phụ lục — Thực nghiệm tái lập của nhóm",
]
textbox(s, 1.4, 1.55, 10.8, 5.4,
        [(t, {"size": 22, "line_spacing": 1.4}) for t in outline_items])
page_num(s, 2)
note(s, "Outline: 10 mục. Mục cuối là phần tự nhóm em làm để kiểm chứng. "
        "Phần chính (1–9) là phân tích nội dung paper.")

# ====================================================================
# Slide 3 — Contributions
# ====================================================================
s = add_slide()
slide_title(s, "Bốn đóng góp chính của bài báo")
textbox(s, 0.7, 1.45, 12, 5.5, [
    ([("1.  ", {"bold": True, "color": NAVY}),
      ("Bước hậu tối ưu", {"bold": True}),
      ("  gắn được sau bất kỳ Boosting nào: cố định {hₜ}, "
       "chỉ huấn luyện lại α bằng mini-batch SGD.", {})], {"line_spacing": 1.3}),
    ([("2.  ", {"bold": True, "color": NAVY}),
      ("Chứng minh hội tụ toàn cục", {"bold": True}),
      (":  L_com lồi theo α (Theorem 2)  +  Shamir–Zhang (Theorem 1)  "
       "⇒  tốc độ O(log T / √T).", {})],
     {"line_spacing": 1.3, "space_before": 8}),
    ([("3.  ", {"bold": True, "color": NAVY}),
      ("Hàm loss tổng hợp L_com", {"bold": True}),
      (":  loss chính  +  γ₁·L_pos  +  γ₂·L_sum  — giữ αₜ > 0 và Σαₜ ≈ T.", {})],
     {"line_spacing": 1.3, "space_before": 8}),
    ([("4.  ", {"bold": True, "color": NAVY}),
      ("Hai hiện thực cụ thể", {"bold": True}),
      (":  OPT-AdaBoost (trên SAMME) và OPT-GBDT, thí nghiệm trên dataset "
       "vài chục nghìn đến 11 triệu mẫu.", {})],
     {"line_spacing": 1.3, "space_before": 8}),
], default_size=18)
page_num(s, 3)
note(s, "4 ý cốt lõi. Tác giả tự khẳng định ý 2 là lần đầu một thuật toán Boosting "
        "có cam kết hội tụ toàn cục. Ý 1 mang tính plug-and-play — "
        "điểm nhóm em thấy thú vị nhất.")

# ====================================================================
# Slide 4 — Two evaluation criteria
# ====================================================================
s = add_slide()
slide_title(s, "Hai tiêu chí mà tác giả dùng để soi xét phương pháp cũ")
textbox(s, 0.8, 1.7, 11.7, 4, [
    ([("•  ", {"color": NAVY, "bold": True}),
      ("Tính hội tụ", {"bold": True}),
      (":  thuật toán có dẫn đến cực tiểu ", {}),
      ("toàn cục", {"italic": True}),
      (" của hàm mục tiêu hay không?", {})], {"line_spacing": 1.4}),
    ([("•  ", {"color": NAVY, "bold": True}),
      ("Tính tối ưu của trọng số", {"bold": True}),
      (":  từng αₜ có phải là nghiệm tốt nhất khi xét trong cả "
       "ensemble, hay chỉ tốt cục bộ ngay bước đó?", {})],
     {"line_spacing": 1.4, "space_before": 14}),
], default_size=20)
textbox(s, 1.2, 5.4, 11, 0.6, [
    ("Hai tiêu chí này là thước đo cho phần phê bình FSAM ngay sau đó.",
     {"size": 16, "color": GRAY, "italic": True, "align": PP_ALIGN.CENTER}),
])
page_num(s, 4)
note(s, "Đây là khung mà tác giả tự đặt ra. Hai tiêu chí — toàn cục và tối ưu — "
        "sẽ dẫn đến hai nhược điểm cụ thể của AdaBoost/GBDT ở slide kế tiếp.")

# ====================================================================
# Slide 5 — Weakness 1: Local optimum
# ====================================================================
s = add_slide()
slide_title(s, "Nhược điểm 1 — FSAM chỉ đạt local optimum")
textbox(s, 0.7, 1.45, 12, 6, [
    ("Trong SAMME, trọng số bước j tính theo:", {"size": 17}),
    ("αⱼ  =  arg min_α  L(y,  H_{j−1}(x)  +  α · hⱼ(x))",
     {"size": 19, "align": PP_ALIGN.CENTER, "color": NAVY,
      "italic": True, "space_before": 10, "space_after": 10}),
    ([("chỉ dựa trên ", {}),
      ("{hₜ}_{t<j}", {"italic": True}),
      ("  đã có, ", {}),
      ("\"mù\"", {"italic": True, "bold": True}),
      (" với learner sẽ thêm sau.", {})], {"size": 17}),
    ("", {"space_before": 12}),
    ("Nghiệm toàn cục thực sự phải thoả:", {"size": 17, "space_before": 6}),
    ("αⱼ*  =  arg min_α  L(y,  α₁h₁  +  …  +  α·hⱼ  +  …  +  α_T h_T)",
     {"size": 19, "align": PP_ALIGN.CENTER, "color": NAVY,
      "italic": True, "space_before": 10, "space_after": 10}),
    ("⇒  Hai biểu thức nói chung cho nghiệm khác nhau — "
     "FSAM không đảm bảo tối ưu toàn cục.",
     {"size": 16, "color": GRAY, "italic": True,
      "align": PP_ALIGN.CENTER, "space_before": 8}),
])
page_num(s, 5)
note(s, "Nhược điểm 1: FSAM là greedy, không nhìn về phía trước. "
        "Đây là động lực chính cho bài báo.")

# ====================================================================
# Slide 6 — Weakness 2: GBDT gradient fit
# ====================================================================
s = add_slide()
slide_title(s, "Nhược điểm 2 — GBDT fit gradient không đầy đủ")
textbox(s, 0.8, 1.65, 11.7, 5, [
    ([("•  ", {"color": NAVY, "bold": True}),
      ("Trong GBDT, mỗi cây hₜ được train để khớp với ", {}),
      ("negative gradient", {"bold": True}),
      (" của loss tại H_{t−1}(x).", {})],
     {"line_spacing": 1.4}),
    ([("•  ", {"color": NAVY, "bold": True}),
      ("Tức là chỉ tính đến t − 1 learner trước nó.", {})],
     {"line_spacing": 1.4, "space_before": 8}),
    ([("•  ", {"color": NAVY, "bold": True}),
      ("Toàn cục, cây \"tốt\" cho bước t phải fit gradient có tính đến ", {}),
      ("cả T − 1 learner còn lại", {"bold": True}),
      (".", {})],
     {"line_spacing": 1.4, "space_before": 8}),
    ([("•  ", {"color": NAVY, "bold": True}),
      ("Thông tin này không có sẵn lúc FSAM train.", {})],
     {"line_spacing": 1.4, "space_before": 8}),
], default_size=18)
textbox(s, 0.8, 5.7, 11.7, 1, [
    ("⇒  Sau khi FSAM dừng, vẫn còn không gian cải thiện α "
     "mà không cần đụng đến cây.",
     {"size": 18, "color": NAVY, "bold": True, "align": PP_ALIGN.CENTER}),
])
page_num(s, 6)
note(s, "Nhược điểm 2 áp riêng cho GBDT. Kết hợp 1 + 2 → ý tưởng Reweighted-Boosting: "
        "giữ nguyên cây, chỉ tối ưu lại trọng số.")

# ====================================================================
# Slide 7 — Original papers
# ====================================================================
s = add_slide()
slide_title(s, "Bốn bài báo gốc làm nền tảng")
add_table(s, 0.6, 1.5, 12.1, 4.5,
          [
              ["Bài", "Đóng góp", "Liên hệ với Reweighted-Boosting"],
              ["Freund & Schapire (1997)",
               "AdaBoost gốc",
               "Cung cấp exponential loss; nền tảng cho L_exp"],
              ["Zhu et al. (2009)  —  SAMME",
               "AdaBoost đa lớp + mã hoá g(y)",
               "Bước 1 của OPT-AdaBoost"],
              ["Friedman (2001)  —  GBDT",
               "Boosting góc nhìn gradient + shrinkage",
               "Bước 1 của OPT-GBDT"],
              ["Shamir & Zhang (2013)",
               "Hội tụ SGD trên hàm convex non-smooth",
               "Cơ sở cho Theorem 1 — tốc độ O(log T / √T)"],
          ],
          col_widths=[1.6, 2.4, 3.4],
          head_size=14, body_size=13)
page_num(s, 7)
note(s, "Bốn cột chống của bài báo. AdaBoost + SAMME + GBDT cung cấp Bước 1; "
        "Shamir–Zhang cung cấp đảm bảo lý thuyết cho Bước 2.")

# ====================================================================
# Slide 8 — Three reasons
# ====================================================================
s = add_slide()
slide_title(s, "Vì sao tác giả chọn \"cố định {hₜ}, chỉ tối ưu α\"?")
textbox(s, 0.7, 1.55, 12, 5.4, [
    ([("1.  ", {"bold": True, "color": NAVY}),
      ("Bài toán trở nên lồi.", {"bold": True}),
      ("  H(x) = Σₜ αₜ hₜ(x) tuyến tính theo α  ⇒  cả L_exp và L_cross đều lồi  "
       "⇒  cực tiểu toàn cục là khái niệm rõ nghĩa.", {})],
     {"line_spacing": 1.35}),
    ([("2.  ", {"bold": True, "color": NAVY}),
      ("Chi phí chấp nhận được.", {"bold": True}),
      ("  Pre-compute tensor P[i,t,k] = g_k(hₜ(xᵢ)) một lần — O(NTK); "
       "mỗi bước SGD chỉ O(BTK), nhỏ hơn rất nhiều so với chi phí train T cây ban đầu.", {})],
     {"line_spacing": 1.35, "space_before": 12}),
    ([("3.  ", {"bold": True, "color": NAVY}),
      ("Tương thích nhiều biến thể.", {"bold": True}),
      ("  Bước 1 có thể là SAMME, GBDT, XGBoost, LightGBM — "
       "bước 2 luôn là gradient descent theo α.", {})],
     {"line_spacing": 1.35, "space_before": 12}),
], default_size=18)
page_num(s, 8)
note(s, "3 lý do nhóm em hiểu được. Điểm 3 đặc biệt thú vị: phương pháp như một "
        "module add-on, không gắn cứng vào thuật toán nền nào.")

# ====================================================================
# Slide 9 — FSAM
# ====================================================================
s = add_slide()
slide_title(s, "Nền tảng 1 — Forward Stagewise Additive Modeling (FSAM)")
textbox(s, 0.7, 1.55, 12, 5, [
    ("Mô hình ensemble cộng tính:", {"size": 17}),
    ("H(x)  =  Σₜ₌₁ᵀ  αₜ · hₜ(x)",
     {"size": 22, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 10, "space_after": 14}),
    ("Mỗi bước t, FSAM giải bài toán:", {"size": 17}),
    ("(αₜ, hₜ)  =  arg min_(α, h)  L(y,  H_{t−1}(x)  +  α · h(x))",
     {"size": 21, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 10, "space_after": 14}),
    ("Biến bài toán tối ưu trên không gian hàm số thành chuỗi bài toán nhỏ — "
     "dễ cài đặt, nhưng chỉ đạt cực tiểu cục bộ.",
     {"size": 15, "color": GRAY, "italic": True, "align": PP_ALIGN.CENTER}),
])
page_num(s, 9)
note(s, "FSAM là khung chung. Đây là khởi điểm — Reweighted-Boosting chính là "
        "cải thiện FSAM ở bước hậu tối ưu.")

# ====================================================================
# Slide 10 — SAMME + L_exp
# ====================================================================
s = add_slide()
slide_title(s, "Nền tảng 2 — SAMME encoding & exponential loss")
textbox(s, 0.7, 1.55, 12, 5.5, [
    ("Mã hoá nhãn đa lớp (Zhu 2009):", {"size": 17}),
    ("gⱼ(y)  =  +1   nếu  y = j ;       gⱼ(y)  =  −1/(K−1)   nếu  y ≠ j",
     {"size": 19, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 10, "space_after": 16}),
    ("Exponential loss:", {"size": 17}),
    ("L_exp  =  (1/N)  Σᵢ  exp( −(1/K) · g(yᵢ)ᵀ H(xᵢ) )",
     {"size": 20, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 10, "space_after": 14}),
    ([("H tuyến tính theo α  +  exp(·) lồi  ⇒  L_exp ", {}),
      ("lồi theo α", {"bold": True}),
      ("  (viên đá nền cho Theorem 2).", {})],
     {"size": 16, "align": PP_ALIGN.CENTER, "color": GRAY,
      "italic": True}),
])
page_num(s, 10)
note(s, "SAMME tổng quát hoá AdaBoost cho đa lớp. Mã hoá g(y) giúp viết exponential "
        "loss gọn gàng. Tính lồi là chìa khoá đảm bảo hội tụ toàn cục ở bước 2.")

# ====================================================================
# Slide 11 — Cross-entropy
# ====================================================================
s = add_slide()
slide_title(s, "Nền tảng 3 — Cross-entropy + softmax (cho GBDT)")
textbox(s, 0.7, 1.55, 12, 5.5, [
    ("Hàm mất mát:", {"size": 17}),
    ("L_cross  =  −(1/N)  Σᵢ Σₖ  y_{ik} · log softmax_k( H(xᵢ) )",
     {"size": 20, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 10, "space_after": 16}),
    ("Gradient có dạng residual rất gọn:", {"size": 17}),
    ("∂L_cross / ∂αₜ  =  (1/N) Σᵢ Σₖ  ( softmax_k(H(xᵢ)) − y_{ik} ) · hₜᵏ(xᵢ)",
     {"size": 19, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 10, "space_after": 14}),
    ("Cross-entropy qua softmax cũng lồi theo logit H — nên lồi theo α.",
     {"size": 16, "align": PP_ALIGN.CENTER, "color": GRAY,
      "italic": True}),
])
page_num(s, 11)
note(s, "Bên phía GBDT dùng cross-entropy thay vì exponential. "
        "Gradient = softmax − one-hot, rất tiện cài đặt.")

# ====================================================================
# Slide 12 — SGD convergence
# ====================================================================
s = add_slide()
slide_title(s, "Nền tảng 4 — Hội tụ SGD (Shamir & Zhang 2013)")
# Box around theorem
box = s.shapes.add_textbox(Inches(1.5), Inches(1.9), Inches(10.3), Inches(2.2))
box.fill.solid()
box.fill.fore_color.rgb = RGBColor(0xEB, 0xF3, 0xFB)
box.line.color.rgb = NAVY
box.line.width = Pt(1)
tf = box.text_frame
tf.word_wrap = True
tf.margin_left = Inches(0.3)
tf.margin_right = Inches(0.3)
tf.margin_top = Inches(0.18)
tf.margin_bottom = Inches(0.18)
p = tf.paragraphs[0]
r = p.add_run()
r.text = "Theorem 1 (paraphrase)"
r.font.name = FONT; r.font.size = Pt(18); r.font.bold = True; r.font.color.rgb = NAVY
p2 = tf.add_paragraph()
p2.space_before = Pt(8)
r2 = p2.add_run()
r2.text = ("SGD trên hàm convex non-smooth hội tụ với tốc độ "
           "O( log T / √T )  sau T vòng lặp — gần đạt minimax rate.")
r2.font.name = FONT; r2.font.size = Pt(18); r2.font.italic = True

textbox(s, 0.7, 4.5, 12, 2, [
    ("Ghép với Theorem 2 (tính lồi của L_com):", {"size": 17}),
    ("⇒  Reweighted-Boosting hội tụ về cực tiểu toàn cục của L_com.",
     {"size": 19, "bold": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 12}),
])
page_num(s, 12)
note(s, "Đây là tuyên bố lý thuyết quan trọng nhất của bài báo. "
        "Nhờ Shamir–Zhang mà phương pháp không chỉ là mẹo thực hành.")

# ====================================================================
# Slide 13 — L_com
# ====================================================================
s = add_slide()
slide_title(s, "Hàm loss tổng hợp  L_com  (Phương trình 28)")
textbox(s, 0.7, 1.5, 12, 5.5, [
    ("OPT-AdaBoost:", {"size": 17, "bold": True}),
    ("L_Ada  =  L_exp  +  γ₁ · L_pos  +  γ₂ · L_sum",
     {"size": 21, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 8, "space_after": 10}),
    ("OPT-GBDT:", {"size": 17, "bold": True}),
    ("L_gb  =  L_cross  +  γ₁ · L_pos  +  γ₂ · L_sum",
     {"size": 21, "italic": True, "color": NAVY,
      "align": PP_ALIGN.CENTER, "space_before": 8, "space_after": 14}),
    ("Hai ràng buộc:", {"size": 17, "bold": True}),
    ([("L_pos  =  Σₜ exp(−αₜ)", {"italic": True, "color": NAVY}),
      ("        (ép αₜ > 0)", {"color": GRAY, "italic": True})],
     {"size": 18, "align": PP_ALIGN.CENTER, "space_before": 8}),
    ([("L_sum  =  ( Σₜ αₜ − T )²", {"italic": True, "color": NAVY}),
      ("        (tránh scale degeneracy)", {"color": GRAY, "italic": True})],
     {"size": 18, "align": PP_ALIGN.CENTER, "space_before": 6}),
])
page_num(s, 13)
note(s, "Đây là công thức trung tâm. Loss chính + 2 ràng buộc làm ổn định SGD. "
        "Hai ràng buộc nhỏ nhưng cần thiết — không có thì SGD không chạy ổn.")

# ====================================================================
# Slide 14 — Gradients
# ====================================================================
s = add_slide()
slide_title(s, "Các gradient để cài đặt")
add_table(s, 0.6, 1.55, 12.1, 4.5,
          [
              ["Thành phần", "Gradient  ∂/∂αₜ", "Eq."],
              ["L_exp",
               "mean_i [ exp(−gᵀH/K) · (−1/K) · g(yᵢ)ᵀ g(hₜ(xᵢ)) ]",
               "18"],
              ["L_cross",
               "(1/N) Σᵢ Σₖ  ( softmax_k(H(xᵢ)) − y_{ik} ) · hₜᵏ(xᵢ)",
               "26"],
              ["L_pos",
               "− exp(−αₜ)",
               "16"],
              ["L_sum",
               "2 · ( Σₜ αₜ − T )",
               "29"],
          ],
          col_widths=[1.6, 5.2, 0.7],
          head_size=14, body_size=13)
textbox(s, 0.6, 6.3, 12.1, 0.7, [
    ("Gradient tổng = gradient chính  +  γ₁ · ∂L_pos/∂αₜ  +  γ₂ · ∂L_sum/∂αₜ",
     {"size": 14, "color": GRAY, "italic": True, "align": PP_ALIGN.CENTER}),
])
page_num(s, 14)
note(s, "Bốn gradient. Hai đầu là phần chính, hai sau là regularizer. "
        "Cộng có trọng số γ₁, γ₂ là ra gradient tổng.")

# ====================================================================
# Slide 15 — Algorithm 2
# ====================================================================
s = add_slide()
slide_title(s, "Algorithm 2 — 8 bước")
algo = [
    ("1.", "Train SAMME / GBDT  →  thu  {hₜ}  và  α' ban đầu", False),
    ("2.", "Khởi tạo  α*  ←  α'", False),
    ("3.", "Tính trước  P[i,t,k] = g_k(hₜ(xᵢ))  trên train set", False),
    ("4.", "Lấy mini-batch  ℐ  ngẫu nhiên", False),
    ("5.", "Tính  ∇L_com  theo α*  trên ℐ        (cốt lõi)", True),
    ("6.", "Cập nhật  α*  ←  α*  −  lr · ∇L        (cốt lõi)", True),
    ("7.", "Lặp bước 4–6 trong  n_iter  vòng", False),
    ("8.", "Trả về  H*(x)  =  Σₜ αₜ* · hₜ(x)", False),
]
paras = []
for i, (num, text, core) in enumerate(algo):
    color = NAVY if core else BLACK
    paras.append(([
        (num + "  ", {"bold": True, "color": NAVY, "size": 18}),
        (text, {"bold": core, "color": color, "size": 18}),
    ], {"line_spacing": 1.3, "space_before": 4 if i > 0 else 0}))
textbox(s, 0.9, 1.55, 11.7, 5.5, paras, default_size=18)
page_num(s, 15)
note(s, "8 bước nhưng chỉ bước 5–6 là phần mới. Phần còn lại là chuẩn bị và "
        "hậu cần. Cài đặt rất ngắn — khoảng 100 dòng Python.")

# ====================================================================
# Slide 16 — Datasets (paper)
# ====================================================================
s = add_slide()
slide_title(s, "Tập dữ liệu trong bài báo gốc")
add_table(s, 1.4, 1.55, 10.5, 4,
          [
              ["Dataset", "N", "D", "K", "Loại"],
              ["EEG Eye State",   "14 980",     "14", "2", "Nhị phân"],
              ["Connect-4",       "67 557",     "42", "3", "Đa lớp"],
              ["Covertype",       "581 012",    "54", "7", "Đa lớp"],
              ["Airline",         "539 383",    "8",  "2", "Nhị phân"],
              ["Higgs Boson",     "11 000 000", "28", "2", "Nhị phân"],
          ],
          col_widths=[2.5, 1.4, 0.7, 0.7, 1.4],
          head_size=14, body_size=13)
textbox(s, 0.7, 6.0, 12, 0.8, [
    ("Quy mô trải rộng từ 15K đến 11M mẫu — đánh giá ở nhiều mức kích thước. "
     "Đều công khai (UCI / Kaggle).",
     {"size": 15, "color": GRAY, "italic": True, "align": PP_ALIGN.CENTER}),
])
page_num(s, 16)
note(s, "5 dataset, đều công khai. Connect-4 là dataset nhóm em chọn để tái lập "
        "vì nằm giữa về kích thước.")

# ====================================================================
# Slide 17 — Goals & design
# ====================================================================
s = add_slide()
slide_title(s, "Mục tiêu & thiết kế thí nghiệm")
textbox(s, 0.7, 1.5, 12, 5.5, [
    ("Ba câu hỏi trọng tâm:", {"size": 18, "bold": True}),
    ([("1.  ", {"bold": True, "color": NAVY}),
      ("Sau FSAM, có còn không gian cải thiện thực sự nếu chỉ chỉnh α?", {})],
     {"size": 17, "space_before": 8, "line_spacing": 1.3}),
    ([("2.  ", {"bold": True, "color": NAVY}),
      ("OPT-* có thường tốt hơn / không kém baseline trên cùng dataset không?", {})],
     {"size": 17, "space_before": 4, "line_spacing": 1.3}),
    ([("3.  ", {"bold": True, "color": NAVY}),
      ("γ₁, γ₂, n_iter, lr ảnh hưởng thế nào tới accuracy và tốc độ hội tụ?", {})],
     {"size": 17, "space_before": 4, "line_spacing": 1.3}),

    ("Thiết kế:",
     {"size": 18, "bold": True, "space_before": 14}),
    ("Cùng cây độ sâu 3, cùng số estimators;  10-fold stratified CV;  "
     "Accuracy (+ F1 cho tập mất cân bằng).",
     {"size": 17, "space_before": 6}),

    ("Điểm có thể phản biện:",
     {"size": 18, "bold": True, "color": GRAY, "space_before": 14}),
    ("Không có bảng wall-clock time trực tiếp;  "
     "không có ablation L_pos / L_sum.",
     {"size": 16, "color": GRAY, "italic": True, "space_before": 4}),
])
page_num(s, 17)
note(s, "Thiết kế tương đối công bằng nhưng thiếu hai thứ: timing và ablation "
        "regularizer. Đây là khoảng trống nhóm em thử bù ở phần phụ lục.")

# ====================================================================
# Slide 18 — Advantages
# ====================================================================
s = add_slide()
slide_title(s, "Điểm có lợi (theo bài báo)")
adv = [
    ("Cải thiện accuracy",
     "0,3 – 1,5% trên các bộ lớn (Connect-4, Airline, Covertype)."),
    ("Đảm bảo lý thuyết",
     "Thuật toán Boosting đầu tiên có cam kết hội tụ global optimum."),
    ("Framework tổng quát",
     "Chỉ cần thay Bước 1 để dùng cho XGBoost / LightGBM."),
    ("Ổn định",
     "L_pos và L_sum giữ SGD không phân kỳ; tránh αₜ âm hoặc scale vô hạn."),
    ("Loss giảm mạnh",
     "78 – 93% sau bước 2 ⇒ xác nhận dư địa cải thiện sau FSAM."),
]
paras = []
for i, (label, desc) in enumerate(adv):
    paras.append(([
        ("•  ", {"color": NAVY, "bold": True}),
        (label, {"bold": True}),
        (":  " + desc, {})
    ], {"size": 18, "line_spacing": 1.3, "space_before": 8 if i > 0 else 0}))
textbox(s, 0.9, 1.55, 11.7, 5.5, paras, default_size=18)
page_num(s, 18)
note(s, "5 điểm mạnh tác giả tự công bố. Accuracy cải thiện không lớn nhưng nhất "
        "quán; loss giảm rất sâu chứng tỏ α ban đầu cách xa optimum.")

# ====================================================================
# Slide 19 — Disadvantages
# ====================================================================
s = add_slide()
slide_title(s, "Điểm hạn chế")
dis = [
    ("Chi phí + memory",
     "Pre-compute tensor P[N,T,K] cần O(N·T·K) bộ nhớ — khó scale lên dữ liệu rất lớn."),
    ("Nhạy siêu tham số",
     "γ₁, γ₂, n_iter, lr phải tune riêng từng dataset; không có heuristic tự động."),
    ("Phụ thuộc bước 1",
     "Nếu {hₜ} đã yếu thì bước 2 cũng không cứu được."),
    ("Tập nhỏ không có dư địa",
     "Wine 178 mẫu — OPT-AdaBoost không cải thiện được."),
]
paras = []
for i, (label, desc) in enumerate(dis):
    paras.append(([
        ("•  ", {"color": NAVY, "bold": True}),
        (label, {"bold": True}),
        (":  " + desc, {})
    ], {"size": 18, "line_spacing": 1.35, "space_before": 12 if i > 0 else 0}))
textbox(s, 0.9, 1.55, 11.7, 5.5, paras, default_size=18)
page_num(s, 19)
note(s, "Hạn chế chính. Điểm 1 (memory) đặc biệt cản đường khi N lên đến triệu. "
        "Tác giả thừa nhận một phần ở Conclusion nhưng không trong Abstract.")

# ====================================================================
# Slide 20 — Abstract vs Conclusion
# ====================================================================
s = add_slide()
slide_title(s, "Abstract có khớp với Conclusion không?")
add_table(s, 0.6, 1.5, 12.1, 4.6,
          [
              ["Nội dung", "Abstract", "Kết luận", "Đánh giá"],
              ["FSAM chỉ đạt local optimum",
               "✓", "✓", "Khớp"],
              ["Cố định {hₜ}, tối ưu α bằng SGD",
               "✓", "✓", "Khớp"],
              ["Chứng minh hội tụ global",
               "✓", "✓", "Khớp"],
              ["Kết quả thực nghiệm cải thiện",
               "✓ (lạc quan)", "✓", "Abstract hơi lạc quan"],
              ["Hướng mở rộng (XGBoost…)",
               "✗", "✓", "Kết luận đầy đủ hơn"],
              ["Hạn chế chi phí",
               "✗", "✓ (một phần)", "Kết luận trung thực hơn"],
          ],
          col_widths=[3.6, 1.0, 1.2, 2.4],
          head_size=14, body_size=13)
textbox(s, 0.7, 6.2, 12, 0.6, [
    ("Khớp về nội dung chính. Abstract giấu hạn chế và hướng mở rộng — "
     "dễ hiểu vì cần thu hút người đọc.",
     {"size": 14, "color": GRAY, "italic": True, "align": PP_ALIGN.CENTER}),
])
page_num(s, 20)
note(s, "Abstract và Conclusion thống nhất về vấn đề + phương pháp + chứng minh. "
        "Khác biệt chỉ ở chi tiết phụ. Dấu hiệu bài báo được biên tập cẩn thận.")

# ====================================================================
# Slide 21 — Appendix setup
# ====================================================================
s = add_slide()
slide_title(s, "Phụ lục — Thực nghiệm tái lập của nhóm: thiết lập")
items = [
    ("Code", "Tự re-implement OPT-AdaBoost và OPT-GBDT  "
             "(reweighted_boosting.py, ~470 dòng).  Không dùng code của tác giả."),
    ("Dataset", "Breast Cancer (569), Wine (178), Digits (1797) từ sklearn  +  "
                "Connect-4 (67 557) qua OpenML."),
    ("Baseline", "AdaBoostClassifier (SAMME) và GradientBoostingClassifier của sklearn — "
                 "cùng cây độ sâu 3 và số estimators."),
    ("Metric", "5-fold stratified CV accuracy  +  wall-clock time / fit."),
    ("Quy mô", "Nhỏ hơn đáng kể so với bài báo — chỉ mang tính kiểm chứng."),
]
paras = []
for i, (label, desc) in enumerate(items):
    paras.append(([
        ("•  ", {"color": NAVY, "bold": True}),
        (label, {"bold": True}),
        (":  " + desc, {})
    ], {"size": 17, "line_spacing": 1.3, "space_before": 10 if i > 0 else 0}))
textbox(s, 0.9, 1.55, 11.7, 5.5, paras, default_size=17)
page_num(s, 21)
note(s, "Đây là phần nhóm em tự làm. Nhấn mạnh: tự re-implement, không dùng code "
        "tác giả; quy mô nhỏ hơn bài báo (không có Higgs 11M…).")

# ====================================================================
# Slide 22 — Appendix results
# ====================================================================
s = add_slide()
slide_title(s, "Phụ lục: Kết quả tái lập (5-fold CV)")
# Build table with a sub-header rows for branch
data = [
    ["Dataset", "Baseline", "Reweighted", "Δ acc", "Time / fit"],
    ["AdaBoost branch  (SAMME vs OPT-AdaBoost)", "", "", "", ""],
    ["Breast Cancer (569)", "0,9525", "0,9561", "+0,36%", "0,08 → 0,12 s"],
    ["Wine (178)",          "0,9325", "0,9325", "0",     "0,03 → 0,06 s"],
    ["Digits (1797)",       "0,9093", "0,9087", "−0,06%", "0,40 → 0,50 s"],
    ["Connect-4 (67k)",     "0,7473", "0,7520", "+0,47%", "2,40 → 2,71 s"],
    ["GBDT branch  (GBDT vs OPT-GBDT)", "", "", "", ""],
    ["Breast Cancer (569)", "0,9508", "0,9490", "−0,18%", "0,14 → 0,16 s"],
    ["Wine (178)",          "0,9214", "0,9214", "0",     "0,08 → 0,11 s"],
    ["Digits (1797)",       "0,9605", "0,9605", "0",     "4,87 → 5,15 s"],
    ["Connect-4 (67k)",     "0,7290", "0,7293", "+0,03%", "6,82 → 7,23 s"],
]
tbl = add_table(s, 0.6, 1.45, 12.1, 5.5, data,
                col_widths=[3.6, 1.5, 1.6, 1.3, 2.0],
                head_size=13, body_size=12, header_rows=1)
# Make the sub-section header rows visually distinct
for sub_row in (1, 6):
    for c in range(5):
        cell = tbl.cell(sub_row, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY_LIGHT
        tf = cell.text_frame
        for para in tf.paragraphs:
            for run in para.runs:
                run.font.color.rgb = WHITE
                run.font.bold = True
                run.font.italic = True
                run.font.size = Pt(12)
# Highlight Connect-4 AdaBoost row (row 5) and bold
for c in range(5):
    cell = tbl.cell(5, c)
    cell.fill.solid()
    cell.fill.fore_color.rgb = RGBColor(0xFF, 0xF6, 0xD9)
    for para in cell.text_frame.paragraphs:
        for run in para.runs:
            run.font.bold = True
page_num(s, 22)
note(s, "Connect-4 OPT-AdaBoost +0,47% — vào đúng khoảng paper claim 0,3–1,5%. "
        "OPT-GBDT chỉ +0,03% — chưa tái lập được đầy đủ. "
        "Tập nhỏ không cải thiện — khớp cảnh báo của paper.")

# ====================================================================
# Slide 23 — Appendix observations
# ====================================================================
s = add_slide()
slide_title(s, "Phụ lục: Quan sát & bình luận")
obs = [
    "Tập nhỏ  ≈  baseline  — đúng cảnh báo của bài báo (dư địa cải thiện đã bão hoà).",
    "Connect-4 OPT-AdaBoost +0,47%  — nằm trong khoảng 0,3 – 1,5% mà paper claim.",
    "Connect-4 OPT-GBDT chỉ +0,03%  — chưa tái lập được mức paper.  "
    "Khả năng do (i) hyperparameter chưa tune kỹ; (ii) cài đặt khác code gốc.",
    "Overhead 10 – 50% so với baseline — hợp lý với nhận định của paper.",
    "Ablation L_pos / L_sum trên Digits:  |Δ| < 0,1%  — không informative  "
    "vì α không di chuyển đủ khi base model đã saturated.",
]
paras = []
for i, t in enumerate(obs):
    paras.append(([
        (f"{i+1}.  ", {"bold": True, "color": NAVY}),
        (t, {})
    ], {"size": 17, "line_spacing": 1.35, "space_before": 10 if i > 0 else 0}))
textbox(s, 0.9, 1.55, 11.7, 5.5, paras, default_size=17)
page_num(s, 23)
note(s, "5 điểm quan sát. Quan trọng nhất: kết quả nhóm một phần tái lập, không hoàn "
        "toàn — trung thực thừa nhận chứ không tô hồng.")

# ====================================================================
# Slide 24 — Q&A
# ====================================================================
s = add_slide()
textbox(s, 0.5, 3.0, 12.3, 1.2, [
    ("Xin cảm ơn thầy cô",
     {"size": 44, "bold": True, "color": NAVY, "align": PP_ALIGN.CENTER}),
])
line = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
                              Inches(5.0), Inches(4.4),
                              Inches(8.3), Inches(4.4))
line.line.color.rgb = NAVY
line.line.width = Pt(1)
textbox(s, 0.5, 4.6, 12.3, 0.7, [
    ("Q & A",
     {"size": 28, "color": GRAY, "italic": True, "align": PP_ALIGN.CENTER}),
])
note(s, "Slide kết. Mở thảo luận. Sẵn sàng nhận câu hỏi về: "
        "(a) công thức gradient cụ thể; "
        "(b) chi tiết cài đặt; "
        "(c) lý do tái lập GBDT chưa đầy đủ.")

# ============ SAVE ============
import os
out_path = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "..", "docs", "slides.pptx"
)
prs.save(out_path)
print(f"Saved: {out_path}")
print(f"Total slides: {len(prs.slides)}")
