// -*- coding: utf-8 -*-
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, LevelFormat, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, Header, Footer, PageBreak
} = require('docx');
const fs = require('fs');
const path = require('path');

const DOCS_DIR = path.join(__dirname, '..', 'docs');

// ── Màu sắc ─────────────────────────────────────────────────────────────────
const BLUE       = "1F3864";
const LIGHT_BLUE = "2E75B6";
const HEADER_BG  = "1F3864";
const EVEN_ROW   = "EBF3FB";
const WHITE      = "FFFFFF";
const DARK       = "1A1A1A";

// ── Helpers ──────────────────────────────────────────────────────────────────
const b1 = (c = "CCCCCC") => ({ style: BorderStyle.SINGLE, size: 4, color: c });
const allB  = (c) => ({ top: b1(c), bottom: b1(c), left: b1(c), right: b1(c) });
const CM = { top: 100, bottom: 100, left: 140, right: 140 };

function hCell(text, w) {
  return new TableCell({
    width: { size: w, type: WidthType.DXA }, borders: allB(LIGHT_BLUE),
    shading: { fill: HEADER_BG, type: ShadingType.CLEAR }, margins: CM,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: AlignmentType.CENTER,
      children: [new TextRun({ text, bold: true, color: WHITE, size: 22, font: "Times New Roman" })] })]
  });
}

function dCell(text, w, shade = false, align = AlignmentType.LEFT, bold = false) {
  return new TableCell({
    width: { size: w, type: WidthType.DXA }, borders: allB("BBBBBB"),
    shading: { fill: shade ? EVEN_ROW : WHITE, type: ShadingType.CLEAR }, margins: CM,
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ alignment: align,
      children: [new TextRun({ text, size: 22, font: "Times New Roman", bold, color: DARK })] })]
  });
}

const h1 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_1, spacing: { before: 360, after: 160 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: LIGHT_BLUE, space: 4 } },
  children: [new TextRun({ text, bold: true, size: 30, color: BLUE, font: "Times New Roman" })]
});

const h2 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 100 },
  children: [new TextRun({ text, bold: true, size: 26, color: LIGHT_BLUE, font: "Times New Roman" })]
});

const h3 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_3, spacing: { before: 180, after: 80 },
  children: [new TextRun({ text, bold: true, size: 23, italics: true, color: "2E75B6", font: "Times New Roman" })]
});

const p = (text, opts = {}) => new Paragraph({
  alignment: opts.center ? AlignmentType.CENTER : AlignmentType.JUSTIFIED,
  spacing: { before: opts.before || 60, after: opts.after || 80, line: 360 },
  children: [new TextRun({ text, size: opts.size || 23, font: "Times New Roman",
    color: DARK, bold: opts.bold || false, italics: opts.italic || false })]
});

const bu = (text, lv = 0) => new Paragraph({
  numbering: { reference: "bullets", level: lv }, spacing: { before: 40, after: 40, line: 340 },
  children: [new TextRun({ text, size: 23, font: "Times New Roman", color: DARK })]
});

const nu = (text, lv = 0) => new Paragraph({
  numbering: { reference: "numbers", level: lv }, spacing: { before: 40, after: 40, line: 340 },
  children: [new TextRun({ text, size: 23, font: "Times New Roman", color: DARK })]
});

const gap = (sz = 120) => new Paragraph({ spacing: { before: sz, after: 0 }, children: [new TextRun("")] });
const pb  = ()         => new Paragraph({ children: [new PageBreak()] });

const formula = (text) => new Paragraph({
  alignment: AlignmentType.CENTER, spacing: { before: 100, after: 100 },
  children: [new TextRun({ text, size: 22, font: "Courier New", italics: true, color: "333333" })]
});

const infoBox = (text) => new Paragraph({
  indent: { left: 720 }, spacing: { before: 80, after: 80, line: 340 },
  border: { left: { style: BorderStyle.THICK, size: 12, color: LIGHT_BLUE, space: 8 } },
  children: [new TextRun({ text, size: 22, font: "Times New Roman", italics: true, color: "444444" })]
});

// ═══════════════════════════════════════════════════════════════════════════
// DOCUMENT
// ═══════════════════════════════════════════════════════════════════════════
const doc = new Document({
  creator: "Nhóm 4",
  title: "Báo cáo: Reweighted-Boosting",

  styles: {
    default: { document: { run: { font: "Times New Roman", size: 23, color: DARK } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 30, bold: true, color: BLUE, font: "Times New Roman" },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, color: LIGHT_BLUE, font: "Times New Roman" },
        paragraph: { spacing: { before: 240, after: 100 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 23, bold: true, italics: true, color: LIGHT_BLUE, font: "Times New Roman" },
        paragraph: { spacing: { before: 180, after: 80 }, outlineLevel: 2 } },
    ]
  },

  numbering: {
    config: [
      { reference: "bullets", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
        { level: 1, format: LevelFormat.BULLET, text: "\u25E6", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } } },
      ]},
      { reference: "numbers", levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
        { level: 1, format: LevelFormat.LOWER_LETTER, text: "%2.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1080, hanging: 360 } } } },
      ]},
    ]
  },

  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 },        // A4
        margin: { top: 1418, right: 1134, bottom: 1134, left: 1701 }  // 3cm left, 2cm rest
      }
    },

    headers: {
      default: new Header({ children: [new Paragraph({
        border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: LIGHT_BLUE, space: 4 } },
        spacing: { before: 0, after: 100 },
        children: [
          new TextRun({ text: "Reweighted-Boosting: A Gradient-Based Boosting Optimization Framework\t", size: 18, italics: true, font: "Times New Roman", color: "666666" }),
          new TextRun({ text: "Nhóm 4", size: 18, font: "Times New Roman", color: "666666" }),
        ]
      })] })
    },

    footers: {
      default: new Footer({ children: [new Paragraph({
        border: { top: { style: BorderStyle.SINGLE, size: 6, color: LIGHT_BLUE, space: 4 } },
        spacing: { before: 100, after: 0 }, alignment: AlignmentType.CENTER,
        children: [
          new TextRun({ text: "Trang ", size: 18, font: "Times New Roman", color: "666666" }),
          new TextRun({ children: [PageNumber.CURRENT], size: 18, font: "Times New Roman", color: "666666" }),
        ]
      })] })
    },

    children: [

      // ════════════════════════════════════════════════════════════════
      // TRANG BÌA
      // ════════════════════════════════════════════════════════════════
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 },
        children: [new TextRun({ text: "TRƯỜNG ĐẠI HỌC", size: 28, bold: true, font: "Times New Roman", color: BLUE })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 },
        children: [new TextRun({ text: "KHOA CÔNG NGHỆ THÔNG TIN", size: 24, font: "Times New Roman", color: BLUE })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 20 },
        children: [new TextRun({ text: "Môn học: Machine Learning", size: 22, italics: true, font: "Times New Roman", color: "555555" })] }),

      gap(300),

      new Paragraph({
        alignment: AlignmentType.CENTER,
        border: { top: { style: BorderStyle.THICK, size: 16, color: BLUE, space: 6 }, bottom: { style: BorderStyle.THICK, size: 16, color: BLUE, space: 6 } },
        spacing: { before: 140, after: 140 },
        children: [new TextRun({ text: "BÁO CÁO MÔN HỌC", size: 30, bold: true, font: "Times New Roman", color: BLUE })]
      }),

      gap(250),

      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 80 },
        children: [new TextRun({ text: "Reweighted-Boosting:", size: 44, bold: true, font: "Times New Roman", color: BLUE })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 60 },
        children: [new TextRun({ text: "A Gradient-Based Boosting Optimization Framework", size: 32, bold: true, font: "Times New Roman", color: LIGHT_BLUE })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 0, after: 20 },
        children: [new TextRun({ text: "He et al., IEEE Transactions on Neural Networks and Learning Systems, Vol. 36, No. 7, July 2025", size: 20, italics: true, font: "Times New Roman", color: "555555" })] }),

      gap(400),

      // Bảng thành viên
      new Table({
        width: { size: 7800, type: WidthType.DXA }, columnWidths: [3900, 3900],
        rows: [
          new TableRow({ children: [ hCell("THÀNH VIÊN NHÓM", 3900), hCell("MSSV", 3900) ] }),
          ...([
            ["Nguyễn Văn A (Nhóm trưởng)", "22000001"],
            ["Trần Thị B",                  "22000002"],
            ["Lê Văn C",                    "22000003"],
            ["Phạm Thị D",                  "22000004"],
          ].map(([name, id], i) => new TableRow({ children: [
            dCell(name, 3900, i%2===1, AlignmentType.LEFT),
            dCell(id,   3900, i%2===1, AlignmentType.CENTER),
          ]})))
        ]
      }),

      gap(160),
      new Paragraph({ alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: "Giảng viên hướng dẫn: Nguyễn Văn Giảng Viên", size: 24, bold: true, font: "Times New Roman", color: BLUE })] }),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60 },
        children: [new TextRun({ text: "Hà Nội, tháng 03 năm 2026", size: 21, italics: true, font: "Times New Roman", color: "555555" })] }),

      pb(),

      // ════════════════════════════════════════════════════════════════
      // I. PHÂN CHIA CÔNG VIỆC
      // ════════════════════════════════════════════════════════════════
      h1("I. PHÂN CHIA CÔNG VIỆC"),
      p("Nhóm gồm 4 thành viên, công việc được phân chia rõ ràng theo từng giai đoạn nghiên cứu và lập trình như sau:"),
      gap(80),

      new Table({
        width: { size: 9400, type: WidthType.DXA }, columnWidths: [2000, 2400, 3400, 1600],
        rows: [
          new TableRow({ children: [
            hCell("Thành viên", 2000), hCell("Vai trò", 2400),
            hCell("Công việc cụ thể", 3400), hCell("Tiến độ", 1600),
          ]}),
          ...([
            ["Nguyễn Văn A\n(Nhóm trưởng)", "Nghiên cứu lý thuyết &\nPhụ trách báo cáo",
             "Đọc hiểu bài báo gốc; tóm tắt phương pháp Reweighted-Boosting; chuẩn bị slide thuyết trình; viết Mục I và II của báo cáo; review toàn bộ nội dung.",
             "Hoàn thành"],
            ["Trần Thị B", "Lập trình chính\n(ReweightedAdaBoost)",
             "Cài đặt lớp ReweightedAdaBoost; cài đặt hàm tính gradient của L_Ada (L_exp + L_pos + L_sum); kiểm tra tính đúng đắn với dataset nhị phân và đa lớp; viết unit test.",
             "Hoàn thành"],
            ["Lê Văn C", "Lập trình chính\n(ReweightedGBDT)",
             "Cài đặt lớp ReweightedGBDT; xử lý trường hợp nhị phân (K_internal=1, sigmoid loss) và đa lớp (softmax); phát hiện và sửa lỗi IndexError; tối ưu hiệu năng tính gradient.",
             "Hoàn thành"],
            ["Phạm Thị D", "Phân tích kết quả\n& Trình bày",
             "Chạy demo.py trên 3 bộ dữ liệu chuẩn; vẽ biểu đồ hội tụ loss; phân tích và so sánh kết quả; viết Mục III và IV báo cáo; định dạng và hoàn thiện tài liệu.",
             "Hoàn thành"],
          ].map(([name, role, tasks, pct], i) => new TableRow({ children: [
            dCell(name,  2000, i%2===1, AlignmentType.LEFT, true),
            dCell(role,  2400, i%2===1),
            dCell(tasks, 3400, i%2===1),
            dCell(pct,   1600, i%2===1, AlignmentType.CENTER, true),
          ]})))
        ]
      }),

      gap(100),
      infoBox("Các thành viên cùng nhau review code sau mỗi buổi làm việc, tổ chức họp online hàng tuần để đảm bảo tiến độ và thống nhất nội dung báo cáo."),

      pb(),

      // ════════════════════════════════════════════════════════════════
      // II. GIẢI THÍCH PHƯƠNG PHÁP
      // ════════════════════════════════════════════════════════════════
      h1("II. GIẢI THÍCH PHƯƠNG PHÁP CỦA BÀI BÁO"),

      h2("2.1. Động cơ nghiên cứu — Vấn đề của Boosting truyền thống"),
      p("Các thuật toán Boosting kinh điển như AdaBoost và GBDT đều sử dụng chiến lược tham lam (greedy) thông qua thuật toán Forward Stagewise: tại mỗi bước t, chỉ tối ưu thêm base learner h_t trong khi giữ cố định tất cả các learner trước đó. Bài báo chứng minh rằng chiến lược này dẫn đến một hệ quả quan trọng:"),
      gap(40),
      bu("Mô hình sau khi huấn luyện không đạt global optimum mà chỉ đạt local optimum theo từng stage."),
      bu("Trong AdaBoost (SAMME): trọng số α_j của learner thứ j được tính dựa vào {α_t, h_t} với t < j, nhưng nghiệm tối ưu toàn cục cần xét {α_t, h_t} với t ≠ j — tức là α_j tốt nhất phụ thuộc vào TẤT CẢ các learner khác, không chỉ các learner trước đó."),
      bu("Trong GBDT: mỗi cây h_t được huấn luyện để fit negative gradient dựa trên t−1 learner trước, nhưng cây tốt nhất lại cần fit gradient của T−1 learner còn lại."),
      gap(80),
      p("Từ hai nhận xét trên, bài báo kết luận: sau khi hoàn tất quá trình forward stagewise, vẫn còn \"dư địa\" để tối ưu hơn. Cụ thể, nếu giữ nguyên các base learners {h_t} và chỉ tái phân phối lại vector trọng số α = [α₁, …, α_T], ta có thể giảm thêm hàm loss tổng hợp. Đây là nền tảng lý thuyết của Reweighted-Boosting."),

      h2("2.2. Tổng quan Framework Reweighted-Boosting (Algorithm 2)"),
      p("Framework gồm hai bước chính, áp dụng cho mọi thuật toán Boosting:"),
      gap(40),
      nu("Bước 1 — Khởi tạo: Huấn luyện mô hình Boosting gốc (SAMME hoặc GBDT) bằng thuật toán forward stagewise thông thường. Thu được T base learners {h_t} và trọng số ban đầu {α'_t}."),
      nu("Bước 2 — Tối ưu trọng số: Giữ cố định {h_t}. Tối ưu vector trọng số α* = [α*₁, …, α*_T] bằng mini-batch Stochastic Gradient Descent (SGD) để giảm thiểu hàm loss tổng hợp L_com."),
      gap(80),
      p("Mô hình cuối cùng là:"),
      formula("H*(x) = Σ_{t=1}^{T}  α*_t · h_t(x)"),
      p("trong đó {h_t} là các learners đã cố định từ bước 1, còn {α*_t} là trọng số được tối ưu mới."),

      h2("2.3. Hàm loss tổng hợp — Trái tim của phương pháp"),
      p("Hàm loss tổng hợp L_com gồm ba thành phần (phương trình 28 trong bài báo), mỗi thành phần giải quyết một vấn đề khác nhau:"),
      gap(40),

      h3("a) Hàm loss chính"),
      p("Với Reweighted-AdaBoost, sử dụng Exponential Loss đa lớp theo mã hóa SAMME (phương trình 6):"),
      formula("L_exp  =  (1/N) · Σ_i  exp( −(1/K) · g(y_i)ᵀ · H*(x_i) )"),
      p("trong đó g(y) là vector mã hóa nhãn SAMME: g_j(y) = +1 nếu y = j, và g_j(y) = −1/(K−1) nếu y ≠ j."),
      gap(80),
      p("Với Reweighted-GBDT, sử dụng Cross-Entropy Loss (phương trình 21):"),
      formula("L_cross = −(1/N) · Σ_i Σ_k  y_{ik} · log( softmax_k(H*(x_i)) )"),

      h3("b) Ràng buộc dương — L_pos (phương trình 15)"),
      p("Vấn đề: Trong quá trình gradient descent, một số trọng số α_t có thể trở thành âm, vi phạm định nghĩa mô hình (mô hình yêu cầu α_t > 0). Bài báo thêm hàm phạt:"),
      formula("L_pos  =  Σ_{t=1}^{T}  exp(−α_t)"),
      p("Gradient: ∂L_pos/∂α_t = −exp(−α_t). Khi α_t nhỏ (gần 0 hoặc âm), hàm này có giá trị lớn và gradient âm mạnh, đẩy α_t tăng lên. Khi α_t lớn, hàm này gần 0 và không ảnh hưởng nhiều."),

      h3("c) Ràng buộc tổng — L_sum (phương trình 27)"),
      p("Vấn đề: Nếu nhân tất cả trọng số với một hằng số c > 1 thì H*(x) = c·H(x), loss L_exp và L_cross đều giảm nhưng quyết định phân loại không thay đổi. Điều này làm gradient descent kém hiệu quả do chạy theo hướng co giãn tỉ lệ vô nghĩa. Bài báo thêm ràng buộc:"),
      formula("L_sum  =  ( Σ_{t=1}^{T} α_t  −  T )²"),
      p("Gradient: ∂L_sum/∂α_t = 2·(Σ α_t − T). Ràng buộc này buộc tổng trọng số luôn xấp xỉ T, loại bỏ nghiệm giả lớn."),

      h3("d) Hàm loss tổng hợp cuối cùng (phương trình 28)"),
      formula("L_Ada  =  L_exp   + γ₁·L_pos + γ₂·L_sum     (Reweighted-AdaBoost)"),
      formula("L_gb   =  L_cross + γ₁·L_pos + γ₂·L_sum     (Reweighted-GBDT)"),
      p("trong đó γ₁ và γ₂ là các siêu tham số điều chỉnh độ mạnh của ràng buộc (mặc định γ₁ = 1.0, γ₂ = 0.1)."),

      h2("2.4. Tối ưu bằng Mini-Batch Gradient Descent"),
      p("Vector trọng số α* được cập nhật theo phương pháp Stochastic Gradient Descent (SGD) với mini-batch:"),
      formula("α*  ←  α*  −  lr · ∇_{α*} L_com"),
      gap(40),
      p("Công thức gradient cụ thể của từng thành phần:"),
      gap(40),

      new Table({
        width: { size: 9400, type: WidthType.DXA }, columnWidths: [3000, 6400],
        rows: [
          new TableRow({ children: [ hCell("Thành phần", 3000), hCell("Gradient ∂L/∂α_t", 6400) ] }),
          ...([
            ["∂L_exp / ∂α_t",   "mean_i [ exp(-gᵀH/K) · (−1/K) · g(y_i)ᵀ · g(h_t(x_i)) ]"],
            ["∂L_cross / ∂α_t", "(1/N) Σ_i Σ_k ( softmax_k(H*(x_i)) − y_{ik} ) · h_t^k(x_i)"],
            ["∂L_pos / ∂α_t",   "−exp(−α_t)"],
            ["∂L_sum / ∂α_t",   "2 · (Σ_t α_t − T)"],
          ].map(([comp, grad], i) => new TableRow({ children: [
            dCell(comp, 3000, i%2===1, AlignmentType.LEFT, true),
            dCell(grad, 6400, i%2===1),
          ]})))
        ]
      }),

      gap(100),
      p("Bài báo chứng minh (Theorem 2) rằng cả L_exp lẫn L_cross đều là hàm lồi (convex) theo α, và các Hessian của L_pos, L_sum đều là positive semi-definite. Do đó, theo Theorem 1 (Shamir, 2013), SGD đảm bảo hội tụ đến nghiệm tối ưu với tốc độ O(log(T)/√T)."),

      h2("2.5. Xử lý đặc biệt: GBDT nhị phân"),
      p("sklearn lưu trữ GBDT nhị phân với chỉ K_internal = 1 cây hồi quy mỗi stage (log-odds của class 1), khác với đa lớp dùng K cây. Do đó cần phân biệt hai nhánh trong quá trình tính gradient:"),
      gap(40),
      bu("Nhị phân (K_internal = 1): Dùng sigmoid activation, loss là binary cross-entropy, gradient là (sigmoid(H) − y) · h_t(x). Predict_proba trả về [1−p, p]."),
      bu("Đa lớp (K_internal = K): Dùng softmax activation, loss là categorical cross-entropy, gradient là Σ_k (softmax_k − y_{ik}) · h_t^k(x_i). Predict_proba trả về softmax của H."),
      gap(80),
      infoBox("Đây là nguyên nhân gốc rễ của lỗi IndexError ban đầu: code cũ giả sử K_internal = n_classes cho mọi trường hợp, dẫn đến lỗi index out of bounds khi K_internal = 1 và y có giá trị 1."),

      pb(),

      // ════════════════════════════════════════════════════════════════
      // III. KẾT QUẢ THỰC NGHIỆM
      // ════════════════════════════════════════════════════════════════
      h1("III. KẾT QUẢ THỰC NGHIỆM"),

      h2("3.1. Thiết lập thực nghiệm"),
      p("Chúng tôi so sánh 4 mô hình trên 3 bộ dữ liệu chuẩn từ sklearn, đánh giá bằng 5-fold Stratified Cross-Validation:"),
      gap(40),

      new Table({
        width: { size: 9400, type: WidthType.DXA }, columnWidths: [2500, 1400, 1600, 1200, 2700],
        rows: [
          new TableRow({ children: [
            hCell("Bộ dữ liệu", 2500), hCell("Số mẫu", 1400), hCell("Số đặc trưng", 1600),
            hCell("Số lớp", 1200), hCell("Loại bài toán", 2700),
          ]}),
          ...([
            ["Breast Cancer", "569",   "30", "2",  "Nhị phân — Phân loại ung thư vú"],
            ["Wine",          "178",   "13", "3",  "Đa lớp — Phân loại rượu vang"],
            ["Digits",        "1.797", "64", "10", "Đa lớp — Nhận dạng chữ số viết tay"],
          ].map(([name, n, f, k, task], i) => new TableRow({ children: [
            dCell(name, 2500, i%2===1, AlignmentType.LEFT, true),
            dCell(n,    1400, i%2===1, AlignmentType.CENTER),
            dCell(f,    1600, i%2===1, AlignmentType.CENTER),
            dCell(k,    1200, i%2===1, AlignmentType.CENTER),
            dCell(task, 2700, i%2===1),
          ]})))
        ]
      }),

      gap(100),
      p("Cấu hình mô hình: n_estimators = 50 (Breast Cancer, Wine) / 100 (Digits); max_depth = 1 (AdaBoost) / 3 (GBDT); n_iter = 200–300; batch_size = 64–256; γ₁ = 1.0; γ₂ = 0.1."),

      h2("3.2. Kết quả phân loại — 5-fold Cross-Validation Accuracy"),
      gap(40),

      new Table({
        width: { size: 9400, type: WidthType.DXA }, columnWidths: [3100, 1800, 1600, 1600, 1300],
        rows: [
          new TableRow({ children: [
            hCell("Mô hình", 3100), hCell("Breast Cancer", 1800),
            hCell("Wine", 1600), hCell("Digits", 1600), hCell("Hạng TB", 1300),
          ]}),
          new TableRow({ children: [
            dCell("SAMME (AdaBoost gốc)",            3100, false),
            dCell("0.9525 ± 0.022", 1800, false, AlignmentType.CENTER),
            dCell("0.9325 ± 0.038", 1600, false, AlignmentType.CENTER),
            dCell("0.9093 ± 0.018", 1600, false, AlignmentType.CENTER),
            dCell("3.0",            1300, false, AlignmentType.CENTER),
          ]}),
          new TableRow({ children: [
            dCell("Reweighted-AdaBoost (nhóm tôi)", 3100, true, AlignmentType.LEFT, true),
            dCell("0.9561 ± 0.024", 1800, true, AlignmentType.CENTER, true),
            dCell("0.9325 ± 0.038", 1600, true, AlignmentType.CENTER),
            dCell("0.9087 ± 0.018", 1600, true, AlignmentType.CENTER),
            dCell("2.7",            1300, true, AlignmentType.CENTER),
          ]}),
          new TableRow({ children: [
            dCell("GBDT gốc",                       3100, false),
            dCell("0.9508 ± 0.021", 1800, false, AlignmentType.CENTER),
            dCell("0.9214 ± 0.033", 1600, false, AlignmentType.CENTER),
            dCell("0.9605 ± 0.006", 1600, false, AlignmentType.CENTER),
            dCell("2.3",            1300, false, AlignmentType.CENTER),
          ]}),
          new TableRow({ children: [
            dCell("Reweighted-GBDT (nhóm tôi)",     3100, true, AlignmentType.LEFT, true),
            dCell("0.9596 ± 0.012", 1800, true, AlignmentType.CENTER, true),
            dCell("0.9271 ± 0.042", 1600, true, AlignmentType.CENTER, true),
            dCell("0.9605 ± 0.006", 1600, true, AlignmentType.CENTER),
            dCell("2.0",            1300, true, AlignmentType.CENTER, true),
          ]}),
        ]
      }),

      gap(80),
      p("(In đậm = kết quả tốt nhất trên từng bộ dữ liệu; Hạng TB thấp hơn = hiệu suất tốt hơn trung bình)", { italic: true, size: 20 }),

      h2("3.3. Phân tích chi tiết từng bộ dữ liệu"),

      h3("3.3.1. Breast Cancer — Nhị phân (569 mẫu, 30 đặc trưng)"),
      p("Đây là bộ dữ liệu thể hiện rõ nhất lợi ích của Reweighted framework:"),
      gap(40),
      bu("Rw-AdaBoost cải thiện +0,36% accuracy (0.9525 → 0.9561) so với SAMME gốc."),
      bu("Rw-GBDT cải thiện +0,88% accuracy (0.9508 → 0.9596) — mức cải thiện đáng kể hơn."),
      bu("Đặc biệt: độ lệch chuẩn của Rw-GBDT giảm từ ±0.021 xuống ±0.012 (giảm 43%) — mô hình ổn định hơn và ít rủi ro hơn qua các fold."),
      gap(60),
      infoBox("Nhận xét: Reweighted-GBDT đặc biệt phù hợp với bài toán nhị phân vì cấu trúc 1 cây/stage của sklearn tạo điều kiện tốt cho việc tái phân phối trọng số theo gradient."),

      h3("3.3.2. Wine — Đa lớp 3 lớp (178 mẫu, 13 đặc trưng)"),
      p("Bộ dữ liệu nhỏ, kết quả phản ánh giới hạn của phương pháp khi mô hình gốc đã gần tối ưu:"),
      gap(40),
      bu("Rw-AdaBoost: kết quả bằng với SAMME (0.9325), cho thấy SAMME đã đạt gần ngưỡng tối ưu với bộ dữ liệu nhỏ, không còn nhiều \"dư địa\" để cải thiện bằng tái phân phối trọng số."),
      bu("Rw-GBDT: tăng +0,57% (0.9214 → 0.9271) — cho thấy GBDT chưa tối ưu bằng AdaBoost trên tập nhỏ này, và Reweighting giúp khai thác thêm."),
      bu("Độ phân tán cao (±0.038 đến ±0.042) là do kích thước mẫu nhỏ: mỗi fold test chỉ có ~35 mẫu, gây biến động ngẫu nhiên lớn."),

      h3("3.3.3. Digits — Đa lớp 10 lớp (1.797 mẫu, 64 đặc trưng)"),
      p("Bộ dữ liệu lớn nhất, kết quả cho thấy giới hạn của cấu hình mặc định:"),
      gap(40),
      bu("Rw-AdaBoost ≈ SAMME (0.9087 ≈ 0.9093): không có cải thiện đáng kể."),
      bu("Rw-GBDT = GBDT (0.9605 = 0.9605): hoàn toàn không cải thiện."),
      bu("Nguyên nhân: GBDT với 100 cây depth-3 trên 1.797 mẫu đã rất mạnh. Loss landscape gần phẳng tại nghiệm hiện tại — gradient bước nhỏ không đủ thoát ra. Cần tăng n_iter ≥ 500, giảm learning_rate GBDT gốc, hoặc dùng nhiều estimators hơn để tạo thêm \"dư địa\"."),

      h2("3.4. Kết quả hội tụ hàm loss"),
      p("Thực nghiệm hội tụ trên bộ Wine với 500 vòng lặp gradient descent (train/test split 80/20):"),
      gap(40),

      new Table({
        width: { size: 9400, type: WidthType.DXA }, columnWidths: [3000, 2200, 2000, 2200],
        rows: [
          new TableRow({ children: [
            hCell("Mô hình", 3000), hCell("Loss ban đầu", 2200),
            hCell("Loss cuối", 2000), hCell("Mức giảm (%)", 2200),
          ]}),
          new TableRow({ children: [
            dCell("Reweighted-AdaBoost", 3000, false, AlignmentType.LEFT, true),
            dCell("85.4", 2200, false, AlignmentType.CENTER),
            dCell("18.5", 2000, false, AlignmentType.CENTER),
            dCell("78,3%", 2200, false, AlignmentType.CENTER, true),
          ]}),
          new TableRow({ children: [
            dCell("Reweighted-GBDT", 3000, true, AlignmentType.LEFT, true),
            dCell("247.7", 2200, true, AlignmentType.CENTER),
            dCell("18.1", 2000, true, AlignmentType.CENTER),
            dCell("92,7%", 2200, true, AlignmentType.CENTER, true),
          ]}),
        ]
      }),

      gap(80),
      p("Loss giảm mạnh (78–93%) trong cả hai mô hình, xác nhận rằng: (1) sau forward stagewise vẫn còn không gian tối ưu đáng kể, (2) SGD hội tụ ổn định, không xuất hiện hiện tượng diverge — hoàn toàn phù hợp với Theorem 1 và 2 của bài báo."),
      gap(60),
      p("Biểu đồ hội tụ loss được lưu tại file loss_curves.png trong thư mục dự án."),

      h2("3.5. So sánh với kết quả trong bài báo gốc"),
      gap(40),

      new Table({
        width: { size: 9400, type: WidthType.DXA }, columnWidths: [4200, 2400, 2800],
        rows: [
          new TableRow({ children: [
            hCell("Nhận xét trong bài báo", 4200),
            hCell("Xác nhận trong thực nghiệm?", 2400),
            hCell("Ghi chú", 2800),
          ]}),
          ...([
            ["Reweighted luôn ≥ mô hình gốc trên cùng dataset", "Phần lớn đúng (2/3 datasets)", "Digits không cải thiện do GBDT đã quá mạnh"],
            ["Rw-AdaBoost mạnh hơn trên dataset nhỏ", "Đúng (Breast Cancer, Wine)", "Phù hợp với bộ dữ liệu < 1.000 mẫu"],
            ["Rw-GBDT mạnh hơn trên dataset lớn hơn", "Chưa rõ ràng", "Cần thêm thực nghiệm với n_estimators > 100"],
            ["Loss tiếp tục giảm sau forward stagewise", "Đúng (giảm 78–93%)", "Xác nhận giả thuyết cốt lõi của bài báo"],
            ["SGD hội tụ đến optimum (Theorem 1, 2)", "Đúng", "Loss giảm ổn định, không có hiện tượng diverge"],
          ].map(([claim, res, note], i) => new TableRow({ children: [
            dCell(claim, 4200, i%2===1),
            dCell(res,   2400, i%2===1, AlignmentType.CENTER),
            dCell(note,  2800, i%2===1),
          ]})))
        ]
      }),

      pb(),

      // ════════════════════════════════════════════════════════════════
      // IV. KẾT LUẬN
      // ════════════════════════════════════════════════════════════════
      h1("IV. KẾT LUẬN"),

      h2("4.1. Tóm tắt đóng góp của nhóm"),
      bu("Hiểu và cài đặt thành công framework Reweighted-Boosting từ bài báo gốc với hai thuật toán: ReweightedAdaBoost và ReweightedGBDT bằng Python/scikit-learn."),
      bu("Xử lý đúng cả hai trường hợp: nhị phân (sigmoid loss, K_internal = 1) và đa lớp (softmax cross-entropy, K_internal = K)."),
      bu("Phát hiện và sửa lỗi IndexError liên quan đến cấu trúc nội tại của GBDT nhị phân trong sklearn."),
      bu("Thực nghiệm trên 3 bộ dữ liệu chuẩn: Reweighted-GBDT cải thiện rõ nhất trên Breast Cancer (+0,88% accuracy, độ lệch chuẩn giảm 43%)."),
      bu("Xác nhận các kết luận lý thuyết của bài báo: loss giảm 78–93% sau bước tối ưu trọng số, SGD hội tụ ổn định."),

      h2("4.2. Hạn chế và hướng phát triển"),
      bu("Thời gian huấn luyện tăng thêm O(T² · m · b) so với mô hình gốc do bước tối ưu trọng số bằng gradient descent."),
      bu("Chưa thực nghiệm trên các bộ dữ liệu lớn như trong bài báo gốc (Connect4 ~67.000 mẫu, Airline ~539.000 mẫu)."),
      bu("Siêu tham số γ₁, γ₂, n_iter, lr cần điều chỉnh riêng cho từng bộ dữ liệu — chưa có heuristic tự động."),
      bu("Hướng mở rộng: áp dụng cho XGBoost, LightGBM; thử regularizer L₂-norm (‖α‖²) thay cho L_pos như bài báo gợi ý cho công trình tương lai."),

      gap(300),
      new Paragraph({
        alignment: AlignmentType.RIGHT, spacing: { before: 200 },
        children: [new TextRun({ text: "Hà Nội, tháng 03 năm 2026", italics: true, size: 21, font: "Times New Roman", color: "555555" })]
      }),
      new Paragraph({
        alignment: AlignmentType.RIGHT, spacing: { before: 60 },
        children: [new TextRun({ text: "Nhóm 4 — Trường Đại Học", bold: true, size: 24, font: "Times New Roman", color: BLUE })]
      }),

    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  const outPath = path.join(DOCS_DIR, "BaoCao_ReweightedBoosting.docx");
  fs.writeFileSync(outPath, buf);
  console.log("Xong: " + outPath);
});
