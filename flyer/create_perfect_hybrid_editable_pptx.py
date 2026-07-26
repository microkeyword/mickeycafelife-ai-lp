import os
import fitz # PyMuPDF
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def mm_to_inches(mm):
    return Inches(mm / 25.4)

def main():
    pdf_path = "/Users/mickey/Downloads/店舗専用AIシステムアラカルト_A4チラシ.pdf"
    hd_png_path = "/Users/mickey/dev/Business Develop/flyer/flyer_perfect_300dpi.png"
    output_path = "/Users/mickey/Downloads/店舗専用AIシステムアラカルト_A4チラシ.pptx"

    # Step 1: Render 300DPI HD Image from PDF
    print("1. Rendering 300DPI A4 Flyer Image from PDF...")
    doc = fitz.open(pdf_path)
    page = doc[0]
    pix = page.get_pixmap(dpi=300)
    pix.save(hd_png_path)

    # Step 2: Create Presentation
    prs = Presentation()
    prs.slide_width = mm_to_inches(210)  # A4 210mm
    prs.slide_height = mm_to_inches(297) # A4 297mm
    blank_layout = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank_layout)

    # Insert 100% Perfect Graphic Background (Icons, Cards, Borders, Yellow BG, QR, Badges)
    slide.shapes.add_picture(hd_png_path, 0, 0, mm_to_inches(210), mm_to_inches(297))

    # Colors
    c_dark         = RGBColor(0x00, 0x00, 0x00) # #000000
    c_white        = RGBColor(0xFF, 0xFF, 0xFF) # #FFFFFF
    c_cream        = RGBColor(0xFF, 0xFD, 0xF0) # #FFFDF0
    c_yellow       = RGBColor(0xFF, 0xD0, 0x28) # #FFD028
    c_subtext      = RGBColor(0x11, 0x11, 0x11) # #111111
    c_muted        = RGBColor(0x33, 0x33, 0x33) # #333333
    c_gold         = RGBColor(0xD9, 0x9B, 0x00) # #D99B00

    def format_run(run, font_name="Noto Sans JP", size_pt=10, bold=False, color=c_dark):
        run.font.name = font_name
        run.font.size = Pt(size_pt)
        run.font.bold = bold
        run.font.color.rgb = color

    def zero_margins(tf):
        tf.word_wrap = True
        tf.margin_left = Inches(0)
        tf.margin_right = Inches(0)
        tf.margin_top = Inches(0)
        tf.margin_bottom = Inches(0)

    # Precision cover-up editable shape builder
    def add_editable_field(left_mm, top_mm, width_mm, height_mm, text, font_size=10, bold=False, color=c_dark, bg_color=c_white, align=PP_ALIGN.LEFT):
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, mm_to_inches(left_mm), mm_to_inches(top_mm), mm_to_inches(width_mm), mm_to_inches(height_mm))
        shape.fill.solid()
        shape.fill.fore_color.rgb = bg_color
        shape.line.fill.background() # No border line
        
        tf = shape.text_frame
        tf.vertical_anchor = MSO_ANCHOR.TOP
        zero_margins(tf)
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        format_run(run, size_pt=font_size, bold=bold, color=color)
        return shape

    left_m = 11

    # Header Subtitle (Fully Editable in PPTX!)
    add_editable_field(left_m, 24.5, 135, 6, "高額な月額ツール・予約手数料はもう不要！必要な機能だけ買切導入", font_size=9.8, bold=True, color=c_subtext, bg_color=c_yellow)

    # Producer Message (Fully Editable!)
    add_editable_field(left_m + 3, 39.5, 180, 4.5, "💬 開発者 みっきーCAFE&LIFE からのメッセージ", font_size=8.8, bold=True, color=c_gold, bg_color=c_cream)
    add_editable_field(left_m + 3, 44.5, 182, 16.5, "「全国のカフェや飲食店を取材する中で、『毎月の予約手数料や高額ツール代が辛い』という切実なお悩みを数多く伺いました。そこで、普段ITエンジニアとして活動する私と開発仲間で立ち上げたのが、欲しい機能だけを月額0円で買切導入できる『店舗専用 AIシステムアラカルト』です。初期設定から丁寧にお手伝いいたします！」", font_size=8.2, bold=False, color=c_muted, bg_color=c_cream)

    # 3 Major Courses Editable Fields
    # Course 1
    add_editable_field(left_m + 3, 78.0, 45, 5.5, "集客爆速コース", font_size=11.5, bold=True, color=c_dark, bg_color=c_white)
    add_editable_field(left_m + 51, 78.0, 52, 5.5, "¥24,800 (買切)", font_size=11.5, bold=True, color=c_dark, bg_color=c_white, align=PP_ALIGN.RIGHT)
    add_editable_field(left_m + 3, 84.0, 102, 5.0, "①インスタ投稿AI ＋ ②専用HP作成 ＋ ③口コミMEO返信AI", font_size=8.0, bold=False, color=c_muted, bg_color=c_white)

    # Course 2
    add_editable_field(left_m + 3, 98.5, 45, 5.5, "自社DX脱却コース", font_size=11.5, bold=True, color=c_dark, bg_color=c_cream)
    add_editable_field(left_m + 51, 98.5, 52, 5.5, "¥59,800 (買切)", font_size=11.5, bold=True, color=c_dark, bg_color=c_cream, align=PP_ALIGN.RIGHT)
    add_editable_field(left_m + 3, 104.5, 102, 5.0, "④自動応答LINE ＋ ⑤自社予約システム ＋ ⑥モバイルオーダー", font_size=8.0, bold=False, color=c_muted, bg_color=c_cream)

    # Course 3
    add_editable_field(left_m + 3, 119.5, 45, 5.5, "店舗自動化コース", font_size=11.5, bold=True, color=c_dark, bg_color=c_white)
    add_editable_field(left_m + 51, 119.5, 52, 5.5, "¥29,800 (買切)", font_size=11.5, bold=True, color=c_dark, bg_color=c_white, align=PP_ALIGN.RIGHT)
    add_editable_field(left_m + 3, 125.5, 102, 5.0, "⑦シフト作成AI ＋ ⑧業務マニュアルBot ＋ ⑨日替わりPOP作成AI", font_size=8.0, bold=False, color=c_muted, bg_color=c_white)

    # Table Price & Details Editable Fields (Precision 1-to-1 Mapping)
    table_rows_spec = [
        ("① 映えるインスタ投稿AI", "¥9,800", "¥49,800 ＋ 月額¥19,800", "投稿作成時間を月15時間削減※", 156.0),
        ("② 専用ホームページ作成", "¥19,800", "¥98,000 ＋ 月額¥9,800", "制作費用数十万円をカット※", 163.2),
        ("③ Googleマップ口コミ返信AI", "¥9,800", "¥39,800 ＋ 月額¥9,800", "MEO評価向上＆返信ゼロ化※", 170.4),
        ("④ 自動応答LINE作成", "¥14,800", "¥78,000 ＋ 月額¥14,800", "電話対応の手間をゼロに※", 184.7),
        ("⑤ 手数料ゼロ！自社予約システム", "¥29,800", "¥198,000 ＋ 月額¥14,800", "予約手数料ゼロ化※", 191.9),
        ("⑥ モバイルオーダー自社開発", "¥39,800", "¥298,000 ＋ 月額¥19,800", "卓上注文・システム料削減※", 199.1),
        ("⑦ 複雑シフト自動作成AI", "¥14,800", "¥68,000 ＋ 月額¥9,800", "毎月のシフト作成時間90%カット※", 213.4),
        ("⑧ 業務マニュアル・教育Bot", "¥14,800", "¥68,000 ＋ 月額¥9,800", "新人教育・問い合わせ対応自動化※", 220.6),
        ("⑨ 日替わりPOP・メニュー作成AI", "¥9,800", "¥39,800 ＋ 月額¥9,800", "メニュー開発・POP作成即時化※", 227.8),
    ]

    for name, c1, c2, eff, y_pos in table_rows_spec:
        add_editable_field(left_m + 2.5, y_pos, 50, 5.5, name, font_size=7.2, bold=False, color=c_dark, bg_color=c_white)
        add_editable_field(left_m + 53, y_pos, 30, 5.5, c1, font_size=7.5, bold=True, color=c_dark, bg_color=c_white)
        add_editable_field(left_m + 84.5, y_pos, 44, 5.5, c2, font_size=7.2, bold=False, color=c_dark, bg_color=c_white)
        add_editable_field(left_m + 129.5, y_pos, 53, 5.5, eff, font_size=7.2, bold=False, color=c_dark, bg_color=c_white)

    # Save Presentation
    prs.save(output_path)
    print(f"Perfect 100% Visual Match + Fully Editable PPTX saved to {output_path}!")

if __name__ == "__main__":
    main()
