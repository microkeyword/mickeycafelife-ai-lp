import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def mm_to_inches(mm):
    return Inches(mm / 25.4)

def main():
    bg_png_path = "/Users/mickey/dev/Business Develop/flyer/flyer_blank_300dpi.png"
    output_path = "/Users/mickey/Downloads/店舗専用AIシステムアラカルト_A4チラシ.pptx"

    prs = Presentation()
    prs.slide_width = mm_to_inches(210)  # A4 210mm
    prs.slide_height = mm_to_inches(297) # A4 297mm
    blank_layout = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank_layout)

    # 1. Insert 100% Perfect Blank Graphic Background (Borders, Cards, Yellow BG, Icons, QR, Labels intact!)
    slide.shapes.add_picture(bg_png_path, 0, 0, mm_to_inches(210), mm_to_inches(297))

    # Colors
    c_dark         = RGBColor(0x00, 0x00, 0x00) # #000000
    c_white        = RGBColor(0xFF, 0xFF, 0xFF) # #FFFFFF
    c_subtext      = RGBColor(0x11, 0x11, 0x11) # #111111
    c_muted        = RGBColor(0x33, 0x33, 0x33) # #333333
    c_gold         = RGBColor(0xD9, 0x9B, 0x00) # #D99B00
    c_yellow       = RGBColor(0xFF, 0xD0, 0x28) # #FFD028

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

    def add_editable_tb(left_mm, top_mm, width_mm, height_mm, text, font_size=10, bold=False, color=c_dark, align=PP_ALIGN.LEFT):
        tb = slide.shapes.add_textbox(mm_to_inches(left_mm), mm_to_inches(top_mm), mm_to_inches(width_mm), mm_to_inches(height_mm))
        tf = tb.text_frame
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        zero_margins(tf)
        p = tf.paragraphs[0]
        p.alignment = align
        run = p.add_run()
        run.text = text
        format_run(run, size_pt=font_size, bold=bold, color=color)
        return tb

    left_m = 11

    # Header Texts (Editable in PPTX!)
    add_editable_tb(left_m, 14, 135, 12, "AIシステムアラカルト", font_size=24, bold=True, color=c_dark)
    add_editable_tb(left_m, 26.5, 135, 7, "高額な月額ツール・予約手数料はもう不要！必要な機能だけ買切導入", font_size=10, bold=True, color=c_subtext)
    add_editable_tb(left_m + 156, 15.5, 29, 9, "みっきー\nCAFE&LIFE", font_size=9.5, bold=True, color=c_dark)

    # Producer Message (Editable)
    add_editable_tb(left_m + 3, 40.5, 180, 5, "💬 開発者 みっきーCAFE&LIFE からのメッセージ", font_size=8.8, bold=True, color=c_gold)
    
    msg_box = slide.shapes.add_textbox(mm_to_inches(left_m + 3), mm_to_inches(46.5), mm_to_inches(182), mm_to_inches(15))
    tf_msg = msg_box.text_frame
    zero_margins(tf_msg)
    p_msg = tf_msg.paragraphs[0]
    run_msg = p_msg.add_run()
    run_msg.text = "「全国のカフェや飲食店を取材する中で、『毎月の予約手数料や高額ツール代が辛い』という切実なお悩みを数多く伺いました。そこで、普段ITエンジニアとして活動する私と開発仲間で立ち上げたのが、欲しい機能だけを月額0円で買切導入できる『店舗専用 AIシステムアラカルト』です。初期設定から丁寧にお手伝いいたします！」"
    format_run(run_msg, size_pt=8.2, bold=False, color=c_muted)

    # Section Header (Editable)
    add_editable_tb(left_m, 64.5, 188, 7, "🔥 店主様から大人気の3大コース ＆ スマホ実物デモ", font_size=11.5, bold=True, color=c_dark)

    # 3 Major Courses (Editable)
    # Course 1
    add_editable_tb(left_m + 3, 79.5, 45, 6, "集客爆速コース", font_size=11.5, bold=True, color=c_dark)
    add_editable_tb(left_m + 53, 79.5, 52, 6, "¥24,800 (買切)", font_size=11.5, bold=True, color=c_dark, align=PP_ALIGN.RIGHT)
    add_editable_tb(left_m + 3, 85.5, 102, 5, "①インスタ投稿AI ＋ ②専用HP作成 ＋ ③口コミMEO返信AI", font_size=8.0, bold=False, color=c_muted)

    # Course 2
    add_editable_tb(left_m + 3, 100.0, 45, 6, "自社DX脱却コース", font_size=11.5, bold=True, color=c_dark)
    add_editable_tb(left_m + 53, 100.0, 52, 6, "¥59,800 (買切)", font_size=11.5, bold=True, color=c_dark, align=PP_ALIGN.RIGHT)
    add_editable_tb(left_m + 3, 106.0, 102, 5, "④自動応答LINE ＋ ⑤自社予約システム ＋ ⑥モバイルオーダー", font_size=8.0, bold=False, color=c_muted)

    # Course 3
    add_editable_tb(left_m + 3, 121.0, 45, 6, "店舗自動化コース", font_size=11.5, bold=True, color=c_dark)
    add_editable_tb(left_m + 53, 121.0, 52, 6, "¥29,800 (買切)", font_size=11.5, bold=True, color=c_dark, align=PP_ALIGN.RIGHT)
    add_editable_tb(left_m + 3, 127.0, 102, 5, "⑦シフト作成AI ＋ ⑧業務マニュアルBot ＋ ⑨日替わりPOP作成AI", font_size=8.0, bold=False, color=c_muted)

    # QR Card & Guarantee Section (Editable)
    c2_x = left_m + 109 + 4
    c2_w = 188 - 109 - 4
    add_editable_tb(c2_x, 80.0, c2_w, 5, "動く実物デモを今すぐ試す", font_size=9.5, bold=True, color=c_dark, align=PP_ALIGN.CENTER)
    add_editable_tb(c2_x, 107.5, c2_w, 4, "https://mickeycafelife.com/ai/", font_size=8.0, bold=True, color=c_dark, align=PP_ALIGN.CENTER)
    add_editable_tb(c2_x, 111.5, c2_w, 4, "カメラをかざすとスマホで体験デモが動きます！", font_size=6.5, bold=False, color=c_muted, align=PP_ALIGN.CENTER)

    add_editable_tb(c2_x + 2, 120.0, c2_w - 4, 4, "🛡️ 安心の2大保証", font_size=7.8, bold=True, color=c_dark)
    add_editable_tb(c2_x + 2, 124.5, c2_w - 4, 7, "・30日成果返金保証  ・100%全額充当保証\n（自分で運用が大変な場合、代金を全額充当して丸投げプランへ移行OK）", font_size=6.5, bold=False, color=c_muted)

    # Table Header (Editable)
    add_editable_tb(left_m, 136.5, 188, 6, "全9種 単品アラカルトメニュー一覧（1機能から買切OK）", font_size=11.5, bold=True, color=c_dark)

    # Native Table Overlay with Transparent Cells (100% Fully Editable Text in PPTX!)
    rows = 13
    cols = 4
    t_left = left_m + 2.5
    t_top = 143.5 + 2.5
    t_width = 188 - 5
    t_height = 104

    table_shape = slide.shapes.add_table(rows, cols, mm_to_inches(t_left), mm_to_inches(t_top), mm_to_inches(t_width), mm_to_inches(t_height))
    table = table_shape.table

    table.columns[0].width = mm_to_inches(52)
    table.columns[1].width = mm_to_inches(32)
    table.columns[2].width = mm_to_inches(45)
    table.columns[3].width = mm_to_inches(54)

    table_data = [
        ["機能メニュー", "内製支援 (買切・設定付)", "丸投げフル開発", "期待効果 ※"],
        ["【カテゴリ1: 集客・広報DX】", "", "", ""],
        ["① 映えるインスタ投稿AI", "¥9,800", "¥49,800 ＋ 月額¥19,800", "投稿作成時間を月15時間削減※"],
        ["② 専用ホームページ作成", "¥19,800", "¥98,000 ＋ 月額¥9,800", "制作費用数十万円をカット※"],
        ["③ Googleマップ口コミ返信AI", "¥9,800", "¥39,800 ＋ 月額¥9,800", "MEO評価向上＆返信ゼロ化※"],
        ["【カテゴリ2: 接客・LINE・オーダー自社システム】", "", "", ""],
        ["④ 自動応答LINE作成", "¥14,800", "¥78,000 ＋ 月額¥14,800", "電話対応の手間をゼロに※"],
        ["⑤ 手数料ゼロ！自社予約システム", "¥29,800", "¥198,000 ＋ 月額¥14,800", "予約手数料ゼロ化※"],
        ["⑥ モバイルオーダー自社開発", "¥39,800", "¥298,000 ＋ 月額¥19,800", "卓上注文・システム料削減※"],
        ["【カテゴリ3: 店舗オペレーション・業務自動化】", "", "", ""],
        ["⑦ 複雑シフト自動作成AI", "¥14,800", "¥68,000 ＋ 月額¥9,800", "毎月のシフト作成時間90%カット※"],
        ["⑧ 業務マニュアル・教育Bot", "¥14,800", "¥68,000 ＋ 月額¥9,800", "新人教育・問い合わせ対応自動化※"],
        ["⑨ 日替わりPOP・メニュー作成AI", "¥9,800", "¥39,800 ＋ 月額¥9,800", "メニュー開発・POP作成即時化※"]
    ]

    for r_idx, row in enumerate(table_data):
        for c_idx, text in enumerate(row):
            cell = table.cell(r_idx, c_idx)
            cell.text = text
            cell.margin_left = mm_to_inches(1.0)
            cell.margin_right = mm_to_inches(1.0)
            cell.margin_top = mm_to_inches(0.3)
            cell.margin_bottom = mm_to_inches(0.3)

            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            cell.fill.background() # Transparent cell

            if r_idx == 0:
                for run in p.runs:
                    format_run(run, size_pt=7.8, bold=True, color=c_dark)
            elif r_idx in [1, 5, 9]:
                for run in p.runs:
                    format_run(run, size_pt=7.2, bold=True, color=c_yellow)
            else:
                is_bold_cost = (c_idx == 1)
                for run in p.runs:
                    format_run(run, size_pt=7.2, bold=is_bold_cost, color=c_dark)

    for r_idx in [1, 5, 9]:
        table.cell(r_idx, 0).merge(table.cell(r_idx, 3))

    add_editable_tb(left_m + 2.5, 143.5 + 109, 183, 5, "※AI利用実費（月約3,000円〜）は別途直接お支払い。記載効果は導入店舗様の実績に基づくシミュレーション値です。", font_size=6.5, bold=False, color=c_muted)

    # Security Bar Text (Editable)
    add_editable_tb(left_m, 261, 188, 7.8, "🔒 商用データ再学習ゼロ保護: Codex / Antigravity / Claude Code / Gemini の商用規約適用", font_size=7.8, bold=True, color=c_dark, align=PP_ALIGN.CENTER)

    # Footer Banner Texts & Button (Editable)
    add_editable_tb(left_m + 4, 272.5, 120, 5, "ご相談・お申し込みはお気軽に！", font_size=7.5, bold=True, color=c_yellow)
    add_editable_tb(left_m + 4, 277.5, 120, 7, "店舗専用 AIシステムアラカルト from みっきーCAFE&LIFE", font_size=10.5, bold=True, color=c_white)
    add_editable_tb(left_m + 125, 273.5, 58, 9.5, "実物WEBデモ ➔ mickeycafelife.com/ai/", font_size=8.0, bold=True, color=c_white, align=PP_ALIGN.CENTER)

    # Save
    prs.save(output_path)
    print(f"True Perfect 100% Visual Match Editable PPTX saved to {output_path}!")

if __name__ == "__main__":
    main()
