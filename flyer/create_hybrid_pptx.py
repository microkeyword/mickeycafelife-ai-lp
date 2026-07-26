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
    qr_path = "/Users/mickey/dev/Business Develop/flyer/qr.png"
    icon_path = "/Users/mickey/dev/Business Develop/flyer/mickey_icon.png"
    output_path = "/Users/mickey/Downloads/店舗専用AIシステムアラカルト_A4チラシ.pptx"

    # Step 1: Render 300DPI HD Image from PDF
    print("1. Rendering 300DPI A4 Flyer Image from PDF...")
    doc = fitz.open(pdf_path)
    page = doc[0]
    pix = page.get_pixmap(dpi=300)
    pix.save(hd_png_path)

    # Step 2: Create Presentation with 2 Slides
    prs = Presentation()
    prs.slide_width = mm_to_inches(210)  # A4 210mm
    prs.slide_height = mm_to_inches(297) # A4 297mm
    blank_layout = prs.slide_layouts[6]

    # Colors
    c_yellow       = RGBColor(0xFF, 0xD0, 0x28) # #FFD028
    c_dark         = RGBColor(0x00, 0x00, 0x00) # #000000
    c_white        = RGBColor(0xFF, 0xFF, 0xFF) # #FFFFFF
    c_cream        = RGBColor(0xFF, 0xFD, 0xF0) # #FFFDF0
    c_subtext      = RGBColor(0x11, 0x11, 0x11) # #111111
    c_muted        = RGBColor(0x33, 0x33, 0x33) # #333333
    c_gold         = RGBColor(0xD9, 0x9B, 0x00) # #D99B00
    c_btn_dark     = RGBColor(0x22, 0x22, 0x22) # #222222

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

    # ==================== SLIDE 1: 100% Visual Match (Original HD) ====================
    slide1 = prs.slides.add_slide(blank_layout)
    slide1.shapes.add_picture(hd_png_path, 0, 0, mm_to_inches(210), mm_to_inches(297))

    # ==================== SLIDE 2: Large Font & High Visibility Version ====================
    slide2 = prs.slides.add_slide(blank_layout)

    # Background (Yellow)
    bg2 = slide2.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, mm_to_inches(210), mm_to_inches(297))
    bg2.fill.solid()
    bg2.fill.fore_color.rgb = c_yellow
    bg2.line.fill.background()

    left_m = mm_to_inches(10)
    content_w = mm_to_inches(190)

    # 1. HEADER (Large Font)
    tag2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(6), mm_to_inches(54), mm_to_inches(7.5))
    tag2.fill.solid()
    tag2.fill.fore_color.rgb = c_dark
    tag2.line.fill.background()
    tf_t2 = tag2.text_frame
    tf_t2.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_t2)
    p_t2 = tf_t2.paragraphs[0]
    p_t2.alignment = PP_ALIGN.CENTER
    run_t2 = p_t2.add_run()
    run_t2.text = "★ from みっきーCAFE&LIFE"
    format_run(run_t2, size_pt=9.5, bold=True, color=c_yellow)

    # Main Title
    title_box2 = slide2.shapes.add_textbox(left_m, mm_to_inches(14), mm_to_inches(135), mm_to_inches(24))
    tf_title2 = title_box2.text_frame
    zero_margins(tf_title2)
    p_m2 = tf_title2.paragraphs[0]
    run_m2 = p_m2.add_run()
    run_m2.text = "AIシステムアラカルト"
    format_run(run_m2, size_pt=28, bold=True, color=c_dark)

    p_sub2 = tf_title2.add_paragraph()
    p_sub2.space_before = Pt(3)
    run_sub2 = p_sub2.add_run()
    run_sub2.text = "高額な月額ツール・予約手数料は不要！必要な機能だけ買切導入"
    format_run(run_sub2, size_pt=11.5, bold=True, color=c_subtext)

    # Profile Badge (Right)
    pb2_w = mm_to_inches(52)
    pb2_h = mm_to_inches(19)
    pb2_x = left_m + content_w - pb2_w
    pb2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, pb2_x, mm_to_inches(11), pb2_w, pb2_h)
    pb2.fill.solid()
    pb2.fill.fore_color.rgb = c_white
    pb2.line.color.rgb = c_dark
    pb2.line.width = Pt(2.5)

    if os.path.exists(icon_path):
        slide2.shapes.add_picture(icon_path, pb2_x + mm_to_inches(2.5), mm_to_inches(13), mm_to_inches(15), mm_to_inches(15))

    pbt_box2 = slide2.shapes.add_textbox(pb2_x + mm_to_inches(19), mm_to_inches(15.5), mm_to_inches(31), mm_to_inches(10))
    tf_pbt2 = pbt_box2.text_frame
    zero_margins(tf_pbt2)
    p_pb2 = tf_pbt2.paragraphs[0]
    run_pb2 = p_pb2.add_run()
    run_pb2.text = "みっきーCAFE&LIFE"
    format_run(run_pb2, size_pt=10.5, bold=True, color=c_dark)

    # Divider Line
    div2 = slide2.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_m, mm_to_inches(38), content_w, mm_to_inches(1.0))
    div2.fill.solid()
    div2.fill.fore_color.rgb = c_dark
    div2.line.fill.background()

    # 2. PRODUCER RIBBON (Large Font)
    rib2_y = mm_to_inches(40.5)
    rib2_h = mm_to_inches(25)
    ribbon2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, rib2_y, content_w, rib2_h)
    ribbon2.fill.solid()
    ribbon2.fill.fore_color.rgb = c_cream
    ribbon2.line.color.rgb = c_dark
    ribbon2.line.width = Pt(2.0)

    tf_rib2 = ribbon2.text_frame
    tf_rib2.word_wrap = True
    tf_rib2.margin_left = tf_rib2.margin_right = mm_to_inches(3.5)
    tf_rib2.margin_top = tf_rib2.margin_bottom = mm_to_inches(2.0)

    p_rt2 = tf_rib2.paragraphs[0]
    run_rt2 = p_rt2.add_run()
    run_rt2.text = "💬 開発者 みっきーCAFE&LIFE からのメッセージ"
    format_run(run_rt2, size_pt=10, bold=True, color=c_gold)

    p_rd2 = tf_rib2.add_paragraph()
    p_rd2.space_before = Pt(3)
    run_rd2 = p_rd2.add_run()
    run_rd2.text = "「全国のカフェや飲食店を取材する中で、『毎月の予約手数料や高額ツール代が辛い』という切実なお悩みを数多く伺いました。そこで、普段ITエンジニアとして活動する私と開発仲間で立ち上げたのが、欲しい機能だけを月額0円で買切導入できる『店舗専用 AIシステムアラカルト』です。初期設定から丁寧にお手伝いいたします！」"
    format_run(run_rd2, size_pt=9.2, bold=False, color=c_muted)

    # 3. UPPER MAIN GRID (Large Font)
    gt2_y = mm_to_inches(67)
    grid_title2 = slide2.shapes.add_textbox(left_m, gt2_y, content_w, mm_to_inches(7.5))
    tf_gt2 = grid_title2.text_frame
    zero_margins(tf_gt2)
    p_gt2 = tf_gt2.paragraphs[0]
    run_gt2 = p_gt2.add_run()
    run_gt2.text = "🔥 店主様から大人気の3大コース ＆ スマホ実物デモ"
    format_run(run_gt2, size_pt=13, bold=True, color=c_dark)

    c1_w2 = mm_to_inches(112)
    c2_x2 = left_m + c1_w2 + mm_to_inches(4)
    c2_w2 = content_w - c1_w2 - mm_to_inches(4) # 74mm

    courses_spec2 = [
        {
            "badge": "集客・広報DX", "badge_bg": c_dark, "badge_fg": c_white,
            "title": "集客爆速コース", "price": "¥24,800 (買切)",
            "desc": "①インスタ投稿AI ＋ ②専用HP作成 ＋ ③口コミMEO返信AI",
            "bg": c_white, "border_w": 2.0, "y": mm_to_inches(75.5), "h": mm_to_inches(21.5)
        },
        {
            "badge": "一番人気！予約手数料0円", "badge_bg": c_yellow, "badge_fg": c_dark,
            "title": "自社DX脱却コース", "price": "¥59,800 (買切)",
            "desc": "④自動応答LINE ＋ ⑤自社予約システム ＋ ⑥モバイルオーダー",
            "bg": c_cream, "border_w": 3.0, "y": mm_to_inches(98.5), "h": mm_to_inches(22.0)
        },
        {
            "badge": "労務・業務自動化", "badge_bg": c_dark, "badge_fg": c_white,
            "title": "店舗自動化コース", "price": "¥29,800 (買切)",
            "desc": "⑦シフト作成AI ＋ ⑧業務マニュアルBot ＋ ⑨日替わりPOP作成AI",
            "bg": c_white, "border_w": 2.0, "y": mm_to_inches(122.0), "h": mm_to_inches(21.5)
        }
    ]

    for cs in courses_spec2:
        card = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, cs["y"], c1_w2, cs["h"])
        card.fill.solid()
        card.fill.fore_color.rgb = cs["bg"]
        card.line.color.rgb = c_dark
        card.line.width = Pt(cs["border_w"])

        # Badge
        bdg_w = mm_to_inches(44)
        bdg_h = mm_to_inches(5.2)
        bdg = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m + mm_to_inches(3), cs["y"] + mm_to_inches(2.0), bdg_w, bdg_h)
        bdg.fill.solid()
        bdg.fill.fore_color.rgb = cs["badge_bg"]
        bdg.line.color.rgb = c_dark
        bdg.line.width = Pt(1.2)
        tf_b = bdg.text_frame
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        zero_margins(tf_b)
        p_b = tf_b.paragraphs[0]
        p_b.alignment = PP_ALIGN.CENTER
        run_b = p_b.add_run()
        run_b.text = cs["badge"]
        format_run(run_b, size_pt=8.2, bold=True, color=cs["badge_fg"])

        # Title & Price (Large Font)
        ct_box = slide2.shapes.add_textbox(left_m + mm_to_inches(3), cs["y"] + mm_to_inches(7.8), c1_w2 - mm_to_inches(6), mm_to_inches(7))
        tf_ct = ct_box.text_frame
        zero_margins(tf_ct)
        p_ct = tf_ct.paragraphs[0]

        run_title = p_ct.add_run()
        run_title.text = cs["title"] + "  "
        format_run(run_title, size_pt=13.5, bold=True, color=c_dark)

        run_p = p_ct.add_run()
        run_p.text = cs["price"]
        format_run(run_p, size_pt=13.5, bold=True, color=c_dark)

        # Desc
        cd_box = slide2.shapes.add_textbox(left_m + mm_to_inches(3), cs["y"] + mm_to_inches(15.0), c1_w2 - mm_to_inches(6), mm_to_inches(5.5))
        tf_cd = cd_box.text_frame
        zero_margins(tf_cd)
        p_cd = tf_cd.paragraphs[0]
        run_cd = p_cd.add_run()
        run_cd.text = cs["desc"]
        format_run(run_cd, size_pt=9.2, bold=False, color=c_muted)

    # Right Column: QR Demo & Guarantee
    qr_card2_h = mm_to_inches(49)
    qr_card2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x2, mm_to_inches(75.5), c2_w2, qr_card2_h)
    qr_card2.fill.solid()
    qr_card2.fill.fore_color.rgb = c_white
    qr_card2.line.color.rgb = c_dark
    qr_card2.line.width = Pt(2.0)

    # QR Badge
    qrb2_w = mm_to_inches(52)
    qrb2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x2 + (c2_w2 - qrb2_w)/2, mm_to_inches(77.5), qrb2_w, mm_to_inches(5.2))
    qrb2.fill.solid()
    qrb2.fill.fore_color.rgb = c_yellow
    qrb2.line.color.rgb = c_dark
    qrb2.line.width = Pt(1.2)
    tf_qrb2 = qrb2.text_frame
    tf_qrb2.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_qrb2)
    p_qrb2 = tf_qrb2.paragraphs[0]
    p_qrb2.alignment = PP_ALIGN.CENTER
    run_qrb2 = p_qrb2.add_run()
    run_qrb2.text = "👆 スマホで即体験"
    format_run(run_qrb2, size_pt=8.8, bold=True, color=c_dark)

    qrh_box2 = slide2.shapes.add_textbox(c2_x2, mm_to_inches(83.5), c2_w2, mm_to_inches(6))
    tf_qrh2 = qrh_box2.text_frame
    zero_margins(tf_qrh2)
    p_qrh2 = tf_qrh2.paragraphs[0]
    p_qrh2.alignment = PP_ALIGN.CENTER
    run_qrh2 = p_qrh2.add_run()
    run_qrh2.text = "動く実物デモを試す"
    format_run(run_qrh2, size_pt=11, bold=True, color=c_dark)

    qr_sz2 = mm_to_inches(24)
    if os.path.exists(qr_path):
        slide2.shapes.add_picture(qr_path, c2_x2 + (c2_w2 - qr_sz2)/2, mm_to_inches(89.5), qr_sz2, qr_sz2)

    qrf_box2 = slide2.shapes.add_textbox(c2_x2, mm_to_inches(113.8), c2_w2, mm_to_inches(9.0))
    tf_qrf2 = qrf_box2.text_frame
    zero_margins(tf_qrf2)

    p_q12 = tf_qrf2.paragraphs[0]
    p_q12.alignment = PP_ALIGN.CENTER
    run_q12 = p_q12.add_run()
    run_q12.text = "mickeycafelife.com/ai/\n"
    format_run(run_q12, size_pt=9.2, bold=True, color=c_dark)

    p_q22 = tf_qrf2.add_paragraph()
    p_q22.alignment = PP_ALIGN.CENTER
    run_q22 = p_q22.add_run()
    run_q22.text = "カメラをかざすと体験デモが動きます！"
    format_run(run_q22, size_pt=7.2, bold=False, color=c_muted)

    gb2_y = mm_to_inches(126.5)
    gb2_h = mm_to_inches(17.0)
    g_box2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x2, gb2_y, c2_w2, gb2_h)
    g_box2.fill.solid()
    g_box2.fill.fore_color.rgb = c_white
    g_box2.line.color.rgb = c_dark
    g_box2.line.width = Pt(2.0)

    gtxt_box2 = slide2.shapes.add_textbox(c2_x2 + mm_to_inches(2.5), gb2_y + mm_to_inches(2), c2_w2 - mm_to_inches(5), gb2_h - mm_to_inches(4))
    tf_gtxt2 = gtxt_box2.text_frame
    zero_margins(tf_gtxt2)
    p_g12 = tf_gtxt2.paragraphs[0]
    run_g12 = p_g12.add_run()
    run_g12.text = "🛡️ 安心の2大保証\n"
    format_run(run_g12, size_pt=8.8, bold=True, color=c_dark)

    p_g22 = tf_gtxt2.add_paragraph()
    p_g22.space_before = Pt(1)
    run_g22 = p_g22.add_run()
    run_g22.text = "・30日成果返金保証  ・100%全額充当保証"
    format_run(run_g22, size_pt=7.8, bold=False, color=c_muted)

    # 4. LOWER TABLE SECTION (Large Font Table)
    tbl_title2 = slide2.shapes.add_textbox(left_m, mm_to_inches(145.5), content_w, mm_to_inches(7))
    tf_tt2 = tbl_title2.text_frame
    zero_margins(tf_tt2)
    p_tt2 = tf_tt2.paragraphs[0]
    run_tt2 = p_tt2.add_run()
    run_tt2.text = "全9種 単品アラカルトメニュー一覧（1機能から買切OK）"
    format_run(run_tt2, size_pt=13, bold=True, color=c_dark)

    tcard2_y = mm_to_inches(153.5)
    tcard2_h = mm_to_inches(106.5)
    table_card2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, tcard2_y, content_w, tcard2_h)
    table_card2.fill.solid()
    table_card2.fill.fore_color.rgb = c_white
    table_card2.line.color.rgb = c_dark
    table_card2.line.width = Pt(2.5)

    # Native Table with Larger Font Sizes!
    rows = 13
    cols = 4
    t_left2 = left_m + mm_to_inches(2)
    t_top2 = tcard2_y + mm_to_inches(2)
    t_width2 = content_w - mm_to_inches(4)
    t_height2 = mm_to_inches(96)

    table_shape2 = slide2.shapes.add_table(rows, cols, t_left2, t_top2, t_width2, t_height2)
    table2 = table_shape2.table

    table2.columns[0].width = mm_to_inches(54)
    table2.columns[1].width = mm_to_inches(34)
    table2.columns[2].width = mm_to_inches(46)
    table2.columns[3].width = mm_to_inches(52)

    table_data2 = [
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

    for r_idx, row in enumerate(table_data2):
        for c_idx, text in enumerate(row):
            cell = table2.cell(r_idx, c_idx)
            cell.text = text
            cell.margin_left = mm_to_inches(1.0)
            cell.margin_right = mm_to_inches(1.0)
            cell.margin_top = mm_to_inches(0.2)
            cell.margin_bottom = mm_to_inches(0.2)

            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT

            if r_idx == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = c_yellow
                for run in p.runs:
                    format_run(run, size_pt=9.0, bold=True, color=c_dark)
            elif r_idx in [1, 5, 9]:
                cell.fill.solid()
                cell.fill.fore_color.rgb = c_dark
                for run in p.runs:
                    format_run(run, size_pt=8.5, bold=True, color=c_yellow)
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = c_white
                is_bold_cost = (c_idx == 1)
                for run in p.runs:
                    format_run(run, size_pt=8.2, bold=is_bold_cost, color=c_dark)

    for r_idx in [1, 5, 9]:
        table2.cell(r_idx, 0).merge(table2.cell(r_idx, 3))

    tbl_disc2 = slide2.shapes.add_textbox(left_m + mm_to_inches(2), tcard2_y + mm_to_inches(98.5), content_w - mm_to_inches(4), mm_to_inches(6))
    tf_td2 = tbl_disc2.text_frame
    zero_margins(tf_td2)
    p_td2 = tf_td2.paragraphs[0]
    run_td2 = p_td2.add_run()
    run_td2.text = "※AI利用実費（月約3,000円〜）は別途直接お支払い。記載効果は導入店舗様の実績に基づくシミュレーション値です。"
    format_run(run_td2, size_pt=7.0, bold=False, color=c_muted)

    # 5. SECURITY BAR
    sec_bar2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(262), content_w, mm_to_inches(8.0))
    sec_bar2.fill.solid()
    sec_bar2.fill.fore_color.rgb = c_white
    sec_bar2.line.color.rgb = c_dark
    sec_bar2.line.width = Pt(1.8)

    tf_sb2 = sec_bar2.text_frame
    tf_sb2.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_sb2)
    p_sb2 = tf_sb2.paragraphs[0]
    p_sb2.alignment = PP_ALIGN.CENTER
    run_sb2 = p_sb2.add_run()
    run_sb2.text = "🔒 商用データ再学習ゼロ保護: Codex / Antigravity / Claude Code / Gemini の商用規約適用"
    format_run(run_sb2, size_pt=8.5, bold=True, color=c_dark)

    # 6. FOOTER BANNER
    foot2_y = mm_to_inches(271.5)
    foot2_h = mm_to_inches(17.0)
    footer_bar2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, foot2_y, content_w, foot2_h)
    footer_bar2.fill.solid()
    footer_bar2.fill.fore_color.rgb = c_dark
    footer_bar2.line.fill.background()

    foot_tbox2 = slide2.shapes.add_textbox(left_m + mm_to_inches(4), foot2_y + mm_to_inches(2), mm_to_inches(120), mm_to_inches(13))
    tf_ft2 = foot_tbox2.text_frame
    zero_margins(tf_ft2)

    p_ft12 = tf_ft2.paragraphs[0]
    run_ft12 = p_ft12.add_run()
    run_ft12.text = "ご相談・お申し込みはお気軽に！\n"
    format_run(run_ft12, size_pt=8.2, bold=True, color=c_yellow)

    p_ft22 = tf_ft2.add_paragraph()
    p_ft22.space_before = Pt(1)
    run_ft22 = p_ft22.add_run()
    run_ft22.text = "店舗専用 AIシステムアラカルト from みっきーCAFE&LIFE"
    format_run(run_ft22, size_pt=11.5, bold=True, color=c_white)

    btn2_w = mm_to_inches(60)
    btn2_h = mm_to_inches(10)
    btn2_x = left_m + content_w - btn2_w - mm_to_inches(3)
    btn2_y = foot2_y + (foot2_h - btn2_h) / 2

    foot_btn2 = slide2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, btn2_x, btn2_y, btn2_w, btn2_h)
    foot_btn2.fill.solid()
    foot_btn2.fill.fore_color.rgb = c_btn_dark
    foot_btn2.line.color.rgb = c_yellow
    foot_btn2.line.width = Pt(1.8)

    tf_fb2 = foot_btn2.text_frame
    tf_fb2.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_fb2)
    p_fb2 = tf_fb2.paragraphs[0]
    p_fb2.alignment = PP_ALIGN.CENTER

    run_fb12 = p_fb2.add_run()
    run_fb12.text = "実物WEBデモ ➔ "
    format_run(run_fb12, size_pt=8.8, bold=True, color=c_white)

    run_fb22 = p_fb2.add_run()
    run_fb22.text = "mickeycafelife.com/ai/"
    format_run(run_fb22, size_pt=8.8, bold=True, color=c_yellow)

    # Step 5: Save Presentation
    prs.save(output_path)
    print(f"2-Slide PPTX Presentation created successfully at {output_path}!")

if __name__ == "__main__":
    main()
