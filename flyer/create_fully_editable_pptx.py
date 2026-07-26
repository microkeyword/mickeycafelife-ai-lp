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
    slide1_png_path = "/Users/mickey/dev/Business Develop/flyer/flyer_perfect_300dpi.png"
    slide2_png_path = "/Users/mickey/dev/Business Develop/flyer/flyer_large_300dpi.png"
    qr_path = "/Users/mickey/dev/Business Develop/flyer/qr.png"
    icon_path = "/Users/mickey/dev/Business Develop/flyer/mickey_icon.png"
    output_path = "/Users/mickey/Downloads/店舗専用AIシステムアラカルト_A4チラシ.pptx"

    prs = Presentation()
    prs.slide_width = mm_to_inches(210)  # A4 210mm
    prs.slide_height = mm_to_inches(297) # A4 297mm
    blank_layout = prs.slide_layouts[6]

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

    # ==================== SLIDE 1: 画像版 (文字崩れゼロ・デザイン100%完全一致) ====================
    slide1 = prs.slides.add_slide(blank_layout)
    slide1.shapes.add_picture(slide1_png_path, 0, 0, mm_to_inches(210), mm_to_inches(297))

    # ==================== SLIDE 2: 画像版 (文字拡大・デザイン100%完全一致) ====================
    slide2 = prs.slides.add_slide(blank_layout)
    slide2.shapes.add_picture(slide2_png_path, 0, 0, mm_to_inches(210), mm_to_inches(297))

    # ==================== SLIDE 3: 全文字編集可能版 (ネイティブPowerPointテキストボックス＆表) ====================
    slide3 = prs.slides.add_slide(blank_layout)

    # Background
    bg3 = slide3.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, mm_to_inches(210), mm_to_inches(297))
    bg3.fill.solid()
    bg3.fill.fore_color.rgb = c_yellow
    bg3.line.fill.background()

    left_m = mm_to_inches(10)
    content_w = mm_to_inches(190)

    # Header
    tag3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(6), mm_to_inches(54), mm_to_inches(7.5))
    tag3.fill.solid()
    tag3.fill.fore_color.rgb = c_dark
    tag3.line.fill.background()
    tf_t3 = tag3.text_frame
    tf_t3.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_t3)
    p_t3 = tf_t3.paragraphs[0]
    p_t3.alignment = PP_ALIGN.CENTER
    run_t3 = p_t3.add_run()
    run_t3.text = "★ from みっきーCAFE&LIFE"
    format_run(run_t3, size_pt=9.5, bold=True, color=c_yellow)

    title_box3 = slide3.shapes.add_textbox(left_m, mm_to_inches(14), mm_to_inches(135), mm_to_inches(24))
    tf_title3 = title_box3.text_frame
    zero_margins(tf_title3)
    p_m3 = tf_title3.paragraphs[0]
    run_m3 = p_m3.add_run()
    run_m3.text = "AIシステムアラカルト"
    format_run(run_m3, size_pt=28, bold=True, color=c_dark)

    p_sub3 = tf_title3.add_paragraph()
    p_sub3.space_before = Pt(3)
    run_sub3 = p_sub3.add_run()
    run_sub3.text = "高額な月額ツール・予約手数料は不要！必要な機能だけ買切導入"
    format_run(run_sub3, size_pt=11.5, bold=True, color=c_subtext)

    # Profile Card
    pb3_w = mm_to_inches(52)
    pb3_h = mm_to_inches(19)
    pb3_x = left_m + content_w - pb3_w
    pb3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, pb3_x, mm_to_inches(11), pb3_w, pb3_h)
    pb3.fill.solid()
    pb3.fill.fore_color.rgb = c_white
    pb3.line.color.rgb = c_dark
    pb3.line.width = Pt(2.5)

    if os.path.exists(icon_path):
        slide3.shapes.add_picture(icon_path, pb3_x + mm_to_inches(2.5), mm_to_inches(13), mm_to_inches(15), mm_to_inches(15))

    pbt_box3 = slide3.shapes.add_textbox(pb3_x + mm_to_inches(19), mm_to_inches(15.5), mm_to_inches(31), mm_to_inches(10))
    tf_pbt3 = pbt_box3.text_frame
    zero_margins(tf_pbt3)
    p_pb3 = tf_pbt3.paragraphs[0]
    run_pb3 = p_pb3.add_run()
    run_pb3.text = "みっきーCAFE&LIFE"
    format_run(run_pb3, size_pt=10.5, bold=True, color=c_dark)

    # Divider
    div3 = slide3.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_m, mm_to_inches(38), content_w, mm_to_inches(1.0))
    div3.fill.solid()
    div3.fill.fore_color.rgb = c_dark
    div3.line.fill.background()

    # Producer Message
    rib3_y = mm_to_inches(40.5)
    rib3_h = mm_to_inches(25)
    ribbon3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, rib3_y, content_w, rib3_h)
    ribbon3.fill.solid()
    ribbon3.fill.fore_color.rgb = c_cream
    ribbon3.line.color.rgb = c_dark
    ribbon3.line.width = Pt(2.0)

    tf_rib3 = ribbon3.text_frame
    tf_rib3.word_wrap = True
    tf_rib3.margin_left = tf_rib3.margin_right = mm_to_inches(3.5)
    tf_rib3.margin_top = tf_rib3.margin_bottom = mm_to_inches(2.0)

    p_rt3 = tf_rib3.paragraphs[0]
    run_rt3 = p_rt3.add_run()
    run_rt3.text = "💬 開発者 みっきーCAFE&LIFE からのメッセージ"
    format_run(run_rt3, size_pt=10, bold=True, color=c_gold)

    p_rd3 = tf_rib3.add_paragraph()
    p_rd3.space_before = Pt(3)
    run_rd3 = p_rd3.add_run()
    run_rd3.text = "「全国のカフェや飲食店を取材する中で、『毎月の予約手数料や高額ツール代が辛い』という切実なお悩みを数多く伺いました。そこで、普段ITエンジニアとして活動する私と開発仲間で立ち上げたのが、欲しい機能だけを月額0円で買切導入できる『店舗専用 AIシステムアラカルト』です。初期設定から丁寧にお手伝いいたします！」"
    format_run(run_rd3, size_pt=9.2, bold=False, color=c_muted)

    # Grid Title
    gt3_y = mm_to_inches(67)
    grid_title3 = slide3.shapes.add_textbox(left_m, gt3_y, content_w, mm_to_inches(7.5))
    tf_gt3 = grid_title3.text_frame
    zero_margins(tf_gt3)
    p_gt3 = tf_gt3.paragraphs[0]
    run_gt3 = p_gt3.add_run()
    run_gt3.text = "🔥 店主様から大人気の3大コース ＆ スマホ実物デモ"
    format_run(run_gt3, size_pt=13, bold=True, color=c_dark)

    c1_w3 = mm_to_inches(112)
    c2_x3 = left_m + c1_w3 + mm_to_inches(4)
    c2_w3 = content_w - c1_w3 - mm_to_inches(4)

    courses_spec3 = [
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

    for cs in courses_spec3:
        card = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, cs["y"], c1_w3, cs["h"])
        card.fill.solid()
        card.fill.fore_color.rgb = cs["bg"]
        card.line.color.rgb = c_dark
        card.line.width = Pt(cs["border_w"])

        bdg_w = mm_to_inches(44)
        bdg_h = mm_to_inches(5.2)
        bdg = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m + mm_to_inches(3), cs["y"] + mm_to_inches(2.0), bdg_w, bdg_h)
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

        ct_box = slide3.shapes.add_textbox(left_m + mm_to_inches(3), cs["y"] + mm_to_inches(7.8), c1_w3 - mm_to_inches(6), mm_to_inches(7))
        tf_ct = ct_box.text_frame
        zero_margins(tf_ct)
        p_ct = tf_ct.paragraphs[0]
        run_title = p_ct.add_run()
        run_title.text = cs["title"] + "  "
        format_run(run_title, size_pt=13.5, bold=True, color=c_dark)
        run_p = p_ct.add_run()
        run_p.text = cs["price"]
        format_run(run_p, size_pt=13.5, bold=True, color=c_dark)

        cd_box = slide3.shapes.add_textbox(left_m + mm_to_inches(3), cs["y"] + mm_to_inches(15.0), c1_w3 - mm_to_inches(6), mm_to_inches(5.5))
        tf_cd = cd_box.text_frame
        zero_margins(tf_cd)
        p_cd = tf_cd.paragraphs[0]
        run_cd = p_cd.add_run()
        run_cd.text = cs["desc"]
        format_run(run_cd, size_pt=9.2, bold=False, color=c_muted)

    # QR Card & Guarantee
    qr_card3_h = mm_to_inches(49)
    qr_card3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x3, mm_to_inches(75.5), c2_w3, qr_card3_h)
    qr_card3.fill.solid()
    qr_card3.fill.fore_color.rgb = c_white
    qr_card3.line.color.rgb = c_dark
    qr_card3.line.width = Pt(2.0)

    qrb3_w = mm_to_inches(52)
    qrb3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x3 + (c2_w3 - qrb3_w)/2, mm_to_inches(77.5), qrb3_w, mm_to_inches(5.2))
    qrb3.fill.solid()
    qrb3.fill.fore_color.rgb = c_yellow
    qrb3.line.color.rgb = c_dark
    qrb3.line.width = Pt(1.2)
    tf_qrb3 = qrb3.text_frame
    tf_qrb3.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_qrb3)
    p_qrb3 = tf_qrb3.paragraphs[0]
    p_qrb3.alignment = PP_ALIGN.CENTER
    run_qrb3 = p_qrb3.add_run()
    run_qrb3.text = "👆 スマホで即体験"
    format_run(run_qrb3, size_pt=8.8, bold=True, color=c_dark)

    qrh_box3 = slide3.shapes.add_textbox(c2_x3, mm_to_inches(83.5), c2_w3, mm_to_inches(6))
    tf_qrh3 = qrh_box3.text_frame
    zero_margins(tf_qrh3)
    p_qrh3 = tf_qrh3.paragraphs[0]
    p_qrh3.alignment = PP_ALIGN.CENTER
    run_qrh3 = p_qrh3.add_run()
    run_qrh3.text = "動く実物デモを試す"
    format_run(run_qrh3, size_pt=11, bold=True, color=c_dark)

    qr_sz3 = mm_to_inches(24)
    if os.path.exists(qr_path):
        slide3.shapes.add_picture(qr_path, c2_x3 + (c2_w3 - qr_sz3)/2, mm_to_inches(89.5), qr_sz3, qr_sz3)

    qrf_box3 = slide3.shapes.add_textbox(c2_x3, mm_to_inches(113.8), c2_w3, mm_to_inches(9.0))
    tf_qrf3 = qrf_box3.text_frame
    zero_margins(tf_qrf3)
    p_q13 = tf_qrf3.paragraphs[0]
    p_q13.alignment = PP_ALIGN.CENTER
    run_q13 = p_q13.add_run()
    run_q13.text = "mickeycafelife.com/ai/\n"
    format_run(run_q13, size_pt=9.2, bold=True, color=c_dark)

    p_q23 = tf_qrf3.add_paragraph()
    p_q23.alignment = PP_ALIGN.CENTER
    run_q23 = p_q23.add_run()
    run_q23.text = "カメラをかざすと体験デモが動きます！"
    format_run(run_q23, size_pt=7.2, bold=False, color=c_muted)

    gb3_y = mm_to_inches(126.5)
    gb3_h = mm_to_inches(17.0)
    g_box3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x3, gb3_y, c2_w3, gb3_h)
    g_box3.fill.solid()
    g_box3.fill.fore_color.rgb = c_white
    g_box3.line.color.rgb = c_dark
    g_box3.line.width = Pt(2.0)

    gtxt_box3 = slide3.shapes.add_textbox(c2_x3 + mm_to_inches(2.5), gb3_y + mm_to_inches(2), c2_w3 - mm_to_inches(5), gb3_h - mm_to_inches(4))
    tf_gtxt3 = gtxt_box3.text_frame
    zero_margins(tf_gtxt3)
    p_g13 = tf_gtxt3.paragraphs[0]
    run_g13 = p_g13.add_run()
    run_g13.text = "🛡️ 安心の2大保証\n"
    format_run(run_g13, size_pt=8.8, bold=True, color=c_dark)

    p_g23 = tf_gtxt3.add_paragraph()
    p_g23.space_before = Pt(1)
    run_g23 = p_g23.add_run()
    run_g23.text = "・30日成果返金保証  ・100%全額充当保証"
    format_run(run_g23, size_pt=7.8, bold=False, color=c_muted)

    # Table Section
    tbl_title3 = slide3.shapes.add_textbox(left_m, mm_to_inches(145.5), content_w, mm_to_inches(7))
    tf_tt3 = tbl_title3.text_frame
    zero_margins(tf_tt3)
    p_tt3 = tf_tt3.paragraphs[0]
    run_tt3 = p_tt3.add_run()
    run_tt3.text = "全9種 単品アラカルトメニュー一覧（1機能から買切OK）"
    format_run(run_tt3, size_pt=13, bold=True, color=c_dark)

    tcard3_y = mm_to_inches(153.5)
    tcard3_h = mm_to_inches(106.5)
    table_card3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, tcard3_y, content_w, tcard3_h)
    table_card3.fill.solid()
    table_card3.fill.fore_color.rgb = c_white
    table_card3.line.color.rgb = c_dark
    table_card3.line.width = Pt(2.5)

    rows = 13
    cols = 4
    t_left3 = left_m + mm_to_inches(2)
    t_top3 = tcard3_y + mm_to_inches(2)
    t_width3 = content_w - mm_to_inches(4)
    t_height3 = mm_to_inches(96)

    table_shape3 = slide3.shapes.add_table(rows, cols, t_left3, t_top3, t_width3, t_height3)
    table3 = table_shape3.table

    table3.columns[0].width = mm_to_inches(54)
    table3.columns[1].width = mm_to_inches(34)
    table3.columns[2].width = mm_to_inches(46)
    table3.columns[3].width = mm_to_inches(52)

    table_data3 = [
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

    for r_idx, row in enumerate(table_data3):
        for c_idx, text in enumerate(row):
            cell = table3.cell(r_idx, c_idx)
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
        table3.cell(r_idx, 0).merge(table3.cell(r_idx, 3))

    tbl_disc3 = slide3.shapes.add_textbox(left_m + mm_to_inches(2), tcard3_y + mm_to_inches(98.5), content_w - mm_to_inches(4), mm_to_inches(6))
    tf_td3 = tbl_disc3.text_frame
    zero_margins(tf_td3)
    p_td3 = tf_td3.paragraphs[0]
    run_td3 = p_td3.add_run()
    run_td3.text = "※AI利用実費（月約3,000円〜）は別途直接お支払い。記載効果は導入店舗様の実績に基づくシミュレーション値です。"
    format_run(run_td3, size_pt=7.0, bold=False, color=c_muted)

    # Security Bar
    sec_bar3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(262), content_w, mm_to_inches(8.0))
    sec_bar3.fill.solid()
    sec_bar3.fill.fore_color.rgb = c_white
    sec_bar3.line.color.rgb = c_dark
    sec_bar3.line.width = Pt(1.8)

    tf_sb3 = sec_bar3.text_frame
    tf_sb3.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_sb3)
    p_sb3 = tf_sb3.paragraphs[0]
    p_sb3.alignment = PP_ALIGN.CENTER
    run_sb3 = p_sb3.add_run()
    run_sb3.text = "🔒 商用データ再学習ゼロ保護: Codex / Antigravity / Claude Code / Gemini の商用規約適用"
    format_run(run_sb3, size_pt=8.5, bold=True, color=c_dark)

    # Footer Banner
    foot3_y = mm_to_inches(271.5)
    foot3_h = mm_to_inches(17.0)
    footer_bar3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, foot3_y, content_w, foot3_h)
    footer_bar3.fill.solid()
    footer_bar3.fill.fore_color.rgb = c_dark
    footer_bar3.line.fill.background()

    foot_tbox3 = slide3.shapes.add_textbox(left_m + mm_to_inches(4), foot3_y + mm_to_inches(2), mm_to_inches(120), mm_to_inches(13))
    tf_ft3 = foot_tbox3.text_frame
    zero_margins(tf_ft3)

    p_ft13 = tf_ft3.paragraphs[0]
    run_ft13 = p_ft13.add_run()
    run_ft13.text = "ご相談・お申し込みはお気軽に！\n"
    format_run(run_ft13, size_pt=8.2, bold=True, color=c_yellow)

    p_ft23 = tf_ft3.add_paragraph()
    p_ft23.space_before = Pt(1)
    run_ft23 = p_ft23.add_run()
    run_ft23.text = "店舗専用 AIシステムアラカルト from みっきーCAFE&LIFE"
    format_run(run_ft23, size_pt=11.5, bold=True, color=c_white)

    btn3_w = mm_to_inches(60)
    btn3_h = mm_to_inches(10)
    btn3_x = left_m + content_w - btn3_w - mm_to_inches(3)
    btn3_y = foot3_y + (foot3_h - btn3_h) / 2

    foot_btn3 = slide3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, btn3_x, btn3_y, btn3_w, btn3_h)
    foot_btn3.fill.solid()
    foot_btn3.fill.fore_color.rgb = c_btn_dark
    foot_btn3.line.color.rgb = c_yellow
    foot_btn3.line.width = Pt(1.8)

    tf_fb3 = foot_btn3.text_frame
    tf_fb3.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_fb3)
    p_fb3 = tf_fb3.paragraphs[0]
    p_fb3.alignment = PP_ALIGN.CENTER

    run_fb13 = p_fb3.add_run()
    run_fb13.text = "実物WEBデモ ➔ "
    format_run(run_fb13, size_pt=8.8, bold=True, color=c_white)

    run_fb23 = p_fb3.add_run()
    run_fb23.text = "mickeycafelife.com/ai/"
    format_run(run_fb23, size_pt=8.8, bold=True, color=c_yellow)

    # Save
    prs.save(output_path)
    print(f"3-Slide Presentation created successfully at {output_path}!")

if __name__ == "__main__":
    main()
