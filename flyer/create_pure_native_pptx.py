import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def mm_to_inches(mm):
    return Inches(mm / 25.4)

def main():
    icon_path = "/Users/mickey/dev/Business Develop/flyer/mickey_icon.png"
    qr_path = "/Users/mickey/dev/Business Develop/flyer/qr.png"
    output_path = "/Users/mickey/Downloads/店舗専用AIシステムアラカルト_A4チラシ.pptx"

    prs = Presentation()
    prs.slide_width = mm_to_inches(210)  # A4 210mm
    prs.slide_height = mm_to_inches(297) # A4 297mm
    blank_layout = prs.slide_layouts[6]

    slide = prs.slides.add_slide(blank_layout)

    # Clean Modern Color Palette
    c_yellow       = RGBColor(0xFF, 0xD0, 0x28) # #FFD028 Accent Yellow
    c_dark         = RGBColor(0x00, 0x00, 0x00) # #000000 Bold Black
    c_white        = RGBColor(0xFF, 0xFF, 0xFF) # #FFFFFF Pure White
    c_cream        = RGBColor(0xFF, 0xFD, 0xF0) # #FFFDF0 Cream White
    c_subtext      = RGBColor(0x11, 0x11, 0x11) # #111111 Dark Neutral
    c_muted        = RGBColor(0x33, 0x33, 0x33) # #333333 Muted Text
    c_gold         = RGBColor(0xD9, 0x9B, 0x00) # #D99B00 Accent Gold
    c_btn_dark     = RGBColor(0x22, 0x22, 0x22) # #222222 Button Dark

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

    # 1. Full Page Background (Pure Solid Yellow - Vector)
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, mm_to_inches(210), mm_to_inches(297))
    bg.fill.solid()
    bg.fill.fore_color.rgb = c_yellow
    bg.line.fill.background()

    left_m = mm_to_inches(10)
    content_w = mm_to_inches(190)

    # ==================== HEADER SECTION ====================
    # Top Left Tag Badge
    tag = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(6), mm_to_inches(52), mm_to_inches(7.0))
    tag.fill.solid()
    tag.fill.fore_color.rgb = c_dark
    tag.line.fill.background()
    tf_tag = tag.text_frame
    tf_tag.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_tag)
    p_tag = tf_tag.paragraphs[0]
    p_tag.alignment = PP_ALIGN.CENTER
    run_tag = p_tag.add_run()
    run_tag.text = "★ from みっきーCAFE&LIFE"
    format_run(run_tag, size_pt=9.0, bold=True, color=c_yellow)

    # Main Title Box
    title_box = slide.shapes.add_textbox(left_m, mm_to_inches(14), mm_to_inches(135), mm_to_inches(24))
    tf_title = title_box.text_frame
    zero_margins(tf_title)
    p_title = tf_title.paragraphs[0]
    run_t = p_title.add_run()
    run_t.text = "AIシステムアラカルト"
    format_run(run_t, size_pt=26, bold=True, color=c_dark)

    p_sub = tf_title.add_paragraph()
    p_sub.space_before = Pt(3)
    run_sub = p_sub.add_run()
    run_sub.text = "高額な月額ツール・予約手数料は不要！必要な機能だけ買切導入"
    format_run(run_sub, size_pt=10.5, bold=True, color=c_subtext)

    # Top Right Profile Card
    pb_w = mm_to_inches(50)
    pb_h = mm_to_inches(18)
    pb_x = left_m + content_w - pb_w
    pb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, pb_x, mm_to_inches(10), pb_w, pb_h)
    pb.fill.solid()
    pb.fill.fore_color.rgb = c_white
    pb.line.color.rgb = c_dark
    pb.line.width = Pt(2.0)

    if os.path.exists(icon_path):
        slide.shapes.add_picture(icon_path, pb_x + mm_to_inches(2.5), mm_to_inches(12), mm_to_inches(14), mm_to_inches(14))

    pbt_box = slide.shapes.add_textbox(pb_x + mm_to_inches(18), mm_to_inches(14.5), mm_to_inches(30), mm_to_inches(10))
    tf_pbt = pbt_box.text_frame
    zero_margins(tf_pbt)
    p_pb = tf_pbt.paragraphs[0]
    run_pb = p_pb.add_run()
    run_pb.text = "みっきー\nCAFE&LIFE"
    format_run(run_pb, size_pt=9.5, bold=True, color=c_dark)

    # Header Divider Line
    div = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_m, mm_to_inches(36), content_w, mm_to_inches(1.0))
    div.fill.solid()
    div.fill.fore_color.rgb = c_dark
    div.line.fill.background()

    # ==================== PRODUCER MESSAGE RIBBON ====================
    rib_y = mm_to_inches(38.5)
    rib_h = mm_to_inches(24.5)
    ribbon = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, rib_y, content_w, rib_h)
    ribbon.fill.solid()
    ribbon.fill.fore_color.rgb = c_cream
    ribbon.line.color.rgb = c_dark
    ribbon.line.width = Pt(1.8)

    tf_rib = ribbon.text_frame
    tf_rib.word_wrap = True
    tf_rib.margin_left = tf_rib.margin_right = mm_to_inches(3.5)
    tf_rib.margin_top = tf_rib.margin_bottom = mm_to_inches(2.0)

    p_rt = tf_rib.paragraphs[0]
    run_rt = p_rt.add_run()
    run_rt.text = "💬 開発者 みっきーCAFE&LIFE からのメッセージ"
    format_run(run_rt, size_pt=9.5, bold=True, color=c_gold)

    p_rd = tf_rib.add_paragraph()
    p_rd.space_before = Pt(2.5)
    run_rd = p_rd.add_run()
    run_rd.text = "「全国のカフェや飲食店を取材する中で、『毎月の予約手数料や高額ツール代が辛い』という切実なお悩みを数多く伺いました。そこで、普段ITエンジニアとして活動する私と開発仲間で立ち上げたのが、欲しい機能だけを月額0円で買切導入できる『店舗専用 AIシステムアラカルト』です。初期設定から丁寧にお手伝いいたします！」"
    format_run(run_rd, size_pt=8.8, bold=False, color=c_muted)

    # ==================== UPPER MAIN GRID ====================
    gt_y = mm_to_inches(64.5)
    grid_title = slide.shapes.add_textbox(left_m, gt_y, content_w, mm_to_inches(7.0))
    tf_gt = grid_title.text_frame
    zero_margins(tf_gt)
    p_gt = tf_gt.paragraphs[0]
    run_gt = p_gt.add_run()
    run_gt.text = "🔥 店主様から大人気の3大コース ＆ スマホ実物デモ"
    format_run(run_gt, size_pt=12, bold=True, color=c_dark)

    c1_w = mm_to_inches(112)
    c2_x = left_m + c1_w + mm_to_inches(4)
    c2_w = content_w - c1_w - mm_to_inches(4) # 74mm

    courses_spec = [
        {
            "badge": "集客・広報DX", "badge_bg": c_dark, "badge_fg": c_white,
            "title": "集客爆速コース", "price": "¥24,800 (買切)",
            "desc": "①インスタ投稿AI ＋ ②専用HP作成 ＋ ③口コミMEO返信AI",
            "bg": c_white, "border_w": 1.8, "y": mm_to_inches(72.5), "h": mm_to_inches(20.5)
        },
        {
            "badge": "一番人気！予約手数料0円", "badge_bg": c_yellow, "badge_fg": c_dark,
            "title": "自社DX脱却コース", "price": "¥59,800 (買切)",
            "desc": "④自動応答LINE ＋ ⑤自社予約システム ＋ ⑥モバイルオーダー",
            "bg": c_cream, "border_w": 2.5, "y": mm_to_inches(94.5), "h": mm_to_inches(21.0)
        },
        {
            "badge": "労務・業務自動化", "badge_bg": c_dark, "badge_fg": c_white,
            "title": "店舗自動化コース", "price": "¥29,800 (買切)",
            "desc": "⑦シフト作成AI ＋ ⑧業務マニュアルBot ＋ ⑨日替わりPOP作成AI",
            "bg": c_white, "border_w": 1.8, "y": mm_to_inches(117.0), "h": mm_to_inches(20.5)
        }
    ]

    for cs in courses_spec:
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, cs["y"], c1_w, cs["h"])
        card.fill.solid()
        card.fill.fore_color.rgb = cs["bg"]
        card.line.color.rgb = c_dark
        card.line.width = Pt(cs["border_w"])

        # Badge
        bdg_w = mm_to_inches(42)
        bdg_h = mm_to_inches(4.8)
        bdg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m + mm_to_inches(3), cs["y"] + mm_to_inches(1.8), bdg_w, bdg_h)
        bdg.fill.solid()
        bdg.fill.fore_color.rgb = cs["badge_bg"]
        bdg.line.color.rgb = c_dark
        bdg.line.width = Pt(1.0)
        tf_b = bdg.text_frame
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        zero_margins(tf_b)
        p_b = tf_b.paragraphs[0]
        p_b.alignment = PP_ALIGN.CENTER
        run_b = p_b.add_run()
        run_b.text = cs["badge"]
        format_run(run_b, size_pt=7.8, bold=True, color=cs["badge_fg"])

        # Title & Price
        ct_box = slide.shapes.add_textbox(left_m + mm_to_inches(3), cs["y"] + mm_to_inches(7.2), c1_w - mm_to_inches(6), mm_to_inches(6.5))
        tf_ct = ct_box.text_frame
        zero_margins(tf_ct)
        p_ct = tf_ct.paragraphs[0]

        run_title = p_ct.add_run()
        run_title.text = cs["title"] + "  "
        format_run(run_title, size_pt=12.5, bold=True, color=c_dark)

        run_p = p_ct.add_run()
        run_p.text = cs["price"]
        format_run(run_p, size_pt=12.5, bold=True, color=c_dark)

        # Desc
        cd_box = slide.shapes.add_textbox(left_m + mm_to_inches(3), cs["y"] + mm_to_inches(14.2), c1_w - mm_to_inches(6), mm_to_inches(5.0))
        tf_cd = cd_box.text_frame
        zero_margins(tf_cd)
        p_cd = tf_cd.paragraphs[0]
        run_cd = p_cd.add_run()
        run_cd.text = cs["desc"]
        format_run(run_cd, size_pt=8.5, bold=False, color=c_muted)

    # Right Column: QR Demo & Guarantee
    qr_card_h = mm_to_inches(46)
    qr_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x, mm_to_inches(72.5), c2_w, qr_card_h)
    qr_card.fill.solid()
    qr_card.fill.fore_color.rgb = c_white
    qr_card.line.color.rgb = c_dark
    qr_card.line.width = Pt(1.8)

    qrb_w = mm_to_inches(48)
    qrb = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x + (c2_w - qrb_w)/2, mm_to_inches(74.5), qrb_w, mm_to_inches(4.8))
    qrb.fill.solid()
    qrb.fill.fore_color.rgb = c_yellow
    qrb.line.color.rgb = c_dark
    qrb.line.width = Pt(1.0)
    tf_qrb = qrb.text_frame
    tf_qrb.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_qrb)
    p_qrb = tf_qrb.paragraphs[0]
    p_qrb.alignment = PP_ALIGN.CENTER
    run_qrb = p_qrb.add_run()
    run_qrb.text = "👆 スマホで即体験"
    format_run(run_qrb, size_pt=8.0, bold=True, color=c_dark)

    qrh_box = slide.shapes.add_textbox(c2_x, mm_to_inches(80.2), c2_w, mm_to_inches(5.5))
    tf_qrh = qrh_box.text_frame
    zero_margins(tf_qrh)
    p_qrh = tf_qrh.paragraphs[0]
    p_qrh.alignment = PP_ALIGN.CENTER
    run_qrh = p_qrh.add_run()
    run_qrh.text = "動く実物デモを試す"
    format_run(run_qrh, size_pt=10, bold=True, color=c_dark)

    qr_sz = mm_to_inches(22)
    if os.path.exists(qr_path):
        slide.shapes.add_picture(qr_path, c2_x + (c2_w - qr_sz)/2, mm_to_inches(86), qr_sz, qr_sz)

    qrf_box = slide.shapes.add_textbox(c2_x, mm_to_inches(109), c2_w, mm_to_inches(8.5))
    tf_qrf = qrf_box.text_frame
    zero_margins(tf_qrf)

    p_q1 = tf_qrf.paragraphs[0]
    p_q1.alignment = PP_ALIGN.CENTER
    run_q1 = p_q1.add_run()
    run_q1.text = "mickeycafelife.com/ai/\n"
    format_run(run_q1, size_pt=8.5, bold=True, color=c_dark)

    p_q2 = tf_qrf.add_paragraph()
    p_q2.alignment = PP_ALIGN.CENTER
    run_q2 = p_q2.add_run()
    run_q2.text = "カメラをかざすと体験デモが動きます！"
    format_run(run_q2, size_pt=7.0, bold=False, color=c_muted)

    gb_y = mm_to_inches(120.0)
    gb_h = mm_to_inches(17.5)
    g_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, c2_x, gb_y, c2_w, gb_h)
    g_box.fill.solid()
    g_box.fill.fore_color.rgb = c_white
    g_box.line.color.rgb = c_dark
    g_box.line.width = Pt(1.8)

    gtxt_box = slide.shapes.add_textbox(c2_x + mm_to_inches(2.5), gb_y + mm_to_inches(2.0), c2_w - mm_to_inches(5), gb_h - mm_to_inches(4))
    tf_gtxt = gtxt_box.text_frame
    zero_margins(tf_gtxt)
    p_g1 = tf_gtxt.paragraphs[0]
    run_g1 = p_g1.add_run()
    run_g1.text = "🛡️ 安心の2大保証\n"
    format_run(run_g1, size_pt=8.5, bold=True, color=c_dark)

    p_g2 = tf_gtxt.add_paragraph()
    p_g2.space_before = Pt(1)
    run_g2 = p_g2.add_run()
    run_g2.text = "・30日成果返金保証  ・100%全額充当保証"
    format_run(run_g2, size_pt=7.5, bold=False, color=c_muted)

    # ==================== LOWER TABLE SECTION ====================
    tbl_title = slide.shapes.add_textbox(left_m, mm_to_inches(139.5), content_w, mm_to_inches(6.5))
    tf_tt = tbl_title.text_frame
    zero_margins(tf_tt)
    p_tt = tf_tt.paragraphs[0]
    run_tt = p_tt.add_run()
    run_tt.text = "🍴 全9種 単品アラカルトメニュー一覧（1機能から買切OK）"
    format_run(run_tt, size_pt=12, bold=True, color=c_dark)

    tcard_y = mm_to_inches(146.5)
    tcard_h = mm_to_inches(111.5)
    table_card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, tcard_y, content_w, tcard_h)
    table_card.fill.solid()
    table_card.fill.fore_color.rgb = c_white
    table_card.line.color.rgb = c_dark
    table_card.line.width = Pt(2.0)

    # PowerPoint Native Editable Table
    rows = 13
    cols = 4
    t_left = left_m + mm_to_inches(2)
    t_top = tcard_y + mm_to_inches(2)
    t_width = content_w - mm_to_inches(4)
    t_height = mm_to_inches(101)

    table_shape = slide.shapes.add_table(rows, cols, t_left, t_top, t_width, t_height)
    table = table_shape.table

    table.columns[0].width = mm_to_inches(54)
    table.columns[1].width = mm_to_inches(34)
    table.columns[2].width = mm_to_inches(46)
    table.columns[3].width = mm_to_inches(52)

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

            if r_idx == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = c_yellow
                for run in p.runs:
                    format_run(run, size_pt=8.5, bold=True, color=c_dark)
            elif r_idx in [1, 5, 9]:
                cell.fill.solid()
                cell.fill.fore_color.rgb = c_dark
                for run in p.runs:
                    format_run(run, size_pt=8.0, bold=True, color=c_yellow)
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = c_white
                is_bold_cost = (c_idx == 1)
                for run in p.runs:
                    format_run(run, size_pt=7.8, bold=is_bold_cost, color=c_dark)

    for r_idx in [1, 5, 9]:
        table.cell(r_idx, 0).merge(table.cell(r_idx, 3))

    tbl_disc = slide.shapes.add_textbox(left_m + mm_to_inches(2), tcard_y + mm_to_inches(104.5), content_w - mm_to_inches(4), mm_to_inches(5.5))
    tf_td = tbl_disc.text_frame
    zero_margins(tf_td)
    p_td = tf_td.paragraphs[0]
    run_td = p_td.add_run()
    run_td.text = "※AI利用実費（月約3,000円〜）は別途直接お支払い。記載効果は導入店舗様の実績に基づくシミュレーション値です。"
    format_run(run_td, size_pt=6.8, bold=False, color=c_muted)

    # ==================== SECURITY BAR ====================
    sec_bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(260.5), content_w, mm_to_inches(7.8))
    sec_bar.fill.solid()
    sec_bar.fill.fore_color.rgb = c_white
    sec_bar.line.color.rgb = c_dark
    sec_bar.line.width = Pt(1.5)

    tf_sb = sec_bar.text_frame
    tf_sb.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_sb)
    p_sb = tf_sb.paragraphs[0]
    p_sb.alignment = PP_ALIGN.CENTER
    run_sb = p_sb.add_run()
    run_sb.text = "🔒 商用データ再学習ゼロ保護: Codex / Antigravity / Claude Code / Gemini の商用規約適用"
    format_run(run_sb, size_pt=8.0, bold=True, color=c_dark)

    # ==================== FOOTER BANNER ====================
    foot_y = mm_to_inches(270)
    foot_h = mm_to_inches(17)
    footer_bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, foot_y, content_w, foot_h)
    footer_bar.fill.solid()
    footer_bar.fill.fore_color.rgb = c_dark
    footer_bar.line.fill.background()

    foot_tbox = slide.shapes.add_textbox(left_m + mm_to_inches(4), foot_y + mm_to_inches(2), mm_to_inches(120), mm_to_inches(13))
    tf_ft = foot_tbox.text_frame
    zero_margins(tf_ft)

    p_ft1 = tf_ft.paragraphs[0]
    run_ft1 = p_ft1.add_run()
    run_ft1.text = "ご相談・お申し込みはお気軽に！\n"
    format_run(run_ft1, size_pt=8.0, bold=True, color=c_yellow)

    p_ft2 = tf_ft.add_paragraph()
    p_ft2.space_before = Pt(1)
    run_ft2 = p_ft2.add_run()
    run_ft2.text = "店舗専用 AIシステムアラカルト from みっきーCAFE&LIFE"
    format_run(run_ft2, size_pt=11.0, bold=True, color=c_white)

    btn_w = mm_to_inches(58)
    btn_h = mm_to_inches(9.8)
    btn_x = left_m + content_w - btn_w - mm_to_inches(3)
    btn_y = foot_y + (foot_h - btn_h) / 2

    foot_btn = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, btn_x, btn_y, btn_w, btn_h)
    foot_btn.fill.solid()
    foot_btn.fill.fore_color.rgb = c_btn_dark
    foot_btn.line.color.rgb = c_yellow
    foot_btn.line.width = Pt(1.5)

    tf_fb = foot_btn.text_frame
    tf_fb.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_fb)
    p_fb = tf_fb.paragraphs[0]
    p_fb.alignment = PP_ALIGN.CENTER

    run_fb1 = p_fb.add_run()
    run_fb1.text = "実物WEBデモ ➔ "
    format_run(run_fb1, size_pt=8.5, bold=True, color=c_white)

    run_fb2 = p_fb.add_run()
    run_fb2.text = "mickeycafelife.com/ai/"
    format_run(run_fb2, size_pt=8.5, bold=True, color=c_yellow)

    # Save Presentation
    prs.save(output_path)
    print(f"100% Pure Vector Native PowerPoint Flyer saved to {output_path}!")

if __name__ == "__main__":
    main()
