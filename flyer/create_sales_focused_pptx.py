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

    # Sales-Focused Color Palette
    c_yellow       = RGBColor(0xFF, 0xD0, 0x28) # #FFD028 Vivid Yellow
    c_red          = RGBColor(0xE6, 0x00, 0x12) # #E60012 Urgency Red
    c_dark         = RGBColor(0x00, 0x00, 0x00) # #000000 Pitch Black
    c_white        = RGBColor(0xFF, 0xFF, 0xFF) # #FFFFFF Pure White
    c_cream        = RGBColor(0xFF, 0xFD, 0xF0) # #FFFDF0 Cream Highlight
    c_muted        = RGBColor(0x33, 0x33, 0x33) # #333333 Dark Text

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

    # Full Page Solid Background
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, mm_to_inches(210), mm_to_inches(297))
    bg.fill.solid()
    bg.fill.fore_color.rgb = c_yellow
    bg.line.fill.background()

    left_m = mm_to_inches(8)
    content_w = mm_to_inches(194)

    # 1. TOP SALES CATCH HEADER
    header_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_m, mm_to_inches(6), content_w, mm_to_inches(32))
    header_bar.fill.solid()
    header_bar.fill.fore_color.rgb = c_dark
    header_bar.line.fill.background()

    tf_hb = header_bar.text_frame
    tf_hb.word_wrap = True
    tf_hb.margin_left = tf_hb.margin_right = mm_to_inches(4)
    tf_hb.margin_top = mm_to_inches(2.5)

    p_hb0 = tf_hb.paragraphs[0]
    run_hb0 = p_hb0.add_run()
    run_hb0.text = "【飲食店・カフェ店主様へ緊急提案】 高額な予約手数料・ITツール代は今すぐ削減！"
    format_run(run_hb0, size_pt=9.5, bold=True, color=c_yellow)

    p_hb1 = tf_hb.add_paragraph()
    p_hb1.space_before = Pt(3)
    run_hb1 = p_hb1.add_run()
    run_hb1.text = "月額費用0円！欲しい機能だけを「買切」導入"
    format_run(run_hb1, size_pt=14, bold=True, color=c_white)

    p_hb2 = tf_hb.add_paragraph()
    p_hb2.space_before = Pt(1)
    run_hb2 = p_hb2.add_run()
    run_hb2.text = "店舗専用 AIシステムアラカルト"
    format_run(run_hb2, size_pt=24, bold=True, color=c_yellow)

    if os.path.exists(icon_path):
        slide.shapes.add_picture(icon_path, left_m + content_w - mm_to_inches(24), mm_to_inches(8), mm_to_inches(20), mm_to_inches(20))

    # 2. 3 BIG IMPACT VALUE PROPOSITIONS
    v_y = mm_to_inches(40)
    v_w = mm_to_inches(62)
    v_gap = mm_to_inches(4)

    values = [
        {"title": "予約手数料", "num": "0円", "sub": "自社予約システムで無駄なコストを撃退！"},
        {"title": "月額固定費", "num": "0円", "sub": "買切型だから翌月からの維持費一切ゼロ！"},
        {"title": "業務作成時間", "num": "90%OFF", "sub": "AI投稿・AIシフト・POP生成を自動化！"}
    ]

    for idx, v in enumerate(values):
        vx = left_m + idx * (v_w + v_gap)
        vbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, vx, v_y, v_w, mm_to_inches(24))
        vbox.fill.solid()
        vbox.fill.fore_color.rgb = c_red
        vbox.line.color.rgb = c_dark
        vbox.line.width = Pt(2.0)

        tf_v = vbox.text_frame
        tf_v.word_wrap = True
        tf_v.margin_left = tf_v.margin_right = mm_to_inches(2)
        tf_v.margin_top = mm_to_inches(2)

        p_v0 = tf_v.paragraphs[0]
        p_v0.alignment = PP_ALIGN.CENTER
        run_v0 = p_v0.add_run()
        run_v0.text = v["title"]
        format_run(run_v0, size_pt=10, bold=True, color=c_white)

        p_v1 = tf_v.add_paragraph()
        p_v1.alignment = PP_ALIGN.CENTER
        run_v1 = p_v1.add_run()
        run_v1.text = v["num"]
        format_run(run_v1, size_pt=22, bold=True, color=c_yellow)

        p_v2 = tf_v.add_paragraph()
        p_v2.alignment = PP_ALIGN.CENTER
        run_v2 = p_v2.add_run()
        run_v2.text = v["sub"]
        format_run(run_v2, size_pt=7.2, bold=False, color=c_white)

    # 3. 3 BEST-SELLING PACKAGES
    sec_title_box = slide.shapes.add_textbox(left_m, mm_to_inches(66), content_w, mm_to_inches(8))
    tf_st = sec_title_box.text_frame
    zero_margins(tf_st)
    p_st = tf_st.paragraphs[0]
    run_st = p_st.add_run()
    run_st.text = "🔥 目的で選べる！人気爆発 買切3大DXパッケージ"
    format_run(run_st, size_pt=14, bold=True, color=c_dark)

    c_y = mm_to_inches(74)
    c_w = content_w
    c_h = mm_to_inches(29)

    packages = [
        {
            "badge": "集客・広報DX", "badge_bg": c_dark, "badge_fg": c_white,
            "name": "❶【集客爆速パッケージ】",
            "price": "買切 24,800円", "orig_price": "(他社参考価格 300,000円)",
            "points": "・インスタ投稿AI作成  ・専用集客ホームページ制作  ・Google口コミMEO自動返信AI",
            "benefit": "👉 制作費数十万円をカットし、集客投稿作成時間を月15時間大幅削減！",
            "bg": c_white, "border": c_dark, "bw": 2.0
        },
        {
            "badge": "一番人気！予約手数料0円", "badge_bg": c_red, "badge_fg": c_yellow,
            "name": "❷【自社DX脱却パッケージ】",
            "price": "買切 59,800円", "orig_price": "(他社参考価格 800,000円)",
            "points": "・自動応答LINE公式作成  ・手数料0円！自社Web予約システム  ・卓上モバイルオーダーシステム",
            "benefit": "👉 グルメサイトの予約手数料地獄から完全脱却！卓上注文コストも削減！",
            "bg": c_cream, "border": c_red, "bw": 3.0
        },
        {
            "badge": "労務・業務自動化", "badge_bg": c_dark, "badge_fg": c_white,
            "name": "❸【店舗業務自動化パッケージ】",
            "price": "買切 29,800円", "orig_price": "(他社参考価格 400,000円)",
            "points": "・複雑シフト自動作成AI  ・新人教育マニュアルBot  ・日替わりPOP＆メニュー作成AI",
            "benefit": "👉 毎月の面倒なシフト作成時間を90%カット！新人教育の問合せも自動化！",
            "bg": c_white, "border": c_dark, "bw": 2.0
        }
    ]

    for idx, pkg in enumerate(packages):
        py = c_y + idx * (c_h + mm_to_inches(4))
        pbox = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, py, c_w, c_h)
        pbox.fill.solid()
        pbox.fill.fore_color.rgb = pkg["bg"]
        pbox.line.color.rgb = pkg["border"]
        pbox.line.width = Pt(pkg["bw"])

        # Badge
        bdg = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m + mm_to_inches(4), py + mm_to_inches(2.5), mm_to_inches(48), mm_to_inches(5.5))
        bdg.fill.solid()
        bdg.fill.fore_color.rgb = pkg["badge_bg"]
        bdg.line.fill.background()
        tf_b = bdg.text_frame
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        zero_margins(tf_b)
        p_b = tf_b.paragraphs[0]
        p_b.alignment = PP_ALIGN.CENTER
        run_b = p_b.add_run()
        run_b.text = pkg["badge"]
        format_run(run_b, size_pt=8.5, bold=True, color=pkg["badge_fg"])

        # Name & Price
        txt_box = slide.shapes.add_textbox(left_m + mm_to_inches(4), py + mm_to_inches(8.5), c_w - mm_to_inches(8), mm_to_inches(8))
        tf_txt = txt_box.text_frame
        zero_margins(tf_txt)
        p_n = tf_txt.paragraphs[0]

        run_n = p_n.add_run()
        run_n.text = pkg["name"] + "  "
        format_run(run_n, size_pt=13.5, bold=True, color=c_dark)

        run_pr = p_n.add_run()
        run_pr.text = pkg["price"] + " "
        format_run(run_pr, size_pt=15.5, bold=True, color=c_red)

        run_og = p_n.add_run()
        run_og.text = pkg["orig_price"]
        format_run(run_og, size_pt=9.0, bold=False, color=c_muted)

        # Points & Benefit
        pt_box = slide.shapes.add_textbox(left_m + mm_to_inches(4), py + mm_to_inches(16.5), c_w - mm_to_inches(8), mm_to_inches(11))
        tf_pt = pt_box.text_frame
        zero_margins(tf_pt)

        p_pt1 = tf_pt.paragraphs[0]
        run_pt1 = p_pt1.add_run()
        run_pt1.text = pkg["points"] + "\n"
        format_run(run_pt1, size_pt=9.2, bold=True, color=c_dark)

        p_pt2 = tf_pt.add_paragraph()
        p_pt2.space_before = Pt(2)
        run_pt2 = p_pt2.add_run()
        run_pt2.text = pkg["benefit"]
        format_run(run_pt2, size_pt=8.5, bold=True, color=c_red if "一番人気" in pkg["badge"] else c_dark)

    # 4. CALL TO ACTION (CTA & GUARANTEE)
    cta_y = mm_to_inches(175)
    cta_h = mm_to_inches(93)
    cta_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, cta_y, content_w, cta_h)
    cta_box.fill.solid()
    cta_box.fill.fore_color.rgb = c_dark
    cta_box.line.color.rgb = c_red
    cta_box.line.width = Pt(3.0)

    # Headline Box
    hl_box = slide.shapes.add_textbox(left_m + mm_to_inches(5), cta_y + mm_to_inches(3.5), content_w - mm_to_inches(10), mm_to_inches(12))
    tf_hl = hl_box.text_frame
    zero_margins(tf_hl)
    p_hl = tf_hl.paragraphs[0]
    p_hl.alignment = PP_ALIGN.CENTER
    run_hl = p_hl.add_run()
    run_hl.text = "＼ スマホのカメラをかざすだけ！10秒で即体験 ／\n"
    format_run(run_hl, size_pt=11.5, bold=True, color=c_yellow)

    p_hl2 = tf_hl.add_paragraph()
    p_hl2.alignment = PP_ALIGN.CENTER
    run_hl2 = p_hl2.add_run()
    run_hl2.text = "動く実物デモを今すぐ無料でお試しください！"
    format_run(run_hl2, size_pt=14.5, bold=True, color=c_white)

    # QR Code Image Centered
    qr_sz = mm_to_inches(28)
    qr_x = left_m + (content_w - qr_sz)/2
    qr_y = cta_y + mm_to_inches(17)
    if os.path.exists(qr_path):
        slide.shapes.add_picture(qr_path, qr_x, qr_y, qr_sz, qr_sz)

    # URL Text
    url_box = slide.shapes.add_textbox(left_m, cta_y + mm_to_inches(46), content_w, mm_to_inches(7))
    tf_url = url_box.text_frame
    zero_margins(tf_url)
    p_u1 = tf_url.paragraphs[0]
    p_u1.alignment = PP_ALIGN.CENTER
    run_u1 = p_u1.add_run()
    run_u1.text = "https://mickeycafelife.com/ai/"
    format_run(run_u1, size_pt=13, bold=True, color=c_yellow)

    # Guarantee Section inside CTA
    g_box = slide.shapes.add_textbox(left_m + mm_to_inches(5), cta_y + mm_to_inches(53), content_w - mm_to_inches(10), mm_to_inches(18))
    tf_g = g_box.text_frame
    zero_margins(tf_g)

    p_gh = tf_g.paragraphs[0]
    p_gh.alignment = PP_ALIGN.CENTER
    run_gh = p_gh.add_run()
    run_gh.text = "🛡️ 導入時のリスクをゼロにする「安心の2大保証付き」"
    format_run(run_gh, size_pt=11, bold=True, color=c_yellow)

    p_gb = tf_g.add_paragraph()
    p_gb.space_before = Pt(2)
    p_gb.alignment = PP_ALIGN.CENTER
    run_gb = p_gb.add_run()
    run_gb.text = "【30日間 成果返金保証】 万が一効果にご満足いただけない場合は全額返金！\n【100%全額充当保証】 自分で運用が大変な場合、代金を全額充当して丸投げフル開発へ移行可能！"
    format_run(run_gb, size_pt=8.2, bold=False, color=c_white)

    p_sub = tf_g.add_paragraph()
    p_sub.space_before = Pt(3)
    p_sub.alignment = PP_ALIGN.CENTER
    run_sub = p_sub.add_run()
    run_sub.text = "※1機能のみの単品購入（9,800円〜）やカスタム開発も受付中！ご相談・お問い合わせは完全無料です。"
    format_run(run_sub, size_pt=7.8, bold=False, color=c_white)

    # 5. FOOTER COMPLIANCE
    sec_bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(270.5), content_w, mm_to_inches(6.5))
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
    format_run(run_sb, size_pt=7.8, bold=True, color=c_dark)

    foot_bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left_m, mm_to_inches(278.5), content_w, mm_to_inches(12.5))
    foot_bar.fill.solid()
    foot_bar.fill.fore_color.rgb = c_red
    foot_bar.line.fill.background()

    tf_fb = foot_bar.text_frame
    tf_fb.vertical_anchor = MSO_ANCHOR.MIDDLE
    zero_margins(tf_fb)
    p_fb = tf_fb.paragraphs[0]
    p_fb.alignment = PP_ALIGN.CENTER
    run_fb = p_fb.add_run()
    run_fb.text = "【ご相談・お申し込み】 店舗専用 AIシステムアラカルト from みっきーCAFE&LIFE"
    format_run(run_fb, size_pt=11, bold=True, color=c_white)

    # Save Presentation
    prs.save(output_path)
    print(f"Sales-Focused High-Conversion PPTX saved successfully to {output_path}!")

if __name__ == "__main__":
    main()
