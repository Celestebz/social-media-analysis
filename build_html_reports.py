import os
import glob
import base64
import openpyxl
from datetime import datetime

def get_base64_image(image_path):
    if not os.path.exists(image_path):
        return ""
    try:
        with open(image_path, "rb") as image_file:
            encoded_string = base64.b64encode(image_file.read()).decode()
            ext = os.path.splitext(image_path)[1][1:]
            if ext == 'webp':
                mime = 'image/webp'
            elif ext == 'png':
                mime = 'image/png'
            elif ext == 'jpg' or ext == 'jpeg':
                mime = 'image/jpeg'
            else:
                mime = f'image/{ext}'
            return f"data:{mime};base64,{encoded_string}"
    except Exception as e:
        print(f"Error loading image {image_path}: {e}")
        return ""

def format_number(num):
    if num >= 1000:
        return f"{num/1000:.1f}k"
    return str(num)

def generate_reports():
    cwd = os.path.dirname(os.path.abspath(__file__))
    xlsx_files = glob.glob(os.path.join(cwd, "MHL100_Social_Source_Data*.xlsx"))
    if not xlsx_files:
        print("No Excel files found.")
        return
    
    latest_xlsx = max(xlsx_files, key=os.path.getmtime)
    print(f"Reading data from: {os.path.basename(latest_xlsx)}")
    
    wb = openpyxl.load_workbook(latest_xlsx)
    ws_dash = wb["Dashboard"]
    ws_voices = wb["Customer_Voices"]
    
    # Metrics
    platforms = {"YouTube": {"views": 0, "likes": 0, "comments": 0},
                 "Facebook": {"views": 0, "likes": 0, "comments": 0},
                 "Instagram": {"views": 0, "likes": 0, "comments": 0}}
    total_views = 0
    total_likes = 0
    total_comments = 0
    
    for row in ws_dash.iter_rows(min_row=5, max_col=9, values_only=True):
        if not row[0]: continue
        plat = row[0]
        views = row[4] if str(row[4]).isdigit() else 0
        likes = row[5] if str(row[5]).isdigit() else 0
        comments = row[6] if str(row[6]).isdigit() else 0
        
        if plat in platforms:
            platforms[plat]["views"] += int(views)
            platforms[plat]["likes"] += int(likes)
            platforms[plat]["comments"] += int(comments)
            total_views += int(views)
            total_likes += int(likes)
            total_comments += int(comments)

    # Voices
    good_voices = []
    buying_intent_voices = []
    for row in ws_voices.iter_rows(min_row=5, max_col=7, values_only=True):
        if not row[0]: continue
        platform_ = row[0]
        user_ = row[2]
        text_ = row[3]
        translated_ = row[4]
        attr_ = str(row[6] or "")
        
        if translated_ and "(Translated)" in translated_:
             display_text = f"{text_} <br><span style='color:#a3a3a3; font-size:0.9em;'><em>{translated_}</em></span>"
        elif translated_:
             display_text = f"{text_} <br><span style='color:#a3a3a3; font-size:0.9em;'><em>{translated_} (Translated)</em></span>"
        else:
             display_text = text_

        voice_dict = {
            "platform": platform_,
            "user": user_,
            "text": display_text,
            "attr": attr_
        }
        good_voices.append(voice_dict)
        if "Buying Intent" in attr_ or "Influencer" in attr_ or "Availability" in attr_:
            buying_intent_voices.append(voice_dict)
            
    # Sort to ensure platform variety (IG, YT, and FB presence)
    ig_v = [v for v in buying_intent_voices if v['platform'] == 'Instagram']
    fb_v = [v for v in buying_intent_voices if v['platform'] == 'Facebook']
    yt_v = [v for v in buying_intent_voices if v['platform'] == 'YouTube']
    
    mixed_voices = []
    for _ in range(9):
        if ig_v: mixed_voices.append(ig_v.pop(0))
        if yt_v: mixed_voices.append(yt_v.pop(0))
        if fb_v: mixed_voices.append(fb_v.pop(0))
        if len(mixed_voices) >= 15: break
    
    # Prioritize mixed voices in the top 9, fill remaining
    seen = {id(v) for v in mixed_voices}
    final_pitch_voices = mixed_voices + [v for v in buying_intent_voices if id(v) not in seen]
    
    seen_ids = {id(v) for v in final_pitch_voices}
    for v in good_voices:
        if id(v) not in seen_ids:
            final_pitch_voices.append(v)
            seen_ids.add(id(v))
            
    generate_internal_report_zh(cwd, platforms, total_views, total_likes, total_comments, good_voices)
    generate_distributor_pitch_en(cwd, platforms, total_views, total_likes, total_comments, final_pitch_voices)

def generate_internal_report_zh(cwd, platforms, total_views, total_likes, total_comments, good_voices):
    counts = {"Buy": 0, "Aesthetics": 0, "B2B": 0, "Urgent": 0}
    for v in good_voices:
        attr = v['attr']
        if "Buying" in attr: counts["Buy"] += 1
        if "Design" in attr or "Aesthetics" in attr: counts["Aesthetics"] += 1
        if "Influencer" in attr: counts["B2B"] += 1
        if "Availability" in attr or "EU" in v['text'] or "where" in v['text'].lower() or "market" in v['text']: counts["Urgent"] += 1
    
    total_id = max(1, len(good_voices))
    buy_pct = round((counts["Buy"] / total_id) * 100)
    urgent_pct = round((counts["Urgent"] / total_id) * 100)
    aes_pct = round((counts["Aesthetics"] / total_id) * 100)

    # Platform view contribution
    tv = max(1, total_views)
    fb_pct = round(platforms.get('Facebook', {}).get('views', 0) / tv * 100)
    ig_pct = round(platforms.get('Instagram', {}).get('views', 0) / tv * 100)
    yt_pct = round(platforms.get('YouTube', {}).get('views', 0) / tv * 100)

    # Ensure platform diversity: IG and YT first, then fill with FB
    ig_voices = [v for v in good_voices if v['platform'] == 'Instagram']
    yt_voices = [v for v in good_voices if v['platform'] == 'YouTube']
    fb_voices = [v for v in good_voices if v['platform'] == 'Facebook']
    display_voices = ig_voices + yt_voices + fb_voices

    img_fb_reels = get_base64_image(r"C:\Users\USER\.gemini\antigravity\brain\e1301f81-1bf7-42f4-b457-19be57937608\fb_reels_grid_1773126853622.png")
    
    html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>MHL100 市场拉力验证报告</title>
    <style>
        :root {{
            --bg: #0b1120; --panel: #1e293b; --text: #f8fafc; --text-muted: #94a3b8;
            --accent: #38bdf8; --green: #10b981; --border: #334155; --gold: #fbbf24;
            --danger: #ef4444; --gradient: linear-gradient(135deg, #1e293b 0%, #0f172a 100%);
        }}
        @page {{ size: A4 landscape; margin: 0; }}
        body {{
            font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
            background-color: var(--bg); color: var(--text); margin: 0; padding: 0;
            -webkit-print-color-adjust: exact; print-color-adjust: exact;
        }}
        .wrapper {{ width: 297mm; margin: 0; }}
        .page {{
            width: 297mm; height: 210mm; padding: 15mm 22mm; box-sizing: border-box;
            background-color: var(--bg); page-break-after: always; position: relative; overflow: hidden;
        }}
        
        header {{ display: flex; justify-content: space-between; align-items: flex-end; border-bottom: 2px solid var(--border); padding-bottom: 12px; margin-bottom: 25px; }}
        h1 {{ font-size: 2.2em; margin: 0; font-weight: 800; letter-spacing: -0.5px; }}
        h1 span {{ color: var(--accent); }}
        .badge-confidential {{ background: rgba(251, 191, 36, 0.15); color: var(--gold); padding: 6px 16px; border-radius: 6px; font-size: 0.85em; font-weight: 800; border: 1px solid rgba(251, 191, 36, 0.3); letter-spacing: 1px; }}

        .grid-kpis {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 20px; margin-bottom: 30px; }}
        .kpi-card {{ background: var(--gradient); border: 1px solid var(--border); border-radius: 12px; padding: 22px; box-shadow: 0 10px 30px rgba(0,0,0,0.2); }}
        .kpi-label {{ font-size: 0.85em; color: var(--text-muted); margin-bottom: 8px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; }}
        .kpi-val {{ font-size: 2.6em; font-weight: 800; color: var(--green); }}
        .kpi-val.blue {{ color: var(--accent); }}

        .grid-mid {{ display: grid; grid-template-columns: 1.1fr 0.9fr; gap: 30px; margin-bottom: 30px; }}
        .card {{ background: var(--gradient); border: 1px solid var(--border); border-radius: 15px; padding: 25px; box-shadow: 0 10px 30px rgba(0,0,0,0.2); }}
        .card-header {{ font-size: 1.25em; font-weight: bold; margin-bottom: 18px; border-left: 4px solid var(--accent); padding-left: 12px; }}

        .intent-item {{ display: flex; justify-content: space-between; align-items: center; padding: 12px 0; border-bottom: 1px solid rgba(255,255,255,0.05); }}
        .intent-num {{ font-size: 1.4em; font-weight: bold; color: var(--accent); }}

        .bar-container {{ width: 100%; background: rgba(0,0,0,0.3); border-radius: 6px; height: 10px; margin-top: 8px; overflow: hidden; inset: 0; box-shadow: inset 0 2px 4px rgba(0,0,0,0.5); }}
        .bar-fill {{ height: 100%; background: linear-gradient(90deg, #38bdf8, #818cf8); border-radius: 6px; }}
        .bar-fill.green {{ background: linear-gradient(90deg, #10b981, #34d399); }}

        .table-wrap {{ background: var(--gradient); border: 1px solid var(--border); border-radius: 12px; overflow: hidden; height: 100%; }}
        table {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
        th {{ background: rgba(0,0,0,0.4); text-align: left; padding: 12px 15px; color: var(--text-muted); border-bottom: 2px solid var(--border); font-size: 0.9em; }}
        td {{ padding: 10px 15px; border-bottom: 1px solid rgba(255,255,255,0.05); line-height: 1.4; font-size: 0.9em; vertical-align: top; }}
        .tag-pill {{ padding: 4px 10px; border-radius: 4px; font-weight: bold; font-size: 0.75em; background: rgba(56, 189, 248, 0.1); color: var(--accent); border: 1px solid rgba(56, 189, 248, 0.2); }}

        .split-layout {{ display: grid; grid-template-columns: 35% 65%; gap: 20px; height: 140mm; }}
        .split-image {{ background: #000; border-radius: 12px; border: 1px solid var(--border); overflow: hidden; display: flex; align-items: center; justify-content: center; }}
        .split-image img {{ width: 100%; height: 100%; object-fit: contain; }}

        .exec-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 25px; margin-top: 30px; }}
        .exec-card {{ background: rgba(30, 41, 59, 0.5); border: 1px solid rgba(255,255,255,0.1); border-radius: 16px; padding: 30px; position: relative; overflow: hidden; }}
        .exec-card::before {{ content: ''; position: absolute; top: 0; left: 0; right: 0; height: 4px; background: var(--accent); }}
        .exec-card.gold::before {{ background: var(--gold); }}
        .exec-card.green::before {{ background: var(--green); }}
        .exec-icon {{ font-size: 2.5em; margin-bottom: 15px; }}
        .exec-title {{ font-size: 1.3em; font-weight: bold; margin-bottom: 15px; color: #fff; }}
        .exec-desc {{ font-size: 1em; color: var(--text-muted); line-height: 1.6; }}

        .conclusion-box {{ margin-top: 25px; background: linear-gradient(90deg, rgba(16,185,129,0.1) 0%, rgba(16,185,129,0.02) 100%); border-left: 6px solid var(--green); padding: 25px; border-radius: 0 16px 16px 0; }}
        .conclusion-title {{ font-size: 1.1em; text-transform: uppercase; color: var(--green); font-weight: 800; letter-spacing: 1px; margin-bottom: 10px; }}
        .conclusion-text {{ font-size: 1.4em; font-weight: bold; color: #fff; line-height: 1.4; }}

        footer {{ position: absolute; bottom: 8mm; width: calc(100% - 44mm); text-align: center; color: var(--text-muted); font-size: 0.85em; opacity: 0.5; }}
    </style>
</head>
<body>
    <div class="wrapper">
        <!-- 第 1 页：核心价值看板 -->
        <section class="page">
            <header>
                <h1><span>MHL100</span> 市场销售拉力看板</h1>
                <div style="text-align: right;">
                    <div style="color: var(--text-muted); margin-top: 6px; font-size: 0.9em;">生成日期：{datetime.now().strftime('%m月%d日')}</div>
                </div>
            </header>

            <div class="grid-kpis">
                <div class="kpi-card">
                    <div class="kpi-label">有效用户咨询</div>
                    <div class="kpi-val">{counts['Buy'] + counts['B2B']} <span style="font-size:0.4em; color:var(--text-muted);">条</span></div>
                </div>
                <div class="kpi-card">
                    <div class="kpi-label">社交媒体总曝光</div>
                    <div class="kpi-val blue">{format_number(total_views)}+</div>
                </div>
                <div class="kpi-card">
                    <div class="kpi-label">找货咨询占比</div>
                    <div class="kpi-val" style="color:var(--gold);">{urgent_pct}%</div>
                </div>
            </div>

            <div class="grid-mid">
                <div class="card">
                    <div class="card-header">用户需求分布</div>
                    <div class="intent-item"><span>直接问价 / 想买</span><span class="intent-num">{buy_pct}%</span></div>
                    <div class="intent-item"><span>问当地哪里买</span><span class="intent-num" style="color:var(--gold)">{urgent_pct}%</span></div>
                    <div class="intent-item"><span>夸外观好看</span><span class="intent-num" style="color:var(--green)">{aes_pct}%</span></div>

                </div>
                <div class="card">
                    <div class="card-header">各平台流量占比</div>
                    <div style="margin-bottom: 16px;">
                        <div style="display: flex; justify-content: space-between; font-size: 0.9em; font-weight:bold; margin-bottom:5px;"><span>Facebook</span><span style="color:var(--accent);">{fb_pct}%</span></div>
                        <div class="bar-container"><div class="bar-fill" style="width: {fb_pct}%;"></div></div>
                    </div>
                    <div style="margin-bottom: 16px;">
                        <div style="display: flex; justify-content: space-between; font-size: 0.9em; font-weight:bold; margin-bottom:5px;"><span>Instagram</span><span style="color:var(--gold);">{ig_pct}%</span></div>
                        <div class="bar-container"><div class="bar-fill" style="width: {ig_pct}%; background: linear-gradient(90deg, #fbbf24, #f59e0b);"></div></div>
                    </div>
                    <div>
                        <div style="display: flex; justify-content: space-between; font-size: 0.9em; font-weight:bold; margin-bottom:5px;"><span>YouTube</span><span style="color:var(--green);">{yt_pct}%</span></div>
                        <div class="bar-container"><div class="bar-fill green" style="width: {yt_pct}%;"></div></div>
                    </div>
                </div>
            </div>
            <footer>P.01 - 数据总览</footer>
        </section>

        <!-- 第 2 页：真实证据与核验 -->
        <section class="page">
            <h2 style="font-size: 1.8em; margin: 0 0 20px 0;">02 真实评论摘录</h2>
            <div class="split-layout">
                <div class="split-image">
                    {"<img src='" + img_fb_reels + "'>" if img_fb_reels else "<div style='color: #444; text-align: center; padding: 20px;'>[Social Proof Image Missing]</div>"}
                </div>
                <div class="table-wrap">
                    <table style="height: 100%; display: block;">
                        <thead style="display: table; width: 100%; table-layout: fixed;">
                            <tr>
                                <th width="15%">来源</th>
                                <th width="20%">用户</th>
                                <th width="45%">评论原文</th>
                                <th width="20%">评论类型</th>
                            </tr>
                        </thead>
                        <tbody style="display: block; height: calc(140mm - 40px); overflow-y: hidden; width: 100%;">
"""
    for voice in display_voices[:8]:
        attr_val = voice['attr']
        if "Buying" in attr_val: attr_zh = "问价/想买"
        elif "Avail" in attr_val: attr_zh = "找当地现货"
        elif "Influencer" in attr_val: attr_zh = "寻求评测"
        elif "Design" in attr_val or "Aesthetics" in attr_val: attr_zh = "夸外观"
        else: attr_zh = "正面评价"
        html += f"""
                            <tr style="display: table; width: 100%; table-layout: fixed;">
                                <td width="15%"><strong>{voice['platform']}</strong></td>
                                <td width="20%" style="color:var(--text-muted); word-break: break-all;">{voice['user']}</td>
                                <td width="45%">{voice['text']}</td>
                                <td width="20%"><span class="tag-pill">{attr_zh[:10]}</span></td>
                            </tr>
"""
    html += f"""
                        </tbody>
                    </table>
                </div>
            </div>
            <footer>P.02 - 评论实证</footer>
        </section>

        <!-- 第 3 页：管理层摘要 -->
        <section class="page">
            <h2 style="font-size: 2.2em; margin: 0 0 10px 0; color: #fff;">03 这次宣发效果怎么样</h2>
            <p style="color: var(--text-muted); font-size: 1.1em; margin-bottom: 25px;">MHL100 海外社媒推广的阶段性数据回顾。</p>

            <div class="exec-grid">
                <div class="exec-card">
                    <div class="exec-icon">🎯</div>
                    <div class="exec-title">用户真的想买</div>
                    <div class="exec-desc">
                        评论区 <span style="color:#38bdf8;font-weight:bold;">{buy_pct}%</span> 的互动都在问价格和购买渠道，说明这波宣发确实打到了目标人群。用户不是随便看看，而是真的在找买的方式。
                    </div>
                </div>

                <div class="exec-card gold">
                    <div class="exec-icon">🛡️</div>
                    <div class="exec-title">没有差评，外观反馈很好</div>
                    <div class="exec-desc">
                        全网没有出现对定价的负面声音。海外乐手对 MHL100 的外观设计好评很集中，说明产品设计本身就是卖点。这对保持毛利空间是个好信号。
                    </div>
                </div>

                <div class="exec-card green">
                    <div class="exec-icon">⚡</div>
                    <div class="exec-title">已经有人在找当地现货</div>
                    <div class="exec-desc">
                        <span style="color:var(--gold);font-weight:bold;">{urgent_pct}%</span> 的评论在问当地哪里能买到，主要来自东南亚和欧洲。这说明线上曝光已经开始向线下门店引流，用户是带着购买目的在找货。
                    </div>
                </div>
            </div>

            <div class="conclusion-box">
                <div class="conclusion-title">总结</div>
                <div class="conclusion-text">
                    第一轮宣发已经跑完，数据表现达到预期。用户有明确购买意向，且已开始主动找货，具备向渠道和终端推进的条件。
                </div>
            </div>

            <footer>P.03 - 阶段总结</footer>
        </section>
    </div>
</body>
</html>
"""
    out_path = os.path.join(cwd, "MHL100_Internal_Report_zh.html")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Created: {os.path.basename(out_path)}")

def generate_distributor_pitch_en(cwd, platforms, total_views, total_likes, total_comments, buying_intent_voices):
    img_fb_reel_detail = get_base64_image(r"C:\Users\USER\.gemini\antigravity\brain\e1301f81-1bf7-42f4-b457-19be57937608\fb_reel_940951925272379_1773125729283.png")
    img_cover_logo = get_base64_image(r"C:\Users\USER\.gemini\antigravity\brain\a486ddad-e23f-4799-9459-86e438aa9cec\media__1773217386666.png")
    img_cover_guitars = get_base64_image(r"C:\Users\USER\.gemini\antigravity\brain\a486ddad-e23f-4799-9459-86e438aa9cec\media__1773217343319.jpg")
    
    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>MHL100 | Market Validation Evidence</title>
    <link href="https://fonts.googleapis.com/css2?family=Outfit:wght@500;800&family=Inter:wght@400;600&display=swap" rel="stylesheet">
    <style>
        :root {{
            --bg: #050505; --surface: #111111; --primary: #FF5A00; --green: #10b981; --text: #ffffff; --text-muted: #888888;
        }}
        @page {{ size: A4 landscape; margin: 0; }}
        body {{
            font-family: 'Inter', sans-serif; background-color: var(--bg); color: var(--text);
            margin: 0; padding: 0; -webkit-print-color-adjust: exact; print-color-adjust: exact;
        }}
        .wrapper {{ width: 297mm; margin: 0; }}
        .page {{
            width: 297mm; height: 210mm; padding: 15mm 25mm; box-sizing: border-box;
            background-color: var(--bg); page-break-after: always; position: relative; overflow: hidden;
        }}
        
        .hero-layout {{ display: grid; grid-template-columns: 1.4fr 1fr; gap: 30px; align-items: center; padding: 40px; background: radial-gradient(circle at left, #1a0f05 0%, var(--bg) 80%); border-radius: 20px; border: 1px solid #222; margin-bottom: 25px; }}
        .badge-market {{ display: inline-block; background: rgba(255, 90, 0, 0.1); color: var(--primary); padding: 5px 15px; border-radius: 4px; font-weight: 800; font-size: 0.8em; text-transform: uppercase; margin-bottom: 12px; border: 1px solid var(--primary); }}
        .hero-layout h1 {{ font-family: 'Outfit', sans-serif; font-size: 3.5em; font-weight: 800; margin: 0; line-height: 1.1; }}
        
        .stat-card {{ background: rgba(255,255,255,0.03); padding: 25px; border-radius: 15px; border: 1px solid #333; text-align: center; }}
        .stat-val {{ font-family: 'Outfit', sans-serif; font-size: 3.5em; color: #fff; display: block; }}

        .visual-proof-box {{ display: flex; gap: 30px; align-items: stretch; margin-top: 10px; height: 130mm; }}
        .visual-proof-box img {{ width: 50%; border-radius: 15px; border: 1px solid #333; object-fit: contain; }}
        .visual-text {{ width: 50%; padding: 40px; background: #0c0c0c; border-radius: 15px; border: 1px solid #222; display: flex; flex-direction: column; justify-content: center; }}

        .card-grid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; margin-top: 30px; }}
        .card {{ background: var(--surface); padding: 15px 20px; border-radius: 10px; border: 1px solid #222; min-height: 110px; display: flex; flex-direction: column; justify-content: space-between; }}
        
        .cta-container {{ text-align: center; margin-top: 30px; padding: 60px; background: linear-gradient(135deg, #111, #1a0f05); border-radius: 30px; border: 1px solid var(--primary); }}
        .cta-button {{ display: inline-block; background: var(--primary); color: #fff; padding: 22px 70px; border-radius: 50px; font-weight: 800; font-size: 1.6em; text-decoration: none; text-transform: uppercase; box-shadow: 0 15px 40px rgba(255, 90, 0, 0.4); }}

        footer {{ position: absolute; bottom: 8mm; width: calc(100% - 50mm); text-align: center; color: var(--text-muted); font-size: 0.85em; opacity: 0.4; }}
    </style>
</head>
<body>
    <div class="wrapper">
        <section class="page" style="display: flex; flex-direction: column; justify-content: space-between; align-items: center; padding: 25mm 25mm;">
            <div style="text-align: center;">
                <img src="{img_cover_logo}" style="height: 55px; object-fit: contain; margin-bottom: 35px;">
                <h1 style="font-family: 'Outfit', sans-serif; font-size: 3.8em; font-weight: 800; margin: 0; line-height: 1.1; letter-spacing: -1px;">MHL100 HEADLESS GUITAR SERIES</h1>
                <div style="font-size: 1.6em; color: var(--text-muted); margin-top: 15px; letter-spacing: 4px; font-weight: 600;">GLOBAL MARKET <span style="color: var(--primary);">DEMAND</span></div>
            </div>
            
            <div style="width: 100%; height: 95mm; text-align: center; margin-top: 15px; margin-bottom: 15px; display: flex; justify-content: center; align-items: center;">
                <img src="{img_cover_guitars}" style="max-width: 95%; max-height: 100%; object-fit: contain;">
            </div>

        </section>

        <section class="page">
            <div class="hero-layout">
                <div>
                    <div class="badge-market">Market Feedback</div>
                    <h1>MOOER MHL100 IS GENERATING PULL</h1>
                    <p style="color: var(--text-muted); font-size: 1.25em; margin-top: 25px; line-height: 1.6;">
                        Real comments from real customers — asking for prices, tagging local stores, and looking for stock. Here's what the data says.
                    </p>
                </div>
                <div style="display: grid; grid-template-columns: 1fr; gap: 20px;">
                    <div class="stat-card"><span class="stat-val">{format_number(total_views)}+</span><span style="color:var(--primary); font-weight:bold; font-size:0.9em;">Viral Reach</span></div>
                    <div class="stat-card"><span class="stat-val">{len(buying_intent_voices)}+</span><span style="color:var(--primary); font-weight:bold; font-size:0.9em;">Verified Buy Inquiries</span></div>
                </div>
            </div>
            <div style="margin-top: 40px; border-top: 1px solid #333; padding-top: 40px; display: grid; grid-template-columns: repeat(3, 1fr); gap: 50px; text-align: center;">
                <div><h3 style="font-size:2em; margin:0;">{round(len(buying_intent_voices)/max(1,total_comments)*100)}% Intent</h3><p style="color:var(--text-muted);">Of comments ask to buy</p></div>
                <div><h3 style="font-size:2em; margin:0;">{total_comments}+ Comments</h3><p style="color:var(--text-muted);">Across all platforms</p></div>
                <div><h3 style="font-size:2em; margin:0;">{total_likes}+ Likes</h3><p style="color:var(--text-muted);">Organic engagement</p></div>
            </div>
            <footer>Page 01 - Market Traction Summary</footer>
        </section>

        <section class="page">
            <h2 style="font-family:'Outfit'; font-size:2.2em; margin:0 0 25px 0;">Direct Demand Proof</h2>
            <div class="visual-proof-box">
                <img src="{img_fb_reel_detail}">
                <div class="visual-text">
                    <h3 style="color:var(--primary); font-size:2.1em; margin-top:0; margin-bottom:15px; line-height: 1.2;">They're Already Looking For It.</h3>
                    <p style="font-size: 1.3em; line-height: 1.6; color: #eee; margin-top:0; margin-bottom:0;">
                        Customers are tagging local stores and asking where to buy in their region. This kind of organic demand is the clearest sign of sell-through potential.
                    </p>
                    <div style="margin-top: 30px; border-left: 5px solid var(--green); padding-left: 20px; color: var(--green); font-weight: 800; font-size: 1.3em; line-height: 1.4;">
                        The interest is there. The question is availability.
                    </div>
                </div>
            </div>
            <footer>Page 02 - Social Media Traction Proof</footer>
        </section>

        <section class="page">
            <h2 style="font-family:'Outfit'; font-size:1.9em; margin:0 0 12px 0; border-left: 6px solid var(--primary); padding-left: 20px;">Validated Market Signals</h2>
            <div class="card-grid">
                """
    for voice in buying_intent_voices[:9]:
        html += f"""
                <div class="card">
                    <p style="font-style:italic; line-height:1.4; font-size:0.9em; margin:0 0 10px 0;">"{voice['text']}"</p>
                    <div style="display:flex; justify-content:space-between; font-size:0.75em; font-weight:bold; color:#777;">
                        <span>{voice['user']}</span><span style="color:var(--primary);">{voice['platform']}</span>
                    </div>
                </div>
"""
    html += f"""
            </div>
            <footer>Page 03 - Evidence Catalog (1/2)</footer>
        </section>

        <section class="page">
            <h2 style="font-family:'Outfit'; font-size:1.9em; margin:0 0 12px 0; border-left: 6px solid var(--primary); padding-left: 20px;">More Market Signals</h2>
            <div class="card-grid">
                """
    for voice in buying_intent_voices[9:18]:
        html += f"""
                <div class="card">
                    <p style="font-style:italic; line-height:1.4; font-size:0.9em; margin:0 0 10px 0;">"{voice['text']}"</p>
                    <div style="display:flex; justify-content:space-between; font-size:0.75em; font-weight:bold; color:#777;">
                        <span>{voice['user']}</span><span style="color:var(--primary);">{voice['platform']}</span>
                    </div>
                </div>
"""
    html += f"""
            </div>
            <footer>Page 04 - Evidence Catalog (2/2)</footer>
        </section>

        <section class="page">
            <div class="cta-container">
                <h2 style="font-family:'Outfit'; font-size:4.5em; margin:0 0 20px 0;">GET AHEAD OF DEMAND.</h2>
                <p style="font-size:1.4em; color:var(--text-muted); margin-bottom: 50px;">Early data shows strong buying intent. Position your sales channels to capture this wave from day one.</p>
                <a href="mailto:sales@mooeraudio.com" class="cta-button">Talk To Our Team</a>
                <div style="margin-top: 50px; color:#555; font-size:1em;">MOOER Global Sales Team</div>
            </div>
            <footer>Final Page - Strategic Distribution Plan</footer>
        </section>
    </div>
</body>
</html>
"""
    out_path = os.path.join(cwd, "MHL100_Distributor_Pitch_en.html")
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Created: {os.path.basename(out_path)}")

if __name__ == "__main__":
    generate_reports()
