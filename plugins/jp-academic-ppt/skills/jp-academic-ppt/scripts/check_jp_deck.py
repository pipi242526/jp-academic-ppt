"""Inspect deck structure, fonts, native objects, page balance and optional speech timing."""
import hashlib
import math
from pathlib import Path
import review as workflow
from chapters import page_plan
from PIL import Image
import argparse, os, re, glob, zipfile
from deck_structure import content_pages, spoken_text, structural_issues
import xml.etree.ElementTree as ET
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, MSO_SHAPE
from pptx.oxml.ns import qn

CM = 360000
BANNED_TEXT = [
    (r'TODO|XXX|待補|要補足|待放|待核实|〔待', '未清理占位符'),
    (r'hhttps://', 'URL 拼写错误'),
    (r'グルーバル', '片假名错字（应为グローバル）'),
    (r'赋能|闭环|抓手|全方位|多维度|深度融合', '中文 AI 套话'),
    (r'ご清聴ありがとう', '页面不应放「ご清聴ありがとうございました」'),
]


def walk(shapes):
    for s in shapes:
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from walk(s.shapes)
        else:
            yield s


def _gray(source):
    if isinstance(source, Image.Image):
        return source if source.mode == "L" else source.convert("L")
    with Image.open(source) as image:
        return image.convert("L")


def vertical_balance(source):
    """Preserve the sampling grid while doing pixel work in Pillow."""
    im = _gray(source)
    w, h = im.size
    crop = im.crop((int(w * .04), int(h * .145), int(w * .96), int(h * .90)))
    cw, ch = crop.size
    pixels = crop.tobytes()
    rows = [y for y in range(ch) if min(pixels[y*cw:(y+1)*cw:3]) < 240]
    if not rows:
        return 0.0, 0.0, 1.0
    sample = b"".join(pixels[y*cw:(y+1)*cw:2] for y in range(0, ch, 2))
    light = len(sample.translate(None, bytes(range(242))))
    return rows[0]/ch, (ch - 1 - rows[-1])/ch, light/len(sample)


def horizontal_balance(source):
    """Estimate visible ink, excluding the header, footer and normal side margins."""
    im = _gray(source)
    w, h = im.size
    body = im.crop((round(w*.065), round(h*.155), round(w*.935), round(h*.875)))
    # Ignore very pale paper, gridlines and faint rules. Measure ink, not textbox widths.
    mask = body.resize((240,120)).point(lambda v: max(0,215-v))
    columns = mask.resize((240,1), getattr(Image, "Resampling", Image).BOX).tobytes()
    occupied = [i for i, v in enumerate(columns) if v]
    if not occupied:
        return None
    left = occupied[0]/240
    right = (239-occupied[-1])/240
    center = sum((i+.5)*v for i,v in enumerate(columns))/(240*sum(columns))
    return left, right, center


def side_review(stats):
    if not stats:
        return ""
    left, right, center = stats
    # A heavy picture or an intentionally narrow centered quote alone is not a problem.
    if right >= .25 and right-left >= .20 and center < .37:
        return "右侧连续空白，重心偏左"
    if left >= .25 and left-right >= .20 and center > .63:
        return "左侧连续空白，重心偏右"
    return ""


def detect_left_accent_bars(slide, height):
    """Detect AI-slop decorative vertical accent strips (thin filled rectangles next to cards/text)."""
    hits = []
    for s in walk(slide.shapes):
        if s.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
            continue
        if s.left is None or s.top is None or s.width is None or s.height is None:
            continue
        mid_y = (s.top + s.height / 2) / height
        if not (0.14 <= mid_y <= 0.90):
            continue
        if s.has_text_frame and s.text.strip():
            continue
        try:
            has_fill = (s.fill.type == 1)
        except Exception:
            has_fill = False
        if not has_fill:
            continue
        w_cm, h_cm = s.width / CM, s.height / CM
        if 0.04 <= w_cm <= 0.35 and h_cm >= 1.2 and (h_cm / max(w_cm, 0.01)) >= 6.0:
            hits.append(s.name)
    return hits


def detect_card_grid(slide, height):
    """Flag >=3 equal-sized static card containers (ignores connected process/route diagrams with arrows)."""
    has_flow_connectors = False
    boxes = []
    for s in walk(slide.shapes):
        if s.top is None or s.height is None or s.width is None:
            continue
        mid_y = (s.top + s.height / 2) / height
        if not (0.14 <= mid_y <= 0.90):
            continue
        if s.shape_type in (MSO_SHAPE_TYPE.LINE, MSO_SHAPE_TYPE.FREEFORM):
            has_flow_connectors = True
            continue
        if s.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
            continue
        try:
            styled = (s.fill.type == 1) or (s.line.fill.type == 1)
        except Exception:
            styled = False
        if not styled:
            continue
        w_cm, h_cm = s.width / CM, s.height / CM
        if w_cm >= 3.5 and h_cm >= 2.2:
            boxes.append((w_cm, h_cm, s.top / CM))
    if has_flow_connectors or len(boxes) < 3:
        return 0
    for i, (w0, h0, _) in enumerate(boxes):
        same = [
            b for b in boxes
            if abs(b[0] - w0) / w0 <= 0.10 and abs(b[1] - h0) / h0 <= 0.10
        ]
        if len(same) >= 3:
            return len(same)
    return 0


def detect_animated_static_backdrop(slide):
    """Detect an animated textbox (with no solid fill of its own) layered directly on top of a
    separate un-animated filled rectangle — which exposes an empty box before click in PowerPoint."""
    timing = slide._element.find(qn("p:timing"))
    if timing is None:
        return []
    anim_spids = {t.get("spid") for t in timing.iter(qn("p:spTgt")) if t.get("spid")}
    if not anim_spids:
        return []
    shapes = list(walk(slide.shapes))
    backdrops = []
    for s in shapes:
        if str(s.shape_id) in anim_spids or s.shape_type != MSO_SHAPE_TYPE.AUTO_SHAPE:
            continue
        if s.left is None or s.top is None or s.width is None or s.height is None:
            continue
        if s.has_text_frame and s.text.strip():
            continue
        try:
            if s.fill.type == 1:
                backdrops.append(s)
        except Exception:
            pass
    if not backdrops:
        return []
    hits = []
    for s in shapes:
        if str(s.shape_id) not in anim_spids or not s.has_text_frame or not s.text.strip():
            continue
        if s.left is None or s.top is None or s.width is None or s.height is None:
            continue
        try:
            if s.fill.type == 1:
                continue
        except Exception:
            pass
        area = max(1, s.width * s.height)
        for bg in backdrops:
            ix = max(0, min(s.left + s.width, bg.left + bg.width) - max(s.left, bg.left))
            iy = max(0, min(s.top + s.height, bg.top + bg.height) - max(s.top, bg.top))
            if (ix * iy) / area >= 0.80:
                hits.append((s.name, bg.name))
                break
    return hits


def body_layout(slide, width, height):
    """Coarse positions of substantive objects. Ignore text length and decorative lines."""
    marks = []
    for s in slide.shapes:
        if s.top is None or not .15 <= (s.top + s.height/2)/height < .90:
            continue
        if s.has_text_frame and not s.text.strip():
            continue
        if s.shape_type == MSO_SHAPE_TYPE.LINE:
            continue
        marks.append((int(s.shape_type),round(16*s.left/width),round(12*s.top/height),
                      round(10*s.width/width),round(10*s.height/height)))
    return tuple(sorted(marks))


def editorial_review(prs):
    """Advisories across non-adjacent body pages. Never score academic quality by length."""
    from collections import defaultdict
    slides = list(prs.slides)
    W, H = prs.slide_width, prs.slide_height
    sparse, short, repeated, labels = [], [], defaultdict(list), []
    for n, slide in enumerate(slides[2:-1], 3):
        if slide._element.get("show", "1").lower() in ("0", "false", "off"):
            continue
        body = [s for s in slide.shapes if s.top is not None and .145 <= (s.top + s.height/2)/H < .90
                and s.name not in ("SlideTitle", "SlideCitation", "PageNumber")]
        text = [s for s in body if s.has_text_frame and s.text.strip()]
        length = sum(len("".join(s.text.split())) for s in text)
        spoken = "".join(spoken_text(slide).split())
        if len(spoken) < 60:
            short.append(n)
        if any(s.has_chart or s.has_table or s.shape_type in
               (MSO_SHAPE_TYPE.GROUP, MSO_SHAPE_TYPE.PICTURE) for s in body):
            continue
        if length < 60 and len(text) <= 3:
            sparse.append(n)
        if text and all(abs(s.left + s.width / 2 - W / 2) < W * .13 for s in text) and length < 85:
            labels.append(n)
        key = body_layout(slide, W, H)
        if key:
            repeated[key].append(n)
    def pages(seq):
        return " ".join(f"P{n:02}" for n in seq)
    if len(short) >= 3:
        yield "多页讲稿偏短，复核依据、解释与衔接 " + pages(short)
    if len(sparse) >= 3:
        yield "多页正文仅有短句，区分过渡页与缺少证据的页面 " + pages(sparse)
    if len(labels) >= 4:
        yield "居中短句构图反复出现，检查是否更适合图示或比较 " + pages(labels)
    img_pages = defaultdict(list)
    for n, slide in enumerate(slides, 1):
        if slide._element.get("show", "1").lower() in ("0", "false", "off"):
            continue
        seen_on_slide = set()
        for s in walk(slide.shapes):
            if s.shape_type != MSO_SHAPE_TYPE.PICTURE:
                continue
            try:
                digest = hashlib.sha256(s.image.blob).hexdigest()
            except Exception:
                continue
            if digest not in seen_on_slide:
                seen_on_slide.add(digest)
                img_pages[digest].append(n)
    for matches in img_pages.values():
        if len(matches) >= 2:
            yield "重复使用同一张图片，建议更换或合并 " + pages(matches)
    for matches in repeated.values():
        if len(matches) >= 4 and matches != labels:
            yield "全稿相同文字布局，检查比较目的 " + pages(matches)


def main():
    parser = argparse.ArgumentParser(description="Inspect a Japanese academic presentation")
    parser.add_argument("pptx_path")
    parser.add_argument("png_dir", nargs="?")
    parser.add_argument("--sample", action="store_true", help="Inspect only a three-slide preview")
    parser.add_argument("--minutes", type=float, help="Net speaking time, excluding questions and pauses")
    parser.add_argument("--cpm", type=float, default=300, help="Estimated spoken Japanese characters per minute")
    parser.add_argument("--no-photo", action="store_true", help="User explicitly waived photos")
    parser.add_argument("--no-table", action="store_true", help="User explicitly waived tables")
    parser.add_argument("--project", type=Path)
    parser.add_argument("--record", action="store_true", help="Save QA summary in project")
    parser.add_argument("--custom-sample", action="store_true", help="User chose alternative sample pages")
    parser.add_argument("--chapter-pages", nargs="+", help="Physical ranges, e.g. 3-4 5-8 9")
    args = parser.parse_args()
    if any(not math.isfinite(v) or v <= 0 for v in (args.minutes, args.cpm) if v is not None):
        parser.error("Use positive finite minutes and characters per minute")
    if args.sample and args.minutes is not None:
        parser.error("Estimate duration on a full deck only")
    pptx_path, png_dir = args.pptx_path, args.png_dir
    prs = Presentation(pptx_path)
    W, H = prs.slide_width, prs.slide_height
    pngs = sorted(glob.glob(os.path.join(png_dir, '*.png'))) if png_dir else []
    if any(re.fullmatch(r's[0-9]+[.]png', os.path.basename(p)) for p in pngs):
        pngs = [os.path.join(png_dir, f"s{i:02d}.png") for i in range(1,len(prs.slides)+1)]

    print(f"# 日式 PPT 自动质检报告：{os.path.basename(pptx_path)}")
    print(f"总页数：{len(prs.slides)}  尺寸：{W/CM:.2f} × {H/CM:.2f} cm\n")
    try:
        root, data = workflow.for_deck(pptx_path, args.project)
        if args.project and not (args.project / workflow.STATE).is_file():
            parser.error("Missing project record")
        if args.record and (not root or not Path(pptx_path).resolve().is_relative_to(root)):
            parser.error("--record requires a file within a project")
        options = workflow.rules(data, args.sample) if data else {}
        if args.chapter_pages:
            plan = page_plan(args.chapter_pages)
            if options.get("chapter_pages") and plan != page_plan(options["chapter_pages"]):
                parser.error("章节页段与项目记录不符")
            options["chapter_pages"] = args.chapter_pages
        for name in ("no_photo", "no_table", "custom_sample"):
            if getattr(args, name):
                options[name] = True
            setattr(args, name, options.get(name, False))
        errors = structural_issues(prs, sample=args.sample, **options)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    print("检查范围：三页样稿（非整稿验收）" if args.sample else "检查范围：完整发表稿")
    for message in errors:
        print(f"[结构] {message}")
    total_issues = len(errors)

    # --- Global OOXML Theme & Chart Font Lock Audit ---
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main",
          "c": "http://schemas.openxmlformats.org/drawingml/2006/chart"}
    with zipfile.ZipFile(pptx_path) as z:
        for tname in sorted(z.namelist()):
            if tname.startswith("ppt/theme/theme") and tname.endswith(".xml"):
                troot = ET.fromstring(z.read(tname))
                bad_theme = []
                for tag in ("a:majorFont", "a:minorFont"):
                    node = troot.find(f".//{tag}", ns)
                    if node is None:
                        continue
                    ea = node.find("a:ea", ns)
                    if ea is None or not ea.get("typeface"):
                        bad_theme.append(f"{tag}/a:ea为空")
                    for fe in node.findall("a:font", ns):
                        if fe.get("script") in ("Jpan", "Hans") and fe.get("typeface") in ("宋体", "ＭＳ Ｐゴシック", "SimSun"):
                            bad_theme.append(f"{tag}({fe.get('script')}={fe.get('typeface')})")
                if bad_theme:
                    print(f"[GLOBAL] 主题字体未锁定({tname})：{', '.join(bad_theme)}")
                    total_issues += 1

    previous = None
    repeat = review_count = spoken = 0
    tables, charts, clicks = [], [], []
    for idx, slide in enumerate(prs.slides, 1):
        review = []
        clicks.extend([idx] * len(slide._element.xpath("./p:timing//p:cTn[@nodeType='clickEffect']")))
        layout = body_layout(slide, W, H)
        repeat = repeat + 1 if layout and layout == previous else 1
        previous = layout
        if repeat >= 3:
            review.append(f"连续{repeat}页正文布局接近，检查是否适合连续比较")
        issues = []
        fonts = set()
        chars = 0
        min_pt = 999
        raw_nl_count = 0
        missing_ea_runs = 0
        for s in walk(slide.shapes):
            if s.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE:
                try:
                    if s.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
                        issues.append(f"违禁圆角卡片：{s.name}")
                except Exception:
                    pass
            if s.left is not None and s.width is not None:
                if s.left < -CM*0.05 or s.top < -CM*0.05 or s.left + s.width > W + CM*0.05 or s.top + s.height > H + CM*0.05:
                    issues.append(f"元素越界：{s.name}")

            # Chart-specific OOXML font & data-label collision audit
            if getattr(s, "has_chart", False) and s.has_chart:
                charts.append(idx)
                cs = s.chart._chartSpace
                bad_chart_ea = [
                    d for d in cs.findall(f".//{qn('a:defRPr')}")
                    if d.find(qn("a:ea")) is None or not d.find(qn("a:ea")).get("typeface")
                ]
                if bad_chart_ea:
                    issues.append(f"图表缺少东亚字体a:ea({s.name}：{len(bad_chart_ea)}处，PowerPoint会回退宋体)")
                bc = cs.find(f".//{qn('c:barChart')}")
                if bc is not None:
                    plot = s.chart.plots[0]
                    n_ser = max(1, len(list(plot.series)))
                    n_cat = max(1, len(list(plot.categories)))
                    gw_el = bc.find(qn("c:gapWidth"))
                    ov_el = bc.find(qn("c:overlap"))
                    gw = int(gw_el.get("val")) if (gw_el is not None and gw_el.get("val")) else 150
                    ov = int(ov_el.get("val")) if (ov_el is not None and ov_el.get("val")) else 0
                    dl_dr = cs.find(f".//{qn('c:dLbls')}//{qn('a:defRPr')}")
                    dl_pt = float(dl_dr.get("sz")) / 100.0 if (dl_dr is not None and dl_dr.get("sz")) else 12.0
                    nf_el = cs.find(f".//{qn('c:dLbls')}/{qn('c:numFmt')}")
                    nf = nf_el.get("formatCode") if (nf_el is not None and nf_el.get("formatCode")) else "0"
                    suf = nf.split('"')[1] if '"' in nf and len(nf.split('"')) >= 2 else ""
                    dec = 1 if "0.0" in nf else 0
                    chart_w_cm = s.width / CM
                    plot_w_cm = chart_w_cm * 0.86
                    slot_w = plot_w_cm / n_cat
                    ov_gap = max(0.0, -ov / 100.0)
                    bar_w = slot_w / (n_ser + max(0, n_ser - 1) * ov_gap + gw / 100.0)
                    center_d = bar_w * (1.0 + ov_gap)
                    vals = [f"{float(v):.{dec}f}{suf}" for ser in plot.series for v in ser.values if v is not None]
                    longest = max(vals, key=len) if vals else ""
                    em = sum(
                        0.32 if ch in ".,:" else (0.95 if ch == "%" else (0.64 if ord(ch) < 128 else 1.04))
                        for ch in longest
                    ) * 1.04
                    est_lw = em * dl_pt * 0.0352778 * 1.08
                    if n_ser >= 2 and (est_lw > bar_w * 1.02 or est_lw + 0.15 > center_d):
                        issues.append(f"图表数据标签过宽易重叠({s.name}：'{longest}'≈{est_lw:.2f}cm vs 柱宽{bar_w:.2f}cm/中心距{center_d:.2f}cm)")

            tfs = []
            if s.has_text_frame:
                tfs.append((s.text_frame, s.name))
            if getattr(s, 'has_table', False) and s.has_table:
                tables.append(idx)
                for row in s.table.rows:
                    for cell in row.cells:
                        tfs.append((cell.text_frame, s.name))
            for tf, sname in tfs:
                full = '\n'.join(p.text.replace('\x0b', '\n') for p in tf.paragraphs)
                if not full.strip():
                    continue
                chars += len(full.replace('\n', '').strip())
                for p in tf.paragraphs:
                    for t_el in p._p.findall(f".//{qn('a:t')}"):
                        if t_el.text and "\n" in t_el.text:
                            raw_nl_count += 1
                    for r in p.runs:
                        if r.text.strip():
                            rPr = r._r.find(qn("a:rPr"))
                            if rPr is None or rPr.find(qn("a:ea")) is None or not rPr.find(qn("a:ea")).get("typeface"):
                                missing_ea_runs += 1
                            if rPr is not None and rPr.find(qn("a:hlinkClick")) is not None:
                                issues.append(f"存在超链接(PowerPoint会变蓝字下划线，建议改用纯文本)：{sname}")
                            if r.font.name:
                                fonts.add(r.font.name)
                            if r.font.size:
                                pt = r.font.size.pt
                                is_photo_credit = ("PhotoCredit" in sname or "ImgCredit" in sname)
                                if not is_photo_credit:
                                    min_pt = min(min_pt, pt)
                                min_allowed = 8.5 if is_photo_credit else 13.0
                                if pt < min_allowed:
                                    issues.append(f"字号过小({pt}pt)：{sname}")
                for pat, msg in BANNED_TEXT:
                    if re.search(pat, full):
                        issues.append(f"{msg}（{sname}）")
        if raw_nl_count:
            issues.append(f"存在原始\\n换行({raw_nl_count}处，PowerPoint会误加段后距，必须改用<a:br/>)")
        if missing_ea_runs:
            issues.append(f"文本缺少东亚字体a:ea({missing_ea_runs}处)")
        for bar_name in detect_left_accent_bars(slide, H):
            issues.append(f"违禁侧边强调色竖条：{bar_name}")
        for txt_name, bg_name in detect_animated_static_backdrop(slide):
            review.append(f"动画对象 {txt_name} 下方存在未动画底框 {bg_name}，放映前会先露空框，建议改用 add_callout()")
        card_n = detect_card_grid(slide, H)
        if card_n >= 3:
            review.append(f"疑似模板化等宽卡片阵列（{card_n}张），建议改用开放式无框排布")

        notes_len = len("".join(spoken_text(slide).split()))
        if slide._element.get("show", "1").lower() not in ("0", "false", "off"):
            spoken += notes_len

        ws_str = ""
        if idx <= len(pngs) and os.path.isfile(pngs[idx-1]):
            gray = _gray(pngs[idx - 1])
            tg, bg, ws = vertical_balance(gray)
            ws_str = f"  上空:{tg*100:2.0f}% 下空:{bg*100:2.0f}% 留白:{ws*100:.0f}%"
            if idx > 1 and bg > 0.28 and bg > tg * 2.0 + 0.08:
                issues.append(f"上重下空（上{tg*100:.0f}% vs 下{bg*100:.0f}%，应垂直居中或放大字号）")
            if ws < 0.35 and idx > 1:
                review.append(f"检查图片占比与留白（留白率仅 {ws*100:.0f}%）")

            stats = horizontal_balance(gray)
            if stats:
                left, right, center = stats
                ws_str += f" 左空:{left:.0%} 右空:{right:.0%}"
                label = side_review(stats)
                titles = [s.text.strip() for s in slide.shapes if s.has_text_frame and s.top < H*.14]
                # A reference list and a table have a natural ragged edge.
                if (label and idx > 1 and not any(t.startswith(("参考文献", "引用文献")) for t in titles)
                        and not any(s.has_table for s in slide.shapes)):
                    review.append(label)
        elif png_dir:
            issues.append("缺少本页渲染图")
        total_issues += len(issues)
        status = " | ".join(issues) if issues else ("请目视复核" if review else "OK")
        print(f"P{idx:02d} | 字数:{chars:3d} | 最小字:{min_pt:4.0f}pt | 备注:{notes_len:3d}字{ws_str} | 字体:{','.join(sorted(fonts))} | {status}")

        if review:
            review_count += len(review)
            print(f"  P{idx:02d} 目视复核 | " + " | ".join(review))
    if not args.sample:
        for message in editorial_review(prs):
            print("整稿复核 |", message)
            review_count += 1
        photos, _ = content_pages(prs)
        print("正文照片", len(photos), " ".join(f"P{i:02d}" for i in photos))
        if args.no_photo or args.no_table:
            print("本次明确豁免", "照片" if args.no_photo else "", "表格" if args.no_table else "")
    for label, pages in (("原生表格", tables), ("原生图表", charts), ("点击效果", clicks)):
        locations = " ".join(f"P{i:02d}" for i in pages)
        print(f"{label} {len(pages)} {locations}".rstrip())
    if args.minutes is not None:
        duration = spoken / args.cpm
        status = "建议缩短讲稿" if duration > args.minutes else "请用试讲核对"
        if duration < args.minutes * .65:
            status = "明显短于计划，请核对讲解深度与停顿"
            review_count += 1
        print(f"讲稿估时 {duration:.2f} 分钟（{spoken} 字 / {args.cpm:g} 字每分），净时限 {args.minutes:g} 分钟，{status}")
    print(f"\n总提示数：{total_issues}（另有 {review_count} 项建议需人工复核）")
    if args.record:
        workflow.record_check(root, pptx_path, total_issues, review_count, bool(png_dir))
    return 1 if total_issues else 0


if __name__ == "__main__":
    import sys
    if hasattr(sys.stdout, "reconfigure") and not sys.stdout.isatty():
        sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
