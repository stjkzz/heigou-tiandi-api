# -*- coding: utf-8 -*-
"""
Word 数学题转 PPT 一键脚本 (Linux 适配版)
基于 v9 动态主题适应版修改，适配 Linux 环境：
  - 移除 Windows 专属 API (os.startfile, PowerShell)
  - 公式矢量图改用 Pillow + ImageMagick 转换
  - 字体回退到 Linux 常见中文字体
  - 移除交互式暂停，改为日志输出

依赖：pandoc、marpc-cli、Pillow
可选：libreoffice (用于 .doc 格式转换)

用法：python3 word2ppt_linux.py [Word文件路径]
      不带参数则自动搜索当前目录的 .docx 文件
"""
import os, re, sys, glob, math, colorsys, subprocess, logging, shutil

# 支持命令行传入文件路径，否则在脚本所在目录搜索
# 也支持被外部模块导入时通过全局变量设置
if len(sys.argv) > 1 and os.path.isfile(sys.argv[1]):
    WORD_FILE = os.path.abspath(sys.argv[1])
    WORK_DIR = os.path.dirname(WORD_FILE)
else:
    WORK_DIR = os.path.dirname(os.path.abspath(__file__))
    WORD_FILE = None

os.chdir(WORK_DIR)

logging.basicConfig(level=logging.INFO,
                    format='%(asctime)s - %(levelname)s - %(message)s')

# ==================== 可改配置 ====================
COVER_IMAGE = 'cover-bg.jpg'
COVER_TITLE_KEYS = ('标题', '课题', '题目')
REMOVE_TITLE_LINE = True
COVER_TITLE_SIZE = '62px'
COVER_MASK = 'rgba(0,0,0,0.28)'
COVER_SUBTITLE = ''

ADAPTIVE = True
MIN_SAT  = 0.15
DEFAULT_THEME = "橙色系"

THEME_PRESETS = {
    "绿色系": {"mood": "春天/生机", "hue": 120, "grad": ["#4CAF50", "#2E7D32"], "bg": "#E8F5E9"},
    "蓝色系": {"mood": "海洋/冷静", "hue": 200, "grad": ["#2196F3", "#1565C0"], "bg": "#E3F2FD"},
    "红色系": {"mood": "热情/活力", "hue": 0,   "grad": ["#F44336", "#D32F2F"], "bg": "#FFEBEE"},
    "黄色系": {"mood": "温暖/明亮", "hue": 50,  "grad": ["#FFC107", "#F57C00"], "bg": "#FFF8E1"},
    "紫色系": {"mood": "神秘/优雅", "hue": 290, "grad": ["#7B1FA2", "#4A148C"], "bg": "#F3E5F5"},
    "白色系": {"mood": "清新/简约", "hue": None,"grad": ["#BDBDBD", "#757575"], "bg": "#FAFAFA"},
    "橙色系": {"mood": "活力/温暖", "hue": 30,  "grad": ["#FF9800", "#EF6C00"], "bg": "#FFF3E0"},
    "灰色系": {"mood": "沉稳/中性", "hue": None,"grad": ["#9E9E9E", "#616161"], "bg": "#F5F5F5"},
}

DEFAULT_PALETTE = {
    'LIGHT_BG': '#FDF8F3', 'BODY_TEXT': '#333333',
    'RULE_COLOR': '#D4622A', 'KP_COLOR': '#D4622A',
    'ACCENT_COLOR': '#C0522D', 'SECONDARY': '#888888',
    'GLOW': 'rgba(240, 168, 96, 0.18)', 'COVER_SUB': '#FFE0B2',
}

HEADER_TOP = 40; HEADER_H = 50; BODY_TOP = 120; SIDE = 60
KP_FALLBACK = '问题'
INVERT_FORMULA = False

# Linux 字体回退
LINUX_FONTS = {
    'serif': ['"Noto Serif CJK SC"', '"WenQuanYi Micro Hei"', '"Droid Sans Fallback"', 'serif'],
    'sans':  ['"Noto Sans CJK SC"', '"WenQuanYi Zen Hei"', '"Droid Sans Fallback"', 'sans-serif'],
}
# =================================================


def _hex_to_rgb(hx):
    hx = hx.lstrip('#')
    return tuple(int(hx[i:i+2], 16) for i in (0, 2, 4))

def _rgb_to_hex(rgb):
    return '#%02X%02X%02X' % tuple(max(0, min(255, int(round(c)))) for c in rgb)

def _mix(hx1, hx2, t):
    a, b = _hex_to_rgb(hx1), _hex_to_rgb(hx2)
    return _rgb_to_hex(tuple(a[i] + (b[i] - a[i]) * t for i in range(3)))


def theme_to_palette(name):
    th = THEME_PRESETS[name]
    main_c, dark_c, bg = th['grad'][0], th['grad'][1], th['bg']
    glow_rgb = _hex_to_rgb(main_c)
    pal = dict(DEFAULT_PALETTE)
    pal['LIGHT_BG']     = bg
    pal['RULE_COLOR']   = dark_c
    pal['KP_COLOR']     = dark_c
    pal['ACCENT_COLOR'] = dark_c
    pal['BODY_TEXT']    = '#333333'
    pal['SECONDARY']    = _mix(dark_c, '#FFFFFF', 0.55)
    pal['GLOW']         = 'rgba(%d, %d, %d, 0.18)' % (glow_rgb[0], glow_rgb[1], glow_rgb[2])
    pal['COVER_SUB']    = _mix(main_c, '#FFFFFF', 0.55)
    return pal


def analyze_cover_theme(path):
    try:
        from PIL import Image
    except ImportError:
        logging.error("色彩分析失败：未安装 Pillow。请执行: pip3 install Pillow")
        return DEFAULT_THEME, theme_to_palette(DEFAULT_THEME)
    try:
        img = Image.open(path).convert('RGB')
        img.thumbnail((150, 150))
        pixels = list(img.getdata())
    except Exception as e:
        logging.error("封面图读取异常: %s" % e)
        return DEFAULT_THEME, theme_to_palette(DEFAULT_THEME)

    hue_weights = {}
    sat_sum = cnt = 0.0
    for r, g, b in pixels:
        h, s, v = colorsys.rgb_to_hsv(r / 255.0, g / 255.0, b / 255.0)
        sat_sum += s; cnt += 1
        if s < MIN_SAT or v < 0.10:
            continue
        deg = int(h * 360)
        hue_weights[deg] = hue_weights.get(deg, 0) + (s * v)
    avg_sat = sat_sum / max(1, cnt)

    if not hue_weights:
        corner = img.getpixel((0, 0))
        bright = sum(corner) / 3 > 200
        name = "白色系" if bright else "灰色系"
        logging.info("封面为低饱和图 -> 匹配主题「%s」" % name)
        return name, theme_to_palette(name)

    dominant_hue = max(hue_weights, key=hue_weights.get)
    candidates = [(n, t['hue']) for n, t in THEME_PRESETS.items() if t['hue'] is not None]
    def hue_dist(a, b):
        d = abs(a - b) % 360
        return min(d, 360 - d)
    matched = min(candidates, key=lambda x: hue_dist(dominant_hue, x[1]))[0]
    logging.info("封面主色相: %d° 饱和度: %.2f -> 匹配「%s」(%s)"
                 % (dominant_hue, avg_sat, matched, THEME_PRESETS[matched]['mood']))
    return matched, theme_to_palette(matched)


def build_palette(cover_img):
    if not (ADAPTIVE and cover_img):
        if ADAPTIVE and not cover_img:
            logging.warning("未找到封面图 %s，使用默认配色" % COVER_IMAGE)
        return dict(DEFAULT_PALETTE)
    name, pal = analyze_cover_theme(cover_img)
    print('  [主题] 匹配预设「%s」，套用 %s 色调' % (name, THEME_PRESETS[name]['mood']))
    return pal


def base_css(P):
    serif = ', '.join(LINUX_FONTS['serif'])
    sans = ', '.join(LINUX_FONTS['sans'])
    return (
        '  section {\n'
        '    font-family: ' + serif + ';\n'
        '    font-size: 30px; line-height: 1.7;\n'
        '    background-color: ' + P['LIGHT_BG'] + ';\n'
        '    background-image:\n'
        '      linear-gradient(to bottom, ' + P['GLOW'] + ' 0%, transparent 22%),\n'
        '      linear-gradient(to top, rgba(44, 62, 80, 0.06) 0%, transparent 18%);\n'
        '    background-repeat: no-repeat;\n'
        '    color: ' + P['BODY_TEXT'] + ';\n'
        '  }\n'
        '  section h1, section h2, section h3 { font-family: ' + sans + '; }\n'
        '  section h2 {\n'
        '    position: absolute; top: ' + str(HEADER_TOP) + 'px; left: ' + str(SIDE) + 'px;\n'
        '    right: ' + str(SIDE) + 'px; height: ' + str(HEADER_H) + 'px;\n'
        '    line-height: ' + str(HEADER_H) + 'px; font-size: 1.3em;\n'
        '    color: ' + P['KP_COLOR'] + '; border-bottom: 2px solid ' + P['RULE_COLOR'] + ';\n'
        '    margin: 0; padding: 0; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;\n'
        '  }\n'
        '  .content-box {\n'
        '    position: absolute; top: ' + str(BODY_TOP) + 'px; left: ' + str(SIDE) + 'px;\n'
        '    right: ' + str(SIDE) + 'px; bottom: 40px; overflow: hidden;\n'
        '  }\n'
        '  section::after { color: ' + P['SECONDARY'] + '; }\n'
        '  section img { vertical-align: middle; max-width: 92%; max-height: 6.3em; height: auto; }\n'
        '  blockquote { border-left: 4px solid ' + P['RULE_COLOR'] + '; margin-left: 0;\n'
        '    padding-left: 18px; color: ' + P['BODY_TEXT'] + '; font-size: 0.95em; }\n'
        '  blockquote p { color: ' + P['BODY_TEXT'] + '; }\n'
        '  strong, b { color: ' + P['ACCENT_COLOR'] + '; }\n'
    )

def cover_css(img, P):
    return (
        '  section.cover {\n'
        '    background-image: linear-gradient(' + COVER_MASK + ', ' + COVER_MASK + '), url("' + img + '");\n'
        '    background-size: cover; background-position: center; background-repeat: no-repeat;\n'
        '    display: flex; flex-direction: column; justify-content: center; align-items: center;\n'
        '    text-align: center;\n'
        '  }\n'
        '  section.cover h1 { font-family: ' + ', '.join(LINUX_FONTS['sans']) + '; font-size: ' + COVER_TITLE_SIZE + ';\n'
        '    font-weight: bold; color: #FFFFFF; text-shadow: 0 2px 5px rgba(0,0,0,0.3); margin: 0; line-height: 1.35; }\n'
        '  section.cover .cover-sub { font-family: ' + ', '.join(LINUX_FONTS['serif']) + '; font-size: 26px;\n'
        '    color: ' + P['COVER_SUB'] + '; text-shadow: 0 1px 4px rgba(0,0,0,0.35); letter-spacing: 2px; margin-top: 22px; }\n'
    )

def build_frontmatter(P, extra_css=''):
    return ('---\nmarp: true\ntheme: default\npaginate: true\nstyle: |\n'
            + base_css(P) + extra_css + '---\n\n')


def find_word_file():
    if WORD_FILE and os.path.isfile(WORD_FILE):
        return os.path.basename(WORD_FILE)
    files = [f for f in glob.glob('*.docx') if not f.startswith('~$')]
    if not files:
        print('[错误] 当前文件夹下找不到 .docx 文件!')
        sys.exit(1)
    if len(files) == 1:
        return files[0]
    print('检测到多个 Word 文件:')
    for i, f in enumerate(files, 1):
        print('  [%d] %s' % (i, f))
    while True:
        s = input('请输入要转换的文件编号: ').strip()
        if s.isdigit() and 1 <= int(s) <= len(files):
            return files[int(s) - 1]

def find_cover_image():
    # 动态检查当前 COVER_IMAGE 值（可能被外部修改）
    cover = globals().get('COVER_IMAGE', 'cover-bg.jpg')
    if os.path.isfile(cover):
        return cover
    for f in sorted(glob.glob('cover*.*') + glob.glob('封面*.*')):
        if f.lower().endswith(('.png', '.jpg', '.jpeg')):
            return f
    return None

def extract_title(lines):
    keys = '|'.join(re.escape(k) for k in COVER_TITLE_KEYS)
    pat = re.compile(r'^\s*(?:#{1,6}\s*)?[*_]*\s*(' + keys + r')\s*[:：]\s*(.+?)\s*[*_]*\s*$')
    for i, ln in enumerate(lines):
        m = pat.match(ln)
        if m:
            title = re.sub(r'[*_`]+', '', m.group(2)).strip()
            if title:
                return title, i
    return None, -1

def build_cover(title):
    md = '<!-- _class: cover -->\n<!-- _paginate: false -->\n\n# ' + title + '\n'
    if COVER_SUBTITLE:
        md += '\n<div class="cover-sub">' + COVER_SUBTITLE + '</div>\n'
    return md + '\n---\n\n'


HEADING_PAT = re.compile(r'^\s*##\s+(.*\S)\s*$')
KP_PAT = re.compile(r'^\s*[*_]{0,2}\s*知识点\s*[*_]{0,2}\s*[:：]\s*(.+?)\s*[*_]{0,2}\s*$')
PROBLEM_PAT = re.compile(r'^\s*\d{1,2}\s*\\?\s*[\.、．]')

def split_by_heading(lines):
    if not any(HEADING_PAT.match(ln) for ln in lines):
        return [], None
    pages, cur, preamble = [], None, []
    for ln in lines:
        m = HEADING_PAT.match(ln)
        if m:
            if cur:
                pages.append(cur)
            heading = re.sub(r'[*_`]+', '', m.group(1)).strip() or KP_FALLBACK
            cur = (heading, [])
        elif cur is not None:
            cur[1].append(ln)
        else:
            preamble.append(ln)
    if cur:
        pages.append(cur)
    return pages, preamble

def split_problem_pages(lines):
    p_idx = next((i for i, ln in enumerate(lines) if PROBLEM_PAT.match(ln)), None)
    k_idx = next((i for i, ln in enumerate(lines) if KP_PAT.match(ln)), None)
    kp_first = (k_idx is not None and p_idx is not None and k_idx < p_idx)
    pages, pending, cur, preamble = [], [], None, []
    for ln in lines:
        m_kp = KP_PAT.match(ln)
        if PROBLEM_PAT.match(ln):
            if cur:
                pages.append(cur)
            cur = {'kp': list(pending), 'body': [ln]}; pending = []
        elif m_kp:
            if kp_first or cur is None:
                pending.append(m_kp.group(1).strip())
            else:
                cur['kp'].append(m_kp.group(1).strip())
        elif cur:
            cur['body'].append(ln)
        else:
            preamble.append(ln)
    if cur:
        pages.append(cur)
    if pending:
        if pages:
            pages[-1]['kp'].extend(pending)
        else:
            preamble.extend('知识点：' + t for t in pending)
    out = []
    for i, pg in enumerate(pages, 1):
        heading = '；'.join(pg['kp']) if pg['kp'] else '%s%d' % (KP_FALLBACK, i)
        out.append((heading, pg['body']))
    return out, preamble


def convert_media(media_dir):
    """Linux 版公式转换：优先用 ImageMagick，后备 Pillow"""
    if not os.path.isdir(media_dir):
        return
    print('正在把公式矢量图重绘为高清 PNG ...')

    remaining = [f for f in os.listdir(media_dir)
                 if f.lower().endswith(('.wmf', '.emf'))]
    if not remaining:
        print('  没有需要转换的矢量图')
        return

    # 尝试 ImageMagick (convert)
    has_im = shutil.which('convert') is not None
    if has_im:
        for name in remaining:
            src = os.path.join(media_dir, name)
            dst = os.path.splitext(src)[0] + '.png'
            try:
                # 放大4倍，白色背景
                cmd = ['convert', src, '-density', '300', '-resize', '400%',
                       '-background', 'white', '-flatten', dst]
                if INVERT_FORMULA:
                    cmd = ['convert', src, '-density', '300', '-resize', '400%',
                           '-negate', '-background', 'white', '-flatten', dst]
                subprocess.run(cmd, check=True, capture_output=True)
                print('  [OK] %s' % name)
            except Exception as e:
                logging.warning("ImageMagick 转换失败 %s: %s" % (name, e))

    # 后备：Pillow
    remaining = [f for f in os.listdir(media_dir)
                 if f.lower().endswith(('.wmf', '.emf'))
                 and not os.path.exists(os.path.splitext(f)[0] + '.png')]
    if not remaining:
        return

    try:
        from PIL import Image, ImageOps
    except ImportError:
        logging.warning("尚有 %d 个公式未转换，且未安装 Pillow。执行: pip3 install Pillow" % len(remaining))
        return

    for name in remaining:
        src = os.path.join(media_dir, name)
        dst = os.path.splitext(src)[0] + '.png'
        try:
            # Pillow 可能无法直接读取 wmf/emf，尝试用 ImageMagick 先转中间格式
            # 如果 ImageMagick 可用但上面失败了，这里也救不了
            img = Image.open(src)
            img = img.resize((img.width * 4, img.height * 4), Image.LANCZOS)
            if INVERT_FORMULA:
                img = img.convert('RGB')
                img = ImageOps.invert(img)
            img.save(dst, 'PNG')
            print('  [OK-后备] %s' % name)
        except Exception as e:
            logging.error("公式转换失败 %s: %s" % (name, e))


def build_body(md):
    md = re.sub(r'\.(wmf|emf)\)', '.png)', md, flags=re.IGNORECASE)
    md = re.sub(r'(!\[[^\]]*\]\([^)]+\))\s*\{[^}]*\}', r'\1', md)
    split_pages, preamble = split_by_heading(md.split('\n'))
    if split_pages:
        print('  分页模式: 按「##」标题切页, 共 %d 页' % len(split_pages))
    else:
        logging.warning("文档中未发现「## 」标题, 回退按题号自动切页")
        split_pages, preamble = split_problem_pages(md.split('\n'))
    pages = []
    for heading, body_lines in split_pages:
        page = ['## ' + heading, '', '<div class="content-box">', ''] + body_lines + ['', '</div>']
        pages.append('\n'.join(page))
    body = '\n\n---\n\n'.join(pages) + '\n'
    pre = '\n'.join(preamble or []).strip()
    if pre:
        body = pre + '\n\n---\n\n' + body
    return re.sub(r'^(---\s*\n)+', '', body)


def check_dependencies():
    """检查必要依赖是否安装"""
    missing = []
    if shutil.which('pandoc') is None:
        missing.append('pandoc')
    if shutil.which('marp') is None:
        missing.append('marp-cli (npm install -g @marp-team/marp-cli)')
    if missing:
        print('[错误] 缺少必要依赖: %s' % ', '.join(missing))
        print('请安装:')
        print('  sudo apt-get install pandoc')
        print('  npm install -g @marp-team/marp-cli')
        sys.exit(1)


def main():
    check_dependencies()

    word_file = find_word_file()
    print('[1/5] 检测到 Word 文件: %s' % word_file)
    stem = os.path.splitext(word_file)[0]
    out_ppt = stem + '_课件.pptx'

    print('[2/5] 提取 Word 内容 (pandoc) ...')
    subprocess.run(['pandoc', word_file, '-t', 'markdown', '-o', 'temp_slides.md',
                    '--extract-media=media'], check=True)

    convert_media(os.path.join('media', 'media'))

    print('[3/5] 识别封面图 / 标题, 匹配预设主题 ...')
    with open('temp_slides.md', 'r', encoding='utf-8') as f:
        content = f.read()
    lines = content.split('\n')

    cover_img = find_cover_image()
    title, t_idx = extract_title(lines)
    PAL = build_palette(cover_img)

    cover_md, extra_css = '', ''
    if cover_img:
        if not title:
            title = stem
            print('  [提示] Word 里没有「标题：」, 封面大标题改用文件名: %s' % title)
        extra_css = cover_css(cover_img, PAL)
        cover_md = build_cover(title)
        print('  封面背景图: %s\n  封面大标题: %s' % (cover_img, title))
        if REMOVE_TITLE_LINE and t_idx >= 0:
            del lines[t_idx]
            content = '\n'.join(lines)
    else:
        print('  [提示] 没有 %s, 本次不生成封面页' % COVER_IMAGE)

    print('[4/5] 分页(## 即一页)并注入主题配色 ...')
    content = build_frontmatter(PAL, extra_css) + cover_md + build_body(content)
    with open('temp_slides.md', 'w', encoding='utf-8') as f:
        f.write(content)

    print('[5/5] 生成 PPT (marp) ...')
    subprocess.run(['marp', 'temp_slides.md', '--pptx', '--allow-local-files', '-o', out_ppt],
                   check=True)

    # 清理临时文件
    if os.path.exists('temp_slides.md'):
        os.remove('temp_slides.md')

    print('[完成] 生成成功: %s' % out_ppt)
    print('文件位置: %s' % os.path.abspath(out_ppt))

    # 清理 media 临时目录
    if os.path.exists('media'):
        shutil.rmtree('media', ignore_errors=True)
    
    # Linux: 用 xdg-open 打开所在目录（如果可用）
    if shutil.which('xdg-open'):
        try:
            subprocess.run(['xdg-open', '.'], check=False)
        except Exception:
            pass


if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        logging.exception('[错误] 脚本运行失败')
        print('[错误] %s' % e)
        sys.exit(1)
