# -*- coding: utf-8 -*-
"""deck.py —— 用 PowerPoint COM 拼组会 PPT，图以 **OLE 对象**嵌入（双击能回到 Origin）"""
import os
import shutil
import subprocess
import tempfile
import time

EXIT_OK, EXIT_ERR, EXIT_NO_DECK = 0, 1, 4


def _running():
    """tasklist 的原始输出（小写），用来判断 PowerPoint 还在不在"""
    try:
        # errors='replace'：中文 tasklist 表头是 GBK（UTF-8 模式会炸读取线程，见 runner.py）
        r = subprocess.run(['tasklist'], capture_output=True, text=True, timeout=30,
                           errors='replace')
        return r.stdout.lower()
    except Exception:
        return ''

MSO_TEXT_HORZ = 1
ALIGN = {'left': 1, 'center': 2, 'right': 3}
# MsoVerticalAnchor：top=1, middle=3, bottom=4（**不是 2/3**，写错会静默变成顶对齐）
ANCHOR = {'top': 1, 'middle': 3, 'bottom': 4}
PP_LAYOUT_BLANK = 12
PP_SAVE_PPTX = 24
FIT_MAX = 3.0                 # 允许放大到填满格子，但别无限吹


def _pt(inches):
    return float(inches) * 72.0


# deck.layout 的出厂默认值（spec 里可以逐键覆盖，见 _layout 的合并规矩）
DECK_LAYOUT = {
    'header': {'xy': [0.635, 0.375], 'w': 4.0, 'h': 0.42,
               'font': {'name': 'Times New Roman', 'name_ea': '宋体', 'size': 18}},
    'tag': {'xy': [10.6, 0.28], 'w': 2.2, 'h': 0.72, 'align': 'right', 'wrap': False,
            'font': {'name': 'Arial', 'size': 14}},
    'content': {'l': 0.55, 'r': 12.78, 't': 1.00, 'b': 6.95},
    'gap': {'x': 0.30, 'y': 0.30},
    'caption': {'place': 'above', 'dx': 0.02, 'dy': 0.02,
                'font': {'name': 'Arial', 'size': 14}},
    'title': {'xy': [1.667, 0.281], 'w': 10.0, 'h': 2.611, 'align': 'center',
              'anchor': 'bottom',
              'font': {'name': 'Times New Roman', 'name_ea': '宋体', 'size': 48}},
    # 标题下面那行小字（用户那份里是 `@ 102PPMS`，28pt，中间空一行）——
    # 跟标题同一个文本框，靠**段落**字号区分
    'title_note_size': 28,
    'subtitle': {'xy': [1.838, 5.408], 'w': 10.0, 'h': 1.811,
                 'font': {'name': 'Times New Roman', 'name_ea': '宋体', 'size': 24}},
}


def _merge_layout(base, over):
    """把 spec 的 layout 片段盖在默认值上。**合并规矩（改了外观就变，动之前先看 selftest 的版式快照）**：

      · 几何键（`content` / `xy` / `w` / `h` / `gap` …）**逐键**补默认 ——
        spec 里只写 `content: {t: 1.28}` 也不会 KeyError；
      · `font` 片段**整块替换**（不逐键合并）—— 面板写的是 `font: {size: 18}`，
        我们**有意**让页眉/角标/图注沿用主题字体：用户手做的那份 pptx 里这几个文本框
        也没有指定字体（继承主题的等线）。要是改成逐键合并，默认里的
        `Times New Roman / 宋体` 会钻进来、把这三处字体整体换掉 —— 外观就变了。
        → 真想要别的字体，在 spec 里把 font 写全。

    （2026-10-12 复查：out_v2/out_v4 里那几处 rPr 没有 sz，不是没写进去 ——
      PowerPoint 保存时会把**等于继承默认值的格式省掉**，而恰好 size 18 就是
      PowerPoint 新建文本框的默认字号。可重跑的实验：`probes/p19_ppt_font_fmt.py`。）
    """
    if not isinstance(base, dict) or not isinstance(over, dict):
        return over if over is not None else base
    out = dict(base)
    for k, v in over.items():
        if k == 'font':
            out[k] = v                       # 整块替换，见 docstring
        else:
            out[k] = _merge_layout(base.get(k), v)
    return out


def _layout(plan):
    """把 spec 的 deck.layout 补上默认值"""
    return _merge_layout(DECK_LAYOUT, plan['deck'].get('layout') or {})


def _add_text(slide, text, spec, log=print):
    """按 layout 片段加一个文本框"""
    x, y = spec['xy']
    w = spec.get('w', 6.0)
    h = spec.get('h', 0.5)
    shp = slide.Shapes.AddTextbox(MSO_TEXT_HORZ, _pt(x), _pt(y), _pt(w), _pt(h))
    tf = shp.TextFrame
    if spec.get('wrap') is False:
        tf.WordWrap = 0
    tr = tf.TextRange
    # `\n` 当**换行（新段落）**：COM 里段落分隔是 `\r`，直接塞 `\n` 会变成一个怪字符。
    # 副标题要写成两行（`Jian Wang group` ⏎ 日期）就靠这个。
    tr.Text = str(text).replace('\n', '\r')
    f = spec.get('font') or {}
    if f.get('name'):
        tr.Font.Name = f['name']
    if f.get('name_ea'):
        try:
            tr.Font.NameFarEast = f['name_ea']
        except Exception:
            pass
    if f.get('size'):
        tr.Font.Size = f['size']
    if f.get('bold'):
        tr.Font.Bold = -1
    if spec.get('align'):
        tr.ParagraphFormat.Alignment = ALIGN[spec['align']]
    if spec.get('anchor'):
        tf.VerticalAnchor = ANCHOR[spec['anchor']]

    # ⚠ 必须在写完文字/字号之后再把几何**钉死**：AddTextbox 默认会把框缩到刚好包住文字
    # （实测 2.611 in 的标题框会被压成 0.909 in），框一缩，anchor='b' 就完全不起作用。
    try:
        tf.AutoSize = 0
    except Exception:
        pass
    shp.Left, shp.Top = _pt(x), _pt(y)
    shp.Width, shp.Height = _pt(w), _pt(h)
    return shp


def _cell_rect(lay, cols, rows, idx):
    """第 idx 个（行优先）格子在纸上的矩形，单位英寸 -> (left, top, w, h)"""
    c = lay['content']
    g = lay['gap']
    cw = (_pt(c['r']) - _pt(c['l']) - _pt(g['x']) * (cols - 1)) / cols / 72.0
    ch = (_pt(c['b']) - _pt(c['t']) - _pt(g['y']) * (rows - 1)) / rows / 72.0
    r_, c_ = divmod(idx, cols)
    left = c['l'] + c_ * (cw + g['x'])
    top = c['t'] + r_ * (ch + g['y'])
    return left, top, cw, ch


def _fit(shape, left, top, w, h, mode='fill', log=print):
    """把 OLE 形状按宽高比塞进格子并居中。

    mode='fill'    放大到刚好填满格子（默认）—— OLE 是矢量的，放大不糊，投影上讲更清楚
    mode='contain' 只缩不放（原脚本的行为，图小一点但绝不放大）
    """
    k = min(_pt(w) / shape.Width, _pt(h) / shape.Height)
    if mode == 'contain':
        k = min(k, 1.0)
    else:
        k = min(k, FIT_MAX)
    if abs(k - 1.0) > 1e-6:
        shape.LockAspectRatio = -1
        shape.Width = shape.Width * k
    shape.Left = _pt(left) + (_pt(w) - shape.Width) / 2
    shape.Top = _pt(top) + (_pt(h) - shape.Height) / 2


def _dispatch_ppt(log=print):
    """起 PowerPoint 的自动化实例；起不来就说人话、返回 None。

    （机器上装了 WPS 但没有 MS PowerPoint 是最常见的一种 —— COM 名字对不上，
    报出来的错是 `Invalid class string`，看的人一头雾水。）
    """
    try:
        # 本函数要用 win32com，就必须在**本函数内**import。
        # 别指望 build() / append() 里的局部 import —— 函数体内的 import 只在那一个
        # 函数的局部作用域绑定名字，不进模块全局，这里看不到（曾因此稳定报 NameError）。
        # import 放在 try 内：pywin32 真缺失时也要走下面的分支，而不是直接抛出去。
        import win32com.client
        return win32com.client.DispatchEx('PowerPoint.Application')
    except (ImportError, NameError) as e:
        # 这两种是「代码 / 依赖」问题，不是「没装 PowerPoint」——不能甩锅给 PowerPoint
        log('!! 起不了 PowerPoint：pywin32 缺失，或本模块的 import 写错了（跟 PowerPoint 无关）。')
        log(f'   原始错误：{type(e).__name__}: {e}')
        log('   查：origin-auto\\.venv 里有没有 pywin32；以及用到 win32com 的函数内是否都 import 了。')
        return None
    except Exception as e:
        log('!! 起不了 PowerPoint（要 MS PowerPoint，WPS 演示不算 —— 它不提供这套 COM）。')
        log(f'   原始错误：{type(e).__name__}: {e}')
        log('   只出 Origin 工程 + 图：加 --no-pptx（或 --stage origin）。')
        return None


def _draw_slide(pres, i, slide, s, lay, graphs, log=print):
    """画第 i 页（`i` 是它在演示文稿里的**真实页号**，贴 OLE 时要 GotoSlide 到它）。

    返回 `(贴上去的 OLE 图数, 没贴上的图数)`。title / text / graphs 三种页共用这个函数 ——
    全量生成和「追加新页」走的是同一段代码（不然两边版式一定会漂）。

    ⚠ 第二个返回值别扔：**少贴了图**是很能骗人的失败（页在、标题在，就是空的）。
      全量生成那条路由 `verify.check_pptx` 数 OLE 总数兜底；追加那条路靠它决定
      「这页干脆不放进去」（见 append 里的用法）。
    """
    n_ole = 0
    n_miss = 0
    if s['kind'] == 'title':
        if s.get('title'):
            shp = _add_text(slide, s['title'], lay['title'], log)
            if s.get('note'):
                # 空一行，再把 `@ 102PPMS` 那行单独调小（同一个文本框的第 3 段）
                tr = shp.TextFrame.TextRange
                tr.InsertAfter('\r\r' + str(s['note']))
                try:
                    tr.Paragraphs(3).Font.Size = lay['title_note_size']
                    tr.Paragraphs(3).Font.Name = lay['title']['font']['name']
                    tr.Paragraphs(3).Font.NameFarEast = lay['title']['font']['name_ea']
                except Exception as e:
                    log(f'    [警告] 标题副行字号没设上: {e}')
        if s.get('subtitle'):
            subtitle = dict(lay['subtitle'])
            if s.get('subtitle_align') == 'center':
                # Center the text box itself against the actual slide width;
                # paragraph alignment alone left the 10-inch box offset right.
                slide_width_in = float(pres.PageSetup.SlideWidth) / 72.0
                subtitle['xy'] = [
                    (slide_width_in - float(subtitle.get('w', 6.0))) / 2.0,
                    subtitle['xy'][1],
                ]
                subtitle['align'] = 'center'
            shp = _add_text(slide, s['subtitle'], subtitle, log)
            if s.get('subtitle_align') == 'center':
                # Explicitly set every paragraph after PowerPoint has created
                # the text frame, then read it back. Some COM builds silently
                # omit the formatting when assigned only on the whole range.
                tr = shp.TextFrame.TextRange
                for paragraph in range(1, tr.Paragraphs().Count + 1):
                    tr.Paragraphs(paragraph).ParagraphFormat.Alignment = ALIGN['center']
                    if tr.Paragraphs(paragraph).ParagraphFormat.Alignment != ALIGN['center']:
                        raise RuntimeError('封面 group 段落没有应用居中对齐')
    elif s['kind'] == 'text':
        sp = dict(lay['header'])
        sp['xy'] = s.get('xy') or sp['xy']
        sp['w'] = 6.0
        _add_text(slide, s['text'], sp, log)

    if s['kind'] == 'graphs':
        if s.get('header'):
            _add_text(slide, s['header'], lay['header'], log)
        if s.get('tag'):
            _add_text(slide, s['tag'], lay['tag'], log)

        cols, rows = s['grid']
        for k, it in enumerate(s['items']):
            from .diagnostics import checkpoint
            checkpoint()
            idx = (it['row'] - 1) * cols + (it['col'] - 1) \
                if it.get('row') and it.get('col') else k
            gp = graphs.get(it['graph'])
            if gp is None:
                log(f'    [警告] 拿不到图 {it["graph"]!r}，跳过')
                n_miss += 1
                continue
            gp.activate()
            gp.copy_page('OLE', ratio=100)
            try:
                # 先把视图翻到这页再贴 —— 贴的是**当前显示**的那一页。
                # 没有窗口时（别人的 pptx 用 WithWindow=0 打开）这句会报，忽略即可：
                # 下面那句是显式往这一页的 Shapes 里贴。
                pres.Windows(1).View.GotoSlide(i)
            except Exception:
                pass
            slide.Shapes.Paste()
            shp = slide.Shapes(slide.Shapes.Count)
            left, top, w, h = _cell_rect(lay, cols, rows, idx)
            _fit(shp, left, top, w, h, mode=lay.get('fit', 'fill'), log=log)
            n_ole += 1
            if it.get('caption'):
                cap = dict(lay['caption'])
                place = cap.get('place', 'above')
                if place == 'on_top':
                    # 参考件里图注是**居中压在图的上沿**（框顶 = 图的顶边），
                    # 左右各留一点余量，视觉上像图的标题
                    cap['w'] = 1.6
                    cap['align'] = 'center'
                    cy = top - 0.06
                    cx = left + (w - cap['w']) / 2.0
                else:
                    cap['w'] = 3.0
                    if place == 'below':
                        cy = top + h + cap.get('dy', 0.02)
                    elif place == 'inside_top_left':
                        cy = top + cap.get('dy', 0.02)
                    else:
                        cy = top - 0.30
                    cx = left + cap.get('dx', 0.02)
                cap['xy'] = [cx, cy]
                _add_text(slide, it['caption'], cap, log)
        # 这一页认哪个文件夹 —— 写进**备注**，以后追加时靠它认重（版面上看不出来）
        try:
            slide.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = marker_text(s)
        except Exception as e:
            log(f'    [警告] 第 {i} 页的备注没写上（追加时认不出这页）: {e}')
    return n_ole, n_miss


def _no_space_tmp_root():
    """PowerPoint SaveAs 的临时目录不能带空格。

    `%TEMP%` 在有些机器上是 `C:\\Users\\Zhang San\\AppData\\Local\\Temp`，
    SaveAs 会直接报「储存此文件时发生错误」。优先用 ProgramData / Windows\\Temp，
    再退回短路径；都失败才用默认 temp。
    """
    import tempfile
    for cand in (r'C:\ProgramData\txt2deck_tmp',
                 r'C:\Windows\Temp\txt2deck_tmp'):
        try:
            os.makedirs(cand, exist_ok=True)
            if os.access(cand, os.W_OK):
                return cand
        except OSError:
            continue
    d = tempfile.gettempdir()
    if ' ' in d:
        try:
            import ctypes
            buf = ctypes.create_unicode_buffer(260)
            if ctypes.windll.kernel32.GetShortPathNameW(d, buf, 260):
                return buf.value
        except Exception:
            pass
    return d


def build(plan, graphs, out_path, log=print, force=False, spec_path=None):
    """graphs: {图名: GPage}（由 runner 在同一次 Origin 会话里传进来）"""
    import win32com.client

    lay = _layout(plan)
    slides_plan = plan['slides']
    size = plan['deck'].get('slide_size_in') or [13.333, 7.5]

    log('')
    log('=' * 78)
    log('5/5  PPT（OLE 嵌入）')
    log('=' * 78)

    if os.path.exists(out_path):
        if not force:
            log(f'!! 已存在，拒绝覆盖: {out_path}')
            return EXIT_ERR
        # ⚠ **不提前删旧的**：新的 pptx 先写到系统临时目录、最后一步 `_land` 才替换
        #   （os.replace / 拷贝都会覆盖）。提前删的话，「贴到一半被杀 / OLE 贴不上」
        #   就会把上一版的 pptx 也一起毁掉（2026-10-12 p18 实测）。这里只确认它没被占着。
        from .runner import file_locked
        if file_locked(out_path):
            log(f'!! {os.path.basename(out_path)} 正被别的程序打开（WPS/PowerPoint），'
                f'没法覆盖 —— 先关掉它再来')
            return EXIT_ERR

    app = _dispatch_ppt(log)
    if app is None:
        # 没装 MS PowerPoint（或只有 WPS）：Origin 那半已经好了，按「PPT 跳过」返回 4，
        # 不要用 1，否则 bat/调用方会以为整次运行失败。
        return EXIT_NO_DECK
    pres = None
    try:
        app.Visible = True
        try:
            app.DisplayAlerts = 0
        except Exception:
            pass
        pres = app.Presentations.Add()
        pres.PageSetup.SlideWidth = _pt(size[0])
        pres.PageSetup.SlideHeight = _pt(size[1])

        # 先把所有页建出来（空白版式），再逐页贴图 —— 顺序不能反
        for _ in slides_plan:
            pres.Slides.Add(pres.Slides.Count + 1, PP_LAYOUT_BLANK)

        n_ole = 0
        n_miss = 0
        for i, s in enumerate(slides_plan, 1):
            got, miss = _draw_slide(pres, i, pres.Slides(i), s, lay, graphs, log)
            n_ole += got
            n_miss += miss
            log(f'    第 {i} 页 ok')
        if n_miss:
            # 少贴了图**照样存**（工程/图都在，重跑一次多半就好），但下面的
            # verify.check_pptx 数 OLE 总数会当场报出来 —— 别让它悄悄过去
            log(f'!! 有 {n_miss} 张图没贴上（下面自检会报）')

        # ⚠ PowerPoint 的 COM SaveAs 把路径当 **URL** 处理：文件名里有空格会被编码成 %20
        #   平铺的 job 名没空格所以一直没暴露，但结构树里 job.name 直接取自文件夹名。
        # ⚠ 2026-10-12 踩到第二层：**路径里只要有一段带空格，SaveAs 就直接失败**
        #   （`Presentation.SaveAs : PowerPoint 储存此文件时发生错误`），
        #   outdir 跟着带空格，于是 10 页都建好了却存不下来。
        #   办法：临时文件放**系统临时目录**（路径没空格），存好再搬回真名字。
        from .diagnostics import managed_ppt_temp
        tmp_dir = managed_ppt_temp(out_path)
        log(f'    PPT 临时文件：{tmp_dir}')
        tmp_path = os.path.join(tmp_dir, '_txt2deck_tmp.pptx')
        pres.SaveAs(tmp_path, PP_SAVE_PPTX)
        log(f'    已生成（{n_ole} 个 OLE 图, {len(slides_plan)} 页）')
    finally:
        try:
            if pres is not None:
                pres.Close()
        except Exception:
            pass
        try:
            app.Quit()
        except Exception:
            pass

    # ⚠ `app.Quit()` **不一定真把 POWERPNT 收掉** —— 实测它会把进程留着，
    #   于是产物文件被占住、改名失败，接着下一次跑也被它挡住。
    #   进这个函数之前已经确认过 PowerPoint 没开着，所以这里清掉的一定是我们自己起的那个。
    for _ in range(8):
        if 'powerpnt' not in _running():
            break
        time.sleep(0.7)
    if 'powerpnt' in _running():
        try:
            subprocess.run(['taskkill', '/F', '/IM', 'POWERPNT.EXE'],
                           capture_output=True, timeout=20)
            time.sleep(0.8)
            log('    清掉了自己起的 PowerPoint 进程')
        except Exception:
            pass

    # PowerPoint 放开了再改名。
    if not _land(tmp_path, out_path, tmp_dir, log):
        return EXIT_ERR
    log(f'    已保存 {out_path}')
    _cleanup_owner(out_path)

    # ---------- 自检 ----------
    from . import verify
    problems = verify.check_pptx(out_path, plan, log=log)
    if problems:
        log('!! PPT 自检没过:')
        for p in problems:
            log('   ', p)
        return 3
    log('    PPT 自检通过 ✓')
    return EXIT_OK


def _land(tmp_path, out_path, tmp_dir, log=print):
    """把临时文件搬到最终位置（PowerPoint 放手之前会一直失败，所以带重试）。

    重试窗口给足：OLE 对象多的时候 Quit 之后文件句柄不是立刻释放的，
    这里短了就会出现「产物名字是 _txt2deck_tmp.pptx」这种莫名其妙的结果。
    同一个盘才试 os.replace（跨盘它一定失败，别白等 10 秒）。
    """
    same_vol = (os.path.splitdrive(os.path.abspath(tmp_path))[0].lower()
                == os.path.splitdrive(os.path.abspath(out_path))[0].lower())
    renamed = False
    for _ in range(12 if same_vol else 0):
        try:
            os.replace(tmp_path, out_path)
            renamed = True
            break
        except OSError:
            time.sleep(0.8)

    if not renamed:
        # 改名要独占句柄，PowerPoint 有时几十秒都不放手；**拷贝只要读权限**，
        # 所以退一步用拷贝 —— 内容是对的。
        try:
            shutil.copy2(tmp_path, out_path)
            log('    （改用拷贝落地 —— 内容一样）')
        except Exception as e:
            log(f'!! 产物落不了地: {e}')
            log(f'   临时文件留在 {tmp_path}')
            return False
        try:                      # 能删就顺手删掉
            os.remove(tmp_path)
        except OSError:
            pass
    try:                          # 临时目录清掉（含上面没删掉的临时文件）
        shutil.rmtree(tmp_dir, ignore_errors=True)
    except Exception:
        pass
    return True


def _cleanup_owner(out_path):
    """PowerPoint 被 Quit 掉时会留下 ~$xxx.pptx 属主文件，顺手清掉（清不掉也无所谓）"""
    owner = os.path.join(os.path.dirname(out_path), '~$' + os.path.basename(out_path))
    if os.path.exists(owner):
        for _ in range(4):
            try:
                os.remove(owner)
                break
            except OSError:
                time.sleep(0.5)


# ------------------------------------------------------------------ 认页 / 追加

MARKER = 'txt2deck'


def page_keys(s):
    """一页的身份 = 页上那些图的**图键集合**（图键带文件夹路径，全局唯一）。

    为什么用图键：新组 → 新键 → 新页；已有文件夹里多测一个温度点 → IV 图名从
    `80 K` 变成 `120 K` → 也是新键 → 也追加一页（正是「一边测一边整理」要的行为）。
    """
    return frozenset(it['graph'] for it in (s.get('items') or []))


def marker_text(s):
    """写进备注的内容：**第一行带个数**，后面几行是图键。

    ⚠ 备注页里除了我们写的正文，还有 PowerPoint 自己的**页码占位符**（`3` 这种）——
    不带个数的话会把页码也当成一个图键。另外整段文字在 XML 里可能是**一个 `<a:t>`**
    （带 `\r\n`），也可能是好几个，读的时候先拼起来按行切。
    """
    ks = sorted(page_keys(s))
    return f'{MARKER} {len(ks)}\n' + '\n'.join(ks)


def _texts_of_slide(path, idx):
    """Compatibility: idx is the slide part number, not presentation position."""
    from .pptxio import read_pages
    part = f'ppt/slides/slide{idx}.xml'
    page = next(p for p in read_pages(path) if p['part'] == part)
    return page['texts'], set(page['keys'])


def file_pages(path):
    """Read graph identity in actual PowerPoint playback order."""
    from .pptxio import read_pages
    return [(frozenset(p['keys']) if p['keys'] else None,
             frozenset(p['texts'])) for p in read_pages(path)]


def existing_pages(path, log=print):
    """(带标记的图键集合们, 靠文字认的集合们, 没标记的页数) —— 给人看/自检用"""
    by_keys, by_texts, n_unmarked = [], [], 0
    for keys, texts in file_pages(path):
        if keys:
            by_keys.append(keys)
        elif len(texts) >= 2:
            by_texts.append(texts)
            n_unmarked += 1
    return by_keys, by_texts, n_unmarked


def _lcs_match(plan_ids, file_ids, eq):
    """两边的最长公共子序列对齐 → `{计划下标: 文件下标}`（只含**对上了**的）

    逐张对不行：页序是通道优先，新加的组插在**中间**（它的 ch1 页要排在所有 ch2 页
    前面），从插入点开始整体错位。按文字一对一也不行：两张不同的页可能文字完全一样
    （`ch1 56V` 和另一组的 `ch2 56V` 页眉就是同一个串）。LCS 挑「对齐得最长」的配法，
    插入/删页都能顶住。
    """
    n, m = len(plan_ids), len(file_ids)
    dp = [[0] * (m + 1) for _ in range(n + 1)]
    for i in range(n - 1, -1, -1):
        row, nxt = dp[i], dp[i + 1]
        for j in range(m - 1, -1, -1):
            row[j] = dp[i + 1][j + 1] + 1 if eq(plan_ids[i], file_ids[j]) \
                else max(dp[i + 1][j], row[j + 1])
    pairs, i, j = {}, 0, 0
    while i < n and j < m:
        if eq(plan_ids[i], file_ids[j]) and dp[i][j] == dp[i + 1][j + 1] + 1:
            pairs[i] = j
            i += 1
            j += 1
        elif dp[i + 1][j] >= dp[i][j + 1]:
            i += 1
        else:
            j += 1
    return pairs


def page_identity(s):
    """计划里这一页的两套身份：图键集合 + （认不出标记时用的）文字集合。

    ⚠ 文字那套要把**多行文字按行拆开**：页眉的电流/电压是两行（`1 8 I` ⏎ `23V`），
    在 pptx 的 XML 里本来就是两个 `<a:t>` —— 拿整串去比永远对不上（踩过）。
    """
    txt = set()
    for t in [s.get('header'), s.get('tag')] + \
            [it['caption'] for it in (s.get('items') or []) if it.get('caption')]:
        if not t:
            continue
        for line in str(t).replace('\r\n', '\n').replace('\r', '\n').split('\n'):
            if line.strip():
                txt.add(line.strip())
    return page_keys(s), frozenset(txt)


def append(plan, graphs, out_path, log=print, dry=False):
    """往**已有** pptx 里追加「还没有的页」。已有页一根汗毛都不动。

    认重按 `page_identity`：优先看图键（我们自己在备注里写的），
    没有标记的老文件退一步按页上的文字认（会日志里说一声）。
    """
    if not os.path.exists(out_path):
        log(f'!! 没有可追加的文件: {out_path}')
        return EXIT_ERR, []
    lay = _layout(plan)
    plan_pages = [s for s in plan['slides'] if s['kind'] == 'graphs']
    by_keys, by_texts, n_unmarked = existing_pages(out_path)
    if n_unmarked:
        log(f'    [提示] 有 {n_unmarked} 页没有 txt2deck 标记（手工做的/老版本生成的），'
            f'按页上的文字认重 —— 页眉电压写法跟人家不一样时可能重复追加，完事核一眼')

    # 认重：把「计划页」和「文件里已有的页」做一次最长公共子序列对齐（见 _lcs_match）。
    # 有标记（我们自己生成的）时身份就是图键集合，本来就唯一；没标记的老文件
    # （手工做的 / 老版本产出的）退回按页上的文字认，会日志里说一声。
    file_ids = file_pages(out_path)

    def _eq(pi, fj):
        pk, pt = pi
        fk, ft = fj
        if not pk and not fk:
            return False
        if fk is not None and pk:
            return fk == pk
        if ft and pt:
            return ft == pt
        return False

    plan_ids = [page_identity(s) for s in plan_pages]
    pairs = _lcs_match(plan_ids, file_ids, _eq)
    # 顺序对齐没配上的，再按**身份**补一次（不要求顺序）：文件里的页序已经跟计划
    # 对不上时（老版本把新页一律甩到末尾就会这样），至少别把已有的页再贴一遍
    left = [j for j in range(len(file_ids)) if j not in set(pairs.values())]
    loose = []
    for i, s in enumerate(plan_pages):
        if i in pairs:
            continue
        k, t = plan_ids[i]
        for j in left:
            fk, ft = file_ids[j]
            if (fk is not None and k and fk == k) or (not fk and t and ft == t):
                pairs[i] = j
                left.remove(j)
                loose.append((i, j))
                break
    if loose:
        log(f'    [提示] 有 {len(loose)} 页在文件里的位置跟计划对不上（老版本产出的文件？），'
            f'按图键认出来跳过了 —— 以后新增的页会插到该在的位置，顺序会慢慢正过来')
    skipped = [s for i, s in enumerate(plan_pages) if i in pairs]
    # 新页**插到它该在的位置**，不是一律甩到末尾 —— 页序是通道优先，一个新组的
    # ch1 页要排在所有 ch2 页之前。随手加在末尾的话，文件里的页序会跟计划越走越远，
    # 下一次追加两边就对不齐了（这次就是这么踩到的）。
    # 插到「计划里排在它后面的第一张**已有页**」前面；后面没有已有页就放末尾。
    todo = []                      # [(插到第几页(1 起), 计划下标, 计划页)]，从后往前插
    n_file = len(file_ids)
    for i, s in enumerate(plan_pages):
        if i in pairs:
            continue
        after = [pairs[k] for k in pairs if k > i]
        at = (min(after) + 1) if after else (n_file + 1)
        todo.append((at, i, s))
    log(f'    已有 {len(by_keys)} 页（带标记）→ 跳过 {len(skipped)} 页，新增 {len(todo)} 页')
    for s in skipped:
        log(f'      ·  跳过：{sorted(page_keys(s))[:1]}')
    for at, _i, s in todo:
        log(f'      ＋ 新增（插到第 {at} 页）：{sorted(page_keys(s))}')
    if dry or not todo:
        return EXIT_OK, [s for _at, _i, s in todo]

    # ---- 真正动手：把原文件拷进临时目录再改（顺带绕开路径带空格那串坑）----
    import win32com.client
    from .diagnostics import managed_ppt_temp
    tmp_dir = managed_ppt_temp(out_path)
    tmp_in = os.path.join(tmp_dir, 'in.pptx')
    tmp_out = os.path.join(tmp_dir, 'out.pptx')
    shutil.copy2(out_path, tmp_in)

    app = _dispatch_ppt(log)
    if app is None:
        return EXIT_NO_DECK, todo
    pres = None
    n_ole = 0
    added = []
    try:
        app.Visible = True            # ⚠ 贴 OLE 要 GotoSlide，没窗口会报
        try:                          #   `DocumentWindows.Item : ... not in Index's valid range`（踩过）
            app.DisplayAlerts = 0
        except Exception:
            pass
        pres = app.Presentations.Open(tmp_in, ReadOnly=0, WithWindow=1)
        # 新页的版式**跟着已有的图页走**（人家的 pptx 里 layout 序号不一定是我们那个 12）
        tmpl_layout = None
        for i in range(1, min(pres.Slides.Count, 40) + 1):
            try:
                sl = pres.Slides(i)
                if sl.Shapes.Count >= 2 and sl.CustomLayout is not None:
                    tmpl_layout = sl.CustomLayout
                    break
            except Exception:
                continue
        # 从**后往前**插：插页会让后面的页号整体 +1，倒着来就不用补偿。
        # ⚠ 同一锚点的多张新页还要**按计划序倒着插**（排序键里的 -x[1]）：
        #   AddSlide 插到第 idx 页会把当前那页往后挤 —— 先插的先落地、后插的落到
        #   它**前面**，按计划正序插会整批倒过来（s2 追加段就这么反过：组 2 的页
        #   被甩到组 3 后面）。倒着插之后，同一批页在文件里的顺序 == 计划顺序。
        added = []
        for at, _i, s in sorted(todo, key=lambda x: (-x[0], -x[1])):
            idx = max(1, min(at, pres.Slides.Count + 1))
            try:
                if tmpl_layout is not None:
                    pres.Slides.AddSlide(idx, tmpl_layout)
                else:
                    pres.Slides.Add(idx, PP_LAYOUT_BLANK)
            except Exception as e:
                log(f'    [警告] 插页失败（退回空白版式加在末尾）: {e}')
                idx = pres.Slides.Count + 1
                pres.Slides.Add(idx, PP_LAYOUT_BLANK)
            got, miss = _draw_slide(pres, idx, pres.Slides(idx), s, lay, graphs, log)
            if miss:
                # 贴不上图的页**干脆不放进去了**：一页少几张图比少一页更坑
                # （打开看像成了、其实空着）。删掉它 → 下面的自检会报「仍缺这些页」
                # （退出码 3）→ 下次追加再把它们补上。
                # 删的是刚插进来的这一页，而后面（更靠前）的插入点都比它小，不受影响。
                log(f'!! 第 {idx} 页有 {miss} 张图没贴上 —— 这页不放进去了，下次追加再补')
                try:
                    pres.Slides(idx).Delete()
                except Exception as e:
                    log(f'    [警告] 删不掉这张半成品页，它将留在文件里: {e}')
                continue
            n_ole += got
            added.append(s)
            log(f'    第 {idx} 页 ok（新增）')
        pres.SaveAs(tmp_out, PP_SAVE_PPTX)
    finally:
        try:
            if pres is not None:
                pres.Close()
        except Exception:
            pass
        try:
            app.Quit()
        except Exception:
            pass

    for _ in range(8):
        if 'powerpnt' not in _running():
            break
        time.sleep(0.7)
    if 'powerpnt' in _running():
        try:
            subprocess.run(['taskkill', '/F', '/IM', 'POWERPNT.EXE'],
                           capture_output=True, timeout=20)
            time.sleep(0.8)
        except Exception:
            pass

    if not _land(tmp_out, out_path, tmp_dir, log):
        return EXIT_ERR, todo
    _cleanup_owner(out_path)
    log(f'    追加完成（{n_ole} 个 OLE 图，共 {len(added)}/{len(todo)} 页），已存回 {out_path}')

    # 追加模式**不能**用 verify.check_pptx（它要求页数跟计划一模一样）——
    # 只加不改时，用户从 spec 里删掉的组，旧页还留在文件里，页数必然对不上。
    # 这里改成「计划里的每一页都在」的检查（少了才是问题）。
    by_keys2, by_texts2, _ = existing_pages(out_path)
    miss = [sorted(page_keys(s))[:1] for s in plan_pages
            if not ((page_keys(s) and page_keys(s) in by_keys2)
                    or (page_identity(s)[1] and page_identity(s)[1] in by_texts2))]
    if miss:
        log('!! 追加后仍缺这些页:')
        for m in miss:
            log('   ', m)
        return 3, todo
    log('    追加后自检通过 ✓（计划里的页都在）')
    return EXIT_OK, todo
