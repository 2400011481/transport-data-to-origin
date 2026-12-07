# -*- coding: utf-8 -*-
"""runner.py —— 编排：Origin 段（建表→出图→存工程→导图）和 PPT 段

两个阶段可以分开跑（`--stage origin` / `deck --opju ...`），但**同一次跑里
Origin 会话是共用的** —— PPT 段要拿 GPage 对象去 copy_page，重新打开工程既慢又容易踩
`readonly=True` 的空白图坑。
"""
import os
import shutil
import subprocess
import time

from . import spec as specmod
from . import charts, worksheet, plotting, verify

EXIT_OK, EXIT_ERR, EXIT_OVERWRITE, EXIT_VERIFY, EXIT_NO_DECK = 0, 1, 2, 3, 4


def _hdr(t, log=print):
    from .diagnostics import checkpoint
    checkpoint(t)
    log('')
    log('=' * 78)
    log(t)
    log('=' * 78)


def _origin_images():
    """本机跑着的 Origin 进程名（`origin64` / `origin32` / `origin` 都认 —— 32 位安装
    或改名安装时名字不一样，写死 `Origin64.exe` 会认不出来、杀不掉）"""
    return sorted(n for n in _running_images() if n.startswith('origin'))


def origin_running():
    return bool(_origin_images())


def kill_origin(log=print):
    """杀掉 Origin 并**确认它真的没了** —— Origin 退出要几秒，早跑下一步会撞上文件锁"""
    names = _origin_images() or ['origin64']
    for i in range(6):
        for n in names:
            try:
                subprocess.run(['taskkill', '/F', '/IM', n + '.exe'],
                               capture_output=True, timeout=30)
            except Exception as e:
                log(f'    [警告] taskkill {n}.exe 失败: {e}')
        time.sleep(0.8)
        if not origin_running():
            log(f'    已清掉残留的 Origin（{", ".join(x + ".exe" for x in names)}）')
            return True
    log(f'    [警告] Origin（{", ".join(names)}）好像还在跑')
    return False


# 只有 **MS PowerPoint** 会挡路：它开着时 DispatchEx 会附到你的会话上。
# WPS 演示（wpp.exe）不在此列 —— 那是另一个程序，不跟 PowerPoint COM 抢；
# WPS 真打开了我们的产物，靠下面的 file_locked() 精确拦（比查进程名准）。
PPT_PROCS = ('powerpnt.exe',)


def _running_images():
    """tasklist 里的进程映像名集合（小写、去 .exe）"""
    try:
        # ⚠ errors='replace'：中文 Windows 的 tasklist 表头是 GBK，UTF-8 模式下
        #   纯 UTF-8 解码会在读取线程里炸 → r.stdout 变 None → 后面 AttributeError
        #   （2026-10-14 追加冒烟抓到的）
        r = subprocess.run(['tasklist'], capture_output=True, text=True, timeout=30,
                           errors='replace')
    except Exception:
        return set()
    names = set()
    for line in r.stdout.splitlines()[3:]:          # 前 3 行是表头
        parts = line.split()
        if parts:
            names.add(parts[0].lower().removesuffix('.exe'))
    return names


def ppt_busy():
    """MS PowerPoint 是否开着 —— 开着的话 DispatchEx 会去附到你的会话上，别动它"""
    return bool(_running_images() & {p.removesuffix('.exe') for p in PPT_PROCS})


def file_locked(path):
    """文件是否被别的程序占着。

    用「改名成自己」来测：Windows 上文件被独占打开时改名会失败。
    比"看某个进程在不在"准 —— 本机装了 WPS，`wpp.exe` 开着但没打开我们的文件时
    完全不该拦；反过来它真打开了我们的 pptx，就一定要拦。
    """
    if not path or not os.path.exists(path):
        return False
    try:
        os.rename(path, path)
        return False
    except OSError:
        return True


# ------------------------------------------------------------------ 主流程

def run(args):
    # All entry points (GUI, auto, run, deck) pass here, so diagnostics also
    # cover the one-click launcher rather than only the explicit run command.
    from .diagnostics import run_log
    config = specmod.load(args.spec)
    outdir = (config.get('job') or {}).get('outdir') or os.path.dirname(os.path.abspath(args.spec))
    budget = float((config.get('runtime') or {}).get('max_disk_growth_gib', 2))
    with run_log(outdir, max_disk_growth_gib=budget):
        return _run(args)


def _run(args):
    log = print
    t0 = time.time()
    spec = specmod.load(args.spec)
    iv_x = getattr(args, 'iv_x', None)
    if iv_x:
        spec['iv_x'] = iv_x          # 命令行覆盖（GUI 写的是 spec 里的 iv_x）
    log('准备数据与生成计划…', flush=True)
    plan = specmod.build_plan(spec, args.spec)
    log(f'    计划完成（{time.time()-t0:.2f}s）：{len(plan["tables"])} 张工作表，'
        f'{len(plan["graphs"])} 张图，{len(plan["slides"])} 页 PPT', flush=True)

    is_deck_cmd = (args.cmd == 'deck')
    stage = getattr(args, 'stage', 'all')
    do_origin = (not is_deck_cmd) and stage in ('all', 'origin')

    # ⚠ 界面上「是否生成 PPT」不勾时，spec 里根本没有 deck:/outputs.pptx，
    #   于是 pptx 是 None —— 之前会一路走到 deck.build(plan, graphs, None) 再炸在
    #   os.path.exists(None)。这里直接判定为「没有 deck 可做」。
    has_deck = bool(plan['deck'].get('slides'))
    do_deck = ((is_deck_cmd or stage in ('all', 'deck'))
               and not getattr(args, 'no_pptx', False) and has_deck)
    if (is_deck_cmd or stage == 'deck') and not has_deck:
        log('!! 这份 spec 里没有 deck 段（界面上没勾「生成 PPT」），没有 PPT 可做。')
        log('   只跑 Origin 段请用：--stage origin')
        return EXIT_ERR

    opju = plan['outputs'].get('opju')
    pptx = plan['deck'].get('out') or plan['outputs'].get('pptx')
    # Origin/PowerPoint 的 COM 对混合斜杠不友好；统一成 Windows 原生路径
    # （auto 的 outdir 是 `C:\...`，模板再拼 `/文件名`，会变成 `C:\...\out/data.opju`）
    if opju:
        opju = os.path.normpath(os.path.abspath(opju))
    if pptx:
        pptx = os.path.normpath(os.path.abspath(pptx))
    if do_deck and not pptx:
        log('!! 有 deck 段但没有输出路径（deck.out / outputs.pptx 都没写），不知道往哪存。')
        return EXIT_ERR

    # ---------- 覆盖检查（在碰任何东西之前） ----------
    # `--append`：往已有的工程/PPT 里**只加不改**（见 append.py）。目标不存在时
    # 自动退回全量跑 —— 第一次用 append 就是这种情况。
    append_mode = bool(getattr(args, 'append', False))
    attach_origin = bool(getattr(args, 'attach_origin', False))
    if attach_origin and (append_mode or do_deck or not do_origin):
        log('!! --attach-origin 目前只支持完整 Origin 段，不能与追加或 PPT 阶段组合。')
        return EXIT_ERR
    targets = [p for p in ((opju if do_origin else None), (pptx if do_deck else None)) if p]
    exist = [p for p in targets if os.path.exists(p)]
    if attach_origin and exist:
        log('!! 附着到用户当前 Origin 时不覆盖已有工程文件；请改用新的输出路径。')
        return EXIT_OVERWRITE
    if append_mode and not exist:
        log('    [提示] --append 但输出还不存在 —— 这次按全量跑，下次再追加')
        append_mode = False
    if exist and not args.force and not append_mode:
        log('!! 以下输出已存在，拒绝覆盖（加 --force 才会重写，或加 --append 只补新的）:')
        for p in exist:
            log('   ', p)
        return EXIT_OVERWRITE

    # ---------- 追加模式走单独一条路（只加不改，见 append.py / deck.append） ----------
    if append_mode:
        if (do_origin or do_deck) and origin_running():
            if getattr(args, 'kill_origin', False):
                kill_origin(log)
            else:
                log('!! Origin 正在运行 —— 追加前先关掉它（残留实例会占住 .opju）。')
                return EXIT_ERR
        op = None
        if do_origin or do_deck:
            op = _import_origin(plan, log)
            if op is None:
                return EXIT_ERR
        try:
            return _append_run(op, plan, args, do_origin, do_deck, opju, pptx, log, t0)
        except Exception as e:
            log(f'!! 追加失败: {e}')
            import traceback
            traceback.print_exc()
            return EXIT_ERR
        finally:
            if op is not None and not getattr(args, 'keep_origin', False):
                try:
                    op.exit()
                except Exception:
                    pass
                kill_origin(log)
            # 工程是「另存到临时文件」的 —— Origin 走了、句柄放开了才搬得回来
            _land_pending(log)
            log(f'\n耗时 {time.time()-t0:.1f}s')

    # deck 子命令要么复用上次的 opju，要么在同一会话里刚建完
    reuse_opju = is_deck_cmd or (stage == 'deck')
    if reuse_opju and not do_origin:
        src = getattr(args, 'opju', None) or opju
        if not src or not os.path.exists(src):
            log(f'!! 要复用工程但找不到: {src}')
            log(f'   先跑 origin 段，或用 --opju 指定工程路径')
            return EXIT_ERR
        opju = src

    # ⚠ 顺序要紧：**先处理 Origin，再删旧输出**。
    #   反过来的话，若上次的 Origin 还开着，它会占住 .opju，删除必定失败 —— 而且是
    #   以「删不掉文件」这种看不出来龙去脉的方式失败（这里踩过）。
    use_origin = do_origin or (do_deck and reuse_opju) or (do_deck and not is_deck_cmd)
    if attach_origin and not origin_running():
        log('!! --attach-origin 已指定，但没有检测到正在运行的 Origin。')
        return EXIT_ERR
    if use_origin and origin_running() and not attach_origin:
        if getattr(args, 'kill_origin', False):
            kill_origin(log)
        else:
            log('!! Origin 正在运行。')
            log('   工具需要一个干净的实例（残留实例会互相锁死，也会占住 .opju 删不掉）。')
            log('   要么先手工关掉 Origin，要么加 --kill-origin 让我直接杀。')
            return EXIT_ERR

    if do_origin:
        os.makedirs(os.path.dirname(opju) or '.', exist_ok=True)
        # ⚠ 这里**不删旧工程**。以前为了绕过「op.save 不覆盖已存在文件」先把它删掉，
        #   结果「跑到一半被杀」= 老工程没了、新工程还没写出去（2026-10-12 p18 实测）。
        #   现在改成 _origin_stage 里**另存到临时文件**、Origin 退出后再搬回覆盖
        #   （跟追加那条路完全相同的手法）。要不要覆盖在更前面就检查过了
        #   （没有 --force/--append 时会直接 EXIT_OVERWRITE）。

    op = None
    if use_origin:
        op = _import_origin(plan, log, attach=attach_origin)
        if op is None:
            return EXIT_ERR

    graphs = {}
    rc = EXIT_OK
    try:
        if do_origin:
            rc = _origin_stage(op, plan, args, graphs, log)
            if rc != EXIT_OK:
                return rc

        if do_deck:
            if not graphs:
                # 复用已建好的工程：**必须可写打开** —— readonly=True 会导出空白图
                log(f'    打开工程复用图: {opju}')
                op.open(_native(opju))
                op.wait()
                # ⚠ 用 pe_tree.find_page **按文件夹**找，不能用 op.graph_list()：
                #   实测图一旦被挪进 PE 文件夹，graph_list() 就返回 0 张（它只看根目录）。
                #   也不能用 op.find_graph()：它找的是短名（Graph33 这种会话内自增，不稳定）。
                from . import pe_tree
                missing = []
                for g in plan['graphs']:
                    if g.get('deck_only'):
                        continue      # 只进 PPT 的图：工程里本来就没有，等会儿现建
                    gp = pe_tree.find_page(op, g.get('path') or '/',
                                           g['name'], g.get('lname'), kind='g', log=log)
                    if gp is None:
                        missing.append(g['name'])
                    else:
                        graphs[g['name']] = gp
                if missing:
                    log(f'!! 工程里找不到这些图（前 5 个）: {missing[:5]}')
                    pe_tree.dump_tree(op, plan, log=log)
                    return EXIT_ERR
                log(f'    找到 {len(graphs)} 张图')
                # 只给 PPT 用的图在这条路上也得现建（工程里没有）
                _build_deck_only(op, plan, graphs, log,
                                 get_sheet=lambda t: find_wks(op, t, log=log))

            if ppt_busy():
                log('!! MS PowerPoint 正在运行 —— 跳过 PPT 段（不打扰你开着的窗口）。')
                log('   Origin 那半已经好了，等它关了只补 PPT 就行：')
                log(f'   python -m txt2deck deck "{args.spec}" --opju "{opju}"')
                return EXIT_NO_DECK
            if pptx and file_locked(pptx):
                log(f'!! 产物 {os.path.basename(pptx)} 正被别的程序打开着（多半是 WPS/PowerPoint），')
                log('   没法覆盖。关掉那个文件再来 —— Origin 那半已经好了，只补 PPT：')
                log(f'   python -m txt2deck deck "{args.spec}" --opju "{opju}"')
                return EXIT_NO_DECK

            from . import deck as deckmod
            rc = deckmod.build(plan, graphs, pptx, log=log,
                               force=args.force, spec_path=args.spec)
            if rc != EXIT_OK:
                return rc
        return rc
    finally:
        if op is not None:
            if attach_origin:
                try:
                    op.detach()
                    log('    已从用户 Origin 会话安全断开；Origin 保持打开。')
                except Exception as e:
                    log(f'    [警告] detach 失败，Origin 保持当前状态: {e}')
            elif not getattr(args, 'keep_origin', False):
                try:
                    op.exit()
                except Exception:
                    pass
                kill_origin(log)
        # 另存的工程要等 Origin 放开句柄才搬得回真正的名字（全量那条路也走这里了）
        _land_pending(log)
        log(f'\n耗时 {time.time()-t0:.1f}s')
        # 双击 .bat 的收尾：把产物目录打开。
        # 放在 Python 里做是为了让 .bat 保持**纯 ASCII** —— 见 一键出图.bat 里的说明。
        # 跳过 PPT（EXIT_NO_DECK）时也开产物目录 —— Origin 那半是好的，值得看一眼
        if getattr(args, 'open_out', False) and rc in (EXIT_OK, EXIT_NO_DECK):
            try:
                os.startfile(plan['ctx']['outdir'])
            except Exception as e:
                log(f'    [警告] 打开产物目录失败: {e}')


# ------------------------------------------------------------------ Origin 段

def _origin_stage(op, plan, args, graphs, log):
    outputs = plan['outputs']
    opju = outputs['opju']
    # auto 的 outdir 是 `C:\...`，模板拼 `/文件名` → 混合斜杠。Origin 的 Save 对
    # 这种路径会返回 False（2026-10-20 在 demo 上踩到），统一成原生路径再喂。
    if opju:
        opju = os.path.normpath(os.path.abspath(opju))
        outputs['opju'] = opju
    png_t = outputs.get('png')
    emf_t = outputs.get('emf')
    png_width = int(outputs.get('png_width', 900))

    _hdr('1/4  建工作簿', log)
    sheets = worksheet.make_books(op, plan['tables'], log=log)

    _hdr('2/4  重算 + 数值自检（镜像 vs Origin 实际算出来的）', log)
    worksheet.recalc(op)
    problems = verify.check_cells(plan, sheets, log=log)
    if problems:
        log('!! 数值自检没过：')
        for p in problems[:40]:
            log('   ', p)
        if len(problems) > 40:
            log(f'    ... 还有 {len(problems)-40} 条')
        return EXIT_VERIFY
    log('    全部对得上 ✓')

    _hdr('3/4  出图', log)
    for g in plan['graphs']:
        if g.get('deck_only'):
            continue                     # 只给 PPT 用的图：**存盘之后**才建（看下面 4.5/4）
        from .diagnostics import checkpoint
        checkpoint()
        wks = sheets[(g['book'], g['sheet'])]
        bounds = charts.resolve_axis(g['axis'], specmod.graph_points(g))
        gp = plotting.build_graph(op, g, wks, bounds, font=g['font'], log=log, in_folder=True)
        graphs[g['name']] = gp
        log(f'    {g["name"]}')

    if any(t.get('path') for t in plan['tables']):
        _hdr('3.5/4  搭 Origin 项目管理器层级', log)
        from . import pe_tree
        log('    工作簿和图已直接创建到目标文件夹，无需在根目录堆积后再搬移。')

    _hdr('4/4  存工程 + 导图', log)
    t = time.time()
    # 另存到 `<名字>.txt2deck-new.opju`，等 Origin 退出后由 `_land_pending` 搬回真正的名字。
    # 两个好处：① 旧的工程在**成功写出新的之前**一直原样躺着（跑到一半被杀不毁产物）；
    #          ② 绕开「对上一次自己存出来的那份原地保存会挂死」那个坑。
    if getattr(args, 'attach_origin', False):
        try:
            if not op.save(opju) or not os.path.isfile(opju) or os.path.getsize(opju) == 0:
                log('!! Origin 未能保存工程到目标路径。')
                return EXIT_ERR
        except Exception as e:
            log(f'!! Origin 保存工程失败: {type(e).__name__}: {e}')
            return EXIT_ERR
        log(f'    已保存 {os.path.basename(opju)} ({os.path.getsize(opju)} bytes, {time.time()-t:.1f}s)')
    else:
        if not _save_as_temp(op, opju, log):
            return EXIT_ERR
        tmp = opju[:-len('.opju')] + '.txt2deck-new.opju'
        log(f'    {os.path.basename(tmp)} ({os.path.getsize(tmp)} bytes, {time.time()-t:.1f}s)'
            f' → 退出后搬回 {os.path.basename(opju)}')

    npng = 0
    for g in plan['graphs']:
        gp = graphs.get(g['name'])
        if gp is None:
            continue
        from .diagnostics import checkpoint
        checkpoint()
        png = specmod.output_path_for(png_t, g['name']) if png_t else None
        emf = specmod.output_path_for(emf_t, g['name']) if emf_t else None
        for p in (png, emf):
            if p:
                os.makedirs(os.path.dirname(p), exist_ok=True)
        plotting.export_figs(gp, png, emf, png_width=png_width, log=log)
        npng += 1
    log(f'    导了 {npng} 张 png' + ('/emf' if emf_t else ''))

    # ---- 只给 PPT 用的图（放大图）：**存盘之后**才建 ----
    # 建在存盘之后，工程里就没有它 —— 参考件的工程里是 20 张图（6 RT + 6 dR/dT + 8 IV），
    # 放大图只活在这次会话里，供 deck 段贴 OLE。
    _build_deck_only(op, plan, graphs, log,
                     get_sheet=lambda t: sheets.get((t['book'], t['sheet'])),
                     png_t=png_t, png_width=png_width)
    return EXIT_OK


def _build_deck_only(op, plan, graphs, log, get_sheet, png_t=None, png_width=900,
                     only=None):
    """把 `deck_only: true` 的图建出来（存盘之后 / 复用已有工程时）。

    `get_sheet(t)` 负责按表计划拿到工作表：刚跑完 Origin 段时直接查那个 dict，
    复用已有工程时得先在工程里按 (文件夹, 工作簿长名, 表名) 找。
    `only` = 只建这几个图键（追加模式只给**新页**要用的建，别白画一堆）。
    """
    extra = [g for g in plan['graphs'] if g.get('deck_only')
             and (only is None or g['name'] in only)]
    if not extra:
        return
    _hdr('4.5/4  建只给 PPT 用的图', log)
    for g in extra:
        try:
            wks = get_sheet(g)
        except Exception as e:
            log(f'    [警告] 找不到 {g["name"]!r} 对应的表：{e}')
            continue
        if wks is None:
            log(f'    [警告] 找不到 {g["name"]!r} 对应的表，这张图跳过')
            continue
        bounds = charts.resolve_axis(g['axis'], specmod.graph_points(g))
        gp = plotting.build_graph(op, g, wks, bounds, font=g['font'], log=log)
        graphs[g['name']] = gp
        log(f'    {g["name"]}（只进 PPT，不写进工程）')
        png = specmod.output_path_for(png_t, g['name']) if png_t else None
        if png:
            os.makedirs(os.path.dirname(png), exist_ok=True)
            plotting.export_figs(gp, png, None, png_width=png_width, log=log)


# ------------------------------------------------------------------ 追加模式

def _import_origin(plan, log, attach=False):
    """导入 originpro 并设好「要不要显示 Origin 窗口」；失败给人话、返回 None。

    这条路最容易在**别人机器**上炸（便携包缺 pywin32 那几个 magic shim、或者这台机器
    压根没装 Origin）—— 以前是把 ImportError 原样甩出去，双击 .bat 的人只看到一堆红字。
    """
    try:
        import originpro as op
    except Exception as e:
        log('!! 起不了 Origin 接口（originpro）。多半是这两种情况：')
        log('   · 这台机器没装 Origin（工具靠 COM 驱动本机的 Origin，不是自带绘图）；')
        log('   · 便携包没解压完整 / 被杀软拦掉了 pywin32 那几个文件。')
        log(f'   原始错误：{type(e).__name__}: {e}')
        log('   想先看会出什么，不碰 Origin：`python -m txt2deck check <spec>`')
        return None
    try:
        if attach:
            op.attach()
            log(f'    已附着到现有 Origin {op.org_ver():.1f}（不会关闭该会话）')
            # Fail before writing if COM is invalid or a user's existing project is open.
            if not _is_blank_origin_session(op):
                log('!! --attach-origin 只接受空白 Origin 工程；当前工程有已有内容，未写入任何页面。')
                log('   请在 Origin 中新建空白工程后再运行，当前工程不会被修改。')
                try:
                    op.detach()
                except Exception:
                    pass
                return None
        else:
            op.set_show(not plan['runtime'].get('hide_origin', True))
    except Exception as e:
        log(f'!! Origin COM 初始化失败: {type(e).__name__}: {e}')
        return None
    return op


def _is_blank_origin_session(op):
    """Only allow attaching generation to Origin's untouched starter workbook."""
    try:
        pages = list(op.pages())
        books = list(op.pages('w'))
        if len(pages) != 1 or len(books) != 1:
            return False
        book = books[0]
        sheets = list(book)
        if (book.name != 'Book1' or book.lname or len(sheets) != 1
                or sheets[0].name != 'Sheet1' or sheets[0].lname
                or sheets[0].rows != 0 or sheets[0].cols != 2):
            return False
        return True
    except Exception:
        return False


def _native(path):
    """把 spec 里的路径换成 Windows 写法再交给 Origin。

    ⚠ spec 里写的是**正斜杠**（`C:/Users/…`）。`op.open('C:/Users/…')` 时 Origin 会把它
      当成 UNC 路径（内部位置变成 `//Users/…`），PE 的路径前缀于是不再是工程名
      —— 2026-10-12「追加时已有 0 张表」就是这么来的。`op.save()` 没这个问题
      （实测能按正斜杠路径把文件写对），所以只改 `op.open` 这两处。
    """
    return os.path.normpath(path) if path else path


def _append_run(op, plan, args, do_origin, do_deck, opju, pptx, log, t0):
    """「一边测一边整理」：往已有的 .opju / .pptx 里**只加不改**。

    次序：备份 → 打开已有工程 → 点名缺什么 → 只补缺的 → 存回
         → 看 PPT 缺哪几页 → 只为那几页取/建图 → 追加页。

    `--dry-run` 只点名不动手（工程还是要打开才知道缺什么）。
    """
    from . import append as appmod
    from . import pe_tree
    dry = bool(getattr(args, 'dry_run', False))
    opju_exist = bool(opju and os.path.exists(opju))
    pptx_exist = bool(pptx and os.path.exists(pptx))

    _hdr('追加模式：只补新的，已有的一个都不动'
         + ('（dry-run：只列清单）' if dry else ''), log)
    if not dry:
        try:
            if do_origin and opju_exist:
                appmod.backup(opju, log)
            if do_deck and pptx_exist:
                appmod.backup(pptx, log)
        except Exception as e:
            log(f'!! 备份失败，中止（没有碰你的文件）: {e}')
            return EXIT_ERR

    graphs = {}
    if opju_exist and (do_origin or do_deck):
        log(f'    打开已有工程: {opju}')
        op.open(_native(opju))
        op.wait()
        if os.environ.get('TXT2DECK_DEBUG_APPEND'):
            from . import pe_tree
            t0 = plan['tables'][0]
            log(f'    [debug] cur_folder={pe_tree.cur_folder(op)!r} '
                f'root={pe_tree.iter_pages(op, "/")!r}')
            log(f'    [debug] cd({t0["path"]!r}) -> {op.pe.cd(t0["path"])!r} '
                f'cur={pe_tree.cur_folder(op)!r} '
                f'pages={[getattr(x, "lname", "?") for x in op.pe.active_folder().pages("")]}')
        chk = appmod.origin_checklist(op, plan, log=log)
        if do_origin and not dry:
            graphs = appmod.fill_origin(op, plan, chk, log=log, graphs=graphs,
                                        png_t=plan['outputs'].get('png'),
                                        png_width=int(plan['outputs'].get('png_width', 900)))
            if graphs is None:
                return EXIT_VERIFY
            # 收尾自检：同一个文件夹里出现两个同名页 = 出问题了（2026-10-12 加的）
            appmod.dup_check(op, plan, log=log)
            t = time.time()
            log('    另存工程（Origin 退出后再搬回原处）…')
            if not _save_as_temp(op, opju, log):
                return EXIT_ERR
            log(f'    另存好了（{time.time()-t:.1f}s）')


    if not do_deck or not pptx_exist:
        return EXIT_OK

    # ---- PPT：先看要新增哪几页（读 zip 就行，不用起 PowerPoint）----
    from . import deck as deckmod
    if dry:
        deckmod.append(plan, graphs, pptx, log=log, dry=True)
        return EXIT_OK

    _rc, todo = deckmod.append(plan, graphs, pptx, log=log, dry=True)
    if not todo:
        return EXIT_OK
    need = {it['graph'] for s in todo for it in (s.get('items') or [])}
    # 新页上要用的图：刚建好的已经在 graphs 里；还有的早就躺在工程里
    # （上次只追加了工程、没做 PPT 就是这种情况）—— 按文件夹捞出来
    for g in plan['graphs']:
        if g['name'] in need and g['name'] not in graphs and not g.get('deck_only'):
            gp = pe_tree.find_page(op, g.get('path') or '/', g['name'],
                                   g.get('lname'), kind='g', log=log)
            if gp is None and (g.get('path') or '/') != '/':
                # 也可能躺在工程根目录上（上次没挪完）—— 这里只**拿来贴图**，
                # 挪位置归 append.fill_origin 管
                gp = pe_tree.find_page(op, '/', g['name'], g.get('lname'), kind='g', log=log)
            if gp is None:
                log(f'    [警告] 工程里找不到 {g["name"]!r}，这页会贴不上它')
            else:
                graphs[g['name']] = gp
    # 只进 PPT 的图（放大图）：工程里本来就没有，现建
    _build_deck_only(op, plan, graphs, log,
                     get_sheet=lambda t: find_wks(op, t, log=log), only=need)
    rc, _todo = deckmod.append(plan, graphs, pptx, log=log)
    return rc


_PENDING_LAND = []          # 要搬回原处的 (临时文件, 目标文件)，Origin 退出后才搬


def _save_as_temp(op, opju, log=print):
    """把当前工程**另存到旁边的临时文件**，记进待搬队列（Origin 退出后再搬回 `opju`）。

    为什么不直接 `op.save()`（原地保存）：对「上一次自己存出来的那份 .opju」原地保存时，
    隐藏的自动化实例会在 `OriginExt.Save` 里**挂死** —— 实测跑两次都复现、CPU 不动；
    同一个工程**打开一份拷贝**再存、或者 `op.save(新路径)` 都好好的（2026-10-12 查的）。
    另一个不能省的原因：另存之后 **Origin 会一直占着那个临时文件**，得等它退出才搬得动。
    """
    if not opju:
        return True
    # ⚠ 临时名**必须留 .opju 后缀**：Origin 的 Save 会自己补扩展名 —— 给个
    #   `xxx.txt2deck-new` 它会写成 `xxx.txt2deck-new.opju`，我们按原名去找就找不着（踩过）
    stem = opju[:-len('.opju')] if opju.lower().endswith('.opju') else opju
    tmp = stem + '.txt2deck-new.opju'
    try:
        if os.path.exists(tmp):
            os.remove(tmp)
    except OSError:
        pass
    ok = op.save(tmp)
    if not os.path.exists(tmp):
        log(f'!! 另存没成（返回 {ok!r}，也没看到 {os.path.basename(tmp)}）—— 工程没写出去')
        return False
    _PENDING_LAND.append((tmp, opju))
    return True


def _land_pending(log=print):
    """Origin 走了之后，把另存的工程搬回原处（幂等；失败就说清楚东西在哪）"""
    while _PENDING_LAND:
        tmp, opju = _PENDING_LAND.pop()
        before = (os.path.getsize(opju), os.path.getmtime(opju)) \
            if os.path.exists(opju) else None
        done = False
        for _ in range(8):
            try:
                os.replace(tmp, opju)
                done = True
                break
            except OSError:
                time.sleep(0.8)
        if not done:
            try:                      # 改名不行就拷贝（只读权限就够）
                shutil.copy2(tmp, opju)
                os.remove(tmp)
                done = True
                log('    （改用拷贝搬回的 —— 内容一样）')
            except Exception as e:
                log(f'!! 工程搬不回原处: {e}')
                log(f'   新工程留在 {tmp} —— 手工把它改回 {os.path.basename(opju)} 就行')
                continue
        after = (os.path.getsize(opju), os.path.getmtime(opju))
        if before is not None and after == before:
            log('    [警告] 搬回来的工程大小/时间没变 —— 追加可能没写进去，核一眼')
        else:
            log(f'    工程已更新：{opju}（{after[0]} bytes）')


def find_wks(op, t, log=print):
    """在**已打开的工程**里按 (文件夹, 工作簿长名) 找到那本工作簿，再按表名取表。

    给「复用已有工程只重做 PPT」那条路用（那条路上没有 runner 建表时留下的 dict）。
    """
    from . import pe_tree
    cands = [t.get('lname'), t.get('book'), t.get('sheet')]
    wb = pe_tree.find_page(op, t.get('path') or '/', *cands, kind='w', log=log)
    if wb is None:
        return None
    for wks in wb:
        try:
            if wks.name == t['sheet'] or wks.lname == t['sheet']:
                return wks
        except Exception:
            pass
    return None
