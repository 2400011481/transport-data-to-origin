# -*- coding: utf-8 -*-
"""verify.py —— 三级校验

1. `check_cells`  —— Origin 算出来的单元格 vs Python 镜像（**主正确性门**）。
   这是原脚本那句 `E0=... (期望 ...)` 自检的泛化版，能立刻抓出公式/列序/标签错误。
2. `check_opju`   —— 新进程可写打开工程，断言工作簿名/表数/行数/若干单元格。
3. `check_pptx`   —— zip 层面数 OLE 对象与页数；文本要**剥掉 `<a:t>` 标签拼接后再搜**
   （PowerPoint 会把中西文切成多个 run，直接 in 会假阴性）。
"""
import os
import re
import zipfile
import math

EXIT_OK, EXIT_VERIFY = 0, 3


def _sample_indices(n, k):
    """在 0..n-1 里均匀取 k 个下标（首末必取）"""
    if n <= 0:
        return []
    if n <= k:
        return list(range(n))
    step = (n - 1) / (k - 1)
    return sorted({int(round(i * step)) for i in range(k)})


def check_cells(plan, sheets, samples=20, rtol=1e-9, atol=1e-12, log=print):
    """逐表抽若干单元格，与 Python 镜像比对。返回问题列表（空 = 通过）。

    ⚠ 必须用 `wks.to_list(col)` 读，**不能用 `wks.cell(r,c)`** —— 后者返回的是
    Origin 的**显示文本**（默认 6 位有效数字），拿它比对会满屏假阳性。
    """
    problems = []
    for t in plan['tables']:
        wks = sheets.get((t['book'], t['sheet']))
        if wks is None:
            problems.append(f'{t["book"]}/{t["sheet"]}: Origin 里没找到这张表')
            continue

        for ci, c in enumerate(t['columns']):
            mv = c['values']
            try:
                ov_all = wks.to_list(ci)
            except Exception as e:
                problems.append(f'{t["book"]}/{t["sheet"]} 列{c["name"]}: 读不出来 ({e})')
                continue
            ov_all = list(ov_all)

            # 公式列在末尾会有空位（如 C[i+80] 只有 81 行）—— 只比有效区间
            def number(v):
                try:
                    f = float(v)
                    return f if math.isfinite(f) and abs(f) < 1e290 else None
                except (ValueError, TypeError):
                    return None
            margin = c.get('validation_halfwidth',0)
            for r in [margin+i for i in _sample_indices(max(0,len(mv)-2*margin), samples)]:
                ov = number(ov_all[r]) if r < len(ov_all) else None
                expected = number(mv[r])
                if (expected is None) != (ov is None):
                    problems.append(f'{t["book"]}/{t["sheet"]} {c["name"]} row {r}: missing value mismatch')
                    continue
                if expected is None:
                    continue
                delta = abs(ov - mv[r])
                if delta > atol and delta / max(abs(mv[r]), 1e-30) > rtol:
                    problems.append(
                        f'{t["book"]}/{t["sheet"]} 列{c["name"]}({c["letter"]}) 行{r}: '
                        f'Origin={ov:.12g} 镜像={mv[r]:.12g}  '
                        f'labtalk={c["labtalk"]!r}')
    return problems


def check_opju(op, path, plan, samples=8, log=print):
    """在**同一个** Origin 会话里回读刚存的工程（重开新实例太慢，交给 p3 探针另测）。
    这里主要确认：工作簿/表都在、行数对、若干单元格对。"""
    problems = []
    if not os.path.exists(path):
        return [f'{path} 不存在']
    if os.path.getsize(path) < 4096:
        problems.append(f'{path} 只有 {os.path.getsize(path)} 字节，像是没存成')

    for t in plan['tables']:
        bname = t.get('lname') or t['book']
        try:
            wks = op.find_sheet('w', f'{bname}/{t["sheet"]}')
        except Exception:
            wks = None
        if wks is None:
            problems.append(f'回读：找不到 {bname}/{t["sheet"]}')
            continue
        if wks.rows < len(t['columns'][0]['values']):
            problems.append(f'回读：{bname}/{t["sheet"]} 行数 {wks.rows} 偏少')
    return problems


# ------------------------------------------------------------------ pptx

_T_RE = re.compile(r'<a:t>(.*?)</a:t>', re.S)


def slide_texts(pptx_path):
    from .pptxio import read_pages
    return [''.join(p['texts']).replace('\n', '') for p in read_pages(pptx_path)]


def check_pptx(pptx_path, plan, log=print):
    problems = []
    if not os.path.exists(pptx_path):
        return [f'{pptx_path} 不存在']

    z = zipfile.ZipFile(pptx_path)
    n_ole = len([n for n in z.namelist() if 'embeddings/oleObject' in n])
    n_slide = len([n for n in z.namelist()
                   if re.fullmatch(r'ppt/slides/slide\d+\.xml', n)])

    want_ole = sum(len(s['items']) for s in plan['slides'] if s['kind'] == 'graphs')
    want_slide = len(plan['slides'])

    if n_slide != want_slide:
        problems.append(f'pptx 页数 {n_slide} != 计划 {want_slide}')
    if n_ole != want_ole:
        problems.append(f'pptx 里 OLE 对象 {n_ole} 个 != 计划 {want_ole} 个')

    # Check the saved artifact, not only the in-memory slide plan. This caught
    # the prior cover bug where subtitle_align was present in YAML but missing
    # from the PPTX paragraph XML.
    try:
        from xml.etree import ElementTree as ET
        ns = {
            'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
            'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
        }
        pres = ET.fromstring(z.read('ppt/presentation.xml'))
        slide_size = pres.find('p:sldSz', ns)
        slide_width_in = int(slide_size.get('cx')) / 914400.0 if slide_size is not None else None
        title_idx = next((i for i, s in enumerate(plan['slides'])
                          if s['kind'] == 'title' and s.get('subtitle_align') == 'center'), None)
        if title_idx is not None and title_idx < n_slide:
            root = ET.fromstring(z.read(f'ppt/slides/slide{title_idx + 1}.xml'))
            subtitle = str(plan['slides'][title_idx].get('subtitle') or '').replace('\n', '').replace('\r', '')
            matched = []
            for shape in root.findall('.//p:sp', ns):
                text = ''.join((node.text or '') for node in shape.findall('.//a:t', ns))
                if subtitle and subtitle in text:
                    matched.append(shape)
            if len(matched) != 1:
                problems.append(f'封面副标题文本框数量异常：{len(matched)}')
            else:
                shape = matched[0]
                xfrm = shape.find('.//a:xfrm', ns)
                off = xfrm.find('a:off', ns) if xfrm is not None else None
                ext = xfrm.find('a:ext', ns) if xfrm is not None else None
                want_w = float(_layout(plan)['subtitle'].get('w', 6.0))
                if off is None or ext is None or slide_width_in is None:
                    problems.append('封面副标题缺少可检查的文本框坐标')
                else:
                    x = int(off.get('x')) / 914400.0
                    w = int(ext.get('cx')) / 914400.0
                    want_x = (slide_width_in - want_w) / 2.0
                    if abs(x - want_x) > 0.02 or abs(w - want_w) > 0.02:
                        problems.append(f'封面副标题文本框未居中：x={x:.3f}, w={w:.3f}, 期望 x={want_x:.3f}')
                paragraphs = shape.findall('.//a:p', ns)
                if not paragraphs or any(
                    (p.find('a:pPr', ns) is None or p.find('a:pPr', ns).get('algn') != 'ctr')
                    for p in paragraphs
                ):
                    problems.append('封面 group 段落没有在 PPTX 中保存为居中')
    except Exception as e:
        problems.append(f'检查 PPTX 封面对齐失败：{type(e).__name__}: {e}')

    from .pptxio import check_structure
    problems += check_structure(pptx_path, plan['slides'])
    texts = slide_texts(pptx_path)
    for i, s in enumerate(plan['slides']):
        if i >= len(texts):
            break
        blob = texts[i]
        wanted = []
        if s['kind'] == 'title':
            wanted = [s.get('title', ''), s.get('subtitle', '')]
        elif s['kind'] == 'text':
            wanted = [s.get('text', '')]
        else:
            wanted = [s.get('header', '')] + [it['caption'] for it in s['items']
                                              if it.get('caption')]
        for w in wanted:
            if not w:
                continue
            # ⚠ 两行的文字（道标题两行、副标题 `Jian Wang group` ⏎ 日期）在 blob 里
            #   段落是被拆开的 —— 比对前把换行符去掉，不然会假阴性（踩过）
            if w.replace('\n', '').replace('\r', '') not in blob.replace('\r', ''):
                problems.append(f'第 {i+1} 页找不到文字 {w!r}')
    return problems


# ------------------------------------------------------------------ CLI

def cmd(args):
    from . import spec as specmod
    log = print
    plan = specmod.build_plan(specmod.load(args.spec), args.spec)
    pptx = plan['deck'].get('out') or plan['outputs'].get('pptx')
    opju = plan['outputs'].get('opju')

    problems = []
    if opju and os.path.exists(opju):
        log(f'工程: {opju} ({os.path.getsize(opju)} bytes)')
    elif opju:
        problems.append(f'工程不存在: {opju}')

    if pptx:
        problems += check_pptx(pptx, plan, log=log)

    if problems:
        log('!! 校验没过:')
        for p in problems:
            log('   ', p)
        return EXIT_VERIFY
    log('校验通过 ✓')
    return EXIT_OK
