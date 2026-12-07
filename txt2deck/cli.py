# -*- coding: utf-8 -*-
"""cli.py —— 命令行

  python -m txt2deck check  <spec>   # 打印完整计划，不碰 Origin / PowerPoint
  python -m txt2deck run    <spec>   # 全流程：.opju + png/emf + pptx
  python -m txt2deck run    <spec> --stage origin   # 只出 .opju + 图
  python -m txt2deck deck   <spec> --opju <path>    # 只重做 PPT，复用已建工程
  python -m txt2deck verify <spec>

退出码：0 成功 / 1 运行错 / 2 拒绝覆盖 / 3 校验失败 / 4 跳过 PPT
"""
import argparse
import os
import subprocess
import sys

if hasattr(sys.stdout, 'reconfigure'):
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    sys.stderr.reconfigure(encoding='utf-8', errors='replace')

from . import spec as specmod
from . import charts
from . import verify

EXIT_OK, EXIT_ERR, EXIT_OVERWRITE, EXIT_VERIFY, EXIT_NO_DECK = 0, 1, 2, 3, 4


# ------------------------------------------------------------------ 小工具

def hdr(t):
    print()
    print('=' * 78)
    print(t)
    print('=' * 78)


def have(name):
    """某个进程是否在跑（tasklist 里出现）"""
    try:
        # errors='replace'：中文 tasklist 表头是 GBK（UTF-8 模式会炸读取线程，见 runner.py）
        r = subprocess.run(['tasklist'], capture_output=True, text=True, timeout=30,
                           errors='replace')
        return name.lower() in r.stdout.lower()
    except Exception:
        return False


def check_overwrite(paths, force):
    """返回**会导致拒绝**的已存在输出列表。

    ⚠ `--force` 时必须返回空表：调用方是拿返回值的真假来决定退出码的，
    只跳过打印、仍然返回列表的话，--force 照样会退出 2（这里踩过）。
    """
    exist = [p for p in paths if p and os.path.exists(p)]
    if not exist:
        return []
    if force:
        print('（--force）以下输出会被覆盖:')
        for p in exist:
            print('   ', p)
        return []
    print('!! 以下输出已存在，拒绝覆盖（加 --force 才会重写）:')
    for p in exist:
        print('   ', p)
    return exist


def fmt_num(v):
    if v is None:
        return 'None'
    if isinstance(v, float):
        return f'{v:g}'
    return str(v)


# ------------------------------------------------------------------ check

def cmd_check(args):
    spec = specmod.load(args.spec)
    if getattr(args, 'iv_x', None):
        spec['iv_x'] = args.iv_x
    plan = specmod.build_plan(spec, args.spec)

    hdr(f'JOB  {plan["ctx"]["job"]}')
    print(f'  outdir       {plan["ctx"]["outdir"]}')
    print(f'  date         {plan["ctx"]["date"]}  ({plan["ctx"]["date_dots"]})')
    print(f'  sample_label {plan["ctx"]["sample_label"]!r}')

    hdr('数据')
    for ds in plan['datasets']:
        t = f'{ds["temp"]:.3f}' if isinstance(ds['temp'], float) else 'None'
        print(f'  [{ds["id"]:<5}] {os.path.basename(ds["file"]):<18} '
              f'n={ds["n"]}  half={ds["half"]}  sweep={ds["sweep_kind"]}  T≈{t} K')
        print(f'          label={ds["label"]!r}  stem={ds["stem"]!r}')
        src = ds.get('source') or {}
        if src:
            digest = (src.get('sha256') or '')[:12]
            print(f'          format={src.get("profile") or "declared"}  '
                  f'columns={src.get("columns", "?")}  sha256={digest}…')
            for warning in src.get('warnings') or []:
                print(f'          [source warning] {warning}')

    hdr(f'工作表（{len(plan["tables"])} 张）')
    for t in plan['tables']:
        print(f'  {t["book"]} / {t["sheet"]}   ← {t["dataset"]["file"].split("/")[-1]}')
        for c in t['columns']:
            lt = c['labtalk'] or '(原样搬入)'
            unit = f'  [{c["unit"]}]' if c.get('unit') else ''
            cm = f'  # {c["comment"]}' if c.get('comment') else ''
            print(f'      {c["letter"]:<3} {c["name"]:<8} n={len(c["values"]):<4} '
                  f'labtalk={lt:<16}{unit}{cm}')

    hdr(f'图（{len(plan["graphs"])} 张）')
    for g in plan['graphs']:
        ax = charts.resolve_axis(g['axis'], specmod.graph_points(g))
        print(f'  {g["name"]!r}   模板={g["template"]}  表={g["book"]}/{g["sheet"]}')
        for s in g['series']:
            print(f'      x={s["x"]}({s["xletter"]})  y={s["y"]}({s["yletter"]})  '
                  f'color={s["color"]}  legend={s["legend"]!r}')
        (xb, xe, xs), (yb, ye, ys) = ax['x'], ax['y']
        print(f'      x: [{xb:g}, {xe:g}] step {xs:g}     y: [{yb:g}, {ye:g}] step {ys:g}')

    hdr(f'幻灯片（{len(plan["slides"])} 页）')
    for i, s in enumerate(plan['slides'], 1):
        if s['kind'] == 'title':
            note = f'  + 小字 {s["note"]!r}' if s.get('note') else ''
            print(f'  {i:>2} title   {s["title"]!r} / {s["subtitle"]!r}{note}')
        elif s['kind'] == 'text':
            print(f'  {i:>2} text    {s["text"]!r} @ {s["xy"]}')
        else:
            hdr_txt = s.get('header', '')
            tag = (s.get('tag') or '').replace('\n', ' / ')
            print(f'  {i:>2} graphs  header={hdr_txt!r}  tag={tag!r}  grid={s["grid"]}')
            for it in s['items']:
                cap = f'  caption={it["caption"]!r}' if it.get('caption') else ''
                print(f'           - {it["graph"]!r}{cap}')

    # 这两段**只有非空才打**（老 job 永远空）—— 跳过的东西必须说出来，不能静默
    if plan.get('renames'):
        hdr('名字里不能用的字符被换掉了')
        for raw, safe in plan['renames']:
            print(f'  {raw!r} → {safe!r}')
    if plan.get('notes'):
        hdr('说明')
        for n in plan['notes']:
            print(f'  - {n}')

    hdr('输出')
    opju = plan['outputs'].get('opju')
    pptx = plan['deck'].get('out') or plan['outputs'].get('pptx')
    print(f'  .opju  {opju}')
    print(f'  .pptx  {pptx}')
    print(f'  png    {plan["outputs"].get("png")}')
    if plan['outputs'].get('emf'):
        print(f'  emf    {plan["outputs"].get("emf")}')
    exist = check_overwrite([opju, pptx], args.force)
    if exist:
        return EXIT_OVERWRITE
    print('\ncheck 通过 —— 没有发现问题（未启动 Origin / PowerPoint）')
    return EXIT_OK


# ------------------------------------------------------------------ templates

def cmd_inspect(args):
    """Inspect LabVIEW files without starting Origin or PowerPoint."""
    from . import labview
    target = os.path.abspath(args.path)
    if os.path.isdir(target):
        reports = labview.inspect_tree(target)
    elif os.path.isfile(target):
        reports = [labview.inspect_file(target)]
    else:
        print(f'!! 路径不存在：{target}')
        return EXIT_ERR
    payload = labview.json_text(reports) if args.json else labview.render_report(reports)
    if args.out:
        out = os.path.abspath(args.out)
        os.makedirs(os.path.dirname(out), exist_ok=True)
        with open(out, 'w', encoding='utf-8', newline='\n') as f:
            f.write(payload)
        print(f'报告已写入：{out}')
    else:
        print(payload)
    return EXIT_VERIFY if any(r.get('warnings') for r in reports) and args.strict else EXIT_OK


def main(argv=None):
    ap = argparse.ArgumentParser(prog='txt2deck', description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest='cmd', required=True)

    for name, hlp in (('check', '打印完整计划，不碰 Origin/PowerPoint'),
                      ('run', '全流程'),
                      ('verify', '校验已产出的文件'),
                      ('deck', '只重做 PPT'),
                      ('inspect', '检查 LabVIEW 文本格式，不启动 Origin/PowerPoint')):
        p = sub.add_parser(name, help=hlp)
        p.add_argument('spec' if name != 'inspect' else 'path')
        if name == 'inspect':
            p.add_argument('--out', default=None, help='写入 Markdown 报告路径')
            p.add_argument('--json', action='store_true', help='输出 JSON')
            p.add_argument('--strict', action='store_true', help='发现警告时返回 3')
            continue
        p.add_argument('--force', action='store_true', help='允许覆盖已存在的输出')
        p.add_argument('--iv-x', choices=['full', 'positive', 'both'], default=None,
                       dest='iv_x',
                       help='IV 图的 x 轴：full 整条 −I…+I（默认）/ positive 只要正支 / '
                            'both 工程整条、PPT 正支')
        if name in ('run', 'deck'):
            p.add_argument('--stage', choices=['all', 'origin', 'deck'], default='all')
            p.add_argument('--opju', default=None, help='deck: 复用已建好的工程')
            p.add_argument('--no-pptx', action='store_true')
            p.add_argument('--keep-origin', action='store_true',
                           help='跑完不关 Origin（方便手工检查）')
            p.add_argument('--kill-origin', action='store_true',
                           help='若 Origin 已在运行则先杀掉（默认是中止并提示）')
            p.add_argument('--attach-origin', action='store_true',
                           help='附着到已打开的 Origin；只支持完整 Origin 阶段，运行后保持 Origin 打开')
            p.add_argument('--open-out', action='store_true',
                           help='跑完打开产物目录（给 .bat 双击用）')
        if name == 'run':
            # 「一边测一边整理」：往上次那份工程/PPT 里**只加不改**
            p.add_argument('--append', action='store_true',
                           help='追加到已有的工程/PPT（先备份；只补缺的，已有的一个都不动）')
            p.add_argument('--dry-run', action='store_true',
                           help='配合 --append：只列出「会新增什么、跳过什么」，不动手')

    args = ap.parse_args(argv)
    if args.cmd == 'check':
        return cmd_check(args)
    if args.cmd == 'inspect':
        return cmd_inspect(args)
    if args.cmd in ('run', 'deck'):
        from . import runner
        return runner.run(args)
    if args.cmd == 'verify':
        return verify.cmd(args)
    return EXIT_ERR


if __name__ == '__main__':
    sys.exit(main())
