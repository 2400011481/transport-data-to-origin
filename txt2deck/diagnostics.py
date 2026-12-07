"""Bounded run logs and read-only resource monitoring; never activates COM."""
import contextlib
import logging
from logging.handlers import RotatingFileHandler
import os
from pathlib import Path
import shutil
import sys
import threading
import time
import traceback
import uuid
from contextvars import ContextVar

_output_dir = ContextVar('txt2deck_output_dir', default=None)
_disk_budget = ContextVar('txt2deck_disk_budget', default=None)


def checkpoint(label=None):
    outdir = _output_dir.get()
    if outdir:
        free = check_space(outdir)
        budget = _disk_budget.get()
        if budget and budget[0] - free > budget[1]:
            raise RuntimeError('运行期间磁盘可用空间下降超过预算；已停止新增输出，'
                               '请查看运行日志。可用 runtime.max_disk_growth_gib 调整预算。')
        if label:
            print(f'    [{label}] 可用空间 {free/1024**3:.2f} GiB', flush=True)


def check_space(path, minimum_bytes=2 * 1024**3):
    target = Path(path).resolve()
    while not target.exists():
        target = target.parent
    free = shutil.disk_usage(target).free
    if free < minimum_bytes:
        raise RuntimeError(f'磁盘空间不足：{target} 剩余 {free/1024**3:.2f} GiB；'
                           '已停止新增输出，保留现有文件。至少需要 2 GiB 可用空间。')
    return free


def resource_snapshot(outdir):
    result = {'free_GiB': round(shutil.disk_usage(outdir).free / 1024**3, 3)}
    try:
        import win32api
        import win32process
        processes = []
        for pid in win32process.EnumProcesses():
            if not pid:
                continue
            try:
                handle = win32api.OpenProcess(0x410, False, pid)
                try:
                    name = os.path.basename(win32process.GetModuleFileNameEx(handle, 0))
                    if pid == os.getpid() or name.lower() in (
                            'origin.exe', 'origin64.exe', 'origin32.exe', 'powerpnt.exe'):
                        counters = win32process.GetProcessMemoryInfo(handle)
                        processes.append({'pid': pid, 'name': name,
                                          'private_MiB': round(counters['PagefileUsage']/1024**2, 1),
                                          'working_MiB': round(counters['WorkingSetSize']/1024**2, 1)})
                finally:
                    handle.Close()
            except Exception:
                continue
        result['processes'] = processes
    except ImportError:
        pass
    return result


class _Tee:
    def __init__(self, stream, logger):
        self.stream, self.logger = stream, logger
        self.pending = ''

    def write(self, text):
        self.stream.write(text)
        self.pending += text
        while '\n' in self.pending:
            line, self.pending = self.pending.split('\n', 1)
            self.logger.info(line.rstrip('\r'))
        return len(text)

    def flush(self):
        self.stream.flush()
        if self.pending:
            self.logger.info(self.pending)
            self.pending = ''

    def __getattr__(self, name):
        return getattr(self.stream, name)


@contextlib.contextmanager
def run_log(outdir, max_disk_growth_gib=2):
    outdir = Path(outdir).resolve()
    initial_free = check_space(outdir)
    if max_disk_growth_gib <= 0:
        raise ValueError('runtime.max_disk_growth_gib 必须大于 0')
    folder = outdir / 'logs'
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f'run-{time.strftime("%Y%m%d-%H%M%S")}-{uuid.uuid4().hex[:6]}.log'
    logger = logging.getLogger(f'txt2deck.{path.stem}')
    logger.setLevel(logging.INFO)
    logger.propagate = False
    handler = RotatingFileHandler(path, maxBytes=2*1024**2, backupCount=1, encoding='utf-8')
    handler.setFormatter(logging.Formatter('%(asctime)s %(message)s'))
    logger.addHandler(handler)
    stop = threading.Event()
    def monitor():
        while not stop.is_set():
            try:
                logger.info('RESOURCE %s', resource_snapshot(outdir))
            except Exception as exc:
                logger.info('RESOURCE unavailable: %s', exc)
            stop.wait(5)
    thread = threading.Thread(target=monitor, name='txt2deck-resources', daemon=True)
    stdout, stderr = _Tee(sys.stdout, logger), _Tee(sys.stderr, logger)
    token = _output_dir.set(str(outdir))
    budget_token = _disk_budget.set((initial_free, max_disk_growth_gib * 1024**3))
    try:
        with contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(stderr):
            print(f'运行日志：{path}', flush=True)
            thread.start()
            try:
                yield path
            except Exception:
                traceback.print_exc()
                raise
    finally:
        stop.set()
        if thread.ident:
            thread.join(timeout=2)
        stdout.flush()
        stderr.flush()
        handler.close()
        logger.removeHandler(handler)
        _output_dir.reset(token)
        _disk_budget.reset(budget_token)


def managed_ppt_temp(out_path):
    """Prefer the output volume; keep the existing no-space SaveAs workaround."""
    import tempfile
    parent = Path(out_path).resolve().parent
    parent.mkdir(parents=True, exist_ok=True)
    check_space(parent)
    if ' ' not in str(parent):
        root = parent / '.txt2deck-tmp'
        root.mkdir(exist_ok=True)
        return tempfile.mkdtemp(prefix='deck-', dir=root)
    try:
        import win32api
        short = win32api.GetShortPathName(str(parent))
        if ' ' not in short:
            return tempfile.mkdtemp(prefix='txt2deck_deck_', dir=short)
    except Exception:
        pass
    from .deck import _no_space_tmp_root
    root = _no_space_tmp_root()
    check_space(root)
    print(f'    PPT 临时保存目录：{root}（目标路径含空格，使用兼容路径）', flush=True)
    return tempfile.mkdtemp(prefix='txt2deck_deck_', dir=root)
