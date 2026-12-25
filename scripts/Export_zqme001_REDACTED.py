# NOTICE: REDACTED VERSION
# Sensitive organizational identifiers and configuration values are replaced with "****".
# Original function structure and automation sequence are preserved.
# Portfolio demonstration only; not intended for execution.

"""ZQ_ME_001 incremental export for ****. Requires pywin32, pywinauto, openpyxl.
Live operation: updates ZQME001.xlsx only after export and validation.
"""
import ctypes
from ctypes import wintypes
import ntpath
import os
import queue
import subprocess
import sys
import threading
import time
from copy import copy
from datetime import date, datetime, timedelta
from pathlib import Path

FOLDER = Path(r'****')
MASTER = FOLDER / 'ZQME001.xlsx'
PREFIXES = ('****', '****', '****', '****')
VENDORS = ('****', '****', '****')
POLL = .25


def parse_date(value):
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    for fmt in ('%d/%m/%Y', '%d.%m.%Y', '%Y-%m-%d', '%d%m%Y'):
        try: return datetime.strptime(str(value).strip(), fmt).date()
        except ValueError: pass
    return None


def latest_date():
    from openpyxl import load_workbook
    book = load_workbook(MASTER, read_only=True, data_only=True)
    try:
        sheet = book.active
        if str(sheet['D1'].value).strip().lower() != 'doc. date':
            raise RuntimeError('Column D header is not Doc. Date')
        values = (parse_date(r[0]) for r in sheet.iter_rows(min_row=2, min_col=4, max_col=4, values_only=True))
        latest = max((d for d in values if d is not None), default=None)
        if latest is None: raise RuntimeError('No valid dates in column D')
        return latest
    finally: book.close()


def safe(obj, key, default=None):
    try: return getattr(obj, key)
    except Exception: return default


def find(s, path):
    try: return s.FindById(path, False)
    except Exception: return None


def wait(check, label, seconds=90):
    deadline = time.monotonic() + seconds
    while time.monotonic() < deadline:
        result = check()
        if result: return result
        time.sleep(POLL)
    raise TimeoutError(label)


def session(allowed):
    import win32com.client
    engine = win32com.client.GetObject('SAPGUI').GetScriptingEngine
    matches = []
    for ci in range(engine.Children.Count):
        con = engine.Children(ci)
        if '****' not in str(safe(con, 'Description', '')).upper(): continue
        for si in range(con.Children.Count):
            s = con.Children(si)
            if str(safe(s.Info, 'Transaction', '')).upper() in allowed:
                matches.append(s)
    if len(matches) != 1: raise RuntimeError(f'Expected one **** session in {allowed}; found {len(matches)}')
    return matches[0]


def state(s, program, screen):
    if safe(s, 'Busy', True): return False
    info = s.Info
    return (str(info.Transaction).upper() == 'ZQ_ME_001' and str(info.Program) == program
            and str(info.ScreenNumber).lstrip('0') == screen)


def set_field(s, path, value):
    obj = find(s, path)
    if obj is None: raise RuntimeError('Missing SAP field ' + path)
    obj.Text = value
    if str(obj.Text).strip() != value: raise RuntimeError('SAP field readback failed: ' + path)


def clear_zq_defaults(s):
    """Find selection criteria by their SAP screen labels, not guessed IDs.

    Only the five unwanted defaults are cleared. Date and vendor controls
    remain under the existing script's logic. Stops on missing/ambiguous labels.
    """
    import re
    targets = {
        'purchasing document': 'Purchasing Document',
        'purchasing group': 'Purchasing Group',
        'storage location': 'Storage Location',
        'plant': 'Plant',
        'material number': 'Material Number',
    }
    root = find(s, 'wnd[0]/usr')
    if root is None:
        raise RuntimeError('ZQ_ME_001 selection container missing')
    stack = [root]
    label_ids = {}
    while stack:
        obj = stack.pop()
        name = str(safe(obj, 'Name', ''))
        text = str(safe(obj, 'Text', '')).strip().casefold()
        kind = str(safe(obj, 'Type', ''))
        if kind == 'GuiTextField' and text in targets:
            match = re.search(r'SP\$\d{5}', name)
            if match:
                label_ids.setdefault(text, set()).add(match.group())
        children = safe(obj, 'Children')
        if children is not None:
            try:
                for i in range(children.Count):
                    stack.append(children(i))
            except Exception:
                pass
    for label, title in targets.items():
        ids = label_ids.get(label, set())
        if len(ids) != 1:
            raise RuntimeError(f'Cannot uniquely identify ZQ field {title}: {sorted(ids)}')
        field_id = next(iter(ids))
        for endpoint in ('LOW', 'HIGH'):
            matches = []
            for prefix in ('ctxt', 'txt'):
                path = f'wnd[0]/usr/{prefix}{field_id}-{endpoint}'
                obj = find(s, path)
                if obj is not None:
                    matches.append((path, obj))
            if len(matches) != 1:
                raise RuntimeError(f'ZQ {title} {endpoint} control ambiguous or absent')
            path, obj = matches[0]
            obj.Text = ''
            if str(safe(obj, 'Text', '')).strip():
                raise RuntimeError('ZQ field did not clear: ' + path)
        print('[CLEAR] ZQ_ME_001:', title, 'From/To', flush=True)


def sap_worker(start, end):
    # Strict precondition: user starts at SAP Easy Access only.
    s = session(('SESSION_MANAGER',))
    wait(lambda: not safe(s, 'Busy', True), 'SAP idle at Easy Access', 30)
    if find(s, 'wnd[1]') is not None:
        raise RuntimeError('Unexpected SAP popup at Easy Access')
    print('[OK] SAP Easy Access confirmed at startup', flush=True)
    cmd = find(s, 'wnd[0]/tbar[0]/okcd')
    if cmd is None: raise RuntimeError('SAP command field missing')
    cmd.Text = '/nZQ_ME_001'
    s.FindById('wnd[0]').SendVKey(0)
    wait(lambda: state(s, '****', '1000'), 'Selection screen', 60)
    clear_zq_defaults(s)
    set_field(s, 'wnd[0]/usr/ctxtSP$00002-LOW', start)
    set_field(s, 'wnd[0]/usr/ctxtSP$00002-HIGH', end)
    print('[SAP] PO date:', start, 'to', end, flush=True)
    vendor = find(s, 'wnd[0]/usr/btn%_SP$00007_%_APP_%-VALU_PUSH')
    if vendor is None: raise RuntimeError('Vendor selection button missing')
    vendor.Press()
    wait(lambda: state(s, 'SAPLALDB', '3000') and find(s, 'wnd[1]') is not None,
         'Vendor selection dialog', 45)
    base = ('wnd[1]/usr/tabsTAB_STRIP/tabpSIVA/'
            'ssubSCREEN_HEADER:SAPLALDB:3010/tblSAPLALDBSINGLE/')
    for i, value in enumerate(VENDORS):
        set_field(s, base + f'ctxtRSCSEL_255-SLOW_I[1,{i}]', value)
    copy_button = find(s, 'wnd[1]/tbar[0]/btn[8]')
    if copy_button is None or 'Copy' not in str(safe(copy_button, 'Tooltip', '')):
        raise RuntimeError('Vendor Copy F8 not verified')
    copy_button.Press()
    wait(lambda: state(s, '****', '1000') and find(s, 'wnd[1]') is None,
         'Return from vendor selection', 60)
    execute = find(s, 'wnd[0]/tbar[1]/btn[8]')
    if execute is None or 'Execute' not in str(safe(execute, 'Tooltip', '')):
        raise RuntimeError('Execute button not verified')
    execute.Press()
    wait(lambda: state(s, 'SAPLAQRUNT', '500'), 'Results grid', 1800)
    grid = find(s, 'wnd[0]/usr/cntlCONTAINER/shellcont/shell')
    if grid is None or safe(grid, 'SubType') != 'GridView' or int(safe(grid, 'ColumnCount', 0)) != 145:
        raise RuntimeError('Expected 145-column ALV grid missing')
    print('[SAP] Results:', grid.RowCount, 'rows', flush=True)
    grid.PressToolbarContextButton('&MB_EXPORT')
    grid.SelectContextMenuItem('&XXL')
    print('[SAP] Spreadsheet export command returned', flush=True)


def security_worker(target):
    from pywinauto import Desktop
    user32 = ctypes.windll.user32
    show = 0x8002
    callback_type = ctypes.WINFUNCTYPE(None, wintypes.HANDLE, wintypes.DWORD, wintypes.HWND,
                                       wintypes.LONG, wintypes.LONG, wintypes.DWORD, wintypes.DWORD)
    events = queue.Queue()
    def callback(hook, event, hwnd, object_id, child_id, thread_id, stamp):
        if object_id == 0 and hwnd: events.put(int(hwnd))
    callback_ref = callback_type(callback)
    hook = user32.SetWinEventHook(show, show, 0, callback_ref, 0, 0, 0)
    if not hook: raise RuntimeError('Windows event hook failed')
    print('[SECURITY] Event monitor ready', flush=True)
    expected = ('attemptingtocreatethefile', 'attemptingtoexecutethefollowingprogramordisplaythefollowingfile')
    approved = 0
    seen = set()
    deadline = time.monotonic() + 1800
    message = wintypes.MSG()
    try:
        while approved < 2 and time.monotonic() < deadline:
            while user32.PeekMessageW(ctypes.byref(message), 0, 0, 0, 1):
                user32.TranslateMessage(ctypes.byref(message))
                user32.DispatchMessageW(ctypes.byref(message))
            try: hwnd = events.get_nowait()
            except queue.Empty:
                time.sleep(.04)
                continue
            if hwnd in seen: continue
            length = user32.GetWindowTextLengthW(hwnd)
            if length <= 0: continue
            buffer = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buffer, length + 1)
            if buffer.value.strip() != 'SAP GUI Security': continue
            seen.add(hwnd)
            controls_deadline = time.monotonic() + 15
            while time.monotonic() < controls_deadline:
                try:
                    dialog = Desktop(backend='uia').window(handle=hwnd).wrapper_object()
                    controls = dialog.descendants()
                    def control(kind, aid, label=None):
                        matches = [c for c in controls if c.element_info.control_type == kind
                                   and c.element_info.automation_id == aid
                                   and (label is None or c.window_text().strip() == label)]
                        if len(matches) != 1: raise LookupError('Control not ready')
                        return matches[0]
                    text = control('Edit', '1000').get_value()
                    allow = control('Button', '1018', 'Allow')
                    control('Button', '1002', 'Deny')
                    remember = control('CheckBox', '1019', 'Remember My Decision')
                    if remember.get_toggle_state() != 0: raise ValueError('Remember My Decision checked')
                    normalized = ''.join(text.casefold().split())
                    if ''.join(str(target).casefold().split()) not in normalized:
                        raise ValueError('Security path differs: ' + text)
                    if expected[approved] not in normalized:
                        raise ValueError('Unexpected security operation: ' + text)
                    allow.click_input()
                    approved += 1
                    print(f'[SECURITY] Allow {approved}/2 verified and clicked', flush=True)
                    break
                except LookupError:
                    time.sleep(.1)
            else: raise TimeoutError('Security controls did not become ready')
        if approved != 2: raise TimeoutError('Both security prompts were not handled')
    finally:
        user32.UnhookWinEvent(hook)


def save_as(target, worker):
    """Handle native SAP Save As using Win32 IDs first, UIA as fallback.

    The previous UIA-only scan assumed automation ID 1001 was unique, but
    Windows file dialogs can expose multiple edits with that ID. Never
    silently retry a failed write; report the exact control problem.
    """
    from pywinauto import Desktop
    from pywinauto.findwindows import ElementNotFoundError
    from pywinauto.application import Application
    import ctypes
    from ctypes import wintypes

    user32 = ctypes.windll.user32
    desktop = Desktop(backend='uia')
    deadline = time.monotonic() + 1800
    notice = time.monotonic()
    while time.monotonic() < deadline:
        if worker.poll() is not None:
            raise RuntimeError(f'SAP worker exited before Save As (exit {worker.returncode})')
        # Win32 EnumWindows locates the real top-level dialog even if UIA
        # exposes a different class or wrapper.
        handles = []
        callback_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def collect(hwnd, unused):
            length = user32.GetWindowTextLengthW(hwnd)
            if length:
                buffer = ctypes.create_unicode_buffer(length + 1)
                user32.GetWindowTextW(hwnd, buffer, length + 1)
                if buffer.value.strip() == 'Save As' and user32.IsWindowVisible(hwnd):
                    handles.append(int(hwnd))
            return True
        callback = callback_type(collect)
        user32.EnumWindows(callback, 0)
        handles = list(dict.fromkeys(handles))
        if len(handles) > 1:
            raise RuntimeError('Multiple visible Save As windows; refusing to guess')
        if handles:
            hwnd = handles[0]
            # Win32 controls are reliable for the Windows Common File Dialog.
            try:
                win = Application(backend='win32').connect(handle=hwnd).window(handle=hwnd)
                filename = win.child_window(control_id=1001, class_name='Edit')
                save = win.child_window(control_id=1, class_name='Button')
                if filename.exists(timeout=.2) and save.exists(timeout=.2):
                    filename.set_edit_text(str(target))
                    if filename.window_text().strip() != str(target):
                        raise RuntimeError('Win32 filename readback mismatch')
                    print('[SAVE AS] Win32 controls verified:', target, flush=True)
                    # Win32 can see the filename but its Save wrapper may be
                    # reported disabled in this 32-bit SAP-hosted dialog.
                    # Click the actual UIA Save control instead.
                    uia_window = desktop.window(handle=hwnd).wrapper_object()
                    uia_buttons = [c for c in uia_window.descendants()
                                   if c.element_info.control_type == 'Button'
                                   and c.window_text().strip() == 'Save'
                                   and c.element_info.automation_id == '1']
                    if len(uia_buttons) != 1 or not uia_buttons[0].is_enabled():
                        raise RuntimeError('UIA Save button unavailable after filename entry')
                    uia_buttons[0].click_input()
                    print('[SAVE AS] Save clicked through UIA', flush=True)
                    return
            except RuntimeError:
                raise
            except Exception:
                pass
            # UIA fallback: restrict to a single filename ComboBox host.
            try:
                win = desktop.window(handle=hwnd).wrapper_object()
                hosts = [c for c in win.descendants()
                         if c.element_info.control_type == 'ComboBox'
                         and c.element_info.automation_id == 'FileNameControlHost']
                if len(hosts) == 1:
                    edits = [c for c in hosts[0].descendants()
                             if c.element_info.control_type == 'Edit']
                    saves = [c for c in win.descendants()
                             if c.element_info.control_type == 'Button'
                             and c.element_info.automation_id == '1'
                             and c.window_text().strip() == 'Save']
                    if len(edits) == 1 and len(saves) == 1 and saves[0].is_enabled():
                        edits[0].set_edit_text(str(target))
                        if edits[0].get_value().strip() != str(target):
                            raise RuntimeError('UIA filename readback mismatch')
                        print('[SAVE AS] UIA controls verified:', target, flush=True)
                        saves[0].click_input()
                        return
            except RuntimeError:
                raise
            except Exception:
                pass
            if time.monotonic() - notice > 10:
                print('[WAIT] Save As detected, but filename/Save controls not yet verified', flush=True)
                notice = time.monotonic()
        elif time.monotonic() - notice > 30:
            print('[WAIT] Save As has not appeared yet', flush=True)
            notice = time.monotonic()
        time.sleep(.3)
    raise TimeoutError('Save As controls could not be verified within 30 minutes')


def append_data(export, start, end):
    """Append qualifying new-date records only; preserve existing rows and styles."""
    from openpyxl import load_workbook
    print('[EXCEL] Reading temporary export', flush=True)
    source = load_workbook(export, read_only=True, data_only=True)
    try:
        incoming = source.active
        n = 145
        incoming_header = [str(v or '').strip().casefold() for v in
                           next(incoming.iter_rows(max_row=1, max_col=n, values_only=True))]
        additions = []
        for row in incoming.iter_rows(min_row=2, max_col=n, values_only=True):
            if not str(row[9] or '').strip().upper().startswith(PREFIXES):
                continue
            d = parse_date(row[3])
            if d is None or not start <= d <= end:
                raise RuntimeError('Unexpected document date in qualifying export')
            record = list(row)
            record[3] = datetime.combine(d, datetime.min.time())
            additions.append(record)
        print(f'[EXCEL] Qualifying export rows: {len(additions)}', flush=True)
    finally:
        source.close()
    pending = MASTER.with_name('ZQME001_pending_update.xlsx')
    if pending.exists():
        raise RuntimeError('Pending update already exists; inspect it first')
    if not additions:
        print('[EXCEL] No qualifying rows; master unchanged. Review description column J if unexpected.', flush=True)
        return
    print('[EXCEL] Opening master workbook', flush=True)
    master = load_workbook(MASTER)
    try:
        dest = master.active
        header = [str(dest.cell(1, c).value or '').strip().casefold()
                  for c in range(1, n + 1)]
        if header != incoming_header:
            raise RuntimeError('Export and master headers do not match')
        # Identify existing PO item per plant; do not duplicate overlapping days.
        def po_key(record):
            return (str(record[0] or '').strip(), str(record[1] or '').strip(),
                    str(record[7] or '').strip())
        known = {(str(a or '').strip(), str(b or '').strip(), str(h or '').strip())
                 for a, b, h in ((dest.cell(r, 1).value, dest.cell(r, 2).value,
                                   dest.cell(r, 8).value) for r in range(2, dest.max_row + 1))}
        additions = [record for record in additions if not (po_key(record) in known or known.add(po_key(record)))]
        print('[EXCEL] New PO items after duplicate check:', len(additions), flush=True)
        if not additions:
            print('[EXCEL] Master unchanged; all qualifying PO items already present.', flush=True)
            return
        old_count = dest.max_row
        template = [copy(dest.cell(old_count, c)._style) for c in range(1, n + 1)]
        for record in additions:
            dest.append(record)
            row_num = dest.max_row
            for c in range(1, n + 1):
                dest.cell(row_num, c)._style = copy(template[c - 1])
            dest.cell(row_num, 4).number_format = 'dd/mm/yyyy'
        print('[EXCEL] Saving updated master to pending file', flush=True)
        master.save(pending)
        verified = load_workbook(pending, read_only=True, data_only=True)
        try:
            if (verified.active.max_row != old_count + len(additions)
                    or verified.active['D1'].value != dest['D1'].value):
                raise RuntimeError('Pending workbook validation failed')
        finally:
            verified.close()
        os.replace(pending, MASTER)
        print('[EXCEL] Master updated; rows appended:', len(additions), flush=True)
    finally:
        master.close()


def close_export(target):
    import win32com.client
    try: excel = win32com.client.GetActiveObject('Excel.Application')
    except Exception: return
    expected = ntpath.normcase(ntpath.normpath(str(target)))
    matches = [wb for wb in excel.Workbooks if ntpath.normcase(ntpath.normpath(str(wb.FullName))) == expected]
    if len(matches) > 1: raise RuntimeError('Ambiguous temporary export workbook')
    if matches: matches[0].Close(SaveChanges=False)


def easy_access():
    s = session(('ZQ_ME_001', 'SESSION_MANAGER'))
    if str(s.Info.Transaction).upper() == 'SESSION_MANAGER': return
    wait(lambda: not safe(s, 'Busy', True), 'SAP busy before return', 90)
    if find(s, 'wnd[1]') is not None: raise RuntimeError('SAP popup still open')
    cmd = find(s, 'wnd[0]/tbar[0]/okcd')
    if cmd is None: raise RuntimeError('SAP command field missing')
    cmd.Text = '/n'
    s.FindById('wnd[0]').SendVKey(0)
    wait(lambda: not safe(s, 'Busy', True) and str(s.Info.Transaction).upper() == 'SESSION_MANAGER',
         'SAP Easy Access not confirmed', 60)
    print('[SAP] Easy Access confirmed', flush=True)


def verify_export_ready(target, timeout=120):
    """Require a readable complete XLSX, not merely an existing filename."""
    from openpyxl import load_workbook
    last_error = None
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        try:
            if target.exists() and target.stat().st_size > 1000:
                wb = load_workbook(target, read_only=True, data_only=True)
                try:
                    sh = wb.active
                    header = next(sh.iter_rows(max_row=1, max_col=145, values_only=True))
                    if len(header) != 145 or sh.max_row is None or sh.max_row < 1:
                        raise RuntimeError('Unexpected export structure')
                    return
                finally:
                    wb.close()
        except (OSError, ValueError, RuntimeError, EOFError, KeyError) as exc:
            last_error = exc
        time.sleep(.5)
    raise RuntimeError(f'Export not ready/readable: {last_error}')


def consolidate_existing(target, start, end):
    """Process only a validated, already downloaded export. No SAP query."""
    if MASTER.with_name('ZQME001_pending_update.xlsx').exists():
        raise RuntimeError('Pending master update exists; inspect before recovery')
    verify_export_ready(target)
    print('[RECOVERY] Valid export found; skipping SAP download', flush=True)
    append_data(target, start, end)
    print('[EXCEL] Master update completed', flush=True)
    # SAP may launch Excel asynchronously even after its security approval.
    # Deleting the dated export immediately can trigger Excel file-not-found
    # dialogs. Retain the verified dated export; never unlink it in this run.
    print('[CLEANUP] Dated SAP export retained to avoid Excel open/delete race:', target, flush=True)
    easy_access()
    print('[DONE] ZQ_ME_001 incremental update completed', flush=True)


def main():
    latest = latest_date()
    end = date.today() - timedelta(days=1)
    # Recheck four days BEFORE the latest date already in the master, through yesterday.
    start = latest - timedelta(days=4)
    print('[DATE] Latest:', latest, 'SAP range:', start, 'to', end, flush=True)
    if start > end:
        print('[DONE] Already up to date', flush=True)
        return
    target = FOLDER / ('ZQME001_' + date.today().strftime('%d%m%Y') + '.xlsx')
    if target.exists():
        consolidate_existing(target, start, end)
        return
    if MASTER.with_name('ZQME001_pending_update.xlsx').exists():
        raise RuntimeError('Pending master update exists; inspect before exporting')
    monitor = subprocess.Popen([sys.executable, '-u', str(Path(__file__).resolve()), '--security', str(target)],
                               stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1)
    ready = threading.Event()
    def relay():
        for line in monitor.stdout:
            print(line.rstrip(), flush=True)
            if '[SECURITY] Event monitor ready' in line: ready.set()
    threading.Thread(target=relay, daemon=True).start()
    if not ready.wait(15):
        monitor.terminate()
        raise RuntimeError('Security event monitor not ready')
    worker = subprocess.Popen([sys.executable, '-u', str(Path(__file__).resolve()), '--sap',
                               start.strftime('%d%m%Y'), end.strftime('%d%m%Y')])
    try:
        save_as(target, worker)
        wait(lambda: monitor.poll() is not None, 'Two security approvals', 180)
        if monitor.returncode != 0: raise RuntimeError('Security monitor failed')
        verify_export_ready(target)
        print('[EXPORT] Spreadsheet readable; security approvals completed', flush=True)
        # The SAP worker can hang during COM cleanup after its last export
        # message. Its lifetime is not proof that the XLSX is incomplete.
        try:
            worker.wait(timeout=8)
        except subprocess.TimeoutExpired:
            print('[SAP] Export worker still active after verified export; stopping worker only', flush=True)
            worker.terminate()
            try: worker.wait(timeout=5)
            except subprocess.TimeoutExpired:
                worker.kill()
                worker.wait(timeout=5)
        if worker.returncode not in (0, -15, 1):
            print('[SAP] Worker exit:', worker.returncode, '(export independently verified)', flush=True)
        consolidate_existing(target, start, end)
    finally:
        if monitor.poll() is None:
            monitor.terminate()
            try: monitor.wait(timeout=5)
            except subprocess.TimeoutExpired: monitor.kill()
        if worker.poll() is None:
            worker.terminate()
            try: worker.wait(timeout=5)
            except subprocess.TimeoutExpired: worker.kill()


if __name__ == '__main__':
    try:
        if '--security' in sys.argv: security_worker(Path(sys.argv[2]))
        elif '--sap' in sys.argv: sap_worker(sys.argv[2], sys.argv[3])
        else: main()
    except Exception as exc:
        print('STOPPED:', type(exc).__name__, str(exc), flush=True)
        sys.exit(1)
