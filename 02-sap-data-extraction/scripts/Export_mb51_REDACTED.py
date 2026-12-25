# NOTICE: REDACTED VERSION
# Sensitive organizational identifiers and configuration values are replaced with "****".
# Original function structure and automation sequence are preserved.
# Portfolio demonstration only; not intended for execution.

"""MB51 incremental export and append v2. Windows SAP GUI + pywin32 + pywinauto + openpyxl.

C02 SAP Easy Access -> MB51 ****/101 from latest posting date + 1 through yesterday
-> Detail List -> List/Export/Spreadsheet -> MB51_ddmmyyyy.xlsx
-> verify two SAP GUI Security permissions -> filter ****/****/****/**** -> append
into MB51.xlsx and sort by Posting Date. Does not overwrite the SAP export.

LIVE: writes the existing MB51.xlsx. First test with a workbook copy.
"""
import ctypes
from ctypes import wintypes
from datetime import date, datetime, timedelta
from pathlib import Path
import os
import queue
import subprocess
import sys
import time

FOLDER = Path(r'****')
MASTER = FOLDER / 'MB51.xlsx'
PREFIXES = ('****', '****', '****', '****')
POLL = 0.2


def latest_posting_date():
    from openpyxl import load_workbook
    book = load_workbook(MASTER, read_only=True, data_only=True)
    try:
        sheet = book.active
        if str(sheet['E1'].value).strip().lower() != 'posting date':
            raise RuntimeError('MB51 column E is not Posting Date')
        latest = None
        for row in sheet.iter_rows(min_row=2, min_col=5, max_col=5, values_only=True):
            value = row[0]
            if isinstance(value, datetime): value = value.date()
            elif isinstance(value, str):
                value = parse_date(value)
            if isinstance(value, date) and (latest is None or value > latest):
                latest = value
        if latest is None: raise RuntimeError('No valid posting dates in MB51 column E')
        return latest
    finally:
        book.close()


def parse_date(value):
    if isinstance(value, datetime): return value.date()
    if isinstance(value, date): return value
    text = str(value).strip()
    for fmt in ('%d.%m.%Y', '%d/%m/%Y', '%Y-%m-%d', '%d%m%Y'):
        try: return datetime.strptime(text, fmt).date()
        except ValueError: pass
    return None


def safe(obj, name, default=None):
    try: return getattr(obj, name)
    except Exception: return default


def sap_find(session, path):
    try: return session.FindById(path, False)
    except Exception: return None


def wait_for(predicate, label, timeout=90):
    end = time.monotonic() + timeout
    while time.monotonic() < end:
        result = predicate()
        if result: return result
        time.sleep(POLL)
    raise TimeoutError(label)


def sap_session():
    import win32com.client
    app = win32com.client.GetObject('SAPGUI').GetScriptingEngine
    sessions = []
    for i in range(app.Children.Count):
        con = app.Children(i)
        if '****' not in str(safe(con, 'Description', '')).upper(): continue
        for j in range(con.Children.Count):
            ses = con.Children(j)
            if safe(ses, 'Busy', True): continue
            if str(safe(ses.Info, 'Transaction', '')).upper() == 'SESSION_MANAGER':
                sessions.append(ses)
    if len(sessions) != 1: raise RuntimeError('Expected one idle **** SAP Easy Access session')
    return sessions[0]


def state(s, program, screen):
    if safe(s, 'Busy', True): return False
    info = s.Info
    return (str(safe(info, 'Transaction', '')).upper() == 'MB51' and
            str(safe(info, 'Program', '')) == program and
            str(safe(info, 'ScreenNumber', '')).lstrip('0') == screen)


def set_field(s, path, expected):
    obj = sap_find(s, path)
    if obj is None: raise RuntimeError('SAP field missing: ' + path)
    if str(safe(obj, 'Text', '')).strip() != expected: obj.Text = expected
    if str(safe(obj, 'Text', '')).strip() != expected:
        raise RuntimeError('SAP readback mismatch: ' + path)


def clear_mb51_defaults(s):
    """Clear only unwanted SAP defaults, both range endpoints."""
    for field in ('MATNR', 'WERKS', 'LGORT'):
        for endpoint in ('LOW', 'HIGH'):
            path = f'wnd[0]/usr/ctxt{field}-{endpoint}'
            obj = sap_find(s, path)
            if obj is None:
                raise RuntimeError('Required MB51 selection field missing: ' + path)
            obj.Text = ''
            if str(safe(obj, 'Text', '')).strip():
                raise RuntimeError('MB51 field did not clear: ' + path)
    print('[CLEAR] MB51 Material, Plant, Storage Location (From/To) empty', flush=True)


def sap_worker(start_text, end_text):
    s = sap_session()
    cmd = sap_find(s, 'wnd[0]/tbar[0]/okcd')
    if cmd is None: raise RuntimeError('SAP command field missing')
    cmd.Text = '/nMB51'
    s.FindById('wnd[0]').SendVKey(0)
    wait_for(lambda: state(s, 'RM07DOCS', '1000'), 'MB51 selection screen', 45)
    clear_mb51_defaults(s)
    for path, value in (
        ('wnd[0]/usr/ctxtWERKS-LOW', '****'),
        ('wnd[0]/usr/ctxtBWART-LOW', '101'),
        ('wnd[0]/usr/ctxtBUDAT-LOW', start_text),
        ('wnd[0]/usr/ctxtBUDAT-HIGH', end_text),
    ):
        set_field(s, path, value)
    print(f'[SAP] MB51 plant ****, movement 101, dates {start_text} to {end_text}', flush=True)
    execute = sap_find(s, 'wnd[0]/tbar[1]/btn[8]')
    if execute is None or 'Execute' not in str(safe(execute, 'Tooltip', '')):
        raise RuntimeError('MB51 Execute button differs')
    execute.Press()
    wait_for(lambda: state(s, 'SAPMSSY0', '120'), 'MB51 initial result screen', 600)
    detail = sap_find(s, 'wnd[0]/tbar[1]/btn[48]')
    if detail is None or 'Detail List' not in str(safe(detail, 'Tooltip', '')):
        raise RuntimeError('MB51 Detail List button differs')
    detail.Press()
    wait_for(lambda: state(s, 'SAPLSLVC_FULLSCREEN', '500'), 'MB51 Detail List', 120)
    grid = sap_find(s, 'wnd[0]/usr/cntlGRID1/shellcont/shell')
    if grid is None or safe(grid, 'SubType') != 'GridView':
        raise RuntimeError('MB51 ALV grid missing')
    rows = int(safe(grid, 'RowCount', 0))
    if rows <= 0 or int(safe(grid, 'ColumnCount', 0)) != 25:
        raise RuntimeError(f'Unexpected MB51 grid {rows} rows')
    print(f'[SAP] Detail List {rows} rows, 25 columns', flush=True)
    export = sap_find(s, 'wnd[0]/mbar/menu[0]/menu[1]/menu[1]')
    if export is None or 'Spreadsheet' not in str(safe(export, 'Text', '')):
        raise RuntimeError('MB51 Spreadsheet menu item differs')
    print('[ACTION] List > Export > Spreadsheet', flush=True)
    export.Select()
    print('[SAP] Spreadsheet command returned', flush=True)


def security_monitor(target):
    from pywinauto import Desktop
    user32 = ctypes.windll.user32
    SHOW = 0x8002
    callback_type = ctypes.WINFUNCTYPE(None, wintypes.HANDLE, wintypes.DWORD,
                                       wintypes.HWND, wintypes.LONG, wintypes.LONG,
                                       wintypes.DWORD, wintypes.DWORD)
    events = queue.Queue()
    def callback(hook, event, hwnd, obj, child, thread, stamp):
        if obj == 0 and hwnd: events.put(int(hwnd))
    callback_fn = callback_type(callback)
    hook = user32.SetWinEventHook(SHOW, SHOW, 0, callback_fn, 0, 0, 0)
    if not hook: raise RuntimeError('Security WinEvent hook failed')
    print('[SECURITY] Event monitor ready', flush=True)
    steps = ('attemptingtocreatethefile', 'attemptingtoexecutethefollowingprogramordisplaythefollowingfile')
    approved = 0
    seen = set()
    deadline = time.monotonic() + 900
    msg = wintypes.MSG()
    try:
        while time.monotonic() < deadline and approved < 2:
            while user32.PeekMessageW(ctypes.byref(msg), 0, 0, 0, 1):
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
            try: hwnd = events.get_nowait()
            except queue.Empty:
                time.sleep(.04)
                continue
            if hwnd in seen: continue
            length = user32.GetWindowTextLengthW(hwnd)
            if length <= 0: continue
            buf = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buf, length + 1)
            if buf.value.strip() != 'SAP GUI Security': continue
            seen.add(hwnd)
            end = time.monotonic() + 15
            while time.monotonic() < end:
                try:
                    win = Desktop(backend='uia').window(handle=hwnd).wrapper_object()
                    controls = win.descendants()
                    def control(kind, aid, label=None):
                        found = [c for c in controls if c.element_info.control_type == kind
                                 and c.element_info.automation_id == aid
                                 and (label is None or c.window_text().strip() == label)]
                        if len(found) != 1: raise LookupError('Security control not ready')
                        return found[0]
                    text = control('Edit', '1000').get_value()
                    allow = control('Button', '1018', 'Allow')
                    control('Button', '1002', 'Deny')
                    remember = control('CheckBox', '1019', 'Remember My Decision')
                    if remember.get_toggle_state() != 0:
                        raise ValueError('Remember My Decision is selected')
                    norm = ''.join(text.casefold().split())
                    if ''.join(str(target).casefold().split()) not in norm:
                        raise ValueError('Unexpected security file path: ' + text)
                    if steps[approved] not in norm:
                        raise ValueError(f'Unexpected security operation {approved+1}: {text}')
                    print(f'[SECURITY] Verified permission {approved+1}/2: {text!r}', flush=True)
                    allow.click_input()
                    approved += 1
                    print(f'[OK] Allow {approved}/2 clicked', flush=True)
                    break
                except LookupError:
                    time.sleep(.1)
            else:
                raise TimeoutError('Security dialog controls not ready')
        if approved != 2: raise TimeoutError(f'Only {approved}/2 permissions completed')
        print('[DONE] Both MB51 security permissions approved', flush=True)
    finally:
        user32.UnhookWinEvent(hook)


def save_dialog(target, worker=None):
    from pywinauto import Desktop
    desktop = Desktop(backend='uia')
    end = time.monotonic() + 1800  # MB51 may take many minutes to read documents.
    last_notice = time.monotonic()
    while time.monotonic() < end:
        if worker is not None and worker.poll() is not None:
            raise RuntimeError(f'SAP worker exited before Save As (exit {worker.returncode})')
        if time.monotonic() - last_notice >= 30:
            print('[WAIT] SAP is still loading MB51; Save As not ready', flush=True)
            last_notice = time.monotonic()
        matches = [w for w in desktop.windows()
                   if w.window_text().strip() == 'Save As' and w.class_name() == '#32770']
        if len(matches) > 1: raise RuntimeError('Multiple Save As windows')
        if len(matches) == 1:
            spec = desktop.window(handle=matches[0].handle)
            field = spec.child_window(auto_id='1001', control_type='Edit')
            button = spec.child_window(auto_id='1', control_type='Button')
            try:
                if field.exists(timeout=.2) and button.exists(timeout=.2) and button.is_enabled():
                    if button.window_text().strip() != 'Save':
                        raise RuntimeError('Save button label differs')
                    field.set_edit_text(str(target))
                    if field.get_value().strip() != str(target):
                        raise RuntimeError('Save As filename readback failed')
                    print('[ACTION] Save As', target, flush=True)
                    button.click_input()
                    return
            except RuntimeError: raise
            except Exception: pass
        time.sleep(.3)
    raise TimeoutError('Save As controls unavailable after 30 minutes; inspect SAP')


def append_export(export_path, start, end):
    from openpyxl import load_workbook
    source = load_workbook(export_path, read_only=True, data_only=True)
    try:
        incoming = source.active
        master = load_workbook(MASTER)
        try:
            dest = master.active
            headers = [str(dest.cell(1, c).value or '').strip().casefold() for c in range(1, 26)]
            other = [str(x or '').strip().casefold() for x in next(incoming.iter_rows(min_row=1,max_row=1,max_col=25,values_only=True))]
            if headers != other:
                raise RuntimeError('Export and master column headers differ; no append')
            additions = []
            for row in incoming.iter_rows(min_row=2, max_col=25, values_only=True):
                desc = str(row[10] or '').strip().upper()
                movement = str(row[7] or '').strip()
                posting = parse_date(row[4])
                if not desc.startswith(PREFIXES) or movement != '101': continue
                if posting is None or not (start <= posting <= end):
                    raise RuntimeError('Unexpected posting date in filtered export')
                additions.append(list(row))
            print('[EXCEL] Qualified new rows:',len(additions),flush=True)
            # Carry the existing master cell formatting into newly appended rows.
            from copy import copy
            original_last_row = dest.max_row
            template_styles = [copy(dest.cell(original_last_row, c)._style) for c in range(1, 26)]
            # Material document + document item uniquely identify an MB51 movement.
            def doc_key(row):
                return (str(row[2] or '').strip(), str(row[3] or '').strip())
            known = {(str(c or '').strip(), str(d or '').strip())
                     for c, d in dest.iter_rows(min_row=2, min_col=3, max_col=4, values_only=True)}
            added_count = 0
            skipped_count = 0
            for row in additions:
                key = doc_key(row)
                if key in known:
                    skipped_count += 1
                    continue
                known.add(key)
                dest.append(row)
                added_count += 1
                for c, template_style in enumerate(template_styles, 1):
                    dest.cell(dest.max_row, c)._style = copy(template_style)
            print('[EXCEL] New rows:', added_count, '| duplicates skipped:', skipped_count, flush=True)
            if not added_count:
                print('[EXCEL] Master unchanged; all qualifying records already present.', flush=True)
                return
            # Preserve the master header and order records chronologically.
            rows = list(dest.iter_rows(min_row=2, max_col=25, values_only=True))
            rows.sort(key=lambda r: parse_date(r[4]) or date.min)
            for index, row in enumerate(rows, 2):
                for column, value in enumerate(row, 1):
                    dest.cell(index, column).value = value
            # Write to a temporary workbook and replace only after a valid save.
            tmp = MASTER.with_name('MB51_pending_update.xlsx')
            if tmp.exists(): raise RuntimeError('Pending update already exists; inspect it first')
            try:
                master.save(tmp)
                check = load_workbook(tmp, read_only=True)
                try:
                    if check.active.max_row != dest.max_row:
                        raise RuntimeError('Updated workbook row-count verification failed')
                finally: check.close()
                os.replace(tmp, MASTER)
            except Exception:
                print('[STOP] Master was not replaced; pending file may require inspection')
                raise
            print('[DONE] MB51.xlsx updated:',added_count,'rows appended',flush=True)
        finally:
            master.close()
    finally:
        source.close()




def close_export_workbook(target):
    """Close only the SAP-generated export, never MB51.xlsx or other books.

    Excel can open SAP exports automatically. Use the full path, not just the
    filename, to prevent closing a similarly named workbook elsewhere.
    If Excel COM is unavailable, do not force-close Excel or kill processes.
    """
    import ntpath
    import time
    import win32com.client

    expected = ntpath.normcase(ntpath.normpath(str(target)))
    try:
        excel = win32com.client.GetActiveObject('Excel.Application')
    except Exception as exc:
        print('[EXCEL] Running Excel instance not accessible:', type(exc).__name__, flush=True)
        print('[EXCEL] Will attempt deletion; if file is locked it will be retained.', flush=True)
        return

    deadline = time.monotonic() + 15
    while time.monotonic() < deadline:
        try:
            matches = []
            for index in range(1, excel.Workbooks.Count + 1):
                workbook = excel.Workbooks(index)
                full_name = str(workbook.FullName)
                if ntpath.normcase(ntpath.normpath(full_name)) == expected:
                    matches.append(workbook)
            if len(matches) > 1:
                raise RuntimeError('More than one matching export workbook; refusing to close')
            if not matches:
                print('[EXCEL] Export workbook is not open in connected Excel instance', flush=True)
                return
            print('[EXCEL] Closing only the dated export:', target.name, flush=True)
            matches[0].Close(SaveChanges=False)
            time.sleep(0.25)
        except RuntimeError:
            raise
        except Exception as exc:
            raise RuntimeError('Unable to close the dated export safely: ' + str(exc)) from exc
    raise TimeoutError('Export workbook remained open after close request')


def delete_export_after_success(target):
    """Delete only after successful MB51 master update and workbook closure."""
    close_export_workbook(target)
    try:
        target.unlink()
    except (PermissionError, OSError) as exc:
        raise RuntimeError(
            f'Updated MB51.xlsx was saved, but temporary export could not be deleted: {target}. '
            'The file may still be open in another Excel process. '
            'Do not rerun the SAP import blindly.'
        ) from exc
    print('[CLEANUP] Dated export deleted:', target, flush=True)


def return_to_easy_access():
    """Return the original **** SAP session to Easy Access and verify state."""
    import win32com.client
    app = win32com.client.GetObject('SAPGUI').GetScriptingEngine
    candidates = []
    for i in range(app.Children.Count):
        con = app.Children(i)
        if '****' not in str(safe(con, 'Description', '')).upper():
            continue
        for j in range(con.Children.Count):
            ses = con.Children(j)
            if str(safe(ses.Info, 'Transaction', '')).upper() in ('MB51', 'SESSION_MANAGER'):
                candidates.append(ses)
    if len(candidates) != 1:
        raise RuntimeError('Cannot identify exactly one **** MB51/Easy Access session for return')
    s = candidates[0]
    if str(safe(s.Info, 'Transaction', '')).upper() == 'SESSION_MANAGER':
        print('[SAP] Already at SAP Easy Access', flush=True)
        return
    wait_for(lambda: not safe(s, 'Busy', True), 'SAP still busy before returning', 60)
    if sap_find(s, 'wnd[1]') is not None:
        raise RuntimeError('SAP modal dialog still open; cannot safely navigate')
    cmd = sap_find(s, 'wnd[0]/tbar[0]/okcd')
    if cmd is None:
        raise RuntimeError('SAP command field unavailable for return')
    cmd.Text = '/n'
    s.FindById('wnd[0]').SendVKey(0)
    wait_for(lambda: not safe(s, 'Busy', True) and
             str(safe(s.Info, 'Transaction', '')).upper() == 'SESSION_MANAGER',
             'SAP Easy Access not confirmed', 60)
    print('[SAP] SAP Easy Access confirmed', flush=True)


def main():
    latest = latest_posting_date()
    end = date.today() - timedelta(days=1)
    # Recheck four days BEFORE the latest date already in the master, through yesterday.
    start = latest - timedelta(days=4)
    print('[DATE] Latest MB51:',latest.strftime('%d/%m/%Y'),flush=True)
    print('[DATE] SAP range:',start.strftime('%d%m%Y'),'to',end.strftime('%d%m%Y'),flush=True)
    if start > end:
        print('[DONE] Already current through yesterday; no SAP query needed')
        return
    if not FOLDER.is_dir(): raise RuntimeError('Export folder unavailable')
    target = FOLDER / ('MB51_' + date.today().strftime('%d%m%Y') + '.xlsx')
    if target.exists(): raise RuntimeError('Dated export already exists; refusing to overwrite: '+str(target))
    # Start security monitoring before SAP initiates the export.
    monitor = subprocess.Popen([sys.executable,'-u',str(Path(__file__).resolve()),'--security',str(target)], stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, bufsize=1)
    # Ensure Windows event hooks are registered BEFORE SAP can open security prompts.
    import threading
    monitor_ready = threading.Event()
    def relay():
        for line in monitor.stdout:
            print(line.rstrip(), flush=True)
            if '[SECURITY] Event monitor ready' in line:
                monitor_ready.set()
    relay_thread = threading.Thread(target=relay, daemon=True)
    relay_thread.start()
    if not monitor_ready.wait(15):
        monitor.terminate()
        raise RuntimeError('Security monitor failed to initialize')
    worker = subprocess.Popen([sys.executable,'-u',str(Path(__file__).resolve()),'--sap',start.strftime('%d%m%Y'),end.strftime('%d%m%Y')])
    try:
        print('[WAIT] Waiting for Windows Save As',flush=True)
        save_dialog(target, worker)
        deadline = time.monotonic() + 180
        while monitor.poll() is None and time.monotonic() < deadline:
            time.sleep(POLL)
        if monitor.poll() is None: raise TimeoutError('Security permissions timed out')
        if monitor.returncode != 0: raise RuntimeError('Security monitor failed; inspect SAP')
        deadline = time.monotonic() + 120
        while worker.poll() is None and time.monotonic() < deadline:
            time.sleep(POLL)
        if worker.poll() is None or worker.returncode != 0:
            raise RuntimeError('SAP export worker did not finish successfully')
        wait_for(lambda: target.exists() and target.stat().st_size > 1000,
                 'Exported file missing or empty',60)
        append_export(target,start,end)
        # Master has been saved and validated. Close only the exported
        # workbook before deleting it, then return SAP to Easy Access.
        # Excel can launch asynchronously after SAP security approval.
        # Do not delete the dated export during this run.
        print('[CLEANUP] Dated export retained to avoid Excel open/delete race:', target, flush=True)
        return_to_easy_access()
    finally:
        if monitor.poll() is None:
            monitor.terminate()
            monitor.wait(timeout=5)
        if worker.poll() is None:
            print('[INFO] SAP worker remains active; stop or finish it before starting another run')


if __name__ == '__main__':
    try:
        if '--security' in sys.argv:
            security_monitor(Path(sys.argv[2]))
        elif '--sap' in sys.argv:
            sap_worker(sys.argv[2],sys.argv[3])
        else:
            main()
    except Exception as exc:
        print('STOPPED:',type(exc).__name__,exc,flush=True)
        sys.exit(1)
