"""CL30N export chain: SAP Easy Access -> results -> Spreadsheet -> Save As.
Windows dialogs are handled by pywinauto, with exact action/path checks.
If existing CL30N.xlsx cannot be replaced, stop safely; never delete it.
Requires pywin32 and pywinauto. SAP ****, English UI.
"""
import re
import sys
import subprocess
import time
from datetime import datetime
from pathlib import Path
from pywinauto import Desktop

FOLDER = Path(r'****')
PRIMARY = FOLDER / 'CL30N.xlsx'
POLL = .25


def attr(o, key, default=None):
    try: return getattr(o, key)
    except Exception: return default


def find(s, path):
    try: return s.FindById(path, False)
    except Exception: return None


def session():
    import win32com.client
    engine = win32com.client.GetObject('SAPGUI').GetScriptingEngine
    matches = []
    for i in range(engine.Children.Count):
        con = engine.Children(i)
        if '****' not in str(attr(con, 'Description', '')).upper(): continue
        for j in range(con.Children.Count):
            s = con.Children(j)
            if attr(s, 'Busy', True): continue
            if str(attr(s.Info, 'Transaction', '')).upper() == 'SESSION_MANAGER': matches.append(s)
    if len(matches) != 1: raise RuntimeError(f'Expected one **** SAP Easy Access session; found {len(matches)}')
    return matches[0]


def wait_for(predicate, label, seconds=90):
    end = time.monotonic()+seconds
    while time.monotonic()<end:
        try:
            result = predicate()
            if result: return result
        except Exception: pass
        time.sleep(POLL)
    raise TimeoutError(f'{label} not detected in {seconds}s')


def sap_state(s, program, screen):
    if attr(s, 'Busy', True): return False
    info=s.Info
    return (str(attr(info,'Transaction','')).upper()=='CL30N'
            and str(attr(info,'Program',''))==program
            and str(attr(info,'ScreenNumber','')).lstrip('0')==screen)


def windows_named(name):
    """Use the proven v13 UIA nested-window lookup for SAP GUI Security.

    Save As and Confirm Save As keep the existing native HWND detection.
    """
    desktop = Desktop(backend='uia')
    if name == 'SAP GUI Security':
        matches = []
        for top in desktop.windows():
            try:
                windows = [top] + [child for child in top.descendants()
                                   if child.element_info.control_type in ('Window', 'Pane')]
                for item in windows:
                    if item.window_text().strip() == name:
                        matches.append(item)
            except Exception:
                continue
        unique = {}
        for item in matches:
            unique[getattr(item, 'handle', id(item))] = item
        return list(unique.values())

    import ctypes
    from ctypes import wintypes
    user32 = ctypes.windll.user32
    found = []
    callback_type = ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)

    def inspect(hwnd, unused):
        length = user32.GetWindowTextLengthW(hwnd)
        if length:
            buf = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buf, length + 1)
            if buf.value.strip() == name:
                found.append(int(hwnd))
        return True

    callback = callback_type(inspect)
    user32.EnumWindows(callback, 0)
    user32.EnumChildWindows(0, callback, 0)
    result = []
    for hwnd in dict.fromkeys(found):
        try:
            result.append(desktop.window(handle=hwnd).wrapper_object())
        except Exception:
            continue
    return result


def dialog_control(win, typ, name, aid):
    controls=[x for x in win.descendants() if x.element_info.control_type==typ
              and x.element_info.automation_id==aid and (name is None or x.window_text().strip()==name)]
    if len(controls)!=1: raise RuntimeError(f'Expected one {name or typ} ({aid}), found {len(controls)}')
    return controls[0]


def normalize(text): return re.sub(r'\s+','',str(text)).casefold()


def security_step(expected_action, target, timeout=40):
    dialogs=wait_for(lambda: windows_named('SAP GUI Security'), 'SAP GUI Security', timeout)
    if len(dialogs)!=1: raise RuntimeError('Multiple SAP security dialogs; stopping')
    win=dialogs[0]
    msg=dialog_control(win,'Edit',None,'1000')
    try: text=msg.get_value()
    except Exception: text=msg.window_text()
    print('[SECURITY]',repr(text),flush=True)
    if normalize(target) not in normalize(text): raise RuntimeError('Unexpected SAP Security file path')
    if normalize(expected_action) not in normalize(text):
        raise RuntimeError('Unexpected SAP Security action; manual inspection required')
    remember=dialog_control(win,'CheckBox','Remember My Decision','1019')
    if remember.get_toggle_state()!=0: raise RuntimeError('Remember My Decision must be unchecked')
    allow=dialog_control(win,'Button','Allow','1018')
    dialog_control(win,'Button','Deny','1002')
    allow.click_input()
    print('[OK] Allowed verified security operation once')


def save_as(target):
    """Wait for the Save As *controls*, not just its early-created window."""
    desktop = Desktop(backend='uia')
    deadline = time.monotonic() + 120
    last = 'Save As not yet visible'
    while time.monotonic() < deadline:
        dialogs = windows_named('Save As')
        if len(dialogs) > 1:
            raise RuntimeError('Multiple Save As dialogs; no action')
        if len(dialogs) == 1:
            try:
                win = desktop.window(handle=dialogs[0].handle)
                field = win.child_window(auto_id='1001', control_type='Edit')
                save = win.child_window(auto_id='1', control_type='Button')
                if field.exists(timeout=0.2) and save.exists(timeout=0.2):
                    if save.window_text().strip() == 'Save' and save.is_enabled():
                        print('[OK] Save As controls ready', flush=True)
                        field.set_edit_text(str(target))
                        if field.get_value().strip() != str(target):
                            raise RuntimeError('Save As filename readback failed')
                        print('[ACTION] Save As', target, flush=True)
                        save.click_input()
                        return
                last = 'Save As visible, filename or Save button not ready'
            except (RuntimeError, ValueError):
                raise
            except Exception as exc:
                last = f'Save As controls still initializing: {type(exc).__name__}'
        time.sleep(.4)
    raise TimeoutError(last + '; 120 second timeout, no Save clicked')


def overwrite_if_shown(timeout=45):
    """Wait for nested Windows Confirm Save As; never advance before it is handled."""
    desktop = Desktop(backend='uia')
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        # Confirm Save As is nested in the parent Save As window on this PC.
        parents = windows_named('Save As')
        candidates = []
        for parent in parents:
            try:
                for child in parent.descendants():
                    if (child.window_text().strip() == 'Confirm Save As'
                            and child.element_info.control_type in ('Window', 'Pane')):
                        candidates.append(child)
            except Exception:
                pass
        # Also accept a top-level confirmation, if Windows exposes it that way.
        for top in desktop.windows():
            if top.window_text().strip() == 'Confirm Save As':
                candidates.append(top)
        unique = {}
        for c in candidates:
            unique[getattr(c, 'handle', id(c))] = c
        candidates = list(unique.values())
        if len(candidates) > 1:
            raise RuntimeError('Multiple overwrite confirmations; no action')
        if len(candidates) == 1:
            win = candidates[0]
            descendants = win.descendants()
            message = ' '.join(c.window_text() for c in descendants
                               if c.element_info.control_type in ('Text', 'Static'))
            if not all(x in normalize(message) for x in
                       ('cl30n.xlsx', 'alreadyexists', 'replaceit')):
                raise RuntimeError('Unexpected overwrite message: ' + repr(message))
            yes = [c for c in descendants if c.element_info.control_type == 'Button'
                   and c.window_text().strip() == 'Yes']
            no = [c for c in descendants if c.element_info.control_type == 'Button'
                  and c.window_text().strip() == 'No']
            if len(yes) != 1 or len(no) != 1:
                raise RuntimeError('Overwrite Yes/No controls not uniquely verified')
            print('[OK] CL30N overwrite prompt detected', flush=True)
            yes[0].click_input()
            print('[OK] Confirmed replacement once', flush=True)
            return
        time.sleep(.4)
    raise TimeoutError('Confirm Save As not detected; refusing to advance to Security')


def sap_worker():
    """Separate process because SAP scripting can block while Save As is open."""
    s=session()
    command=find(s,'wnd[0]/tbar[0]/okcd')
    if command is None: raise RuntimeError('SAP command field missing')
    command.Text='/nCL30N'
    s.FindById('wnd[0]').SendVKey(0)
    wait_for(lambda: sap_state(s,'SAPLCLSD','100'), 'CL30N initial screen')
    root='wnd[0]/usr/subCLASS_AND_ECM:SAPLCLSD:0210/'
    for suffix,value in [('ctxtCLSELINPUT-CLASS','****'),('ctxtCLSELINPUT-KLART','****')]:
        obj=find(s,root+suffix)
        if obj is None: raise RuntimeError('Missing CL30N field: '+suffix)
        obj.Text=value
        if str(obj.Text).strip()!=value: raise RuntimeError('CL30N field readback failed: '+suffix)
    btn=find(s,'wnd[0]/tbar[0]/btn[0]')
    if btn is None or 'Continue' not in str(attr(btn,'Tooltip','')):
        raise RuntimeError('Continue button differs')
    btn.Press()
    search=wait_for(lambda: find(s,'wnd[0]/tbar[1]/btn[8]') if not attr(s,'Busy',True) else None,'Find button')
    if 'Find in initial class' not in str(attr(search,'Tooltip','')):
        raise RuntimeError('Find button differs')
    search.Press()
    grid=wait_for(lambda: find(s,'wnd[0]/shellcont[1]/shell') if not attr(s,'Busy',True) else None,'CL30N results grid',600)
    rows=int(attr(grid,'RowCount',0))
    if rows<1000 or int(attr(grid,'ColumnCount',0))!=26:
        raise RuntimeError(f'Unexpected CL30N results: {rows} rows')
    print(f'[OK] CL30N results: {rows} rows, 26 columns',flush=True)
    print('[ACTION] Requesting Spreadsheet export',flush=True)
    grid.PressToolbarContextButton('&MB_EXPORT')
    grid.SelectContextMenuItem('&XXL')
    print('[SAP] Spreadsheet command returned',flush=True)
    # The SAP worker owns the original session and can safely return after
    # the blocking Spreadsheet export call has actually completed.
    print('[WAIT] Export command finished; checking SAP before Easy Access', flush=True)
    deadline = time.monotonic() + 90
    while time.monotonic() < deadline:
        if attr(s, 'Busy', True):
            time.sleep(POLL)
            continue
        if find(s, 'wnd[1]') is not None:
            raise RuntimeError('SAP modal dialog still present; not leaving CL30N')
        info = s.Info
        if str(attr(info, 'Transaction', '')).upper() != 'CL30N':
            raise RuntimeError('Unexpected SAP transaction before return')
        bar = find(s, 'wnd[0]/sbar')
        if str(attr(bar, 'MessageType', '')).upper() in ('E', 'A'):
            raise RuntimeError('SAP error before return: ' + str(attr(bar, 'Text', '')))
        break
    else:
        raise TimeoutError('SAP not ready to return to Easy Access')
    command = find(s, 'wnd[0]/tbar[0]/okcd')
    if command is None:
        raise RuntimeError('SAP command field unavailable for Easy Access')
    command.Text = '/n'
    if str(command.Text).strip() != '/n':
        raise RuntimeError('SAP /n command readback mismatch')
    print('[ACTION] Returning to SAP Easy Access', flush=True)
    s.FindById('wnd[0]').SendVKey(0)
    deadline = time.monotonic() + 45
    while time.monotonic() < deadline:
        if attr(s, 'Busy', True):
            time.sleep(POLL)
            continue
        if find(s, 'wnd[1]') is not None:
            raise RuntimeError('Unexpected popup after Easy Access command')
        info = s.Info
        if str(attr(info, 'Transaction', '')).upper() == 'SESSION_MANAGER':
            print('[OK] SAP Easy Access confirmed', flush=True)
            return
        time.sleep(POLL)
    raise TimeoutError('SAP Easy Access not confirmed')


def security_event_monitor():
    """Approve two individually verified SAP GUI Security prompts on SHOW events."""
    import ctypes
    from ctypes import wintypes
    import queue
    from pywinauto import Desktop
    user32 = ctypes.windll.user32
    EVENT_OBJECT_SHOW = 0x8002
    WINEVENT_OUTOFCONTEXT = 0
    event_queue = queue.Queue()
    callback_type = ctypes.WINFUNCTYPE(None, wintypes.HANDLE, wintypes.DWORD,
                                       wintypes.HWND, wintypes.LONG, wintypes.LONG,
                                       wintypes.DWORD, wintypes.DWORD)
    def callback(hook, event, hwnd, object_id, child_id, thread_id, event_time):
        if object_id == 0 and hwnd:
            event_queue.put((int(hwnd), int(event_time)))
    cb = callback_type(callback)
    hook = user32.SetWinEventHook(EVENT_OBJECT_SHOW, EVENT_OBJECT_SHOW, 0, cb,
                                  0, 0, WINEVENT_OUTOFCONTEXT)
    if not hook:
        raise RuntimeError('Windows event hook registration failed')
    print('[MONITOR] Security event hook ready', flush=True)
    expected = ('attempting to replace', 'attempting to execute')
    approved = 0
    seen = set()
    deadline = time.monotonic() + 900
    msg = wintypes.MSG()
    try:
        while time.monotonic() < deadline and approved < 2:
            while user32.PeekMessageW(ctypes.byref(msg), 0, 0, 0, 1):
                user32.TranslateMessage(ctypes.byref(msg))
                user32.DispatchMessageW(ctypes.byref(msg))
            try:
                hwnd, stamp = event_queue.get_nowait()
            except queue.Empty:
                time.sleep(.04)
                continue
            length = user32.GetWindowTextLengthW(hwnd)
            if length <= 0:
                continue
            buf = ctypes.create_unicode_buffer(length + 1)
            user32.GetWindowTextW(hwnd, buf, length + 1)
            if buf.value.strip() != 'SAP GUI Security' or (hwnd, stamp) in seen:
                continue
            seen.add((hwnd, stamp))
            print(f'[EVENT] Security SHOW hwnd={hex(hwnd)}', flush=True)
            # SAP may expose the window before its controls are ready.
            control_deadline = time.monotonic() + 15
            while time.monotonic() < control_deadline:
                try:
                    dialog = Desktop(backend='uia').window(handle=hwnd).wrapper_object()
                    controls = dialog.descendants()
                    def unique(kind, aid, label=None):
                        matches = [c for c in controls
                                   if c.element_info.control_type == kind
                                   and c.element_info.automation_id == aid
                                   and (label is None or c.window_text().strip() == label)]
                        if len(matches) != 1:
                            raise RuntimeError(f'Control {kind}/{aid} not uniquely available')
                        return matches[0]
                    edit = unique('Edit', '1000')
                    text = edit.get_value()
                    allow = unique('Button', '1018', 'Allow')
                    unique('Button', '1002', 'Deny')
                    remember = unique('CheckBox', '1019', 'Remember My Decision')
                    if remember.get_toggle_state() != 0:
                        raise ValueError('Remember My Decision is selected; refusing approval')
                    norm = normalize(text)
                    if normalize(str(PRIMARY)) not in norm:
                        raise ValueError('Unexpected file path in SAP GUI Security prompt')
                    if normalize(expected[approved]) not in norm:
                        raise ValueError(f'Unexpected security operation at step {approved+1}: {text!r}')
                    if approved == 0 and 'doyouwanttoallowthis?' not in norm:
                        raise ValueError('First permission text differs')
                    if approved == 1 and 'doyouwanttograntaccesstothisprogram/file?' not in norm:
                        raise ValueError('Second permission text differs')
                    print(f'[OK] Security permission {approved+1}/2 verified: {text!r}', flush=True)
                    allow.click_input()
                    approved += 1
                    print(f'[ACTION] Allow {approved}/2 clicked once', flush=True)
                    break
                except ValueError:
                    raise
                except Exception:
                    time.sleep(.12)
            else:
                raise TimeoutError(f'Security controls not ready for permission {approved+1}')
        if approved != 2:
            raise TimeoutError(f'Only {approved}/2 security permissions observed')
        print('[DONE] Both distinct security permissions approved', flush=True)
    finally:
        user32.UnhookWinEvent(hook)


def main():
    print('CL30N chain v26 | export + final SAP Easy Access',flush=True)
    if not FOLDER.is_dir(): raise RuntimeError(f'Export directory unavailable: {FOLDER}')
    # A separate SAP process allows the controller to handle native Windows
    # dialogs even when the SAP scripting call is waiting for them to close.
    monitor=subprocess.Popen([sys.executable, '-u', str(Path(__file__).resolve()), '--security-monitor'])
    worker=subprocess.Popen([sys.executable, '-u', str(Path(__file__).resolve()), '--sap-worker'])
    try:
        print('[WAIT] Waiting for Save As dialog',flush=True)
        end=time.monotonic()+720
        while time.monotonic()<end:
            if windows_named('Save As'):
                break
            if worker.poll() is not None:
                raise RuntimeError(f'SAP worker ended before Save As (exit {worker.returncode})')
            time.sleep(POLL)
        else:
            raise TimeoutError('Save As dialog not found within 12 minutes')
        save_as(PRIMARY)
        print('[WAIT] Waiting for overwrite prompt',flush=True)
        overwrite_if_shown()
        print('[WAIT] Windows security monitor handling two verified prompts', flush=True)
        end = time.monotonic() + 180
        while time.monotonic() < end and monitor.poll() is None:
            time.sleep(POLL)
        if monitor.poll() is None:
            raise TimeoutError('Security monitor did not finish both prompts')
        if monitor.returncode != 0:
            raise RuntimeError(f'Security monitor failed (exit {monitor.returncode}); inspect prompts manually')
        print('[OK] Security monitor confirmed both Allow actions', flush=True)
        print('[WAIT] Waiting for SAP worker to finish export and return to Easy Access', flush=True)
        deadline = time.monotonic() + 150
        while time.monotonic() < deadline and worker.poll() is None:
            time.sleep(POLL)
        if worker.poll() is None:
            raise TimeoutError('SAP worker still running; Easy Access not confirmed')
        if worker.returncode != 0:
            raise RuntimeError(f'SAP worker failed with exit code {worker.returncode}')
        print('[DONE] CL30N export sequence finished; SAP Easy Access confirmed', flush=True)
        print('[NOTE] CL30N.xlsx is retained; Excel may still be opening it. No cleanup deletion attempted.', flush=True)
    finally:
        if monitor.poll() is None:
            monitor.terminate()
            monitor.wait(timeout=5)
        if worker.poll() is None:
            print('[INFO] SAP worker may still be waiting for the export to finish.',flush=True)


if __name__=='__main__':
    try:
        if '--security-monitor' in sys.argv:
            security_event_monitor()
        elif '--sap-worker' in sys.argv:
            sap_worker()
        else:
            main()
    except Exception as exc:
        print('STOPPED:',type(exc).__name__,str(exc),flush=True)
        print('Inspect SAP and the destination file before retrying.',flush=True)
        sys.exit(1)
