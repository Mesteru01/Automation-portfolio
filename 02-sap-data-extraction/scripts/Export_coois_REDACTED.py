# NOTICE: REDACTED VERSION
# Sensitive organizational identifiers and configuration values are replaced with "****".
# Original function structure and automation sequence are preserved.
# Portfolio demonstration only; not intended for execution.

"""COOIS export: Planned Orders / Components / ****; compare A+B;
highlight new rows yellow; unique B values in O2 downward.
Windows only. Requires pywin32, pywinauto, openpyxl.
"""
import ctypes
from ctypes import wintypes
import os, queue, subprocess, sys, threading, time, ntpath
from pathlib import Path
from copy import copy

FOLDER=Path(r'****')
MASTER=FOLDER/'COOIS.xlsx'
TEMP=FOLDER/'COOIS_export_pending.xlsx'
TOP='wnd[0]/usr/ssub%_SUBSCREEN_TOPBLOCK:PPIO_ENTRY:1100/'
SEL='wnd[0]/usr/tabsTABSTRIP_SELBLOCK/tabpSEL_00/ssub%_SUBSCREEN_SELBLOCK:PPIO_ENTRY:1200/'
GRID='wnd[0]/usr/cntlCUSTOM/shellcont/shell/shellcont/shell'

def prop(obj,name,default=None):
    try:return getattr(obj,name)
    except Exception:return default

def find(s,path):
    try:return s.FindById(path,False)
    except Exception:return None

def wait(check,label,timeout=90):
    end=time.monotonic()+timeout
    while time.monotonic()<end:
        result=check()
        if result:return result
        time.sleep(.25)
    raise TimeoutError(label)

def session(allowed):
    import win32com.client
    engine=win32com.client.GetObject('SAPGUI').GetScriptingEngine
    found=[]
    for i in range(engine.Children.Count):
        con=engine.Children(i)
        if '****' not in str(prop(con,'Description','')).upper():continue
        for j in range(con.Children.Count):
            s=con.Children(j)
            if str(prop(s.Info,'Transaction','')).upper() in allowed:found.append(s)
    if len(found)!=1:raise RuntimeError(f'Expected one **** session in {allowed}; found {len(found)}')
    return found[0]

def screen(s,program,number):
    return not prop(s,'Busy',True) and str(prop(s.Info,'Program',''))==program and str(prop(s.Info,'ScreenNumber','')).lstrip('0')==number

def field(s,path,value):
    obj=find(s,path)
    if obj is None:raise RuntimeError('Missing SAP field: '+path)
    obj.Text=value
    if str(obj.Text).strip()!=value:raise RuntimeError('Field readback failed: '+path)

def sap_worker():
    s=session(('SESSION_MANAGER',))
    if find(s,'wnd[1]') is not None:raise RuntimeError('SAP popup at startup')
    print('[STEP] Open COOIS',flush=True)
    field(s,'wnd[0]/tbar[0]/okcd','/nCOOIS')
    s.FindById('wnd[0]').SendVKey(0)
    wait(lambda:screen(s,'PPIO_ENTRY','1000'),'COOIS selection screen')
    print('[STEP] Set list type Components',flush=True)
    combo=find(s,TOP+'cmbPPIO_ENTRY_SC1100-PPIO_LISTTYP')
    if combo is None:raise RuntimeError('List type missing')
    if 'Components' not in str(prop(combo,'Text','')):
        entries=combo.Entries;matches=[]
        for i in range(entries.Count):
            item=entries(i)
            if str(item.Value).strip()=='Components':matches.append(str(item.Key))
        if len(matches)!=1:raise RuntimeError('Components key ambiguous')
        combo.Key=matches[0]
        wait(lambda:'Components' in str(prop(find(s,TOP+'cmbPPIO_ENTRY_SC1100-PPIO_LISTTYP'),'Text','')),'Components selected')
    planned=TOP+'chkPPIO_ENTRY_SC1100-SELECT_PLANNEDORDS'
    production=TOP+'chkPPIO_ENTRY_SC1100-SELECT_PRODORDS'
    def cb(path):
        x=find(s,path)
        if x is None:raise RuntimeError('Missing checkbox: '+path)
        return x
    print('[STEP] Select Planned Orders first',flush=True)
    if not cb(planned).Selected:
        if not cb(planned).Changeable:raise RuntimeError('Planned Orders not editable')
        cb(planned).Selected=True
        wait(lambda:cb(planned).Selected,'Planned Orders checked')
    wait(lambda:cb(production).Changeable,'Production Orders editable',45)
    print('[STEP] Deselect Production Orders',flush=True)
    if cb(production).Selected:
        cb(production).Selected=False
        wait(lambda:not cb(production).Selected,'Production Orders unchecked',45)
    if not cb(planned).Selected:raise RuntimeError('Planned Orders no longer selected')
    print('[OK] Planned Orders only',flush=True)
    field(s,SEL+'ctxtS_PWERK-LOW','****')
    field(s,SEL+'ctxtS_WERKS-LOW','****')
    field(s,TOP+'ctxtPPIO_ENTRY_SC1100-ALV_VARIANT','****')
    execute=find(s,'wnd[0]/tbar[1]/btn[8]')
    if execute is None or 'Execute' not in str(prop(execute,'Tooltip','')):raise RuntimeError('Execute button differs')
    print('[STEP] Execute COOIS',flush=True)
    execute.Press()
    wait(lambda:screen(s,'SAPLCOISOUTPUT','100'),'COOIS results',1200)
    grid=find(s,GRID)
    if grid is None or prop(grid,'SubType')!='GridView':raise RuntimeError('COOIS grid missing')
    print('[SAP] Rows:',grid.RowCount,flush=True)
    grid.PressToolbarButton('&NAVIGATION_PROFILE_TOOLBAR_EXPAND')
    grid.PressToolbarContextButton('&MB_EXPORT')
    grid.SelectContextMenuItem('&XXL')
    print('[SAP] Spreadsheet command returned',flush=True)
    wait(lambda:not prop(s,'Busy',True),'Export completion',120)
    if find(s,'wnd[1]') is not None:raise RuntimeError('SAP popup after export')
    field(s,'wnd[0]/tbar[0]/okcd','/n')
    s.FindById('wnd[0]').SendVKey(0)
    wait(lambda:str(prop(s.Info,'Transaction','')).upper()=='SESSION_MANAGER','SAP Easy Access',60)
    print('[SAP] Easy Access confirmed',flush=True)

def security_worker():
    from pywinauto import Desktop
    u=ctypes.windll.user32
    CALLBACK=ctypes.WINFUNCTYPE(None,wintypes.HANDLE,wintypes.DWORD,wintypes.HWND,wintypes.LONG,wintypes.LONG,wintypes.DWORD,wintypes.DWORD)
    events=queue.Queue()
    def callback(h,e,hwnd,obj,child,thread,stamp):
        if obj==0 and hwnd:events.put(int(hwnd))
    cb=CALLBACK(callback)
    hook=u.SetWinEventHook(0x8002,0x8002,0,cb,0,0,0)
    if not hook:raise RuntimeError('Security hook registration failed')
    print('[SECURITY] Ready',flush=True)
    seen=set();approved=0;msg=wintypes.MSG();end=time.monotonic()+1800
    try:
        while approved<2 and time.monotonic()<end:
            while u.PeekMessageW(ctypes.byref(msg),0,0,0,1):
                u.TranslateMessage(ctypes.byref(msg));u.DispatchMessageW(ctypes.byref(msg))
            try:hwnd=events.get_nowait()
            except queue.Empty:time.sleep(.04);continue
            if hwnd in seen:continue
            n=u.GetWindowTextLengthW(hwnd)
            if n<=0:continue
            buf=ctypes.create_unicode_buffer(n+1);u.GetWindowTextW(hwnd,buf,n+1)
            if buf.value.strip()!='SAP GUI Security':continue
            seen.add(hwnd)
            until=time.monotonic()+15
            while time.monotonic()<until:
                try:
                    win=Desktop(backend='uia').window(handle=hwnd).wrapper_object()
                    controls=win.descendants()
                    def control(kind,aid,name=None):
                        found=[c for c in controls if c.element_info.control_type==kind and c.element_info.automation_id==aid and (name is None or c.window_text().strip()==name)]
                        if len(found)!=1:raise LookupError('Security control not ready')
                        return found[0]
                    text=control('Edit','1000').get_value()
                    allow=control('Button','1018','Allow')
                    control('Button','1002','Deny')
                    if control('CheckBox','1019','Remember My Decision').get_toggle_state()!=0:raise ValueError('Remember My Decision checked')
                    normalized=''.join(text.casefold().split())
                    if ''.join(str(TEMP).casefold().split()) not in normalized:raise ValueError('Security path differs: '+text)
                    if approved==0 and not any(x in normalized for x in ('attemptingtocreate','attemptingtoreplace')):raise ValueError('Unexpected first permission: '+text)
                    if approved==1 and 'attemptingtoexecute' not in normalized:raise ValueError('Unexpected second permission: '+text)
                    allow.click_input();approved+=1
                    print(f'[SECURITY] Allow {approved}/2 verified',flush=True)
                    break
                except LookupError:time.sleep(.1)
            else:raise TimeoutError('Security controls not ready')
        if approved!=2:raise TimeoutError('Missing security permission')
    finally:u.UnhookWinEvent(hook)

def save_as(worker):
    from pywinauto import Desktop
    from pywinauto.application import Application
    u=ctypes.windll.user32
    CALLBACK=ctypes.WINFUNCTYPE(wintypes.BOOL,wintypes.HWND,wintypes.LPARAM)
    until=time.monotonic()+1200
    while time.monotonic()<until:
        if worker.poll() is not None:raise RuntimeError(f'SAP worker ended before Save As: {worker.returncode}')
        handles=[]
        def collect(hwnd,unused):
            n=u.GetWindowTextLengthW(hwnd)
            if n and u.IsWindowVisible(hwnd):
                b=ctypes.create_unicode_buffer(n+1);u.GetWindowTextW(hwnd,b,n+1)
                if b.value.strip()=='Save As':handles.append(int(hwnd))
            return True
        cb=CALLBACK(collect);u.EnumWindows(cb,0)
        handles=list(dict.fromkeys(handles))
        if len(handles)>1:raise RuntimeError('Multiple Save As windows')
        if handles:
            hwnd=handles[0]
            print('[SAVE AS] Dialog detected',flush=True)
            win=Application(backend='win32').connect(handle=hwnd).window(handle=hwnd)
            filename=win.child_window(control_id=1001,class_name='Edit')
            if not filename.exists(timeout=1):raise RuntimeError('Filename control missing')
            filename.set_edit_text(str(TEMP))
            if filename.window_text().strip()!=str(TEMP):raise RuntimeError('Filename readback mismatch')
            # Submit via the native dialog button (IDOK=1), not the
            # unreliable UIA enabled state or Enter from the edit field.
            button_hwnd=u.GetDlgItem(hwnd,1)
            if not button_hwnd or not u.IsWindow(button_hwnd):
                raise RuntimeError('Native Save button ID 1 not found')
            print('[SAVE AS] Filename verified; activating native Save ID 1',flush=True)
            # BM_CLICK=0x00F5. This invokes the actual native control without
            # relying on a localized/incorrect caption or UIA state.
            u.SendMessageW(button_hwnd,0x00F5,0,0)
            wait(lambda: not u.IsWindow(hwnd),'Save As did not close after native Save click',30)
            print('[SAVE AS] Save clicked',flush=True)
            return
        time.sleep(.3)
    raise TimeoutError('Save As not detected')

def norm(value):
    if value is None:return ''
    if isinstance(value,float) and value.is_integer():return str(int(value))
    return str(value).strip()

def compare_and_replace():
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill
    new=load_workbook(TEMP)
    try:
        ws=new.active
        if ws.max_row<2 or ws.max_column<16:raise RuntimeError('Unexpected COOIS export structure')
        previous=set()
        if MASTER.exists():
            old=load_workbook(MASTER,read_only=True,data_only=True)
            try:
                previous={(norm(row[0]),norm(row[1])) for row in old.active.iter_rows(min_row=2,min_col=1,max_col=2,values_only=True)}
            finally:old.close()
        yellow=PatternFill(fill_type='solid',fgColor='FFFFFF00')
        added=0;unique=[];seen=set()
        for row in ws.iter_rows(min_row=2):
            key=(norm(row[0].value),norm(row[1].value))
            if key not in previous:
                for cell in row:cell.fill=copy(yellow)
                added+=1
            material=norm(row[1].value)
            if material and material not in seen:
                seen.add(material);unique.append(row[1].value)
        # Column O belongs to the SAP export: preserve A:N and P onward,
        # replacing only O with the distinct values of B, top to bottom.
        ws['O1']='Unique materials (B)'
        for i in range(2,max(ws.max_row,len(unique)+1)+1):
            ws.cell(i,15).value=None
        for i,value in enumerate(unique,2):
            ws.cell(i,15).value=value
        print(f'[EXCEL] Unique column B values written to O: {len(unique)}',flush=True)
        staged=FOLDER/'COOIS_updated_pending.xlsx'
        if staged.exists():raise RuntimeError('COOIS_updated_pending.xlsx already exists')
        new.save(staged)
        check=load_workbook(staged,read_only=True,data_only=True)
        try:
            if check.active.max_row!=ws.max_row:raise RuntimeError('COOIS row count mismatch')
        finally:check.close()
        os.replace(staged,MASTER)
        print(f'[EXCEL] COOIS.xlsx updated: {ws.max_row-1} rows; {added} new yellow rows',flush=True)
    finally:new.close()

def close_export():
    """Close only the temporary workbook in accessible Excel instances."""
    import win32com.client
    try:
        excel=win32com.client.GetActiveObject('Excel.Application')
    except Exception:
        print('[EXCEL] No accessible Excel instance; checking file lock',flush=True)
        return
    expected=ntpath.normcase(ntpath.normpath(str(TEMP)))
    matches=[]
    for i in range(1,excel.Workbooks.Count+1):
        wb=excel.Workbooks(i)
        if ntpath.normcase(ntpath.normpath(str(wb.FullName)))==expected:
            matches.append(wb)
    if len(matches)>1:raise RuntimeError('Ambiguous temporary workbook')
    if matches:
        matches[0].Close(SaveChanges=False)
        print('[EXCEL] Temporary workbook closed',flush=True)


def verify_pending_matches_master():
    """Before removing a leftover export, confirm its SAP data reached master."""
    from openpyxl import load_workbook
    if not TEMP.exists() or not MASTER.exists():
        return False
    raw=load_workbook(TEMP,read_only=True,data_only=True)
    final=load_workbook(MASTER,read_only=True,data_only=True)
    try:
        a,b=raw.active,final.active
        if a.max_row!=b.max_row or a.max_column<16 or b.max_column<16:
            return False
        # O is intentionally rewritten with unique column-B materials.
        # All other SAP columns must remain identical.
        for ra,rb in zip(a.iter_rows(max_col=16,values_only=True),
                         b.iter_rows(max_col=16,values_only=True)):
            for col in list(range(14))+[15]:
                if ra[col]!=rb[col]:return False
        return b['O1'].value=='Unique materials (B)'
    finally:
        raw.close();final.close()


def cleanup_export():
    """Try controlled Excel closure, then delete; never fail a saved master."""
    if not TEMP.exists():return True
    if not verify_pending_matches_master():
        print('[CLEANUP] Pending export differs from master; retained for review',flush=True)
        return False
    # Give the asynchronous SAP -> Excel open request time to finish.
    print('[CLEANUP] Waiting for SAP-launched Excel to settle',flush=True)
    time.sleep(12)
    deadline=time.monotonic()+30
    while time.monotonic()<deadline:
        try:
            close_export()  # exact full path, never closes the master
        except Exception as exc:
            print('[CLEANUP] Excel close unavailable:',str(exc),flush=True)
        try:
            TEMP.unlink(missing_ok=True)
            print('[CLEANUP] Temporary export deleted',flush=True)
            return True
        except (PermissionError,OSError):
            time.sleep(1)
    print('[CLEANUP] Temporary export remains locked; master is already updated',flush=True)
    return False

def main():
    if not FOLDER.is_dir():raise RuntimeError('Export folder unavailable')
    if TEMP.exists():
        print('[RECOVERY] Previous temporary export detected',flush=True)
        if not cleanup_export():
            raise RuntimeError('Previous export not safely removable; no new SAP run')

    monitor=subprocess.Popen([sys.executable,'-u',str(Path(__file__).resolve()),'--security'],stdout=subprocess.PIPE,stderr=subprocess.STDOUT,text=True)
    ready=threading.Event()
    def relay():
        for line in monitor.stdout:
            print(line.rstrip(),flush=True)
            if '[SECURITY] Ready' in line:ready.set()
    threading.Thread(target=relay,daemon=True).start()
    if not ready.wait(15):monitor.terminate();raise RuntimeError('Security monitor not ready')
    worker=subprocess.Popen([sys.executable,'-u',str(Path(__file__).resolve()),'--sap'])
    try:
        save_as(worker)
        wait(lambda:monitor.poll() is not None,'Security approvals',180)
        if monitor.returncode!=0:raise RuntimeError('Security monitor failed')
        wait(lambda:worker.poll() is not None,'SAP worker / Easy Access',180)
        if worker.returncode!=0:raise RuntimeError('SAP worker failed')
        wait(lambda:TEMP.exists() and TEMP.stat().st_size>1000,'Export file missing',60)
        compare_and_replace()
        cleanup_export()
        print('[DONE] COOIS exported, compared, SAP Easy Access confirmed',flush=True)
    finally:
        if monitor.poll() is None:monitor.terminate()
        if worker.poll() is None:print('[INFO] SAP worker still active; inspect before rerun',flush=True)

if __name__=='__main__':
    try:
        if '--sap' in sys.argv:sap_worker()
        elif '--security' in sys.argv:security_worker()
        else:main()
    except Exception as exc:
        print('STOPPED:',type(exc).__name__,str(exc),flush=True)
        sys.exit(1)
