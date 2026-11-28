"""Prescription on the clinic's own Excel template (Prescription_Arabic.xlsx), logos included.

A copy of the template is filled through Excel itself (so the logos, fonts and print area stay exactly as
designed), saved in Documents\\Clinic EMR Prescriptions\\ and opened in Excel ready to print.

Template layout (sheet 'Prescription'):
  A7 name · A8 ID · A9 date · row 12 headers · rows 13-16 medicines: A:C frequency, D:E dose, F:H medicine
More than 4 medicines: row 16 is copied below for each extra one. The duration is written with the frequency.
"""
import datetime as dt, os, re, shutil

import emr_core as E

def _documents():
    """The user's Documents folder (OneDrive-redirected on this PC). Excel cannot open files under AppData here."""
    try:
        import ctypes.wintypes
        buf = ctypes.create_unicode_buffer(260)
        ctypes.windll.shell32.SHGetFolderPathW(None, 5, None, 0, buf)  # CSIDL_PERSONAL
        if buf.value:
            return buf.value
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Documents")


OUT_DIR = os.path.join(_documents(), "Clinic EMR Prescriptions")
FIRST_ROW, TEMPLATE_ROWS = 13, 4


def template_path():
    return E.load_settings().get("rx_template") or ""  # set per clinic (settings / setup)


def fill(pid, name, rx, open_it=True, print_it=False):
    """rx: {items:[{med,dose,freq,dur,qty}], dx, notes, prescriber}. Returns the saved file path."""
    import pythoncom
    import win32com.client
    os.makedirs(OUT_DIR, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y-%m-%d_%H%M%S")
    safe = re.sub(r"[^\w\- ]", "", name)[:40].strip()
    out = os.path.join(OUT_DIR, f"{pid}_{safe}_{stamp}.xlsx")
    shutil.copyfile(template_path(), out)

    pythoncom.CoInitialize()
    xl = win32com.client.DispatchEx("Excel.Application")
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(out)
        ws = wb.Worksheets("Prescription")
        items = rx["items"]
        extra = max(0, len(items) - TEMPLATE_ROWS)
        last_tpl = FIRST_ROW + TEMPLATE_ROWS - 1
        for i in range(extra):  # more medicines than the template has rows: copy the last row's format below
            ws.Rows(last_tpl).Copy()
            ws.Rows(last_tpl + 1 + i).Insert()
        xl.CutCopyMode = False
        ws.Range("A7").Value = name
        ws.Range("A8").Value = "'" + pid  # text, so Excel keeps all 10 digits
        ws.Range("A9").Value = dt.date.today().strftime("%d/%m/%Y")
        for i in range(TEMPLATE_ROWS + extra):
            r = FIRST_ROW + i
            it = items[i] if i < len(items) else {}
            freq = (it.get("freq") or "").strip()
            if it.get("dur"):
                freq = f"{freq} — لمدة {it['dur']}" if freq else f"لمدة {it['dur']}"
            if it.get("qty"):
                freq += f" (الكمية: {it['qty']})"
            ws.Range(f"A{r}").Value = freq
            ws.Range(f"D{r}").Value = it.get("dose") or ""
            ws.Range(f"F{r}").Value = it.get("med") or ""
        r = FIRST_ROW + TEMPLATE_ROWS + extra + 1
        for label, val in (("التشخيص:", rx.get("dx")), ("ملاحظات:", rx.get("notes")), ("الطبيب:", rx.get("prescriber"))):
            if val:
                ws.Range(f"A{r}:F{r}").Merge()
                ws.Range(f"A{r}").Value = val
                ws.Range(f"A{r}").HorizontalAlignment = -4152  # right, like the template's Arabic labels
                ws.Range(f"G{r}").Value = label
                r += 1
        if extra:
            ws.PageSetup.PrintArea = f"$A$1:$H${max(24, r + 2)}"
        wb.Save()
        if print_it:
            ws.PrintOut()
        if open_it:
            xl.Visible = True
            ws.Activate()
            xl.WindowState = -4137  # maximised
            return out
        wb.Close(False)
    finally:
        if not open_it:
            xl.Quit()
        pythoncom.CoUninitialize()
    return out
