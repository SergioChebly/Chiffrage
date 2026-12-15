"""Microsoft Excel, piloté sans fenêtre (Windows, pywin32) : recalcul complet puis enregistrement en .xlsx, ou PDF.

Lancé par fdv_calcul dans un processus à part, pour pouvoir l'arrêter s'il ne répond plus :
    python -m backend.excel_com xlsx|pdf <source.xlsx> <destination> <fichier_pid>

- Instance séparée (DispatchEx) : les classeurs que l'utilisateur a ouverts dans Excel ne sont pas touchés.
- Le numéro du processus EXCEL.EXE est écrit dans <fichier_pid> dès le démarrage : en cas de blocage, fdv_calcul
  l'arrête aussi.
- Macros désactivées, liens externes non mis à jour, aucune boîte de dialogue.
"""
import os
import sys
from pathlib import Path

XL_CALCUL_AUTO = -4105      # xlCalculationAutomatic
XL_XLSX = 51                # xlOpenXMLWorkbook
XL_PDF = 0                  # xlTypePDF
MACROS_DESACTIVEES = 3      # msoAutomationSecurityForceDisable


def execute(fmt: str, source: str, destination: str, fichier_pid: str):
    import pythoncom
    import win32com.client
    import win32process

    pythoncom.CoInitialize()
    xl = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        try:
            Path(fichier_pid).write_text(str(win32process.GetWindowThreadProcessId(xl.Hwnd)[1]))
        except Exception:
            pass  # sans numéro, fdv_calcul ne pourra arrêter que ce processus-ci
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        xl.AskToUpdateLinks = False
        try:
            xl.AutomationSecurity = MACROS_DESACTIVEES
        except Exception:
            pass
        wb = xl.Workbooks.Open(os.path.abspath(source), UpdateLinks=0, ReadOnly=True,
                               IgnoreReadOnlyRecommended=True, AddToMru=False, Notify=False)
        try:
            xl.Calculation = XL_CALCUL_AUTO
            xl.CalculateFull()
            if fmt == "xlsx":
                wb.SaveAs(os.path.abspath(destination), FileFormat=XL_XLSX)
            else:
                wb.ExportAsFixedFormat(Type=XL_PDF, Filename=os.path.abspath(destination), Quality=0,
                                       IncludeDocProperties=True, IgnorePrintAreas=False, OpenAfterPublish=False)
        finally:
            wb.Close(SaveChanges=False)
    finally:
        if xl is not None:
            xl.Quit()
            del xl
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    if len(sys.argv) != 5 or sys.argv[1] not in ("xlsx", "pdf"):
        sys.exit("usage : python -m backend.excel_com xlsx|pdf <source.xlsx> <destination> <fichier_pid>")
    try:
        execute(*sys.argv[1:])
    except Exception as e:  # message lisible pour fdv_calcul (pywintypes.com_error n'est pas parlant)
        detail = getattr(e, "excepinfo", None)
        texte = detail[2] if detail and len(detail) > 2 and detail[2] else str(e)
        sys.stderr.write(texte)
        sys.exit(1)
