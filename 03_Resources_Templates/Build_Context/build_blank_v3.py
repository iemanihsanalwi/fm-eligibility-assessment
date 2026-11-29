import os
import shutil
import win32com.client as win32

BASE = r"c:\Users\ieman\Desktop\FM-Eligibility Assessment"
V3_WB = os.path.join(BASE, "03_Resources_Templates", "Master_Template", "FM_Public_Evidence_Risk_Assessment_Master_v3.xlsx")
BLANK_WB = os.path.join(BASE, "03_Resources_Templates", "Master_Template", "FM_Public_Evidence_Risk_Assessment_Master_v3_BLANK.xlsx")


def main():
    shutil.copy2(V3_WB, BLANK_WB)

    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    wb = None
    try:
        wb = xl.Workbooks.Open(BLANK_WB)
        xl.Calculation = -4105  # xlCalculationAutomatic

        for ws in wb.Worksheets:
            if ws.ProtectContents:
                ws.Unprotect("")

        # Clear test/run entries on Assessment Metadata while preserving C14:C16 & all formulas
        ws_meta = wb.Worksheets("Assessment Metadata")
        for rng_addr in ["C5:C11", "C17:C22", "C26:C32", "C49:C55"]:
            ws_meta.Range(rng_addr).ClearContents()

        # Lock everything, then unlock ONLY editable input cells across the workbook
        unlocked_map = {
            "Assessment Metadata": ["C5:C11", "C14:C22", "C26:C32", "C49:C55"],
            "Public-Evidence Assessment": ["G6:U41"],
            "Criterion Summary": ["J14:T21", "B25:U29", "B33:U33"],
            "Evidence Register": ["A6:X1000"],
            "Known Adverse Events": ["A6:S1000"],
            "Onboarding Evidence Requirement": ["J6:Q32"],
        }
        insert_row_sheets = {"Evidence Register", "Known Adverse Events"}
        sort_filter_sheets = {
            "Public-Evidence Assessment",
            "Criterion Summary",
            "Evidence Register",
            "Known Adverse Events",
            "Onboarding Evidence Requirement",
        }

        for ws in wb.Worksheets:
            name = ws.Name
            ws.Cells.Locked = True
            for addr in unlocked_map.get(name, []):
                ws.Range(addr).Locked = False
            ws.EnableSelection = 0  # xlNoRestrictions
            if name in insert_row_sheets:
                ws.Protect(
                    Password="",
                    DrawingObjects=True,
                    Contents=True,
                    Scenarios=True,
                    AllowFormattingRows=True,
                    AllowInsertingRows=True,
                    AllowSorting=True,
                    AllowFiltering=True,
                )
            elif name in sort_filter_sheets:
                ws.Protect(
                    Password="",
                    DrawingObjects=True,
                    Contents=True,
                    Scenarios=True,
                    AllowFormattingRows=True,
                    AllowSorting=True,
                    AllowFiltering=True,
                )
            else:
                ws.Protect(
                    Password="",
                    DrawingObjects=True,
                    Contents=True,
                    Scenarios=True,
                    AllowFormattingRows=True,
                )

        wb.Worksheets("Read Me").Activate()
        wb.Worksheets("Read Me").Range("A1").Select()
        xl.CalculateFullRebuild()
        wb.Save()
        print("SUCCESS: Master v3 BLANK workbook created and protected.")
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        xl.Quit()


if __name__ == "__main__":
    main()
