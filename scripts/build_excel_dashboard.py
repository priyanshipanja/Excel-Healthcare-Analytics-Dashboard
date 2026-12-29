"""Build an interactive Dark-Mint Microsoft Excel Dashboard (.xlsx) with PivotTables, PivotCharts, and Slicers."""

import os
import pandas as pd
import win32com.client as win32

ROOT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CLEAN_CSV = os.path.join(ROOT_DIR, "data", "processed", "cleaned_healthcare_patients.csv")
OUT_XLSX = os.path.join(ROOT_DIR, "Healthcare_Patient_Blood_Group_Dashboard.xlsx")
PREVIEW_PNG = os.path.join(ROOT_DIR, "assets", "excel_dashboard_preview.png")

# Excel VBA constants
XL_DATABASE = 1
XL_ROW_FIELD = 1
XL_COL_FIELD = 2
XL_COUNT = -4112
XL_SUM = -4157
XL_AVERAGE = -4106
XL_COL_CLUSTERED = 51
XL_BAR_CLUSTERED = 57
XL_DOUGHNUT = -4120
XL_PIE = 5
XL_LINE_MARKERS = 65
XL_ROUND_RECT = 5
XL_LIST_OBJECT_SRC = 1
XL_YES = 1


def rgb(r: int, g: int, b: int) -> int:
    return r + (g << 8) + (b << 16)


MINT = rgb(31, 210, 169)       # #1FD2A9
EMERALD = rgb(15, 107, 90)     # #0F6B5A
PINE = rgb(27, 67, 50)         # #1B4332
SLICER_UNSEL = rgb(16, 40, 36) # Dark teal unselected item
SLICER_HOVER = rgb(24, 68, 60)
WHITE = rgb(255, 255, 255)
BLACK_TEXT = rgb(5, 10, 12)
OFF_WHITE = rgb(226, 232, 240)
BLACK_BG = rgb(5, 7, 9)        # #050709
CARD_BG = rgb(10, 14, 17)      # #0A0E11
GRID_DARK = rgb(24, 34, 38)


def _style_rounded_box(shape, fill_rgb: int, border_rgb: int, weight: float = 1.25) -> None:
    shape.Fill.Visible = True
    shape.Fill.Solid()
    shape.Fill.ForeColor.RGB = fill_rgb
    shape.Line.Visible = True
    shape.Line.ForeColor.RGB = border_rgb
    shape.Line.Weight = weight
    try:
        shape.Adjustments.Item(1, 0.05)
    except Exception:
        pass


def _create_mint_slicer_style(wb) -> str:
    style_name = "MintDarkSlicer"
    try:
        st = wb.TableStyles.Add(style_name)
    except Exception:
        st = wb.TableStyles(style_name)
    st.ShowAsAvailableSlicerStyle = True

    # 1. Whole table / slicer background (xlWholeTable = 0)
    try:
        el = st.TableStyleElements(0)
        el.Interior.Color = CARD_BG
        el.Font.Color = WHITE
        el.Borders.Color = CARD_BG
    except Exception:
        pass

    # 2. Header Row (xlHeaderRow = 1)
    try:
        el = st.TableStyleElements(1)
        el.Interior.Color = CARD_BG
        el.Font.Color = WHITE
        el.Font.Bold = True
    except Exception:
        pass

    # Slicer element constants (Excel COM XlTableStyleElementType):
    # 22=SelectedItemWithData, 23=SelectedItemWithNoData,
    # 24=UnselectedItemWithData, 25=UnselectedItemWithNoData,
    # 26=HoveredSelectedWithData, 27=HoveredSelectedNoData,
    # 28=HoveredUnselectedWithData, 29=HoveredUnselectedNoData
    for idx, bg, fg, bold in [
        (22, MINT, BLACK_TEXT, True),
        (23, EMERALD, OFF_WHITE, False),
        (24, SLICER_UNSEL, MINT, True),
        (25, CARD_BG, GRID_DARK, False),
        (26, WHITE, BLACK_TEXT, True),
        (27, EMERALD, WHITE, False),
        (28, SLICER_HOVER, WHITE, True),
        (29, SLICER_HOVER, WHITE, True),
    ]:
        try:
            el = st.TableStyleElements(idx)
            el.Interior.Color = bg
            el.Font.Color = fg
            el.Font.Bold = bold
        except Exception:
            pass
    return style_name


def _style_pivot_chart(chart_obj, title_text: str, chart_type: int, colors: list[int], legend_pos: int = -4152) -> None:
    chart = chart_obj.Chart
    chart.ChartType = chart_type
    chart.ShowAllFieldButtons = False

    chart.ChartArea.Format.Fill.Visible = True
    chart.ChartArea.Format.Fill.Solid()
    chart.ChartArea.Format.Fill.ForeColor.RGB = CARD_BG
    chart.ChartArea.Format.Line.Visible = True
    chart.ChartArea.Format.Line.ForeColor.RGB = MINT
    chart.ChartArea.Format.Line.Weight = 1.1
    chart.ChartArea.RoundedCorners = True

    chart.PlotArea.Format.Fill.Visible = True
    chart.PlotArea.Format.Fill.Solid()
    chart.PlotArea.Format.Fill.ForeColor.RGB = CARD_BG
    chart.PlotArea.Format.Line.Visible = False

    chart.HasTitle = True
    chart.ChartTitle.Text = title_text
    chart.ChartTitle.Font.Name = "Segoe UI"
    chart.ChartTitle.Font.Size = 11
    chart.ChartTitle.Font.Bold = True
    chart.ChartTitle.Font.Color = WHITE

    try:
        chart.HasLegend = True
        chart.Legend.Position = legend_pos
        chart.Legend.Font.Name = "Segoe UI"
        chart.Legend.Font.Size = 8.5
        chart.Legend.Font.Color = OFF_WHITE
    except Exception:
        pass

    for ax_type in (1, 2):
        try:
            ax = chart.Axes(ax_type)
            ax.TickLabels.Font.Name = "Segoe UI"
            ax.TickLabels.Font.Size = 8
            ax.TickLabels.Font.Color = OFF_WHITE
            ax.HasMajorGridlines = (ax_type == 2)
            if ax_type == 2 and chart_type in (XL_COL_CLUSTERED, XL_LINE_MARKERS):
                ax.MinimumScale = 0
            if ax.HasMajorGridlines:
                ax.MajorGridlines.Format.Line.ForeColor.RGB = GRID_DARK
        except Exception:
            pass

    try:
        sc_count = chart.SeriesCollection().Count
        for idx in range(1, sc_count + 1):
            ser = chart.SeriesCollection(idx)
            col = colors[(idx - 1) % len(colors)]
            if chart_type in (XL_DOUGHNUT, XL_PIE):
                pts = ser.Points().Count
                for p_i in range(1, pts + 1):
                    pt = ser.Points(p_i)
                    pt.Format.Fill.Visible = True
                    pt.Format.Fill.Solid()
                    pt.Format.Fill.ForeColor.RGB = colors[(p_i - 1) % len(colors)]
                    pt.Format.Line.ForeColor.RGB = CARD_BG
                    pt.Format.Line.Weight = 1.5
                ser.HasDataLabels = True
                ser.DataLabels().Font.Color = WHITE
                ser.DataLabels().Font.Size = 8.5
                ser.DataLabels().ShowPercentage = True
                ser.DataLabels().ShowValue = False
            elif chart_type == XL_LINE_MARKERS:
                ser.Format.Line.ForeColor.RGB = MINT
                ser.Format.Line.Weight = 2.0
                ser.MarkerBackgroundColor = WHITE
                ser.MarkerForegroundColor = MINT
                ser.MarkerSize = 4
            else:
                ser.Format.Fill.Visible = True
                ser.Format.Fill.Solid()
                ser.Format.Fill.ForeColor.RGB = col
                ser.Format.Line.Visible = False
    except Exception:
        pass


def build_excel_dashboard() -> str:
    df = pd.read_csv(CLEAN_CSV)
    cols = list(df.columns)
    n_rows = len(df)
    n_cols = len(cols)
    records = [tuple(cols)] + [tuple(x) for x in df.itertuples(index=False, name=None)]

    if os.path.isfile(OUT_XLSX):
        os.remove(OUT_XLSX)

    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = True
    xl.DisplayAlerts = False
    xl.ScreenUpdating = True

    try:
        wb = xl.Workbooks.Add()
        ws_dash = wb.Worksheets(1)
        ws_dash.Name = "Dashboard"
        ws_pivot = wb.Worksheets.Add(After=ws_dash)
        ws_pivot.Name = "Pivot_Engine"
        ws_data = wb.Worksheets.Add(After=ws_pivot)
        ws_data.Name = "Patient_Data"

        # 1. Populate Patient_Data Table
        end_col_letter = _col_letter(n_cols)
        data_range = ws_data.Range(f"A1:{end_col_letter}{n_rows + 1}")
        data_range.Value = records
        ws_data.Columns(cols.index("Billing Amount") + 1).NumberFormat = "$#,##0.00"
        tbl = ws_data.ListObjects.Add(XL_LIST_OBJECT_SRC, data_range, None, XL_YES)
        tbl.Name = "tbl_Patients"
        tbl.TableStyle = "TableStyleMedium14"
        ws_data.Columns.AutoFit()

        # 2. Shared PivotCache & 7 PivotTables on Pivot_Engine
        pcache = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData="tbl_Patients")

        # PT1: KPI Summary (values sit in Row 4: A4, B4, C4, D4)
        pt_kpi = pcache.CreatePivotTable(TableDestination=ws_pivot.Range("A3"), TableName="pt_KPI")
        pt_kpi.AddDataField(pt_kpi.PivotFields("Patient_ID"), "Total Patients", XL_COUNT)
        f_cost = pt_kpi.AddDataField(pt_kpi.PivotFields("Billing Amount"), "Avg Cost", XL_AVERAGE)
        f_cost.NumberFormat = "$#,##0.00"
        f_age = pt_kpi.AddDataField(pt_kpi.PivotFields("Age"), "Avg Age", XL_AVERAGE)
        f_age.NumberFormat = "0.00"
        f_stay = pt_kpi.AddDataField(pt_kpi.PivotFields("Stay_Days"), "Avg Stay", XL_AVERAGE)
        f_stay.NumberFormat = "0.00"

        # PT2: Blood Group x Gender
        pt_bg = pcache.CreatePivotTable(TableDestination=ws_pivot.Range("A12"), TableName="pt_BloodGender")
        pt_bg.PivotFields("Blood Type").Orientation = XL_ROW_FIELD
        pt_bg.PivotFields("Gender").Orientation = XL_COL_FIELD
        pt_bg.AddDataField(pt_bg.PivotFields("Patient_ID"), "Patients", XL_COUNT)

        # PT3: Department by Treatment Cost
        pt_dept = pcache.CreatePivotTable(TableDestination=ws_pivot.Range("A28"), TableName="pt_DeptCost")
        pt_dept.PivotFields("Department").Orientation = XL_ROW_FIELD
        f_dept_sum = pt_dept.AddDataField(pt_dept.PivotFields("Billing Amount"), "Treatment Cost", XL_SUM)
        f_dept_sum.NumberFormat = "$#,##0"
        pt_dept.PivotFields("Department").AutoSort(1, "Treatment Cost")

        # PT4: Stay Duration Donut
        pt_stay = pcache.CreatePivotTable(TableDestination=ws_pivot.Range("A42"), TableName="pt_StayDur")
        pt_stay.PivotFields("Stay_Category").Orientation = XL_ROW_FIELD
        pt_stay.AddDataField(pt_stay.PivotFields("Patient_ID"), "Patients", XL_COUNT)

        # PT5: Patient Status Pie
        pt_status = pcache.CreatePivotTable(TableDestination=ws_pivot.Range("A54"), TableName="pt_Status")
        pt_status.PivotFields("Patient_Status").Orientation = XL_ROW_FIELD
        pt_status.AddDataField(pt_status.PivotFields("Patient_ID"), "Patients", XL_COUNT)

        # PT6: Monthly Admissions Line
        pt_month = pcache.CreatePivotTable(TableDestination=ws_pivot.Range("A66"), TableName="pt_Monthly")
        pt_month.PivotFields("Admission_Month").Orientation = XL_ROW_FIELD
        pt_month.AddDataField(pt_month.PivotFields("Patient_ID"), "Admissions", XL_COUNT)

        # PT7: Blood Group x Admission Type
        pt_bg_adm = pcache.CreatePivotTable(TableDestination=ws_pivot.Range("A140"), TableName="pt_BloodAdmit")
        pt_bg_adm.PivotFields("Blood Type").Orientation = XL_ROW_FIELD
        pt_bg_adm.PivotFields("Admission Type").Orientation = XL_COL_FIELD
        pt_bg_adm.AddDataField(pt_bg_adm.PivotFields("Patient_ID"), "Patients", XL_COUNT)

        all_pts = [pt_kpi, pt_bg, pt_dept, pt_stay, pt_status, pt_month, pt_bg_adm]

        # 3. Design Dark Black + Mint-Teal Dashboard Canvas
        ws_dash.Activate()
        xl.ActiveWindow.DisplayGridlines = False
        xl.ActiveWindow.Zoom = 85
        ws_dash.Cells.Interior.Color = BLACK_BG
        ws_dash.Tab.Color = MINT

        # Left Sidebar Outer Frame
        sb_box = ws_dash.Shapes.AddShape(XL_ROUND_RECT, 12, 12, 195, 675)
        _style_rounded_box(sb_box, CARD_BG, MINT, 1.4)

        sb_title1 = ws_dash.Shapes.AddTextbox(1, 22, 20, 175, 24)
        sb_title1.Fill.Visible = False
        sb_title1.Line.Visible = False
        sb_title1.TextFrame.Characters().Text = "HEALTHCARE"
        sb_title1.TextFrame.Characters().Font.Name = "Segoe UI"
        sb_title1.TextFrame.Characters().Font.Size = 15
        sb_title1.TextFrame.Characters().Font.Bold = True
        sb_title1.TextFrame.Characters().Font.Color = WHITE
        sb_title1.TextFrame.HorizontalAlignment = -4108

        sb_title2 = ws_dash.Shapes.AddTextbox(1, 22, 42, 175, 22)
        sb_title2.Fill.Visible = False
        sb_title2.Line.Visible = False
        sb_title2.TextFrame.Characters().Text = "ANALYTICS"
        sb_title2.TextFrame.Characters().Font.Name = "Segoe UI"
        sb_title2.TextFrame.Characters().Font.Size = 13
        sb_title2.TextFrame.Characters().Font.Bold = True
        sb_title2.TextFrame.Characters().Font.Color = MINT
        sb_title2.TextFrame.HorizontalAlignment = -4108

        # Top Header Textboxes
        hdr = ws_dash.Shapes.AddTextbox(1, 224, 12, 740, 28)
        hdr.Fill.Visible = False
        hdr.Line.Visible = False
        hdr.TextFrame.Characters().Text = "Healthcare Patient & Blood Group Analysis"
        hdr.TextFrame.Characters().Font.Name = "Segoe UI"
        hdr.TextFrame.Characters().Font.Size = 18
        hdr.TextFrame.Characters().Font.Bold = True
        hdr.TextFrame.Characters().Font.Color = WHITE

        sub_hdr = ws_dash.Shapes.AddTextbox(1, 224, 39, 740, 20)
        sub_hdr.Fill.Visible = False
        sub_hdr.Line.Visible = False
        sub_hdr.TextFrame.Characters().Text = "Analyzing Patient Demographics, Blood Group Distribution & Treatment Outcomes"
        sub_hdr.TextFrame.Characters().Font.Name = "Segoe UI"
        sub_hdr.TextFrame.Characters().Font.Size = 10.5
        sub_hdr.TextFrame.Characters().Font.Color = MINT

        # 4 Dynamic KPI Cards pointing cleanly to Row 4 of pt_KPI (A4:D4)
        kpi_specs = [
            ("Total Patients", "=Pivot_Engine!A4", "#,##0", 224),
            ("Average Cost", "=Pivot_Engine!B4", "$#,##0.00", 476),
            ("Average Age", "=Pivot_Engine!C4", "0.00", 728),
            ("Average Stay Days", "=Pivot_Engine!D4", "0.00", 980),
        ]
        for idx, (label, formula_ref, num_fmt, left_x) in enumerate(kpi_specs):
            kbox = ws_dash.Shapes.AddShape(XL_ROUND_RECT, left_x, 70, 238, 86)
            _style_rounded_box(kbox, CARD_BG, MINT, 1.2)

            lbl_box = ws_dash.Shapes.AddTextbox(1, left_x + 12, 78, 214, 24)
            lbl_box.Fill.Visible = False
            lbl_box.Line.Visible = False
            lbl_box.TextFrame.Characters().Text = label
            lbl_box.TextFrame.Characters().Font.Name = "Segoe UI"
            lbl_box.TextFrame.Characters().Font.Size = 11
            lbl_box.TextFrame.Characters().Font.Color = OFF_WHITE
            lbl_box.TextFrame.HorizontalAlignment = -4108

            ref_cell = ws_pivot.Range(f"G{4 + idx}")
            ref_cell.Formula = formula_ref
            ref_cell.NumberFormat = num_fmt

            val_box = ws_dash.Shapes.AddTextbox(1, left_x + 12, 106, 214, 42)
            val_box.Fill.Visible = False
            val_box.Line.Visible = False
            val_box.DrawingObject.Formula = f"=Pivot_Engine!$G${4 + idx}"
            val_box.TextFrame.Characters().Font.Name = "Segoe UI"
            val_box.TextFrame.Characters().Font.Size = 22
            val_box.TextFrame.Characters().Font.Bold = True
            val_box.TextFrame.Characters().Font.Color = WHITE
            val_box.TextFrame.HorizontalAlignment = -4108

        # 4. 6 Native PivotCharts on Dashboard
        co1 = ws_dash.ChartObjects().Add(224, 170, 326, 248)
        co1.Chart.SetSourceData(pt_bg.TableRange1)
        _style_pivot_chart(co1, "PATIENTS BY BLOOD GROUP ANALYSIS", XL_COL_CLUSTERED, [MINT, EMERALD], legend_pos=-4152)

        co2 = ws_dash.ChartObjects().Add(562, 170, 336, 248)
        co2.Chart.SetSourceData(pt_dept.TableRange1)
        _style_pivot_chart(co2, "DEPARTMENTS BY TREATMENT COST", XL_BAR_CLUSTERED, [MINT], legend_pos=-4152)
        co2.Chart.HasLegend = False

        co3 = ws_dash.ChartObjects().Add(910, 170, 308, 248)
        co3.Chart.SetSourceData(pt_stay.TableRange1)
        _style_pivot_chart(co3, "PATIENTS BY STAY DURATION", XL_DOUGHNUT, [MINT, EMERALD, PINE], legend_pos=-4107)

        co4 = ws_dash.ChartObjects().Add(224, 432, 310, 255)
        co4.Chart.SetSourceData(pt_status.TableRange1)
        _style_pivot_chart(co4, "PATIENTS BY STATUS", XL_PIE, [MINT, EMERALD, OFF_WHITE], legend_pos=-4152)

        co5 = ws_dash.ChartObjects().Add(546, 432, 336, 255)
        co5.Chart.SetSourceData(pt_month.TableRange1)
        _style_pivot_chart(co5, "MONTHLY PATIENT ADMISSION", XL_LINE_MARKERS, [MINT], legend_pos=-4107)
        co5.Chart.HasLegend = False

        co6 = ws_dash.ChartObjects().Add(894, 432, 324, 255)
        co6.Chart.SetSourceData(pt_bg_adm.TableRange1)
        _style_pivot_chart(co6, "BLOOD GROUP BY ADMISSION TYPE", XL_COL_CLUSTERED, [MINT, WHITE, EMERALD], legend_pos=-4152)

        # 5. Add Custom Dark-Mint Slicer Style + Position All 3 Slicers Explicitly Inside Left Sidebar!
        slicer_style_name = _create_mint_slicer_style(wb)
        slicer_configs = [
            ("Gender", "Gender", 82, 86, 2),
            ("Blood Type", "Blood Group", 178, 176, 3),
            ("Department", "Department", 364, 312, 1),
        ]
        for field_name, caption, top_y, height_px, num_cols in slicer_configs:
            sc = wb.SlicerCaches.Add2(pt_kpi, field_name)
            for other_pt in all_pts[1:]:
                sc.PivotTables.AddPivotTable(other_pt)
            sl = sc.Slicers.Add(ws_dash)
            sl.Name = f"Slicer_{field_name.replace(' ', '_')}"
            sl.Caption = caption
            sl.Left = 22
            sl.Top = top_y
            sl.Width = 175
            sl.Height = height_px
            sl.NumberOfColumns = num_cols
            sl.Style = slicer_style_name

        # Recalculate and export full Dashboard canvas PNG (A1:Z47 covers entire height cleanly)
        import time
        xl.CalculateFull()
        time.sleep(0.6)
        ws_dash.Range("A1:Z47").CopyPicture(Appearance=1, Format=2)
        time.sleep(0.8)
        temp_co = ws_dash.ChartObjects().Add(0, 0, 1250, 710)
        temp_co.Activate()
        temp_co.Chart.Paste()
        time.sleep(0.4)
        temp_co.Chart.Export(PREVIEW_PNG, "PNG")
        temp_co.Delete()

        ws_dash.Range("A1").Select()
        wb.SaveAs(OUT_XLSX, FileFormat=51)
        wb.Close(SaveChanges=False)
    finally:
        xl.Quit()

    return OUT_XLSX


def _col_letter(n: int) -> str:
    res = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


if __name__ == "__main__":
    path = build_excel_dashboard()
    print("Generated native Excel dashboard:", path)
