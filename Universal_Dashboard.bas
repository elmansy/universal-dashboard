Attribute VB_Name = "UniversalDashboard"
Option Explicit

' ==========================================================================
' UNIVERSAL EXCEL DASHBOARD - one module for ANY data and ANY activity
' --------------------------------------------------------------------------
' Paste this module into any workbook (save it as .xlsm), open the sheet that
' holds the data and run BuildDashboard. The macro:
'   1. finds the data table and its header row, studies every column
'      (dates, numbers, categories, IDs) and the activity of the data,
'   2. cleans the data into a new sheet (spaces, text numbers, text dates,
'      Arabic digits, blank rows, case) and adds period helper columns,
'   3. builds a pivot table sheet (one pivot per chart and KPI group),
'   4. builds an interactive dashboard (6 KPIs, 5 charts, slicers, insights,
'      alerts, top / bottom 5) in the colours and icons of the activity,
'   5. writes an executive summary and a data quality report.
' The source sheet is never changed. Only sheets created by this macro are
' ever deleted. Arabic headers give an Arabic right-to-left dashboard.
' Public macros: BuildDashboard, RefreshDashboard, ResetFilters, ClearOneFilter, ShowDesigns, PickDesign, RestyleDashboard,
'                RebuildDashboard, RecolorFlagship, ToggleLanguage, GoDashboard, GoSummary, GoQuality, GoData
' Default look: the Flagship design (night or day) - a story card, KPI row, charts, a heat map,
' a leaderboard and alert tiles. The classic styles stay available in the Design gallery.
' --------------------------------------------------------------------------
' VERSION 2 (Nov 2026)
'   Flagship design (night / day), line icons, live heat map and leaderboard in cells.
'   Text stays text in the clean data (00123, 1-5, 3/4 are no longer turned into numbers or dates).
'   Decimal commas (12,5  1.234,56), Excel serials and date-times stored as text are read correctly.
'   Changes are measured against |previous| (no more "down 150%" when a loss shrinks), and only the
'   months present in both periods are compared (a full year is never set against four months).
'   Excel Tables: the totals row and anything typed under the table are not read as data.
'   Opens on the last well-covered year; blank items are labelled; faster on large tables.
'   Windows only (a clear message on a Mac).
'   Flagship colours (night / day and 5 colour sets) change in place in about 2 seconds, without
'   rebuilding the data (RecolorFlagship); only a switch to or from a classic style rebuilds.
' VERSION 3 (Nov 2026)
'   Language button in the header (English <-> Arabic) and a Language row in the Design gallery
'   (automatic from the headers, English, Arabic); the choice is saved in the workbook.
' VERSION 7 (Nov 2026) - show modes
'   Animate (header): the charts grow again from zero (PlayCharts).
'   Time machine (play icon beside the month filter): the period plays month by month, one month
'   added at a time, with a badge showing the month; Esc stops; the filter is put back (TimeMachine).
'   Present (header): a guided tour - each card is lit while the rest is dimmed, a bubble in the
'   signature colours tells what the card says, the charts grow; Esc stops (PresentDashboard).
' VERSION 6.1 (Nov 2026) - an Animate button in the header (PlayCharts) replays the growth of the charts.
' VERSION 6 (Nov 2026) - Aurora Flagship, signature colours
'   Signature gradient for each colour set (indigo-purple, emerald-cyan, sky-indigo, rose-amber,
'   amber-rose): the headline card (three colours, two soft lights inside), Refresh and Design
'   buttons, and a brighter aurora; the day canvas gets the same light as a pastel tint and deeper,
'   indigo-tinted card shadows.
'   Night neon: bars, columns, the ring, lines and the KPI rings glow in their own colour.
'   KPI rings: percentage KPIs (margin, achievement...) show a ring in the tile's colour instead of
'   a sparkline (helper cells in column PC_R).
'   Growth animation: after BuildDashboard and Refresh the charts grow from zero to their values
'   (growth factor in the cell of column PC_ANIM, value scales held still while they grow).
' VERSION 5 (Nov 2026) - Aurora Flagship
'   Aurora canvas: soft pools of the main colours behind see-through glass cards (16 pt corners,
'   hairline edge, lit top edge, soft shadow); the same design on the night and the day canvas.
'   Sidebar: the activity's 3D icon and the product name, the pages (Dashboard, Summary, Data
'   quality, Data), the filters with chosen items in the main colour, clear and refresh.
'   Header beside the sidebar: title, data line, and glass pills for what is shown, the language
'   and the design gallery.
'   Headline card: a deep gradient of the main colours with white text - headline sentence, big
'   figure, its change in a white pill and a gauge (target achieved, or this period against the
'   one before; helper cells in column PC_G).
'   KPI tiles: a lit line and a halo in each tile's own colour, the 3D icon, the figure with a short
'   change chip (helper cells in column PC_K), a note when there is no comparison, area sparkline.
'   Card heads: 3D icon, title and a line saying what the chart shows; ranking places numbered,
'   the doughnut legend with share bars, the trend peak in an accent pill.
' VERSION 4 (Nov 2026) - Executive Flagship
'   Executive colours: calm night / day neutrals and 5 refined colour sets (indigo, emerald,
'   ocean, rose, amber). Varied series colours: the main colour, the accent and six distinct
'   hues per set (FlagSeries) - one colour per bar of the item charts, per doughnut slice,
'   per KPI trend line and per leaderboard place; time series keep one colour.
'   Smart 3D icons: 61 colourful 3D icons (16 new: pin, globe, star, clock, pie, layers,
'   calculator, factory, stethoscope, pill, key, eye, check, heat grid, bars, cash). Each icon
'   is chosen by what the column is about (salary, cost, rating, patients, region, product,
'   channel, status... in English and Arabic, SmartIcon) and then by the activity (ActIcon);
'   the header shows the 3D icon of the activity. White / dark duotone glyphs stay only on
'   coloured buttons.
'   Cards: 12 pt corners, hairline edge and a soft shadow on both canvases; KPI tiles with a
'   quiet caption, the figure, a trend line and the change in a pill; a flat brand mark and
'   a hairline rule under the header; leaderboard badges in the main colour and its tint.
'   Charts: flat bars, trend columns that fade downwards, dashed guides, a smooth second line,
'   a thin doughnut ring with readable labels, figures in the number font.
'   Text on coloured buttons is white or dark, whichever reads better (OnColor).
'   Pro charts: the Flagship cards no longer use pivot charts but charts drawn from live helper
'   cells (hidden columns CT onwards, workbook names udPro_...), still driven by every slicer:
'   ranking bars on grey tracks in varied gradient colours; the trend as a glowing area under a
'   smooth line with its average (dashed), its peak and its last value marked; columns in varied
'   colours with their average line; a thin ring with its own legend (dot, name, share); area
'   sparklines with an end dot in the KPI tiles. Any card whose pro chart cannot be built falls
'   back to the pivot chart of v3.
'   3D charts: bars, columns and the ring get a round lit bevel, a plastic finish and a soft
'   shadow; the trend and KPI lines float with a coloured shadow and a faint glow. The Design
'   gallery has a "Chart look" row (3D depth / Flat), applied in place by RestyleCharts.
' ==========================================================================

' ---------------- OPTIONAL SETTINGS (leave empty = automatic) ------------
Private Const SET_DATA_SHEET As String = "All_Sales_Q3"
Private Const SET_HEADER_ROW As Long = 1
Private Const SET_LANGUAGE As String = "EN"
Private Const SET_ACTIVITY As String = "sales"
                                                  ' healthcare marketing logistics service realestate general
Private Const SET_MAIN_MEASURE As String = "Epson Total"
Private Const SET_DATE_COLUMN As String = "Date"
Private Const SET_TITLE As String = "Epson Retail Team Sales - Q3 FY26"
Private Const SET_STYLE As String = ""            ' flagship dark light gradient soft; "" = the design chosen with the Design button
Private Const SET_COLORS As String = ""           ' flagship: night day | other styles: activity slate navy graphite; "" = Design button
Private Const SET_ACCENT As String = ""           ' flagship colour set: indigo emerald ocean rose amber; "" = Design button
Private Const DEFAULT_STYLE As String = "flagship"
Private Const DEFAULT_COLORS As String = "night"
Private Const CLASSIC_STYLE As String = "gradient"
Private Const CLASSIC_COLORS As String = "activity"
Private Const DATE_ORDER_DEFAULT As String = "DMY" ' text dates such as 03/04/2025 when the order is unclear

' Detection limits
Private Const MAX_DIM_ITEMS As Long = 60          ' a text column with more distinct values is not a dimension
Private Const MAX_SLICER_ITEMS As Long = 30       ' a slicer is only built for 30 items or fewer
Private Const TYPE_SHARE As Double = 0.8          ' share of values needed to call a column date / number
Private Const MAX_PROFILE_ROWS As Long = 20000    ' rows sampled when profiling very large tables

' Alert limits
Private Const CHG_RED As Double = -0.1
Private Const BAD_RED As Double = 0.15
Private Const BAD_AMBER As Double = 0.08
Private Const LEAD_RED As Double = 0.5
Private Const LEAD_AMBER As Double = 0.35
Private Const TOP3_RED As Double = 0.8
Private Const TOP3_AMBER As Double = 0.6
Private Const DQ_RED As Double = 0.1
Private Const OUT_RED As Double = 0.05

' Output objects
Private Const BUILT_TAG As String = "BuiltByBuildDashboard"
Private Const SRC_TAG As String = "DashboardSource"
Private Const TBL_NAME As String = "tblDashClean"
Private Const STYLE_SLICER As String = "UniversalDashFilters"
Private Const SLC_PREFIX As String = "SlcUD_"
Private Const CLEAN_TOP As Long = 4
Private Const PIVOT_TOP As Long = 4
Private Const PV_SPAN As Long = 40

' Pivot table names
Private Const PT_KPI As String = "PT_KPI"
Private Const PT_ALL As String = "PT_All"
Private Const PT_PER As String = "PT_Period"
Private Const PT_CMP As String = "PT_Compare"
Private Const PT_A As String = "PT_SlotA"
Private Const PT_B As String = "PT_SlotB"
Private Const PT_C As String = "PT_SlotC"
Private Const PT_D As String = "PT_SlotD"
Private Const PT_E As String = "PT_SlotE"
Private Const PT_D1 As String = "PT_Dim1All"
Private Const PT_D2 As String = "PT_Dim2All"
Private Const PT_DE As String = "PT_ItemsAll"
Private Const PT_TOP5 As String = "PT_Top5"
Private Const PT_BOT5 As String = "PT_Bottom5"
Private Const CALC_AVG As String = "UD_AvgPerRecord"
Private Const CALC_RATIO As String = "UD_BadRatio"
Private Const CALC_AVG2 As String = "UD_Avg2PerRecord"

' Column types found by the profiler
Private Const T_EMPTY As Long = 0
Private Const T_DATE As Long = 1
Private Const T_NUM As Long = 2
Private Const T_CAT As Long = 3
Private Const T_NAME As Long = 4
Private Const T_TEXT As Long = 5
Private Const T_ID As Long = 6
Private Const T_YEAR As Long = 7
Private Const T_MONTH As Long = 8
Private Const T_PART As Long = 9

' Fixed house colours (all activities)
Private Const C_TEXT As Long = 2170653        ' RGB(29, 31, 33)
Private Const C_GREY As Long = 7367518        ' RGB(94, 107, 112)
Private Const C_GOOD As Long = 3308846        ' RGB(46, 125, 50)
Private Const C_WHITE As Long = 16777215      ' RGB(255, 255, 255)
Private Const C_SHADOW As Long = 2108187      ' RGB(27, 43, 32)
Private Const C_AMBER As Long = 1484274       ' RGB(242, 165, 22)
Private Const C_OK_FILL As Long = 15332840    ' RGB(232, 245, 233)
Private Const C_WARN_FILL As Long = 14742527  ' RGB(255, 243, 224)
Private Const C_CRIT_FILL As Long = 15396093  ' RGB(253, 236, 234)
Private Const C_NODATA_TXT As Long = 9604991  ' RGB(127, 143, 146)
Private Const C_SUB As Long = 5589565         ' RGB(61, 74, 85) KPI titles
Private Const C_CHIP As Long = 16118254       ' RGB(238, 241, 245) neutral chips

' Fonts
Private Const FONT_TITLE As String = "Tajawal Black"
Private Const FONT_BOLD As String = "Tajawal ExtraBold"
Private Const FONT_MED As String = "Tajawal Medium"
Private Const FONT_FALLBACK As String = "Segoe UI"
Private Const FONT_SYM As String = "Segoe UI Symbol"
Private Const FMT_DONUT_PCT As String = "[<0.045]"""";0%"

' Slicer style elements (XlTableStyleElementType values)
Private Const XS_WHOLE As Long = 0
Private Const XS_HEADER As Long = 1
Private Const XS_UNSEL_DATA As Long = 28
Private Const XS_UNSEL_NODATA As Long = 29
Private Const XS_SEL_DATA As Long = 30
Private Const XS_SEL_NODATA As Long = 31
Private Const XS_HOV_UNSEL As Long = 32
Private Const XS_HOV_SEL As Long = 33

' ---------------- LAYOUT (points, from the start side; house design 7.2) ----
Private Const CANVAS_X As Single = 10
Private Const CANVAS_W As Single = 1435
Private Const HDR_Y As Single = 8
Private Const HDR_H As Single = 112
Private Const PANEL_W As Single = 219
Private Const MAIN_X As Single = 242
Private Const STRIP_Y As Single = 128
Private Const PANEL_Y As Single = 128
Private Const KPI_Y As Single = 166
Private Const KPI_W As Single = 190
Private Const KPI_H As Single = 118
Private Const KPI_STEP As Single = 202.6
Private Const ROW1_Y As Single = 296
Private Const ROW1_H As Single = 268
Private Const SLOT_A_W As Single = 444
Private Const SLOT_B_X As Single = 698
Private Const SLOT_B_W As Single = 747
Private Const ROW2_Y As Single = 576
Private Const ROW2_H As Single = 264
Private Const ROW3_Y As Single = 852
Private Const ROW3_H As Single = 250
Private Const CARD3_W As Single = 392
Private Const CARD3_STEP As Single = 405.5
Private Const ADJ_HDR As Single = 0.07
Private Const ADJ_CARD As Single = 0.12
Private Const ADJ_PANEL As Single = 0.04

' ---------------- LAYOUT of the Flagship design (points) ----
Private Const FL_TOP As Single = 84               ' first row of cards and the filter panel
Private Const FL_R1_H As Single = 250             ' story card + main dimension card
Private Const FL_STORY_W As Single = 720
Private Const FL_RIGHT_X As Single = 974          ' MAIN_X + FL_STORY_W + 12
Private Const FL_KPI_Y As Single = 346
Private Const FL_KPI_H As Single = 122
Private Const FL_R3_Y As Single = 480             ' trend + share doughnut
Private Const FL_R3_H As Single = 300
Private Const FL_R3_BW As Single = 790
Private Const FL_R4_Y As Single = 792             ' heat map + leaderboard
Private Const FL_R4_H As Single = 290
Private Const FL_R5_Y As Single = 1094            ' third chart + alert tiles
Private Const FL_R5_H As Single = 250
Private Const FL_HALF_W As Single = 600
Private Const FL_BOTTOM As Single = 1344
Private Const FL_RIGHT2_X As Single = 854         ' right card of rows 4 and 5 (MAIN_X + FL_HALF_W + 12)
Private Const R_FL As Long = 65                   ' helper rows of the story card (65 - 70)
Private Const PT_HEAT As String = "PT_Heat"

' Hidden helper cells on the Dashboard (column BZ onwards)
Private Const HC As Long = 78
Private Const HC_COUNT As Long = 18
' v4 pro charts: hidden helper blocks after the helper cells (columns CT onwards)
Private Const PRO_COL As Long = 98                    ' first helper column of the pro charts (after HC + HC_COUNT)
Private Const PC_STRIDE As Long = 8               ' columns per chart block
Private Const PC_A As Long = 98
Private Const PC_B As Long = 106
Private Const PC_C As Long = 114
Private Const PC_D As Long = 122
Private Const PC_E As Long = 130
Private Const PC_S As Long = 138                  ' sparklines: 3 columns per KPI (138 - 155)
Private Const PC_G As Long = 156                  ' v5 gauge of the headline card (rows 1 - 4)
Private Const PC_K As Long = 158                  ' v5 short change chips of the KPI tiles (good / bad)
Private Const PC_ANIM As Long = 160               ' v6 growth factor of the charts (row 1): 0 .. 1
Private Const PC_R As Long = 162                  ' v6 KPI rings: filled share and rest (row = KPI + 2)
Private Const PC_LAST As Long = 166
Private Const R_SET As Long = 3
Private Const R_CMP As Long = 8
Private Const MAX_SUB As Long = 31
Private Const R_TOT As Long = 39
Private Const R_KPI As Long = 42
Private Const R_DONUT As Long = 49
Private Const R_INS As Long = 51
Private Const R_ALR As Long = 58
Private Const R_EXTRA As Long = 63
Private Const R_TOP As Long = 72
Private Const R_BOT As Long = 78
Private Const R_SHOW As Long = 84
Private Const R_PLIST As Long = 86
Private Const MAX_PLIST As Long = 400

' ---------------- THEME (set at run time from the activity) ----------------
Private C_HDARK As Long, C_BG As Long, C_PRIMARY As Long, C_PRIMARY_LT As Long
Private C_ACCENT As Long, C_ACCENT_SOFT As Long, C_BAD As Long, C_BAD_LT As Long
Private C_DN3 As Long, C_DN4 As Long, C_DN5 As Long, C_DN6 As Long, C_TINT As Long
Private C_NODATA As Long, C_PANEL_TXT As Long
Private HX_DARK As String, HX_DEEP As String, HX_PRIMARY As String, HX_ACCENT As String
' frame (header band + filter panel) colours of the chosen style
Private gStyle As String, gColors As String, gAccent As String
Private gKeepDesign As Boolean
Private gOldC(1 To 15) As Long, gNewC(1 To 15) As Long
Private F_HDR As Long, F_HDR2 As Long, F_HT1 As Long, F_HT2 As Long, F_PILL As Long, F_PILLT As Long, F_PILLTR As Single
Private F_PANEL As Long, F_PANELL As Long, F_PT As Long, F_PX As Long, F_SEL As Long, F_SELT As Long, F_UNSEL As Long
Private F_UNSELT As Long, F_NAV As Long, F_NAVT As Long, F_NAVL As Long, F_ABOUT As Long, F_ABOUTH As Long
Private gHeroLight As Boolean
' surfaces and inks (classic: white cards and dark text; Flagship night: dark cards and light text)
Private C_CARD As Long, C_INK As Long, C_INK2 As Long, C_LINE As Long, C_SURF2 As Long, C_POS As Long, C_WARN As Long
' Flagship heat map plan: rows = top items of the first dimension, columns = months or the second dimension
Private gHeatField As String
Private gHeatN As Long, gHeatNR As Long
Private gHeatCols() As Variant
Private gHeatRows() As String
Private gQuiet As Boolean

' ---------------- module state ----------------
Private gStage As String
Private gCalc As Long
Private gAR As Boolean
Private gRTL As Boolean
Private gAct As String
Private gTitle As String
Private gBrand1 As String
Private gBrand2 As String
Private gNoun As String
Private gNounS As String
Private gSrcName As String
Private gHdrRow As Long
Private gFirstCol As Long
Private wsSrc As Worksheet
Private wsClean As Worksheet
Private wsPivot As Worksheet
Private wsDash As Worksheet
Private wsSum As Worksheet
Private wsDQ As Worksheet
Private gShClean As String, gShPivot As String, gShDash As String, gShSum As String, gShDQ As String
Private gData As Variant
Private gRows As Long
Private gCols As Long
Private gSrcRows As Long
Private gSrcCols As Long
Private gNextCol As Long
Private gPivotNo As Long
Private gChecks As Long
Private gDateOrder As String
Private gMinDate As Date
Private gMaxDate As Date
Private gFontTitle As String
Private gFontBold As String
Private gFontMed As String
Private gFontNum As String
Private gFontFallback As Boolean

' column profile (1..gSrcCols)
Private gTyp() As Long
Private gNonBlank() As Long
Private gDistinct() As Long
Private gAvgType() As Boolean
Private gBadKw() As Boolean
Private gHdr() As String

' roles (column numbers in gData, 0 = none)
Private colDate As Long, colYearSrc As Long, colMonthSrc As Long, colId As Long
Private colM1 As Long, colM2 As Long, colM3 As Long, colBad As Long, colA1 As Long
Private colDim1 As Long, colDim2 As Long, colDimD As Long, colDimE As Long
Private colYear As Long, colMonthNo As Long, colMLabel As Long, colQtr As Long, colYM As Long
Private colYQ As Long, colSub As Long, colDayLbl As Long, colRecords As Long, colA1n As Long, colBand As Long
Private gM1IsRecords As Boolean
Private gM1Bad As Boolean
Private hM1 As String, hM2 As String, hM3 As String, hBad As String, hA1 As String, hA1n As String
Private hDim1 As String, hDim2 As String, hDimD As String, hDimE As String, hId As String
Private hYear As String, hMonthNo As String, hMLabel As String, hQtr As String, hYM As String
Private hYQ As String, hSub As String, hDayLbl As String, hRecords As String, hBand As String
Private gSlcFields(1 To 4) As String
Private gSlcIcons(1 To 4) As String
Private gSlcCount As Long

' period mode: Y = years, Q = quarters of one year, M = months of one quarter, N = no comparison
Private gMode As String
Private gPerField As String
Private gTrendField As String
Private gPerLabels() As String
Private gPerCount As Long
Private gCurPer As String
Private gPrevPer As String
Private gSubMax As Long
Private gLastSub As Long

' KPI plan (0..5)
Private kTitle(0 To 5) As String
Private kCap(0 To 5) As String
Private kKind(0 To 5) As String
Private kFmt(0 To 5) As String
Private kPol(0 To 5) As Long
Private kNum(0 To 5) As Long
Private kDen(0 To 5) As Long
Private kIcon(0 To 5) As String
Private kField(0 To 5) As String
Private gCmpFields() As String
Private gCmpCaps() As String
Private gCmpCount As Long

' chart plan
Private gFmtA As String, gFmtB As String, gFmtB2 As String, gFmtC As String, gFmtE As String
Private gBTwo As Boolean
Private gETwo As Boolean
Private gEByPeriod As Boolean
Private gEField As String
Private gE2Field As String
Private gRankOne As Boolean
Private gB2Secondary As Boolean
Private gHasC As Boolean
Private gCField As String
Private gCDim As String
Private gTitleA As String, gTitleB As String, gTitleC As String, gTitleD As String, gTitleE As String
Private gUnitDonut As String

' cleaning and quality counters
Private gBlankRows As Long, gTrimmed As Long, gCaseFixed As Long, gTextNum As Long
Private gBadNum As Long, gTextDate As Long, gBadDate As Long, gDupIds As Long
Private gDupRows As Long, gNegValues As Long, gOutliers As Long, gPartialMonth As Long
Private gBlankKey As Long, gHierConf As Long, gHierText As String, gRenamedHdr As Long
Private gBadDateList As String
Private gNumCols As String
Private gTblLastRow As Long

' ==========================================================================
' PUBLIC MACROS
' ==========================================================================
Public Sub BuildDashboard()
    Dim t0 As Double
    Dim msg As String
    #If Mac Then
        MsgBox "This dashboard builder needs Excel for Windows (it uses Windows-only parts of VBA).", vbExclamation, "BuildDashboard"
        Exit Sub
    #End If
    On Error GoTo Fail
    t0 = Timer
    SpeedOn
    ResolveFonts
    gStage = "0 FindData"
    Progress 0, "Looking for the data table..."
    FindSource
    DetectLanguage
    InitNames
    LeaveBuiltSheet
    DeleteOldSheets

    gStage = "1 CleanData"
    Progress 1, "Studying the columns and cleaning the data..."
    CleanData
    ApplyTheme
    PlanKpis

    gStage = "2 BuildTable"
    Progress 2, "Building the Excel table..."
    BuildTable

    gStage = "3 BuildPivots"
    Progress 3, "Building pivot tables..."
    BuildPivots

    gStage = "4 BuildDashboardSheet"
    Progress 4, "Building the dashboard (header, filters, KPIs, charts)..."
    BuildDashboardSheet

    gStage = "5 BuildInsights"
    Progress 5, "Writing insights, alerts and top / bottom 5..."
    BuildInsights

    gStage = "6 BuildSummary"
    Progress 6, "Writing the executive summary..."
    BuildSummary

    gStage = "7 BuildQualityReport"
    Progress 7, "Writing the data quality report..."
    BuildQualityReport

    gStage = "Finish"
    Finish t0
    Exit Sub

Fail:
    msg = "The dashboard build stopped at stage: " & gStage & vbCrLf & vbCrLf & _
          "Error " & Err.Number & ": " & Err.Description
    DeleteTempSvgs
    SpeedOff
    MsgBox msg, vbCritical, "BuildDashboard"
End Sub

Public Sub RefreshDashboard()
    Dim pt As PivotTable
    On Error GoTo Fail
    Set wsDash = BuiltSheet("dash")
    Set wsPivot = BuiltSheet("pivot")
    If wsDash Is Nothing Or wsPivot Is Nothing Then
        MsgBox "Run BuildDashboard first.", vbExclamation, "Dashboard"
        Exit Sub
    End If
    ReadStoredState
    ResolveFonts
    Application.ScreenUpdating = False
    For Each pt In wsPivot.PivotTables
        pt.PivotCache.Refresh
        Exit For
    Next pt
    Application.Calculate
    FormatAllCharts
    UpdateAlertColors
    Application.ScreenUpdating = True
    Application.StatusBar = False
    AnimateCharts
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    MsgBox "Refresh failed: " & Err.Description, vbCritical, "Dashboard"
End Sub

Public Sub ResetFilters()
    Dim sc As SlicerCache
    On Error Resume Next
    SpeedOn
    For Each sc In ThisWorkbook.SlicerCaches
        If Left$(sc.Name, Len(SLC_PREFIX)) = SLC_PREFIX Then sc.ClearManualFilter
    Next sc
    Set wsDash = BuiltSheet("dash")
    If Not wsDash Is Nothing Then
        ReadStoredState
        ResolveFonts
        Application.Calculate
        FormatAllCharts
        UpdateAlertColors
    End If
    SpeedOff
End Sub

Public Sub ClearOneFilter()
    ' button x next to a slicer: clears that slicer only
    Dim nm As String
    On Error Resume Next
    nm = CStr(Application.Caller)
    SpeedOn
    ThisWorkbook.SlicerCaches(SLC_PREFIX & Mid$(nm, Len("clr_slc") + 1)).ClearManualFilter
    Set wsDash = BuiltSheet("dash")
    If Not wsDash Is Nothing Then
        ReadStoredState
        ResolveFonts
        Application.Calculate
        FormatAllCharts
        UpdateAlertColors
    End If
    SpeedOff
    Err.Clear
End Sub

Public Sub GoDashboard()
    GoBuilt "dash"
End Sub

Public Sub GoSummary()
    GoBuilt "sum"
End Sub

Public Sub GoQuality()
    GoBuilt "dq"
End Sub

Public Sub GoData()
    Dim ws As Worksheet, nm As String
    Set ws = BuiltSheet("dash")
    If ws Is Nothing Then
        MsgBox "Run BuildDashboard first.", vbExclamation, "Dashboard"
        Exit Sub
    End If
    nm = TagValue(ws, SRC_TAG)
    If SheetExists(nm) Then
        Application.Goto ThisWorkbook.Worksheets(nm).Range("A1"), True
    Else
        MsgBox "The data sheet """ & nm & """ was not found.", vbExclamation, "Dashboard"
    End If
End Sub

' ==========================================================================
' FRAMEWORK
' ==========================================================================
Private Sub SpeedOn()
    gCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
End Sub

Private Sub SpeedOff()
    On Error Resume Next
    If gCalc = 0 Then gCalc = xlCalculationAutomatic
    Application.Calculation = gCalc
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

Private Sub LogStep(ByVal txt As String)
    ' appends one line to Dashboard_log.txt next to the workbook (or in TEMP)
    Dim f As Integer
    Dim p As String
    On Error Resume Next
    p = ThisWorkbook.Path
    If Len(p) = 0 Or LCase$(Left$(p, 4)) = "http" Then p = Environ$("TEMP")
    f = FreeFile
    Open p & Application.PathSeparator & "Dashboard_log.txt" For Append As #f
    Print #f, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & txt
    Close #f
    Err.Clear
End Sub

Private Sub Progress(ByVal stepNo As Long, ByVal txt As String)
    LogStep "Step " & stepNo & ": " & txt
    If stepNo = 0 Then
        Application.StatusBar = "Preparing - " & txt
    Else
        Application.StatusBar = "Step " & stepNo & " of 7 - " & txt
    End If
End Sub

Private Function SheetExists(ByVal nm As String) As Boolean
    Dim ws As Worksheet
    If Len(nm) = 0 Then Exit Function
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    SheetExists = Not ws Is Nothing
End Function

Private Function TagValue(ByVal ws As Worksheet, ByVal tagName As String) As String
    Dim i As Long
    TagValue = ""
    On Error Resume Next
    For i = 1 To ws.CustomProperties.Count
        If ws.CustomProperties.Item(i).Name = tagName Then
            TagValue = CStr(ws.CustomProperties.Item(i).Value)
            Exit Function
        End If
    Next i
End Function

Private Function BuiltByMacro(ByVal ws As Worksheet) As Boolean
    BuiltByMacro = (Len(TagValue(ws, BUILT_TAG)) > 0)
End Function

Private Function BuiltSheet(ByVal role As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If TagValue(ws, BUILT_TAG) = role Then
            Set BuiltSheet = ws
            Exit Function
        End If
    Next ws
End Function

Private Sub GoBuilt(ByVal role As String)
    Dim ws As Worksheet
    Set ws = BuiltSheet(role)
    If ws Is Nothing Then
        MsgBox "Run BuildDashboard first.", vbExclamation, "Dashboard"
    Else
        Application.Goto ws.Range("A1"), True
    End If
End Sub

Private Function FreeSheetName(ByVal nm As String) As String
    ' a name that is not used by any sheet (user sheets are never touched)
    Dim i As Long, t As String
    t = Left$(nm, 31)
    i = 1
    Do While SheetExists(t)
        i = i + 1
        t = Left$(nm, 27) & " (" & i & ")"
    Loop
    FreeSheetName = t
End Function

Private Function CreateSheet(ByVal nm As String, ByVal role As String) As Worksheet
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(, ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    ws.Name = FreeSheetName(nm)
    ws.CustomProperties.Add BUILT_TAG, role
    ws.DisplayRightToLeft = gRTL
    Set CreateSheet = ws
End Function

Private Sub LeaveBuiltSheet()
    ' the sheets built last time are deleted next: show the data sheet first
    Dim ws As Worksheet
    On Error Resume Next
    If TypeName(ActiveSheet) = "Worksheet" Then
        If ActiveSheet.Parent.Name = ThisWorkbook.Name Then
            Set ws = ActiveSheet
            If BuiltByMacro(ws) Then wsSrc.Activate
        End If
    End If
    Err.Clear
End Sub

Private Sub DeleteOldSheets()
    ' Removes what the last run built, in a safe order: Excel can close itself when a sheet is deleted
    ' while pivot charts or slicers on another sheet still point at its pivot tables.
    Dim i As Long
    Dim sc As SlicerCache
    Dim ws As Worksheet
    Dim co As ChartObject
    Dim pt As PivotTable
    Application.DisplayAlerts = False
    On Error Resume Next
    LogStep "Delete old: slicers"
    ' 1) slicers (their caches hold links to every pivot table)
    For i = ThisWorkbook.SlicerCaches.Count To 1 Step -1
        Set sc = ThisWorkbook.SlicerCaches(i)
        If Left$(sc.Name, Len(SLC_PREFIX)) = SLC_PREFIX Then sc.Delete
    Next i
    Err.Clear
    LogStep "Delete old: charts and shapes"
    ' 2) charts and shapes on every built sheet (pivot charts and sparklines)
    For Each ws In ThisWorkbook.Worksheets
        If BuiltByMacro(ws) Then
            For i = ws.ChartObjects.Count To 1 Step -1
                ws.ChartObjects(i).Delete
            Next i
            For i = ws.Shapes.Count To 1 Step -1
                ws.Shapes(i).Delete
            Next i
        End If
    Next ws
    Err.Clear
    LogStep "Delete old: pivot tables"
    ' 3) pivot tables, cleared before their sheet goes
    For Each ws In ThisWorkbook.Worksheets
        If BuiltByMacro(ws) Then
            For i = ws.PivotTables.Count To 1 Step -1
                Set pt = ws.PivotTables(i)
                pt.TableRange2.Clear
            Next i
        End If
    Next ws
    Err.Clear
    On Error GoTo 0
    LogStep "Delete old: sheets"
    ' 4) the sheets themselves, the dashboard first
    Set ws = BuiltSheet("dash")
    If Not ws Is Nothing Then
        If ThisWorkbook.Worksheets.Count > 1 Then ws.Delete
    End If
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set ws = ThisWorkbook.Worksheets(i)
        If BuiltByMacro(ws) Then
            If ThisWorkbook.Worksheets.Count > 1 Then ws.Delete
        End If
    Next i
    LogStep "Delete old: done"
End Sub

Private Sub HideGrid(ByVal ws As Worksheet, ByVal hideHeadings As Boolean)
    On Error Resume Next
    With ThisWorkbook.Windows(1).SheetViews(ws.Name)
        .DisplayGridlines = False
        If hideHeadings Then .DisplayHeadings = False
    End With
End Sub

Private Function FontInstalled(ByVal fontName As String) As Boolean
    Dim cb As CommandBarComboBox
    Dim i As Long
    FontInstalled = False
    On Error Resume Next
    Set cb = Application.CommandBars.FindControl(msoControlComboBox, 1728)
    If cb Is Nothing Then
        FontInstalled = True
        Exit Function
    End If
    If cb.ListCount = 0 Then
        FontInstalled = True
        Exit Function
    End If
    For i = 1 To cb.ListCount
        If StrComp(cb.List(i), fontName, vbTextCompare) = 0 Then
            FontInstalled = True
            Exit Function
        End If
    Next i
End Function

Private Sub ResolveFonts()
    If FontInstalled(FONT_BOLD) Then
        gFontTitle = FONT_TITLE
        gFontBold = FONT_BOLD
        gFontMed = FONT_MED
        gFontFallback = False
    Else
        gFontTitle = FONT_FALLBACK
        gFontBold = FONT_FALLBACK
        gFontMed = FONT_FALLBACK
        gFontFallback = True
    End If
    ' condensed figures for the big numbers of the Flagship design (Windows 10 and later ship Bahnschrift)
    gFontNum = gFontBold
    If FontInstalled("Bahnschrift SemiBold SemiCondensed") Then
        gFontNum = "Bahnschrift SemiBold SemiCondensed"
    ElseIf FontInstalled("Bahnschrift") Then
        gFontNum = "Bahnschrift"
    End If
End Sub

Private Sub InitNames()
    gShClean = T("sh_clean")
    gShPivot = T("sh_pivot")
    gShDash = T("sh_dash")
    gShSum = T("sh_sum")
    gShDQ = T("sh_dq")
End Sub

Private Sub ReadStoredState()
    ' RefreshDashboard runs in a new session: recover language and theme from the dashboard sheet
    Dim a As String
    gAR = (TagValue(wsDash, "DashLang") = "AR")
    gRTL = gAR
    a = TagValue(wsDash, "DashActivity")
    If Len(a) = 0 Then a = "general"
    gAct = a
    ApplyTheme
    gFmtA = TagValue(wsDash, "FmtA"): gFmtB = TagValue(wsDash, "FmtB"): gFmtB2 = TagValue(wsDash, "FmtB2")
    gFmtC = TagValue(wsDash, "FmtC"): gFmtE = TagValue(wsDash, "FmtE")
    gB2Secondary = (TagValue(wsDash, "B2Sec") = "1")
    gHasC = (TagValue(wsDash, "HasC") = "1")
    gEByPeriod = (TagValue(wsDash, "EPer") = "1")
    gETwo = (TagValue(wsDash, "ETwo") = "1")
    gBTwo = (TagValue(wsDash, "BTwo") = "1")
    If Len(gFmtA) = 0 Then gFmtA = "#,##0"
    If Len(gFmtB) = 0 Then gFmtB = "#,##0"
    If Len(gFmtB2) = 0 Then gFmtB2 = "#,##0"
    If Len(gFmtC) = 0 Then gFmtC = "#,##0"
    If Len(gFmtE) = 0 Then gFmtE = "#,##0"
End Sub

Private Sub StoreState()
    With wsDash.CustomProperties
        .Add SRC_TAG, gSrcName
        .Add "DashLang", IIf(gAR, "AR", "EN")
        .Add "DashActivity", gAct
        .Add "FmtA", gFmtA
        .Add "FmtB", gFmtB
        .Add "FmtB2", gFmtB2
        .Add "FmtC", gFmtC
        .Add "FmtE", gFmtE
        .Add "B2Sec", IIf(gB2Secondary, "1", "0")
        .Add "HasC", IIf(gHasC, "1", "0")
        .Add "EPer", IIf(gEByPeriod, "1", "0")
        .Add "DStyle", gStyle
        .Add "DColors", gColors
        .Add "DAccent", gAccent
        ' v7: what the show buttons need in a later session
        .Add "TmIdx", CStr(TimeSlicerIndex())
        .Add "ETwo", IIf(gETwo, "1", "0")
        .Add "BTwo", IIf(gBTwo, "1", "0")
    End With
End Sub

Private Sub Finish(ByVal t0 As Double)
    Dim msg As String, cmpTxt As String
    Dim cz As Long
    wsDash.Range(wsDash.Cells(1, HC), wsDash.Cells(1, HC + HC_COUNT)).EntireColumn.Hidden = True
    wsDash.Range(wsDash.Cells(1, PRO_COL), wsDash.Cells(1, PC_LAST)).EntireColumn.Hidden = True
    wsDash.Move ThisWorkbook.Worksheets(1)
    Application.Calculate
    UpdateAlertColors
    FormatAllCharts
    DeleteTempSvgs
    SpeedOff
    ThisWorkbook.Activate
    wsDash.Activate
    If IsFlagship() Then
        ' fit the width of the canvas; the page scrolls down to the lower rows
        cz = 1
        Do While wsDash.Columns(cz).Left + wsDash.Columns(cz).Width < CANVAS_X + CANVAS_W + 4 And cz < 250
            cz = cz + 1
        Loop
        wsDash.Range(wsDash.Cells(1, 1), wsDash.Cells(36, cz)).Select
    Else
        wsDash.Range(wsDash.Cells(1, 1), wsDash.Cells(76, 85)).Select
    End If
    ActiveWindow.Zoom = True
    If ActiveWindow.Zoom > 100 Then ActiveWindow.Zoom = 85
    wsDash.Range("A1").Select
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    AnimateCharts
    Select Case gMode
        Case "Y": cmpTxt = "Every KPI compares the selected year with the same months of the year before. The Year slicer starts on " & gCurPer & "."
        Case "Q": cmpTxt = "The data covers one year, so every KPI compares the selected quarter with the quarter before. The Quarter slicer starts on " & gCurPer & "."
        Case "M": cmpTxt = "The data covers one quarter, so every KPI compares the selected month with the month before. The Month slicer starts on " & gCurPer & "."
        Case Else: cmpTxt = "No usable date column: KPIs show the share of the whole data and averages are compared with the overall average."
    End Select
    msg = "Dashboard built in " & Format$(Timer - t0, "0.0") & " seconds." & vbCrLf & vbCrLf & _
          "Data: sheet '" & gSrcName & "', header row " & gHdrRow & ", " & gRows & " rows x " & gSrcCols & " columns." & vbCrLf & _
          "Activity detected: " & gAct & IIf(gAR, " (Arabic, right to left)", "") & vbCrLf & _
          "Main measure: " & hM1 & IIf(Len(hM2) > 0, " | second: " & hM2, "") & IIf(Len(hBad) > 0, " | negative: " & hBad, "") & vbCrLf & _
          "Dimensions: " & hDim1 & IIf(Len(hDim2) > 0 And hDim2 <> hDim1, ", " & hDim2, "") & _
          IIf(Len(hDimD) > 0 And hDimD <> hDim1 And hDimD <> hDim2, ", " & hDimD, "") & _
          IIf(Len(hDimE) > 0 And hDimE <> hDim1, ", " & hDimE, "") & vbCrLf & vbCrLf & _
          "Sheets: " & wsClean.Name & ", " & wsPivot.Name & " (" & wsPivot.PivotTables.Count & " pivots), " & _
          wsDash.Name & ", " & wsSum.Name & ", " & wsDQ.Name & " (" & gChecks & " checks)." & vbCrLf & vbCrLf & _
          cmpTxt & vbCrLf & vbCrLf & _
          "Design: click the 'Change design' button (top right of the dashboard, or in the filter panel) to choose another style and colours." & vbCrLf & _
          IIf(gFontFallback, "Tip: install the free font Tajawal for the full design, then run BuildDashboard again.", "")
    If Not gQuiet Then MsgBox msg, vbInformation, gTitle
End Sub

' ==========================================================================
' STAGE 0 - FIND THE DATA, THE HEADER ROW AND THE LANGUAGE
' ==========================================================================
Private Function CellCount(ByVal ws As Worksheet) As Double
    On Error Resume Next
    CellCount = Application.WorksheetFunction.CountA(ws.UsedRange)
    If Err.Number <> 0 Then CellCount = 0
    Err.Clear
End Function

Private Sub FindSource()
    Dim ws As Worksheet, best As Worksheet
    Dim n As Double, bestN As Double, actN As Double
    If Len(SET_DATA_SHEET) > 0 Then
        If Not SheetExists(SET_DATA_SHEET) Then
            Err.Raise vbObjectError + 530, "FindSource", "Sheet """ & SET_DATA_SHEET & """ (SET_DATA_SHEET) was not found."
        End If
        Set wsSrc = ThisWorkbook.Worksheets(SET_DATA_SHEET)
    Else
        For Each ws In ThisWorkbook.Worksheets
            If Not BuiltByMacro(ws) And ws.PivotTables.Count = 0 Then
                n = CellCount(ws)
                If n > bestN Then
                    bestN = n
                    Set best = ws
                End If
            End If
        Next ws
        If best Is Nothing Then Err.Raise vbObjectError + 531, "FindSource", "No sheet with data was found in this workbook."
        Set wsSrc = best
        ' started from the dashboard (Design button, re-run): use the sheet it was built from
        Set ws = BuiltSheet("dash")
        If Not ws Is Nothing Then
            If SheetExists(TagValue(ws, SRC_TAG)) Then Set wsSrc = ThisWorkbook.Worksheets(TagValue(ws, SRC_TAG))
        End If
        If TypeName(ActiveSheet) = "Worksheet" Then
            If ActiveSheet.Parent.Name = ThisWorkbook.Name Then
                Set ws = ActiveSheet
                If Not BuiltByMacro(ws) And ws.PivotTables.Count = 0 Then
                    actN = CellCount(ws)
                    If actN >= 0.5 * bestN And actN >= 20 Then Set wsSrc = ws
                End If
            End If
        End If
    End If
    gSrcName = wsSrc.Name
    FindHeaderRow
End Sub

Private Function IsTextLabel(ByVal v As Variant) As Boolean
    Dim x As Double
    IsTextLabel = False
    If VarType(v) <> vbString Then Exit Function
    If Len(CleanText(CStr(v))) = 0 Then Exit Function
    If TextToNumber(CStr(v), x) Then Exit Function
    IsTextLabel = True
End Function

Private Sub FindHeaderRow()
    ' header row = first row (of the top 30) that is mostly text labels and has data below it
    Dim lo As ListObject, bestLo As ListObject
    Dim rngLast As Range
    Dim lastRow As Long, lastCol As Long, rTop As Long
    Dim blk As Variant, hdr As Variant

    gTblLastRow = 0
    For Each lo In wsSrc.ListObjects
        If bestLo Is Nothing Then
            Set bestLo = lo
        ElseIf lo.Range.Rows.Count * lo.Range.Columns.Count > bestLo.Range.Rows.Count * bestLo.Range.Columns.Count Then
            Set bestLo = lo
        End If
    Next lo
    If Not bestLo Is Nothing And SET_HEADER_ROW = 0 Then
        If bestLo.ShowHeaders Then
            If bestLo.DataBodyRange Is Nothing Then Err.Raise vbObjectError + 517, "FindHeaderRow", _
                "The table '" & bestLo.Name & "' has no data rows."
            gHdrRow = bestLo.HeaderRowRange.Row
            gFirstCol = bestLo.Range.Column
            gSrcCols = bestLo.Range.Columns.Count
            gTblLastRow = bestLo.DataBodyRange.Row + bestLo.DataBodyRange.Rows.Count - 1
            Exit Sub
        End If
    End If

    Set rngLast = wsSrc.Cells.Find("*", wsSrc.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    If rngLast Is Nothing Then Err.Raise vbObjectError + 514, "FindHeaderRow", "Sheet """ & gSrcName & """ is empty."
    lastRow = rngLast.Row
    Set rngLast = wsSrc.Cells.Find("*", wsSrc.Cells(1, 1), xlFormulas, xlPart, xlByColumns, xlPrevious)
    lastCol = rngLast.Column
    If lastCol < 2 Then lastCol = 2

    If SET_HEADER_ROW > 0 Then
        gHdrRow = SET_HEADER_ROW
    Else
        rTop = lastRow
        If rTop > 31 Then rTop = 31
        If rTop < 2 Then rTop = 2
        blk = wsSrc.Range(wsSrc.Cells(1, 1), wsSrc.Cells(rTop, lastCol)).Value
        gHdrRow = HeaderRowOf(blk, rTop, lastCol)
    End If
    If gHdrRow >= lastRow Then Err.Raise vbObjectError + 515, "FindHeaderRow", "No data rows below the header row " & gHdrRow & "."
    hdr = wsSrc.Range(wsSrc.Cells(gHdrRow, 1), wsSrc.Cells(gHdrRow + 1, lastCol)).Value
    HeaderSpan hdr, lastCol
    If gFirstCol = 0 Then Err.Raise vbObjectError + 516, "FindHeaderRow", "The header row " & gHdrRow & " is empty."
End Sub

Private Function HeaderRowOf(ByRef blk As Variant, ByVal rTop As Long, ByVal lastCol As Long) As Long
    Dim nE() As Long, nT() As Long
    Dim r As Long, c As Long, maxNE As Long
    Dim v As Variant
    ReDim nE(1 To rTop)
    ReDim nT(1 To rTop)
    For r = 1 To rTop
        For c = 1 To lastCol
            v = blk(r, c)
            If Not IsError(v) Then
                If Not IsEmpty(v) Then
                    If Len(CleanText(CStr(v))) > 0 Then nE(r) = nE(r) + 1
                    If IsTextLabel(v) Then nT(r) = nT(r) + 1
                End If
            End If
        Next c
        If nE(r) > maxNE Then maxNE = nE(r)
    Next r
    HeaderRowOf = 1
    For r = 1 To rTop - 1
        If nT(r) >= 2 And nT(r) >= 0.5 * maxNE And nE(r + 1) >= 0.5 * nE(r) Then
            HeaderRowOf = r
            Exit Function
        End If
    Next r
End Function

Private Sub HeaderSpan(ByRef hdr As Variant, ByVal lastCol As Long)
    ' columns of the table: from the first to the last non-empty header cell (row 1 of hdr)
    Dim c As Long
    Dim v As Variant
    gFirstCol = 0
    gSrcCols = 0
    For c = 1 To lastCol
        v = hdr(1, c)
        If Not IsError(v) Then
            If Len(CleanText(CStr(v))) > 0 Then
                If gFirstCol = 0 Then gFirstCol = c
                gSrcCols = c - gFirstCol + 1
            End If
        End If
    Next c
End Sub

Private Function IsArabicText(ByVal s As String) As Boolean
    Dim i As Long, ch As Long
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch >= &H600 And ch <= &H6FF Then
            IsArabicText = True
            Exit Function
        End If
    Next i
End Function

Private Sub DetectLanguage()
    Dim hdr As Variant
    hdr = wsSrc.Range(wsSrc.Cells(gHdrRow, gFirstCol), wsSrc.Cells(gHdrRow + 1, gFirstCol + gSrcCols)).Value
    DetectLanguageOf hdr
End Sub

Private Sub DetectLanguageOf(ByRef hdr As Variant)
    Dim c As Long, nA As Long, nAll As Long
    Dim v As Variant
    If UCase$(SET_LANGUAGE) = "AR" Then
        gAR = True
    ElseIf UCase$(SET_LANGUAGE) = "EN" Then
        gAR = False
    ElseIf NameText("UD_Lang") = "ar" Then
        gAR = True
    ElseIf NameText("UD_Lang") = "en" Then
        gAR = False
    Else
        For c = 1 To gSrcCols
            v = hdr(1, c)
            If Not IsError(v) Then
                If Len(CleanText(CStr(v))) > 0 Then
                    nAll = nAll + 1
                    If IsArabicText(CStr(v)) Then nA = nA + 1
                End If
            End If
        Next c
        gAR = (nAll > 0 And nA * 2 >= nAll)
    End If
    gRTL = gAR
End Sub

' ==========================================================================
' KEYWORDS (header words in English and Arabic; Arabic folded: hamza, ta marbuta, ya)
' ==========================================================================
Private Function NormKey(ByVal s As String) As String
    Dim t As String
    t = LCase$(CleanText(s))
    t = Replace(t, ChrW(&H623), ChrW(&H627))
    t = Replace(t, ChrW(&H625), ChrW(&H627))
    t = Replace(t, ChrW(&H622), ChrW(&H627))
    t = Replace(t, ChrW(&H629), ChrW(&H647))
    t = Replace(t, ChrW(&H649), ChrW(&H64A))
    t = Replace(t, "_", " ")
    t = Replace(t, "-", " ")
    NormKey = " " & t & " "
End Function

Private Function HasKw(ByVal normHeader As String, ByVal listName As String) As Boolean
    ' words that start with "^" must match a whole word (example ^id), others match anywhere
    Dim w As Variant, k As String
    HasKw = False
    For Each w In Split(KwList(listName), "|")
        k = CStr(w)
        If Len(k) > 0 Then
            If Left$(k, 1) = "^" Then
                If InStr(1, normHeader, " " & Mid$(k, 2) & " ", vbBinaryCompare) > 0 Then
                    HasKw = True
                    Exit Function
                End If
            ElseIf InStr(1, normHeader, k, vbBinaryCompare) > 0 Then
                HasKw = True
                Exit Function
            End If
        End If
    Next w
End Function

' ==========================================================================
' COLUMN PROFILE AND ROLES
' ==========================================================================
Private Function MonthOfValue(ByVal v As Variant) As Long
    ' 1..12 from 3, "3", "03 Mar", "Mar", "March", Arabic month names; 0 when not a month
    Dim t As String, x As Double
    MonthOfValue = 0
    If IsNumericValue(v) Then
        x = CDbl(v)
        If x = Int(x) And x >= 1 And x <= 12 Then MonthOfValue = CLng(x)
        Exit Function
    End If
    If VarType(v) <> vbString Then Exit Function
    t = NormalizeDigits(CleanText(CStr(v)))
    If Len(t) = 0 Then Exit Function
    If IsAllDigits(Left$(t, 2)) And Len(t) >= 2 Then
        If CLng(Left$(t, 2)) >= 1 And CLng(Left$(t, 2)) <= 12 Then
            If Len(t) = 2 Or ((Mid$(t, 3, 1) = " " Or Mid$(t, 3, 1) = "-") And MonthRestOk(Mid$(t, 4))) Then
                MonthOfValue = CLng(Left$(t, 2))
                Exit Function
            End If
        End If
    End If
    If IsAllDigits(t) Then
        If CLng(t) >= 1 And CLng(t) <= 12 Then MonthOfValue = CLng(t)
        Exit Function
    End If
    MonthOfValue = MonthFromText(t)
End Function

Private Sub ProfileColumns(ByRef arr As Variant, ByVal nRows As Long)
    ' type, blanks and distinct values of every source column (sampled for very large tables)
    Dim c As Long, k As Long, stepK As Long, nb As Long
    Dim nNum As Long, nDate As Long, nMon As Long, nInt As Long, nUnit As Long, nYearLike As Long
    Dim totLen As Double, x As Double, d As Date, mnV As Double, mxV As Double
    Dim nTxt As Long, nSym As Long
    Dim v As Variant
    Dim dict As Object
    Dim h As String
    ReDim gTyp(1 To gSrcCols)
    ReDim gNonBlank(1 To gSrcCols)
    ReDim gDistinct(1 To gSrcCols)
    ReDim gAvgType(1 To gSrcCols)
    ReDim gBadKw(1 To gSrcCols)
    stepK = 1
    If nRows > MAX_PROFILE_ROWS Then stepK = nRows \ MAX_PROFILE_ROWS + 1
    For c = 1 To gSrcCols
        nb = 0: nNum = 0: nDate = 0: nMon = 0: nInt = 0: nUnit = 0: nYearLike = 0: totLen = 0
        mnV = 1E+308: mxV = -1E+308: nTxt = 0: nSym = 0
        Set dict = CreateObject("Scripting.Dictionary")
        For k = 2 To nRows + 1 Step stepK
            v = arr(k, c)
            If Not IsEmpty(v) Then
                nb = nb + 1
                If VarType(v) = vbDate Then
                    If CDbl(v) >= 1 Then nDate = nDate + 1
                ElseIf IsNumericValue(v) Then
                    nNum = nNum + 1
                    x = CDbl(v)
                    If x < mnV Then mnV = x
                    If x > mxV Then mxV = x
                    If x = Int(x) Then nInt = nInt + 1
                    If x >= 0 And x <= 1 Then nUnit = nUnit + 1
                    If x = Int(x) And x >= 1900 And x <= 2100 Then nYearLike = nYearLike + 1
                ElseIf VarType(v) = vbString Then
                    totLen = totLen + Len(CStr(v))
                    nTxt = nTxt + 1
                    If IsSymbolOnly(CStr(v)) Then nSym = nSym + 1
                    If Not HasDigit(CStr(v)) Then
                        ' plain text: neither a number nor a date
                    ElseIf TextToNumber(CStr(v), x) Then
                        nNum = nNum + 1
                        If x = Int(x) Then nInt = nInt + 1
                        If x >= 0 And x <= 1 Then nUnit = nUnit + 1
                        If x = Int(x) And x >= 1900 And x <= 2100 Then nYearLike = nYearLike + 1
                    ElseIf Len(CStr(v)) >= 5 And Len(CStr(v)) <= 40 Then
                        If ParseTextDate(CStr(v), d) Then nDate = nDate + 1
                    End If
                End If
                If MonthOfValue(v) > 0 And VarType(v) = vbString Then nMon = nMon + 1
                If dict.Count <= MAX_PROFILE_ROWS Then
                    If VarType(v) = vbString Then
                        dict(LCase$(CStr(v))) = 1
                    Else
                        dict(CStr(v)) = 1
                    End If
                End If
            End If
        Next k
        gNonBlank(c) = nb * stepK
        gDistinct(c) = dict.Count
        ' sampled tables: a column that is (almost) unique in the sample is unique in the table
        If stepK > 1 And dict.Count >= 0.9 * nb Then gDistinct(c) = dict.Count * stepK
        h = NormKey(gHdr(c))
        gBadKw(c) = HasKw(h, "bad1") Or HasKw(h, "bad2") Or HasKw(h, "bad3")
        If nb = 0 Then
            gTyp(c) = T_EMPTY
        ElseIf nDate >= TYPE_SHARE * nb Then
            gTyp(c) = T_DATE
        ElseIf nNum >= TYPE_SHARE * nb And HasKw(h, "date") And nInt >= 0.9 * nNum And mnV >= 20000 And mxV <= 80000 And nNum > 0 Then
            ' dates kept as plain numbers (Excel serials such as 45682)
            gTyp(c) = T_DATE
        ElseIf nNum >= TYPE_SHARE * nb Then
            gTyp(c) = T_NUM
            If HasKw(h, "year") And nYearLike >= TYPE_SHARE * nb Then
                gTyp(c) = T_YEAR
            ElseIf HasKw(h, "daypart") And nInt = nNum And mnV >= 1 And mxV <= 53 Then
                gTyp(c) = T_PART
            ElseIf HasKw(h, "month") And nInt = nNum And dict.Count <= 12 Then
                gTyp(c) = T_MONTH
            ElseIf HasKw(h, "id") Then
                gTyp(c) = T_ID
            ElseIf nInt = nNum And dict.Count >= 0.98 * nb And nb > 20 And Not HasKw(h, "money") And Not HasKw(h, "qty") Then
                gTyp(c) = T_ID
            ElseIf HasKw(h, "avg") Or (nUnit = nNum And dict.Count > 2) Or InStr(h, "%") > 0 Then
                gAvgType(c) = True
            End If
        ElseIf nTxt > 0 And nSym >= TYPE_SHARE * nTxt Then
            gTyp(c) = T_TEXT
        ElseIf HasKw(h, "notes") Then
            gTyp(c) = T_TEXT
        ElseIf nMon >= TYPE_SHARE * nb And (HasKw(h, "month") Or dict.Count <= 12) Then
            gTyp(c) = T_MONTH
        ElseIf HasKw(h, "id") And dict.Count > 0.2 * nb Then
            gTyp(c) = T_ID
        ElseIf totLen / nb > 60 Then
            gTyp(c) = T_TEXT
        ElseIf dict.Count <= MAX_DIM_ITEMS Then
            gTyp(c) = T_CAT
        ElseIf dict.Count >= 0.9 * nb And HasKw(h, "id") Then
            gTyp(c) = T_ID
        Else
            gTyp(c) = T_NAME
        End If
    Next c
End Sub

Private Function IsSymbolOnly(ByVal s As String) As Boolean
    ' True when the text has no letter and no digit (emoji, icons, punctuation)
    Dim i As Long, ch As Long
    IsSymbolOnly = False
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If ch < 0 Then ch = ch + 65536
        If (ch >= 48 And ch <= 57) Or (ch >= 65 And ch <= 90) Or (ch >= 97 And ch <= 122) Then Exit Function
        If (ch >= &HC0 And ch <= &H24F) Or (ch >= &H370 And ch <= &H52F) Then Exit Function
        If (ch >= &H600 And ch <= &H6FF) Or (ch >= &H750 And ch <= &H77F) Or (ch >= &HFB50 And ch <= &HFEFC) Then Exit Function
        If (ch >= &H4E00 And ch <= &H9FFF) Then Exit Function
    Next i
    IsSymbolOnly = True
End Function

Private Function HasDigit(ByVal s As String) As Boolean
    ' Latin, Arabic-Indic or Persian digit anywhere in the text
    Dim i As Long, ch As Long
    If s Like "*#*" Then
        HasDigit = True
        Exit Function
    End If
    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))
        If (ch >= &H660 And ch <= &H669) Or (ch >= &H6F0 And ch <= &H6F9) Then
            HasDigit = True
            Exit Function
        End If
    Next i
End Function

Private Function DimScore(ByVal c As Long) As Double
    Dim h As String, s As Double, n As Long
    h = NormKey(gHdr(c))
    n = gDistinct(c)
    s = 0
    If HasKw(h, "dimgeo") Then s = s + 3.2
    If HasKw(h, "dimorg") Then s = s + 3
    If HasKw(h, "dimcat") Then s = s + 2.5
    If HasKw(h, "dimpeople") Then s = s + 1.5
    If n >= 3 And n <= 15 Then
        s = s + 2
    ElseIf n >= 16 And n <= 30 Then
        s = s + 1
    ElseIf n = 2 Then
        s = s + 0.3
    Else
        s = s - 1
    End If
    If gNonBlank(c) < 0.8 * gSrcRows Then s = s - 2
    DimScore = s
End Function

Private Function MeasureScore(ByVal c As Long, ByRef arr As Variant, ByVal nRows As Long) As Double
    Dim h As String, s As Double
    h = NormKey(gHdr(c))
    s = 0
    If HasKw(h, "main") Then s = s + 4
    If HasKw(h, "money") Then s = s + 2
    If HasKw(h, "qty") Then s = s + 1
    If HasKw(h, "bad1") Or HasKw(h, "bad2") Or HasKw(h, "bad3") Then s = s - 4
    If HasKw(h, "profit") Then s = s + 0.5
    If HasKw(h, "target") Then s = s - 3
    If HasKw(h, "main_" & gAct) Then s = s + 3
    MeasureScore = s
End Function

Private Function DateScore(ByVal c As Long) As Double
    Dim h As String, s As Double
    h = NormKey(gHdr(c))
    s = 1
    If HasKw(h, "datemain") Then s = s + 2
    If HasKw(h, "dateend") Then s = s - 3
    If HasKw(h, "birth") Then s = s - 6
    s = s + gNonBlank(c) / (gSrcRows + 1)
    DateScore = s
End Function

Private Sub ChooseRoles(ByRef arr As Variant, ByVal nRows As Long)
    Dim c As Long
    Dim s As Double, bs As Double
    Dim used() As Boolean
    ReDim used(1 To gSrcCols)
    colDate = 0: colYearSrc = 0: colMonthSrc = 0: colId = 0
    colM1 = 0: colM2 = 0: colM3 = 0: colBad = 0: colA1 = 0
    colDim1 = 0: colDim2 = 0: colDimD = 0: colDimE = 0

    ' main date
    bs = -100
    For c = 1 To gSrcCols
        If gTyp(c) = T_DATE Then
            s = DateScore(c)
            If Len(SET_DATE_COLUMN) > 0 Then
                If StrComp(gHdr(c), SET_DATE_COLUMN, vbTextCompare) = 0 Then s = 1000
            End If
            If s > bs Then bs = s: colDate = c
        ElseIf gTyp(c) = T_YEAR And colYearSrc = 0 Then
            colYearSrc = c
        ElseIf gTyp(c) = T_MONTH And colMonthSrc = 0 Then
            colMonthSrc = c
        ElseIf gTyp(c) = T_ID And colId = 0 Then
            colId = c
        End If
    Next c
    If colDate > 0 Then
        If DateScore(colDate) < -2 Then colDate = 0
    End If

    ' measures: additive numbers (sum) and average-type numbers; a target / budget is never the main measure
    bs = -100
    For c = 1 To gSrcCols
        If gTyp(c) = T_NUM And Not gAvgType(c) Then
            s = MeasureScore(c, arr, nRows)
            If HasKw(NormKey(gHdr(c)), "target") Then s = s - 50
            If Len(SET_MAIN_MEASURE) > 0 Then
                If StrComp(gHdr(c), SET_MAIN_MEASURE, vbTextCompare) = 0 Then s = 1000
            End If
            If s > bs Then bs = s: colM1 = c
        End If
    Next c
    If colM1 > 0 Then used(colM1) = True
    ' negative measure: returns / defects first, then discounts, then costs
    bs = 0
    For c = 1 To gSrcCols
        If gTyp(c) = T_NUM And Not gAvgType(c) And Not used(c) And gBadKw(c) Then
            s = 1
            If HasKw(NormKey(gHdr(c)), "bad2") Then s = 2
            If HasKw(NormKey(gHdr(c)), "bad1") Then s = 3
            If s > bs Then bs = s: colBad = c
        End If
    Next c
    If colBad > 0 Then used(colBad) = True
    ' second and third measures (prefer a quantity when the main one is money, and the reverse)
    bs = -100
    For c = 1 To gSrcCols
        If gTyp(c) = T_NUM And Not gAvgType(c) And Not used(c) Then
            s = MeasureScore(c, arr, nRows)
            If colM1 > 0 Then
                If HasKw(NormKey(gHdr(colM1)), "money") And HasKw(NormKey(gHdr(c)), "qty") Then s = s + 1.5
                If HasKw(NormKey(gHdr(c)), "profit") Then s = s + 1
                If HasKw(NormKey(gHdr(c)), "target") Then s = s + 6
            End If
            If s > bs Then bs = s: colM2 = c
        End If
    Next c
    If colM2 > 0 Then used(colM2) = True
    For c = 1 To gSrcCols
        If gTyp(c) = T_NUM And Not gAvgType(c) And Not used(c) And colM3 = 0 Then
            colM3 = c
            used(c) = True
        End If
    Next c
    For c = 1 To gSrcCols
        If gTyp(c) = T_NUM And gAvgType(c) And colA1 = 0 Then colA1 = c
    Next c
    gM1Bad = False
    If colM1 > 0 Then gM1Bad = gBadKw(colM1)

    ' dimensions
    bs = -100
    For c = 1 To gSrcCols
        If gTyp(c) = T_CAT And gDistinct(c) >= 2 Then
            s = DimScore(c)
            If gDistinct(c) >= 3 Then s = s + 0.5
            If s > bs Then bs = s: colDim1 = c
        End If
    Next c
    bs = -100
    For c = 1 To gSrcCols
        If gTyp(c) = T_CAT And gDistinct(c) >= 2 And c <> colDim1 Then
            s = DimScore(c)
            If s > bs Then bs = s: colDim2 = c
        End If
    Next c
    ' doughnut: fewest items (2..8), not the ranking dimension
    bs = 1000
    For c = 1 To gSrcCols
        If gTyp(c) = T_CAT And gDistinct(c) >= 2 And gDistinct(c) <= 8 And c <> colDim1 Then
            s = gDistinct(c) - DimScore(c) / 10
            If c = colDim2 Then s = s + 0.5
            If s < bs Then bs = s: colDimD = c
        End If
    Next c
    If colDimD = 0 Then colDimD = colDim2
    If colDimD = 0 Then colDimD = colDim1
    ' items (top / bottom lists): the most detailed text column that is not an ID
    bs = -100
    For c = 1 To gSrcCols
        If (gTyp(c) = T_CAT Or gTyp(c) = T_NAME) And gDistinct(c) >= 5 And c <> colDim1 Then
            If colM1 > 0 Or gDistinct(c) <= 0.5 * gSrcRows Then
                s = gDistinct(c) / 1000
                If HasKw(NormKey(gHdr(c)), "item") Then s = s + 3
                If gTyp(c) = T_NAME Then s = s + 1
                If s > bs Then bs = s: colDimE = c
            End If
        End If
    Next c
    If colDimE = 0 Then colDimE = colDim2
    If colDimE = 0 Then colDimE = colDim1
    If colDim2 = 0 Then colDim2 = colDimE
    If colDim1 = 0 Then
        ' no category column: rank the most detailed text column (top 10) instead
        For c = 1 To gSrcCols
            If gTyp(c) = T_NAME And colDim1 = 0 Then colDim1 = c
        Next c
    End If
End Sub

Private Function BadValueOf(ByVal c As Long, ByRef arr As Variant, ByVal nRows As Long) As String
    ' a category value that means a negative event (Attrition, Returned, Cancelled ...)
    Dim k As Long, best As String, bestN As Long
    Dim d As Object
    Dim key As Variant
    Set d = CreateObject("Scripting.Dictionary")
    For k = 2 To nRows + 1
        If VarType(arr(k, c)) = vbString Then d(CStr(arr(k, c))) = d(CStr(arr(k, c))) + 1
    Next k
    bestN = 0
    For Each key In d.Keys
        If HasKw(NormKey(CStr(key)), "badvalue") Then
            If d(key) > bestN And d(key) < nRows Then
                bestN = d(key)
                best = CStr(key)
            End If
        End If
    Next key
    BadValueOf = best
End Function

Private Sub DetectActivity()
    Dim acts As Variant, a As Variant
    Dim c As Long, sc As Double, bestS As Double
    Dim h As String
    gAct = LCase$(Trim$(SET_ACTIVITY))
    Select Case gAct
        Case "sales", "inventory", "hr", "finance", "projects", "production", "education", "healthcare", _
             "marketing", "logistics", "service", "realestate", "general"
        Case Else: gAct = ""
    End Select
    If Len(gAct) > 0 Then
        ' fixed by the setting
    Else
        acts = Array("sales", "inventory", "hr", "finance", "projects", "production", "education", "healthcare", _
                     "marketing", "logistics", "service", "realestate")
        gAct = "general"
        bestS = 0
        For Each a In acts
            sc = 0
            For c = 1 To gSrcCols
                h = NormKey(gHdr(c))
                If HasKw(h, "act_" & CStr(a)) Then sc = sc + 1
                If HasKw(h, "strong_" & CStr(a)) Then sc = sc + 2
            Next c
            If sc > bestS Then
                bestS = sc
                gAct = CStr(a)
            End If
        Next a
    End If
    If Len(SET_TITLE) > 0 Then
        gTitle = SET_TITLE
    Else
        gTitle = T("title_" & gAct)
    End If
    gBrand1 = T("brand_" & gAct)
    gBrand2 = T("brand2")
    gNoun = T("noun_" & gAct)
    gNounS = T("nouns_" & gAct)
End Sub

' ==========================================================================
' STAGE 1 - CLEAN DATA
' ==========================================================================
Private Sub ResetCounters()
    gBlankRows = 0: gTrimmed = 0: gCaseFixed = 0: gTextNum = 0
    gBadNum = 0: gTextDate = 0: gBadDate = 0: gDupIds = 0
    gDupRows = 0: gNegValues = 0: gOutliers = 0: gPartialMonth = 0
    gBlankKey = 0: gHierConf = 0: gRenamedHdr = 0: gChecks = 0
    gHierText = "": gBadDateList = "": gNumCols = ""
End Sub

Private Function UniqueName(ByVal baseName As String, ByRef heads() As String, ByVal n As Long) As String
    Dim i As Long, t As String, k As Long, clash As Boolean
    t = baseName
    k = 1
    Do
        clash = False
        For i = 1 To n
            If StrComp(heads(i), t, vbTextCompare) = 0 Then
                clash = True
                Exit For
            End If
        Next i
        If Not clash Then Exit Do
        k = k + 1
        t = baseName & " " & k
    Loop
    UniqueName = t
End Function

Private Function AddHelper(ByRef heads() As String, ByRef n As Long, ByVal baseName As String) As Long
    n = n + 1
    ReDim Preserve heads(1 To n)
    heads(n) = UniqueName(baseName, heads, n - 1)
    AddHelper = n
End Function

Private Sub CleanData()
    Dim lastRow As Long, lastCol As Long
    Dim rngLast As Range
    Dim src As Variant
    ResetCounters
    lastCol = gFirstCol + gSrcCols - 1
    Set rngLast = wsSrc.Cells.Find("*", wsSrc.Cells(1, 1), xlFormulas, xlPart, xlByRows, xlPrevious)
    lastRow = rngLast.Row
    If gTblLastRow > gHdrRow Then lastRow = gTblLastRow
    If lastRow <= gHdrRow Then Err.Raise vbObjectError + 518, "CleanData", "No data rows below the header row " & gHdrRow & "."
    src = wsSrc.Range(wsSrc.Cells(gHdrRow, gFirstCol), wsSrc.Cells(lastRow, lastCol)).Value
    gSrcRows = lastRow - gHdrRow
    CleanArray src
    WriteCleanSheet
End Sub

Private Sub CleanArray(ByRef src As Variant)
    ' everything that studies and cleans the data works on arrays only (no sheet access)
    Dim outArr As Variant
    Dim keep() As Boolean, flags() As Boolean
    Dim heads() As String
    Dim r As Long, c As Long, k As Long, i As Long, nKeep As Long, nOut As Long
    Dim v As Variant, s As String, s2 As String, key As Variant
    Dim yrs() As Long, mns() As Long, dys() As Long
    Dim dictCase As Object, dictMixed As Object, dictIds As Object, dictRows As Object
    Dim dictY As Object, dictQ As Object, dictM As Object, dictYM As Object, dictYQ As Object, dictDay As Object
    Dim isBlankRow As Boolean, hasPeriod As Boolean
    Dim badCol As Long, badVal As String
    Dim x As Double, q1 As Double, q3 As Double
    Dim amt() As Double, nAmt As Long
    Dim kids As Variant, pars As Variant
    Dim cnt As Long

    ' --- headers: clean, unique, no quotes (pivot field names) ---
    ReDim heads(1 To gSrcCols)
    For c = 1 To gSrcCols
        If IsError(src(1, c)) Then s = "" Else s = CleanText(CStr(src(1, c)))
        s2 = Replace(Replace(Replace(s, "'", ""), "[", "("), "]", ")")
        If Left$(s2, 1) = "=" Then s2 = Mid$(s2, 2)
        If Len(s2) = 0 Then s2 = T("col") & " " & c
        If s2 <> s Then gRenamedHdr = gRenamedHdr + 1
        s = UniqueName(s2, heads, c - 1)
        If s <> s2 Then gRenamedHdr = gRenamedHdr + 1
        heads(c) = s
    Next c
    ReDim gHdr(1 To gSrcCols)
    For c = 1 To gSrcCols
        gHdr(c) = heads(c)
    Next c
    DetectActivity

    ' --- fully blank rows (also inside the block) ---
    ReDim keep(2 To UBound(src, 1))
    nKeep = 0
    For r = 2 To UBound(src, 1)
        isBlankRow = True
        For c = 1 To gSrcCols
            If IsError(src(r, c)) Then
                isBlankRow = False
                Exit For
            ElseIf Len(CleanText(CStr(src(r, c)))) > 0 Then
                isBlankRow = False
                Exit For
            End If
        Next c
        keep(r) = Not isBlankRow
        If keep(r) Then nKeep = nKeep + 1 Else gBlankRows = gBlankRows + 1
    Next r
    If nKeep = 0 Then Err.Raise vbObjectError + 516, "CleanData", "All data rows are blank."

    ' --- copy kept rows: errors to blank, text trimmed ---
    ReDim outArr(1 To nKeep + 1, 1 To gSrcCols)
    k = 1
    For r = 2 To UBound(src, 1)
        If keep(r) Then
            k = k + 1
            For c = 1 To gSrcCols
                v = src(r, c)
                If IsError(v) Then v = Empty
                If VarType(v) = vbString Then
                    s = CStr(v)
                    s2 = CleanText(s)
                    If s2 <> s Then gTrimmed = gTrimmed + 1
                    If Left$(s2, 1) = "=" Then s2 = "'" & s2
                    If Len(s2) = 0 Then v = Empty Else v = s2
                ElseIf VarType(v) = vbBoolean Then
                    v = CStr(v)
                End If
                outArr(k, c) = v
            Next c
        End If
    Next r
    Erase keep
    src = Empty

    ' --- study the columns, then convert numbers and dates ---
    gDateOrder = DetectDateOrderAll(outArr, nKeep)
    ProfileColumns outArr, nKeep
    ChooseRoles outArr, nKeep
    For c = 1 To gSrcCols
        Select Case gTyp(c)
            Case T_NUM, T_YEAR
                gNumCols = gNumCols & "|" & c & "|"
                For k = 2 To nKeep + 1
                    If VarType(outArr(k, c)) = vbString Then outArr(k, c) = ToNumberValue(outArr(k, c))
                Next k
            Case T_DATE
                For k = 2 To nKeep + 1
                    If Not IsEmpty(outArr(k, c)) Then outArr(k, c) = ToDateValue(outArr(k, c), heads(c), k + gHdrRow - 1)
                Next k
        End Select
    Next c

    ' --- unify case where text values differ only by upper / lower case ---
    For c = 1 To gSrcCols
        If gTyp(c) = T_CAT Or gTyp(c) = T_NAME Then
            Set dictCase = CreateObject("Scripting.Dictionary")
            Set dictMixed = CreateObject("Scripting.Dictionary")
            For k = 2 To nKeep + 1
                If VarType(outArr(k, c)) = vbString Then
                    key = LCase$(CStr(outArr(k, c)))
                    If dictCase.Exists(key) Then
                        If CStr(dictCase(key)) <> CStr(outArr(k, c)) Then dictMixed(key) = True
                    Else
                        dictCase.Add key, CStr(outArr(k, c))
                    End If
                End If
            Next k
            If dictMixed.Count > 0 Then
                For k = 2 To nKeep + 1
                    If VarType(outArr(k, c)) = vbString Then
                        key = LCase$(CStr(outArr(k, c)))
                        If dictMixed.Exists(key) Then
                            s = StrConv(CStr(outArr(k, c)), vbProperCase)
                            If s <> CStr(outArr(k, c)) Then
                                outArr(k, c) = s
                                gCaseFixed = gCaseFixed + 1
                            End If
                        End If
                    End If
                Next k
            End If
        End If
    Next c

    ' --- negative event hidden in a category (Attrition, Returned, Out of stock ...) ---
    badCol = 0: badVal = ""
    If colBad = 0 Then
        For c = 1 To gSrcCols
            If gTyp(c) = T_CAT And gDistinct(c) >= 2 And gDistinct(c) <= 8 And Len(badVal) = 0 Then
                s = BadValueOf(c, outArr, nKeep)
                If Len(s) > 0 Then
                    badCol = c
                    badVal = s
                End If
            End If
        Next c
    End If

    ' --- period of every row ---
    ReDim yrs(2 To nKeep + 1)
    ReDim mns(2 To nKeep + 1)
    ReDim dys(2 To nKeep + 1)
    Set dictY = CreateObject("Scripting.Dictionary")
    Set dictQ = CreateObject("Scripting.Dictionary")
    Set dictM = CreateObject("Scripting.Dictionary")
    Set dictYM = CreateObject("Scripting.Dictionary")
    Set dictYQ = CreateObject("Scripting.Dictionary")
    Set dictDay = CreateObject("Scripting.Dictionary")
    gMinDate = 0: gMaxDate = 0
    For k = 2 To nKeep + 1
        If colDate > 0 Then
            If VarType(outArr(k, colDate)) = vbDate Then
                yrs(k) = Year(outArr(k, colDate))
                mns(k) = Month(outArr(k, colDate))
                dys(k) = Day(outArr(k, colDate))
                If gMinDate = 0 Or outArr(k, colDate) < gMinDate Then gMinDate = outArr(k, colDate)
                If outArr(k, colDate) > gMaxDate Then gMaxDate = outArr(k, colDate)
            End If
        End If
        If yrs(k) = 0 And colYearSrc > 0 Then
            If IsNumericValue(outArr(k, colYearSrc)) Then
                x = CDbl(outArr(k, colYearSrc))
                If x >= 1900 And x <= 2100 Then yrs(k) = CLng(x)
            End If
        End If
        If mns(k) = 0 And colMonthSrc > 0 Then mns(k) = MonthOfValue(outArr(k, colMonthSrc))
        If yrs(k) > 0 Then
            dictY(CStr(yrs(k))) = 1
            If mns(k) > 0 Then
                dictQ("Q" & ((mns(k) - 1) \ 3 + 1)) = 1
                dictM(Format$(mns(k), "00")) = 1
                dictYM(yrs(k) & Format$(mns(k), "00")) = 1
                dictYQ(yrs(k) & "Q" & ((mns(k) - 1) \ 3 + 1)) = 1
            End If
            If dys(k) > 0 Then dictDay(CStr(DateSerial(yrs(k), mns(k), dys(k)))) = 1
        End If
    Next k
    hasPeriod = (dictY.Count > 0)
    If gMaxDate = 0 And hasPeriod Then
        gMinDate = DateSerial(CLng(MinKey(dictY)), 1, 1)
        gMaxDate = DateSerial(CLng(MaxKey(dictY)), 12, 31)
    End If
    If dictY.Count >= 2 Then
        gMode = "Y": gSubMax = 12
    ElseIf dictY.Count = 1 And dictQ.Count >= 2 Then
        gMode = "Q": gSubMax = 3
    ElseIf dictY.Count = 1 And dictM.Count >= 2 Then
        gMode = "M": gSubMax = 31
    Else
        gMode = "N": gSubMax = 1
    End If

    ' --- output columns: source + helpers ---
    nOut = gSrcCols
    colYear = 0: colMonthNo = 0: colMLabel = 0: colQtr = 0: colYM = 0: colYQ = 0: colSub = 0
    colDayLbl = 0: colRecords = 0: colA1n = 0: colBand = 0
    If hasPeriod Then
        colYear = AddHelper(heads, nOut, T("h_year"))
        colMonthNo = AddHelper(heads, nOut, T("h_monthno"))
        colMLabel = AddHelper(heads, nOut, T("h_month"))
        colQtr = AddHelper(heads, nOut, T("h_qtr"))
        colYM = AddHelper(heads, nOut, T("h_ym"))
        colYQ = AddHelper(heads, nOut, T("h_yq"))
        colSub = AddHelper(heads, nOut, T("h_sub"))
        If dictDay.Count > 0 Then colDayLbl = AddHelper(heads, nOut, T("h_day"))
    End If
    colRecords = AddHelper(heads, nOut, gNoun)
    If badCol > 0 Then colBad = AddHelper(heads, nOut, Replace(Replace(Replace(badVal, "'", ""), "[", "("), "]", ")"))
    If colA1 > 0 Then colA1n = AddHelper(heads, nOut, gHdr(colA1) & " " & T("h_n"))
    If colDim1 = 0 Then colBand = AddHelper(heads, nOut, T("h_band"))
    If colM1 = 0 Then
        colM1 = colRecords
        gM1IsRecords = True
    Else
        gM1IsRecords = False
    End If

    ReDim Preserve outArr(1 To nKeep + 1, 1 To nOut)
    For c = 1 To nOut
        outArr(1, c) = heads(c)
    Next c

    ' --- helper values and quality checks ---
    Set dictIds = CreateObject("Scripting.Dictionary")
    Set dictRows = CreateObject("Scripting.Dictionary")
    ReDim amt(1 To nKeep)
    nAmt = 0
    For k = 2 To nKeep + 1
        If hasPeriod And yrs(k) > 0 Then
            outArr(k, colYear) = CStr(yrs(k))
            If mns(k) > 0 Then
                outArr(k, colMonthNo) = mns(k)
                outArr(k, colMLabel) = MonthLabel(mns(k))
                outArr(k, colQtr) = "Q" & ((mns(k) - 1) \ 3 + 1)
                outArr(k, colYM) = yrs(k) & "-" & Format$(mns(k), "00")
                outArr(k, colYQ) = yrs(k) & "-Q" & ((mns(k) - 1) \ 3 + 1)
            End If
            Select Case gMode
                Case "Y": If mns(k) > 0 Then outArr(k, colSub) = mns(k) Else outArr(k, colSub) = 1
                Case "Q": If mns(k) > 0 Then outArr(k, colSub) = (mns(k) - 1) Mod 3 + 1
                Case "M": If dys(k) > 0 Then outArr(k, colSub) = dys(k) Else outArr(k, colSub) = 1
                Case Else: outArr(k, colSub) = 1
            End Select
            If colDayLbl > 0 And dys(k) > 0 Then outArr(k, colDayLbl) = yrs(k) & "-" & Format$(mns(k), "00") & "-" & Format$(dys(k), "00")
        End If
        outArr(k, colRecords) = 1
        If badCol > 0 Then
            If CStr(outArr(k, badCol)) = badVal Then outArr(k, colBad) = 1 Else outArr(k, colBad) = 0
        End If
        If colA1n > 0 Then
            If IsNumericValue(outArr(k, colA1)) Then outArr(k, colA1n) = 1 Else outArr(k, colA1n) = 0
        End If
        If Not gM1IsRecords Then
            If IsNumericValue(outArr(k, colM1)) Then
                x = CDbl(outArr(k, colM1))
                If x < 0 Then gNegValues = gNegValues + 1
                nAmt = nAmt + 1
                amt(nAmt) = x
            End If
        End If
        If colId > 0 Then
            If gDistinct(colId) >= 0.9 * nKeep Then
                key = CStr(outArr(k, colId))
                If Len(key) > 0 Then
                    If dictIds.Exists(key) Then gDupIds = gDupIds + 1 Else dictIds.Add key, 1
                End If
            End If
        End If
        s = ""
        For c = 1 To gSrcCols
            s = s & Chr(1) & CStr(outArr(k, c))
        Next c
        If dictRows.Exists(s) Then gDupRows = gDupRows + 1 Else dictRows.Add s, 1
        If IsEmpty(outArr(k, colM1)) Then
            gBlankKey = gBlankKey + 1
        ElseIf colDim1 > 0 Then
            If IsEmpty(outArr(k, colDim1)) Then gBlankKey = gBlankKey + 1
        End If
    Next k
    Set dictRows = Nothing

    ' outliers of the main measure: above Q3 + 3 x IQR
    If nAmt >= 8 Then
        ReDim Preserve amt(1 To nAmt)
        q1 = Application.WorksheetFunction.Quartile(amt, 1)
        q3 = Application.WorksheetFunction.Quartile(amt, 3)
        If q3 > q1 Then
            For i = 1 To nAmt
                If amt(i) > q3 + 3 * (q3 - q1) Then gOutliers = gOutliers + 1
            Next i
        End If
    End If

    ' value bands of the main measure when there is no category to rank
    If colBand > 0 Then FillBands outArr, nKeep

    ' hierarchy checks between dimensions (a child value should sit under one parent)
    kids = Array(colDimE, colDimE, colDim1, colDim2, colDimE)
    pars = Array(colDim1, colDim2, colDim2, colDim1, colDimD)
    For i = 0 To 4
        If kids(i) > 0 And pars(i) > 0 And kids(i) <> pars(i) Then
            If gDistinct(kids(i)) > gDistinct(pars(i)) And gDistinct(pars(i)) >= 2 Then
                If InStr(gHierText, "|" & kids(i) & ">" & pars(i) & "|") = 0 Then
                    ReDim flags(2 To nKeep + 1)
                    cnt = HierarchyConflicts(outArr, nKeep, CLng(kids(i)), CLng(pars(i)), flags)
                    If cnt > 0 And cnt <= 0.1 * nKeep Then
                        gHierConf = gHierConf + cnt
                        gHierText = gHierText & "|" & kids(i) & ">" & pars(i) & "|" & cnt & "|"
                    End If
                End If
            End If
        End If
    Next i

    If colDate > 0 And gMaxDate > 0 Then
        If Day(gMaxDate + 1) <> 1 Then gPartialMonth = 1
    End If

    ' --- period labels and comparison periods ---
    gPerCount = 0
    Select Case gMode
        Case "Y"
            FillPeriodList dictY, False
        Case "Q"
            FillPeriodList dictQ, False
        Case "M"
            FillPeriodList dictM, True
    End Select
    If gPerCount >= 2 Then
        gCurPer = gPerLabels(gPerCount)
        gPrevPer = gPerLabels(gPerCount - 1)
    ElseIf gPerCount = 1 Then
        gCurPer = gPerLabels(1)
        gPrevPer = ""
    End If
    ' a newest year with one or two months gives a near-empty first view: start on the year before
    ' (the newest year stays one click away in the Year slicer)
    If gMode = "Y" And gPerCount >= 3 Then
        If CountSubs(outArr, nKeep, gPerLabels(gPerCount)) < 3 And CountSubs(outArr, nKeep, gPerLabels(gPerCount - 1)) >= 6 Then
            gCurPer = gPerLabels(gPerCount - 1)
            gPrevPer = gPerLabels(gPerCount - 2)
        End If
    End If
    gLastSub = 0
    For k = 2 To nKeep + 1
        If gMode <> "N" Then
            If PeriodOfRow(outArr, k) = gCurPer And IsNumericValue(outArr(k, colSub)) Then
                If outArr(k, colSub) > gLastSub Then gLastSub = outArr(k, colSub)
            End If
        End If
    Next k
    If gLastSub = 0 Then gLastSub = gSubMax

    ' --- names used by pivots and formulas ---
    hM1 = heads(colM1)
    hRecords = heads(colRecords)
    hM2 = "": hM3 = "": hBad = "": hA1 = "": hA1n = "": hId = ""
    If colM2 > 0 Then hM2 = heads(colM2)
    If colM3 > 0 Then hM3 = heads(colM3)
    If colBad > 0 Then hBad = heads(colBad)
    If colA1 > 0 Then hA1 = heads(colA1): hA1n = heads(colA1n)
    If colId > 0 Then hId = heads(colId)
    If colDim1 = 0 Then colDim1 = colBand
    If colDim2 = 0 Then colDim2 = colDim1
    If colDimD = 0 Then colDimD = colDim2
    If colDimE = 0 Then colDimE = colDim1
    hDim1 = heads(colDim1): hDim2 = heads(colDim2): hDimD = heads(colDimD): hDimE = heads(colDimE)
    If hasPeriod Then
        hYear = heads(colYear): hMonthNo = heads(colMonthNo): hMLabel = heads(colMLabel): hQtr = heads(colQtr)
        hYM = heads(colYM): hYQ = heads(colYQ): hSub = heads(colSub)
        If colDayLbl > 0 Then hDayLbl = heads(colDayLbl)
    End If
    Select Case gMode
        Case "Y": gPerField = hYear
        Case "Q": gPerField = hQtr
        Case "M": gPerField = hMLabel
        Case Else: gPerField = ""
    End Select
    gTrendField = ""
    If hasPeriod Then
        If dictYM.Count >= 2 And dictYM.Count <= 36 Then
            gTrendField = hYM
        ElseIf dictYQ.Count >= 2 And dictYQ.Count <= 36 Then
            gTrendField = hYQ
        ElseIf dictY.Count >= 2 Then
            gTrendField = hYear
        ElseIf colDayLbl > 0 And dictDay.Count >= 2 And dictDay.Count <= 92 Then
            gTrendField = hDayLbl
        End If
    End If

    gData = outArr
    gRows = nKeep
    gCols = nOut
End Sub

Private Sub WriteCleanSheet()
    Dim c As Long
    Set wsClean = CreateSheet(gShClean, "clean")
    wsClean.Cells.Font.Name = gFontMed
    wsClean.Cells.Font.Size = 10
    wsClean.Rows(1).RowHeight = 30
    wsClean.Cells(2, 1).Value = T("clean_note") & " '" & gSrcName & "'"
    With wsClean.Cells(CLEAN_TOP, 1).Resize(gRows + 1, gCols)
        For c = 1 To gCols
            If c > gSrcCols And c <> colRecords And c <> colBad And c <> colA1n And c <> colMonthNo And c <> colSub Then
                .Columns(c).NumberFormat = "@"
            ElseIf c <= gSrcCols Then
                If gTyp(c) = T_DATE Then
                    .Columns(c).NumberFormat = "dd-mmm-yyyy"
                ElseIf gTyp(c) = T_NUM Then
                    If ColHasDecimals(c) Then .Columns(c).NumberFormat = "#,##0.00" Else .Columns(c).NumberFormat = "#,##0"
                ElseIf gTyp(c) = T_YEAR Then
                    .Columns(c).NumberFormat = "0"
                ElseIf Not ColIsNumeric(c) Then
                    ' names, codes, categories: written as text, so Excel never turns them into dates or numbers
                    .Columns(c).NumberFormat = "@"
                End If
            End If
        Next c
        .Rows(1).NumberFormat = "@"
        .Value = gData
    End With
End Sub

Private Function ColHasDecimals(ByVal c As Long) As Boolean
    Dim k As Long
    For k = 2 To gRows + 1
        If IsNumericValue(gData(k, c)) Then
            If CDbl(gData(k, c)) <> Int(CDbl(gData(k, c))) Then ColHasDecimals = True: Exit Function
        End If
        If k > 20000 Then Exit Function
    Next k
End Function

Private Function ColIsNumeric(ByVal c As Long) As Boolean
    ' True when every filled cell of the column holds a number (pivot items then stay numbers)
    Dim k As Long
    ColIsNumeric = True
    For k = 2 To gRows + 1
        If Not IsEmpty(gData(k, c)) Then
            If Not IsNumericValue(gData(k, c)) Then ColIsNumeric = False: Exit Function
        End If
    Next k
End Function

Private Function MinKey(ByVal d As Object) As String
    Dim key As Variant, best As String
    For Each key In d.Keys
        If Len(best) = 0 Or CStr(key) < best Then best = CStr(key)
    Next key
    MinKey = best
End Function

Private Function MaxKey(ByVal d As Object) As String
    Dim key As Variant, best As String
    For Each key In d.Keys
        If CStr(key) > best Then best = CStr(key)
    Next key
    MaxKey = best
End Function

Private Sub FillPeriodList(ByVal d As Object, ByVal asMonths As Boolean)
    ' sorted labels of the comparison periods (years "2025", quarters "Q1", months "01 Jan")
    Dim keys() As String, key As Variant
    Dim i As Long, j As Long, n As Long, t As String
    n = d.Count
    If n = 0 Then Exit Sub
    ReDim keys(1 To n)
    i = 0
    For Each key In d.Keys
        i = i + 1
        keys(i) = CStr(key)
    Next key
    For i = 1 To n - 1
        For j = i + 1 To n
            If keys(j) < keys(i) Then t = keys(i): keys(i) = keys(j): keys(j) = t
        Next j
    Next i
    If n > MAX_PLIST Then n = MAX_PLIST
    ReDim gPerLabels(1 To n)
    For i = 1 To n
        If asMonths Then gPerLabels(i) = MonthLabel(CLng(keys(i))) Else gPerLabels(i) = keys(i)
    Next i
    gPerCount = n
End Sub

Private Function CountSubs(ByRef arr As Variant, ByVal nKeep As Long, ByVal per As String) As Long
    ' number of different sub-periods (months of a year) that have rows in one period
    Dim seen(1 To 31) As Boolean
    Dim k As Long, v As Long
    For k = 2 To nKeep + 1
        If PeriodOfRow(arr, k) = per Then
            If IsNumericValue(arr(k, colSub)) Then
                v = CLng(arr(k, colSub))
                If v >= 1 And v <= 31 Then
                    If Not seen(v) Then seen(v) = True: CountSubs = CountSubs + 1
                End If
            End If
        End If
    Next k
End Function

Private Function PeriodOfRow(ByRef arr As Variant, ByVal k As Long) As String
    Select Case gMode
        Case "Y": PeriodOfRow = CStr(arr(k, colYear))
        Case "Q": PeriodOfRow = CStr(arr(k, colQtr))
        Case "M": PeriodOfRow = CStr(arr(k, colMLabel))
        Case Else: PeriodOfRow = ""
    End Select
End Function

Private Function MonthLabel(ByVal m As Long) As String
    MonthLabel = Format$(m, "00") & " " & MonthName2(m)
End Function

Private Function MonthName2(ByVal m As Long) As String
    If gAR Then MonthName2 = T("m" & m) Else MonthName2 = MonthAbbr(m)
End Function

Private Sub FillBands(ByRef arr As Variant, ByVal n As Long)
    ' five value bands of the main measure (used when the data has no category column)
    Dim vals() As Double, cuts(1 To 4) As Double
    Dim k As Long, m As Long, b As Long
    Dim x As Double
    ReDim vals(1 To n)
    m = 0
    For k = 2 To n + 1
        If IsNumericValue(arr(k, colM1)) Then
            m = m + 1
            vals(m) = CDbl(arr(k, colM1))
        End If
    Next k
    If m < 5 Then
        For k = 2 To n + 1
            arr(k, colBand) = T("band") & " 1"
        Next k
        Exit Sub
    End If
    ReDim Preserve vals(1 To m)
    For b = 1 To 4
        cuts(b) = Application.WorksheetFunction.Percentile(vals, b / 5)
    Next b
    For k = 2 To n + 1
        If IsNumericValue(arr(k, colM1)) Then
            x = CDbl(arr(k, colM1))
            b = 5
            If x <= cuts(4) Then b = 4
            If x <= cuts(3) Then b = 3
            If x <= cuts(2) Then b = 2
            If x <= cuts(1) Then b = 1
            arr(k, colBand) = T("band") & " " & b
        End If
    Next k
End Sub

Private Function DetectDateOrderAll(ByRef arr As Variant, ByVal n As Long) As String
    ' day/month or month/day for text dates, judged on every column
    Dim r As Long, c As Long, stepK As Long
    Dim p() As String
    Dim dmy As Long, mdy As Long
    stepK = 1
    If n > MAX_PROFILE_ROWS Then stepK = n \ MAX_PROFILE_ROWS + 1
    For c = 1 To UBound(arr, 2)
        For r = 2 To n + 1 Step stepK
            If VarType(arr(r, c)) = vbString Then
                p = Split(NormalizeDateText(CStr(arr(r, c))), "-")
                If UBound(p) = 2 Then
                    If IsAllDigits(p(0)) And IsAllDigits(p(1)) And IsAllDigits(p(2)) And Len(p(0)) <= 2 And Len(p(1)) <= 2 Then
                        If CLng(p(0)) > 12 And CLng(p(0)) <= 31 Then dmy = dmy + 1
                        If CLng(p(1)) > 12 And CLng(p(1)) <= 31 Then mdy = mdy + 1
                    End If
                End If
            End If
        Next r
    Next c
    If mdy > 0 And dmy = 0 Then
        DetectDateOrderAll = "MDY"
    ElseIf dmy > 0 And mdy = 0 Then
        DetectDateOrderAll = "DMY"
    Else
        DetectDateOrderAll = DATE_ORDER_DEFAULT
    End If
End Function

Private Function TextToNumber(ByVal txt As String, ByRef x As Double) As Boolean
    ' text -> number: Arabic digits, currency symbols and codes, thousands separators,
    ' percent signs ("15%" -> 0.15) and accounting negatives ("(1,250)" -> -1250)
    Static curr As Variant
    Dim t As String, i As Long
    Dim isPct As Boolean, isNeg As Boolean
    TextToNumber = False
    If IsEmpty(curr) Then
        curr = Array("$", ChrW(8377), ChrW(8364), ChrW(163), ChrW(165), ChrW(&HFDFC), _
                     U("0631 002E 0633"), U("062C 002E 0645"), U("062F 002E 0625"), U("062F 002E 0643"), _
                     U("0631 064A 0627 0644"), U("062C 0646 064A 0647"), U("062F 0631 0647 0645"), _
                     U("062F 064A 0646 0627 0631"), "SAR", "EGP", "AED", "KWD", "QAR", "BHD", "OMR", _
                     "JOD", "USD", "EUR", "GBP", "INR", "Rs.", "Rs")
    End If
    t = NormalizeDigits(CleanText(txt))
    If Len(t) = 0 Or Len(t) > 40 Then Exit Function
    For i = LBound(curr) To UBound(curr)
        If InStr(1, t, curr(i), vbTextCompare) > 0 Then t = Replace(t, curr(i), "", 1, -1, vbTextCompare)
    Next i
    t = Replace(t, " ", "")
    t = Replace(t, ChrW(8722), "-")
    If Right$(t, 1) = "%" Then
        isPct = True
        t = Left$(t, Len(t) - 1)
    ElseIf Left$(t, 1) = "%" Then
        isPct = True
        t = Mid$(t, 2)
    End If
    If Len(t) > 2 And Left$(t, 1) = "(" And Right$(t, 1) = ")" Then
        isNeg = True
        t = Mid$(t, 2, Len(t) - 2)
    End If
    t = FixSeparators(t)
    If IsNumberText(t) Then
        x = Val(t)
        If isNeg Then x = -x
        If isPct Then x = x / 100
        TextToNumber = True
    End If
End Function

Private Function ToNumberValue(ByVal v As Variant) As Variant
    Dim x As Double
    If VarType(v) <> vbString Then
        ToNumberValue = v
        Exit Function
    End If
    If TextToNumber(CStr(v), x) Then
        ToNumberValue = x
        gTextNum = gTextNum + 1
    Else
        ToNumberValue = v
        gBadNum = gBadNum + 1
    End If
End Function

Private Function HierarchyConflicts(ByRef arr As Variant, ByVal n As Long, ByVal childCol As Long, ByVal parentCol As Long, _
                                    ByRef flagged() As Boolean) As Long
    ' rows whose parent is not the most frequent parent of that child value
    Dim pairs As Object, best As Object, bestN As Object
    Dim k As Long, cnt As Long
    Dim pk As String, ch As String
    Dim key As Variant
    Set pairs = CreateObject("Scripting.Dictionary")
    Set best = CreateObject("Scripting.Dictionary")
    Set bestN = CreateObject("Scripting.Dictionary")
    For k = 2 To n + 1
        pk = CStr(arr(k, childCol)) & Chr(1) & CStr(arr(k, parentCol))
        pairs(pk) = pairs(pk) + 1
    Next k
    For Each key In pairs.Keys
        ch = Split(CStr(key), Chr(1))(0)
        If Not bestN.Exists(ch) Then
            bestN(ch) = pairs(key)
            best(ch) = key
        ElseIf pairs(key) > bestN(ch) Then
            bestN(ch) = pairs(key)
            best(ch) = key
        End If
    Next key
    cnt = 0
    For k = 2 To n + 1
        pk = CStr(arr(k, childCol)) & Chr(1) & CStr(arr(k, parentCol))
        If CStr(best(CStr(arr(k, childCol)))) <> pk Then
            cnt = cnt + 1
            flagged(k) = True
        End If
    Next k
    HierarchyConflicts = cnt
End Function

Private Function NumOr0(ByVal v As Variant) As Double
    If IsNumericValue(v) Then NumOr0 = CDbl(v) Else NumOr0 = 0
End Function

Private Sub BuildTable()
    Dim lo As ListObject
    Set lo = wsClean.ListObjects.Add(xlSrcRange, wsClean.Cells(CLEAN_TOP, 1).Resize(gRows + 1, gCols), , xlYes)
    On Error Resume Next
    lo.Name = TBL_NAME
    Err.Clear
    On Error GoTo 0
    lo.TableStyle = "TableStyleLight1"
    wsClean.Tab.Color = C_ACCENT
    wsClean.Cells(2, 1).Font.Color = C_GREY
    With lo.HeaderRowRange
        .Interior.Color = C_PRIMARY
        .Font.Color = C_WHITE
        .Font.Bold = True
        .RowHeight = 24
        .VerticalAlignment = xlCenter
    End With
    With lo.DataBodyRange
        .Interior.Color = C_WHITE
        .Borders(xlInsideHorizontal).LineStyle = xlContinuous
        .Borders(xlInsideHorizontal).Color = C_TINT
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).Color = C_TINT
    End With
    lo.Range.Columns.AutoFit
    AddNavButtons wsClean, "clean"
End Sub

' ==========================================================================
' CLEANING HELPERS (tested)
' ==========================================================================
Private Function CleanText(ByVal s As String) As String
    ' trims, collapses spaces and removes invisible marks (RLM/LRM, zero-width, BOM, Arabic tatweel)
    Static marks As Variant
    Static pat As String
    Dim t As String, i As Long
    If IsEmpty(marks) Then
        marks = Array(&H200B, &H200C, &H200D, &H200E, &H200F, &H202A, &H202B, &H202C, &H202D, &H202E, _
                      &H2066, &H2067, &H2068, &H2069, &HFEFF, &H61C, &H640)
        pat = "*["
        For i = LBound(marks) To UBound(marks)
            pat = pat & ChrW(marks(i))
        Next i
        pat = pat & "]*"
    End If
    t = Replace(s, Chr(160), " ")
    t = Replace(t, vbTab, " ")
    t = Replace(t, vbCr, " ")
    t = Replace(t, vbLf, " ")
    If t Like pat Then
        For i = LBound(marks) To UBound(marks)
            t = Replace(t, ChrW(marks(i)), "")
        Next i
    End If
    t = Trim$(t)
    Do While InStr(t, "  ") > 0
        t = Replace(t, "  ", " ")
    Loop
    CleanText = t
End Function

Private Function NormalizeDigits(ByVal s As String) As String
    ' Arabic-Indic and Persian digits -> 0-9; Arabic decimal / thousands / percent signs -> . , %
    Dim i As Long, ch As Long
    Dim t As String
    t = s
    For i = 1 To Len(t)
        ch = AscW(Mid$(t, i, 1))
        If ch >= &H660 And ch <= &H669 Then
            Mid$(t, i, 1) = ChrW(48 + ch - &H660)
        ElseIf ch >= &H6F0 And ch <= &H6F9 Then
            Mid$(t, i, 1) = ChrW(48 + ch - &H6F0)
        ElseIf ch = &H66B Then
            Mid$(t, i, 1) = "."
        ElseIf ch = &H66C Or ch = &H60C Then
            Mid$(t, i, 1) = ","
        ElseIf ch = &H66A Then
            Mid$(t, i, 1) = "%"
        End If
    Next i
    NormalizeDigits = t
End Function

Private Function U(ByVal hexCodes As String) As String
    ' builds a Unicode string from space separated hex code points, example U("0645 0627")
    Dim parts() As String
    Dim i As Long, t As String
    parts = Split(Trim$(hexCodes), " ")
    For i = LBound(parts) To UBound(parts)
        If Len(parts(i)) > 0 Then t = t & ChrW(CLng("&H" & parts(i)))
    Next i
    U = t
End Function

Private Function IsNumericValue(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            IsNumericValue = True
        Case Else
            IsNumericValue = False
    End Select
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    IsAllDigits = (Len(s) > 0 And Len(s) <= 9 And Not (s Like "*[!0-9]*"))
End Function

Private Function FixSeparators(ByVal t As String) As String
    ' "1,234.5" "1.234,5" "12,5" "1.234.567" "1,234,567" -> "1234.5" style with one decimal point
    Dim pc As Long, pd As Long, nc As Long, nd As Long
    Dim tail As String, head As String
    nc = Len(t) - Len(Replace(t, ",", ""))
    nd = Len(t) - Len(Replace(t, ".", ""))
    If nc = 0 And nd <= 1 Then
        FixSeparators = t
        Exit Function
    End If
    pc = InStrRev(t, ",")
    pd = InStrRev(t, ".")
    If nc > 0 And nd > 0 Then
        If pc > pd Then
            t = Replace(Replace(t, ".", ""), ",", ".")
        Else
            t = Replace(t, ",", "")
        End If
    ElseIf nc > 0 Then
        tail = Mid$(t, pc + 1)
        head = Left$(t, pc - 1)
        If nc = 1 And (Len(tail) <> 3 Or head = "0" Or head = "-0" Or Len(head) = 0 Or head = "-") Then
            t = Replace(t, ",", ".")
        Else
            t = Replace(t, ",", "")
        End If
    Else
        t = Replace(t, ".", "")
    End If
    FixSeparators = t
End Function

Private Function IsNumberText(ByVal t As String) As Boolean
    Dim body As String
    IsNumberText = False
    body = t
    If Left$(body, 1) = "-" Then body = Mid$(body, 2)
    If Len(body) = 0 Or Len(body) > 15 Then Exit Function
    If body Like "*[!0-9.]*" Then Exit Function
    If Len(body) - Len(Replace(body, ".", "")) > 1 Then Exit Function
    If body = "." Then Exit Function
    IsNumberText = True
End Function

Private Function ToDateValue(ByVal v As Variant, ByVal colName As String, ByVal sheetRow As Long) As Variant
    Dim d As Date
    Dim x As Double
    Select Case VarType(v)
        Case vbDate
            If CDbl(v) >= 1 Then
                ToDateValue = v
            Else
                ToDateValue = Empty
                AddBadDate colName, sheetRow, CStr(v)
            End If
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDecimal
            If v >= 1 And v < 2958466 And Not (v = Int(v) And v >= 1800 And v <= 2200) Then
                ToDateValue = DateSerial(1899, 12, 30) + Int(v)
            Else
                ToDateValue = Empty
                AddBadDate colName, sheetRow, CStr(v)
            End If
        Case vbString
            If ParseTextDate(CStr(v), d) Then
                ToDateValue = d
                gTextDate = gTextDate + 1
            ElseIf TextToNumber(CStr(v), x) And x >= 20000 And x < 80000 Then
                ' an Excel date serial stored as text, such as "45682"
                ToDateValue = DateSerial(1899, 12, 30) + Int(x)
                gTextDate = gTextDate + 1
            Else
                ToDateValue = Empty
                AddBadDate colName, sheetRow, CStr(v)
            End If
        Case Else
            ToDateValue = Empty
    End Select
End Function

Private Sub AddBadDate(ByVal colName As String, ByVal sheetRow As Long, ByVal txt As String)
    gBadDate = gBadDate + 1
    If gBadDate <= 5 Then
        If Len(gBadDateList) > 0 Then gBadDateList = gBadDateList & "; "
        gBadDateList = gBadDateList & colName & " row " & sheetRow & " = '" & txt & "'"
    End If
End Sub

Private Function NormalizeDateText(ByVal s As String) As String
    Dim t As String
    Dim pColon As Long, pSpace As Long
    t = NormalizeDigits(CleanText(s))
    ' ISO date-time (2025-03-15T10:30:00) and a time after the date (15 Mar 2025 10:30, Mar 15, 2025 9:00 AM)
    If t Like "####-##-##T*" Then t = Left$(t, 10)
    pColon = InStr(t, ":")
    If pColon > 0 Then
        pSpace = InStrRev(t, " ", pColon)
        If pSpace > 0 Then t = Left$(t, pSpace - 1)
    End If
    t = Replace(t, "/", "-")
    t = Replace(t, "\", "-")
    t = Replace(t, ".", "-")
    t = Replace(t, ",", "-")
    t = Replace(t, " ", "-")
    Do While InStr(t, "--") > 0
        t = Replace(t, "--", "-")
    Loop
    NormalizeDateText = t
End Function

Private Function ParseTextDate(ByVal s As String, ByRef d As Date) As Boolean
    Dim p() As String
    Dim yy As Long, mm As Long, dd As Long, i As Long
    ParseTextDate = False
    p = Split(NormalizeDateText(s), "-")
    If UBound(p) = 1 Then
        ' month and year only: Mar-2023, 2025-03, 03/2025 -> first day of that month
        If IsAllDigits(p(0)) And Len(p(0)) = 4 Then
            yy = CLng(p(0))
            If IsAllDigits(p(1)) Then
                If Len(p(1)) <= 2 Then mm = CLng(p(1))
            Else
                mm = MonthFromText(p(1))
            End If
        ElseIf IsAllDigits(p(1)) And Len(p(1)) = 4 Then
            yy = CLng(p(1))
            If IsAllDigits(p(0)) Then
                If Len(p(0)) <= 2 Then mm = CLng(p(0))
            Else
                mm = MonthFromText(p(0))
            End If
        End If
        If yy >= 1900 And yy <= 2100 And mm >= 1 And mm <= 12 Then
            d = DateSerial(yy, mm, 1)
            ParseTextDate = True
        End If
        Exit Function
    End If
    If UBound(p) <> 2 Then Exit Function
    For i = 0 To 2
        If Len(p(i)) = 0 Or Len(p(i)) > 9 Then Exit Function
    Next i
    If Not IsAllDigits(p(2)) And Not IsAllDigits(p(0)) Then Exit Function
    If IsAllDigits(p(0)) And IsAllDigits(p(1)) And IsAllDigits(p(2)) Then
        If Len(p(0)) = 4 Then
            yy = CLng(p(0)): mm = CLng(p(1)): dd = CLng(p(2))
        ElseIf gDateOrder = "MDY" Then
            mm = CLng(p(0)): dd = CLng(p(1)): yy = CLng(p(2))
        Else
            dd = CLng(p(0)): mm = CLng(p(1)): yy = CLng(p(2))
        End If
    ElseIf IsAllDigits(p(0)) And IsAllDigits(p(2)) Then
        dd = CLng(p(0)): mm = MonthFromText(p(1)): yy = CLng(p(2))
    ElseIf IsAllDigits(p(1)) And IsAllDigits(p(2)) Then
        mm = MonthFromText(p(0)): dd = CLng(p(1)): yy = CLng(p(2))
    Else
        Exit Function
    End If
    If yy < 100 Then
        If yy < 50 Then yy = yy + 2000 Else yy = yy + 1900
    End If
    If mm < 1 Or mm > 12 Or dd < 1 Or dd > 31 Or yy < 1900 Or yy > 2100 Then Exit Function
    d = DateSerial(yy, mm, dd)
    If Day(d) <> dd Then Exit Function
    ParseTextDate = True
End Function

Private Function MonthAbbr(ByVal m As Long) As String
    If m < 1 Or m > 12 Then
        MonthAbbr = ""
    Else
        MonthAbbr = Mid$("JanFebMarAprMayJunJulAugSepOctNovDec", (m - 1) * 3 + 1, 3)
    End If
End Function

Private Function LeadingLetters(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "[A-Za-z]" Then LeadingLetters = LeadingLetters & ch Else Exit For
    Next i
    LeadingLetters = LCase$(LeadingLetters)
End Function

Private Function MonthFull(ByVal m As Long) As String
    MonthFull = Choose(m, "January", "February", "March", "April", "May", "June", "July", "August", _
                       "September", "October", "November", "December")
End Function

Private Function MonthRestOk(ByVal rest As String) As Boolean
    ' what may follow "03 " or "03-" in a month label: nothing, a month name or a year
    rest = Trim$(rest)
    MonthRestOk = (Len(rest) = 0)
    If Not MonthRestOk Then MonthRestOk = (IsAllDigits(rest) And (Len(rest) = 2 Or Len(rest) = 4))
    If Not MonthRestOk Then MonthRestOk = (MonthFromText(rest) > 0)
End Function

Private Function MonthFromText(ByVal s As String) As Long
    ' English (Jan, January...) and Arabic month names (Egyptian / Gulf and Levantine)
    Static keys As Variant
    Static nums As Variant
    Dim i As Long, t As String, k As String
    MonthFromText = 0
    ' English: the leading word must be a whole month name or its abbreviation (Mar, March, Sept)
    t = LeadingLetters(Trim$(s))
    If Len(t) >= 3 Then
        For i = 1 To 12
            If t = LCase$(MonthAbbr(i)) Or t = LCase$(MonthFull(i)) Or (i = 9 And t = "sept") Then
                MonthFromText = i
                Exit Function
            End If
        Next i
    End If
    If IsEmpty(keys) Then
        keys = Array(U("064A 0646 0627 064A"), U("0641 0628 0631 0627"), U("0645 0627 0631 0633"), _
                     U("0627 0628 0631 064A"), U("0645 0627 064A 0648"), U("064A 0648 0646 064A"), _
                     U("064A 0648 0644 064A"), U("0627 063A 0633 0637"), U("0633 0628 062A 0645"), _
                     U("0627 0643 062A 0648"), U("0646 0648 0641 0645"), U("062F 064A 0633 0645"), _
                     U("0634 0628 0627 0637"), U("0627 0630 0627 0631"), U("0646 064A 0633 0627"), _
                     U("0627 064A 0627 0631"), U("062D 0632 064A 0631"), U("062A 0645 0648 0632"), U("0627 0628"), _
                     U("0627 064A 0644 0648"))
        nums = Array(1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 2, 3, 4, 5, 6, 7, 8, 9)
    End If
    t = Trim$(s)
    t = Replace(t, ChrW(&H623), ChrW(&H627))
    t = Replace(t, ChrW(&H625), ChrW(&H627))
    t = Replace(t, ChrW(&H622), ChrW(&H627))
    For i = LBound(keys) To UBound(keys)
        k = keys(i)
        If Len(k) < 4 Then
            If t = k Then MonthFromText = nums(i)
        ElseIf Left$(t, Len(k)) = k Then
            MonthFromText = nums(i)
        End If
        If MonthFromText > 0 Then Exit Function
    Next i
End Function

' ==========================================================================
' PLAN - KPIs, charts and slicers chosen from the roles found in the data
' ==========================================================================
Private Function CmpIdx(ByVal fieldName As String) As Long
    Dim i As Long
    For i = 1 To gCmpCount
        If gCmpFields(i) = fieldName Then
            CmpIdx = i
            Exit Function
        End If
    Next i
    gCmpCount = gCmpCount + 1
    If gCmpCount = 1 Then
        ReDim gCmpFields(1 To 1)
        ReDim gCmpCaps(1 To 1)
    Else
        ReDim Preserve gCmpFields(1 To gCmpCount)
        ReDim Preserve gCmpCaps(1 To gCmpCount)
    End If
    gCmpFields(gCmpCount) = fieldName
    gCmpCaps(gCmpCount) = fieldName & " "
    CmpIdx = gCmpCount
End Function

Private Function TotalTitle(ByVal headerText As String) As String
    ' "Total Sales", but never "Total Total Sales"
    If HasKw(NormKey(headerText), "total") Then
        TotalTitle = headerText
    Else
        TotalTitle = T("total") & " " & headerText
    End If
End Function

Private Function MeasureIcon(ByVal headerText As String) As String
    MeasureIcon = SmartIcon(headerText, False)
End Function

Private Function NounIcon() As String
    ' what one record is in this activity (orders, employees, patients...)
    Select Case gAct
        Case "hr": NounIcon = "idcard"
        Case "education": NounIcon = "gradcap"
        Case "healthcare": NounIcon = "heart"
        Case "inventory": NounIcon = "boxes"
        Case "projects": NounIcon = "clipboard"
        Case "production": NounIcon = "factory"
        Case "logistics": NounIcon = "truck"
        Case "service": NounIcon = "headset"
        Case "realestate": NounIcon = "house"
        Case "marketing": NounIcon = "megaphone"
        Case "finance": NounIcon = "receipt"
        Case Else: NounIcon = "receipt"
    End Select
End Function

Private Function DimIcon(ByVal headerText As String) As String
    DimIcon = SmartIcon(headerText, True)
End Function
Private Function SmartIcon(ByVal headerText As String, ByVal isDim As Boolean, Optional ByVal fallback As String = "") As String
    ' v4 smart icons: what the column is about decides first (salary, patients, region, product...),
    ' then the activity of the data; rules are "keyword list:icon", the first match wins
    Dim h As String, rules As Variant, r As Variant
    Dim p As Long
    h = NormKey(headerText)
    If isDim Then
        rules = Array("date:calendar", "dimgeo:pin", "ico_customer:people", "ico_employee:idcard", "ico_student:gradcap", "ico_doctor:stethoscope", _
            "ico_patient:heart", "ico_supplier:store", "ico_product:box", "ico_course:doc", "ico_channel:globe", "ico_payment:wallet", _
            "ico_status:checkcircle", "ico_gender:people", "ico_machine:factory", "ico_vehicle:truck", "ico_route:map", "ico_property:house", _
            "ico_task:clipboard", "ico_campaign:megaphone", "ico_order:receipt", "ico_ticket:headset", "dimpeople:people", "dimorg:building", _
            "item:tag", "dimcat:layers")
    Else
        rules = Array("ico_salary:cash", "profit:chartup", "ico_cost:wallet", "ico_discount:percent", "ico_tax:receipt", "ico_price:tag", _
            "budget:calculator", "target:target", "ico_exam:clipboard", "ico_rating:star", "ico_age:cake", "ico_exp:medal", _
            "ico_attend:checkcircle", "ico_student:gradcap", "ico_patient:heart", "ico_doctor:stethoscope", "ico_drug:pill", "ico_views:eye", _
            "ico_lead:usercheck", "ico_click:target", "ico_campaign:megaphone", "ico_downtime:hourglass", "time:clock", "ico_ship:truck", _
            "ico_route:map", "ico_vehicle:truck", "ico_defect:alert", "ico_ticket:headset", "ico_rent:key", "ico_progress:checkcircle", _
            "ico_stock:warehouse", "ico_order:receipt", "ico_customer:people", "ico_employee:idcard", "qty:boxes", "ico_revenue:moneybag", _
            "money:moneybag", "main:moneybag")
    End If
    For Each r In rules
        p = InStr(CStr(r), ":")
        If HasKw(h, Left$(CStr(r), p - 1)) Then
            SmartIcon = Mid$(CStr(r), p + 1)
            Exit Function
        End If
    Next r
    If Len(fallback) > 0 Then
        SmartIcon = fallback
    ElseIf isDim Then
        SmartIcon = ActIcon("dim")
    Else
        SmartIcon = ActIcon("measure")
    End If
End Function
Private Function ActIcon(ByVal kind As String) As String
    ' the icon of the activity when the column name says nothing more
    Dim m As String, d As String
    Select Case gAct
        Case "sales": m = "moneybag": d = "store"
        Case "inventory": m = "boxes": d = "warehouse"
        Case "hr": m = "cash": d = "building"
        Case "finance": m = "coin": d = "layers"
        Case "projects": m = "hourglass": d = "clipboard"
        Case "production": m = "factory": d = "factory"
        Case "education": m = "medal": d = "gradcap"
        Case "healthcare": m = "heart": d = "stethoscope"
        Case "marketing": m = "chartup": d = "megaphone"
        Case "logistics": m = "truck": d = "map"
        Case "service": m = "clock": d = "headset"
        Case "realestate": m = "key": d = "house"
        Case Else: m = "chartbars": d = "layers"
    End Select
    If kind = "dim" Then ActIcon = d Else ActIcon = m
End Function
Private Function AvgIcon() As String
    ' average per record: a basket in sales, a calculator elsewhere
    If gAct = "sales" Then AvgIcon = "cart" Else AvgIcon = "calculator"
End Function

Private Function AvgPolarity(ByVal headerText As String) As Long
    Dim h As String
    h = NormKey(headerText)
    If HasKw(h, "goodavg") Then
        AvgPolarity = 1
    ElseIf HasKw(h, "badavg") Then
        AvgPolarity = -1
    Else
        AvgPolarity = 0
    End If
End Function

Private Sub AddKpi(ByRef n As Long, ByVal title As String, ByVal cap As String, ByVal kind As String, ByVal fmt As String, _
                   ByVal pol As Long, ByVal numField As String, ByVal denField As String, ByVal iconName As String, _
                   Optional ByVal itemField As String = "")
    Dim i As Long
    If n > 5 Then Exit Sub
    For i = 0 To n - 1
        If kCap(i) = cap Then Exit Sub
    Next i
    kTitle(n) = title
    kCap(n) = cap
    kKind(n) = kind
    kFmt(n) = fmt
    kPol(n) = pol
    kNum(n) = 0
    kDen(n) = 0
    If Len(numField) > 0 Then kNum(n) = CmpIdx(numField)
    If Len(denField) > 0 Then kDen(n) = CmpIdx(denField)
    kIcon(n) = iconName
    kField(n) = itemField
    n = n + 1
End Sub

Private Function AvgFmt(ByVal col As Long, ByVal perRecord As Boolean) As String
    ' decimals for small averages, whole numbers for large ones
    Dim tot As Double, cnt As Double, k As Long
    For k = 2 To gRows + 1
        If IsNumericValue(gData(k, col)) Then
            tot = tot + CDbl(gData(k, col))
            cnt = cnt + 1
        End If
    Next k
    If perRecord Then cnt = gRows
    If cnt > 0 Then
        If Abs(tot / cnt) < 100 Then AvgFmt = "d" Else AvgFmt = "n"
    Else
        AvgFmt = "n"
    End If
End Function

Private Sub PlanKpis()
    Dim n As Long, pol1 As Long, c As Long
    Dim hM2n As String
    gCmpCount = 0
    Erase gCmpFields
    Erase gCmpCaps
    CmpIdx hRecords
    n = 0
    If gM1Bad Then pol1 = -1 Else pol1 = 1

    ' 1 main measure (or the number of records)
    If gM1IsRecords Then
        AddKpi n, gNoun, hRecords & " ", "sum", "i", IIf(gAct = "service", 0, 1), hRecords, "", NounIcon()
    Else
        AddKpi n, TotalTitle(hM1), hM1 & " ", "sum", "n", pol1, hM1, "", MeasureIcon(hM1)
    End If
    ' 2 second measure
    If Len(hM2) > 0 Then
        hM2n = NormKey(hM2)
        AddKpi n, TotalTitle(hM2), hM2 & " ", "sum", "n", IIf(gBadKw(colM2), -1, 1), hM2, "", MeasureIcon(hM2)
        ' 3 margin or achievement
        If HasKw(hM2n, "profit") And Not gM1IsRecords Then
            AddKpi n, T("margin"), T("margin") & " ", "ratio", "p", 1, hM2, hM1, "target"
        ElseIf HasKw(hM2n, "target") And Not gM1IsRecords Then
            If gM1Bad Or HasKw(hM2n, "budget") Then
                AddKpi n, T("budget_used"), T("budget_used") & " ", "ratio", "p", -1, hM1, hM2, "percent"
            Else
                AddKpi n, T("achievement"), T("achievement") & " ", "ratio", "p", 1, hM1, hM2, "target"
            End If
        End If
    End If
    ' 4 records and average per record
    If Not gM1IsRecords Then
        AddKpi n, gNoun, hRecords & " ", "sum", "i", 1, hRecords, "", NounIcon()
        AddKpi n, T("avg") & " " & hM1, T("avg") & " " & hM1, "avg", AvgFmt(colM1, True), pol1, hM1, hRecords, AvgIcon()
    End If
    ' 5 negative measure and its rate
    If Len(hBad) > 0 Then
        AddKpi n, hBad, hBad & " ", "sum", "n", -1, hBad, "", "alert"
        If colBad > gSrcCols Then
            AddKpi n, T("rate") & " " & hBad, T("rate") & " " & hBad, "ratio", "p", -1, hBad, hRecords, "percent"
        ElseIf Not gM1IsRecords Then
            AddKpi n, hBad & " " & T("pct_of") & " " & hM1, T("rate") & " " & hBad, "ratio", "p", -1, hBad, hM1, "percent"
        End If
    End If
    ' 6 average-type measure
    If Len(hA1) > 0 Then
        AddKpi n, T("avg") & " " & hA1, T("avg") & " " & hA1, "avgfield", AvgFmt(colA1, False), AvgPolarity(hA1), hA1, hA1n, MeasureIcon(hA1)
    End If
    ' 7 third measure
    If Len(hM3) > 0 Then AddKpi n, TotalTitle(hM3), hM3 & " ", "sum", "n", IIf(gBadKw(colM3), -1, 1), hM3, "", MeasureIcon(hM3)
    ' 8 distinct IDs (invoices, orders) when they repeat on several rows
    If colId > 0 Then
        If gDistinct(colId) < 0.9 * gRows And gDistinct(colId) > 1 Then
            AddKpi n, T("count_of") & " " & hId, "#D:" & hId, "distinct", "i", 1, "", "", SmartIcon(hId, True, "receipt"), hId
        End If
    End If
    ' 9 fillers that always exist
    AddKpi n, T("count_of") & " " & hDim1, "#D:" & hDim1, "distinct", "i", 0, "", "", DimIcon(hDim1), hDim1
    AddKpi n, T("lead_share") & " " & hDim1, "#SHARE", "share", "p", 0, "", "", "trophy"
    If Len(hM2) > 0 And Not gM1IsRecords Then
        AddKpi n, T("avg") & " " & hM2, T("avg") & " " & hM2, "avg2", AvgFmt(colM2, True), 1, hM2, hRecords, MeasureIcon(hM2)
    End If
    AddKpi n, T("count_of") & " " & hDimE, "#D:" & hDimE, "distinct", "i", 0, "", "", DimIcon(hDimE), hDimE
    AddKpi n, T("count_of") & " " & hDim2, "#D:" & hDim2, "distinct", "i", 0, "", "", DimIcon(hDim2), hDim2
    For c = 1 To gSrcCols
        If gTyp(c) = T_CAT And gDistinct(c) >= 2 Then
            AddKpi n, T("count_of") & " " & gHdr(c), "#D:" & gHdr(c), "distinct", "i", 0, "", "", DimIcon(gHdr(c)), gHdr(c)
        End If
    Next c
    Do While n <= 5
        AddKpi n, " ", "#BLANK" & n, "blank", "n", 0, "", "", NounIcon()
    Loop
    PlanCharts
    PlanSlicers
End Sub

Private Function ColOf(ByVal headerText As String) As Long
    Dim c As Long
    For c = 1 To gCols
        If CStr(gData(1, c)) = headerText Then
            ColOf = c
            Exit Function
        End If
    Next c
End Function

Private Function MaxGroup(ByVal keyCol As Long, ByVal valCol As Long) As Double
    Dim d As Object
    Dim k As Long
    Dim key As Variant, mx As Double
    If keyCol = 0 Or valCol = 0 Then Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    For k = 2 To gRows + 1
        key = CStr(gData(k, keyCol))
        d(key) = d(key) + NumOr0(gData(k, valCol))
    Next k
    For Each key In d.Keys
        If Abs(d(key)) > mx Then mx = Abs(d(key))
    Next key
    MaxGroup = mx
End Function

Private Function ChartFmt(ByVal mx As Double, ByRef unitTxt As String) As String
    If mx >= 100000 Then
        ChartFmt = "#,##0,"
        unitTxt = T("k_unit")
    ElseIf mx < 10 Then
        ChartFmt = "#,##0.0"
        unitTxt = ""
    Else
        ChartFmt = "#,##0"
        unitTxt = ""
    End If
End Function

Private Sub PlanCharts()
    Dim u As String, u2 As String, mx As Double, mx2 As Double
    Dim cM1 As Long, cM2 As Long, cC As Long, cCm As Long, cT As Long, cE As Long, c2 As Long
    cM1 = colM1
    cM2 = colM2
    ' Slot A
    gFmtA = ChartFmt(MaxGroup(colDim1, cM1), u)
    gTitleA = TT("title_a", hM1, hDim1) & " " & u
    ' Slot B
    gBTwo = (Len(hM2) > 0)
    If Len(gTrendField) > 0 Then
        cT = ColOf(gTrendField)
    Else
        cT = colDim2
    End If
    mx = MaxGroup(cT, cM1)
    gFmtB = ChartFmt(mx, u)
    gB2Secondary = False
    If gBTwo Then
        mx2 = MaxGroup(cT, cM2)
        gFmtB2 = ChartFmt(mx2, u2)
        If mx > 0 And mx2 > 0 Then
            If mx / mx2 > 5 Or mx2 / mx > 5 Then gB2Secondary = True
        End If
        If Not gB2Secondary Then gFmtB2 = gFmtB
    Else
        gFmtB2 = gFmtB
    End If
    If Len(gTrendField) > 0 Then
        gTitleB = TT("title_bt", hM1 & IIf(gBTwo, T("and") & hM2, "")) & " " & IIf(gB2Secondary, "", u)
    Else
        gTitleB = TT("title_a", hM1 & IIf(gBTwo, T("and") & hM2, ""), hDim2) & " " & IIf(gB2Secondary, "", u)
    End If
    ' Slot C: negative measure (red) or second measure
    gHasC = (Len(hBad) > 0)
    If gHasC Then
        gCField = hBad: cCm = colBad
    ElseIf Len(hM2) > 0 Then
        gCField = hM2: cCm = colM2
    Else
        gCField = hRecords: cCm = colRecords
    End If
    If Len(gTrendField) > 0 Then cC = colDim2 Else cC = colDimD
    If cC = colDim1 And colDim2 <> colDim1 Then cC = colDim2
    gFmtC = ChartFmt(MaxGroup(cC, cCm), u)
    gCDim = CStr(gData(1, cC))
    gTitleC = TT("title_a", gCField, gCDim) & " " & u
    ' Slot D
    gTitleD = TT("title_d", hM1, hDimD)
    ' Slot E: top items, or - when the data has only one category - the main measures by quarter
    gEByPeriod = False
    gEField = hDimE
    gE2Field = ""
    cE = colDimE
    If (colDimE = colDim1 Or colDimE = 0) And gMode <> "N" Then
        gEByPeriod = True
        If gMode = "M" Then gEField = gTrendField Else gEField = hQtr
        cE = ColOf(gEField)
    End If
    mx = MaxGroup(cE, cM1)
    gFmtE = ChartFmt(mx, u)
    gETwo = False
    c2 = 0
    If Len(hM2) > 0 Then
        c2 = cM2
    ElseIf gEByPeriod And Len(hBad) > 0 Then
        c2 = colBad
    End If
    If c2 > 0 Then
        mx2 = MaxGroup(cE, c2)
        If mx > 0 And mx2 > 0 Then gETwo = (mx / mx2 <= 5 And mx2 / mx <= 5)
        If gETwo Then gE2Field = CStr(gData(1, c2))
    End If
    If gEByPeriod Then
        If gMode = "M" Then
            gTitleE = TT("title_bt", hM1 & IIf(gETwo, T("and") & gE2Field, "")) & " " & u
        Else
            gTitleE = TT("title_q", hM1 & IIf(gETwo, T("and") & gE2Field, "")) & " " & u
        End If
    Else
        gTitleE = TT("title_e", hDimE, hM1 & IIf(gETwo, T("and") & gE2Field, "")) & " " & u
    End If
    ' one ranked list when there are 5 items or fewer
    gRankOne = (DistinctCount(hDimE) <= 9)
    ' doughnut centre unit
    gUnitDonut = hM1
End Sub

Private Sub PlanSlicers()
    Dim cand() As Long, nC As Long, i As Long, c As Long, j As Long, t As Long
    Dim sc() As Double, dup As Boolean
    Dim tmp As Double
    gSlcCount = 0
    If gMode <> "N" Then
        gSlcCount = 1
        gSlcFields(1) = gPerField
        gSlcIcons(1) = "calendar"
        If gMode = "Y" Or gMode = "Q" Then
            gSlcCount = 2
            gSlcFields(2) = hMLabel
            gSlcIcons(2) = "hourglass"
        End If
    End If
    ' category slicers: doughnut, second and first dimension, then the best other categories
    ReDim cand(1 To gSrcCols + 3)
    ReDim sc(1 To gSrcCols + 3)
    nC = 0
    PushCand cand, sc, nC, colDimD, 100
    PushCand cand, sc, nC, colDim2, 90
    PushCand cand, sc, nC, colDim1, 80
    For c = 1 To gSrcCols
        If gTyp(c) = T_CAT Then PushCand cand, sc, nC, c, DimScore(c)
    Next c
    For i = 1 To nC - 1
        For j = i + 1 To nC
            If sc(j) > sc(i) Then
                t = cand(i): cand(i) = cand(j): cand(j) = t
                tmp = sc(i): sc(i) = sc(j): sc(j) = tmp
            End If
        Next j
    Next i
    For i = 1 To nC
        If gSlcCount >= 4 Then Exit For
        c = cand(i)
        If c > 0 And c <= gSrcCols Then
            If gDistinct(c) >= 2 And gDistinct(c) <= MAX_SLICER_ITEMS Then
                dup = False
                For j = 1 To gSlcCount
                    If gSlcFields(j) = gHdr(c) Then dup = True
                Next j
                If Not dup Then
                    gSlcCount = gSlcCount + 1
                    gSlcFields(gSlcCount) = gHdr(c)
                    gSlcIcons(gSlcCount) = DimIcon(gHdr(c))
                End If
            End If
        End If
    Next i
End Sub

Private Sub PushCand(ByRef cand() As Long, ByRef sc() As Double, ByRef n As Long, ByVal c As Long, ByVal score As Double)
    Dim i As Long
    If c <= 0 Then Exit Sub
    For i = 1 To n
        If cand(i) = c Then Exit Sub
    Next i
    n = n + 1
    cand(n) = c
    sc(n) = score
End Sub

Private Function SlicerItems(ByVal fieldName As String) As Long
    SlicerItems = DistinctCount(fieldName)
    If SlicerItems < 1 Then SlicerItems = 1
End Function

' ==========================================================================
' STAGE 3 - PIVOT TABLES (one cache, one pivot per chart / KPI group)
' ==========================================================================
Private Sub AddKpiField(ByVal pt As PivotTable, ByVal k As Long)
    Dim f As String
    Select Case kKind(k)
        Case "sum"
            AddData pt, gCmpFields(kNum(k)), kCap(k), xlSum, "#,##0"
        Case "avg"
            AddCalc pt, CALC_AVG, "=" & Q(hM1) & "/" & Q(hRecords)
            AddData pt, CALC_AVG, kCap(k), xlSum, "#,##0.0"
        Case "avg2"
            AddCalc pt, CALC_AVG2, "=" & Q(hM2) & "/" & Q(hRecords)
            AddData pt, CALC_AVG2, kCap(k), xlSum, "#,##0.0"
        Case "ratio"
            f = "UD_R" & k
            AddCalc pt, f, "=" & Q(gCmpFields(kNum(k))) & "/" & Q(gCmpFields(kDen(k)))
            AddData pt, f, kCap(k), xlSum, "0.0%"
        Case "avgfield"
            AddData pt, hA1, kCap(k), xlAverage, "#,##0.0"
    End Select
End Sub

Private Sub AddKpiFields(ByVal pt As PivotTable)
    Dim k As Long
    For k = 0 To 5
        AddKpiField pt, k
    Next k
End Sub

Private Function HasSpark(ByVal k As Long) As Boolean
    ' mini trend in the KPI card: needs months and a comparable KPI
    HasSpark = (colYM > 0 And Len(hYM) > 0 And IsComparable(kKind(k)))
End Function

Private Sub BuildPivots()
    Dim pc As PivotCache
    Dim pt As PivotTable
    Dim i As Long
    Dim cField As String, eTop As Long

    Set wsPivot = CreateSheet(gShPivot, "pivot")
    wsPivot.Tab.Color = C_ACCENT
    wsPivot.Cells.Font.Name = gFontMed
    wsPivot.Cells.Font.Size = 10
    wsPivot.Rows(1).RowHeight = 30
    wsPivot.Cells(2, 2).Value = T("pivot_note")
    wsPivot.Cells(2, 2).Font.Color = C_GREY
    gNextCol = 2
    gPivotNo = 0

    Set pc = ThisWorkbook.PivotCaches.Create(xlDatabase, wsClean.ListObjects(1).Name, xlPivotTableVersion15)

    Set pt = NewPivot(pc, PT_KPI, T("pv_kpi"))
    AddKpiFields pt
    AdvanceCol pt

    Set pt = NewPivot(pc, PT_ALL, T("pv_all"))
    AddKpiFields pt
    AdvanceCol pt

    If gMode <> "N" Then
        Set pt = NewPivot(pc, PT_PER, T("pv_per"))
        AddRow pt, gPerField, 1
        AddData pt, hRecords, hRecords & " ", xlSum, "#,##0"
        pt.ColumnGrand = False
        AdvanceCol pt

        Set pt = NewPivot(pc, PT_CMP, T("pv_cmp"))
        AddRow pt, hSub, 1
        AddCol pt, gPerField
        For i = 1 To gCmpCount
            AddData pt, gCmpFields(i), gCmpCaps(i), xlSum, "#,##0"
        Next i
        pt.ColumnGrand = False
        pt.RowGrand = False
        AdvanceCol pt
    End If

    ' Slot A - ranking of the main measure by the first dimension
    Set pt = NewPivot(pc, PT_A, "A - " & gTitleA)
    AddRow pt, hDim1, 1
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    TopItems pt, hDim1, 10
    AdvanceCol pt

    ' Slot B - trend over time (or the second dimension when there is no date)
    Set pt = NewPivot(pc, PT_B, "B - " & gTitleB)
    If Len(gTrendField) > 0 Then
        AddRow pt, gTrendField, 1
    Else
        AddRow pt, hDim2, 1
    End If
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    If gBTwo Then AddData pt, hM2, hM2 & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    pt.RowGrand = False
    If Len(gTrendField) = 0 Then TopItems pt, hDim2, 12
    AdvanceCol pt

    ' Slot C - negative measure (or second measure) by a dimension
    cField = gCDim
    Set pt = NewPivot(pc, PT_C, "C - " & gTitleC)
    AddRow pt, cField, 1
    AddData pt, gCField, gCField & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    TopItems pt, cField, 10
    AdvanceCol pt

    ' Slot D - share doughnut (top 6)
    Set pt = NewPivot(pc, PT_D, "D - " & gTitleD)
    AddRow pt, hDimD, 1
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    TopItems pt, hDimD, 6
    AdvanceCol pt

    ' Slot E - top items (or the main measures by quarter) with one or two measures
    Set pt = NewPivot(pc, PT_E, "E - " & gTitleE)
    AddRow pt, gEField, 1
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    If gETwo Then AddData pt, gE2Field, gE2Field & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    pt.RowGrand = False
    eTop = 8
    If Not gEByPeriod Then TopItems pt, hDimE, eTop
    AdvanceCol pt

    ' Flagship heat map: first dimension x months (or x second dimension), follows every slicer
    If IsFlagship() Then
        PlanHeat
        If Len(gHeatField) > 0 Then
            Set pt = NewPivot(pc, PT_HEAT, T("pv_ins") & " - " & hDim1 & " x " & gHeatField)
            AddRow pt, hDim1, 1
            AddCol pt, gHeatField
            AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
            pt.ColumnGrand = False
            pt.RowGrand = False
            AdvanceCol pt
        End If
    End If

    ' mini trends of the KPI cards (months, follow every slicer)
    For i = 0 To 5
        If HasSpark(i) Then
            Set pt = NewPivot(pc, "PT_Spark" & i, T("pv_ins") & " - " & kTitle(i))
            AddRow pt, hYM, 1
            AddKpiField pt, i
            pt.ColumnGrand = False
            AdvanceCol pt
        End If
    Next i

    ' one pivot per slicer, connected to that slicer only (text of the "Showing" strip)
    For i = 1 To gSlcCount
        Set pt = NewPivot(pc, "PT_Slc" & i, T("showing") & " " & SlicerLabel(gSlcFields(i)))
        AddRow pt, gSlcFields(i), 1
        AddData pt, hRecords, hRecords & " ", xlSum, "#,##0"
        pt.ColumnGrand = False
        AdvanceCol pt
    Next i

    ' insight pivots: every item of the main dimensions, sorted
    Set pt = NewPivot(pc, PT_D1, T("pv_ins") & " - " & hDim1)
    AddRow pt, hDim1, 1
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    pt.PivotFields(hDim1).AutoSort xlDescending, hM1 & " "
    AdvanceCol pt

    Set pt = NewPivot(pc, PT_D2, T("pv_ins") & " - " & hDim2)
    AddRow pt, hDim2, 1
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    pt.PivotFields(hDim2).AutoSort xlDescending, hM1 & " "
    AdvanceCol pt

    Set pt = NewPivot(pc, PT_DE, T("pv_ins") & " - " & hDimE)
    AddRow pt, hDimE, 1
    AddData pt, hRecords, hRecords & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    AdvanceCol pt

    For i = 0 To 5
        If kKind(i) = "distinct" Then
            Set pt = NewPivot(pc, "PT_Count" & i, T("count_of") & " " & kField(i))
            AddRow pt, kField(i), 1
            AddData pt, hRecords, hRecords & " ", xlSum, "#,##0"
            pt.ColumnGrand = False
            AdvanceCol pt
        End If
    Next i

    Set pt = NewPivot(pc, PT_TOP5, T("top5") & " - " & hDimE)
    AddRow pt, hDimE, 1
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    pt.PivotFields(hDimE).PivotFilters.Add2 xlTopCount, pt.DataFields(1), 5
    pt.PivotFields(hDimE).AutoSort xlDescending, hM1 & " "
    AdvanceCol pt

    Set pt = NewPivot(pc, PT_BOT5, T("bot5") & " - " & hDimE)
    AddRow pt, hDimE, 1
    AddData pt, hM1, hM1 & " ", xlSum, "#,##0"
    pt.ColumnGrand = False
    pt.PivotFields(hDimE).PivotFilters.Add2 xlBottomCount, pt.DataFields(1), 5
    pt.PivotFields(hDimE).AutoSort xlAscending, hM1 & " "
    AdvanceCol pt

    wsPivot.Range(wsPivot.Cells(PIVOT_TOP, 1), wsPivot.Cells(PIVOT_TOP + PV_SPAN, gNextCol)).Columns.AutoFit
    AddNavButtons wsPivot, "pivot"
End Sub

Private Sub TopItems(ByVal pt As PivotTable, ByVal fieldName As String, ByVal n As Long)
    ' keep the n largest items (by the first data field), largest first
    Dim pf As PivotField
    Set pf = pt.PivotFields(fieldName)
    If pf.PivotItems.Count > n Then pf.PivotFilters.Add2 xlTopCount, pt.DataFields(1), n
    pf.AutoSort xlDescending, pt.DataFields(1).Name
End Sub

Private Function NewPivot(ByVal pc As PivotCache, ByVal ptName As String, ByVal titleText As String) As PivotTable
    Dim pt As PivotTable
    gPivotNo = gPivotNo + 1
    With wsPivot.Range(wsPivot.Cells(PIVOT_TOP - 1, gNextCol), wsPivot.Cells(PIVOT_TOP - 1, gNextCol + 2))
        .Interior.Color = C_HDARK
        .Font.Color = C_WHITE
        .Font.Bold = True
        .RowHeight = 22
        .VerticalAlignment = xlCenter
    End With
    wsPivot.Cells(PIVOT_TOP - 1, gNextCol).Value = gPivotNo & ". " & titleText
    Set pt = pc.CreatePivotTable(wsPivot.Cells(PIVOT_TOP, gNextCol), ptName)
    pt.TableStyle2 = "PivotStyleLight16"
    pt.ShowDrillIndicators = False
    pt.NullString = ""
    Set NewPivot = pt
End Function

Private Sub AdvanceCol(ByVal pt As PivotTable)
    Dim c As Long
    c = pt.TableRange2.Column + pt.TableRange2.Columns.Count + 2
    If c < gNextCol + 5 Then c = gNextCol + 5
    gNextCol = c
End Sub

Private Sub AddRow(ByVal pt As PivotTable, ByVal fieldName As String, ByVal pos As Long)
    With pt.PivotFields(fieldName)
        .Orientation = xlRowField
        .Position = pos
    End With
End Sub

Private Sub AddCol(ByVal pt As PivotTable, ByVal fieldName As String)
    With pt.PivotFields(fieldName)
        .Orientation = xlColumnField
        .Position = 1
    End With
End Sub

Private Sub AddData(ByVal pt As PivotTable, ByVal fieldName As String, ByVal capText As String, _
                    ByVal func As Long, ByVal fmt As String)
    Dim df As PivotField
    Set df = pt.AddDataField(pt.PivotFields(fieldName), capText, func)
    df.NumberFormat = fmt
End Sub

Private Sub AddCalc(ByVal pt As PivotTable, ByVal calcName As String, ByVal f As String)
    Dim pf As PivotField
    On Error Resume Next
    Set pf = pt.CalculatedFields.Item(calcName)
    Err.Clear
    On Error GoTo 0
    If pf Is Nothing Then pt.CalculatedFields.Add calcName, f, True
End Sub

Private Function Q(ByVal fieldName As String) As String
    Q = "'" & fieldName & "'"
End Function

Private Function PvRange(ByVal pt As PivotTable, ByVal dataIdx As Long, ByVal isLabel As Boolean, _
                         Optional ByVal span As Long = PV_SPAN) As String
    Dim r0 As Long, c As Long
    r0 = pt.TableRange1.Row + 1
    On Error Resume Next
    r0 = pt.DataBodyRange.Row
    Err.Clear
    On Error GoTo 0
    If isLabel Then
        c = pt.TableRange1.Column
        On Error Resume Next
        c = pt.RowRange.Column
        Err.Clear
        On Error GoTo 0
    Else
        c = pt.TableRange1.Column + dataIdx
        On Error Resume Next
        c = pt.DataBodyRange.Column + dataIdx - 1
        Err.Clear
        On Error GoTo 0
    End If
    PvRange = PAddr(wsPivot.Range(wsPivot.Cells(r0, c), wsPivot.Cells(r0 + span - 1, c)))
End Function

' ==========================================================================
' STAGE 4 - DASHBOARD SHEET (house design system)
' ==========================================================================
Private Sub BuildDashboardSheet()
    Set wsDash = CreateSheet(gShDash, "dash")
    wsDash.Tab.Color = C_PRIMARY
    With wsDash.Cells
        .Interior.Color = C_BG
        .Font.Name = gFontMed
        .Font.Size = 10
        .ColumnWidth = 2.58
        .RowHeight = 15
    End With
    HideGrid wsDash, True
    StoreState
    WriteHelpers
    wsDash.Calculate
    If IsFlagship() Then
        DrawGlowF
        DrawHeaderF
        DrawFilterPanel
        DrawKpiCardsF
        DrawChartCardsF
        DrawFooterF
    Else
        DrawHeader
        DrawStrip
        DrawFilterPanel
        DrawKpiCards
        DrawChartCards
        DrawFooter
    End If
End Sub

Private Function Adr(ByVal r As Long, ByVal c As Long) As String
    Adr = wsDash.Cells(r, c).Address
End Function

Private Function AdrBlock(ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long) As String
    AdrBlock = wsDash.Range(wsDash.Cells(r1, c1), wsDash.Cells(r2, c2)).Address
End Function

Private Function PAddr(ByVal rng As Range) As String
    PAddr = "'" & Replace(rng.Worksheet.Name, "'", "''") & "'!" & rng.Address
End Function

Private Function Num(ByVal x As Double) As String
    Num = Trim$(Str$(x))
End Function

Private Function Lit(ByVal s As String) As String
    ' Excel string literal
    Lit = """" & Replace(s, """", """""") & """"
End Function

Private Sub SetHelper(ByVal r As Long, ByVal labelText As String, ByVal f As String)
    wsDash.Cells(r, HC).Value = labelText
    wsDash.Cells(r, HC + 1).Formula = f
End Sub

Private Function TF(ByVal key As String, ParamArray args() As Variant) As String
    ' Excel text formula from a template: literal parts quoted, {n} replaced by the Excel expression args(n)
    Dim tpl As String, outS As String, lit0 As String
    Dim p As Long, q As Long, idx As Long
    tpl = T(key)
    outS = ""
    Do
        p = InStr(tpl, "{")
        If p = 0 Then Exit Do
        q = InStr(p, tpl, "}")
        If q = 0 Then Exit Do
        lit0 = Left$(tpl, p - 1)
        idx = CLng(Mid$(tpl, p + 1, q - p - 1))
        If Len(lit0) > 0 Then outS = outS & "&" & Lit(lit0)
        outS = outS & "&(" & CStr(args(idx)) & ")"
        If gAR Then outS = outS & "&" & Lit(ChrW(1564))
        tpl = Mid$(tpl, q + 1)
    Loop
    If Len(tpl) > 0 Then outS = outS & "&" & Lit(tpl)
    If Len(outS) = 0 Then outS = "&"""""
    TF = Mid$(outS, 2)
End Function

Private Function SmartX(ByVal e As String) As String
    ' Excel expression that shows a number short: 1.2B, 3.4M, 12,345, 7.5
    SmartX = "IF(ABS(" & e & ")>=1E9,TEXT((" & e & ")/1E9,""#,##0.0"")&" & Lit(T("u_b")) & _
             ",IF(ABS(" & e & ")>=1E7,TEXT((" & e & ")/1E6,""#,##0.0"")&" & Lit(T("u_m")) & _
             ",IF(ABS(" & e & ")<100,TEXT(" & e & ",""#,##0.0""),TEXT(" & e & ",""#,##0""))))"
End Function

Private Function ShowX(ByVal e As String, ByVal fmt As String) As String
    Select Case fmt
        Case "p": ShowX = "TEXT(" & e & ",""0.0%"")"
        Case "d": ShowX = "TEXT(" & e & ",""#,##0.0"")"
        Case "i": ShowX = "IF(ABS(" & e & ")>=1E7," & SmartX(e) & ",TEXT(" & e & ",""#,##0""))"
        Case Else: ShowX = SmartX(e)
    End Select
End Function

Private Function IsComparable(ByVal kind As String) As Boolean
    IsComparable = (kind = "sum" Or kind = "avg" Or kind = "avg2" Or kind = "ratio" Or kind = "avgfield")
End Function

' ---- hidden helper cells: selected period, comparison block, KPI texts ----
Private Sub WriteHelpers()
    Dim aK As String, aA As String, aC As String, labP As String, selC As String, prvC As String, plist As String
    Dim labD1 As String, valD1 As String
    Dim m As Long, j As Long, r As Long, k As Long
    Dim curF As String, prvF As String, chg As String, txt As String, upGood As String
    Dim mask As String, f As String, nf As String, vC As String, baseC As String, cmpOK As Boolean
    Dim maskP As String, j0 As Long

    aK = PAddr(wsPivot.PivotTables(PT_KPI).TableRange1.Cells(1, 1))
    aA = PAddr(wsPivot.PivotTables(PT_ALL).TableRange1.Cells(1, 1))
    labD1 = PvRange(wsPivot.PivotTables(PT_D1), 1, True, 5000)
    valD1 = PvRange(wsPivot.PivotTables(PT_D1), 1, False, 5000)
    wsDash.Cells(1, HC).Value = "Hidden helper cells used by the dashboard - do not edit"

    If gMode <> "N" Then
        labP = PvRange(wsPivot.PivotTables(PT_PER), 1, True, MAX_PLIST)
        aC = PAddr(wsPivot.PivotTables(PT_CMP).TableRange1.Cells(1, 1))
        wsDash.Cells(R_PLIST - 1, HC).Value = "Periods in order"
        wsDash.Range(wsDash.Cells(R_PLIST, HC), wsDash.Cells(R_PLIST + gPerCount - 1, HC)).NumberFormat = "@"
        For m = 1 To gPerCount
            wsDash.Cells(R_PLIST + m - 1, HC).Value = gPerLabels(m)
        Next m
        plist = AdrBlock(R_PLIST, HC, R_PLIST + gPerCount - 1, HC)
        SetHelper R_SET, "Selected period (one item in the period slicer)", "=IF(COUNTA(" & labP & ")=1,INDEX(" & labP & ",1)&"""","""")"
        selC = Adr(R_SET, HC + 1)
        SetHelper R_SET + 1, "Previous period", "=IF(" & selC & "="""","""",IFERROR(IF(MATCH(" & selC & "," & plist & _
                  ",0)>1,INDEX(" & plist & ",MATCH(" & selC & "," & plist & ",0)-1),""""),""""))"
        prvC = Adr(R_SET + 1, HC + 1)
        SetHelper R_SET + 2, "Period tag of the chart cards", "=IF(" & selC & "=""""," & Lit(T("all")) & "," & selC & ")"

        ' sub-period x period block (PT_Compare is not filtered by the period slicer)
        wsDash.Cells(R_CMP - 1, HC).Value = hSub
        For j = 1 To gCmpCount
            wsDash.Cells(R_CMP - 1, HC + 2 * j - 1).Value = gCmpFields(j) & " - selected"
            wsDash.Cells(R_CMP - 1, HC + 2 * j).Value = gCmpFields(j) & " - previous"
        Next j
        For m = 1 To gSubMax
            r = R_CMP + m - 1
            wsDash.Cells(r, HC).Value = m
            For j = 1 To gCmpCount
                wsDash.Cells(r, HC + 2 * j - 1).Formula = "=IFERROR(GETPIVOTDATA(" & Lit(gCmpCaps(j)) & "," & aC & "," & Lit(gPerField) & _
                    "," & selC & "," & Lit(hSub) & "," & Adr(r, HC) & "),0)"
                wsDash.Cells(r, HC + 2 * j).Formula = "=IFERROR(GETPIVOTDATA(" & Lit(gCmpCaps(j)) & "," & aC & "," & Lit(gPerField) & _
                    "," & prvC & "," & Lit(hSub) & "," & Adr(r, HC) & "),0)"
            Next j
        Next m
        wsDash.Cells(R_TOT, HC).Value = "Same sub-periods total (months with rows in both periods)"
        j0 = CmpIdx(hRecords)
        If j0 = 0 Then j0 = 1
        mask = AdrBlock(R_CMP, HC + 2 * j0 - 1, R_CMP + gSubMax - 1, HC + 2 * j0 - 1)
        maskP = AdrBlock(R_CMP, HC + 2 * j0, R_CMP + gSubMax - 1, HC + 2 * j0)
        For j = 1 To gCmpCount
            ' no previous period at all: the whole selected period; otherwise only the common months
            wsDash.Cells(R_TOT, HC + 2 * j - 1).Formula = "=IF(SUM(" & maskP & ")=0,SUM(" & _
                AdrBlock(R_CMP, HC + 2 * j - 1, R_CMP + gSubMax - 1, HC + 2 * j - 1) & "),SUMPRODUCT((" & mask & "<>0)*(" & maskP & "<>0)*(" & _
                AdrBlock(R_CMP, HC + 2 * j - 1, R_CMP + gSubMax - 1, HC + 2 * j - 1) & ")))"
            wsDash.Cells(R_TOT, HC + 2 * j).Formula = "=SUMPRODUCT((" & mask & "<>0)*(" & maskP & "<>0)*(" & _
                AdrBlock(R_CMP, HC + 2 * j, R_CMP + gSubMax - 1, HC + 2 * j) & "))"
        Next j
    End If

    ' KPI rows: label, value, shown, current, previous, change, text, good, bad, neutral
    wsDash.Cells(R_KPI - 1, HC).Value = "KPI"
    wsDash.Cells(R_KPI - 1, HC + 1).Value = "Value"
    wsDash.Cells(R_KPI - 1, HC + 2).Value = "Shown"
    wsDash.Cells(R_KPI - 1, HC + 3).Value = "Current"
    wsDash.Cells(R_KPI - 1, HC + 4).Value = "Base"
    wsDash.Cells(R_KPI - 1, HC + 5).Value = "Change"
    wsDash.Cells(R_KPI - 1, HC + 6).Value = "Text"
    wsDash.Cells(R_KPI - 1, HC + 7).Value = "Good"
    wsDash.Cells(R_KPI - 1, HC + 8).Value = "Bad"
    wsDash.Cells(R_KPI - 1, HC + 9).Value = "Neutral"
    For k = 0 To 5
        r = R_KPI + k
        vC = Adr(r, HC + 1)
        wsDash.Cells(r, HC).Value = kTitle(k)
        Select Case kKind(k)
            Case "distinct"
                wsDash.Cells(r, HC + 1).Formula = "=COUNTA(" & PvRange(wsPivot.PivotTables("PT_Count" & k), 1, True, 200000) & ")"
            Case "share"
                wsDash.Cells(r, HC + 1).Formula = "=IFERROR(INDEX(" & valD1 & ",1)/SUM(" & valD1 & "),0)"
            Case "blank"
                wsDash.Cells(r, HC + 1).Value = 0
            Case Else
                wsDash.Cells(r, HC + 1).Formula = "=IFERROR(GETPIVOTDATA(" & Lit(kCap(k)) & "," & aK & "),0)"
        End Select
        If kKind(k) = "blank" Then
            wsDash.Cells(r, HC + 2).Formula = "="" """
        Else
            wsDash.Cells(r, HC + 2).Formula = "=" & ShowX(vC, kFmt(k))
        End If
        cmpOK = IsComparable(kKind(k))
        chg = Adr(r, HC + 5)
        txt = Adr(r, HC + 6)
        curF = Adr(r, HC + 3)
        prvF = Adr(r, HC + 4)
        If gMode <> "N" Then
            ' ---- period comparison ----
            If cmpOK Then
                If kKind(k) = "sum" Then
                    wsDash.Cells(r, HC + 3).Formula = "=" & Adr(R_TOT, HC + 2 * kNum(k) - 1)
                    wsDash.Cells(r, HC + 4).Formula = "=" & Adr(R_TOT, HC + 2 * kNum(k))
                Else
                    wsDash.Cells(r, HC + 3).Formula = "=IFERROR(" & Adr(R_TOT, HC + 2 * kNum(k) - 1) & "/" & Adr(R_TOT, HC + 2 * kDen(k) - 1) & ",0)"
                    wsDash.Cells(r, HC + 4).Formula = "=IFERROR(" & Adr(R_TOT, HC + 2 * kNum(k)) & "/" & Adr(R_TOT, HC + 2 * kDen(k)) & ",0)"
                End If
                If kKind(k) = "ratio" Then
                    wsDash.Cells(r, HC + 5).Formula = "=IF(OR(" & selC & "=""""," & prvF & "=0),""""," & curF & "-" & prvF & ")"
                    wsDash.Cells(r, HC + 6).Formula = "=IF(" & chg & "="""",""""," & TF("cmp_pts", "IF(" & chg & ">=0," & Lit(ChrW(9650) & T("up")) & "," & _
                        Lit(ChrW(9660) & T("down")) & ")", "TEXT(ABS(" & chg & ")*100,""0.0"")", prvC) & ")"
                Else
                    wsDash.Cells(r, HC + 5).Formula = "=IF(OR(" & selC & "=""""," & prvF & "=0),"""",(" & curF & "-" & prvF & ")/ABS(" & prvF & "))"
                    wsDash.Cells(r, HC + 6).Formula = "=IF(" & chg & "="""",""""," & TF("cmp_pct", "IF(" & chg & ">=0," & Lit(ChrW(9650) & T("up")) & "," & _
                        Lit(ChrW(9660) & T("down")) & ")", "TEXT(ABS(" & chg & "),""0.0%"")", prvC) & ")"
                End If
                nf = "IF(" & selC & "=""""," & Lit(T("sel_one")) & ",IF(" & prvC & "=""""," & TF("no_prev", selC) & "," & TF("no_data_for", prvC) & "))"
            Else
                wsDash.Cells(r, HC + 5).Value = ""
                wsDash.Cells(r, HC + 6).Value = ""
                nf = NeutralNote(k, labD1)
            End If
        Else
            ' ---- no date: share of the whole data / versus the overall average ----
            baseC = prvF
            If kKind(k) = "blank" Or Not cmpOK Then
                wsDash.Cells(r, HC + 5).Value = ""
                wsDash.Cells(r, HC + 6).Value = ""
                nf = NeutralNote(k, labD1)
            Else
                wsDash.Cells(r, HC + 3).Formula = "=" & vC
                wsDash.Cells(r, HC + 4).Formula = "=IFERROR(GETPIVOTDATA(" & Lit(kCap(k)) & "," & aA & "),0)"
                If kKind(k) = "sum" Then
                    wsDash.Cells(r, HC + 5).Value = ""
                    wsDash.Cells(r, HC + 6).Value = ""
                    nf = "IF(" & baseC & "=0,"" ""," & TF("of_all", "TEXT(" & vC & "/" & baseC & ",""0.0%"")") & ")"
                Else
                    If kKind(k) = "ratio" Then
                        wsDash.Cells(r, HC + 5).Formula = "=IF(OR(" & baseC & "=0,ROUND(" & curF & "-" & baseC & ",6)=0),""""," & curF & "-" & baseC & ")"
                        wsDash.Cells(r, HC + 6).Formula = "=IF(" & chg & "="""",""""," & TF("avg_pts", "IF(" & chg & ">=0," & Lit(ChrW(9650)) & "," & _
                            Lit(ChrW(9660)) & ")", "TEXT(ABS(" & chg & ")*100,""0.0"")", "IF(" & chg & ">=0," & Lit(T("above_all")) & "," & Lit(T("below_all")) & ")") & ")"
                    Else
                        wsDash.Cells(r, HC + 5).Formula = "=IF(OR(" & baseC & "=0,ROUND(" & curF & "/" & baseC & "-1,6)=0),"""",(" & curF & "-" & baseC & ")/ABS(" & baseC & "))"
                        wsDash.Cells(r, HC + 6).Formula = "=IF(" & chg & "="""",""""," & TF("avg_pct", "IF(" & chg & ">=0," & Lit(ChrW(9650)) & "," & _
                            Lit(ChrW(9660)) & ")", "TEXT(ABS(" & chg & "),""0.0%"")", "IF(" & chg & ">=0," & Lit(T("above_all")) & "," & Lit(T("below_all")) & ")") & ")"
                    End If
                    nf = Lit(T("all_avg"))
                End If
            End If
        End If
        If kPol(k) = 0 Or Not cmpOK Or kKind(k) = "blank" Then
            wsDash.Cells(r, HC + 7).Formula = "="" """
            wsDash.Cells(r, HC + 8).Formula = "="" """
            wsDash.Cells(r, HC + 9).Formula = "=IF(" & txt & "<>""""," & txt & "," & nf & ")"
        Else
            If kPol(k) > 0 Then upGood = "TRUE" Else upGood = "FALSE"
            wsDash.Cells(r, HC + 7).Formula = "=IF(" & txt & "="""","" "",IF((" & chg & ">=0)=" & upGood & "," & txt & ","" ""))"
            wsDash.Cells(r, HC + 8).Formula = "=IF(" & txt & "="""","" "",IF((" & chg & ">=0)=" & upGood & ","" ""," & txt & "))"
            wsDash.Cells(r, HC + 9).Formula = "=IF(" & txt & "<>"""","" ""," & nf & ")"
        End If
    Next k

    SetHelper R_SHOW, "Showing strip", "=" & ShowingFormula()
    SetHelper R_DONUT, "Doughnut centre total", "=" & SmartX("IFERROR(GETPIVOTDATA(" & Lit(hM1 & " ") & "," & aK & "),0)")
    SetHelper R_EXTRA, "Rows in the current filters", "=IFERROR(GETPIVOTDATA(" & Lit(hRecords & " ") & "," & aK & "),0)"
End Sub

Private Function ShowingFormula() As String
    ' "Showing:  Year: 2025   |   Month: All   |   Region: 3 selected"
    Dim i As Long, n As String, lab As String, f As String
    f = Lit(T("showing") & "  ")
    For i = 1 To gSlcCount
        lab = PvRange(wsPivot.PivotTables("PT_Slc" & i), 1, True, 5000)
        n = "COUNTA(" & lab & ")"
        If i > 1 Then f = f & "&" & Lit("   |   ")
        f = f & "&" & Lit(SlicerLabel(gSlcFields(i)) & ": ") & "&IF(" & n & ">=" & SlicerItems(gSlcFields(i)) & "," & _
            Lit(T("all")) & ",IF(" & n & "=1,INDEX(" & lab & ",1)&""""," & TF("n_sel", n) & "))"
    Next i
    If gSlcCount = 0 Then f = Lit(" ")
    ShowingFormula = f
End Function

Private Function NeutralNote(ByVal k As Long, ByVal labD1 As String) As String
    Select Case kKind(k)
        Case "share": NeutralNote = TF("leader_is", "INDEX(" & labD1 & ",1)&""""")
        Case "distinct": NeutralNote = Lit(T("distinct_note"))
        Case Else: NeutralNote = """ """
    End Select
End Function

' ---- header band ----
Private Sub DrawHeader()
    Dim shp As Shape
    Dim pill As String
    Set shp = AddCard(wsDash, "hdr_band", CANVAS_X, HDR_Y, CANVAS_W, HDR_H, F_HDR, ADJ_HDR, True)
    StyleShapeFill shp, F_HDR, F_HDR2
    If gStyle = "light" Then AddCard wsDash, "hdr_line", CANVAS_X + 12, HDR_Y + HDR_H - 4, CANVAS_W - 24, 3, C_PRIMARY, 0.5, False
    AddSvg wsDash, "img_hero", "hero", 1106, HDR_Y, 339, HDR_H
    Set shp = AddText(wsDash, "hdr_brand", gBrand1 & vbCr & gBrand2, 32, 30, 252, 68, 19, F_HT1, 2)
    On Error Resume Next
    shp.TextFrame2.TextRange.Paragraphs(2).Font.Fill.ForeColor.RGB = F_HT2
    Err.Clear
    On Error GoTo 0
    AddLineShape wsDash, "hdr_divider", 294, 32, 294, 96, F_HT2, 1.25, 0.5
    AddText wsDash, "hdr_title", gTitle, 302, 20, 787, 52, IIf(Len(gTitle) > 48, 24, 30), F_HT1, 1, "", msoAlignCenter
    Set shp = AddCard(wsDash, "hdr_pill", 508, 80, 375, 28, F_PILL, 0.5, False)
    shp.Fill.Transparency = F_PILLTR
    If gMaxDate > 0 Then
        pill = FmtMonth(gMinDate) & " " & ChrW(8211) & " " & FmtMonth(gMaxDate) & "   " & ChrW(183) & "   " & Format$(gRows, "#,##0") & " " & T("rows_word")
    Else
        pill = Format$(gRows, "#,##0") & " " & T("rows_word")
    End If
    SetShapeText shp, pill, 12.5, F_PILLT, 2, msoAlignCenter
    AddCard wsDash, "hdr_line1", 418, 93, 78, 3, C_ACCENT, 0.5, False
    AddCard wsDash, "hdr_line2", 895, 93, 78, 3, C_ACCENT, 0.5, False
End Sub

' ---- filter panel: slicers, buttons, notes ----
Private Sub DrawSidebarF()
    ' v5 sidebar of the Flagship design: the activity's 3D icon and the product name, the pages,
    ' the filters, then clear / refresh and a few words about the data
    Dim px As Single, py As Single, ph As Single, y As Single, ny As Single
    Dim shp As Shape
    Dim hero As Variant, caps As Variant, macs As Variant, icons As Variant
    Dim i As Long
    px = CANVAS_X: py = 10: ph = FL_BOTTOM - 10
    ' the sidebar stays solid so that the slicers sit flush on it
    Set shp = CardF("slc_panel", px, py, PANEL_W, ph)
    shp.Fill.Transparency = 0
    hero = HeroIcons()
    AddSvg wsDash, "ico_brand", CStr(hero(0)), px + 12, py + 12, 44, 44
    AddText wsDash, "brand_a", T("brand_a"), px + 62, py + 14, PANEL_W - 70, 22, 14, C_INK, 1
    AddText wsDash, "brand_b", T("brand_b"), px + 62, py + 35, PANEL_W - 70, 18, 10, C_INK2, 3
    ' pages
    caps = Array(T("nav_dash"), T("nav_sum"), T("nav_dq"), T("nav_data"))
    macs = Array("", "GoSummary", "GoQuality", "GoData")
    icons = Array("grid", "doc", "shield", "table")
    For i = 0 To 3
        ny = py + 70 + i * 36
        Set shp = AddCard(wsDash, "side_nav" & i, px + 10, ny, PANEL_W - 20, 30, C_CARD, 0.3, False)
        If i = 0 Then
            shp.Fill.ForeColor.RGB = Mix(C_CARD, C_PRIMARY, 0.18)
            shp.Line.Visible = msoTrue
            shp.Line.ForeColor.RGB = C_PRIMARY
            shp.Line.Weight = 1
            shp.Line.Transparency = 0.4
            AddSvg wsDash, "side_nav" & i & "_ico", CStr(icons(i)) & "~p", px + 22, ny + 6, 18, 18
            AddText wsDash, "side_nav" & i & "_txt", CStr(caps(i)), px + 48, ny, PANEL_W - 66, 30, 11, C_INK, 2
        Else
            shp.Fill.Transparency = 1
            shp.OnAction = CStr(macs(i))
            Set shp = AddSvg(wsDash, "side_nav" & i & "_ico", CStr(icons(i)) & "~m", px + 22, ny + 6, 18, 18)
            shp.OnAction = CStr(macs(i))
            Set shp = AddText(wsDash, "side_nav" & i & "_txt", CStr(caps(i)), px + 48, ny, PANEL_W - 66, 30, 11, C_INK2, 3)
            shp.OnAction = CStr(macs(i))
        End If
    Next i
    AddLineShape wsDash, "side_sep", px + 16, py + 222, px + PANEL_W - 16, py + 222, C_LINE, 0.75, 0
    Set shp = AddText(wsDash, "slc_title", UCase$(T("filters")), px + 16, py + 230, PANEL_W - 32, 22, 9.5, C_INK2, 2)
    On Error Resume Next
    If Not gAR Then shp.TextFrame2.TextRange.Font.Spacing = 1.4
    Err.Clear
    On Error GoTo 0
    y = BuildSlicers(px, py + 254)
    AddButton wsDash, "btn_reset", T("reset"), "ResetFilters", px + 10, y + 4, PANEL_W - 20, 32, C_SURF2, C_INK, C_LINE, "reset"
    Set shp = AddButton(wsDash, "btn_refresh", T("refresh"), "RefreshDashboard", px + 10, y + 44, PANEL_W - 20, 32, C_PRIMARY, C_WHITE, -1, "refresh")
    SigFill shp
    SigIcon "btn_refresh_ico"
    If py + ph - y - 96 > 40 Then
        Set shp = AddText(wsDash, "slc_about", AboutText(), px + 14, y + 88, PANEL_W - 28, py + ph - y - 96, 10, F_ABOUT, 3)
        shp.TextFrame2.VerticalAnchor = msoAnchorTop
        On Error Resume Next
        shp.TextFrame2.TextRange.Paragraphs(1).Font.Fill.ForeColor.RGB = F_ABOUTH
        shp.TextFrame2.TextRange.Paragraphs(1).Font.Name = gFontBold
        Err.Clear
        On Error GoTo 0
    End If
End Sub

Private Sub DrawFilterPanel()
    Dim px As Single, py As Single, ph As Single, y As Single
    Dim shp As Shape
    If IsFlagship() Then
        DrawSidebarF
        Exit Sub
    End If
    px = CANVAS_X
    If IsFlagship() Then
        py = FL_TOP
        ph = FL_BOTTOM - FL_TOP
    Else
        py = PANEL_Y
        ph = ROW3_Y + ROW3_H - PANEL_Y
    End If
    Set shp = AddCard(wsDash, "slc_panel", px, py, PANEL_W, ph, F_PANEL, ADJ_PANEL, Not IsFlagship())
    If F_PANELL >= 0 Then
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = F_PANELL
        shp.Line.Weight = 1
    End If
    AddSvg wsDash, "ico_panel", "search", px + 14, py + 10, 30, 30
    AddText wsDash, "slc_title", T("filters"), px + 52, py + 8, 150, 34, 16, F_PT, 2

    y = BuildSlicers(px, py + 50)

    AddButton wsDash, "btn_reset", T("reset"), "ResetFilters", px + 10, y + 4, 199, 30, C_ACCENT, OnColor(C_ACCENT), -1, "reset"
    AddButton wsDash, "btn_refresh", T("refresh"), "RefreshDashboard", px + 10, y + 42, 199, 30, C_PRIMARY, OnColor(C_PRIMARY), -1, "refresh"
    AddButton wsDash, "nav_GoSummary", T("nav_sum"), "GoSummary", px + 10, y + 84, 96, 28, F_NAV, F_NAVT, F_NAVL, "doc"
    AddButton wsDash, "nav_GoQuality", T("nav_dq"), "GoQuality", px + 113, y + 84, 96, 28, F_NAV, F_NAVT, F_NAVL, "shield"
    AddButton wsDash, "nav_GoData", T("nav_data"), "GoData", px + 10, y + 118, 96, 28, F_NAV, F_NAVT, F_NAVL, "table"
    AddButton wsDash, "btn_design", T("design"), "ShowDesigns", px + 113, y + 118, 96, 28, C_ACCENT_SOFT, C_HDARK, C_ACCENT, "gear"

    If py + ph - y - 166 > 40 Then
        Set shp = AddText(wsDash, "slc_about", AboutText(), px + 12, y + 158, PANEL_W - 24, py + ph - y - 166, 10.5, F_ABOUT, 3)
        shp.TextFrame2.VerticalAnchor = msoAnchorTop
        On Error Resume Next
        shp.TextFrame2.TextRange.Paragraphs(1).Font.Fill.ForeColor.RGB = F_ABOUTH
        shp.TextFrame2.TextRange.Paragraphs(1).Font.Name = gFontBold
        Err.Clear
        On Error GoTo 0
    End If
End Sub

Private Function AboutText() As String
    Dim s As String
    s = T("about") & vbCr & Format$(gRows, "#,##0") & " " & T("rows_word") & " - '" & gSrcName & "'"
    If gMaxDate > 0 Then s = s & vbCr & FmtDate(gMinDate) & " - " & FmtDate(gMaxDate)
    Select Case gMode
        Case "Y": s = s & vbCr & T("about_y")
        Case "Q": s = s & vbCr & T("about_q")
        Case "M": s = s & vbCr & T("about_m")
        Case Else: s = s & vbCr & T("about_n")
    End Select
    If gFmtA = "#,##0," Or gFmtB = "#,##0," Then s = s & vbCr & T("about_k")
    s = s & vbCr & T("about_main") & " " & hM1
    AboutText = s
End Function

Private Function MaxLabelLen(ByVal fieldName As String) As Long
    Dim c As Long, k As Long, L As Long
    c = ColOf(fieldName)
    If c = 0 Then
        MaxLabelLen = 10
        Exit Function
    End If
    For k = 2 To gRows + 1
        L = Len(CStr(gData(k, c)))
        If L > MaxLabelLen Then MaxLabelLen = L
        If k > 5000 Then Exit For
    Next k
End Function

Private Function BuildSlicers(ByVal px As Single, ByVal y0 As Single) As Single
    Dim sc As SlicerCache
    Dim sl As Slicer
    Dim pt As PivotTable, ptSrc As PivotTable
    Dim i As Long, j As Long, nItems As Long, nCols As Long, L As Long
    Dim y As Single, avail As Single, totNeed As Single
    Dim hts(1 To 4) As Single, cols(1 To 4) As Long
    Dim skip As Boolean
    Dim tmShp As Shape

    CreateSlicerStyle
    Set ptSrc = wsPivot.PivotTables(PT_KPI)
    ' connecting a slicer refreshes every pivot table: hold the updates until all slicers are in place
    On Error Resume Next
    For Each pt In wsPivot.PivotTables
        pt.ManualUpdate = True
    Next pt
    Err.Clear
    On Error GoTo 0
    totNeed = 0
    For i = 1 To gSlcCount
        nItems = SlicerItems(gSlcFields(i))
        L = MaxLabelLen(gSlcFields(i))
        ' columns chosen so that no item text is cut (panel width 199 pt)
        If L <= 4 Then
            nCols = 4
        ElseIf L <= 7 Then
            nCols = 3
        ElseIf L <= 11 Then
            nCols = 2
        Else
            nCols = 1
        End If
        If nCols > nItems Then nCols = nItems
        If nCols < 1 Then nCols = 1
        cols(i) = nCols
        hts(i) = ((nItems + nCols - 1) \ nCols) * 28 + 10
        If hts(i) < 36 Then hts(i) = 36
        totNeed = totNeed + hts(i)
    Next i
    If IsFlagship() Then avail = FL_BOTTOM - 10 - 254 - 200 - 42 * gSlcCount Else avail = 590 - 42 * gSlcCount
    If totNeed > avail And totNeed > 0 Then
        For i = 1 To gSlcCount
            hts(i) = hts(i) * avail / totNeed
            If hts(i) < 64 Then hts(i) = 64
        Next i
    End If

    y = y0
    For i = 1 To gSlcCount
        AddSvg wsDash, "ico_slc" & i, gSlcIcons(i), px + 12, y + 2, 24, 24
        AddText wsDash, "lbl_slc" & i, SlicerLabel(gSlcFields(i)), px + 42, y, 134, 28, 12.5, F_PT, 2
        AddClearButton i, px + PANEL_W - 38, y + 3
        If IsFlagship() And i = TimeSlicerIndex() Then
            ' v7 time machine: plays this filter month by month
            Set tmShp = AddSvg(wsDash, "tm_play", "play", px + PANEL_W - 68, y + 1, 26, 26)
            If Not tmShp Is Nothing Then
                tmShp.OnAction = "TimeMachine"
            End If
        End If
        On Error Resume Next
        ThisWorkbook.SlicerCaches(SLC_PREFIX & i).Delete
        Err.Clear
        On Error GoTo 0
        Set sc = ThisWorkbook.SlicerCaches.Add2(ptSrc, gSlcFields(i), SLC_PREFIX & i)
        For Each pt In wsPivot.PivotTables
            skip = (pt.Name = ptSrc.Name Or pt.Name = PT_ALL)
            If i = 1 And gMode <> "N" And pt.Name = PT_CMP Then skip = True
            For j = 1 To gSlcCount
                If j <> i And pt.Name = "PT_Slc" & j Then skip = True
            Next j
            If Not skip Then sc.PivotTables.AddPivotTable pt
        Next pt
        Set sl = sc.Slicers.Add(wsDash, , "sl_" & i, ChrW(8203), y + 30, px + 10, PANEL_W - 20, hts(i))
        On Error Resume Next
        sl.Shape.Placement = xlFreeFloating
        sl.DisplayHeader = False
        sl.RowHeight = 24
        sl.NumberOfColumns = cols(i)
        sl.Style = STYLE_SLICER
        If Err.Number <> 0 Then
            Err.Clear
            sl.Style = "SlicerStyleLight1"
        End If
        Err.Clear
        On Error GoTo 0
        If i = 1 And gMode <> "N" Then SelectOnlyItem sc, gCurPer
        y = y + 30 + hts(i) + 12
    Next i
    On Error Resume Next
    For Each pt In wsPivot.PivotTables
        pt.ManualUpdate = False
    Next pt
    Err.Clear
    On Error GoTo 0
    BuildSlicers = y
End Function

Private Function SlicerLabel(ByVal fieldName As String) As String
    If fieldName = hYear And Len(hYear) > 0 Then
        SlicerLabel = T("lbl_year")
    ElseIf fieldName = hQtr And Len(hQtr) > 0 Then
        SlicerLabel = T("lbl_qtr")
    ElseIf fieldName = hMLabel And Len(hMLabel) > 0 Then
        SlicerLabel = T("lbl_month")
    Else
        SlicerLabel = ShortText(fieldName, 22)
    End If
End Function

Private Sub SelectOnlyItem(ByVal sc As SlicerCache, ByVal itemName As String)
    Dim si As SlicerItem
    Dim found As Boolean
    On Error Resume Next
    For Each si In sc.SlicerItems
        If si.Name = itemName Then found = True
    Next si
    If Not found Then Exit Sub
    For Each si In sc.SlicerItems
        If si.Name = itemName Then si.Selected = True
    Next si
    For Each si In sc.SlicerItems
        If si.Name <> itemName Then si.Selected = False
    Next si
    Err.Clear
End Sub

Private Sub CreateSlicerStyle()
    Dim ts As TableStyle
    Dim el As Variant
    On Error Resume Next
    Set ts = ThisWorkbook.TableStyles(STYLE_SLICER)
    Err.Clear
    If ts Is Nothing Then Set ts = ThisWorkbook.TableStyles("SlicerStyleLight1").Duplicate(STYLE_SLICER)
    Err.Clear
    If ts Is Nothing Then Exit Sub
    With ts.TableStyleElements(XS_WHOLE)
        .Interior.Color = F_PANEL
        .Font.Color = F_PT
        .Font.Bold = True
    End With
    With ts.TableStyleElements(XS_HEADER)
        .Interior.Color = F_PANEL
        .Font.Color = F_PT
        .Font.Bold = True
    End With
    With ts.TableStyleElements(XS_SEL_DATA)
        .Interior.Color = F_SEL
        .Font.Color = F_SELT
        .Font.Bold = True
    End With
    With ts.TableStyleElements(XS_UNSEL_DATA)
        .Interior.Color = F_UNSEL
        .Font.Color = F_UNSELT
        .Font.Bold = True
    End With
    With ts.TableStyleElements(XS_SEL_NODATA)
        .Interior.Color = Mix(F_SEL, F_PANEL, 0.6)
        .Font.Color = F_UNSELT
    End With
    With ts.TableStyleElements(XS_UNSEL_NODATA)
        .Interior.Color = Mix(F_UNSEL, F_PANEL, 0.5)
        .Font.Color = Mix(F_UNSELT, F_PANEL, 0.4)
    End With
    With ts.TableStyleElements(XS_HOV_SEL)
        .Interior.Color = C_ACCENT
        .Font.Color = C_TEXT
        .Font.Bold = True
    End With
    With ts.TableStyleElements(XS_HOV_UNSEL)
        .Interior.Color = C_ACCENT
        .Font.Color = C_TEXT
        .Font.Bold = True
    End With
    ' no default blue item borders: every element gets a border in the panel colour
    For Each el In Array(XS_WHOLE, XS_HEADER, XS_SEL_DATA, XS_UNSEL_DATA, XS_SEL_NODATA, XS_UNSEL_NODATA, XS_HOV_SEL, XS_HOV_UNSEL)
        ts.TableStyleElements(el).Borders.Color = F_PANEL
    Next el
    Err.Clear
End Sub

Private Sub AddClearButton(ByVal i As Long, ByVal x As Single, ByVal y As Single)
    ' small x button that clears one slicer (the slicer header with its own button is hidden)
    Dim shp As Shape
    Set shp = AddCard(wsDash, "clr_slc" & i, x, y, 26, 22, F_PANEL, 0.5, False)
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = F_PX
    shp.Line.Weight = 1
    SetShapeText shp, ChrW(215), 12, F_PX, 2, msoAlignCenter
    shp.TextFrame2.MarginLeft = 0
    shp.TextFrame2.MarginRight = 0
    shp.OnAction = "ClearOneFilter"
End Sub

Private Function ShortText(ByVal s As String, ByVal n As Long) As String
    If Len(s) > n Then ShortText = Left$(s, n - 2) & ".." Else ShortText = s
End Function

' ---- KPI cards ----
Private Sub DrawKpiCards()
    Dim k As Long, r As Long
    Dim x As Single, y As Single
    Dim barClr As Long
    Dim co As ChartObject
    For k = 0 To 5
        x = MAIN_X + k * KPI_STEP
        y = KPI_Y
        r = R_KPI + k
        If kPol(k) < 0 Then barClr = C_BAD Else barClr = C_PRIMARY
        AddCard wsDash, "kpi" & (k + 1) & "_card", x, y, KPI_W, KPI_H, C_WHITE, ADJ_CARD, True
        AddCard wsDash, "kpi" & (k + 1) & "_bar", x + 14, y, KPI_W - 28, 4, barClr, 0.5, False
        AddText wsDash, "kpi" & (k + 1) & "_title", ShortText(kTitle(k), 26), x + 10, y + 10, 132, 22, 11.5, C_SUB, 2
        AddText wsDash, "kpi" & (k + 1) & "_value", "", x + 10, y + 32, 132, 32, 24, C_HDARK, 2, "=" & Adr(r, HC + 2)
        AddSvg wsDash, "ico_kpi" & (k + 1), kIcon(k), x + 144, y + 12, 38, 38
        If HasSpark(k) Then
            Set co = wsDash.ChartObjects.Add(x + 8, y + 64, KPI_W - 16, 26)
            co.Name = "spark_" & k & IIf(kPol(k) < 0, "_n", "_p")
            co.Placement = xlFreeFloating
            co.Chart.SetSourceData wsPivot.PivotTables("PT_Spark" & k).TableRange1
            co.Chart.ChartType = xlLine
            StyleSpark co, kPol(k)
        End If
        AddCard wsDash, "kpi" & (k + 1) & "_chip", x + 10, y + 93, KPI_W - 20, 19, C_CHIP, 0.5, False
        AddText wsDash, "kpi" & (k + 1) & "_good", "", x + 14, y + 93, KPI_W - 28, 19, 10, C_GOOD, 2, "=" & Adr(r, HC + 7)
        AddText wsDash, "kpi" & (k + 1) & "_bad", "", x + 14, y + 93, KPI_W - 28, 19, 10, C_BAD, 2, "=" & Adr(r, HC + 8)
        AddText wsDash, "kpi" & (k + 1) & "_neutral", "", x + 14, y + 93, KPI_W - 28, 19, 10, C_GREY, 2, "=" & Adr(r, HC + 9)
    Next k
End Sub

' ---- chart cards (slots A-E) ----
Private Sub DrawCardFrame(ByVal key As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                          ByVal h As Single, ByVal titleText As String, ByVal iconName As String, _
                          Optional ByVal withTag As Boolean = False)
    Dim tw As Single
    AddCard wsDash, "card_" & key, x, y, w, h, C_WHITE, ADJ_CARD, True
    AddSvg wsDash, "ico_card_" & key, iconName, x + 16, y + 10, 30, 30
    tw = 0
    If withTag And gMode <> "N" Then tw = 70
    AddText wsDash, "card_" & key & "_title", ShortText(titleText, CLng((w - 80 - tw) / 7.4)), x + 56, y + 8, w - 70 - tw, 34, 14, C_HDARK, 2
    If tw > 0 Then
        AddCard wsDash, "card_" & key & "_tagbg", x + w - 16 - tw + 8, y + 15, tw - 8, 20, C_TINT, 0.5, False
        AddText wsDash, "card_" & key & "_tag", "", x + w - 16 - tw + 8, y + 15, tw - 8, 20, 10, C_PRIMARY, 2, "=" & Adr(R_SET + 2, HC + 1), msoAlignCenter
    End If
    AddCard wsDash, "card_" & key & "_sep", x + 14, y + 48, w - 28, 1, C_TINT, 0, False
End Sub

Private Sub DrawChartCards()
    Dim slots As Variant, xs As Variant, ys As Variant, ws As Variant, hs As Variant
    Dim titles As Variant, icons As Variant, pts As Variant, types As Variant
    Dim i As Long, cx As Single, cy As Single
    Dim co As ChartObject
    Dim pt As PivotTable
    Dim iconB As String, iconC As String, iconE As String

    If Len(gTrendField) > 0 Then iconB = "calendar" Else iconB = DimIcon(hDim2)
    If gHasC Then iconC = "alert" Else iconC = DimIcon(gCDim)
    If gEByPeriod Then iconE = "chartup" Else iconE = "tag"
    slots = Array("A", "B", "C", "D", "E")
    xs = Array(MAIN_X, SLOT_B_X, MAIN_X, MAIN_X + CARD3_STEP, MAIN_X + 2 * CARD3_STEP)
    ys = Array(ROW1_Y, ROW1_Y, ROW2_Y, ROW2_Y, ROW2_Y)
    ws = Array(SLOT_A_W, SLOT_B_W, CARD3_W, CARD3_W, CARD3_W)
    hs = Array(ROW1_H, ROW1_H, ROW2_H, ROW2_H, ROW2_H)
    titles = Array(gTitleA, gTitleB, gTitleC, gTitleD, gTitleE)
    icons = Array(DimIcon(hDim1), iconB, iconC, "folder", iconE)
    pts = Array(PT_A, PT_B, PT_C, PT_D, PT_E)
    types = Array(xlBarClustered, xlColumnClustered, xlBarClustered, xlDoughnut, IIf(gEByPeriod, xlColumnClustered, xlBarClustered))

    For i = 0 To 4
        DrawCardFrame CStr(slots(i)), CSng(xs(i)), CSng(ys(i)), CSng(ws(i)), CSng(hs(i)), CStr(titles(i)), CStr(icons(i)), True
        Set pt = wsPivot.PivotTables(CStr(pts(i)))
        Set co = wsDash.ChartObjects.Add(CSng(xs(i)) + 6, CSng(ys(i)) + 52, CSng(ws(i)) - 12, CSng(hs(i)) - 58)
        co.Name = "chart_" & slots(i)
        co.Placement = xlFreeFloating
        co.Chart.SetSourceData pt.TableRange1
        co.Chart.ChartType = types(i)
        StyleChart co, CStr(slots(i))
    Next i

    ' doughnut centre total (Slot D): centre of the 160 pt plot area
    cx = MAIN_X + CARD3_STEP + CARD3_W / 2
    cy = ROW2_Y + 52 + 6 + 80
    AddText wsDash, "donut_total", "", cx - 45, cy - 14, 90, 22, 13.5, C_HDARK, 2, "=" & Adr(R_DONUT, HC + 1), msoAlignCenter
    AddText wsDash, "donut_unit", ShortText(gUnitDonut, 14), cx - 40, cy + 7, 80, 14, 8.5, C_GREY, 2, "", msoAlignCenter
End Sub

Private Sub DrawFooter()
    AddText wsDash, "footer_note", T("footer"), CANVAS_X, ROW3_Y + ROW3_H + 6, CANVAS_W, 20, 10.5, C_GREY, 2
End Sub

' ---- chart styling (one routine, re-applied by RefreshDashboard) ----
Private Sub GradFill(ByVal ff As FillFormat, ByVal c1 As Long, ByVal c2 As Long, ByVal alongX As Boolean)
    ff.Visible = msoTrue
    ff.ForeColor.RGB = c1
    ff.BackColor.RGB = c2
    If alongX Then
        ff.TwoColorGradient msoGradientVertical, 1
    Else
        ff.TwoColorGradient msoGradientHorizontal, 1
    End If
    ff.ForeColor.RGB = c1
    ff.BackColor.RGB = c2
End Sub

Private Sub StyleLabels(ByVal ser As Series, ByVal fmt As String, ByVal clr As Long, ByVal sz As Single, ByVal pos As Long)
    ser.HasDataLabels = True
    With ser.DataLabels
        .NumberFormat = fmt
        .Position = pos
        .Format.TextFrame2.TextRange.Font.Size = sz
        .Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = clr
        .Format.TextFrame2.TextRange.Font.Name = gFontBold
        If gFontFallback Then .Format.TextFrame2.TextRange.Font.Bold = msoTrue
    End With
End Sub

Private Sub HideValueAxis(ByVal ch As Chart)
    ch.Axes(xlValue).HasMajorGridlines = False
    ch.Axes(xlValue).HasMinorGridlines = False
    ch.HasAxis(xlValue, xlPrimary) = False
End Sub

Private Sub StyleCategoryAxis(ByVal ch As Chart, ByVal reverseOrder As Boolean)
    With ch.Axes(xlCategory)
        .ReversePlotOrder = reverseOrder
        .MajorTickMark = xlNone
        .Format.Line.Visible = msoTrue
        .Format.Line.ForeColor.RGB = C_LINE
        .TickLabels.Font.Size = 10
        .TickLabels.Font.Bold = True
        .TickLabels.Font.Color = C_INK
    End With
End Sub

Private Sub StyleChart(ByVal co As ChartObject, ByVal slot As String)
    Dim ch As Chart
    Dim ser As Series
    Dim i As Long, p As Long
    Dim manyPts As Boolean
    On Error Resume Next
    Set ch = co.Chart
    ch.ShowAllFieldButtons = False
    ch.ChartArea.Format.Fill.Visible = msoFalse
    ch.ChartArea.Format.Line.Visible = msoFalse
    ch.PlotArea.Format.Fill.Visible = msoFalse
    ch.PlotArea.Format.Line.Visible = msoFalse
    With ch.ChartArea.Format.TextFrame2.TextRange.Font
        .Name = gFontBold
        .Size = 10
        .Fill.ForeColor.RGB = C_INK
        If gFontFallback Then .Bold = msoTrue
    End With

    Select Case slot
        Case "A", "C"
            ch.ChartType = xlBarClustered
            ch.HasLegend = False
            HideValueAxis ch
            StyleCategoryAxis ch, True
            Set ser = ch.SeriesCollection(1)
            If slot = "A" Then
                GradFill ser.Format.Fill, C_PRIMARY, C_PRIMARY_LT, True
                StyleLabels ser, gFmtA, C_INK, 10, xlLabelPositionOutsideEnd
                ch.ChartGroups(1).GapWidth = 60
            ElseIf gHasC Then
                GradFill ser.Format.Fill, C_BAD, C_BAD_LT, True
                StyleLabels ser, gFmtC, C_BAD, 10, xlLabelPositionOutsideEnd
                ch.ChartGroups(1).GapWidth = 70
            Else
                GradFill ser.Format.Fill, C_ACCENT, C_ACCENT_SOFT, True
                StyleLabels ser, gFmtC, C_INK, 10, xlLabelPositionOutsideEnd
                ch.ChartGroups(1).GapWidth = 70
            End If
            ser.Format.Line.Visible = msoFalse

        Case "B"
            ch.HasLegend = (ch.SeriesCollection.Count >= 2)
            If ch.HasLegend Then
                ch.Legend.Position = xlLegendPositionBottom
                ch.Legend.Format.TextFrame2.TextRange.Font.Size = 10
            End If
            Set ser = ch.SeriesCollection(1)
            ser.ChartType = xlColumnClustered
            GradFill ser.Format.Fill, C_PRIMARY, C_PRIMARY_LT, False
            ser.Format.Line.Visible = msoFalse
            manyPts = (ser.Points.Count > 14)
            If manyPts Then
                ser.HasDataLabels = False
            Else
                StyleLabels ser, gFmtB, C_WHITE, 10, xlLabelPositionInsideBase
            End If
            ch.ChartGroups(1).GapWidth = 60
            If ch.SeriesCollection.Count >= 2 Then
                ' the second measure is a line on its own scale, so it never sits flat on the columns
                Set ser = ch.SeriesCollection(2)
                ser.AxisGroup = xlSecondary
                ser.ChartType = xlLineMarkers
                ser.AxisGroup = xlSecondary
                ch.HasAxis(xlValue, xlSecondary) = True
                With ch.Axes(xlValue, xlSecondary)
                    .MinimumScaleIsAuto = True
                    .MaximumScaleIsAuto = True
                    .TickLabelPosition = xlTickLabelPositionNone
                    .MajorTickMark = xlNone
                    .HasMajorGridlines = False
                    .Format.Line.Visible = msoFalse
                End With
                ser.Format.Line.Visible = msoTrue
                ser.Format.Line.ForeColor.RGB = C_ACCENT
                ser.Format.Line.Weight = 2.5
                ser.MarkerStyle = xlMarkerStyleCircle
                ser.MarkerSize = 7
                ser.MarkerBackgroundColor = C_CARD
                ser.MarkerForegroundColor = C_ACCENT
                If manyPts Then
                    ser.HasDataLabels = False
                    ser.MarkerSize = 5
                Else
                    StyleLabels ser, gFmtB2, IIf(IsFlagship(), C_ACCENT, Mix(C_ACCENT, C_HDARK, 0.4)), 10, xlLabelPositionAbove
                End If
            End If
            With ch.Axes(xlValue)
                .HasMajorGridlines = True
                .MajorGridlines.Format.Line.ForeColor.RGB = C_LINE
                .MajorGridlines.Format.Line.Weight = 0.75
                .Format.Line.Visible = msoFalse
                .TickLabels.Font.Size = 10
                .TickLabels.Font.Color = C_INK2
                .TickLabels.NumberFormat = gFmtB
                .MajorTickMark = xlNone
            End With
            StyleCategoryAxis ch, False

        Case "D"
            ch.HasLegend = True
            ch.Legend.Position = xlLegendPositionBottom
            ch.Legend.Format.TextFrame2.TextRange.Font.Size = 10
            ch.ChartGroups(1).DoughnutHoleSize = 64
            Set ser = ch.SeriesCollection(1)
            For p = 1 To ser.Points.Count
                ser.Points(p).Format.Fill.Visible = msoTrue
                ser.Points(p).Format.Fill.Solid
                ser.Points(p).Format.Fill.ForeColor.RGB = Pal(p)
                ser.Points(p).Format.Line.Visible = msoTrue
                ser.Points(p).Format.Line.ForeColor.RGB = C_CARD
                ser.Points(p).Format.Line.Weight = 2
            Next p
            ser.HasDataLabels = True
            With ser.DataLabels
                .ShowValue = False
                .ShowCategoryName = False
                .ShowSeriesName = False
                .ShowPercentage = True
                .NumberFormat = FMT_DONUT_PCT
                .Format.TextFrame2.TextRange.Font.Size = 10
                .Format.TextFrame2.TextRange.Font.Bold = msoTrue
                .Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = C_WHITE
            End With
            ch.PlotArea.Width = 160
            ch.PlotArea.Height = 160
            ch.PlotArea.Top = 6
            ch.PlotArea.Left = (co.Width - 160) / 2

        Case "E"
            ch.HasLegend = (ch.SeriesCollection.Count >= 2)
            If ch.HasLegend Then
                ch.Legend.Position = xlLegendPositionBottom
                ch.Legend.Format.TextFrame2.TextRange.Font.Size = 10
            End If
            HideValueAxis ch
            If gEByPeriod Then
                ch.ChartType = xlColumnClustered
                StyleCategoryAxis ch, False
            Else
                ch.ChartType = xlBarClustered
                StyleCategoryAxis ch, True
            End If
            ch.ChartGroups(1).GapWidth = 50
            For i = 1 To ch.SeriesCollection.Count
                Set ser = ch.SeriesCollection(i)
                ser.Format.Fill.Visible = msoTrue
                ser.Format.Fill.Solid
                ser.Format.Line.Visible = msoFalse
                If i = 1 Then
                    ser.Format.Fill.ForeColor.RGB = C_PRIMARY
                    StyleLabels ser, gFmtE, C_PRIMARY, 10, xlLabelPositionOutsideEnd
                Else
                    ser.Format.Fill.ForeColor.RGB = C_ACCENT
                    StyleLabels ser, gFmtE, C_INK, 10, xlLabelPositionOutsideEnd
                End If
            Next i
    End Select
    ' v4: the executive finish of the Flagship design on top of the shared styling
    If IsFlagship() Then ExecChart co, slot
    ' Excel adds a "Total" title to one-series pivot charts: remove it last
    NoChartTitle ch
    Err.Clear
End Sub
Private Sub ExecChart(ByVal co As ChartObject, ByVal slot As String)
    ' v4 executive charts (run after StyleChart on every build, refresh and recolour):
    ' flat or fading fills, quiet axes, dashed guides, thin ring, figures in the number font
    Dim ch As Chart
    Dim ser As Series
    Dim i As Long, p As Long
    On Error Resume Next
    Set ch = co.Chart
    With ch.ChartArea.Format.TextFrame2.TextRange.Font
        .Name = gFontMed
        .Bold = msoFalse
        .Size = 9.5
        .Fill.ForeColor.RGB = C_INK2
    End With
    If ch.HasLegend Then
        With ch.Legend.Format.TextFrame2.TextRange.Font
            .Name = gFontMed
            .Size = 9.5
            .Fill.ForeColor.RGB = C_INK2
        End With
    End If
    If slot <> "D" Then
        With ch.Axes(xlCategory)
            .TickLabels.Font.Name = gFontMed
            .TickLabels.Font.Size = 9.5
            .TickLabels.Font.Bold = False
            .TickLabels.Font.Color = C_INK2
            .Format.Line.Visible = msoTrue
            .Format.Line.ForeColor.RGB = C_LINE
            .Format.Line.Weight = 0.75
        End With
    End If
    Select Case slot
        Case "A", "C"
            Set ser = ch.SeriesCollection(1)
            If slot = "A" Then
                ' one colour per item (each item keeps its colour when the slicers change)
                For p = 1 To ser.Points.Count
                    SolidFill ser.Points(p).Format.Fill, Pal(p)
                Next p
                ExecLabels ser, C_INK
            ElseIf gHasC Then
                SolidFill ser.Format.Fill, C_BAD
                ExecLabels ser, C_BAD
            Else
                For p = 1 To ser.Points.Count
                    SolidFill ser.Points(p).Format.Fill, Pal(p + 2)
                Next p
                ExecLabels ser, C_INK
            End If
            ser.Format.Line.Visible = msoFalse
            ch.ChartGroups(1).GapWidth = 85
        Case "B"
            Set ser = ch.SeriesCollection(1)
            FadeFill ser.Format.Fill, C_PRIMARY, 0.55
            ser.Format.Line.Visible = msoFalse
            ch.ChartGroups(1).GapWidth = 70
            If ch.SeriesCollection.Count >= 2 Then
                ' with a second line the guides carry the scale: no figures on the columns, no clash
                ser.HasDataLabels = False
            ElseIf ser.Points.Count <= 14 Then
                ser.HasDataLabels = True
                ser.DataLabels.NumberFormat = gFmtB
                ser.DataLabels.Position = xlLabelPositionOutsideEnd
                ExecLabels ser, C_INK2
            End If
            With ch.Axes(xlValue)
                .HasMajorGridlines = True
                .MajorGridlines.Format.Line.ForeColor.RGB = C_LINE
                .MajorGridlines.Format.Line.Weight = 0.5
                .MajorGridlines.Format.Line.DashStyle = msoLineDash
                .TickLabels.Font.Name = gFontNum
                .TickLabels.Font.Size = 9
                .TickLabels.Font.Color = C_INK2
            End With
            If ch.SeriesCollection.Count >= 2 Then
                Set ser = ch.SeriesCollection(2)
                ser.Smooth = True
                ser.Format.Line.Visible = msoTrue
                ser.Format.Line.ForeColor.RGB = C_ACCENT
                ser.Format.Line.Weight = 2.25
                ser.MarkerStyle = xlMarkerStyleCircle
                If ser.Points.Count > 14 Then ser.MarkerSize = 4 Else ser.MarkerSize = 6
                ser.MarkerBackgroundColor = C_CARD
                ser.MarkerForegroundColor = C_ACCENT
                If ser.HasDataLabels Then ExecLabels ser, C_ACCENT
            End If
        Case "D"
            ch.ChartGroups(1).DoughnutHoleSize = 70
            Set ser = ch.SeriesCollection(1)
            For p = 1 To ser.Points.Count
                ser.Points(p).Format.Line.Visible = msoTrue
                ser.Points(p).Format.Line.ForeColor.RGB = C_CARD
                ser.Points(p).Format.Line.Weight = 2.5
                With ser.Points(p).DataLabel.Format.TextFrame2.TextRange.Font
                    .Name = gFontNum
                    .Size = 9
                    .Fill.ForeColor.RGB = OnColor(Pal(p))
                End With
            Next p
        Case "E"
            For i = 1 To ch.SeriesCollection.Count
                Set ser = ch.SeriesCollection(i)
                If ch.SeriesCollection.Count = 1 And Not gEByPeriod Then
                    ' items: one colour each
                    For p = 1 To ser.Points.Count
                        SolidFill ser.Points(p).Format.Fill, Pal(p + 4)
                    Next p
                    ExecLabels ser, C_INK
                ElseIf i = 1 Then
                    SolidFill ser.Format.Fill, C_PRIMARY
                    ExecLabels ser, C_INK
                Else
                    SolidFill ser.Format.Fill, C_DN3
                    ExecLabels ser, C_INK2
                End If
                ser.Format.Line.Visible = msoFalse
            Next i
            ch.ChartGroups(1).GapWidth = 60
    End Select
    Err.Clear
End Sub
Private Sub SolidFill(ByVal ff As FillFormat, ByVal clr As Long)
    ff.Visible = msoTrue
    ff.Solid
    ff.ForeColor.RGB = clr
    ff.Transparency = 0
End Sub
Private Sub FadeFill(ByVal ff As FillFormat, ByVal clr As Long, ByVal footTransp As Single)
    ' one colour fading downwards: full at the top of the column, lighter at its foot
    ' (a plain fill when this Excel cannot set gradient stops)
    Dim i As Long
    On Error Resume Next
    ff.Visible = msoTrue
    ff.ForeColor.RGB = clr
    ff.BackColor.RGB = clr
    ff.TwoColorGradient msoGradientHorizontal, 1
    For i = 1 To ff.GradientStops.Count
        ff.GradientStops(i).Color.RGB = clr
        If ff.GradientStops(i).Position < 0.5 Then
            ff.GradientStops(i).Transparency = 0
        Else
            ff.GradientStops(i).Transparency = footTransp
        End If
    Next i
    If Err.Number <> 0 Then
        Err.Clear
        ff.Solid
        ff.ForeColor.RGB = clr
    End If
    Err.Clear
End Sub
Private Sub ExecLabels(ByVal ser As Series, ByVal clr As Long)
    ' data labels of the executive charts: figures in the number font, one quiet size
    On Error Resume Next
    If Not ser.HasDataLabels Then Exit Sub
    With ser.DataLabels.Format.TextFrame2.TextRange.Font
        .Name = gFontNum
        .Bold = msoFalse
        .Size = 9.5
        .Fill.ForeColor.RGB = clr
    End With
    Err.Clear
End Sub

Private Sub FormatAllCharts()
    Dim slot As Variant
    Dim co As ChartObject
    For Each slot In Array("A", "B", "C", "D", "E")
        Set co = Nothing
        On Error Resume Next
        Set co = wsDash.ChartObjects("chart_" & slot)
        Err.Clear
        On Error GoTo 0
        If Not co Is Nothing Then StyleChart co, CStr(slot)
    Next slot
    ' Flagship story card: this period against the same months before
    Set co = Nothing
    On Error Resume Next
    Set co = wsDash.ChartObjects("chart_cmp")
    Err.Clear
    On Error GoTo 0
    If Not co Is Nothing Then StyleCmpChart co
    For Each co In wsDash.ChartObjects
        If Left$(co.Name, 6) = "spark_" Then StyleSpark co, IIf(Right$(co.Name, 2) = "_n", -1, 1)
        If Left$(co.Name, 4) = "pro_" Then ProStyle co
    Next co
End Sub

Private Function Pal(ByVal i As Long) As Long
    ' series colour number i: 8 varied colours in the Flagship design, 6 in the classic styles
    If IsFlagship() Then
        Select Case ((i - 1) Mod 8) + 1
            Case 1: Pal = C_PRIMARY
            Case 2: Pal = C_ACCENT
            Case 3: Pal = C_DN3
            Case 4: Pal = C_DN4
            Case 5: Pal = C_DN5
            Case 6: Pal = C_DN6
            Case 7: Pal = FlagSeries(gAccent, (gColors = "day"), 5)
            Case Else: Pal = FlagSeries(gAccent, (gColors = "day"), 6)
        End Select
        Exit Function
    End If
    Select Case ((i - 1) Mod 6) + 1
        Case 1: Pal = C_PRIMARY
        Case 2: Pal = C_ACCENT
        Case 3: Pal = C_DN3
        Case 4: Pal = C_DN4
        Case 5: Pal = C_DN5
        Case Else: Pal = C_DN6
    End Select
End Function

Private Sub DrawStrip()
    Dim shp As Shape
    Dim w As Single, note As String
    w = CANVAS_X + CANVAS_W - MAIN_X
    AddCard wsDash, "strip_bg", MAIN_X, STRIP_Y, w, 30, C_WHITE, 0.5, False
    AddText wsDash, "strip_text", "", MAIN_X + 14, STRIP_Y + 3, w * 0.55, 24, 10.5, C_HDARK, 2, "=" & Adr(R_SHOW, HC + 1)
    Select Case gMode
        Case "Y": note = T("about_y")
        Case "Q": note = T("about_q")
        Case "M": note = T("about_m")
        Case Else: note = T("about_n")
    End Select
    Set shp = AddText(wsDash, "strip_note", note, MAIN_X + w * 0.55, STRIP_Y + 3, w * 0.45 - 260, 24, 10, C_GREY, 3, "", AlignEnd())
    AddButton wsDash, "btn_lang", IIf(gAR, T("lang_en_name"), T("lang_ar_name")), "ToggleLanguage", _
        MAIN_X + w - 156 - 88, STRIP_Y + 3, 82, 24, C_WHITE, C_HDARK, C_TINT, ""
    AddButton wsDash, "btn_design2", T("dsg_title"), "ShowDesigns", MAIN_X + w - 156, STRIP_Y + 3, 150, 24, C_PRIMARY, C_WHITE, -1, "gear"
End Sub

Private Sub StyleSpark(ByVal co As ChartObject, ByVal pol As Long)
    Dim ch As Chart
    Dim ser As Series
    On Error Resume Next
    Set ch = co.Chart
    ch.ShowAllFieldButtons = False
    ch.HasLegend = False
    ch.HasAxis(xlCategory, xlPrimary) = False
    ch.HasAxis(xlValue, xlPrimary) = False
    ch.Axes(xlValue).HasMajorGridlines = False
    ch.ChartArea.Format.Fill.Visible = msoFalse
    ch.ChartArea.Format.Line.Visible = msoFalse
    ch.PlotArea.Format.Fill.Visible = msoFalse
    ch.PlotArea.Format.Line.Visible = msoFalse
    ch.PlotArea.InsideLeft = 2
    ch.PlotArea.InsideTop = 2
    ch.PlotArea.InsideWidth = co.Width - 4
    ch.PlotArea.InsideHeight = co.Height - 4
    Set ser = ch.SeriesCollection(1)
    ser.HasDataLabels = False
    ser.MarkerStyle = xlMarkerStyleNone
    ser.Format.Line.Visible = msoTrue
    If pol < 0 Then
        ser.Format.Line.ForeColor.RGB = C_BAD
    ElseIf IsFlagship() Then
        ser.Format.Line.ForeColor.RGB = Pal(Val(Mid$(co.Name, 7)) + 1)
    Else
        ser.Format.Line.ForeColor.RGB = C_PRIMARY
    End If
    ser.Format.Line.Weight = IIf(IsFlagship(), 2, 1.75)
    NoChartTitle ch
    Err.Clear
End Sub

Private Sub NoChartTitle(ByVal ch As Chart)
    On Error Resume Next
    ch.HasTitle = True
    ch.ChartTitle.Delete
    ch.HasTitle = False
    ch.SetElement msoElementChartTitleNone
    Err.Clear
End Sub

' ==========================================================================
' STAGE 5 - INSIGHTS, ALERTS, TOP / BOTTOM 5
' ==========================================================================
Private Sub BuildInsights()
    Dim labD1 As String, valD1 As String, labD2 As String, valD2 As String
    Dim labB As String, valB As String, labT As String, valT As String
    Dim f As String, noData As String, n1 As String, nB As String, top3 As String
    Dim m1C As String, rowsC As String, badK As Long, chgC As String
    Dim r As Long, i As Long, k As Long
    Dim rng As Range
    Dim fc As FormatCondition
    Dim dot As String
    Dim issues As Double, x As Double
    Dim nTop As Long

    labD1 = PvRange(wsPivot.PivotTables(PT_D1), 1, True, 5000)
    valD1 = PvRange(wsPivot.PivotTables(PT_D1), 1, False, 5000)
    labD2 = PvRange(wsPivot.PivotTables(PT_D2), 1, True, 5000)
    valD2 = PvRange(wsPivot.PivotTables(PT_D2), 1, False, 5000)
    labB = PvRange(wsPivot.PivotTables(PT_B), 1, True)
    valB = PvRange(wsPivot.PivotTables(PT_B), 1, False)
    labT = PvRange(wsPivot.PivotTables(PT_TOP5), 1, True)
    valT = PvRange(wsPivot.PivotTables(PT_TOP5), 1, False)
    noData = Lit(T("no_data"))
    m1C = Adr(R_DONUT, HC + 2)
    wsDash.Cells(R_DONUT, HC + 2).Formula = "=SUM(" & valD1 & ")"
    rowsC = Adr(R_EXTRA, HC + 1)
    n1 = "COUNT(" & valD1 & ")"
    nTop = 3
    If DistinctCount(hDim1) <= 5 Then nTop = 2
    If nTop = 2 Then
        top3 = "IFERROR(SUM(LARGE(" & valD1 & ",{1,2})),SUM(" & valD1 & "))"
    Else
        top3 = "IFERROR(SUM(LARGE(" & valD1 & ",{1,2,3})),SUM(" & valD1 & "))"
    End If

    ' ---- insight sentences (they follow the slicers) ----
    f = "=IF(OR(" & n1 & "=0," & m1C & "=0)," & noData & "," & TF("ins_lead", Lit(hDim1), "INDEX(" & labD1 & ",1)&""""", _
        "TEXT(INDEX(" & valD1 & ",1)/" & m1C & ",""0%"")", Lit(hM1)) & ")"
    SetHelper R_INS, "Insight 1 - leader", f

    f = "=IF(OR(" & n1 & "<2," & m1C & "=0)," & noData & "," & TF("ins_low", Lit(hDim1), "INDEX(" & labD1 & "," & n1 & ")&""""", _
        SmartX("INDEX(" & valD1 & "," & n1 & ")"), "TEXT(INDEX(" & valD1 & "," & n1 & ")/" & m1C & ",""0.0%"")") & ")"
    SetHelper R_INS + 1, "Insight 2 - weakest", f

    If Len(gTrendField) > 0 Then
        nB = "COUNT(" & valB & ")"
        f = "=IF(" & nB & "<2," & Lit(T("ins_trend_few")) & ",IF(INDEX(" & valB & "," & nB & "-1)=0," & noData & "," & _
            TF("ins_trend", "INDEX(" & labB & "," & nB & ")&""""", SmartX("INDEX(" & valB & "," & nB & ")"), _
            "TEXT(ABS((INDEX(" & valB & "," & nB & ")-INDEX(" & valB & "," & nB & "-1))/INDEX(" & valB & "," & nB & "-1)),""0%"")", _
            "IF(INDEX(" & valB & "," & nB & ")>=INDEX(" & valB & "," & nB & "-1)," & Lit(T("more")) & "," & Lit(T("less")) & ")", _
            "INDEX(" & labB & "," & nB & "-1)&""""") & "))"
        If gPartialMonth = 1 Then f = f & "&" & Lit(" " & T("partial"))
    Else
        f = "=IF(COUNT(" & valD2 & ")=0," & noData & "," & TF("ins_lead", Lit(hDim2), "INDEX(" & labD2 & ",1)&""""", _
            "TEXT(INDEX(" & valD2 & ",1)/SUM(" & valD2 & "),""0%"")", Lit(hM1)) & ")"
    End If
    SetHelper R_INS + 2, "Insight 3 - trend", f

    If hDimE = hDim1 And Len(gTrendField) > 0 Then
        ' items are the main dimension (already in insight 1): best period of the trend instead
        f = "=IF(COUNT(" & valB & ")=0," & noData & "," & TF("ins_best", "INDEX(" & labB & ",MATCH(MAX(" & valB & ")," & valB & ",0))&""""", _
            SmartX("MAX(" & valB & ")")) & ")"
    Else
        f = "=IF(OR(COUNT(" & valT & ")=0," & m1C & "=0)," & noData & "," & TF("ins_item", Lit(hDimE), "INDEX(" & labT & ",1)&""""", _
            SmartX("INDEX(" & valT & ",1)"), "TEXT(INDEX(" & valT & ",1)/" & m1C & ",""0.0%"")") & ")"
    End If
    SetHelper R_INS + 3, "Insight 4 - top item or best period", f

    f = "=IF(" & n1 & "<" & (nTop + 1) & "," & Lit(T("ins_conc_few")) & "," & TF("ins_conc", Lit(hDim1), "TEXT(" & top3 & "/" & m1C & ",""0%"")", _
        Lit(hM1), Lit(CStr(nTop))) & ")"
    SetHelper R_INS + 4, "Insight 5 - concentration", f

    badK = -1
    For k = 0 To 5
        If kKind(k) = "ratio" And kPol(k) < 0 Then badK = k
    Next k
    If badK >= 0 Then
        f = "=IF(" & rowsC & "=0," & noData & "," & TF("ins_bad", Lit(kTitle(badK)), "TEXT(" & Adr(R_KPI + badK, HC + 1) & ",""0.0%"")") & ")"
    Else
        k = -1
        For i = 0 To 5
            If (kKind(i) = "avg" Or kKind(i) = "avgfield") And k < 0 Then k = i
        Next i
        If k >= 0 Then
            f = "=IF(" & rowsC & "=0," & noData & "," & TF("ins_avg", Lit(kTitle(k)), Adr(R_KPI + k, HC + 2)) & ")"
        Else
            f = "=IF(" & rowsC & "=0," & noData & "," & TF("ins_rows", "TEXT(" & rowsC & ",""#,##0"")", Lit(gNoun)) & ")"
        End If
    End If
    SetHelper R_INS + 5, "Insight 6 - rate / average", f

    ' ---- alert rules ----
    dot = ChrW(9679)
    r = R_ALR
    If gMode <> "N" Then
        chgC = Adr(R_KPI, HC + 5)
        SetHelper r, "Alert 1 - change of the main KPI", "=" & chgC
        wsDash.Cells(r, HC + 2).Formula = "=IF(" & Adr(r, HC + 1) & "="""",""OK"",IF(" & Adr(r, HC + 1) & IIf(kPol(0) < 0, ">", "<") & _
            Num(IIf(kPol(0) < 0, -CHG_RED, CHG_RED)) & ",""Critical"",IF(" & Adr(r, HC + 1) & IIf(kPol(0) < 0, ">", "<") & "0,""Warning"",""OK"")))"
        wsDash.Cells(r, HC + 3).Formula = "=IF(" & Adr(r, HC + 1) & "=""""," & Lit(T("al_chg_none")) & "," & _
            TF("al_chg", Lit(kTitle(0)), "TEXT(" & Adr(r, HC + 1) & ",""+0.0%;-0.0%"")", Adr(R_SET + 1, HC + 1)) & ")"
    Else
        SetHelper r, "Alert 1 - share of the leader", "=IFERROR(INDEX(" & valD1 & ",1)/" & m1C & ",0)"
        wsDash.Cells(r, HC + 2).Formula = "=IF(" & Adr(r, HC + 1) & ">=" & Num(LEAD_RED) & ",""Critical"",IF(" & _
            Adr(r, HC + 1) & ">=" & Num(LEAD_AMBER) & ",""Warning"",""OK""))"
        wsDash.Cells(r, HC + 3).Formula = "=" & TF("al_lead", "INDEX(" & labD1 & ",1)&""""", "TEXT(" & Adr(r, HC + 1) & ",""0%"")", Lit(hM1))
    End If

    r = R_ALR + 1
    If badK >= 0 Then
        SetHelper r, "Alert 2 - negative rate", "=" & Adr(R_KPI + badK, HC + 1)
        wsDash.Cells(r, HC + 2).Formula = "=IF(" & Adr(r, HC + 1) & ">=" & Num(BAD_RED) & ",""Critical"",IF(" & _
            Adr(r, HC + 1) & ">=" & Num(BAD_AMBER) & ",""Warning"",""OK""))"
        wsDash.Cells(r, HC + 3).Formula = "=" & TF("al_bad", Lit(kTitle(badK)), "TEXT(" & Adr(r, HC + 1) & ",""0.0%"")")
    Else
        SetHelper r, "Alert 2 - concentration (top items)", "=IF(OR(" & n1 & "<" & (nTop + 1) & "," & m1C & "=0),0," & top3 & "/" & m1C & ")"
        wsDash.Cells(r, HC + 2).Formula = "=IF(" & Adr(r, HC + 1) & ">=" & Num(TOP3_RED) & ",""Critical"",IF(" & _
            Adr(r, HC + 1) & ">=" & Num(TOP3_AMBER) & ",""Warning"",""OK""))"
        wsDash.Cells(r, HC + 3).Formula = "=" & TF("al_conc", Lit(hDim1), "TEXT(" & Adr(r, HC + 1) & ",""0%"")", Lit(CStr(nTop)))
    End If

    r = R_ALR + 2
    issues = gBadNum + gBadDate + gDupRows + gBlankKey + gHierConf + gDupIds
    SetHelper r, "Alert 3 - data quality (whole data)", "=" & Num(SafeDiv(issues, gRows))
    wsDash.Cells(r, HC + 2).Formula = "=IF(" & Adr(r, HC + 1) & ">=" & Num(DQ_RED) & ",""Critical"",IF(" & _
        Adr(r, HC + 1) & ">0,""Warning"",""OK""))"
    If issues = 0 Then
        wsDash.Cells(r, HC + 3).Formula = "=" & Lit(T("al_dq_ok"))
    Else
        wsDash.Cells(r, HC + 3).Formula = "=" & TF("al_dq", Lit(Format$(issues, "#,##0")))
    End If

    r = R_ALR + 3
    If Not gM1IsRecords Then
        x = SafeDiv(gOutliers, gRows)
        SetHelper r, "Alert 4 - outliers of the main measure (whole data)", "=" & Num(x)
        wsDash.Cells(r, HC + 2).Formula = "=IF(" & Adr(r, HC + 1) & ">=" & Num(OUT_RED) & ",""Critical"",IF(" & _
            Adr(r, HC + 1) & ">0,""Warning"",""OK""))"
        If gOutliers = 0 Then
            wsDash.Cells(r, HC + 3).Formula = "=" & TF("al_out_ok", Lit(hM1))
        Else
            wsDash.Cells(r, HC + 3).Formula = "=" & TF("al_out", Lit(Format$(gOutliers, "#,##0")), Lit(hM1))
        End If
    Else
        x = SafeDiv(gBlankKey, gRows)
        SetHelper r, "Alert 4 - rows with missing key values (whole data)", "=" & Num(x)
        wsDash.Cells(r, HC + 2).Formula = "=IF(" & Adr(r, HC + 1) & ">=" & Num(DQ_RED) & ",""Critical"",IF(" & _
            Adr(r, HC + 1) & ">0,""Warning"",""OK""))"
        wsDash.Cells(r, HC + 3).Formula = "=" & TF("al_blank", Lit(Format$(gBlankKey, "#,##0")), Lit(hDim1))
    End If
    For i = 0 To 3
        r = R_ALR + i
        wsDash.Cells(r, HC + 4).Formula = "=IF(" & Adr(r, HC + 2) & "=""OK"",""" & dot & ""","" "")"
        wsDash.Cells(r, HC + 5).Formula = "=IF(" & Adr(r, HC + 2) & "=""Warning"",""" & dot & ""","" "")"
        wsDash.Cells(r, HC + 6).Formula = "=IF(" & Adr(r, HC + 2) & "=""Critical"",""" & dot & ""","" "")"
        wsDash.Cells(r, HC + 7).Formula = "=IF(" & Adr(r, HC + 2) & "=""Critical""," & Lit(T("st_crit")) & ",IF(" & _
            Adr(r, HC + 2) & "=""Warning""," & Lit(T("st_warn")) & "," & Lit(T("st_ok")) & "))"
    Next i
    Set rng = wsDash.Range(wsDash.Cells(R_ALR, HC + 2), wsDash.Cells(R_ALR + 3, HC + 2))
    rng.FormatConditions.Delete
    Set fc = rng.FormatConditions.Add(xlCellValue, xlEqual, "=""Critical""")
    fc.Interior.Color = C_CRIT_FILL
    fc.Font.Color = C_BAD
    Set fc = rng.FormatConditions.Add(xlCellValue, xlEqual, "=""Warning""")
    fc.Interior.Color = C_WARN_FILL
    fc.Font.Color = C_AMBER
    Set fc = rng.FormatConditions.Add(xlCellValue, xlEqual, "=""OK""")
    fc.Interior.Color = C_OK_FILL
    fc.Font.Color = C_GOOD

    ' ---- top / bottom 5 helper cells ----
    WriteRankHelpers PT_TOP5, R_TOP, "Top"
    WriteRankHelpers PT_BOT5, R_BOT, "Bottom"

    wsDash.Calculate
    If IsFlagship() Then
        WriteStoryHelpers labD1, valD1, labB, valB, m1C, n1
        ' alert status words, one colour each (only one of the three is shown)
        For i = 0 To 3
            r = R_ALR + i
            wsDash.Cells(r, HC + 8).Formula = "=IF(" & Adr(r, HC + 2) & "=""OK""," & Lit(T("st_ok")) & ","" "")"
            wsDash.Cells(r, HC + 9).Formula = "=IF(" & Adr(r, HC + 2) & "=""Warning""," & Lit(T("st_warn")) & ","" "")"
            wsDash.Cells(r, HC + 10).Formula = "=IF(" & Adr(r, HC + 2) & "=""Critical""," & Lit(T("st_crit")) & ","" "")"
        Next i
        wsDash.Calculate
        DrawStoryF
        DrawHeatF
        DrawLeaderF
        DrawAlertsF
    Else
        DrawInsightsCard
        DrawAlertsCard
        DrawRankCard
    End If
    UpdateAlertColors
    DrawDesignPanel
End Sub

Private Sub WriteRankHelpers(ByVal ptName As String, ByVal r0 As Long, ByVal tag As String)
    Dim labX As String, valX As String, nm As String, i As Long, r As Long
    labX = PvRange(wsPivot.PivotTables(ptName), 1, True)
    valX = PvRange(wsPivot.PivotTables(ptName), 1, False)
    For i = 1 To 5
        r = r0 + i - 1
        wsDash.Cells(r, HC).Value = tag & " " & i
        wsDash.Cells(r, HC + 1).Formula = "=IFERROR(IF(INDEX(" & labX & "," & i & ")&""""="""","" "",""" & i & ". ""&INDEX(" & _
                                          labX & "," & i & ")),"" "")"
        nm = Adr(r, HC + 1)
        wsDash.Cells(r, HC + 2).Formula = "=IF(" & nm & "="" "","" ""," & SmartX("INDEX(" & valX & "," & i & ")") & ")"
        wsDash.Cells(r, HC + 3).Formula = "=IFERROR(IF(" & nm & "="" "","" "",REPT(""" & ChrW(9608) & """,MAX(1,ROUND(INDEX(" & _
                                          valX & "," & i & ")/MAX(" & valX & ")*14,0)))),"" "")"
    Next i
End Sub

Private Sub DrawInsightsCard()
    Dim x As Single, y As Single, yy As Single
    Dim i As Long
    Dim icons As Variant
    x = MAIN_X
    y = ROW3_Y
    DrawCardFrame "ins", x, y, CARD3_W, ROW3_H, T("insights"), "bulb"
    icons = Array(DimIcon(hDim1), "chartdown", IIf(Len(gTrendField) > 0, "chartup", DimIcon(hDim2)), "trophy", "target", "percent")
    For i = 0 To 5
        yy = y + 56 + i * 31
        AddSvg wsDash, "ico_ins" & (i + 1), CStr(icons(i)), x + 16, yy + 4, 22, 22
        AddText wsDash, "ins_text" & (i + 1), "", x + 46, yy, CARD3_W - 60, 30, 11, C_TEXT, 3, "=" & Adr(R_INS + i, HC + 1)
    Next i
End Sub

Private Sub DrawAlertsCard()
    Dim x As Single, y As Single, yy As Single, w As Single
    Dim i As Long
    Dim shp As Shape
    x = MAIN_X + CARD3_STEP
    y = ROW3_Y
    DrawCardFrame "alr", x, y, CARD3_W, ROW3_H, T("alerts"), "bell"
    w = CARD3_W - 28
    For i = 0 To 3
        yy = y + 58 + i * 46
        AddCard wsDash, "alr_strip" & (i + 1), x + 14, yy, w, 40, C_OK_FILL, 0.2, False
        AddText wsDash, "alr_g" & (i + 1), "", x + 18, yy, 22, 40, 16, C_GOOD, 4, "=" & Adr(R_ALR + i, HC + 4), msoAlignCenter
        AddText wsDash, "alr_a" & (i + 1), "", x + 18, yy, 22, 40, 16, C_AMBER, 4, "=" & Adr(R_ALR + i, HC + 5), msoAlignCenter
        AddText wsDash, "alr_r" & (i + 1), "", x + 18, yy, 22, 40, 16, C_BAD, 4, "=" & Adr(R_ALR + i, HC + 6), msoAlignCenter
        AddText wsDash, "alr_text" & (i + 1), "", x + 42, yy, w - 112, 40, 11, C_TEXT, 3, "=" & Adr(R_ALR + i, HC + 3)
        Set shp = AddText(wsDash, "alr_status" & (i + 1), "", x + 14 + w - 70, yy + 9, 62, 22, 10, C_HDARK, 2, "=" & Adr(R_ALR + i, HC + 7), msoAlignCenter)
    Next i
End Sub

Private Sub DrawRankCard()
    Dim x As Single, y As Single, yy As Single
    Dim i As Long, L As Long, r0 As Long, nL As Long, nRow As Long
    Dim clr As Long
    Dim pitch As Single
    x = MAIN_X + 2 * CARD3_STEP
    y = ROW3_Y
    If gRankOne Then
        DrawCardFrame "rank", x, y, CARD3_W, ROW3_H, TT("rank_one", hDimE, hM1), "trophy"
        nL = 0: nRow = 5: pitch = 34
    Else
        DrawCardFrame "rank", x, y, CARD3_W, ROW3_H, TT("rank_title", hDimE, hM1), "trophy"
        nL = 1: nRow = 5: pitch = 16
    End If
    For L = 0 To nL
        If L = 0 Then
            r0 = R_TOP: clr = C_PRIMARY
            If Not gRankOne Then AddText wsDash, "rank_sub1", T("highest"), x + 16, y + 52, 200, 16, 10.5, C_PRIMARY, 2
        Else
            r0 = R_BOT: clr = C_BAD
            AddText wsDash, "rank_sub2", T("lowest"), x + 16, y + 151, 200, 16, 10.5, C_BAD, 2
        End If
        For i = 0 To nRow - 1
            If gRankOne Then
                yy = y + 62 + i * pitch
            Else
                yy = y + 68 + L * 99 + i * pitch
            End If
            AddText wsDash, "rank" & (L + 1) & "_name" & (i + 1), "", x + 16, yy, 150, 16, 10, C_TEXT, 2, "=" & Adr(r0 + i, HC + 1)
            AddText wsDash, "rank" & (L + 1) & "_val" & (i + 1), "", x + 166, yy, 58, 16, 10, C_HDARK, 2, "=" & Adr(r0 + i, HC + 2), AlignEnd()
            AddText wsDash, "rank" & (L + 1) & "_bar" & (i + 1), "", x + 230, yy, CARD3_W - 246, 16, 9, clr, 4, "=" & Adr(r0 + i, HC + 3)
        Next i
    Next L
End Sub

Private Sub UpdateAlertColors()
    Dim i As Long, clr As Long
    Dim st As String
    Dim shp As Shape
    On Error Resume Next
    For i = 0 To 3
        st = CStr(wsDash.Cells(R_ALR + i, HC + 2).Value)
        Select Case st
            Case "Critical": clr = C_CRIT_FILL
            Case "Warning": clr = C_WARN_FILL
            Case Else: clr = C_OK_FILL
        End Select
        Set shp = Nothing
        Set shp = wsDash.Shapes("alr_strip" & (i + 1))
        If Not shp Is Nothing Then shp.Fill.ForeColor.RGB = clr
    Next i
    Err.Clear
End Sub

Private Function TT(ByVal key As String, ParamArray args() As Variant) As String
    ' plain text from a template with {0}, {1} ...
    Dim s As String, i As Long
    s = T(key)
    For i = LBound(args) To UBound(args)
        s = Replace(s, "{" & i & "}", CStr(args(i)))
    Next i
    TT = s
End Function

' ==========================================================================
' DESIGN - frame style (header band + filter panel) and colours, chosen with the Design button
' ==========================================================================
Public Sub ShowDesigns()
    ' Design button: shows or hides the gallery of styles and colours
    Dim shp As Shape
    Dim showIt As Boolean, first As Boolean
    Set wsDash = BuiltSheet("dash")
    If wsDash Is Nothing Then Exit Sub
    first = True
    For Each shp In wsDash.Shapes
        If Left$(shp.Name, 4) = "dsg_" Then
            If first Then
                showIt = (shp.Visible = msoFalse)
                first = False
            End If
            shp.Visible = IIf(showIt, msoTrue, msoFalse)
            If showIt Then shp.ZOrder msoBringToFront
        End If
    Next shp
End Sub

Public Sub PickDesign()
    ' a tile of the gallery was clicked: save the choice, then recolour the dashboard in place.
    ' Nothing is deleted or rebuilt (rebuilding from a click on the sheet itself can close Excel),
    ' and the work starts after this click has finished.
    ' The Flagship design has its own layout: going to it, from it or between night and day builds
    ' the dashboard again (also after this click has finished).
    Dim nm As String, oldSt As String, macroName As String
    Dim parts() As String
    Dim ws As Worksheet
    On Error Resume Next
    nm = CStr(Application.Caller)
    On Error GoTo 0
    parts = Split(nm, "_")
    If UBound(parts) < 2 Then Exit Sub
    Set ws = BuiltSheet("dash")
    If Not ws Is Nothing Then oldSt = TagValue(ws, "DStyle")
    If parts(1) = "l" Then
        SaveDesign "UD_Lang", parts(2)
        HideDesigns
        Application.StatusBar = "Building the dashboard in the chosen language..."
        Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!RebuildDashboard"
        Exit Sub
    ElseIf parts(1) = "f" Then
        SaveDesign "UD_Style", "flagship"
        SaveDesign "UD_Colors", parts(2)
    ElseIf parts(1) = "c" Then
        ' v4 chart look: only the charts are restyled
        SaveDesign "UD_Charts", parts(2)
        HideDesigns
        Application.StatusBar = "Applying the chart look..."
        Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!RestyleCharts"
        Exit Sub
    ElseIf parts(1) = "a" Then
        SaveDesign "UD_Style", "flagship"
        SaveDesign "UD_Accent", parts(2)
        If NameText("UD_Colors") <> "night" And NameText("UD_Colors") <> "day" Then SaveDesign "UD_Colors", DEFAULT_COLORS
    ElseIf parts(1) = "s" Then
        SaveDesign "UD_Style", parts(2)
        Select Case NameText("UD_Colors")
            Case "activity", "slate", "navy", "graphite"
            Case Else: SaveDesign "UD_Colors", CLASSIC_COLORS
        End Select
    ElseIf parts(1) = "p" Then
        SaveDesign "UD_Colors", parts(2)
        Select Case NameText("UD_Style")
            Case "dark", "light", "gradient", "soft"
            Case Else: SaveDesign "UD_Style", CLASSIC_STYLE
        End Select
    Else
        Exit Sub
    End If
    HideDesigns
    Application.StatusBar = "Applying the new design..."
    If NameText("UD_Style") = "flagship" And oldSt = "flagship" Then
        macroName = "RecolorFlagship"
    ElseIf NameText("UD_Style") = "flagship" Or oldSt = "flagship" Or Len(oldSt) = 0 Then
        macroName = "RebuildDashboard"
    Else
        macroName = "RestyleDashboard"
    End If
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!" & macroName
End Sub

Public Sub ToggleLanguage()
    ' header button: the dashboard in the other language. Every sentence, formula and the reading
    ' direction change, so it is built again (after this click has finished)
    Dim ws As Worksheet
    Set ws = BuiltSheet("dash")
    If ws Is Nothing Then Exit Sub
    If TagValue(ws, "DashLang") = "AR" Then SaveDesign "UD_Lang", "en" Else SaveDesign "UD_Lang", "ar"
    HideDesigns
    Application.StatusBar = "Building the dashboard in the other language..."
    Application.OnTime Now + TimeSerial(0, 0, 1), "'" & ThisWorkbook.Name & "'!RebuildDashboard"
End Sub

Private Function TimeSlicerIndex() As Long
    ' the month filter: slicer 2 when the first one is the year or the quarter, slicer 1 when it is the month
    TimeSlicerIndex = 0
    Select Case gMode
        Case "Y", "Q": If gSlcCount >= 2 Then TimeSlicerIndex = 2
        Case "M": If gSlcCount >= 1 Then TimeSlicerIndex = 1
    End Select
End Function

Public Sub TimeMachine()
    ' v7 time machine (play button beside the month filter): the dashboard plays the chosen period
    ' month by month, adding one month at a time (January, then January-February ...), so every
    ' figure, chart and ranking moves like a film; Esc stops it. The filter is put back at the end.
    Dim sc As SlicerCache
    Dim n As Long, i As Long, j As Long, m As Long, idx As Long
    Dim names() As String, play() As String, tmp As String
    Dim sel() As Boolean, allSel As Boolean
    On Error GoTo Fail
    Set wsDash = BuiltSheet("dash")
    Set wsPivot = BuiltSheet("pivot")
    If wsDash Is Nothing Then Exit Sub
    ReadStoredState
    ResolveFonts
    idx = CLng(Val(TagValue(wsDash, "TmIdx")))
    If idx = 0 Then Exit Sub
    Set sc = ThisWorkbook.SlicerCaches(SLC_PREFIX & idx)
    n = sc.SlicerItems.Count
    If n < 2 Then Exit Sub
    ReDim names(1 To n): ReDim sel(1 To n): ReDim play(1 To n)
    allSel = True
    m = 0
    For i = 1 To n
        names(i) = sc.SlicerItems(i).Name
        sel(i) = sc.SlicerItems(i).Selected
        If Not sel(i) Then allSel = False
        If sc.SlicerItems(i).HasData Then
            m = m + 1
            play(m) = names(i)
        End If
    Next i
    If m < 2 Then Exit Sub
    ' months in calendar order ("01 Jan", "02 Feb" ...)
    For i = 1 To m - 1
        For j = i + 1 To m
            If play(j) < play(i) Then tmp = play(i): play(i) = play(j): play(j) = tmp
        Next j
    Next i
    wsDash.Activate
    Application.EnableCancelKey = xlErrorHandler
    Application.ScreenUpdating = False
    ' first frame: the first month only (choose it first, then clear the others)
    sc.SlicerItems(play(1)).Selected = True
    For i = 1 To n
        If names(i) <> play(1) Then sc.SlicerItems(names(i)).Selected = False
    Next i
    TmBadge play(1), 1, m
    For j = 2 To m
        sc.SlicerItems(play(j)).Selected = True
        TmBadge play(j), j, m
    Next j
    TmWait 1.2
Restore:
    On Error Resume Next
    Application.ScreenUpdating = False
    If allSel Then
        sc.ClearManualFilter
    Else
        For i = 1 To n
            If sel(i) Then sc.SlicerItems(names(i)).Selected = True
        Next i
        For i = 1 To n
            If Not sel(i) Then sc.SlicerItems(names(i)).Selected = False
        Next i
    End If
    DeleteShapesLike "tm_badge"
    Application.Calculate
    FormatAllCharts
    UpdateAlertColors
    Application.ScreenUpdating = True
    Application.EnableCancelKey = xlInterrupt
    Application.StatusBar = False
    Err.Clear
    Exit Sub
Fail:
    Resume Restore
End Sub

Private Sub TmBadge(ByVal monthText As String, ByVal j As Long, ByVal m As Long)
    ' one frame of the time machine: the month on a glowing badge over the headline card, then a pause
    Dim shp As Shape
    Dim x As Single, y As Single
    On Error Resume Next
    x = MAIN_X + FL_STORY_W - 250: y = FL_TOP + 14
    Set shp = DashShape("tm_badge")
    If shp Is Nothing Then
        Set shp = AddCard(wsDash, "tm_badge", x, y, 230, 40, C_WHITE, 0.5, False)
        shp.Fill.Transparency = 0.06
        With shp.Shadow
            .Visible = msoTrue
            .ForeColor.RGB = RGB(0, 0, 0)
            .Transparency = 0.6
            .OffsetY = 6
            .Blur = 16
        End With
    End If
    SetShapeText shp, ChrW(9654) & "  " & monthText & "  " & ChrW(183) & "  " & wsDash.Cells(R_SET + 2, HC + 1).Text & "   (" & j & "/" & m & ")", 13, RGB(30, 27, 75), 1, msoAlignCenter
    shp.ZOrder msoBringToFront
    Application.StatusBar = T("tm_tip")
    Application.Calculate
    Application.ScreenUpdating = True
    DoEvents
    TmWait 0.55
    Application.ScreenUpdating = False
    Err.Clear
End Sub

Private Sub TmWait(ByVal secs As Single)
    ' a short pause that keeps Excel responsive (Esc still stops the film)
    Dim t As Single
    t = Timer
    Do While Timer - t < secs And Timer >= t
        DoEvents
    Loop
End Sub

Public Sub PresentDashboard()
    ' v7 Present button: the dashboard tours its own cards - each card in turn is lit while the rest
    ' is dimmed, a bubble tells what the card says (the sentences the dashboard already writes), and
    ' the charts grow; Esc stops the tour
    Dim keys As Variant, rowsT As Variant
    Dim i As Long, nSteps As Long, k As Long
    Dim shp As Shape
    Dim x As Single, y As Single, w As Single, h As Single
    Dim txt As String
    On Error GoTo Fail
    Set wsDash = BuiltSheet("dash")
    Set wsPivot = BuiltSheet("pivot")
    If wsDash Is Nothing Then Exit Sub
    ReadStoredState
    ResolveFonts
    If Not IsFlagship() Then Exit Sub
    wsDash.Activate
    Application.EnableCancelKey = xlErrorHandler
    keys = Array("card_story", "kpis", "card_A", "card_B", "card_D", "card_heat", "card_C", "card_E", "card_rank", "card_alr")
    rowsT = Array(R_FL + 1, -1, R_INS, R_INS + 2, R_INS + 4, R_INS + 3, R_INS + 1, R_INS + 3, R_INS, -2)
    nSteps = UBound(keys) + 1
    k = 0
    For i = 0 To UBound(keys)
        If TourBox(CStr(keys(i)), x, y, w, h) Then
            k = k + 1
            ' what the card says
            Select Case CLng(rowsT(i))
                Case -1: txt = T("tour_kpi")
                Case -2: txt = T("alerts") & "  " & ChrW(183) & "  " & CardSub("alerts")
                Case Else: txt = wsDash.Cells(CLng(rowsT(i)), HC + 1).Text
            End Select
            If Len(Trim$(txt)) = 0 Then txt = TourTitle(CStr(keys(i)))
            TourStep x, y, w, h, txt, k
        End If
    Next i
Restore:
    On Error Resume Next
    DeleteShapesLike "tour_"
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    Application.ScreenUpdating = True
    Application.EnableCancelKey = xlInterrupt
    Application.StatusBar = False
    Err.Clear
    Exit Sub
Fail:
    Resume Restore
End Sub

Private Function TourBox(ByVal key As String, ByRef x As Single, ByRef y As Single, ByRef w As Single, ByRef h As Single) As Boolean
    ' the place of one card of the tour (False when this dashboard has no such card)
    Dim shp As Shape, shp2 As Shape
    TourBox = False
    If key = "kpis" Then
        Set shp = DashShape("kpi1_card")
        Set shp2 = DashShape("kpi6_card")
        If shp Is Nothing Or shp2 Is Nothing Then Exit Function
        x = shp.Left: y = shp.Top: w = shp2.Left + shp2.Width - shp.Left: h = shp.Height
        TourBox = True
        Exit Function
    End If
    Set shp = DashShape(key)
    If shp Is Nothing Then Set shp = DashShape(key & "_top")
    If shp Is Nothing Then Exit Function
    x = shp.Left: y = shp.Top: w = shp.Width: h = shp.Height
    ' cards made of cells: from the top band down to the bottom band
    Set shp2 = DashShape(key & "_bottom")
    If Not shp2 Is Nothing Then h = shp2.Top + shp2.Height - y
    TourBox = True
End Function

Private Function TourTitle(ByVal key As String) As String
    ' a card's title and the line under it, when it has no sentence of its own
    Dim t1 As Shape, t2 As Shape
    Dim k As String
    k = key
    If Left$(k, 5) = "card_" Then k = Mid$(k, 6)
    Set t1 = DashShape("card_" & k & "_title")
    Set t2 = DashShape("card_" & k & "_sub")
    If Not t1 Is Nothing Then TourTitle = t1.TextFrame2.TextRange.Text
    If Not t2 Is Nothing Then TourTitle = TourTitle & "  " & ChrW(183) & "  " & t2.TextFrame2.TextRange.Text
End Function

Private Sub TourStep(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal txt As String, ByVal k As Long)
    ' one stop of the tour: dim everything around the card, ring it, show the bubble, grow the charts
    Dim shp As Shape
    Dim pad As Single, bw As Single, bh As Single, bx As Single, by As Single
    Dim fullW As Single, fullH As Single, dimClr As Long, dimT As Single
    On Error Resume Next
    DeleteShapesLike "tour_"
    pad = 6
    fullW = CANVAS_X + CANVAS_W + 60
    fullH = FL_BOTTOM + 80
    If gColors = "day" Then
        dimClr = RGB(15, 23, 42): dimT = 0.5
    Else
        dimClr = RGB(2, 4, 12): dimT = 0.3
    End If
    TourDim "tour_dim1", 0, 0, fullW, y - pad, dimClr, dimT
    TourDim "tour_dim2", 0, y + h + pad, fullW, fullH - (y + h + pad), dimClr, dimT
    TourDim "tour_dim3", 0, y - pad, x - pad, h + 2 * pad, dimClr, dimT
    TourDim "tour_dim4", x + w + pad, y - pad, fullW - (x + w + pad), h + 2 * pad, dimClr, dimT
    ' a glowing ring of the signature colour around the card
    Set shp = wsDash.Shapes.AddShape(msoShapeRoundedRectangle, x - pad, y - pad, w + 2 * pad, h + 2 * pad)
    shp.Name = "tour_ring"
    shp.Placement = xlFreeFloating
    shp.Adjustments.Item(1) = 20 / (h + 2 * pad)
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = C_PRIMARY
    shp.Line.Weight = 2.5
    shp.Glow.Color.RGB = C_PRIMARY
    shp.Glow.Radius = 10
    shp.Glow.Transparency = 0.5
    ' the bubble: under the card if there is room, otherwise above it
    bw = 420: bh = 96
    bx = x + (w - bw) / 2
    If bx < MAIN_X Then bx = MAIN_X
    If bx + bw > CANVAS_X + CANVAS_W Then bx = CANVAS_X + CANVAS_W - bw
    If y + h + pad + 14 + bh < FL_BOTTOM + 40 Then by = y + h + pad + 14 Else by = y - pad - 14 - bh
    If by < 4 Then by = y + 12
    Set shp = AddCard(wsDash, "tour_bubble", bx, by, bw, bh, C_PRIMARY, 0.2, False)
    SigFill shp
    With shp.Shadow
        .Visible = msoTrue
        .ForeColor.RGB = RGB(0, 0, 0)
        .Transparency = 0.5
        .OffsetY = 10
        .Blur = 24
    End With
    SetShapeText shp, txt, 12.5, C_WHITE, 2, AlignStart()
    shp.TextFrame2.MarginLeft = 18
    shp.TextFrame2.MarginRight = 18
    shp.TextFrame2.MarginTop = 26
    shp.TextFrame2.VerticalAnchor = msoAnchorTop
    shp.TextFrame2.WordWrap = msoTrue
    Set shp = AddText(wsDash, "tour_step", k & "  " & ChrW(183) & "  " & T("tour_end"), bx + 18, by + 6, bw - 36, 18, 9, C_WHITE, 3)
    TextFade shp, 0.25
    ActiveWindow.ScrollIntoView x, IIf(by < y, by, y) - 10, w, h + bh + pad + 40
    Application.ScreenUpdating = True
    DoEvents
    AnimateCharts
    Err.Clear
    TmWait 4.5
End Sub

Private Sub TourDim(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                    ByVal clr As Long, ByVal t As Single)
    ' one of the four dark panes around the lit card
    Dim shp As Shape
    If w <= 0 Or h <= 0 Then Exit Sub
    Set shp = wsDash.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
    shp.Name = nm
    shp.Placement = xlFreeFloating
    shp.Line.Visible = msoFalse
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = clr
    shp.Fill.Transparency = t
End Sub

Public Sub PlayCharts()
    ' Animate button (v6.1): the charts grow again from zero, as after a build or a refresh
    On Error GoTo Fail
    Set wsDash = BuiltSheet("dash")
    Set wsPivot = BuiltSheet("pivot")
    If wsDash Is Nothing Then Exit Sub
    ReadStoredState
    ResolveFonts
    If Not IsFlagship() Then Exit Sub
    wsDash.Activate
    AnimateCharts
    Exit Sub
Fail:
    Application.ScreenUpdating = True
End Sub

Public Sub RestyleCharts()
    ' Design gallery (v4): the charts in 3D depth or flat, restyled in place
    On Error GoTo Fail
    Set wsDash = BuiltSheet("dash")
    Set wsPivot = BuiltSheet("pivot")
    If wsDash Is Nothing Then Exit Sub
    SpeedOn
    ResolveFonts
    ReadStoredState
    DeleteShapesLike "dsg_"
    FormatAllCharts
    DrawDesignPanel
    SpeedOff
    Application.StatusBar = False
    Exit Sub
Fail:
    SpeedOff
    Application.StatusBar = False
    MsgBox "Changing the chart look stopped: " & Err.Description, vbExclamation, "Design"
End Sub

Private Function Charts3D() As Boolean
    ' chart look saved by the gallery: 3D depth unless "flat" was chosen
    Charts3D = (NameText("UD_Charts") <> "flat")
End Function

Public Sub RebuildDashboard()
    ' Design gallery: builds the dashboard again in the chosen design, without the closing message
    gQuiet = True
    BuildDashboard
    gQuiet = False
    Application.StatusBar = False
End Sub

Public Sub RestyleDashboard()
    ' recolours the existing dashboard with the design saved by the gallery
    Dim st As String, co As String
    On Error GoTo Fail
    Set wsDash = BuiltSheet("dash")
    Set wsPivot = BuiltSheet("pivot")
    If wsDash Is Nothing Then Exit Sub
    LogStep "Design: start"
    SpeedOn
    ResolveFonts
    ' 1) colours the dashboard was drawn with
    st = TagValue(wsDash, "DStyle")
    co = TagValue(wsDash, "DColors")
    If Len(st) = 0 Then st = DEFAULT_STYLE
    If Len(co) = 0 Then co = DEFAULT_COLORS
    gKeepDesign = True
    gStyle = st
    gColors = co
    ReadStoredState
    SnapPalette False
    gKeepDesign = False
    ' 2) colours of the new design
    ApplyTheme
    SnapPalette True
    LogStep "Design: " & st & "/" & co & " -> " & gStyle & "/" & gColors
    ' 3) recolour
    DeleteShapesLike "dsg_"
    RecolorShapes
    RecolorFrame
    LogStep "Design: icons"
    RedrawSvgs
    CreateSlicerStyle
    wsDash.Cells.Interior.Color = C_BG
    wsDash.Tab.Color = C_PRIMARY
    LogStep "Design: charts"
    FormatAllCharts
    Application.Calculate
    UpdateAlertColors
    DrawDesignPanel
    SetTag wsDash, "DStyle", gStyle
    SetTag wsDash, "DColors", gColors
    DeleteTempSvgs
    SpeedOff
    Application.StatusBar = False
    LogStep "Design: done"
    Exit Sub
Fail:
    gKeepDesign = False
    LogStep "Design: error " & Err.Number & " " & Err.Description
    DeleteTempSvgs
    SpeedOff
    Application.StatusBar = False
    MsgBox "Changing the design stopped: " & Err.Description, vbExclamation, "Design"
End Sub

Private Sub HideDesigns()
    Dim shp As Shape
    Dim ws As Worksheet
    Set ws = BuiltSheet("dash")
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    For Each shp In ws.Shapes
        If Left$(shp.Name, 4) = "dsg_" Then shp.Visible = msoFalse
    Next shp
    Err.Clear
End Sub

Private Sub SetTag(ByVal ws As Worksheet, ByVal tagName As String, ByVal v As String)
    Dim i As Long
    On Error Resume Next
    For i = 1 To ws.CustomProperties.Count
        If ws.CustomProperties.Item(i).Name = tagName Then
            ws.CustomProperties.Item(i).Value = v
            Exit Sub
        End If
    Next i
    ws.CustomProperties.Add tagName, v
    Err.Clear
End Sub

Private Sub SnapPalette(ByVal isNew As Boolean)
    Dim v As Variant
    Dim i As Long
    v = Array(C_HDARK, C_BG, C_PRIMARY, C_PRIMARY_LT, C_ACCENT, C_ACCENT_SOFT, C_BAD, C_BAD_LT, _
              C_DN3, C_DN4, C_DN5, C_DN6, C_TINT, C_NODATA, C_PANEL_TXT)
    For i = 1 To 15
        If isNew Then gNewC(i) = CLng(v(i - 1)) Else gOldC(i) = CLng(v(i - 1))
    Next i
End Sub

Private Function MapColor(ByVal c As Long) As Long
    ' old palette colour -> the same role in the new palette; any other colour is kept
    Dim i As Long
    MapColor = c
    For i = 1 To 15
        If c = gOldC(i) Then
            MapColor = gNewC(i)
            Exit Function
        End If
    Next i
End Function

Private Function IsFrameShape(ByVal nm As String) As Boolean
    Select Case nm
        Case "hdr_band", "hdr_line", "hdr_brand", "hdr_divider", "hdr_title", "hdr_pill", "slc_panel", "slc_title", "slc_about"
            IsFrameShape = True
        Case Else
            IsFrameShape = (Left$(nm, 7) = "lbl_slc" Or Left$(nm, 7) = "clr_slc" Or Left$(nm, 4) = "nav_")
    End Select
End Function

Private Sub DeleteShapesLike(ByVal prefix As String)
    Dim i As Long
    On Error Resume Next
    For i = wsDash.Shapes.Count To 1 Step -1
        If Left$(wsDash.Shapes(i).Name, Len(prefix)) = prefix Then wsDash.Shapes(i).Delete
    Next i
    Err.Clear
End Sub

Private Sub RecolorShapes()
    ' cards, texts and buttons: every palette colour moves to the same role in the new palette
    Dim shp As Shape
    Dim p As Long
    On Error Resume Next
    For Each shp In wsDash.Shapes
        If shp.Type = msoAutoShape Or shp.Type = msoTextBox Then
            If Not IsFrameShape(shp.Name) Then
                If shp.Fill.Visible = msoTrue Then
                    If shp.Fill.Type = msoFillSolid Then shp.Fill.ForeColor.RGB = MapColor(shp.Fill.ForeColor.RGB)
                End If
                If shp.Line.Visible = msoTrue Then shp.Line.ForeColor.RGB = MapColor(shp.Line.ForeColor.RGB)
                If shp.TextFrame2.HasText Then
                    For p = 1 To shp.TextFrame2.TextRange.Paragraphs.Count
                        With shp.TextFrame2.TextRange.Paragraphs(p).Font.Fill.ForeColor
                            .RGB = MapColor(.RGB)
                        End With
                    Next p
                End If
            End If
        End If
        Err.Clear
    Next shp
    Err.Clear
End Sub

Private Function DashShape(ByVal nm As String) As Shape
    On Error Resume Next
    Set DashShape = wsDash.Shapes(nm)
    Err.Clear
End Function

Private Sub ShapeTextColor(ByVal shp As Shape, ByVal c As Long, Optional ByVal firstPara As Long = -1)
    If shp Is Nothing Then Exit Sub
    On Error Resume Next
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = c
    If firstPara >= 0 Then shp.TextFrame2.TextRange.Paragraphs(1).Font.Fill.ForeColor.RGB = firstPara
    Err.Clear
End Sub

Private Sub ShapeLine(ByVal shp As Shape, ByVal c As Long)
    If shp Is Nothing Then Exit Sub
    On Error Resume Next
    If c < 0 Then
        shp.Line.Visible = msoFalse
    Else
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = c
    End If
    Err.Clear
End Sub

Private Sub RecolorFrame()
    ' header band and filter panel: colours of the chosen style
    Dim shp As Shape
    On Error Resume Next
    Set shp = DashShape("hdr_band")
    If Not shp Is Nothing Then StyleShapeFill shp, F_HDR, F_HDR2
    Set shp = DashShape("hdr_line")
    If Not shp Is Nothing Then shp.Delete
    If gStyle = "light" Then AddCard wsDash, "hdr_line", CANVAS_X + 12, HDR_Y + HDR_H - 4, CANVAS_W - 24, 3, C_PRIMARY, 0.5, False
    Set shp = DashShape("hdr_brand")
    ShapeTextColor shp, F_HT1
    If Not shp Is Nothing Then shp.TextFrame2.TextRange.Paragraphs(2).Font.Fill.ForeColor.RGB = F_HT2
    Set shp = DashShape("hdr_divider")
    If Not shp Is Nothing Then shp.Line.ForeColor.RGB = F_HT2
    ShapeTextColor DashShape("hdr_title"), F_HT1
    Set shp = DashShape("hdr_pill")
    If Not shp Is Nothing Then
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = F_PILL
        shp.Fill.Transparency = F_PILLTR
        ShapeTextColor shp, F_PILLT
    End If
    Set shp = DashShape("slc_panel")
    If Not shp Is Nothing Then
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = F_PANEL
        ShapeLine shp, F_PANELL
    End If
    ShapeTextColor DashShape("slc_title"), F_PT
    ShapeTextColor DashShape("slc_about"), F_ABOUT, F_ABOUTH
    For Each shp In wsDash.Shapes
        If shp.Type = msoAutoShape Or shp.Type = msoTextBox Then
            If Left$(shp.Name, 7) = "lbl_slc" Then
                ShapeTextColor shp, F_PT
            ElseIf Left$(shp.Name, 7) = "clr_slc" Then
                shp.Fill.ForeColor.RGB = F_PANEL
                ShapeLine shp, F_PX
                ShapeTextColor shp, F_PX
            ElseIf Left$(shp.Name, 4) = "nav_" Then
                shp.Fill.ForeColor.RGB = F_NAV
                ShapeLine shp, F_NAVL
                ShapeTextColor shp, F_NAVT
            End If
        End If
    Next shp
    Err.Clear
End Sub

Private Sub RedrawSvgs()
    ' icons and the header illustration carry their colours inside: draw them again
    Dim shp As Shape, nw As Shape, par As Shape
    Dim n As Long, i As Long
    Dim nms() As String, keys() As String, acts() As String
    Dim baseKey As String
    Dim xs() As Single, ys() As Single, wd() As Single, hs() As Single
    n = 0
    ReDim nms(1 To wsDash.Shapes.Count + 1)
    ReDim keys(1 To wsDash.Shapes.Count + 1)
    ReDim acts(1 To wsDash.Shapes.Count + 1)
    ReDim xs(1 To wsDash.Shapes.Count + 1)
    ReDim ys(1 To wsDash.Shapes.Count + 1)
    ReDim wd(1 To wsDash.Shapes.Count + 1)
    ReDim hs(1 To wsDash.Shapes.Count + 1)
    On Error Resume Next
    For Each shp In wsDash.Shapes
        If Left$(shp.AlternativeText, 4) = "svg:" Then
            n = n + 1
            nms(n) = shp.Name
            keys(n) = Mid$(shp.AlternativeText, 5)
            acts(n) = ""
            acts(n) = shp.OnAction
            xs(n) = shp.Left: ys(n) = shp.Top: wd(n) = shp.Width: hs(n) = shp.Height
        End If
        Err.Clear
    Next shp
    For i = 1 To n
        If gStyle = "flagship" And (Right$(keys(i), 2) = "~w" Or Right$(keys(i), 2) = "~d") And Right$(nms(i), 4) = "_ico" _
           And nms(i) <> "btn_refresh_ico" And nms(i) <> "btn_design2_ico" Then
            Set par = Nothing
            Set par = DashShape(Left$(nms(i), Len(nms(i)) - 4))
            If Not par Is Nothing Then
                baseKey = Left$(keys(i), InStr(keys(i), "~") - 1)
                If Lum(par.Fill.ForeColor.RGB) < 0.5 Then keys(i) = baseKey & "~w" Else keys(i) = baseKey & "~d"
            End If
        End If
        wsDash.Shapes(nms(i)).Delete
        Err.Clear
        Set nw = Nothing
        Set nw = AddSvg(wsDash, nms(i), keys(i), xs(i), ys(i), wd(i), hs(i))
        If Not nw Is Nothing And Len(acts(i)) > 0 Then nw.OnAction = acts(i)
        Err.Clear
    Next i
    Err.Clear
End Sub

Private Function NameText(ByVal nm As String) As String
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names(nm).RefersTo
    Err.Clear
    On Error GoTo 0
    s = Replace(Replace(s, "=", ""), """", "")
    NameText = LCase$(Trim$(s))
End Function

Private Sub SaveDesign(ByVal nm As String, ByVal v As String)
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    Err.Clear
    ThisWorkbook.Names.Add nm, "=""" & v & """", False
    Err.Clear
End Sub

Private Sub ReadDesign()
    If gKeepDesign Then GoTo Check
    gStyle = LCase$(SET_STYLE)
    If Len(gStyle) = 0 Then gStyle = NameText("UD_Style")
    gColors = LCase$(SET_COLORS)
    If Len(gColors) = 0 Then gColors = NameText("UD_Colors")
    gAccent = LCase$(SET_ACCENT)
    If Len(gAccent) = 0 Then gAccent = NameText("UD_Accent")
Check:
    Select Case gStyle
        Case "dark", "light", "gradient", "soft", "flagship"
        Case Else: gStyle = DEFAULT_STYLE
    End Select
    Select Case gAccent
        Case "indigo", "emerald", "ocean", "rose", "amber"
        Case Else: gAccent = "indigo"
    End Select
    If gStyle = "flagship" Then
        If gColors <> "night" And gColors <> "day" Then gColors = DEFAULT_COLORS
    Else
        Select Case gColors
            Case "activity", "slate", "navy", "graphite"
            Case Else: gColors = CLASSIC_COLORS
        End Select
    End If
End Sub

Private Function Mix(ByVal c1 As Long, ByVal c2 As Long, ByVal t As Double) As Long
    ' colour between c1 (t = 0) and c2 (t = 1)
    Dim r1 As Long, g1 As Long, b1 As Long, r2 As Long, g2 As Long, b2 As Long
    r1 = c1 Mod 256: g1 = (c1 \ 256) Mod 256: b1 = (c1 \ 65536) Mod 256
    r2 = c2 Mod 256: g2 = (c2 \ 256) Mod 256: b2 = (c2 \ 65536) Mod 256
    Mix = RGB(CLng(r1 + (r2 - r1) * t), CLng(g1 + (g2 - g1) * t), CLng(b1 + (b2 - b1) * t))
End Function

Private Function HexOf(ByVal c As Long) As String
    HexOf = "#" & Right$("0" & Hex$(c Mod 256), 2) & Right$("0" & Hex$((c \ 256) Mod 256), 2) & _
            Right$("0" & Hex$((c \ 65536) Mod 256), 2)
End Function

Private Sub FrameColors(ByVal st As String)
    ' header band and filter panel colours of one style, built from the current palette
    gHeroLight = False
    F_HDR2 = -1
    F_PANELL = -1
    Select Case st
        Case "flagship"
            F_HDR = C_BG: F_HT1 = C_INK: F_HT2 = C_INK2
            F_PILL = C_CARD: F_PILLTR = 0: F_PILLT = C_INK2
            F_PANEL = C_CARD: F_PANELL = C_LINE: F_PT = C_INK: F_PX = C_INK2
            ' v5: chosen items in the main colour, the others quiet
            F_SEL = C_PRIMARY: F_SELT = OnColor(C_PRIMARY)
            If gColors = "day" Then
                F_UNSEL = Mix(C_SURF2, C_CARD, 0.4): F_UNSELT = C_INK2
            Else
                F_UNSEL = Mix(C_CARD, C_SURF2, 0.5): F_UNSELT = C_INK2
            End If
            F_NAV = C_SURF2: F_NAVT = C_INK: F_NAVL = C_LINE
            F_ABOUT = C_INK2: F_ABOUTH = C_ACCENT
            gHeroLight = True
        Case "dark"
            F_HDR = C_HDARK: F_HT1 = C_WHITE: F_HT2 = C_ACCENT_SOFT
            F_PILL = C_WHITE: F_PILLTR = 0.88: F_PILLT = C_ACCENT_SOFT
            F_PANEL = C_HDARK: F_PT = C_WHITE: F_PX = C_ACCENT_SOFT
            F_SEL = C_WHITE: F_SELT = C_HDARK
            F_UNSEL = Mix(C_HDARK, C_PRIMARY, 0.3): F_UNSELT = Mix(C_PRIMARY, C_WHITE, 0.55)
            F_NAV = C_HDARK: F_NAVT = C_WHITE: F_NAVL = C_ACCENT_SOFT
            F_ABOUT = C_PANEL_TXT: F_ABOUTH = C_ACCENT_SOFT
        Case "light"
            F_HDR = C_WHITE: F_HT1 = C_HDARK: F_HT2 = C_PRIMARY
            F_PILL = C_TINT: F_PILLTR = 0: F_PILLT = C_PRIMARY
            F_PANEL = C_WHITE: F_PT = C_HDARK: F_PX = C_GREY
            F_SEL = C_PRIMARY: F_SELT = C_WHITE: F_UNSEL = C_BG: F_UNSELT = C_GREY
            F_NAV = C_WHITE: F_NAVT = C_HDARK: F_NAVL = Mix(C_TINT, C_GREY, 0.3)
            F_ABOUT = C_SUB: F_ABOUTH = C_PRIMARY
            gHeroLight = True
        Case "soft"
            F_HDR = Mix(C_PRIMARY, C_WHITE, 0.86): F_HT1 = C_HDARK: F_HT2 = C_PRIMARY
            F_PILL = C_WHITE: F_PILLTR = 0: F_PILLT = C_PRIMARY
            F_PANEL = Mix(C_BG, C_WHITE, 0.6): F_PANELL = Mix(C_TINT, C_GREY, 0.25): F_PT = C_HDARK: F_PX = C_GREY
            F_SEL = C_HDARK: F_SELT = C_WHITE: F_UNSEL = C_TINT: F_UNSELT = C_SUB
            F_NAV = C_WHITE: F_NAVT = C_HDARK: F_NAVL = Mix(C_TINT, C_GREY, 0.3)
            F_ABOUT = C_SUB: F_ABOUTH = C_PRIMARY
            gHeroLight = True
        Case Else
            F_HDR = C_PRIMARY: F_HDR2 = Mix(C_PRIMARY, C_HDARK, 0.55): F_HT1 = C_WHITE: F_HT2 = C_ACCENT_SOFT
            F_PILL = C_WHITE: F_PILLTR = 0.82: F_PILLT = C_WHITE
            F_PANEL = C_WHITE: F_PT = C_HDARK: F_PX = C_GREY
            F_SEL = C_PRIMARY: F_SELT = C_WHITE: F_UNSEL = C_BG: F_UNSELT = C_GREY
            F_NAV = C_WHITE: F_NAVT = C_HDARK: F_NAVL = Mix(C_TINT, C_GREY, 0.3)
            F_ABOUT = C_SUB: F_ABOUTH = C_PRIMARY
    End Select
End Sub

Private Sub ApplyFrame()
    FrameColors gStyle
    ' the header illustration takes the colour of the header end it sits on
    If gHeroLight Then
        HX_DARK = HexOf(F_HDR)
        HX_DEEP = HX_DARK
    ElseIf F_HDR2 >= 0 Then
        HX_DARK = HexOf(F_HDR2)
        HX_DEEP = HX_DARK
    End If
End Sub

Private Sub StyleShapeFill(ByVal shp As Shape, ByVal c1 As Long, ByVal c2 As Long)
    ' solid fill, or a left-to-right gradient when c2 >= 0
    If c2 < 0 Then
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = c1
    Else
        shp.Fill.ForeColor.RGB = c1
        shp.Fill.BackColor.RGB = c2
        shp.Fill.TwoColorGradient msoGradientVertical, 1
        shp.Fill.ForeColor.RGB = c1
        shp.Fill.BackColor.RGB = c2
    End If
End Sub

Private Sub DesignTile(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal isOn As Boolean, ByVal caption As String)
    Dim shp As Shape
    Set shp = AddCard(wsDash, nm, x, y, 156, 104, C_SURF2, 0.08, False)
    shp.Line.Visible = msoTrue
    If isOn Then
        shp.Line.ForeColor.RGB = C_ACCENT
        shp.Line.Weight = 2.5
    Else
        shp.Line.ForeColor.RGB = C_LINE
        shp.Line.Weight = 1
    End If
    shp.OnAction = "PickDesign"
    Set shp = AddText(wsDash, nm & "_cap", caption, x, y + 106, 156, 18, 10.5, C_INK, 2, "", msoAlignCenter)
    shp.OnAction = "PickDesign"
End Sub

Private Sub DrawDesignPanel()
    ' gallery shown by the Design button (hidden until then): Flagship night / day, then the classic styles and colours
    Dim x As Single, y As Single, tx As Single, yS As Single, yP As Single
    Dim styles As Variant, cols As Variant, sw As Variant, tones As Variant, accs As Variant
    Dim ap As Long, alt As Long, aa As Long
    Dim langs As Variant, curLang As String
    Dim i As Long, j As Long
    Dim shp As Shape
    Dim nm As String
    x = MAIN_X + 20
    If IsFlagship() Then y = FL_TOP + 10 Else y = KPI_Y
    Set shp = AddCard(wsDash, "dsg_bg", x, y, 708, IIf(IsFlagship(), 706, 646), C_CARD, 0.04, True)
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = C_LINE
    AddText wsDash, "dsg_title", T("dsg_title"), x + 20, y + 10, 400, 30, 16, C_INK, 2
    AddText wsDash, "dsg_note", IIf(IsFlagship(), T("fl_note"), T("dsg_note")), x + 20, y + 38, 600, 18, 10, C_INK2, 3
    Set shp = AddButton(wsDash, "dsg_close", ChrW(215), "ShowDesigns", x + 668, y + 12, 26, 24, C_SURF2, C_INK, C_LINE, "")

    ' Flagship: two large tiles with a small preview of the layout
    AddText wsDash, "dsg_lbl_f", T("fl_flag"), x + 20, y + 62, 300, 20, 12, C_PRIMARY, 2
    tones = Array("night", "day")
    For i = 0 To 1
        tx = x + 20 + i * 340
        nm = "dsg_f_" & tones(i)
        FlagTile nm, tx, y + 84, CStr(tones(i)), (gStyle = "flagship" And gColors = tones(i))
        Set shp = AddText(wsDash, nm & "_cap", T("fl_" & tones(i)), tx, y + 190, 326, 18, 10.5, C_INK, 2, "", msoAlignCenter)
        shp.OnAction = "PickDesign"
    Next i

    ' Flagship colour sets (changed in place, no rebuild)
    AddText wsDash, "dsg_lbl_a", T("fl_accent"), x + 20, y + 216, 300, 20, 12, C_PRIMARY, 2
    accs = Array("indigo", "emerald", "ocean", "rose", "amber")
    For i = 0 To 4
        tx = x + 20 + i * 134
        nm = "dsg_a_" & accs(i)
        AccentRGB CStr(accs(i)), (gColors = "day"), ap, alt, aa
        Set shp = AddCard(wsDash, nm, tx, y + 240, 124, 34, C_SURF2, 0.5, False)
        shp.Line.Visible = msoTrue
        If IsFlagship() And gAccent = accs(i) Then
            shp.Line.ForeColor.RGB = C_ACCENT
            shp.Line.Weight = 2.5
        Else
            shp.Line.ForeColor.RGB = C_LINE
            shp.Line.Weight = 1
        End If
        shp.OnAction = "PickDesign"
        Set shp = wsDash.Shapes.AddShape(msoShapeOval, tx + 8, y + 246, 22, 22)
        shp.Name = nm & "_c"
        shp.Placement = xlFreeFloating
        StyleShapeFill shp, ap, aa
        shp.Line.Visible = msoFalse
        shp.OnAction = "PickDesign"
        Set shp = AddText(wsDash, nm & "_cap", T("acc_" & accs(i)), tx + 34, y + 240, 86, 34, 10.5, C_INK, 2)
        shp.OnAction = "PickDesign"
    Next i

    ' language: automatic (from the headers), English or Arabic (the dashboard is built again)
    AddText wsDash, "dsg_lbl_l", T("fl_lang"), x + 20, y + 286, 200, 20, 12, C_PRIMARY, 2
    AddText wsDash, "dsg_note_l", T("fl_lang_note"), x + 220, y + 286, 468, 20, 9.5, C_INK2, 3, "", AlignEnd()
    langs = Array("auto", "en", "ar")
    curLang = NameText("UD_Lang")
    If curLang <> "en" And curLang <> "ar" Then curLang = "auto"
    For i = 0 To 2
        tx = x + 20 + i * 224
        nm = "dsg_l_" & langs(i)
        Set shp = AddCard(wsDash, nm, tx, y + 308, 214, 34, C_SURF2, 0.5, False)
        shp.Line.Visible = msoTrue
        If langs(i) = curLang Then
            shp.Line.ForeColor.RGB = C_ACCENT
            shp.Line.Weight = 2.5
        Else
            shp.Line.ForeColor.RGB = C_LINE
            shp.Line.Weight = 1
        End If
        Select Case langs(i)
            Case "en": SetShapeText shp, T("lang_en_name"), 10.5, C_INK, 2, msoAlignCenter
            Case "ar": SetShapeText shp, T("lang_ar_name"), 10.5, C_INK, 2, msoAlignCenter
            Case Else: SetShapeText shp, T("fl_lang_auto"), 10.5, C_INK, 2, msoAlignCenter
        End Select
        shp.OnAction = "PickDesign"
    Next i

    ' v4 chart look of the Flagship design: 3D depth or flat (applied in place)
    If IsFlagship() Then
        AddText wsDash, "dsg_lbl_c", T("fl_charts"), x + 20, y + 354, 300, 20, 12, C_PRIMARY, 2
        langs = Array("3d", "flat")
        For i = 0 To 1
            tx = x + 20 + i * 224
            nm = "dsg_c_" & langs(i)
            Set shp = AddCard(wsDash, nm, tx, y + 376, 214, 34, C_SURF2, 0.5, False)
            shp.Line.Visible = msoTrue
            If (langs(i) = "3d") = Charts3D() Then
                shp.Line.ForeColor.RGB = C_ACCENT
                shp.Line.Weight = 2.5
            Else
                shp.Line.ForeColor.RGB = C_LINE
                shp.Line.Weight = 1
            End If
            SetShapeText shp, T("ch_" & langs(i)), 10.5, C_INK, 2, msoAlignCenter
            shp.OnAction = "PickDesign"
        Next i
        y = y + 60
    End If

    ' classic styles: mini preview of the header and the filter panel
    yS = y + 356
    styles = Array("dark", "light", "gradient", "soft")
    AddText wsDash, "dsg_lbl_s", T("fl_classic"), x + 20, yS, 300, 20, 12, C_PRIMARY, 2
    AddText wsDash, "dsg_note_s", T("fl_rebuild"), x + 220, yS, 468, 20, 9.5, C_INK2, 3, "", AlignEnd()
    For i = 0 To 3
        tx = x + 20 + i * 170
        nm = "dsg_s_" & styles(i)
        DesignTile nm, tx, yS + 22, (styles(i) = gStyle), T("st_" & styles(i))
        FrameColors CStr(styles(i))
        Set shp = AddCard(wsDash, nm & "_h", tx + 8, yS + 30, 140, 22, F_HDR, 0.15, False)
        StyleShapeFill shp, F_HDR, F_HDR2
        shp.OnAction = "PickDesign"
        Set shp = AddCard(wsDash, nm & "_p", tx + 8, yS + 58, 30, 60, F_PANEL, 0.12, False)
        If F_PANELL >= 0 Then
            shp.Line.Visible = msoTrue
            shp.Line.ForeColor.RGB = F_PANELL
        End If
        shp.OnAction = "PickDesign"
        Set shp = AddCard(wsDash, nm & "_k1", tx + 44, yS + 58, 48, 26, C_WHITE, 0.15, False)
        shp.OnAction = "PickDesign"
        Set shp = AddCard(wsDash, nm & "_k2", tx + 98, yS + 58, 50, 26, C_WHITE, 0.15, False)
        shp.OnAction = "PickDesign"
        Set shp = AddCard(wsDash, nm & "_k3", tx + 44, yS + 90, 104, 28, C_WHITE, 0.12, False)
        shp.OnAction = "PickDesign"
        Set shp = AddCard(wsDash, nm & "_b", tx + 52, yS + 100, 56, 10, C_PRIMARY, 0, False)
        shp.OnAction = "PickDesign"
    Next i
    FrameColors gStyle

    ' classic colours: swatches of each palette
    yP = y + 506
    cols = Array("activity", "slate", "navy", "graphite")
    AddText wsDash, "dsg_lbl_p", T("dsg_colors"), x + 20, yP, 200, 20, 12, C_PRIMARY, 2
    For i = 0 To 3
        tx = x + 20 + i * 170
        nm = "dsg_p_" & cols(i)
        Set shp = AddCard(wsDash, nm, tx, yP + 22, 156, 56, C_SURF2, 0.15, False)
        shp.Line.Visible = msoTrue
        If cols(i) = gColors And Not IsFlagship() Then
            shp.Line.ForeColor.RGB = C_ACCENT
            shp.Line.Weight = 2.5
        Else
            shp.Line.ForeColor.RGB = C_LINE
            shp.Line.Weight = 1
        End If
        shp.OnAction = "PickDesign"
        If cols(i) = "activity" Then sw = PalSwatch(gAct) Else sw = PalSwatch(CStr(cols(i)))
        For j = 0 To 4
            Set shp = wsDash.Shapes.AddShape(msoShapeOval, tx + 14 + j * 27, yP + 34, 22, 22)
            shp.Name = nm & "_c" & j
            shp.Placement = xlFreeFloating
            shp.Fill.Solid
            shp.Fill.ForeColor.RGB = sw(j)
            shp.Line.Visible = msoTrue
            shp.Line.ForeColor.RGB = C_WHITE
            shp.Line.Weight = 1.5
            shp.OnAction = "PickDesign"
        Next j
        Set shp = AddText(wsDash, nm & "_cap", T("pal_" & cols(i)), tx, yP + 80, 156, 18, 10.5, C_INK, 2, "", msoAlignCenter)
        shp.OnAction = "PickDesign"
    Next i

    For Each shp In wsDash.Shapes
        If Left$(shp.Name, 4) = "dsg_" Then shp.Visible = msoFalse
    Next shp
End Sub

Private Sub FlagTile(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal tone As String, ByVal isOn As Boolean)
    ' a small picture of the Flagship layout in its own night or day colours
    Dim bg As Long, cd As Long, ln As Long, p1 As Long, p2 As Long
    Dim shp As Shape
    Dim i As Long
    If tone = "day" Then
        bg = RGB(244, 245, 248): cd = RGB(255, 255, 254): ln = RGB(228, 231, 237)
    Else
        bg = RGB(11, 15, 25): cd = RGB(19, 25, 39): ln = RGB(39, 48, 69)
    End If
    AccentRGB gAccent, (tone = "day"), p1, p2, i
    Set shp = AddCard(wsDash, nm, x, y, 326, 104, bg, 0.08, False)
    shp.Line.Visible = msoTrue
    If isOn Then
        shp.Line.ForeColor.RGB = C_ACCENT
        shp.Line.Weight = 2.5
    Else
        shp.Line.ForeColor.RGB = C_LINE
        shp.Line.Weight = 1
    End If
    shp.OnAction = "PickDesign"
    FlagTilePart nm & "_pn", x + 8, y + 8, 40, 88, cd, ln, -1, -1
    FlagTilePart nm & "_st", x + 54, y + 8, 160, 40, cd, ln, -1, -1
    FlagTilePart nm & "_tx", x + 62, y + 16, 110, 6, p1, -1, p1, p2
    FlagTilePart nm & "_mx", x + 220, y + 8, 98, 40, cd, ln, -1, -1
    For i = 0 To 3
        FlagTilePart nm & "_k" & i, x + 54 + i * 66, y + 54, 60, 18, cd, ln, -1, -1
    Next i
    FlagTilePart nm & "_ch", x + 54, y + 78, 264, 18, cd, ln, -1, -1
    For i = 0 To 7
        FlagTilePart nm & "_b" & i, x + 64 + i * 30, y + 92 - (4 + (i Mod 4) * 2), 18, 4 + (i Mod 4) * 2, p1, -1, p1, p2
    Next i
End Sub

Private Sub FlagTilePart(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                         ByVal fillClr As Long, ByVal lineClr As Long, ByVal g1 As Long, ByVal g2 As Long)
    Dim shp As Shape
    Set shp = AddCard(wsDash, nm, x, y, w, h, fillClr, 0.2, False)
    If lineClr >= 0 Then
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = lineClr
        shp.Line.Weight = 0.75
    End If
    If g1 >= 0 Then StyleShapeFill shp, g1, g2
    shp.OnAction = "PickDesign"
End Sub

' ==========================================================================
' FLAGSHIP DESIGN (night / day)
' story card + main dimension | KPI row | trend + share | heat map + leaderboard | third chart + alerts
' ==========================================================================
Private Function IsFlagship() As Boolean
    IsFlagship = (gStyle = "flagship")
End Function

Private Function OnColor(ByVal c As Long) As Long
    ' white or dark text / icons on a filled colour, whichever reads better
    If Lum(c) < 0.5 Then OnColor = C_WHITE Else OnColor = C_HDARK
End Function

Private Function Lum(ByVal c As Long) As Double
    ' perceived lightness 0 (black) .. 1 (white)
    Lum = (0.299 * (c Mod 256) + 0.587 * ((c \ 256) Mod 256) + 0.114 * ((c \ 65536) Mod 256)) / 255
End Function

Private Function CardF(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Shape
    ' v5 glass card: 16 pt corners, a see-through fill over the aurora, hairline edge, a lit top edge
    ' and a soft shadow
    Dim shp As Shape
    Dim m As Single
    m = h
    If w < m Then m = w
    Set shp = AddCard(wsDash, nm, x, y, w, h, C_CARD, 16 / m, False)
    shp.Fill.Transparency = IIf(gColors = "day", 0.06, 0.2)
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = C_LINE
    shp.Line.Weight = 0.75
    CardShadow shp
    GlassEdge nm & "_hl", x, y, w
    Set CardF = shp
End Function

Private Sub GlassEdge(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single)
    ' the lit top edge of a glass card (white, nearly clear; it vanishes on the day canvas)
    Dim shp As Shape
    On Error Resume Next
    Set shp = wsDash.Shapes.AddLine(x + 18, y + 0.75, x + w - 18, y + 0.75)
    shp.Name = nm
    shp.Placement = xlFreeFloating
    shp.Line.ForeColor.RGB = C_WHITE
    shp.Line.Weight = 1
    shp.Line.Transparency = IIf(gColors = "day", 1, 0.8)
    Err.Clear
End Sub

Private Sub CardTitleF(ByVal key As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                       ByVal titleText As String, ByVal iconName As String, Optional ByVal withTag As Boolean = True, _
                       Optional ByVal subText As String = "")
    ' v5 card head: 3D icon, title, a quiet line under it saying what the chart shows, and the period tag
    Dim tw As Single
    AddSvg wsDash, "ico_card_" & key, iconName, x + 12, y + 10, 36, 36
    tw = 0
    If withTag And gMode <> "N" Then tw = 74
    If Len(subText) > 0 Then
        AddText wsDash, "card_" & key & "_title", ShortText(titleText, CLng((w - 80 - tw) / 7.2)), x + 54, y + 9, w - 70 - tw, 22, 13.5, C_INK, 1
        AddText wsDash, "card_" & key & "_sub", ShortText(subText, CLng((w - 80 - tw) / 5.2)), x + 54, y + 30, w - 70 - tw, 17, 9.5, C_INK2, 3
    Else
        AddText wsDash, "card_" & key & "_title", ShortText(titleText, CLng((w - 80 - tw) / 7.2)), x + 54, y + 12, w - 70 - tw, 32, 13.5, C_INK, 1
    End If
    If tw > 0 Then
        AddCard wsDash, "card_" & key & "_tagbg", x + w - 16 - tw + 8, y + 16, tw - 8, 22, C_SURF2, 0.5, False
        AddText wsDash, "card_" & key & "_tag", "", x + w - 16 - tw + 8, y + 16, tw - 8, 22, 9, C_INK2, 2, "=" & Adr(R_SET + 2, HC + 1), msoAlignCenter
    End If
End Sub

Private Function CardSub(ByVal slot As String) As String
    ' v5: the line under each chart title
    Select Case slot
        Case "A": CardSub = T("sub_top10") & "  " & ChrW(183) & "  " & hM1
        Case "B": CardSub = T("sub_trend")
        Case "C": CardSub = T("sub_avg")
        Case "D": CardSub = T("sub_share") & "  " & ChrW(183) & "  " & hM1
        Case "E": If gEByPeriod Then CardSub = T("sub_period") Else CardSub = T("sub_top8")
        Case "heat": CardSub = T("sub_heat")
        Case "rank": CardSub = T("sub_rank")
        Case "alerts": CardSub = T("sub_alerts")
        Case Else: CardSub = ""
    End Select
End Function

Private Sub DrawGlowF()
    ' v6 aurora: pools of the signature colours behind the glass cards - vivid at night, a pastel
    ' tint by day - kept to the top and the middle so that no cell-drawn card is tinted
    Dim g1 As Long, g2 As Long
    SigRGB g1, g2
    If gColors = "day" Then
        GlowShape "fx_glow1", 180, 0, 660, 300, g1, 0.84
        GlowShape "fx_glow2", 960, 0, 480, 250, g2, 0.86
        GlowShape "fx_glow3", 560, 330, 560, 300, C_ACCENT, 0.92
        GlowShape "fx_glow4", 300, 560, 420, 220, g2, 0.94
    Else
        GlowShape "fx_glow1", 180, 0, 660, 300, g1, 0.58
        GlowShape "fx_glow2", 960, 0, 480, 250, g2, 0.66
        GlowShape "fx_glow3", 560, 330, 560, 300, C_ACCENT, 0.84
        GlowShape "fx_glow4", 300, 560, 420, 220, g2, 0.86
    End If
End Sub

Private Sub GlowShape(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                      ByVal clr As Long, ByVal transp As Single)
    Dim shp As Shape
    Set shp = wsDash.Shapes.AddShape(msoShapeOval, x, y, w, h)
    shp.Name = nm
    shp.Placement = xlFreeFloating
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = clr
    shp.Fill.Transparency = transp
    shp.Line.Visible = msoFalse
    On Error Resume Next
    shp.SoftEdge.Radius = 100
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub DrawHeaderF()
    ' brand mark, title, data line, "showing" strip and the design button - straight on the canvas
    Dim shp As Shape
    Dim pill As String
    Dim w As Single, sx As Single
    Dim hero As Variant
    ' v4: the 3D icon of the activity, the title, the data line and a hairline rule under the header
    ' v5: the header sits beside the sidebar (the activity icon lives in the sidebar now)
    AddText wsDash, "hdr_title", gTitle, MAIN_X, 8, 440, 36, IIf(Len(gTitle) > 34, 19, 24), C_INK, 1
    pill = Format$(gRows, "#,##0") & " " & T("rows_word") & "   " & ChrW(183) & "   " & gSrcName
    If gMaxDate > 0 Then pill = FmtMonth(gMinDate) & " " & ChrW(8211) & " " & FmtMonth(gMaxDate) & "   " & ChrW(183) & "   " & pill
    AddText wsDash, "hdr_sub", pill, MAIN_X, 44, 440, 20, 10.5, C_INK2, 3
    AddLineShape wsDash, "hdr_rule", MAIN_X, 73, CANVAS_X + CANVAS_W, 73, C_LINE, 0.75, 0
    ' glass pills: what the dashboard shows, the language and the design gallery
    ' v6.1: an Animate button that replays the growth of the charts
    w = 200
    sx = CANVAS_X + CANVAS_W - 140 - 10 - 120 - 10 - 116 - 10 - 130 - 10 - w
    Set shp = AddCard(wsDash, "strip_bg", sx, 20, w, 36, C_CARD, 0.5, False)
    shp.Fill.Transparency = IIf(gColors = "day", 0.06, 0.2)
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = C_LINE
    shp.Line.Weight = 0.75
    AddSvg wsDash, "strip_ico", "calendar~m", sx + 12, 29, 18, 18
    AddText wsDash, "strip_text", "", sx + 36, 20, w - 48, 36, 9.5, C_INK, 3, "=" & Adr(R_SHOW, HC + 1)
    Set shp = AddButton(wsDash, "btn_play", T("play"), "PlayCharts", CANVAS_X + CANVAS_W - 140 - 10 - 120 - 10 - 116 - 10 - 130, 20, 130, 36, C_CARD, C_INK, C_LINE, "play")
    shp.Fill.Transparency = IIf(gColors = "day", 0.06, 0.2)
    ' v7: Present - the dashboard tours its own cards
    Set shp = AddButton(wsDash, "btn_present", T("present"), "PresentDashboard", CANVAS_X + CANVAS_W - 140 - 10 - 120 - 10 - 116, 20, 116, 36, C_CARD, C_INK, C_LINE, "megaphone")
    shp.Fill.Transparency = IIf(gColors = "day", 0.06, 0.2)
    Set shp = AddButton(wsDash, "btn_lang", IIf(gAR, T("lang_en_name"), T("lang_ar_name")), "ToggleLanguage", _
        CANVAS_X + CANVAS_W - 140 - 10 - 120, 20, 120, 36, C_CARD, C_INK, C_LINE, "globe")
    shp.Fill.Transparency = IIf(gColors = "day", 0.06, 0.2)
    Set shp = AddButton(wsDash, "btn_design2", T("dsg_title"), "ShowDesigns", CANVAS_X + CANVAS_W - 140, 20, 140, 36, C_PRIMARY, C_WHITE, -1, "gear")
    SigFill shp
    SigIcon "btn_design2_ico"
End Sub

Private Sub DrawKpiCardsF()
    ' v5 KPI tile: a lit line of the tile's own colour on top, the 3D icon on a halo of that colour,
    ' the caption, the figure with its change in a chip, a note when there is no comparison, and an
    ' area sparkline with an end dot (v6: a ring instead of the sparkline for percentage KPIs)
    Dim k As Long, r As Long
    Dim x As Single, y As Single
    Dim co As ChartObject
    Dim shp As Shape
    Dim hasChip As Boolean, isRing As Boolean
    Dim chgF As String, txtF As String
    Dim cx As Single, cy As Single
    For k = 0 To 5
        x = MAIN_X + k * KPI_STEP
        y = FL_KPI_Y
        r = R_KPI + k
        CardF "kpi" & (k + 1) & "_card", x, y, KPI_W, FL_KPI_H
        KpiGlow k, x, y
        Set shp = wsDash.Shapes.AddShape(msoShapeOval, x + 9, y + 8, 36, 36)
        shp.Name = "kpi" & (k + 1) & "_halo"
        shp.Placement = xlFreeFloating
        shp.Line.Visible = msoFalse
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = KpiColor(k)
        shp.Fill.Transparency = 0.84
        AddSvg wsDash, "ico_kpi" & (k + 1), kIcon(k), x + 11, y + 10, 32, 32
        Set shp = AddText(wsDash, "kpi" & (k + 1) & "_title", KpiCaption(kTitle(k)), x + 50, y + 10, KPI_W - 58, 32, 9.5, C_INK2, 3)
        On Error Resume Next
        If Not gAR Then shp.TextFrame2.TextRange.Font.Spacing = 0.9
        Err.Clear
        On Error GoTo 0
        hasChip = (gMode <> "N" And kPol(k) <> 0 And IsComparable(kKind(k)) And kKind(k) <> "blank")
        isRing = (kKind(k) = "ratio" And kFmt(k) = "p")
        If isRing Then
            ' v6: a percentage KPI shows its value as a ring instead of a sparkline
            isRing = ProBuildRing(k, x + KPI_W - 80, y + 44, 72, 72)
        End If
        If hasChip And isRing Then
            AddText wsDash, "kpi" & (k + 1) & "_value", "", x + 12, y + 44, KPI_W - 94, 32, 25, C_INK, 5, "=" & Adr(r, HC + 2)
        ElseIf hasChip Then
            AddText wsDash, "kpi" & (k + 1) & "_value", "", x + 12, y + 44, KPI_W - 94, 32, 25, C_INK, 5, "=" & Adr(r, HC + 2)
        Else
            AddText wsDash, "kpi" & (k + 1) & "_value", "", x + 12, y + 44, KPI_W - IIf(isRing, 94, 24), 32, 25, C_INK, 5, "=" & Adr(r, HC + 2)
        End If
        If hasChip Then
            ' short change for the chip: arrow and size of the change (points for ratios)
            chgF = Adr(r, HC + 5)
            If kKind(k) = "ratio" Then
                txtF = "TEXT(ABS(" & chgF & ")*100,""0.0"")&"" pt"""
            Else
                txtF = "TEXT(ABS(" & chgF & "),""0.0%"")"
            End If
            wsDash.Cells(k + 2, PC_K).Formula = "=IFERROR(IF(TRIM(" & Adr(r, HC + 7) & ")=""""," & """ """ & ",IF(" & chgF & ">=0," & _
                Lit(ChrW(9650)) & "," & Lit(ChrW(9660)) & ")&"" ""&" & txtF & ")," & """ """ & ")"
            wsDash.Cells(k + 2, PC_K + 1).Formula = "=IFERROR(IF(TRIM(" & Adr(r, HC + 8) & ")=""""," & """ """ & ",IF(" & chgF & ">=0," & _
                Lit(ChrW(9650)) & "," & Lit(ChrW(9660)) & ")&"" ""&" & txtF & ")," & """ """ & ")"
            ' the chip sits beside the figure, or under it when the tile has a ring
            If isRing Then
                cx = x + 12: cy = y + 84
            Else
                cx = x + KPI_W - 80: cy = y + 50
            End If
            AddCard wsDash, "kpi" & (k + 1) & "_pill", cx, cy, 68, 21, C_SURF2, 0.5, False
            AddText wsDash, "kpi" & (k + 1) & "_good", "", cx, cy, 68, 21, 9.5, C_POS, 2, "=" & Adr(k + 2, PC_K), msoAlignCenter
            AddText wsDash, "kpi" & (k + 1) & "_bad", "", cx, cy, 68, 21, 9.5, C_BAD, 2, "=" & Adr(k + 2, PC_K + 1), msoAlignCenter
        End If
        If isRing Then
            AddText wsDash, "kpi" & (k + 1) & "_neutral", "", x + 12, y + 86, KPI_W - 96, 28, 8.5, C_INK2, 3, "=" & Adr(r, HC + 9)
        Else
            AddText wsDash, "kpi" & (k + 1) & "_neutral", "", x + 12, y + 76, KPI_W - 24, 14, 8.5, C_INK2, 3, "=" & Adr(r, HC + 9)
        End If
        If HasSpark(k) And Not isRing Then
            ' area sparkline with an end dot; the v3 line sparkline if it cannot be built
            If Not ProBuildSpark(k, x + 8, y + 90, KPI_W - 16, 26) Then
                Set co = wsDash.ChartObjects.Add(x + 10, y + 92, KPI_W - 20, 22)
                co.Name = "spark_" & k & IIf(kPol(k) < 0, "_n", "_p")
                co.Placement = xlFreeFloating
                co.Chart.SetSourceData wsPivot.PivotTables("PT_Spark" & k).TableRange1
                co.Chart.ChartType = xlLine
                StyleSpark co, kPol(k)
            End If
        End If
    Next k
End Sub

Private Sub ApplyV5Finish()
    ' v5 parts that are gradients or depend on the tone: re-applied after a change of colours
    Dim shp As Shape
    Dim k As Long
    On Error Resume Next
    Set shp = DashShape("card_story")
    If Not shp Is Nothing Then HeroFill shp
    For k = 0 To 5
        Set shp = Nothing
        Set shp = DashShape("kpi" & (k + 1) & "_glow")
        If Not shp Is Nothing Then KpiGlow k, shp.Left - 22, shp.Top
    Next k
    Set shp = DashShape("btn_refresh")
    If Not shp Is Nothing Then SigFill shp
    Set shp = DashShape("btn_design2")
    If Not shp Is Nothing Then SigFill shp
    Set shp = DashShape("story_bloom1")
    If Not shp Is Nothing Then shp.Fill.ForeColor.RGB = C_WHITE
    ' glass transparency of the tone
    For Each shp In wsDash.Shapes
        If Right$(shp.Name, 5) = "_card" Or Left$(shp.Name, 5) = "card_" Then
            If shp.Name <> "card_story" And shp.Type = msoAutoShape Then
                If shp.Fill.ForeColor.RGB = C_CARD Then shp.Fill.Transparency = IIf(gColors = "day", 0.06, 0.2)
            End If
        End If
        If Right$(shp.Name, 3) = "_hl" Then shp.Line.Transparency = IIf(gColors = "day", 1, 0.8)
        Err.Clear
    Next shp
    Err.Clear
End Sub

Private Function ProBuildRing(ByVal k As Long, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Boolean
    ' v6 ring of a percentage KPI: the share filled in the tile's colour, the rest a faint track
    ' (helper cells: row k + 2, columns PC_R and PC_R + 1)
    Dim ch As Chart
    On Error GoTo Fail
    With wsDash
        .Cells(k + 2, PC_R).Formula = "=MAX(0,MIN(1,N(" & Adr(R_KPI + k, HC + 3) & ")))*" & AnimRef()
        .Cells(k + 2, PC_R + 1).Formula = "=MAX(0,1-" & .Cells(k + 2, PC_R).Address & ")"
    End With
    Set ch = ProNewChart("pro_R" & k, x, y, w, h)
    ProAddSeries ch, "val", "=" & PAddr(wsDash.Range(wsDash.Cells(k + 2, PC_R), wsDash.Cells(k + 2, PC_R + 1))), "", xlDoughnut
    ProStyle wsDash.ChartObjects("pro_R" & k)
    ProBuildRing = True
    Exit Function
Fail:
    Resume Cleanup
Cleanup:
    On Error Resume Next
    wsDash.ChartObjects("pro_R" & k).Delete
    Err.Clear
    ProBuildRing = False
End Function

Private Function KpiColor(ByVal k As Long) As Long
    ' the colour of KPI tile k: its own series colour, red for "lower is better" figures
    If kPol(k) < 0 Then KpiColor = C_BAD Else KpiColor = Pal(k + 1)
End Function

Private Sub KpiGlow(ByVal k As Long, ByVal x As Single, ByVal y As Single)
    ' the lit line on top of a KPI tile: its colour in the middle, fading out at both ends
    Dim shp As Shape
    Dim i As Long
    On Error Resume Next
    Set shp = DashShape("kpi" & (k + 1) & "_glow")
    If shp Is Nothing Then
        Set shp = wsDash.Shapes.AddShape(msoShapeRectangle, x + 22, y, KPI_W - 44, 2.5)
        shp.Name = "kpi" & (k + 1) & "_glow"
        shp.Placement = xlFreeFloating
        shp.Line.Visible = msoFalse
    End If
    With shp.Fill
        .Visible = msoTrue
        .ForeColor.RGB = KpiColor(k)
        .BackColor.RGB = KpiColor(k)
        .TwoColorGradient msoGradientVertical, 1
        .GradientStops.Insert KpiColor(k), 0.5, 0
        For i = 1 To .GradientStops.Count
            .GradientStops(i).Color.RGB = KpiColor(k)
            If .GradientStops(i).Position < 0.01 Or .GradientStops(i).Position > 0.99 Then
                .GradientStops(i).Transparency = 1
            Else
                .GradientStops(i).Transparency = 0
            End If
        Next i
    End With
    Err.Clear
End Sub

Private Function KpiCaption(ByVal s As String) As String
    ' executive caption: small capitals in English, the words as they are in Arabic
    s = ShortText(s, 30)
    If gAR Then KpiCaption = s Else KpiCaption = UCase$(s)
End Function

Private Sub ChartCardF(ByVal slot As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                       ByVal titleText As String, ByVal iconName As String, ByVal ptName As String, ByVal chType As Long)
    Dim co As ChartObject
    CardF "card_" & slot, x, y, w, h
    CardTitleF slot, x, y, w, titleText, iconName
    Set co = wsDash.ChartObjects.Add(x + 8, y + 52, w - 16, h - 60)
    co.Name = "chart_" & slot
    co.Placement = xlFreeFloating
    co.Chart.SetSourceData wsPivot.PivotTables(ptName).TableRange1
    co.Chart.ChartType = chType
    StyleChart co, slot
End Sub

' ==========================================================================
' v4 PRO CHARTS (Flagship design)
' The charts of the Flagship cards are drawn from live helper cells instead of being pivot
' charts. The helper cells read the pivot tables (INDEX), so every slicer still drives them,
' and the charts can carry what a pivot chart cannot: grey tracks behind ranking bars,
' gradient bars in varied colours, a trend drawn as a glowing area under a smooth line with
' its peak, its average and the last value marked, columns with their average line, a thin
' ring with its own legend, and area sparklines with an end dot in the KPI tiles.
' Each helper block lives in hidden columns from PRO_COL on; row 1 of a block's label column
' holds the number of filled rows, and workbook names (udPro_...) give each series exactly
' that many points. If a pro chart cannot be built, the card falls back to the pivot chart.
' ==========================================================================
Private Function ProCardF(ByVal slot As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal titleText As String, ByVal iconName As String, ByVal ptName As String, ByVal chType As Long) As Boolean
    ' v4: a Flagship card with its pro chart; the v3 pivot chart when the pro chart cannot be built
    Dim ok As Boolean
    Dim topY As Single
    Dim co As ChartObject
    CardF "card_" & slot, x, y, w, h
    CardTitleF slot, x, y, w, titleText, iconName, True, CardSub(slot)
    topY = y + 56
    If slot = "B" And gBTwo Then DrawTrendLegendF x + w - 16 - 74 - 12 - 300, y + 19
    If slot = "D" Then
        ok = ProBuildCard("D", x + 12, y + 66, 180, 180, ptName)
        If ok Then DrawDonutLegendF x + 204, y + 66, w - 218, 192
    Else
        ok = ProBuildCard(slot, x + 8, topY, w - 16, y + h - 8 - topY, ptName)
    End If
    If Not ok Then
        Set co = wsDash.ChartObjects.Add(x + 8, y + 52, w - 16, h - 60)
        co.Name = "chart_" & slot
        co.Placement = xlFreeFloating
        co.Chart.SetSourceData wsPivot.PivotTables(ptName).TableRange1
        co.Chart.ChartType = chType
        StyleChart co, slot
    End If
    ProCardF = ok
End Function

Private Function ProBuildCard(ByVal slot As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                              ByVal ptName As String) As Boolean
    ' draws the pro chart of one card (slot A, B, C, D or E) inside the given box; False when it failed
    Dim c0 As Long, n As Long, k As Long, r As Long
    Dim two As Boolean, cntC As String, labC As String
    Dim pt As PivotTable
    Dim ch As Chart
    Dim ser As Series
    Dim v1 As String, v2 As String, rng1 As String
    On Error GoTo Fail
    Set pt = wsPivot.PivotTables(ptName)
    Select Case slot
        Case "A": c0 = PC_A: n = 10: two = False
        Case "B": c0 = PC_B: n = 60: two = gBTwo
        Case "C": c0 = PC_C: n = 10: two = False
        Case "D": c0 = PC_D: n = 6: two = False
        Case Else: c0 = PC_E: n = 8: two = gETwo
    End Select
    If two Then v2 = PvRange(pt, 2, False, n) Else v2 = ""
    ProBlock c0, n, PvRange(pt, 1, True, n), PvRange(pt, 1, False, n), v2, PC_STRIDE, (slot = "A")
    cntC = PAddr(wsDash.Cells(1, c0))
    rng1 = PAddr(wsDash.Range(wsDash.Cells(2, c0 + 1), wsDash.Cells(n + 1, c0 + 1)))
    ' extra helper columns of each chart
    For k = 1 To n
        r = k + 1
        labC = wsDash.Cells(r, c0).Address
        v1 = wsDash.Cells(r, c0 + 1).Address
        Select Case slot
            Case "A", "E"
                ' grey track as long as the largest bar (it keeps its length while the bars grow)
                wsDash.Cells(r, c0 + 3).Formula = "=IF(" & labC & "="""",NA(),AGGREGATE(4,6," & rng1 & ")/MAX(0.01," & AnimRef() & "))"
            Case "B"
                ' average, label of the average at the first point (clear of the last-point marker), peak and last point
                wsDash.Cells(r, c0 + 3).Formula = "=IF(" & labC & "="""",NA(),AGGREGATE(1,6," & rng1 & "))"
                wsDash.Cells(r, c0 + 4).Formula = "=IF(" & k & "=1," & wsDash.Cells(r, c0 + 3).Address & ",NA())"
                wsDash.Cells(r, c0 + 5).Formula = "=IF(OR(" & labC & "=""""," & k & "=" & cntC & "),NA(),IF(" & v1 & "=AGGREGATE(4,6," & rng1 & ")," & v1 & ",NA()))"
                wsDash.Cells(r, c0 + 6).Formula = "=IF(" & k & "=" & cntC & "," & v1 & ",NA())"
            Case "C"
                wsDash.Cells(r, c0 + 3).Formula = "=IF(" & labC & "="""",NA(),AGGREGATE(1,6," & rng1 & "))"
            Case "D"
                ' share text and a coloured dot for the legend (empty when there is no slice)
                wsDash.Cells(r, c0 + 3).Formula = "=IF(" & labC & "="""","""",TEXT(N(" & v1 & ")/MAX(1E-300,AGGREGATE(9,6," & rng1 & ")),""0%""))"
                wsDash.Cells(r, c0 + 4).Formula = "=IF(" & labC & "="""",""""," & wsDash.Cells(1, c0 + 4).Address & ")"
                ' v5: length of the share bar (largest slice = full) and its track
                wsDash.Cells(r, c0 + 5).Formula = "=IF(" & labC & "="""",NA(),N(" & v1 & ")/MAX(1E-300,AGGREGATE(4,6," & rng1 & ")))"
                wsDash.Cells(r, c0 + 6).Formula = "=IF(" & labC & "="""",NA(),1)"
        End Select
    Next k
    If slot = "D" Then wsDash.Cells(1, c0 + 4).Value = ChrW(9679)

    Select Case slot
        Case "A"
            Set ch = ProNewChart("pro_A", x, y, w, h)
            ProAddSeries ch, "track", ProName("A_trk", c0 + 3, c0), ProName("A_lab", c0, c0), xlBarClustered
            ProAddSeries ch, "val", ProName("A_val", c0 + 1, c0), ProName("A_lab", c0, c0), xlBarClustered
        Case "C"
            Set ch = ProNewChart("pro_C", x, y, w, h)
            ProAddSeries ch, "val", ProName("C_val", c0 + 1, c0), ProName("C_lab", c0, c0), xlColumnClustered
            ProAddSeries ch, "avg", ProName("C_avg", c0 + 3, c0), ProName("C_lab", c0, c0), xlLine
        Case "E"
            Set ch = ProNewChart("pro_E", x, y, w, h)
            If gEByPeriod Then
                ProAddSeries ch, "val", ProName("E_val", c0 + 1, c0), ProName("E_lab", c0, c0), xlColumnClustered
                If two Then ProAddSeries ch, "val2", ProName("E_val2", c0 + 2, c0), ProName("E_lab", c0, c0), xlColumnClustered
            ElseIf two Then
                ProAddSeries ch, "val", ProName("E_val", c0 + 1, c0), ProName("E_lab", c0, c0), xlBarClustered
                ProAddSeries ch, "val2", ProName("E_val2", c0 + 2, c0), ProName("E_lab", c0, c0), xlBarClustered
            Else
                ProAddSeries ch, "track", ProName("E_trk", c0 + 3, c0), ProName("E_lab", c0, c0), xlBarClustered
                ProAddSeries ch, "val", ProName("E_val", c0 + 1, c0), ProName("E_lab", c0, c0), xlBarClustered
            End If
        Case "D"
            Set ch = ProNewChart("pro_D", x, y, h, h)
            ProAddSeries ch, "val", ProName("D_val", c0 + 1, c0), ProName("D_lab", c0, c0), xlDoughnut
        Case "B"
            Set ch = ProNewChart("pro_B", x, y, w, h)
            ProAddSeries ch, "area", ProName("B_val", c0 + 1, c0), ProName("B_lab", c0, c0), xlArea
            ProAddSeries ch, "line", ProName("B_val", c0 + 1, c0), ProName("B_lab", c0, c0), xlLine
            ProAddSeries ch, "avg", ProName("B_avg", c0 + 3, c0), ProName("B_lab", c0, c0), xlLine
            ProAddSeries ch, T("avg"), ProName("B_avgl", c0 + 4, c0), ProName("B_lab", c0, c0), xlLineMarkers
            ProAddSeries ch, "peak", ProName("B_peak", c0 + 5, c0), ProName("B_lab", c0, c0), xlLineMarkers
            ProAddSeries ch, "last", ProName("B_last", c0 + 6, c0), ProName("B_lab", c0, c0), xlLineMarkers
            If two Then
                Set ser = ProAddSeries(ch, "m2", ProName("B_val2", c0 + 2, c0), ProName("B_lab", c0, c0), xlLine)
                ser.AxisGroup = xlSecondary
            End If
    End Select
    ProStyle wsDash.ChartObjects("pro_" & slot)
    ProBuildCard = True
    Exit Function
Fail:
    Resume Cleanup
Cleanup:
    On Error Resume Next
    wsDash.ChartObjects("pro_" & slot).Delete
    Err.Clear
    ProBuildCard = False
End Function

Private Function ProBuildSpark(ByVal k As Long, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Boolean
    ' area sparkline of KPI k with a dot on the last month; False when it failed
    Dim c0 As Long, i As Long, nm As String, cntC As String
    Dim pt As PivotTable
    Dim ch As Chart
    On Error GoTo Fail
    Set pt = wsPivot.PivotTables("PT_Spark" & k)
    c0 = PC_S + 3 * k
    ProBlock c0, 60, PvRange(pt, 1, True, 60), PvRange(pt, 1, False, 60), "", 3
    cntC = PAddr(wsDash.Cells(1, c0))
    For i = 1 To 60
        wsDash.Cells(i + 1, c0 + 2).Formula = "=IF(" & i & "=" & cntC & "," & wsDash.Cells(i + 1, c0 + 1).Address & ",NA())"
    Next i
    nm = "pro_S" & k & IIf(kPol(k) < 0, "n", "p")
    Set ch = ProNewChart(nm, x, y, w, h)
    ProAddSeries ch, "area", ProName("S" & k & "_val", c0 + 1, c0), ProName("S" & k & "_lab", c0, c0), xlArea
    ProAddSeries ch, "line", ProName("S" & k & "_val", c0 + 1, c0), ProName("S" & k & "_lab", c0, c0), xlLine
    ProAddSeries ch, "last", ProName("S" & k & "_last", c0 + 2, c0), ProName("S" & k & "_lab", c0, c0), xlLineMarkers
    ProStyle wsDash.ChartObjects(nm)
    ProBuildSpark = True
    Exit Function
Fail:
    Resume Cleanup
Cleanup:
    On Error Resume Next
    wsDash.ChartObjects(nm).Delete
    Err.Clear
    ProBuildSpark = False
End Function

Private Sub ProBlock(ByVal c0 As Long, ByVal n As Long, ByVal labRng As String, ByVal valRng As String, ByVal val2Rng As String, _
                     ByVal nCols As Long, Optional ByVal numbered As Boolean = False)
    ' helper block: labels (text) and values of the first n rows of a pivot table, #N/A after the last row
    Dim k As Long, r As Long, labC As String, anim As String
    anim = AnimRef()
    With wsDash
        .Range(.Cells(1, c0), .Cells(n + 1, c0 + nCols - 1)).ClearContents
        .Cells(1, c0).Formula = "=MAX(1,COUNTIF(" & .Range(.Cells(2, c0), .Cells(n + 1, c0)).Address & ",""?*""))"
        For k = 1 To n
            r = k + 1
            labC = .Cells(r, c0).Address
            If numbered Then
                ' v5: place number before the name ("1   Riyadh")
                .Cells(r, c0).Formula = "=IFERROR(IF(INDEX(" & labRng & "," & k & ")&""""="""",""""," & Lit(k & "   ") & "&INDEX(" & labRng & "," & k & ")),"""")"
            Else
                .Cells(r, c0).Formula = "=IFERROR(INDEX(" & labRng & "," & k & ")&"""","""")"
            End If
            .Cells(r, c0 + 1).Formula = "=IF(" & labC & "="""",NA(),N(INDEX(" & valRng & "," & k & "))*" & anim & ")"
            If Len(val2Rng) > 0 Then .Cells(r, c0 + 2).Formula = "=IF(" & labC & "="""",NA(),N(INDEX(" & val2Rng & "," & k & "))*" & anim & ")"
        Next k
    End With
End Sub

Private Function AnimRef() As String
    ' v6: the cell holding the growth factor of the charts (1 = full size); set to 1 when first used
    If IsEmpty(wsDash.Cells(1, PC_ANIM).Value) Then wsDash.Cells(1, PC_ANIM).Value = 1
    AnimRef = PAddr(wsDash.Cells(1, PC_ANIM))
End Function

Private Sub AnimateCharts()
    ' v6: after a build or a refresh the charts grow from zero to their values (about half a second);
    ' the value scales are held still meanwhile so that the bars grow instead of rescaling
    Dim co As ChartObject
    Dim i As Long
    Dim t As Single
    Dim calcRng As Range
    On Error GoTo Fail
    If Not IsFlagship() Then Exit Sub
    If wsDash Is Nothing Then Exit Sub
    If ActiveSheet.Name <> wsDash.Name Then Exit Sub
    Set calcRng = wsDash.Range(wsDash.Cells(1, PRO_COL), wsDash.Cells(70, PC_LAST))
    For Each co In wsDash.ChartObjects
        If Left$(co.Name, 4) = "pro_" Then
            Select Case Mid$(co.Name, 5, 1)
                Case "A", "B", "C", "E"
                    With co.Chart.Axes(xlValue, xlPrimary)
                        .MaximumScale = .MaximumScale
                        .MinimumScale = .MinimumScale
                    End With
                    If co.Chart.HasAxis(xlValue, xlSecondary) Then
                        With co.Chart.Axes(xlValue, xlSecondary)
                            .MaximumScale = .MaximumScale
                            .MinimumScale = .MinimumScale
                        End With
                    End If
            End Select
        End If
    Next co
    Application.ScreenUpdating = True
    For i = 0 To 14
        wsDash.Cells(1, PC_ANIM).Value = 1 - (1 - i / 14) ^ 3
        calcRng.Calculate
        DoEvents
        t = Timer
        Do While Timer - t < 0.025 And Timer >= t
            DoEvents
        Loop
    Next i
Done:
    On Error Resume Next
    wsDash.Cells(1, PC_ANIM).Value = 1
    wsDash.Range(wsDash.Cells(1, PRO_COL), wsDash.Cells(70, PC_LAST)).Calculate
    For Each co In wsDash.ChartObjects
        If Left$(co.Name, 4) = "pro_" Then
            co.Chart.Axes(xlValue, xlPrimary).MaximumScaleIsAuto = True
            co.Chart.Axes(xlValue, xlPrimary).MinimumScaleIsAuto = True
            If co.Chart.HasAxis(xlValue, xlSecondary) Then
                co.Chart.Axes(xlValue, xlSecondary).MaximumScaleIsAuto = True
                co.Chart.Axes(xlValue, xlSecondary).MinimumScaleIsAuto = True
            End If
            ProStyle co
        End If
    Next co
    Err.Clear
    Exit Sub
Fail:
    Resume Done
End Sub

Private Function ProName(ByVal key As String, ByVal c As Long, ByVal c0 As Long) As String
    ' a hidden workbook name over one helper column, exactly as long as the filled rows,
    ' returned as the reference a chart series uses
    Dim nm As String
    nm = "udPro_" & key
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    Err.Clear
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="=OFFSET(" & PAddr(wsDash.Cells(2, c)) & ",0,0," & PAddr(wsDash.Cells(1, c0)) & ",1)", Visible:=False
    ProName = "='" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & nm
End Function

Private Function ProNewChart(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Chart
    Dim co As ChartObject
    On Error Resume Next
    wsDash.ChartObjects(nm).Delete
    Err.Clear
    On Error GoTo 0
    Set co = wsDash.ChartObjects.Add(x, y, w, h)
    co.Name = nm
    co.Placement = xlFreeFloating
    ' a new chart can pick up the cells around the active cell: start empty
    Do While co.Chart.SeriesCollection.Count > 0
        co.Chart.SeriesCollection(1).Delete
    Loop
    Set ProNewChart = co.Chart
End Function

Private Function ProAddSeries(ByVal ch As Chart, ByVal nm As String, ByVal valRef As String, ByVal labRef As String, ByVal tp As Long) As Series
    Dim ser As Series
    Set ser = ch.SeriesCollection.NewSeries
    ser.Values = valRef
    If Len(labRef) > 0 Then ser.XValues = labRef
    ser.ChartType = tp
    ser.Name = nm
    Set ProAddSeries = ser
End Function

Private Sub ProStyle(ByVal co As ChartObject)
    ' colours and finish of a pro chart: run at build, on Refresh and when the colours change
    Dim ch As Chart
    Dim ser As Series
    Dim slot As String, sn As String, fmt As String
    Dim i As Long, p As Long, off As Long, sk As Long
    Dim clr As Long
    Dim neg As Boolean, horiz As Boolean
    Dim grp As ChartGroup
    On Error Resume Next
    Set ch = co.Chart
    slot = Mid$(co.Name, 5, 1)
    ch.HasTitle = False
    ch.HasLegend = False
    ch.PlotVisibleOnly = False
    ch.DisplayBlanksAs = xlNotPlotted
    ch.ChartArea.Format.Fill.Visible = msoFalse
    ch.ChartArea.Format.Line.Visible = msoFalse
    ch.PlotArea.Format.Fill.Visible = msoFalse
    ch.PlotArea.Format.Line.Visible = msoFalse
    With ch.ChartArea.Format.TextFrame2.TextRange.Font
        .Name = gFontMed
        .Bold = msoFalse
        .Size = 9.5
        .Fill.ForeColor.RGB = C_INK2
    End With

    ' ---- KPI sparkline ----
    If slot = "S" Then
        sk = Val(Mid$(co.Name, 6, 1))
        neg = (Right$(co.Name, 1) = "n")
        If neg Then clr = C_BAD Else clr = Pal(sk + 1)
        ch.HasAxis(xlCategory, xlPrimary) = False
        ch.HasAxis(xlValue, xlPrimary) = False
        ch.PlotArea.InsideLeft = 2
        ch.PlotArea.InsideTop = 3
        ch.PlotArea.InsideWidth = co.Width - 8
        ch.PlotArea.InsideHeight = co.Height - 5
        For i = 1 To ch.SeriesCollection.Count
            Set ser = ch.SeriesCollection(i)
            Select Case ser.Name
                Case "area": ProFadeArea ser, clr, 0.62, 1
                Case "line"
                    ProLine ser, clr, 2, False
                    ProLift ser.Format, clr, 2, 3
                Case "last": ProDot ser, clr, C_CARD, 6, 1.5
            End Select
        Next i
        Exit Sub
    End If

    ' ---- v5 share bars of the doughnut legend ----
    If slot = "L" Then
        ch.HasAxis(xlCategory, xlPrimary) = False
        ch.HasAxis(xlValue, xlPrimary) = False
        ch.PlotArea.InsideLeft = 0
        ch.PlotArea.InsideTop = 0
        ch.PlotArea.InsideWidth = co.Width
        ch.PlotArea.InsideHeight = co.Height
        ch.Axes(xlValue).MinimumScale = 0
        ch.Axes(xlValue).MaximumScale = 1
        ch.Axes(xlCategory).ReversePlotOrder = True
        Set grp = ch.BarGroups(1)
        grp.Overlap = 100
        grp.GapWidth = 500
        For i = 1 To ch.SeriesCollection.Count
            Set ser = ch.SeriesCollection(i)
            ser.HasDataLabels = False
            ser.Format.Line.Visible = msoFalse
            If ser.Name = "track" Then
                SolidFill ser.Format.Fill, C_SURF2
            Else
                For p = 1 To ser.Points.Count
                    SolidFill ser.Points(p).Format.Fill, Pal(p)
                Next p
            End If
        Next i
        Exit Sub
    End If

    ' ---- v6 ring of a percentage KPI ----
    If slot = "R" Then
        sk = Val(Mid$(co.Name, 6, 1))
        clr = KpiColor(sk)
        ch.ChartGroups(1).DoughnutHoleSize = 70
        ch.ChartGroups(1).FirstSliceAngle = 0
        ch.PlotArea.InsideLeft = 4
        ch.PlotArea.InsideTop = 4
        ch.PlotArea.InsideWidth = co.Width - 8
        ch.PlotArea.InsideHeight = co.Height - 8
        Set ser = ch.SeriesCollection(1)
        ser.HasDataLabels = False
        ser.Format.Line.Visible = msoFalse
        SolidFill ser.Points(1).Format.Fill, clr
        Pro3D ser.Points(1).Format, 4
        ProNeon ser.Points(1).Format, clr, 5
        SolidFill ser.Points(2).Format.Fill, C_SURF2
        ser.Points(1).Format.Line.Visible = msoFalse
        ser.Points(2).Format.Line.Visible = msoFalse
        Exit Sub
    End If

    ' ---- v5 gauge of the headline card: half a ring, the rest of the ring faint, the lower half clear ----
    If slot = "G" Then
        ch.ChartGroups(1).DoughnutHoleSize = 76
        ch.ChartGroups(1).FirstSliceAngle = 270
        ch.PlotArea.InsideLeft = 4
        ch.PlotArea.InsideTop = 4
        ch.PlotArea.InsideWidth = co.Width - 8
        ch.PlotArea.InsideHeight = co.Height - 8
        Set ser = ch.SeriesCollection(1)
        ser.HasDataLabels = False
        ser.Format.Line.Visible = msoFalse
        With ser.Points(1).Format.Fill
            .Visible = msoTrue
            .ForeColor.RGB = C_WHITE
            .BackColor.RGB = RGB(255, 214, 110)
            .TwoColorGradient msoGradientVertical, 1
        End With
        Pro3D ser.Points(1).Format, 6
        On Error Resume Next
        ser.Points(1).Format.Glow.Color.RGB = C_WHITE
        ser.Points(1).Format.Glow.Radius = 6
        ser.Points(1).Format.Glow.Transparency = 0.55
        ser.Points(2).Format.Fill.Visible = msoTrue
        ser.Points(2).Format.Fill.Solid
        ser.Points(2).Format.Fill.ForeColor.RGB = C_WHITE
        ser.Points(2).Format.Fill.Transparency = 0.8
        ser.Points(3).Format.Fill.Visible = msoFalse
        For p = 1 To 3
            ser.Points(p).Format.Line.Visible = msoFalse
        Next p
        Exit Sub
    End If

    ' ---- doughnut with its own legend ----
    If slot = "D" Then
        ch.ChartGroups(1).DoughnutHoleSize = 72
        ch.ChartGroups(1).FirstSliceAngle = 0
        ch.PlotArea.InsideLeft = 6
        ch.PlotArea.InsideTop = 6
        ch.PlotArea.InsideWidth = co.Width - 12
        ch.PlotArea.InsideHeight = co.Height - 12
        Set ser = ch.SeriesCollection(1)
        ser.HasDataLabels = False
        SolidFill ser.Format.Fill, C_PRIMARY
        Pro3D ser.Format, 7
        For p = 1 To ser.Points.Count
            SolidFill ser.Points(p).Format.Fill, Pal(p)
            ser.Points(p).Format.Line.Visible = msoTrue
            ser.Points(p).Format.Line.ForeColor.RGB = C_CARD
            ser.Points(p).Format.Line.Weight = 3
            Pro3D ser.Points(p).Format, 7
            ProNeon ser.Points(p).Format, Pal(p), 5
        Next p
        Exit Sub
    End If

    horiz = (slot = "A" Or (slot = "E" And Not gEByPeriod))
    Select Case slot
        Case "A": fmt = gFmtA: off = 0
        Case "B": fmt = gFmtB: off = 0
        Case "C": fmt = gFmtC: off = 2
        Case Else: fmt = gFmtE: off = 4
    End Select

    ' ---- axes: quiet labels, no axis lines, dashed guides only on the trend ----
    With ch.Axes(xlCategory, xlPrimary)
        .MajorTickMark = xlNone
        .TickLabels.Font.Name = gFontMed
        .TickLabels.Font.Size = IIf(horiz, 10, 9)
        .TickLabels.Font.Color = IIf(horiz, C_INK, C_INK2)
        .Format.Line.Visible = IIf(slot = "B" Or slot = "C" Or slot = "E", msoTrue, msoFalse)
        .Format.Line.ForeColor.RGB = C_LINE
        .Format.Line.Weight = 0.75
        If horiz Then .ReversePlotOrder = True
        If slot = "B" Then .AxisBetweenCategories = False
    End With
    With ch.Axes(xlValue, xlPrimary)
        .MinimumScale = 0
        .Format.Line.Visible = msoFalse
        .MajorTickMark = xlNone
        If slot = "B" Then
            .MinimumScaleIsAuto = True
            .HasMajorGridlines = True
            .MajorGridlines.Format.Line.ForeColor.RGB = C_LINE
            .MajorGridlines.Format.Line.Weight = 0.5
            .MajorGridlines.Format.Line.DashStyle = msoLineDash
            .TickLabels.NumberFormat = fmt
            .TickLabels.Font.Name = gFontNum
            .TickLabels.Font.Size = 9
            .TickLabels.Font.Color = C_INK2
        Else
            .HasMajorGridlines = False
            .TickLabelPosition = xlTickLabelPositionNone
        End If
    End With
    If slot <> "B" Then
        If horiz Then Set grp = ch.BarGroups(1) Else Set grp = ch.ColumnGroups(1)
        If ch.SeriesCollection(1).Name = "track" Then grp.Overlap = 100 Else grp.Overlap = -10
        If slot = "A" Then
            grp.GapWidth = 130
        ElseIf horiz Then
            grp.GapWidth = 55
        Else
            grp.GapWidth = 70
        End If
    End If

    ' ---- series ----
    For i = 1 To ch.SeriesCollection.Count
        Set ser = ch.SeriesCollection(i)
        sn = ser.Name
        Select Case sn
            Case "track"
                SolidFill ser.Format.Fill, C_SURF2
                ser.Format.Line.Visible = msoFalse
                ser.HasDataLabels = False
            Case "val", "val2"
                ser.Format.Line.Visible = msoFalse
                If sn = "val2" Then
                    ProGrad ser.Format.Fill, C_DN3, horiz
                ElseIf slot = "C" And gHasC Then
                    ProGrad ser.Format.Fill, C_BAD, horiz
                ElseIf (slot = "E" And (gEByPeriod Or gETwo)) Then
                    ProGrad ser.Format.Fill, C_PRIMARY, horiz
                Else
                    ' one colour per item, deepening toward the end of the bar
                    ProGrad ser.Format.Fill, Pal(1 + off), horiz
                    For p = 1 To ser.Points.Count
                        ProGrad ser.Points(p).Format.Fill, Pal(p + off), horiz
                    Next p
                End If
                ' 3D depth: rounded, lit bars with a soft shadow (flat when chosen in the gallery);
                ' v6: a glow of each bar's colour on the night canvas
                Pro3D ser.Format, IIf(horiz, 6, 9)
                For p = 1 To ser.Points.Count
                    Pro3D ser.Points(p).Format, IIf(horiz, 6, 9)
                    If sn = "val2" Then
                        ProNeon ser.Points(p).Format, C_DN3, 5
                    ElseIf (slot = "C" And gHasC) Then
                        ProNeon ser.Points(p).Format, C_BAD, 5
                    ElseIf (slot = "E" And (gEByPeriod Or gETwo)) Then
                        ProNeon ser.Points(p).Format, C_PRIMARY, 5
                    Else
                        ProNeon ser.Points(p).Format, Pal(p + off), 5
                    End If
                Next p
                ser.HasDataLabels = True
                With ser.DataLabels
                    .NumberFormat = fmt
                    .Position = xlLabelPositionOutsideEnd
                    .Format.TextFrame2.TextRange.Font.Name = gFontNum
                    .Format.TextFrame2.TextRange.Font.Size = 9.5
                    .Format.TextFrame2.TextRange.Font.Bold = msoTrue
                    .Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = C_INK
                End With
                If ser.Points.Count > 14 Then ser.HasDataLabels = False
            Case "avg"
                ProLine ser, C_INK2, 1, False
                ser.Format.Line.DashStyle = msoLineDash
                ser.Format.Line.Transparency = 0.15
            Case "area"
                ProFadeArea ser, C_PRIMARY, 0.6, 0.97
            Case "line"
                ProLine ser, C_PRIMARY, 2.75, True
                ProLift ser.Format, C_PRIMARY, 4, 6
            Case "m2"
                ProLine ser, C_ACCENT, 2, True
                ser.Format.Line.DashStyle = msoLineSysDash
                ProLift ser.Format, C_ACCENT, 3, 5
            Case "peak"
                ProDot ser, C_ACCENT, C_CARD, 9, 2
                ProPointLabel ser, """" & ChrW(9650) & " """ & fmt, OnColor(C_ACCENT), xlLabelPositionAbove, True
                ' v5: the peak figure in a pill of the accent colour
                ser.DataLabels.Format.Fill.Visible = msoTrue
                ser.DataLabels.Format.Fill.Solid
                ser.DataLabels.Format.Fill.ForeColor.RGB = C_ACCENT
                ser.DataLabels.Format.AutoShapeType = msoShapeRoundedRectangle
                ser.DataLabels.Format.TextFrame2.MarginLeft = 6
                ser.DataLabels.Format.TextFrame2.MarginRight = 6
            Case "last"
                ProDot ser, C_CARD, C_PRIMARY, 11, 3
                ProPointLabel ser, fmt, C_INK, xlLabelPositionAbove, True
            Case Else
                ' label of the average line, at its first point
                ser.Format.Line.Visible = msoFalse
                ser.MarkerStyle = xlMarkerStyleNone
                ProPointLabel ser, fmt, C_INK2, xlLabelPositionAbove, False
                ser.DataLabels.ShowSeriesName = True
                ser.DataLabels.Separator = " "
        End Select
    Next i
    ' second measure of the trend on its own scale, on the right
    If ch.HasAxis(xlValue, xlSecondary) Then
        With ch.Axes(xlValue, xlSecondary)
            .Format.Line.Visible = msoFalse
            .MajorTickMark = xlNone
            .TickLabels.NumberFormat = gFmtB2
            .TickLabels.Font.Name = gFontNum
            .TickLabels.Font.Size = 9
            .TickLabels.Font.Color = C_ACCENT
        End With
    End If
    Err.Clear
End Sub

Private Sub Pro3D(ByVal f As ChartFormat, ByVal inset As Single)
    ' 3D depth of bars, columns and the ring: a round bevel lit from above, a plastic finish and a
    ' soft shadow under it; the flat look removes all of it
    On Error Resume Next
    If Charts3D() Then
        With f.ThreeD
            .BevelTopType = msoBevelCircle
            .BevelTopInset = inset
            .BevelTopDepth = inset * 0.7
            .BevelBottomType = msoBevelNone
            .PresetMaterial = msoMaterialPlastic
            .PresetLighting = msoLightRigBalanced
            .LightAngle = 300
        End With
        With f.Shadow
            .Visible = msoTrue
            .ForeColor.RGB = RGB(0, 0, 0)
            .Transparency = IIf(gColors = "day", 0.78, 0.5)
            .OffsetX = 0
            .OffsetY = 3
            .Blur = 6
        End With
    Else
        f.ThreeD.BevelTopType = msoBevelNone
        f.Shadow.Visible = msoFalse
    End If
    Err.Clear
End Sub

Private Sub ProNeon(ByVal f As ChartFormat, ByVal clr As Long, Optional ByVal radius As Single = 6)
    ' v6 night canvas: bars, lines and the ring glow softly in their own colour (nothing by day)
    On Error Resume Next
    If gColors <> "day" And Charts3D() Then
        f.Glow.Color.RGB = clr
        f.Glow.Radius = radius
        f.Glow.Transparency = 0.62
    Else
        f.Glow.Radius = 0
    End If
    Err.Clear
End Sub

Private Sub ProLift(ByVal f As ChartFormat, ByVal clr As Long, ByVal dy As Single, ByVal blur As Single)
    ' 3D depth of a line: it floats above the card with a coloured shadow and a glow
    ' (v6: a stronger neon glow on the night canvas)
    On Error Resume Next
    If Charts3D() Then
        With f.Shadow
            .Visible = msoTrue
            .ForeColor.RGB = clr
            .Transparency = 0.6
            .OffsetX = 0
            .OffsetY = dy
            .Blur = blur
        End With
        f.Glow.Color.RGB = clr
        f.Glow.Radius = IIf(gColors = "day", 3, 7)
        f.Glow.Transparency = IIf(gColors = "day", 0.88, 0.6)
    Else
        f.Shadow.Visible = msoFalse
        f.Glow.Radius = 0
    End If
    Err.Clear
End Sub

Private Sub ProGrad(ByVal ff As FillFormat, ByVal clr As Long, ByVal alongX As Boolean)
    ' a colour that deepens toward the end of the bar (or toward the top of the column)
    Dim i As Long, soft As Long
    On Error Resume Next
    soft = Mix(clr, C_CARD, 0.42)
    ff.Visible = msoTrue
    ff.ForeColor.RGB = clr
    ff.BackColor.RGB = soft
    If alongX Then ff.TwoColorGradient msoGradientVertical, 1 Else ff.TwoColorGradient msoGradientHorizontal, 1
    For i = 1 To ff.GradientStops.Count
        ff.GradientStops(i).Transparency = 0
        If (ff.GradientStops(i).Position < 0.5) = alongX Then
            ff.GradientStops(i).Color.RGB = soft
        Else
            ff.GradientStops(i).Color.RGB = clr
        End If
    Next i
    If Err.Number <> 0 Then
        Err.Clear
        ff.Solid
        ff.ForeColor.RGB = clr
    End If
    Err.Clear
End Sub

Private Sub ProFadeArea(ByVal ser As Series, ByVal clr As Long, ByVal topTransp As Single, ByVal footTransp As Single)
    ' area under a line: the colour glows under the line and fades out toward the axis
    Dim i As Long
    On Error Resume Next
    ser.Format.Line.Visible = msoFalse
    With ser.Format.Fill
        .Visible = msoTrue
        .ForeColor.RGB = clr
        .BackColor.RGB = clr
        .TwoColorGradient msoGradientHorizontal, 1
        For i = 1 To .GradientStops.Count
            .GradientStops(i).Color.RGB = clr
            If .GradientStops(i).Position < 0.5 Then
                .GradientStops(i).Transparency = topTransp
            Else
                .GradientStops(i).Transparency = footTransp
            End If
        Next i
    End With
    If Err.Number <> 0 Then
        Err.Clear
        ser.Format.Fill.Solid
        ser.Format.Fill.ForeColor.RGB = clr
        ser.Format.Fill.Transparency = 0.85
    End If
    Err.Clear
End Sub

Private Sub ProLine(ByVal ser As Series, ByVal clr As Long, ByVal wt As Single, ByVal smoothIt As Boolean)
    On Error Resume Next
    ser.MarkerStyle = xlMarkerStyleNone
    ser.Format.Line.Visible = msoTrue
    ser.Format.Line.ForeColor.RGB = clr
    ser.Format.Line.Weight = wt
    ser.Format.Line.Transparency = 0
    ser.Smooth = smoothIt
    ser.HasDataLabels = False
    Err.Clear
End Sub

Private Sub ProDot(ByVal ser As Series, ByVal fillClr As Long, ByVal edgeClr As Long, ByVal sz As Long, ByVal edgeW As Single)
    ' a marker without a line: the last point, the peak
    On Error Resume Next
    ser.Format.Line.Visible = msoFalse
    ser.MarkerStyle = xlMarkerStyleCircle
    ser.MarkerSize = sz
    ser.MarkerBackgroundColor = fillClr
    ser.MarkerForegroundColor = edgeClr
    ser.Format.Line.Visible = msoFalse
    Err.Clear
End Sub

Private Sub ProPointLabel(ByVal ser As Series, ByVal fmt As String, ByVal clr As Long, ByVal pos As Long, ByVal strong As Boolean)
    ' figure above a marker (only the visible point of the series has a value)
    On Error Resume Next
    ser.HasDataLabels = True
    With ser.DataLabels
        .ShowValue = True
        .ShowCategoryName = False
        .ShowSeriesName = False
        .NumberFormat = fmt
        .Position = pos
        .Format.TextFrame2.TextRange.Font.Name = gFontNum
        .Format.TextFrame2.TextRange.Font.Size = IIf(strong, 10.5, 9)
        .Format.TextFrame2.TextRange.Font.Bold = IIf(strong, msoTrue, msoFalse)
        .Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = clr
    End With
    Err.Clear
End Sub

Private Sub DrawDonutLegendF(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    ' v5 legend of the pro doughnut: coloured dot, name and share of each slice with a thin bar under
    ' it (largest slice = full bar); empty rows stay blank
    Dim i As Long, r As Long, rowH As Single, ry As Single
    Dim ch As Chart
    rowH = h / 6
    For i = 1 To 6
        r = i + 1
        ry = y + (i - 1) * rowH
        AddText wsDash, "dlg_dot" & i, "", x, ry, 16, 18, 11, Pal(i), 2, "=" & Adr(r, PC_D + 4)
        AddText wsDash, "dlg_name" & i, "", x + 18, ry, w - 18 - 52, 18, 10, C_INK, 3, "=" & Adr(r, PC_D)
        AddText wsDash, "dlg_pct" & i, "", x + w - 52, ry, 52, 18, 10, C_INK, 5, "=" & Adr(r, PC_D + 3), msoAlignRight
    Next i
    ' the bars: a small bar chart whose six rows line up with the legend rows
    On Error GoTo NoBars
    Set ch = ProNewChart("pro_L", x + 16, y + 11, w - 16, h)
    ProAddSeries ch, "track", "=" & PAddr(wsDash.Range(wsDash.Cells(2, PC_D + 6), wsDash.Cells(7, PC_D + 6))), "", xlBarClustered
    ProAddSeries ch, "val", "=" & PAddr(wsDash.Range(wsDash.Cells(2, PC_D + 5), wsDash.Cells(7, PC_D + 5))), "", xlBarClustered
    ProStyle wsDash.ChartObjects("pro_L")
    Exit Sub
NoBars:
    Resume NoBars2
NoBars2:
    On Error Resume Next
    wsDash.ChartObjects("pro_L").Delete
    Err.Clear
End Sub

Private Sub DrawTrendLegendF(ByVal x As Single, ByVal y As Single)
    ' the two measures of the trend card, under its title
    AddText wsDash, "card_B_lg1", ChrW(9679) & "  " & ShortText(hM1, 20), x, y, 148, 16, 9.5, C_PRIMARY, 2, "", AlignEnd()
    AddText wsDash, "card_B_lg2", ChrW(9679) & "  " & ShortText(hM2, 20), x + 152, y, 148, 16, 9.5, C_ACCENT, 2, "", AlignEnd()
End Sub

Private Sub DrawChartCardsF()
    Dim iconB As String, iconC As String, iconE As String
    Dim dx As Single, dw As Single, cx As Single, cy As Single
    Dim okD As Boolean
    If Len(gTrendField) > 0 Then iconB = "calendar" Else iconB = DimIcon(hDim2)
    If gHasC Then iconC = "alert" Else iconC = DimIcon(gCDim)
    If gEByPeriod Then iconE = "chartup" Else iconE = "tag"
    ' v4: pro charts (each card falls back to its pivot chart if needed)
    ProCardF "A", FL_RIGHT_X, FL_TOP, CANVAS_X + CANVAS_W - FL_RIGHT_X, FL_R1_H, gTitleA, DimIcon(hDim1), PT_A, xlBarClustered
    ProCardF "B", MAIN_X, FL_R3_Y, FL_R3_BW, FL_R3_H, gTitleB, iconB, PT_B, xlColumnClustered
    dx = MAIN_X + FL_R3_BW + 12
    dw = CANVAS_X + CANVAS_W - dx
    okD = ProCardF("D", dx, FL_R3_Y, dw, FL_R3_H, gTitleD, "pie", PT_D, xlDoughnut)
    ProCardF "C", FL_RIGHT2_X, FL_R4_Y, CANVAS_X + CANVAS_W - FL_RIGHT2_X, FL_R4_H, gTitleC, iconC, PT_C, xlBarClustered
    ' without a heat map the items chart takes its place
    If Len(gHeatField) = 0 Then
        ProCardF "E", MAIN_X, FL_R4_Y, FL_HALF_W, FL_R4_H, gTitleE, iconE, PT_E, IIf(gEByPeriod, xlColumnClustered, xlBarClustered)
    End If
    ' doughnut centre: the pro ring on the left of its card, or the centre of the pivot doughnut
    If okD Then
        cx = dx + 12 + 90
        cy = FL_R3_Y + 66 + 90
    Else
        cx = dx + dw / 2
        cy = FL_R3_Y + 52 + 6 + 80
    End If
    AddText wsDash, "donut_total", "", cx - 55, cy - 16, 110, 26, IIf(okD, 17, 19), C_INK, 5, "=" & Adr(R_DONUT, HC + 1), msoAlignCenter
    AddText wsDash, "donut_unit", ShortText(gUnitDonut, 16), cx - 50, cy + 9, 100, 14, 8.5, C_INK2, 3, "", msoAlignCenter
End Sub

Private Sub DrawFooterF()
    AddText wsDash, "footer_note", T("footer"), MAIN_X, FL_BOTTOM + 8, CANVAS_X + CANVAS_W - MAIN_X, 20, 9.5, C_INK2, 3
End Sub

' ---- story card: headline sentence, big number, this period against the same months before ----
Private Sub WriteStoryHelpers(ByVal labD1 As String, ByVal valD1 As String, ByVal labB As String, ByVal valB As String, _
                              ByVal m1C As String, ByVal n1 As String)
    Dim f As String, nB As String, tagX As String
    If gMode <> "N" Then tagX = Adr(R_SET + 2, HC + 1) Else tagX = Lit(T("all"))
    SetHelper R_FL, "Flagship - eyebrow", "=" & Lit(UCase$(T("fl_headline")) & "  " & ChrW(183) & "  ") & "&" & tagX
    f = "IF(OR(" & n1 & "<2," & m1C & "=0)," & Adr(R_INS, HC + 1) & "," & TF("fl_story2", "INDEX(" & labD1 & ",1)&""""", _
        "INDEX(" & labD1 & ",2)&""""", "TEXT((INDEX(" & valD1 & ",1)+INDEX(" & valD1 & ",2))/" & m1C & ",""0%"")", Lit(hM1)) & ")"
    If Len(gTrendField) > 0 Then
        nB = "COUNT(" & valB & ")"
        f = f & "&IF(OR(" & nB & "<3,AVERAGE(" & valB & ")<=0),"""","" ""&" & TF("fl_peak", "INDEX(" & labB & ",MATCH(MAX(" & valB & ")," & valB & ",0))&""""", _
            SmartX("MAX(" & valB & ")"), "TEXT(MAX(" & valB & ")/AVERAGE(" & valB & ")-1,""0%"")") & ")"
    End If
    SetHelper R_FL + 1, "Flagship - headline", "=" & f
    If Len(gTrendField) > 0 Then
        SetHelper R_FL + 2, "Flagship - second line", "=IF(COUNT(" & valB & ")<2," & Adr(R_INS + 3, HC + 1) & "," & _
            Adr(R_INS + 2, HC + 1) & ")&""   ""&" & Adr(R_INS + 1, HC + 1)
    Else
        SetHelper R_FL + 2, "Flagship - second line", "=" & Adr(R_INS + 2, HC + 1) & "&""   ""&" & Adr(R_INS + 1, HC + 1)
    End If
    If gMode <> "N" Then
        SetHelper R_FL + 3, "Flagship - big number label", "=" & Lit(kTitle(0) & "  " & ChrW(183) & "  ") & "&" & tagX
        wsDash.Cells(R_FL + 4, HC).Value = "Flagship - compare (selected)"
        wsDash.Cells(R_FL + 4, HC + 1).Formula = "=IF(" & Adr(R_SET, HC + 1) & "=""""," & Lit(T("fl_cur")) & "," & Adr(R_SET, HC + 1) & "&"""")"
        wsDash.Cells(R_FL + 4, HC + 2).Formula = "=N(" & Adr(R_KPI, HC + 3) & ")"
        wsDash.Cells(R_FL + 5, HC).Value = "Flagship - compare (previous)"
        wsDash.Cells(R_FL + 5, HC + 1).Formula = "=IF(" & Adr(R_SET + 1, HC + 1) & "=""""," & Lit(T("fl_prev")) & "," & Adr(R_SET + 1, HC + 1) & "&"""")"
        wsDash.Cells(R_FL + 5, HC + 2).Formula = "=N(" & Adr(R_KPI, HC + 4) & ")"
    Else
        SetHelper R_FL + 3, "Flagship - big number label", "=" & Lit(kTitle(0))
    End If
End Sub

Private Sub DrawStoryF()
    ' v5 headline card: a deep gradient of the main colours with white text - the headline sentence,
    ' the big figure, its change in a white pill and a gauge (target achieved, or this period
    ' against the one before)
    Dim x As Single, y As Single, w As Single, h As Single
    Dim shp As Shape
    Dim gaugeOk As Boolean
    x = MAIN_X: y = FL_TOP: w = FL_STORY_W: h = FL_R1_H
    Set shp = AddCard(wsDash, "card_story", x, y, w, h, C_PRIMARY, 18 / h, False)
    HeroFill shp
    HeroBlooms x, y, w, h
    Set shp = AddText(wsDash, "story_eyebrow", "", x + 24, y + 16, 460, 18, 9.5, C_WHITE, 2, "=" & Adr(R_FL, HC + 1))
    On Error Resume Next
    shp.TextFrame2.TextRange.Font.Spacing = 1.4
    shp.TextFrame2.TextRange.Font.Fill.Transparency = 0.22
    Err.Clear
    On Error GoTo 0
    Set shp = AddText(wsDash, "story_head", "", x + 24, y + 36, w - 48, 60, 19, C_WHITE, 1, "=" & Adr(R_FL + 1, HC + 1))
    shp.TextFrame2.VerticalAnchor = msoAnchorTop
    Set shp = AddText(wsDash, "story_sub", "", x + 24, y + 98, w - 300, 36, 10, C_WHITE, 3, "=" & Adr(R_FL + 2, HC + 1))
    shp.TextFrame2.VerticalAnchor = msoAnchorTop
    TextFade shp, 0.25
    Set shp = AddText(wsDash, "story_biglbl", "", x + 24, y + 138, 330, 16, 9.5, C_WHITE, 3, "=" & Adr(R_FL + 3, HC + 1))
    TextFade shp, 0.3
    AddText wsDash, "story_big", "", x + 20, y + 152, 380, 58, 44, C_WHITE, 5, "=" & Adr(R_KPI, HC + 2)
    gaugeOk = False
    If gMode <> "N" And IsComparable(kKind(0)) Then
        ' change against the period before: coloured words in a white pill
        Set shp = AddCard(wsDash, "story_pillbg", x + 24, y + 214, 230, 24, C_WHITE, 0.5, False)
        shp.Fill.Transparency = 0.06
        AddText wsDash, "story_good", "", x + 24, y + 214, 230, 24, 10, HeroPos(), 2, "=" & Adr(R_KPI, HC + 7), msoAlignCenter
        AddText wsDash, "story_bad", "", x + 24, y + 214, 230, 24, 10, HeroBad(), 2, "=" & Adr(R_KPI, HC + 8), msoAlignCenter
        AddText wsDash, "story_neutral", "", x + 24, y + 214, 230, 24, 10, RGB(71, 85, 105), 2, "=" & Adr(R_KPI, HC + 9), msoAlignCenter
        gaugeOk = ProBuildGauge(x + w - 214, y + 92, 178, 178)
        If gaugeOk Then
            AddText wsDash, "story_gpct", "", x + w - 214, y + 136, 178, 34, 26, C_WHITE, 5, "=" & Adr(1, PC_G + 1), msoAlignCenter
            Set shp = AddText(wsDash, "story_gcap", "", x + w - 224, y + 168, 198, 16, 9.5, C_WHITE, 3, "=" & Adr(2, PC_G + 1), msoAlignCenter)
            TextFade shp, 0.2
        End If
    End If
    If Not gaugeOk Then
        Set shp = AddText(wsDash, "story_note", "", x + w - 270, y + 140, 246, 90, 10.5, C_WHITE, 3, "=" & Adr(R_INS + 4, HC + 1))
        shp.TextFrame2.VerticalAnchor = msoAnchorTop
        TextFade shp, 0.15
    End If
End Sub

Private Function ProBuildGauge(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Boolean
    ' v5 gauge: target achieved when there is a target KPI, otherwise this period against the one before
    ' helper cells (column PC_G): ratio, the filled share of the half ring, the rest, the hidden half;
    ' column PC_G + 1: the percentage and its caption
    Dim k As Long, ka As Long
    Dim ratioF As String
    Dim ch As Chart
    On Error GoTo Fail
    ka = -1
    For k = 0 To 5
        If kTitle(k) = T("achievement") Then ka = k
    Next k
    If ka >= 0 Then
        ratioF = "N(" & Adr(R_KPI + ka, HC + 3) & ")"
        wsDash.Cells(2, PC_G + 1).Formula = "=" & Lit(T("g_target"))
    Else
        ratioF = "IFERROR(N(" & Adr(R_KPI, HC + 3) & ")/N(" & Adr(R_KPI, HC + 4) & "),0)"
        wsDash.Cells(2, PC_G + 1).Formula = "=" & Lit(T("g_vs") & " ") & "&" & Adr(R_FL + 5, HC + 1)
    End If
    With wsDash
        .Cells(1, PC_G).Formula = "=" & ratioF
        .Cells(2, PC_G).Formula = "=MAX(0,MIN(1," & .Cells(1, PC_G).Address & "))*" & AnimRef()
        .Cells(3, PC_G).Formula = "=1-" & .Cells(2, PC_G).Address
        .Cells(4, PC_G).Value = 1
        .Cells(1, PC_G + 1).Formula = "=TEXT(" & .Cells(1, PC_G).Address & ",""0%"")"
    End With
    Set ch = ProNewChart("pro_G", x, y, w, h)
    ProAddSeries ch, "val", "=" & PAddr(wsDash.Range(wsDash.Cells(2, PC_G), wsDash.Cells(4, PC_G))), "", xlDoughnut
    ProStyle wsDash.ChartObjects("pro_G")
    ProBuildGauge = True
    Exit Function
Fail:
    Resume Cleanup
Cleanup:
    On Error Resume Next
    wsDash.ChartObjects("pro_G").Delete
    Err.Clear
    ProBuildGauge = False
End Function

Private Sub HeroFill(ByVal shp As Shape)
    ' v6 headline card: a deep three-colour gradient from the signature colours, with a glow under it
    Dim g1 As Long, g2 As Long
    Dim i As Long
    On Error Resume Next
    SigRGB g1, g2
    shp.Line.Visible = msoFalse
    shp.Fill.Visible = msoTrue
    shp.Fill.ForeColor.RGB = Mix(g1, RGB(12, 10, 46), 0.3)
    shp.Fill.BackColor.RGB = Mix(g2, RGB(150, 20, 120), 0.3)
    shp.Fill.TwoColorGradient msoGradientDiagonalUp, 1
    shp.Fill.GradientStops.Insert Mix(Mix(g1, g2, 0.55), RGB(20, 0, 40), 0.18), 0.55
    For i = 1 To shp.Fill.GradientStops.Count
        shp.Fill.GradientStops(i).Transparency = 0
    Next i
    With shp.Shadow
        .Visible = msoTrue
        .ForeColor.RGB = g2
        .Transparency = IIf(gColors = "day", 0.62, 0.5)
        .OffsetX = 0
        .OffsetY = 14
        .Blur = 30
    End With
    Err.Clear
End Sub

Private Sub HeroBlooms(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    ' two soft lights inside the headline card: white at the top right, cyan at the bottom left
    Dim shp As Shape
    On Error Resume Next
    Set shp = wsDash.Shapes.AddShape(msoShapeOval, x + w - 330, y + 6, 300, 150)
    shp.Name = "story_bloom1"
    shp.Placement = xlFreeFloating
    shp.Line.Visible = msoFalse
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = C_WHITE
    shp.Fill.Transparency = 0.86
    shp.SoftEdge.Radius = 60
    Set shp = wsDash.Shapes.AddShape(msoShapeOval, x + 10, y + h - 110, 300, 100)
    shp.Name = "story_bloom2"
    shp.Placement = xlFreeFloating
    shp.Line.Visible = msoFalse
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = RGB(34, 211, 238)
    shp.Fill.Transparency = 0.84
    shp.SoftEdge.Radius = 50
    Err.Clear
End Sub

Private Function HeroPos() As Long
    HeroPos = RGB(4, 122, 86)
End Function

Private Function HeroBad() As Long
    HeroBad = RGB(190, 30, 64)
End Function

Private Sub TextFade(ByVal shp As Shape, ByVal t As Single)
    ' lighter text (white with some transparency on the headline card)
    On Error Resume Next
    shp.TextFrame2.TextRange.Font.Fill.Transparency = t
    Err.Clear
End Sub

Private Sub StyleCmpChart(ByVal co As ChartObject)
    ' two bars: the selected period (gradient) and the same months of the period before (muted)
    Dim ch As Chart
    Dim ser As Series
    On Error Resume Next
    Set ch = co.Chart
    ch.PlotVisibleOnly = False
    ch.HasLegend = False
    ch.ChartArea.Format.Fill.Visible = msoFalse
    ch.ChartArea.Format.Line.Visible = msoFalse
    ch.PlotArea.Format.Fill.Visible = msoFalse
    ch.PlotArea.Format.Line.Visible = msoFalse
    With ch.ChartArea.Format.TextFrame2.TextRange.Font
        .Name = gFontBold
        .Size = 9.5
        .Fill.ForeColor.RGB = C_INK2
    End With
    ch.Axes(xlValue).MinimumScale = 0
    HideValueAxis ch
    With ch.Axes(xlCategory)
        .ReversePlotOrder = True
        .MajorTickMark = xlNone
        .Format.Line.Visible = msoFalse
        .TickLabels.Font.Color = C_INK2
        .TickLabels.Font.Size = 9.5
    End With
    ch.ChartGroups(1).GapWidth = 55
    Set ser = ch.SeriesCollection(1)
    ser.Format.Line.Visible = msoFalse
    SolidFill ser.Points(1).Format.Fill, C_PRIMARY
    ser.Points(2).Format.Fill.Visible = msoTrue
    ser.Points(2).Format.Fill.Solid
    ser.Points(2).Format.Fill.ForeColor.RGB = IIf(IsFlagship(), Mix(C_INK2, C_CARD, 0.55), C_DN6)
    If kFmt(0) = "p" Then
        StyleLabels ser, "0.0%", C_INK, 10, xlLabelPositionOutsideEnd
    Else
        StyleLabels ser, "[>=1000000]#,##0.0,,""M"";[>=1000]#,##0,""K"";#,##0", C_INK, 10, xlLabelPositionOutsideEnd
    End If
    ExecLabels ser, C_INK
    NoChartTitle ch
    Err.Clear
End Sub

' ---- heat map: dashboard cells with a colour scale (they follow every slicer at once) ----
Private Sub PlanHeat()
    Dim keys() As String, sums() As Double, cnts() As Double
    Dim idx() As Long
    Dim n As Long, i As Long, cM As Long, m As Long
    gHeatField = "": gHeatN = 0: gHeatNR = 0
    If colDim1 = 0 Or Len(hDim1) = 0 Then Exit Sub
    cM = colM1
    If cM = 0 Then cM = colRecords
    If cM = 0 Then Exit Sub
    n = GroupBy(colDim1, cM, keys, sums, cnts)
    If n < 1 Then Exit Sub
    idx = SortIdx(sums, n)
    ReDim gHeatRows(1 To 6)
    For i = 1 To n
        If Len(Trim$(keys(idx(i)))) > 0 And keys(idx(i)) <> T("fl_blank") And gHeatNR < 6 Then
            gHeatNR = gHeatNR + 1
            gHeatRows(gHeatNR) = keys(idx(i))
        End If
    Next i
    If gHeatNR = 0 Then Exit Sub
    If gMode = "Y" And Len(hSub) > 0 Then
        gHeatN = 12
        ReDim gHeatCols(1 To 12)
        For i = 1 To 12
            gHeatCols(i) = i
        Next i
        gHeatField = hSub
    ElseIf colDim2 > 0 And colDim2 <> colDim1 And Len(hDim2) > 0 Then
        n = GroupBy(colDim2, cM, keys, sums, cnts)
        If n < 2 Then Exit Sub
        idx = SortIdx(sums, n)
        ReDim gHeatCols(1 To 8)
        For i = 1 To n
            If Len(Trim$(keys(idx(i)))) > 0 And keys(idx(i)) <> T("fl_blank") And m < 8 Then
                m = m + 1
                gHeatCols(m) = keys(idx(i))
            End If
        Next i
        If m < 2 Then Exit Sub
        gHeatN = m
        gHeatField = hDim2
    End If
End Sub

Private Sub SetColWidthPts(ByVal col As Range, ByVal pts As Single)
    Dim i As Long
    If pts < 1 Then pts = 1
    col.ColumnWidth = pts / 5.6
    For i = 1 To 3
        If col.Width > 0 Then col.ColumnWidth = col.ColumnWidth * pts / col.Width
    Next i
End Sub

Private Function AlignCols(ByVal x As Single, ByRef widths() As Single) As Long
    ' the dashboard cells under a card get column edges exactly at the card: returns the first column
    ' (the rest of the canvas lies under shapes, so other column widths do not show)
    Dim k As Long, i As Long
    k = 1
    Do While wsDash.Columns(k).Left + wsDash.Columns(k).Width <= x + 0.5
        k = k + 1
    Loop
    If x - wsDash.Columns(k).Left > 0.5 Then
        SetColWidthPts wsDash.Columns(k), x - wsDash.Columns(k).Left
        k = k + 1
    End If
    For i = LBound(widths) To UBound(widths)
        SetColWidthPts wsDash.Columns(k + i - LBound(widths)), widths(i)
    Next i
    AlignCols = k
End Function

Private Function AlignRows(ByVal y As Single, ByRef heights() As Single) As Long
    Dim k As Long, i As Long
    k = 1
    Do While wsDash.Rows(k).Top + wsDash.Rows(k).Height <= y + 0.5
        k = k + 1
    Loop
    If y - wsDash.Rows(k).Top > 0.5 Then
        wsDash.Rows(k).RowHeight = y - wsDash.Rows(k).Top
        k = k + 1
    End If
    For i = LBound(heights) To UBound(heights)
        wsDash.Rows(k + i - LBound(heights)).RowHeight = heights(i)
    Next i
    AlignRows = k
End Function

Private Sub CellCardFrame(ByVal key As String, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal gridTop As Single, ByVal gridBottom As Single)
    ' a card whose middle is made of real cells (they follow every slicer at once):
    ' a rounded top band, a rounded bottom band and a hairline outline around the cells between them
    Dim shp As Shape
    Set shp = wsDash.Shapes.AddShape(msoShapeRound2SameRectangle, x, y, w, gridTop - y)
    CellCardBand shp, "card_" & key & "_top", w, gridTop - y
    Set shp = wsDash.Shapes.AddShape(msoShapeRound2SameRectangle, x, gridBottom, w, y + h - gridBottom)
    CellCardBand shp, "card_" & key & "_bottom", w, y + h - gridBottom
    shp.Rotation = 180
    Set shp = AddCard(wsDash, "card_" & key, x, y, w, h, C_CARD, 12 / IIf(w < h, w, h), False)
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = C_LINE
    shp.Line.Weight = 0.75
End Sub

Private Sub CellCardBand(ByVal shp As Shape, ByVal nm As String, ByVal w As Single, ByVal h As Single)
    Dim m As Single
    m = h
    If w < m Then m = w
    shp.Name = nm
    shp.Placement = xlFreeFloating
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = C_CARD
    shp.Line.Visible = msoFalse
    shp.Shadow.Visible = msoFalse
    On Error Resume Next
    shp.Adjustments.Item(1) = 12 / m
    shp.Adjustments.Item(2) = 0
    Err.Clear
    On Error GoTo 0
End Sub

Private Sub DrawHeatF()
    ' heat map of the first dimension x months (or x the second dimension) as dashboard cells:
    ' GETPIVOTDATA values, a colour scale, and thick borders in the card colour as gaps between the tiles
    Dim x As Single, y As Single, w As Single, h As Single, colW As Single, lblW As Single, rowH As Single
    Dim gridTop As Single, gridBottom As Single
    Dim r0 As Long, c0 As Long, i As Long, j As Long, cL As Long, rH As Long
    Dim aH As String, lbl As String, colName As String
    Dim ws() As Single, hs() As Single
    Dim area As Range, rng As Range, body As Range, med As Range
    Dim cs As ColorScale
    Dim fc As FormatCondition
    If Len(gHeatField) = 0 Then Exit Sub
    x = MAIN_X: y = FL_R4_Y: w = FL_HALF_W: h = FL_R4_H
    gridTop = y + 50: gridBottom = y + h - 16
    If gHeatField = hSub Then colName = T("lbl_month") Else colName = gHeatField
    lblW = 84
    colW = (w - 32 - lblW) / gHeatN
    rowH = (gridBottom - gridTop - 20) / gHeatNR
    ' columns: margin | labels | one per month (or item) | margin
    ReDim ws(0 To gHeatN + 2)
    ws(0) = 16: ws(1) = lblW: ws(gHeatN + 2) = 16
    For j = 1 To gHeatN
        ws(j + 1) = colW
    Next j
    ' rows: column labels | one per item | (bottom band below)
    ReDim hs(0 To gHeatNR)
    hs(0) = 20
    For i = 1 To gHeatNR
        hs(i) = rowH
    Next i
    c0 = AlignCols(x, ws)
    r0 = AlignRows(gridTop, hs)
    cL = c0 + 1          ' label column
    rH = r0              ' column-label row
    aH = PAddr(wsPivot.PivotTables(PT_HEAT).TableRange1.Cells(1, 1))
    With wsDash
        Set area = .Range(.Cells(r0, c0), .Cells(r0 + gHeatNR, c0 + gHeatN + 2))
        area.Interior.Color = C_CARD
        area.Font.Name = gFontBold
        area.Font.Size = 8.5
        area.Font.Color = C_INK2
        area.HorizontalAlignment = xlCenter
        area.VerticalAlignment = xlCenter
        ' pivot items of the columns: hidden helper row above (under the title band)
        For j = 1 To gHeatN
            If IsNumeric(gHeatCols(j)) And gHeatField <> hSub Then
                If ColIsNumeric(ColOf(gHeatField)) Then .Cells(rH - 1, cL + j).Value = CDbl(gHeatCols(j)) Else .Cells(rH - 1, cL + j).Value = "'" & gHeatCols(j)
            Else
                .Cells(rH - 1, cL + j).Value = gHeatCols(j)
            End If
            .Cells(rH - 1, cL + j).Font.Color = C_CARD
            If gHeatField = hSub Then lbl = MonthName2(CLng(gHeatCols(j))) Else lbl = ShortText(CStr(gHeatCols(j)), 10)
            .Cells(rH, cL + j).NumberFormat = "@"
            .Cells(rH, cL + j).Value = lbl
        Next j
        For i = 1 To gHeatNR
            If IsNumeric(gHeatRows(i)) And ColIsNumeric(colDim1) Then
                .Cells(rH + i, cL).Value = CDbl(gHeatRows(i))
            Else
                .Cells(rH + i, cL).NumberFormat = "@"
                .Cells(rH + i, cL).Value = gHeatRows(i)
            End If
            For j = 1 To gHeatN
                .Cells(rH + i, cL + j).Formula = "=IFERROR(1/(1/GETPIVOTDATA(" & Lit(hM1 & " ") & "," & aH & "," & Lit(hDim1) & "," & _
                    .Cells(rH + i, cL).Address & "," & Lit(gHeatField) & "," & .Cells(rH - 1, cL + j).Address & ")),"""")"
            Next j
        Next i
        Set rng = .Range(.Cells(rH, cL), .Cells(rH + gHeatNR, cL + gHeatN))
        Set body = .Range(.Cells(rH + 1, cL + 1), .Cells(rH + gHeatNR, cL + gHeatN))
        Set med = .Cells(rH - 1, cL)
        With .Range(.Cells(rH + 1, cL), .Cells(rH + gHeatNR, cL))
            .HorizontalAlignment = xlGeneral
            .Font.Color = C_INK
            .Font.Size = 9.5
        End With
    End With
    med.Formula = "=IFERROR(MEDIAN(" & body.Address & "),0)"
    med.Font.Color = C_CARD
    body.Interior.Color = Mix(C_CARD, C_PRIMARY, 0.1)
    body.Font.Name = gFontNum
    body.Font.Size = 8.5
    body.Font.Color = C_INK
    body.NumberFormat = "[>=1000000]0.0,,""M"";[>=1000]0,""K"";0"
    body.FormatConditions.Delete
    Set cs = body.FormatConditions.AddColorScale(ColorScaleType:=3)
    cs.ColorScaleCriteria(1).Type = xlConditionValueLowestValue
    cs.ColorScaleCriteria(1).FormatColor.Color = Mix(C_CARD, C_PRIMARY, 0.12)
    cs.ColorScaleCriteria(2).Type = xlConditionValuePercentile
    cs.ColorScaleCriteria(2).Value = 50
    cs.ColorScaleCriteria(2).FormatColor.Color = Mix(C_CARD, C_PRIMARY, 0.5)
    cs.ColorScaleCriteria(3).Type = xlConditionValueHighestValue
    cs.ColorScaleCriteria(3).FormatColor.Color = C_PRIMARY
    ' upper half of the scale: white figures (the tiles there are dark enough in both tones)
    Set fc = body.FormatConditions.Add(xlCellValue, xlGreaterEqual, "=" & med.Address)
    fc.Font.Color = C_WHITE
    ' gaps between the tiles: thick borders in the card colour
    With body.Borders
        .LineStyle = xlContinuous
        .Weight = xlThick
        .Color = C_CARD
    End With
    CellCardFrame "heat", x, y, w, h, gridTop, gridBottom
    CardTitleF "heat", x, y, w, TT("fl_heat", hDim1, colName), "grid", True, CardSub("heat")
    ' scale: low .. high (left of the period tag)
    AddText wsDash, "heat_lo", T("fl_low"), x + w - 262, y + 18, 40, 20, 9, C_INK2, 3, "", AlignEnd()
    AddCard wsDash, "heat_scale", x + w - 218, y + 25, 90, 7, Mix(C_CARD, C_PRIMARY, 0.12), 0.5, False
    StyleShapeFill wsDash.Shapes("heat_scale"), Mix(C_CARD, C_PRIMARY, 0.12), C_PRIMARY
    AddText wsDash, "heat_hi", T("fl_high"), x + w - 124, y + 18, 40, 20, 9, C_INK2, 3, "", AlignStart()
End Sub

' ---- leaderboard: top 5 items with initials, data bars and share of the total (dashboard cells) ----
Private Sub DrawLeaderF()
    Dim x As Single, y As Single, w As Single, h As Single, rowH As Single, nameW As Single
    Dim gridTop As Single, gridBottom As Single, cy As Single
    Dim r0 As Long, c0 As Long, i As Long, ra As Long, rb As Long, cA As Long, cN As Long
    Dim labT As String, valT As String, m1C As String, nmC As String
    Dim ws(0 To 5) As Single, hs() As Single
    Dim area As Range
    Dim shp As Shape
    Dim pals As Variant
    x = FL_RIGHT2_X: y = FL_R5_Y
    w = CANVAS_X + CANVAS_W - x: h = FL_R5_H
    gridTop = y + 50: gridBottom = y + h - 14
    labT = PvRange(wsPivot.PivotTables(PT_TOP5), 1, True)
    valT = PvRange(wsPivot.PivotTables(PT_TOP5), 1, False)
    m1C = Adr(R_DONUT, HC + 2)
    rowH = (gridBottom - gridTop) / 5
    nameW = w - 32 - 44 - 96 - 62
    ' columns: margin | initials badge | name over its bar | value | share | margin
    ws(0) = 16: ws(1) = 44: ws(2) = nameW: ws(3) = 96: ws(4) = 62: ws(5) = 16
    ' rows: per item a name row and a thin bar row
    ReDim hs(0 To 9)
    For i = 0 To 4
        hs(2 * i) = rowH - 14
        hs(2 * i + 1) = 14
    Next i
    c0 = AlignCols(x, ws)
    r0 = AlignRows(gridTop, hs)
    cA = c0 + 1: cN = c0 + 2
    With wsDash
        Set area = .Range(.Cells(r0, c0), .Cells(r0 + 9, c0 + 5))
        area.Interior.Color = C_CARD
        area.VerticalAlignment = xlCenter
        area.Font.Name = gFontBold
        area.Font.Size = 10.5
        area.Font.Color = C_INK
        For i = 1 To 5
            ra = r0 + (i - 1) * 2
            rb = ra + 1
            nmC = .Cells(ra, cN).Address
            .Cells(ra, cN).Formula = "=IFERROR(INDEX(" & labT & "," & i & ")&"""","""")"
            .Cells(ra, cN + 1).Formula = "=IF(" & nmC & "="""","""",IFERROR(INDEX(" & valT & "," & i & ")*1,""""))"
            .Cells(ra, cN + 2).Formula = "=IF(" & nmC & "="""","""",IFERROR(INDEX(" & valT & "," & i & ")/" & m1C & ",""""))"
            .Cells(rb, cN).Formula = "=IF(" & nmC & "="""","""",IFERROR(INDEX(" & valT & "," & i & ")*1,""""))"
            ' initials for the round badge (the cell itself stays invisible under the badge)
            .Cells(ra, cA).Formula = "=IF(" & nmC & "="""","""",UPPER(LEFT(" & nmC & ",1)&IFERROR(MID(" & nmC & ",FIND("" ""," & nmC & ")+1,1),"""")))"
            .Cells(ra, cA).Font.Color = C_CARD
            With .Cells(ra, cN)
                .HorizontalAlignment = xlGeneral
                .VerticalAlignment = xlBottom
            End With
            With .Cells(ra, cN + 1)
                .NumberFormat = "#,##0"
                .Font.Name = gFontNum
                .Font.Size = 12
                .HorizontalAlignment = IIf(gRTL, xlLeft, xlRight)
            End With
            With .Cells(ra, cN + 2)
                .NumberFormat = "0.0%"
                .Font.Size = 9
                .Font.Color = C_INK2
                .HorizontalAlignment = IIf(gRTL, xlLeft, xlRight)
            End With
            .Cells(rb, cN).NumberFormat = ";;;"
            If i < 5 Then
                With .Range(.Cells(rb, cA), .Cells(rb, cN + 2)).Borders(xlEdgeBottom)
                    .LineStyle = xlContinuous
                    .Weight = xlThin
                    .Color = C_LINE
                End With
            End If
        Next i
    End With
    LeaderBars r0, cN
    CellCardFrame "rank", x, y, w, h, gridTop, gridBottom
    CardTitleF "rank", x, y, w, TT("rank_one", hDimE, hM1), "trophy", True, CardSub("rank")
    ' round initials badges (v4): the leader in the main colour, the others in a soft tint of their own colour
    pals = Array(C_PRIMARY, Mix(C_CARD, C_ACCENT, 0.2), Mix(C_CARD, C_DN3, 0.2), Mix(C_CARD, C_DN4, 0.2), Mix(C_CARD, C_DN5, 0.2))
    For i = 1 To 5
        ra = r0 + (i - 1) * 2
        cy = wsDash.Rows(ra).Top + (wsDash.Rows(ra).Height + 14) / 2
        Set shp = wsDash.Shapes.AddShape(msoShapeOval, x + 20, cy - 15, 30, 30)
        shp.Name = "rank_av" & i
        shp.Placement = xlFreeFloating
        shp.Fill.Solid
        shp.Fill.ForeColor.RGB = pals(i - 1)
        shp.Line.Visible = msoFalse
        shp.DrawingObject.Formula = "=" & Adr(ra, cA)
        With shp.TextFrame2
            .MarginLeft = 0: .MarginRight = 0: .MarginTop = 0: .MarginBottom = 0
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoFalse
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            .TextRange.Font.Name = gFontBold
            .TextRange.Font.Size = 10
            If i = 1 Then .TextRange.Font.Fill.ForeColor.RGB = OnColor(C_PRIMARY) Else .TextRange.Font.Fill.ForeColor.RGB = Pal(i)
        End With
    Next i
End Sub

Private Sub LeaderBars(ByVal r0 As Long, ByVal c0 As Long)
    ' the five bar cells share one maximum: the value of the leader
    Dim i As Long
    Dim db As Databar
    Dim cel As Range
    On Error Resume Next
    For i = 1 To 5
        Set cel = wsDash.Cells(r0 + (i - 1) * 2 + 1, c0)
        cel.FormatConditions.Delete
        Set db = cel.FormatConditions.AddDatabar
        db.MinPoint.Modify xlConditionValueNumber, 0
        db.MaxPoint.Modify xlConditionValueFormula, "=" & wsDash.Cells(r0 + 1, c0).Address
        db.BarColor.Color = Pal(i)
        db.BarFillType = xlDataBarFillSolid
        db.ShowValue = False
        db.BarBorder.Type = xlDataBarBorderNone
        db.Direction = xlContext
    Next i
    Err.Clear
End Sub

' ---- alert tiles: 2 x 2, status dot and word in their own colour ----
Private Sub DrawAlertsF()
    Dim x As Single, y As Single, w As Single, h As Single, tw As Single, th As Single, tx As Single, ty As Single
    Dim i As Long
    Dim shp As Shape
    x = MAIN_X: y = FL_R5_Y
    w = FL_HALF_W: h = FL_R5_H
    CardF "card_alr", x, y, w, h
    CardTitleF "alr", x, y, w, T("alerts"), "bell", False, CardSub("alerts")
    tw = (w - 32 - 12) / 2
    th = (h - 56 - 14 - 12) / 2
    For i = 0 To 3
        tx = x + 16 + (i Mod 2) * (tw + 12)
        ty = y + 56 + (i \ 2) * (th + 12)
        AddCard wsDash, "alrf_tile" & (i + 1), tx, ty, tw, th, C_SURF2, 0.14, False
        AddText wsDash, "alr_g" & (i + 1), "", tx + 10, ty + 8, 18, 20, 13, C_POS, 4, "=" & Adr(R_ALR + i, HC + 4), msoAlignCenter
        AddText wsDash, "alr_a" & (i + 1), "", tx + 10, ty + 8, 18, 20, 13, C_WARN, 4, "=" & Adr(R_ALR + i, HC + 5), msoAlignCenter
        AddText wsDash, "alr_r" & (i + 1), "", tx + 10, ty + 8, 18, 20, 13, C_BAD, 4, "=" & Adr(R_ALR + i, HC + 6), msoAlignCenter
        AddText wsDash, "alrf_ok" & (i + 1), "", tx + tw - 96, ty + 8, 84, 20, 9, C_POS, 2, "=" & Adr(R_ALR + i, HC + 8), AlignEnd()
        AddText wsDash, "alrf_warn" & (i + 1), "", tx + tw - 96, ty + 8, 84, 20, 9, C_WARN, 2, "=" & Adr(R_ALR + i, HC + 9), AlignEnd()
        AddText wsDash, "alrf_crit" & (i + 1), "", tx + tw - 96, ty + 8, 84, 20, 9, C_BAD, 2, "=" & Adr(R_ALR + i, HC + 10), AlignEnd()
        Set shp = AddText(wsDash, "alr_text" & (i + 1), "", tx + 12, ty + 32, tw - 24, th - 38, 11, C_INK, 2, "=" & Adr(R_ALR + i, HC + 3))
        shp.TextFrame2.VerticalAnchor = msoAnchorTop
    Next i
End Sub

' ---- duotone icons of the Flagship design (v4): a filled shape at low opacity under a line drawing ----
Private Function DuoIconSvg(ByVal key As String) As String
    ' key "name" = icon on a soft rounded chip; "name~w" = white icon; "name~d" = dark icon
    Dim nm As String, vr As String, clr As String, fillClr As String, fo As String, s As String, fp As String
    nm = key
    vr = ""
    If InStr(key, "~") > 0 Then
        nm = Left$(key, InStr(key, "~") - 1)
        vr = Mid$(key, InStr(key, "~") + 1)
    End If
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' width='64' height='64'>"
    Select Case vr
        Case "w"
            clr = "#FFFFFF": fillClr = clr: fo = "0.32"
            s = s & "<g transform='translate(1.5 1.5) scale(0.875)'>"
        Case "d"
            clr = HexOf(C_HDARK): fillClr = clr: fo = "0.2"
            s = s & "<g transform='translate(1.5 1.5) scale(0.875)'>"
        Case "m"
            clr = HexOf(C_INK2): fillClr = clr: fo = "0.18"
            s = s & "<g transform='translate(1.5 1.5) scale(0.875)'>"
        Case "p"
            clr = HexOf(C_PRIMARY): fillClr = clr: fo = "0.25"
            s = s & "<g transform='translate(1.5 1.5) scale(0.875)'>"
        Case Else
            clr = HexOf(C_PRIMARY): fillClr = HexOf(C_PRIMARY_LT): fo = "0.38"
            s = s & "<rect x='0' y='0' width='24' height='24' rx='6.5' fill='" & clr & "' fill-opacity='0.13'/>"
            s = s & "<rect x='0.4' y='0.4' width='23.2' height='23.2' rx='6.1' fill='none' stroke='" & clr & "' stroke-opacity='0.22' stroke-width='0.8'/>"
            s = s & "<g transform='translate(4.8 4.8) scale(0.6)'>"
    End Select
    fp = IconFill(nm)
    If Len(fp) > 0 Then s = s & "<path d='" & fp & "' fill='" & fillClr & "' fill-opacity='" & fo & "'/>"
    s = s & "<path d='" & IconPath(nm) & "' fill='none' stroke='" & clr & "' stroke-width='1.9' stroke-linecap='round' stroke-linejoin='round'/>"
    DuoIconSvg = s & "</g></svg>"
End Function

Private Function IconPath(ByVal nm As String) As String
    ' line drawing of each icon (24 x 24 grid)
    Select Case nm
        Case "alert": IconPath = "M12 3.5 2.8 19.5h18.4zM12 9.5v4.5M12 16.9v.1"
        Case "bag": IconPath = "M5.5 8h13l-1 12.5h-11zM9 10.5V7a3 3 0 0 1 6 0v3.5"
        Case "bell": IconPath = "M6 16.5V11a6 6 0 0 1 12 0v5.5l1.5 1.5h-15zM10 20.5a2 2 0 0 0 4 0M12 3v2"
        Case "box": IconPath = "M12 3l8 4.5v9L12 21l-8-4.5v-9zM4 7.5l8 4.5 8-4.5M12 12v9M8 5.3l8 4.5"
        Case "boxes": IconPath = "M8 3h8v8H8zM3 13h8v8H3zM13 13h8v8h-8zM11 3v2.5M5.8 13v2.5M15.8 13v2.5"
        Case "briefcase": IconPath = "M3 8h18v12H3zM9 8V5.5A1.5 1.5 0 0 1 10.5 4h3A1.5 1.5 0 0 1 15 5.5V8M3 13h18M12 11.5v3"
        Case "building": IconPath = "M5 21V4h10v17M15 9h4v12M3 21h18M8 8h4M8 12h4M8 16h4"
        Case "bulb": IconPath = "M12 3a6 6 0 0 0-4 10.5c.8.8 1 1.5 1 2.5h6c0-1 .2-1.7 1-2.5A6 6 0 0 0 12 3zM9 18.5h6M10 21h4"
        Case "cake": IconPath = "M4 13h16v8H4zM4 16.5c2 1.5 3.7 1.5 5.3 0s3.4-1.5 5.4 0 3.3 1.5 5.3 0M7 13v-3M12 13v-3M17 13v-3M7 6.5v.5M12 6.5v.5M17 6.5v.5"
        Case "calendar": IconPath = "M4 6h16v14H4zM4 10h16M8 3.5v4M16 3.5v4M8 14h2M14 14h2M8 17h2"
        Case "cart": IconPath = "M2.5 4h3l2.7 10.5h10.3l2-7.5H6.4M8 19a1.5 1.5 0 1 0 3 0a1.5 1.5 0 1 0 -3 0zM15.5 19a1.5 1.5 0 1 0 3 0a1.5 1.5 0 1 0 -3 0z"
        Case "chartdown": IconPath = "M3 7l5 5 4-3 8 8M15.5 17H20v-4.5M3 20h18"
        Case "chartup": IconPath = "M3 17l5-5 4 3 8-8M15.5 7H20v4.5M3 20h18"
        Case "chartbars": IconPath = "M4 12h3.5v8H4zM10.25 5h3.5v15h-3.5zM16.5 9H20v11h-3.5z"
        Case "clipboard": IconPath = "M6 5h12v16H6zM9 3h6v4H9zM9 11h6M9 15h4"
        Case "coin": IconPath = "M3.5 12a8.5 8.5 0 1 0 17 0a8.5 8.5 0 1 0 -17 0zM14.6 9.3c-.5-.8-1.5-1.3-2.6-1.3-1.5 0-2.6.8-2.6 1.9s1.1 1.6 2.6 1.9 2.6.8 2.6 2-1.1 2-2.6 2c-1.2 0-2.2-.5-2.7-1.3M12 6.5v11"
        Case "doc": IconPath = "M6 3h8l4 4v14H6zM14 3v4h4M9 12h6M9 16h6"
        Case "exit": IconPath = "M12 4H4v16h8M10 12h10M17 9l3 3-3 3"
        Case "folder": IconPath = "M3 6h6l2 2h10v11H3zM3 11h18"
        Case "gear"
            IconPath = "M18.89 9.89L21.28 10.53L21.28 13.47L18.89 14.11L18.36 15.38L19.60 17.53L17.53 19.60L15.38 18.36L14.11 18.89L13.47 21.28L10.53 21.28L9.89 18.89L8.62 18.36L6.47 19.60L4.40 17.53L5.64 15.38L5.11 14.11L2.72 13.47L2.72 10.53L"
            IconPath = IconPath & "5.11 9.89L5.64 8.62L4.40 6.47L6.47 4.40L8.62 5.64L9.89 5.11L10.53 2.72L13.47 2.72L14.11 5.11L15.38 5.64L17.53 4.40L19.60 6.47L18.36 8.62zM9 12a3 3 0 1 0 6 0a3 3 0 1 0 -6 0z"
        Case "gradcap": IconPath = "M2 9l10-5 10 5-10 5zM6 11v5c3 2 9 2 12 0v-5M22 9v6"
        Case "headset": IconPath = "M4 15v-3a8 8 0 0 1 16 0v3M4 14h3v6H4zM17 14h3v6h-3zM20 20c0 1-1 1.5-2 1.5h-4"
        Case "heart": IconPath = "M12 20s-8-5-8-11a4.5 4.5 0 0 1 8-2.8A4.5 4.5 0 0 1 20 9c0 6-8 11-8 11z"
        Case "hourglass": IconPath = "M7 3h10M7 21h10M8 3c0 5 8 5 8 9s-8 4-8 9M16 3c0 5-8 5-8 9s8 4 8 9"
        Case "house": IconPath = "M3 11 12 4l9 7M5 9.5V20h14V9.5M10 20v-6h4v6"
        Case "idcard": IconPath = "M3 5h18v14H3zM6.5 11a2 2 0 1 0 4 0a2 2 0 1 0 -4 0zM5.5 16c.5-1.5 1.7-2.3 3-2.3s2.5.8 3 2.3M14 10h4M14 14h4"
        Case "map": IconPath = "M3 6l6-2 6 2 6-2v14l-6 2-6-2-6 2zM9 4v14M15 6v14"
        Case "medal": IconPath = "M7.5 15a4.5 4.5 0 1 0 9 0a4.5 4.5 0 1 0 -9 0zM8.5 11.7 6 3h4l2 5 2-5h4l-2.5 8.7M12 13.3v3.4"
        Case "megaphone": IconPath = "M3 10v4h4l8 5V5L7 10zM18 9a4 4 0 0 1 0 6M7 14l1.5 5.5H11L10 14"
        Case "moneybag": IconPath = "M12 8.5c-4 0-7 4.5-7 8 0 2.5 1.5 4 4 4h6c2.5 0 4-1.5 4-4 0-3.5-3-8-7-8zM9 3.5h6l-2 5h-2zM13.7 12.6c-.4-.5-1-.8-1.7-.8-1 0-1.7.5-1.7 1.2s.7 1 1.7 1.2 1.7.6 1.7 1.3-.7 1.2-1.7 1.2c-.7 0-1.4-.3-1.8-.8M12 10.6v7.4"
        Case "people": IconPath = "M5.5 7.5a3.5 3.5 0 1 0 7 0a3.5 3.5 0 1 0 -7 0zM3 20c0-3.3 2.7-6 6-6s6 2.7 6 6M15.5 4.6a3.5 3.5 0 0 1 0 6.3M18 14.3c1.8.8 3 2.8 3 5.7"
        Case "percent": IconPath = "M5 19 19 5M5 7a2 2 0 1 0 4 0a2 2 0 1 0 -4 0zM15 17a2 2 0 1 0 4 0a2 2 0 1 0 -4 0z"
        Case "receipt": IconPath = "M6 3h12v18l-3-2-3 2-3-2-3 2zM9 8h6M9 12h6M9 16h3"
        Case "refresh": IconPath = "M20 11a8 8 0 0 0-14.5-4.5M4 3.5V7h3.5M4 13a8 8 0 0 0 14.5 4.5M20 20.5V17h-3.5"
        Case "reset": IconPath = "M3 5h18l-7 8v6l-4 2v-8z"
        Case "search": IconPath = "M4 11a7 7 0 1 0 14 0a7 7 0 1 0 -14 0zM16 16l5 5"
        Case "shield": IconPath = "M12 3l8 3v6c0 5-3.5 8-8 9-4.5-1-8-4-8-9V6zM8.5 12l2.5 2.5 4.5-5"
        Case "store": IconPath = "M3.5 4h17L22 9H2zM4 9v11h16V9M9.5 20v-5h5v5"
        Case "table": IconPath = "M3 5h18v14H3zM3 10h18M3 15h18M9 10v9"
        Case "tag": IconPath = "M3 12V4h8l10 10-8 8zM6 8a1.5 1.5 0 1 0 3 0a1.5 1.5 0 1 0 -3 0z"
        Case "target": IconPath = "M3 12a9 9 0 1 0 18 0a9 9 0 1 0 -18 0zM8 12a4 4 0 1 0 8 0a4 4 0 1 0 -8 0zM12 12l6.5-6.5M16 5h3v3"
        Case "trophy": IconPath = "M8 4h8v5a4 4 0 0 1-8 0zM8 6H4.5a3 3 0 0 0 3.5 4M16 6h3.5a3 3 0 0 1-3.5 4M12 13v4M9 17h6v3.5H9z"
        Case "truck": IconPath = "M2 6h12v10H2zM14 10h4l3 3v3h-7zM4.2 18a1.8 1.8 0 1 0 3.6 0a1.8 1.8 0 1 0 -3.6 0zM15.2 18a1.8 1.8 0 1 0 3.6 0a1.8 1.8 0 1 0 -3.6 0z"
        Case "usercheck": IconPath = "M6 7.5a3.5 3.5 0 1 0 7 0a3.5 3.5 0 1 0 -7 0zM3 20c0-3.3 2.7-6 6.5-6 1.6 0 3 .4 4 1.2M15 18l2 2 4-4.5"
        Case "wallet": IconPath = "M3 7h17a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V6a2 2 0 0 1 2-2h11v3M21 10.5h-4a1.5 1.5 0 0 0 0 3h4z"
        Case "warehouse": IconPath = "M3 20V9l9-5 9 5v11M7 20v-8h10v8M7 16h10"
        Case "grid": IconPath = "M4 4h6v6H4zM14 4h6v6h-6zM4 14h6v6H4zM14 14h6v6h-6z"
        Case "play": IconPath = "M8 5.5v13l11-6.5z"
        Case "pie": IconPath = "M12 3a9 9 0 1 0 9 9h-9zM15 3.5A9 9 0 0 1 20.5 9H15z"
        Case "layers": IconPath = "M12 3l9 5-9 5-9-5zM3 12.5l9 5 9-5M3 16.5l9 5 9-5"
        Case "globe": IconPath = "M3 12a9 9 0 1 0 18 0a9 9 0 1 0 -18 0zM3 12h18M12 3c2.5 2.7 3.8 5.7 3.8 9s-1.3 6.3-3.8 9c-2.5-2.7-3.8-5.7-3.8-9S9.5 5.7 12 3z"
        Case Else: IconPath = "M3 17l5-5 4 3 8-8M15.5 7H20v4.5M3 20h18"
    End Select
End Function
Private Function IconFill(ByVal nm As String) As String
    ' the soft filled shape under each line drawing (empty = line only)
    Select Case nm
        Case "alert": IconFill = "M12 3.5 2.8 19.5h18.4z"
        Case "bag": IconFill = "M5.5 8h13l-1 12.5h-11z"
        Case "bell": IconFill = "M6 16.5V11a6 6 0 0 1 12 0v5.5l1.5 1.5h-15z"
        Case "box": IconFill = "M4 7.5 12 3l8 4.5-8 4.5z"
        Case "boxes": IconFill = "M8 3h8v8H8z"
        Case "briefcase": IconFill = "M3 8h18v5H3z"
        Case "building": IconFill = "M5 4h10v17H5z"
        Case "bulb": IconFill = "M12 3a6 6 0 0 0-4 10.5c.8.8 1 1.5 1 2.5h6c0-1 .2-1.7 1-2.5A6 6 0 0 0 12 3z"
        Case "cake": IconFill = "M4 13h16v8H4z"
        Case "calendar": IconFill = "M4 6h16v4H4z"
        Case "cart": IconFill = "M6.4 7h14.1l-2 7.5H8.2z"
        Case "chartdown": IconFill = "M3 7l5 5 4-3 8 8v3H3z"
        Case "chartup": IconFill = "M3 17l5-5 4 3 8-8v13H3z"
        Case "chartbars": IconFill = "M4 12h3.5v8H4zM10.25 5h3.5v15h-3.5zM16.5 9H20v11h-3.5z"
        Case "clipboard": IconFill = "M6 5h12v16H6z"
        Case "coin": IconFill = "M3.5 12a8.5 8.5 0 1 0 17 0a8.5 8.5 0 1 0 -17 0z"
        Case "doc": IconFill = "M6 3h8l4 4v14H6z"
        Case "exit": IconFill = "M4 4h8v16H4z"
        Case "folder": IconFill = "M3 6h6l2 2h10v3H3z"
        Case "gear"
            IconFill = "M18.89 9.89L21.28 10.53L21.28 13.47L18.89 14.11L18.36 15.38L19.60 17.53L17.53 19.60L15.38 18.36L14.11 18.89L13.47 21.28L10.53 21.28L9.89 18.89L8.62 18.36L6.47 19.60L4.40 17.53L5.64 15.38L5.11 14.11L2.72 13.47L2.72 10.53L"
            IconFill = IconFill & "5.11 9.89L5.64 8.62L4.40 6.47L6.47 4.40L8.62 5.64L9.89 5.11L10.53 2.72L13.47 2.72L14.11 5.11L15.38 5.64L17.53 4.40L19.60 6.47L18.36 8.62z"
        Case "gradcap": IconFill = "M2 9l10-5 10 5-10 5z"
        Case "headset": IconFill = "M4 14h3v6H4zM17 14h3v6h-3z"
        Case "heart": IconFill = "M12 20s-8-5-8-11a4.5 4.5 0 0 1 8-2.8A4.5 4.5 0 0 1 20 9c0 6-8 11-8 11z"
        Case "hourglass": IconFill = "M8.6 20c0-2.6 3.4-3.6 3.4-4.8 0 1.2 3.4 2.2 3.4 4.8z"
        Case "house": IconFill = "M5 9.5 12 4.5l7 5V20H5z"
        Case "idcard": IconFill = "M3 5h18v14H3z"
        Case "map": IconFill = "M9 4l6 2v14l-6-2z"
        Case "medal": IconFill = "M7.5 15a4.5 4.5 0 1 0 9 0a4.5 4.5 0 1 0 -9 0z"
        Case "megaphone": IconFill = "M7 10l8-5v14l-8-5z"
        Case "moneybag": IconFill = "M12 8.5c-4 0-7 4.5-7 8 0 2.5 1.5 4 4 4h6c2.5 0 4-1.5 4-4 0-3.5-3-8-7-8z"
        Case "people": IconFill = "M5.5 7.5a3.5 3.5 0 1 0 7 0a3.5 3.5 0 1 0 -7 0z"
        Case "percent": IconFill = "M5 7a2 2 0 1 0 4 0a2 2 0 1 0 -4 0zM15 17a2 2 0 1 0 4 0a2 2 0 1 0 -4 0z"
        Case "receipt": IconFill = "M6 3h12v18l-3-2-3 2-3-2-3 2z"
        Case "reset": IconFill = "M3 5h18l-7 8v6l-4 2v-8z"
        Case "search": IconFill = "M4 11a7 7 0 1 0 14 0a7 7 0 1 0 -14 0z"
        Case "shield": IconFill = "M12 3l8 3v6c0 5-3.5 8-8 9-4.5-1-8-4-8-9V6z"
        Case "store": IconFill = "M3.5 4h17L22 9H2z"
        Case "table": IconFill = "M3 5h18v5H3z"
        Case "tag": IconFill = "M3 12V4h8l10 10-8 8z"
        Case "target": IconFill = "M8 12a4 4 0 1 0 8 0a4 4 0 1 0 -8 0z"
        Case "trophy": IconFill = "M8 4h8v5a4 4 0 0 1-8 0z"
        Case "truck": IconFill = "M2 6h12v10H2z"
        Case "usercheck": IconFill = "M6 7.5a3.5 3.5 0 1 0 7 0a3.5 3.5 0 1 0 -7 0z"
        Case "wallet": IconFill = "M3 7h17a1 1 0 0 1 1 1v11a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1z"
        Case "warehouse": IconFill = "M3 9l9-5 9 5v11H3z"
        Case "grid": IconFill = "M4 4h6v6H4zM14 14h6v6h-6z"
        Case "play": IconFill = "M8 5.5v13l11-6.5z"
        Case "pie": IconFill = "M15 3.5A9 9 0 0 1 20.5 9H15z"
        Case "layers": IconFill = "M12 3l9 5-9 5-9-5z"
        Case "globe": IconFill = "M3 12a9 9 0 1 0 18 0a9 9 0 1 0 -18 0z"
        Case Else: IconFill = "M3 17l5-5 4 3 8-8v13H3z"
    End Select
End Function

' ---- Flagship colours changed in place (night / day, colour sets): no rebuild of the data ----
Public Sub RecolorFlagship()
    ' run by the Design gallery: every shape, cell, chart, slicer and icon takes the new colours
    Dim oldR As Variant, newR As Variant
    Dim oldTone As String, oldAcc As String
    On Error GoTo Fail
    Set wsDash = BuiltSheet("dash")
    Set wsPivot = BuiltSheet("pivot")
    If wsDash Is Nothing Then Exit Sub
    If TagValue(wsDash, "DStyle") <> "flagship" Then
        RebuildDashboard
        Exit Sub
    End If
    LogStep "Recolour: start"
    SpeedOn
    ResolveFonts
    oldTone = TagValue(wsDash, "DColors")
    If oldTone <> "day" Then oldTone = "night"
    oldAcc = TagValue(wsDash, "DAccent")
    If Len(oldAcc) = 0 Then oldAcc = "indigo"
    ' 1) the palette the dashboard was drawn with
    gKeepDesign = True
    gStyle = "flagship": gColors = oldTone: gAccent = oldAcc
    ReadStoredState
    oldR = FlagRoles()
    gKeepDesign = False
    ' 2) the palette chosen in the gallery
    ReadStoredState
    If gStyle <> "flagship" Then
        SpeedOff
        RebuildDashboard
        Exit Sub
    End If
    newR = FlagRoles()
    DeleteShapesLike "dsg_"
    RecolorShapesF oldR, newR
    RecolorCellsF oldR, newR
    FixFlagshipDetails
    RedrawSvgs
    CreateSlicerStyle
    wsDash.Tab.Color = C_PRIMARY
    FormatAllCharts
    Application.Calculate
    DrawDesignPanel
    SetTag wsDash, "DColors", gColors
    SetTag wsDash, "DAccent", gAccent
    DeleteTempSvgs
    SpeedOff
    Application.StatusBar = False
    LogStep "Recolour: done"
    Exit Sub
Fail:
    gKeepDesign = False
    LogStep "Recolour: error " & Err.Number & " " & Err.Description
    DeleteTempSvgs
    SpeedOff
    Application.StatusBar = False
    MsgBox "Changing the colours stopped: " & Err.Description, vbExclamation, "Design"
End Sub

Private Function FlagRoles() As Variant
    ' every colour role of the current Flagship palette, always in the same order (old and new line up)
    FlagRoles = Array(C_BG, C_CARD, C_SURF2, C_LINE, C_INK, C_INK2, C_PRIMARY, C_ACCENT, C_PRIMARY_LT, C_ACCENT_SOFT, _
        C_BAD, C_BAD_LT, C_POS, C_WARN, C_DN3, C_DN4, C_DN5, C_DN6, C_HDARK, _
        Mix(C_CARD, C_PRIMARY, 0.1), Mix(C_CARD, C_PRIMARY, 0.12), Mix(C_CARD, C_PRIMARY, 0.5), _
        Mix(C_CARD, C_PRIMARY, IIf(gColors = "day", 0.07, 0.14)), Mix(C_CARD, C_PRIMARY, 0.18), _
        Mix(C_CARD, C_ACCENT, 0.2), Mix(C_CARD, C_DN3, 0.2), Mix(C_CARD, C_DN4, 0.2), Mix(C_CARD, C_DN5, 0.2))
End Function

Private Function MapF(ByVal c As Long, ByRef oldR As Variant, ByRef newR As Variant) As Long
    Dim i As Long
    MapF = c
    For i = LBound(oldR) To UBound(oldR)
        If c = oldR(i) Then
            MapF = newR(i)
            Exit Function
        End If
    Next i
End Function

Private Sub RecolorShapesF(ByRef oldR As Variant, ByRef newR As Variant)
    Dim shp As Shape
    Dim p As Long
    On Error Resume Next
    For Each shp In wsDash.Shapes
        If shp.Type = msoLine Then
            shp.Line.ForeColor.RGB = MapF(shp.Line.ForeColor.RGB, oldR, newR)
        ElseIf shp.Type = msoAutoShape Or shp.Type = msoTextBox Then
            If shp.Fill.Visible = msoTrue Then
                If shp.Fill.Type = msoFillGradient Then
                    shp.Fill.ForeColor.RGB = MapF(shp.Fill.ForeColor.RGB, oldR, newR)
                    shp.Fill.BackColor.RGB = MapF(shp.Fill.BackColor.RGB, oldR, newR)
                Else
                    shp.Fill.ForeColor.RGB = MapF(shp.Fill.ForeColor.RGB, oldR, newR)
                End If
            End If
            If shp.Line.Visible = msoTrue Then shp.Line.ForeColor.RGB = MapF(shp.Line.ForeColor.RGB, oldR, newR)
            If shp.TextFrame2.HasText Then
                For p = 1 To shp.TextFrame2.TextRange.Paragraphs.Count
                    With shp.TextFrame2.TextRange.Paragraphs(p).Font.Fill.ForeColor
                        .RGB = MapF(.RGB, oldR, newR)
                    End With
                Next p
            Else
                With shp.TextFrame2.TextRange.Font.Fill.ForeColor
                    .RGB = MapF(.RGB, oldR, newR)
                End With
            End If
        End If
        Err.Clear
    Next shp
    Err.Clear
End Sub

Private Sub RecolorCellsF(ByRef oldR As Variant, ByRef newR As Variant)
    ' canvas, heat map and leaderboard cells, their borders and their conditional formats
    Dim ur As Range, cel As Range
    Dim adr() As String, inC() As Long
    Dim n As Long, i As Long, b As Long
    Dim fc As Object
    On Error Resume Next
    Set ur = wsDash.UsedRange
    ReDim adr(1 To ur.Cells.Count)
    ReDim inC(1 To ur.Cells.Count)
    For Each cel In ur.Cells
        If cel.Interior.Color <> oldR(0) Then
            n = n + 1
            adr(n) = cel.Address
            inC(n) = cel.Interior.Color
        End If
    Next cel
    wsDash.Cells.Interior.Color = newR(0)
    For i = 1 To n
        Set cel = wsDash.Range(adr(i))
        cel.Interior.Color = MapF(inC(i), oldR, newR)
        cel.Font.Color = MapF(cel.Font.Color, oldR, newR)
        For b = xlEdgeLeft To xlEdgeRight
            If cel.Borders(b).LineStyle <> xlNone Then cel.Borders(b).Color = MapF(cel.Borders(b).Color, oldR, newR)
        Next b
    Next i
    For i = 1 To wsDash.Cells.FormatConditions.Count
        Set fc = wsDash.Cells.FormatConditions(i)
        Select Case fc.Type
            Case 3      ' colour scale
                For b = 1 To fc.ColorScaleCriteria.Count
                    fc.ColorScaleCriteria(b).FormatColor.Color = MapF(fc.ColorScaleCriteria(b).FormatColor.Color, oldR, newR)
                Next b
            Case 4      ' data bar
                fc.BarColor.Color = MapF(fc.BarColor.Color, oldR, newR)
        End Select
        Err.Clear
    Next i
    Err.Clear
End Sub

Private Sub CardShadow(ByVal shp As Shape)
    ' v4: a soft, low shadow under every card - ink-tinted on the day canvas, deep on the night canvas
    On Error Resume Next
    With shp.Shadow
        .Visible = msoTrue
        .OffsetX = 0
        If gColors = "day" Then
            .ForeColor.RGB = RGB(30, 27, 75)
            .Transparency = 0.89
            .OffsetY = 8
            .Blur = 22
        Else
            .ForeColor.RGB = RGB(0, 0, 0)
            .Transparency = 0.62
            .OffsetY = 6
            .Blur = 18
        End If
    End With
    Err.Clear
End Sub

Private Sub FixFlagshipDetails()
    ' what depends on the tone itself rather than on one palette colour
    Dim shp As Shape
    Dim k As Long
    On Error Resume Next
    ' pools of light on the night canvas only
    DeleteShapesLike "fx_glow"
    DrawGlowF
    wsDash.Shapes("fx_glow4").ZOrder msoSendToBack
    wsDash.Shapes("fx_glow3").ZOrder msoSendToBack
    wsDash.Shapes("fx_glow2").ZOrder msoSendToBack
    wsDash.Shapes("fx_glow1").ZOrder msoSendToBack
    ' card shadows
    For Each shp In wsDash.Shapes
        If shp.Type = msoAutoShape Then
            If shp.Fill.Visible = msoTrue And shp.Line.Visible = msoTrue Then
                If shp.Fill.ForeColor.RGB = C_CARD And shp.Line.ForeColor.RGB = C_LINE And Left$(shp.Name, 4) <> "btn_" Then CardShadow shp
            End If
        End If
        Err.Clear
    Next shp
    ' state texts (one of each group is shown): their own colours, even when empty right now
    For k = 1 To 6
        ShapeTextColor DashShape("kpi" & k & "_good"), C_POS
        ShapeTextColor DashShape("kpi" & k & "_bad"), C_BAD
        ShapeTextColor DashShape("kpi" & k & "_neutral"), C_INK2
    Next k
    ShapeTextColor DashShape("story_good"), HeroPos()
    ShapeTextColor DashShape("story_bad"), HeroBad()
    ShapeTextColor DashShape("story_neutral"), RGB(71, 85, 105)
    For k = 1 To 4
        ShapeTextColor DashShape("alr_g" & k), C_POS
        ShapeTextColor DashShape("alr_a" & k), C_WARN
        ShapeTextColor DashShape("alr_r" & k), C_BAD
        ShapeTextColor DashShape("alrf_ok" & k), C_POS
        ShapeTextColor DashShape("alrf_warn" & k), C_WARN
        ShapeTextColor DashShape("alrf_crit" & k), C_BAD
    Next k
    ' text on the coloured buttons
    ShapeTextColor DashShape("btn_reset"), C_INK
    ShapeTextColor DashShape("btn_design"), C_HDARK
    ShapeTextColor DashShape("btn_refresh"), C_WHITE
    ShapeTextColor DashShape("btn_design2"), C_WHITE
    ApplyV5Finish
    ' initials badges: the leader reads on the main colour, the others in their own colour on its tint
    For k = 1 To 5
        Set shp = Nothing
        Set shp = DashShape("rank_av" & k)
        If Not shp Is Nothing Then
            If k = 1 Then shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = OnColor(C_PRIMARY) Else shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Pal(k)
        End If
    Next k
    Err.Clear
End Sub

Private Function FlagSeries(ByVal acc As String, ByVal isDay As Boolean, ByVal k As Long) As Long
    ' v4 varied series colours: after the main colour and the accent, six distinct hues chosen
    ' for each colour set so that none repeats the main colour or the accent (k = 1 .. 6)
    Dim order As Variant
    Select Case acc
        Case "emerald": order = Array("blue", "rose", "violet", "cyan", "orange", "slate")
        Case "ocean": order = Array("amber", "rose", "violet", "green", "orange", "slate")
        Case "rose": order = Array("blue", "amber", "teal", "green", "orange", "slate")
        Case "amber": order = Array("teal", "rose", "violet", "green", "brick", "slate")
        Case Else: order = Array("amber", "rose", "violet", "green", "orange", "slate")
    End Select
    If k < 1 Or k > 6 Then k = ((k - 1) Mod 6 + 6) Mod 6 + 1
    Select Case CStr(order(k - 1))
        Case "blue"
            If isDay Then FlagSeries = RGB(59, 91, 219) Else FlagSeries = RGB(122, 146, 255)
        Case "teal"
            If isDay Then FlagSeries = RGB(12, 138, 150) Else FlagSeries = RGB(56, 201, 190)
        Case "amber"
            If isDay Then FlagSeries = RGB(208, 138, 11) Else FlagSeries = RGB(242, 190, 92)
        Case "rose"
            If isDay Then FlagSeries = RGB(194, 65, 107) Else FlagSeries = RGB(242, 123, 160)
        Case "violet"
            If isDay Then FlagSeries = RGB(124, 92, 214) Else FlagSeries = RGB(169, 146, 250)
        Case "green"
            If isDay Then FlagSeries = RGB(47, 158, 91) Else FlagSeries = RGB(93, 211, 158)
        Case "orange"
            If isDay Then FlagSeries = RGB(224, 106, 44) Else FlagSeries = RGB(255, 148, 102)
        Case "slate"
            If isDay Then FlagSeries = RGB(100, 116, 139) Else FlagSeries = RGB(148, 163, 184)
        Case "cyan"
            If isDay Then FlagSeries = RGB(28, 155, 214) Else FlagSeries = RGB(92, 196, 242)
        Case "brick"
            If isDay Then FlagSeries = RGB(176, 58, 46) Else FlagSeries = RGB(240, 128, 112)
        Case Else: FlagSeries = C_PRIMARY
    End Select
End Function
Private Sub SigRGB(ByRef g1 As Long, ByRef g2 As Long)
    ' v6 signature gradient of the colour set (vivid on both canvases): headline card, main buttons,
    ' aurora light
    Select Case gAccent
        Case "emerald": g1 = RGB(16, 185, 129): g2 = RGB(6, 182, 212)
        Case "ocean": g1 = RGB(14, 165, 233): g2 = RGB(99, 102, 241)
        Case "rose": g1 = RGB(244, 63, 94): g2 = RGB(245, 158, 11)
        Case "amber": g1 = RGB(245, 158, 11): g2 = RGB(244, 63, 94)
        Case Else: g1 = RGB(99, 102, 241): g2 = RGB(168, 85, 247)
    End Select
End Sub

Private Sub SigIcon(ByVal nm As String)
    ' the icon of a signature button is always white
    Dim shp As Shape, k As String, x As Single, y As Single, w As Single, h As Single, act As String
    On Error Resume Next
    Set shp = DashShape(nm)
    If shp Is Nothing Then Exit Sub
    k = Mid$(shp.AlternativeText, 5)
    If InStr(k, "~") > 0 Then k = Left$(k, InStr(k, "~") - 1)
    x = shp.Left: y = shp.Top: w = shp.Width: h = shp.Height: act = shp.OnAction
    shp.Delete
    Set shp = AddSvg(wsDash, nm, k & "~w", x, y, w, h)
    If Len(act) > 0 Then shp.OnAction = act
    Err.Clear
End Sub

Private Sub SigFill(ByVal shp As Shape)
    ' fill a shape with the signature gradient, left to right
    Dim g1 As Long, g2 As Long
    On Error Resume Next
    SigRGB g1, g2
    shp.Fill.Visible = msoTrue
    shp.Fill.ForeColor.RGB = g1
    shp.Fill.BackColor.RGB = g2
    shp.Fill.TwoColorGradient msoGradientVertical, 1
    shp.Fill.ForeColor.RGB = g1
    shp.Fill.BackColor.RGB = g2
    Err.Clear
End Sub

Private Sub AccentRGB(ByVal acc As String, ByVal isDay As Boolean, ByRef p As Long, ByRef lt As Long, ByRef a As Long)
    ' Executive colour sets (v4): main colour, its lighter partner and the accent, for the day and the night canvas
    Select Case acc
        Case "emerald"
            If isDay Then p = RGB(4, 120, 87): lt = RGB(52, 168, 120): a = RGB(176, 124, 24) Else p = RGB(58, 201, 145): lt = RGB(140, 226, 186): a = RGB(230, 188, 92)
        Case "ocean"
            If isDay Then p = RGB(3, 105, 161): lt = RGB(64, 156, 214): a = RGB(14, 140, 130) Else p = RGB(84, 176, 232): lt = RGB(150, 208, 245): a = RGB(72, 208, 188)
        Case "rose"
            If isDay Then p = RGB(181, 32, 94): lt = RGB(222, 96, 146): a = RGB(99, 79, 196) Else p = RGB(240, 124, 168): lt = RGB(248, 176, 204): a = RGB(166, 150, 245)
        Case "amber"
            If isDay Then p = RGB(156, 96, 8): lt = RGB(204, 146, 40): a = RGB(37, 78, 170) Else p = RGB(232, 180, 84): lt = RGB(244, 210, 138): a = RGB(116, 162, 250)
        Case Else
            If isDay Then p = RGB(59, 91, 219): lt = RGB(116, 143, 252): a = RGB(12, 138, 150) Else p = RGB(122, 146, 255): lt = RGB(168, 187, 255): a = RGB(56, 201, 190)
    End Select
End Sub

' ==========================================================================
' STAGE 6 - EXECUTIVE SUMMARY
' ==========================================================================
Private Function SafeDiv(ByVal a As Double, ByVal b As Double) As Double
    If b <> 0 Then SafeDiv = a / b Else SafeDiv = 0
End Function

Private Function GroupBy(ByVal keyCol As Long, ByVal valCol As Long, ByRef keys() As String, ByRef sums() As Double, _
                         ByRef cnts() As Double) As Long
    Dim d As Object
    Dim k As Long, n As Long, j As Long
    Dim key As String, blankLbl As String
    Set d = CreateObject("Scripting.Dictionary")
    blankLbl = T("fl_blank")
    n = 0
    ReDim keys(1 To gRows + 1)
    ReDim sums(1 To gRows + 1)
    ReDim cnts(1 To gRows + 1)
    For k = 2 To gRows + 1
        key = CStr(gData(k, keyCol))
        If Len(Trim$(key)) = 0 Then key = blankLbl
        If Not d.Exists(key) Then
            n = n + 1
            d.Add key, n
            keys(n) = key
        End If
        j = d(key)
        sums(j) = sums(j) + NumOr0(gData(k, valCol))
        cnts(j) = cnts(j) + 1
    Next k
    If n > 0 Then
        ReDim Preserve keys(1 To n)
        ReDim Preserve sums(1 To n)
        ReDim Preserve cnts(1 To n)
    End If
    GroupBy = n
End Function

Private Function SortIdx(ByRef sums() As Double, ByVal n As Long) As Long()
    ' item indexes sorted by value, largest first
    Dim idx() As Long
    Dim i As Long, j As Long, tmp As Long
    ReDim idx(1 To IIf(n > 0, n, 1))
    For i = 1 To n
        idx(i) = i
    Next i
    If n > 1 Then QSortIdx sums, idx, 1, n
    SortIdx = idx
End Function

Private Sub QSortIdx(ByRef sums() As Double, ByRef idx() As Long, ByVal lo As Long, ByVal hi As Long)
    ' quicksort of the indexes, largest value first (recursion only on the smaller part)
    Dim i As Long, j As Long, t As Long
    Dim pv As Double
    Do While lo < hi
        i = lo
        j = hi
        pv = sums(idx((lo + hi) \ 2))
        Do While i <= j
            Do While sums(idx(i)) > pv
                i = i + 1
            Loop
            Do While sums(idx(j)) < pv
                j = j - 1
            Loop
            If i <= j Then
                t = idx(i): idx(i) = idx(j): idx(j) = t
                i = i + 1
                j = j - 1
            End If
        Loop
        If j - lo < hi - i Then
            If lo < j Then QSortIdx sums, idx, lo, j
            lo = i
        Else
            If i < hi Then QSortIdx sums, idx, i, hi
            hi = j
        End If
    Loop
End Sub

Private Function KpiValue(ByVal k As Long, ByRef tot() As Double) As Double
    Select Case kKind(k)
        Case "sum": KpiValue = tot(kNum(k))
        Case "avg", "avg2", "ratio", "avgfield": KpiValue = SafeDiv(tot(kNum(k)), tot(kDen(k)))
        Case Else: KpiValue = 0
    End Select
End Function

Private Function DistinctCount(ByVal fieldName As String) As Long
    Dim d As Object, c As Long, k As Long
    c = ColOf(fieldName)
    If c = 0 Then Exit Function
    Set d = CreateObject("Scripting.Dictionary")
    For k = 2 To gRows + 1
        d(CStr(gData(k, c))) = 1
    Next k
    DistinctCount = d.Count
End Function

Private Function NumFmtOf(ByVal fmt As String) As String
    Select Case fmt
        Case "p": NumFmtOf = "0.0%"
        Case "d": NumFmtOf = "#,##0.0"
        Case Else: NumFmtOf = "#,##0"
    End Select
End Function

Private Sub BuildSummary()
    Dim r As Long, k As Long, i As Long, j As Long, n As Long, lastR As Long, c As Long
    Dim totA() As Double, totC() As Double, totP() As Double
    Dim cols() As Long
    Dim per As String, subOk As Boolean
    Dim kv As Double, kc As Double, kp As Double, chg As Double, chgTxt As String
    Dim d1K() As String, d1S() As Double, d1C() As Double, n1 As Long, d1I() As Long
    Dim eK() As String, eS() As Double, eC() As Double, nE As Long, eI() As Long
    Dim dK() As String, dS() As Double, dC() As Double, nD As Long, dI() As Long
    Dim findings(1 To 5) As String, recs(1 To 3) As String
    Dim totM1 As Double, issues As Double, badK As Long, mainChg As Double, hasChg As Boolean
    Dim hasC(1 To 31) As Boolean, hasP(1 To 31) As Boolean, anyP As Boolean, sb As Long, nCur As Long, nBoth As Long
    Dim partCmp As Boolean

    ' ---- statistics from the clean data (written at build time) ----
    ReDim totA(1 To gCmpCount)
    ReDim totC(1 To gCmpCount)
    ReDim totP(1 To gCmpCount)
    ReDim cols(1 To gCmpCount)
    For j = 1 To gCmpCount
        cols(j) = ColOf(gCmpFields(j))
    Next j
    ' sub-periods (months) with rows in the selected and in the previous period
    If gMode <> "N" Then
        For k = 2 To gRows + 1
            If IsNumericValue(gData(k, colSub)) Then
                sb = CLng(gData(k, colSub))
                If sb >= 1 And sb <= 31 Then
                    per = PeriodOfRow(gData, k)
                    If per = gCurPer Then hasC(sb) = True
                    If per = gPrevPer And Len(gPrevPer) > 0 Then hasP(sb) = True
                End If
            End If
        Next k
        For sb = 1 To 31
            If hasP(sb) Then anyP = True
            If hasC(sb) Then nCur = nCur + 1
            If hasC(sb) And hasP(sb) Then nBoth = nBoth + 1
        Next sb
    End If
    For k = 2 To gRows + 1
        per = PeriodOfRow(gData, k)
        subOk = False
        If gMode <> "N" Then
            If IsNumericValue(gData(k, colSub)) Then
                sb = CLng(gData(k, colSub))
                If sb >= 1 And sb <= 31 Then
                    If anyP Then subOk = (hasC(sb) And hasP(sb)) Else subOk = (sb <= gLastSub)
                End If
            End If
        End If
        For j = 1 To gCmpCount
            totA(j) = totA(j) + NumOr0(gData(k, cols(j)))
            If subOk Then
                If per = gCurPer Then totC(j) = totC(j) + NumOr0(gData(k, cols(j)))
                If per = gPrevPer And Len(gPrevPer) > 0 Then totP(j) = totP(j) + NumOr0(gData(k, cols(j)))
            End If
        Next j
    Next k
    n1 = GroupBy(colDim1, colM1, d1K, d1S, d1C)
    d1I = SortIdx(d1S, n1)
    nE = GroupBy(colDimE, colM1, eK, eS, eC)
    eI = SortIdx(eS, nE)
    nD = GroupBy(colDimD, colM1, dK, dS, dC)
    dI = SortIdx(dS, nD)
    totM1 = totA(CmpIdx(hM1))

    ' ---- sheet ----
    Set wsSum = CreateSheet(gShSum, "sum")
    wsSum.Tab.Color = C_ACCENT
    HideGrid wsSum, False
    wsSum.Cells.Font.Name = gFontMed
    wsSum.Cells.Font.Size = 10
    wsSum.Rows(1).RowHeight = 30
    wsSum.Columns(1).ColumnWidth = 2
    wsSum.Columns(2).ColumnWidth = 34
    wsSum.Range(wsSum.Columns(3), wsSum.Columns(8)).ColumnWidth = 17
    AddNavButtons wsSum, "sum"

    wsSum.Cells(3, 2).Value = gTitle & " - " & T("exec_sum")
    wsSum.Cells(3, 2).Font.Size = 18
    wsSum.Cells(3, 2).Font.Name = gFontBold
    wsSum.Cells(3, 2).Font.Bold = True
    wsSum.Cells(3, 2).Font.Color = C_HDARK
    If gMaxDate > 0 Then
        wsSum.Cells(4, 2).Value = T("data_from") & " " & FmtDate(gMinDate) & " " & T("to") & " " & FmtDate(gMaxDate) & "   |   " & _
                                  Format$(gRows, "#,##0") & " " & T("rows_word") & "   |   '" & gSrcName & "'"
    Else
        wsSum.Cells(4, 2).Value = Format$(gRows, "#,##0") & " " & T("rows_word") & "   |   '" & gSrcName & "'"
    End If
    wsSum.Cells(4, 2).Font.Color = C_GREY

    r = 6
    SumSection r, T("key_figures")
    r = 7
    If gMode <> "N" Then
        partCmp = (gLastSub < gSubMax) Or (anyP And nBoth < nCur)
        SumHeader r, Array(T("indicator"), T("all_data"), gCurPer & IIf(partCmp, " *", ""), gPrevPer & IIf(partCmp, " *", ""), T("change"))
    Else
        SumHeader r, Array(T("indicator"), T("all_data"))
    End If
    badK = -1
    hasChg = False
    For k = 0 To 5
        If kKind(k) <> "blank" Then
            r = r + 1
            wsSum.Cells(r, 2).Value = kTitle(k)
            Select Case kKind(k)
                Case "distinct": kv = DistinctCount(kField(k))
                Case "share": kv = SafeDiv(d1S(d1I(1)), totM1)
                Case Else: kv = KpiValue(k, totA)
            End Select
            wsSum.Cells(r, 3).Value = kv
            wsSum.Cells(r, 3).NumberFormat = NumFmtOf(kFmt(k))
            If gMode <> "N" And IsComparable(kKind(k)) Then
                kc = KpiValue(k, totC)
                kp = KpiValue(k, totP)
                wsSum.Cells(r, 4).Value = kc
                wsSum.Cells(r, 5).Value = kp
                wsSum.Range(wsSum.Cells(r, 4), wsSum.Cells(r, 5)).NumberFormat = NumFmtOf(kFmt(k))
                If kp = 0 Or kc = 0 Then
                    chgTxt = "-"
                    wsSum.Cells(r, 6).Font.Color = C_GREY
                Else
                    If kKind(k) = "ratio" Then
                        chg = kc - kp
                        chgTxt = Format$(Abs(chg) * 100, "0.0") & " " & T("pts")
                    Else
                        chg = (kc - kp) / Abs(kp)
                        chgTxt = Format$(Abs(chg), "0.0%")
                    End If
                    If k = 0 Then
                        mainChg = chg
                        hasChg = True
                    End If
                    If chg >= 0 Then chgTxt = ChrW(9650) & " " & chgTxt Else chgTxt = ChrW(9660) & " " & chgTxt
                    If kPol(k) = 0 Then
                        wsSum.Cells(r, 6).Font.Color = C_GREY
                    ElseIf (chg >= 0) = (kPol(k) > 0) Then
                        wsSum.Cells(r, 6).Font.Color = C_GOOD
                    Else
                        wsSum.Cells(r, 6).Font.Color = C_BAD
                    End If
                End If
                wsSum.Cells(r, 6).Value = chgTxt
                wsSum.Cells(r, 6).Font.Bold = True
                SumRowLine r, 2, 6
            Else
                SumRowLine r, 2, IIf(gMode <> "N", 6, 3)
            End If
            If kKind(k) = "ratio" And kPol(k) < 0 Then badK = k
        End If
    Next k
    If gMode <> "N" And partCmp Then
        r = r + 1
        wsSum.Cells(r, 2).Value = "* " & T("same_subs")
        wsSum.Cells(r, 2).Font.Color = C_GREY
        wsSum.Cells(r, 2).Font.Size = 9
    End If

    ' ---- findings and recommendations ----
    If gMaxDate > 0 Then
        findings(1) = TT("f_overview", hM1, FmtN(totM1), FmtN(gRows), gNounS, FmtDate(gMinDate), FmtDate(gMaxDate))
    Else
        findings(1) = TT("f_overview_n", hM1, FmtN(totM1), FmtN(gRows), gNounS)
    End If
    If gMode <> "N" And hasChg Then
        findings(2) = TT("f_change", gCurPer, hM1, FmtN(totC(CmpIdx(hM1))), SignedPct(mainChg), gPrevPer, FmtN(totP(CmpIdx(hM1))))
    ElseIf gMode <> "N" Then
        findings(2) = TT("f_nochange", gCurPer)
    ElseIf nD > 0 And hDimD <> hDim1 Then
        findings(2) = TT("f_lead", hDimD, dK(dI(1)), P0(SafeDiv(dS(dI(1)), totM1)))
    End If
    If n1 > 0 Then
        findings(3) = TT("f_lead", hDim1, d1K(d1I(1)), P0(SafeDiv(d1S(d1I(1)), totM1)))
        If n1 >= 2 Then findings(4) = TT("f_low", hDim1, d1K(d1I(n1)), FmtN(d1S(d1I(n1))), P1(SafeDiv(d1S(d1I(n1)), totM1)))
    End If
    If nE > 0 Then findings(4) = findings(4) & IIf(Len(findings(4)) > 0, " ", "") & _
        TT("f_item", hDimE, eK(eI(1)), FmtN(eS(eI(1))), P1(SafeDiv(eS(eI(1)), totM1)))
    issues = gBadNum + gBadDate + gDupRows + gBlankKey + gHierConf + gDupIds
    findings(5) = TT("f_dq", FmtN(issues), FmtN(gTextNum + gTextDate + gTrimmed + gCaseFixed), wsDQ_Name())

    If gMode <> "N" And hasChg And n1 >= 1 And kPol(0) >= 0 Then
        If mainChg < 0 Then
            recs(1) = TT("r_decline", hM1, Format$(Abs(mainChg), "0.0%"), gPrevPer, hDim1, d1K(d1I(n1)))
        Else
            recs(1) = TT("r_growth", hM1, Format$(Abs(mainChg), "0.0%"), d1K(d1I(1)), hDim1)
        End If
    ElseIf n1 >= 2 Then
        recs(1) = TT("r_low", hDim1, d1K(d1I(n1)), d1K(d1I(1)))
    End If
    If badK >= 0 Then
        recs(2) = TT("r_bad", kTitle(badK), gCDim)
    ElseIf n1 >= 2 Then
        recs(2) = TT("r_conc", d1K(d1I(1)), P0(SafeDiv(d1S(d1I(1)), totM1)), hDim1)
    End If
    If issues > 0 Then recs(3) = TT("r_dq", FmtN(issues)) Else recs(3) = T("r_dq_ok")

    r = r + 2
    SumSection r, T("findings")
    j = 0
    For i = 1 To 5
        If Len(findings(i)) > 0 Then
            j = j + 1
            SumText r + j, ChrW(8226) & " " & findings(i)
        End If
    Next i
    r = r + j + 2
    SumSection r, T("recs")
    j = 0
    For i = 1 To 3
        If Len(recs(i)) > 0 Then
            j = j + 1
            SumText r + j, j & ". " & recs(i)
        End If
    Next i

    r = r + j + 2
    SumSection r, TT("rank_title", hDimE, hM1)
    r = r + 1
    SumHeader r, Array(hDimE, hM1, T("share"), gNoun)
    For i = 1 To 5
        If i > nE Then Exit For
        r = r + 1
        n = eI(i)
        wsSum.Cells(r, 2).Value = i & ". " & eK(n)
        wsSum.Cells(r, 3).Value = eS(n)
        wsSum.Cells(r, 4).Value = SafeDiv(eS(n), totM1)
        wsSum.Cells(r, 5).Value = eC(n)
        wsSum.Cells(r, 3).NumberFormat = "#,##0"
        wsSum.Cells(r, 4).NumberFormat = "0.0%"
        wsSum.Cells(r, 5).NumberFormat = "#,##0"
        SumRowLine r, 2, 5
    Next i
    lastR = r + 1
    c = 8

    On Error Resume Next
    Application.PrintCommunication = False
    With wsSum.PageSetup
        .PrintArea = wsSum.Range(wsSum.Cells(1, 1), wsSum.Cells(lastR, c)).Address
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
    End With
    Application.PrintCommunication = True
    Err.Clear
    On Error GoTo 0
End Sub

Private Function wsDQ_Name() As String
    wsDQ_Name = gShDQ
End Function

Private Sub SumSection(ByVal r As Long, ByVal txt As String)
    With wsSum.Range(wsSum.Cells(r, 2), wsSum.Cells(r, 8))
        .Interior.Color = C_PRIMARY
        .Font.Color = C_WHITE
        .Font.Bold = True
        .Font.Size = 11
    End With
    wsSum.Cells(r, 2).Value = txt
    wsSum.Rows(r).RowHeight = 20
End Sub

Private Sub SumHeader(ByVal r As Long, ByVal items As Variant)
    Dim i As Long
    For i = LBound(items) To UBound(items)
        wsSum.Cells(r, 2 + i - LBound(items)).Value = items(i)
    Next i
    With wsSum.Range(wsSum.Cells(r, 2), wsSum.Cells(r, 2 + UBound(items) - LBound(items)))
        .Font.Bold = True
        .Font.Color = C_HDARK
        .Interior.Color = C_TINT
    End With
End Sub

Private Sub SumRowLine(ByVal r As Long, ByVal c1 As Long, ByVal c2 As Long)
    With wsSum.Range(wsSum.Cells(r, c1), wsSum.Cells(r, c2)).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = C_TINT
        .Weight = xlThin
    End With
End Sub

Private Sub SumText(ByVal r As Long, ByVal txt As String)
    With wsSum.Range(wsSum.Cells(r, 2), wsSum.Cells(r, 8))
        .Merge
        .WrapText = True
        .VerticalAlignment = xlTop
        .Font.Color = C_HDARK
    End With
    wsSum.Cells(r, 2).Value = txt
    wsSum.Rows(r).RowHeight = 30
End Sub

' ==========================================================================
' STAGE 7 - DATA QUALITY REPORT
' ==========================================================================
Private Function RoleOf(ByVal c As Long) As String
    Dim s As String
    If c = colDate Then s = T("ro_date")
    If c = colM1 Then s = T("ro_main")
    If c = colM2 Then s = T("ro_m2")
    If c = colM3 Then s = T("ro_m3")
    If c = colBad Then s = T("ro_bad")
    If c = colA1 Then s = T("ro_avg")
    If c = colId Then s = T("ro_id")
    If c = colDimE Then s = T("ro_item")
    If c = colDimD Then s = T("ro_dimd")
    If c = colDim2 Then s = T("ro_dim2")
    If c = colDim1 Then s = T("ro_dim1")
    If Len(s) = 0 And c <= gSrcCols Then
        Select Case gTyp(c)
            Case T_YEAR, T_MONTH, T_PART: s = T("ro_period")
            Case T_CAT: s = T("ro_cat")
            Case T_NUM: s = T("ro_num")
            Case T_TEXT, T_NAME: s = T("ro_text")
            Case T_EMPTY: s = T("ro_empty")
            Case Else: s = "-"
        End Select
    End If
    If Len(s) = 0 Then s = T("ro_helper")
    RoleOf = s
End Function

Private Sub BuildQualityReport()
    Dim r As Long, c As Long, k As Long, nS As Long, i As Long
    Dim v As Variant
    Dim nBlank As Long, nDate As Long, nNum As Long, nText As Long
    Dim hasMin As Boolean, mn As Double, mx As Double, x As Double
    Dim dict As Object
    Dim key As String, typ As String
    Dim smp(1 To 3) As String
    Dim parts() As String, pTxt As String, ch As Long, pa As Long

    Set wsDQ = CreateSheet(gShDQ, "dq")
    wsDQ.Tab.Color = C_ACCENT_SOFT
    HideGrid wsDQ, False
    wsDQ.Cells.Font.Name = gFontMed
    wsDQ.Cells.Font.Size = 9
    wsDQ.Rows(1).RowHeight = 30
    wsDQ.Columns(1).ColumnWidth = 2
    wsDQ.Columns(2).ColumnWidth = 46
    wsDQ.Columns(3).ColumnWidth = 18
    wsDQ.Columns(4).ColumnWidth = 52
    wsDQ.Range(wsDQ.Columns(5), wsDQ.Columns(12)).ColumnWidth = 15
    AddNavButtons wsDQ, "dq"

    wsDQ.Cells(3, 2).Value = T("dq_title")
    wsDQ.Cells(3, 2).Font.Size = 16
    wsDQ.Cells(3, 2).Font.Bold = True
    wsDQ.Cells(3, 2).Font.Color = C_HDARK
    wsDQ.Cells(4, 2).Value = TT("dq_source", gSrcName, CStr(gHdrRow), CStr(gSrcCols), gDateOrder, gAct)
    wsDQ.Cells(4, 2).Font.Color = C_GREY

    ' ---- row counts ----
    r = 6
    DQHeader r, Array(T("dq_rows"), T("dq_n"), "")
    DQRow r + 1, T("dq_src_rows"), gSrcRows, ""
    DQRow r + 2, T("dq_blank_rows"), gBlankRows, IIf(gBlankRows > 0, T("act_removed"), T("act_none"))
    DQRow r + 3, T("dq_clean_rows"), gRows, gShClean

    ' ---- checks ----
    r = 11
    DQHeader r, Array(T("dq_check"), T("dq_affected"), T("dq_action"))
    gChecks = 0
    r = r + 1
    DQCheck r, T("c_blank"), gBlankRows, T("act_removed")
    DQCheck r, T("c_space"), gTrimmed, T("act_trim")
    DQCheck r, T("c_case"), gCaseFixed, T("act_case")
    DQCheck r, T("c_textnum"), gTextNum, T("act_num")
    DQCheck r, T("c_badnum"), gBadNum, T("act_keep")
    DQCheck r, T("c_textdate"), gTextDate, T("act_date")
    DQCheck r, T("c_baddate"), gBadDate, T("act_blank") & " " & gBadDateList
    DQCheck r, T("c_duprows"), gDupRows, T("act_keep")
    If colId > 0 Then DQCheck r, TT("c_dupid", hId), gDupIds, T("act_keep")
    DQCheck r, TT("c_neg", hM1), gNegValues, T("act_keep")
    DQCheck r, TT("c_blankkey", hM1, hDim1), gBlankKey, T("act_keep")
    If Not gM1IsRecords Then DQCheck r, TT("c_out", hM1), gOutliers, T("act_out"), True
    If Len(gHierText) > 0 Then
        parts = Split(gHierText, "|")
        For i = LBound(parts) To UBound(parts) - 2
            If InStr(parts(i), ">") > 0 Then
                ch = CLng(Split(parts(i), ">")(0))
                pa = CLng(Split(parts(i), ">")(1))
                pTxt = TT("c_hier", gHdr(ch), gHdr(pa))
                DQCheck r, pTxt, CLng(parts(i + 1)), T("act_hier")
            End If
        Next i
    Else
        DQCheck r, T("c_hier_none"), 0, T("act_none")
    End If
    If colDate > 0 Then DQCheck r, TT("c_partial", FmtDate(gMaxDate)), gPartialMonth, T("act_partial"), True
    DQCheck r, T("c_renamed"), gRenamedHdr, T("act_renamed"), True
    DQCheck r, T("c_helpers"), gCols - gSrcCols, T("act_helpers"), True

    ' ---- column profile (computed from the clean data) ----
    r = r + 1
    DQHeader r, Array(T("dq_col"), T("dq_role"), T("dq_type"), T("dq_blanks"), T("dq_distinct"), T("dq_min"), T("dq_max"), _
                      T("dq_s1"), T("dq_s2"), T("dq_s3"))
    For c = 1 To gCols
        nBlank = 0: nDate = 0: nNum = 0: nText = 0: nS = 0
        hasMin = False: mn = 0: mx = 0
        smp(1) = "": smp(2) = "": smp(3) = ""
        Set dict = CreateObject("Scripting.Dictionary")
        For k = 2 To gRows + 1
            v = gData(k, c)
            If IsEmpty(v) Then
                nBlank = nBlank + 1
            ElseIf VarType(v) = vbString And Len(CStr(v)) = 0 Then
                nBlank = nBlank + 1
            Else
                x = 0
                If VarType(v) = vbDate Then
                    If CDbl(v) >= 1 Then nDate = nDate + 1
                    x = CDbl(v)
                    key = "D" & CStr(x)
                ElseIf IsNumericValue(v) Then
                    nNum = nNum + 1
                    x = CDbl(v)
                    key = "N" & CStr(x)
                Else
                    nText = nText + 1
                    key = "T" & CStr(v)
                End If
                If VarType(v) = vbDate Or IsNumericValue(v) Then
                    If Not hasMin Then
                        mn = x: mx = x: hasMin = True
                    Else
                        If x < mn Then mn = x
                        If x > mx Then mx = x
                    End If
                End If
                If dict.Count < 100000 Then
                    If Not dict.Exists(key) Then
                        dict.Add key, 1
                        If nS < 3 Then
                            nS = nS + 1
                            If VarType(v) = vbDate Then smp(nS) = FmtDate(CDate(v)) Else smp(nS) = CStr(v)
                        End If
                    End If
                End If
            End If
        Next k
        If nDate + nNum + nText = 0 Then
            typ = T("ty_empty")
        ElseIf nDate > 0 And nNum = 0 And nText = 0 Then
            typ = T("ty_date")
        ElseIf nNum > 0 And nDate = 0 And nText = 0 Then
            typ = T("ty_num")
        ElseIf nText > 0 And nDate = 0 And nNum = 0 Then
            typ = T("ty_text")
        Else
            typ = T("ty_mixed") & " (" & nDate & " / " & nNum & " / " & nText & ")"
        End If

        r = r + 1
        wsDQ.Cells(r, 2).Value = gData(1, c)
        wsDQ.Cells(r, 3).Value = RoleOf(c)
        wsDQ.Cells(r, 4).Value = typ
        wsDQ.Cells(r, 5).Value = nBlank
        wsDQ.Cells(r, 6).Value = dict.Count
        If hasMin And nDate > 0 And nNum = 0 Then
            wsDQ.Cells(r, 7).Value = CDate(mn)
            wsDQ.Cells(r, 8).Value = CDate(mx)
            wsDQ.Range(wsDQ.Cells(r, 7), wsDQ.Cells(r, 8)).NumberFormat = "dd-mmm-yyyy"
        ElseIf hasMin And nNum > 0 Then
            wsDQ.Cells(r, 7).Value = mn
            wsDQ.Cells(r, 8).Value = mx
            wsDQ.Range(wsDQ.Cells(r, 7), wsDQ.Cells(r, 8)).NumberFormat = "#,##0.##"
        Else
            wsDQ.Cells(r, 7).Value = "-"
            wsDQ.Cells(r, 8).Value = "-"
        End If
        wsDQ.Range(wsDQ.Cells(r, 9), wsDQ.Cells(r, 11)).NumberFormat = "@"
        wsDQ.Cells(r, 9).Value = smp(1)
        wsDQ.Cells(r, 10).Value = smp(2)
        wsDQ.Cells(r, 11).Value = smp(3)
        If nBlank > 0 Then wsDQ.Cells(r, 5).Interior.Color = C_WARN_FILL
        If c = colM1 Or c = colDim1 Or c = colDate Then wsDQ.Cells(r, 3).Font.Bold = True
        DQLine r, 2, 11
    Next c
    wsDQ.Range(wsDQ.Cells(5, 5), wsDQ.Cells(r, 6)).HorizontalAlignment = xlRight
End Sub

Private Sub DQHeader(ByVal r As Long, ByVal items As Variant)
    Dim i As Long, cLast As Long
    For i = LBound(items) To UBound(items)
        wsDQ.Cells(r, 2 + i - LBound(items)).Value = items(i)
    Next i
    cLast = 2 + UBound(items) - LBound(items)
    With wsDQ.Range(wsDQ.Cells(r, 2), wsDQ.Cells(r, cLast))
        .Interior.Color = C_PRIMARY
        .Font.Color = C_WHITE
        .Font.Bold = True
    End With
    wsDQ.Rows(r).RowHeight = 20
End Sub

Private Sub DQRow(ByVal r As Long, ByVal txt As String, ByVal n As Long, ByVal action As String)
    wsDQ.Cells(r, 2).Value = txt
    wsDQ.Cells(r, 3).Value = n
    wsDQ.Cells(r, 3).NumberFormat = "#,##0"
    wsDQ.Cells(r, 4).Value = action
    DQLine r, 2, 4
End Sub

Private Sub DQCheck(ByRef r As Long, ByVal txt As String, ByVal n As Long, ByVal action As String, _
                    Optional ByVal isInfo As Boolean = False)
    wsDQ.Cells(r, 2).Value = txt
    wsDQ.Cells(r, 3).Value = n
    wsDQ.Cells(r, 3).NumberFormat = "#,##0"
    If n = 0 And Not isInfo Then
        wsDQ.Cells(r, 4).Value = T("act_noissue")
    Else
        wsDQ.Cells(r, 4).Value = action
    End If
    wsDQ.Cells(r, 4).WrapText = True
    If isInfo Then
        wsDQ.Cells(r, 3).Interior.Color = C_TINT
    ElseIf n > 0 Then
        wsDQ.Cells(r, 3).Interior.Color = C_WARN_FILL
        wsDQ.Cells(r, 3).Font.Bold = True
    Else
        wsDQ.Cells(r, 3).Interior.Color = C_OK_FILL
    End If
    DQLine r, 2, 4
    gChecks = gChecks + 1
    r = r + 1
End Sub

Private Sub DQLine(ByVal r As Long, ByVal c1 As Long, ByVal c2 As Long)
    With wsDQ.Range(wsDQ.Cells(r, c1), wsDQ.Cells(r, c2)).Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Color = C_TINT
        .Weight = xlThin
    End With
End Sub

' ==========================================================================
' FORMATS
' ==========================================================================
Private Function FmtDate(ByVal d As Date) As String
    FmtDate = Format$(Day(d), "00") & "-" & MonthName2(Month(d)) & "-" & Year(d)
End Function

Private Function FmtMonth(ByVal d As Date) As String
    FmtMonth = MonthName2(Month(d)) & " " & Year(d)
End Function

Private Function FmtN(ByVal x As Double) As String
    FmtN = Format$(x, "#,##0")
End Function

Private Function P1(ByVal x As Double) As String
    P1 = Format$(x, "0.0%")
End Function

Private Function P0(ByVal x As Double) As String
    P0 = Format$(x, "0%")
End Function

Private Function SignedPct(ByVal x As Double) As String
    If x >= 0 Then SignedPct = "+" & Format$(x, "0.0%") Else SignedPct = "-" & Format$(Abs(x), "0.0%")
End Function

' ==========================================================================
' SHAPES, TEXT, BUTTONS AND NAVIGATION (house design 7.1, 7.10)
' ==========================================================================
Private Function AlignStart() As Long
    If gRTL Then AlignStart = msoAlignRight Else AlignStart = msoAlignLeft
End Function

Private Function AlignEnd() As Long
    If gRTL Then AlignEnd = msoAlignLeft Else AlignEnd = msoAlignRight
End Function

Private Function RoleFont(ByVal role As Long) As String
    Select Case role
        Case 1: RoleFont = gFontTitle
        Case 2: RoleFont = gFontBold
        Case 4: RoleFont = FONT_FALLBACK
        Case 5: RoleFont = gFontNum
        Case Else: RoleFont = gFontMed
    End Select
End Function

Private Function AddCard(ByVal ws As Worksheet, ByVal nm As String, ByVal x As Single, ByVal y As Single, _
                         ByVal w As Single, ByVal h As Single, ByVal fillClr As Long, ByVal adj As Single, _
                         ByVal withShadow As Boolean) As Shape
    Dim shp As Shape
    If adj > 0 Then
        Set shp = ws.Shapes.AddShape(msoShapeRoundedRectangle, x, y, w, h)
        shp.Adjustments.Item(1) = adj
    Else
        Set shp = ws.Shapes.AddShape(msoShapeRectangle, x, y, w, h)
    End If
    shp.Name = nm
    shp.Placement = xlFreeFloating
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = fillClr
    shp.Line.Visible = msoFalse
    If withShadow Then
        With shp.Shadow
            .Visible = msoTrue
            .ForeColor.RGB = C_SHADOW
            .Transparency = 0.84
            .OffsetX = 0
            .OffsetY = 3
            .Blur = 12
        End With
    Else
        shp.Shadow.Visible = msoFalse
    End If
    Set AddCard = shp
End Function

Private Sub FormatTextRange(ByVal shp As Shape, ByVal sz As Single, ByVal clr As Long, ByVal role As Long, ByVal align As Long)
    With shp.TextFrame2.TextRange
        .Font.Name = RoleFont(role)
        .Font.Size = sz
        If gFontFallback And (role = 1 Or role = 2) Then .Font.Bold = msoTrue Else .Font.Bold = msoFalse
        .Font.Fill.ForeColor.RGB = clr
        .ParagraphFormat.Alignment = align
        If gRTL Then .ParagraphFormat.TextDirection = msoTextDirectionRightToLeft
    End With
End Sub

Private Function AddText(ByVal ws As Worksheet, ByVal nm As String, ByVal txt As String, ByVal x As Single, _
                         ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal sz As Single, _
                         ByVal clr As Long, ByVal role As Long, Optional ByVal linkTo As String = "", _
                         Optional ByVal align As Long = -1) As Shape
    Dim shp As Shape
    Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    shp.Name = nm
    shp.Placement = xlFreeFloating
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoFalse
    With shp.TextFrame2
        .MarginLeft = 2
        .MarginRight = 2
        .MarginTop = 0
        .MarginBottom = 0
        .WordWrap = msoTrue
        .AutoSize = msoAutoSizeNone
        .VerticalAnchor = msoAnchorMiddle
    End With
    If Len(linkTo) > 0 Then
        shp.DrawingObject.Formula = linkTo
    Else
        If Len(txt) = 0 Then txt = " "
        shp.TextFrame2.TextRange.Text = txt
    End If
    If align = -1 Then align = AlignStart()
    FormatTextRange shp, sz, clr, role, align
    Set AddText = shp
End Function

Private Sub SetShapeText(ByVal shp As Shape, ByVal txt As String, ByVal sz As Single, ByVal clr As Long, _
                         ByVal role As Long, ByVal align As Long)
    With shp.TextFrame2
        .MarginLeft = 4
        .MarginRight = 4
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .WordWrap = msoFalse
        .TextRange.Text = txt
    End With
    FormatTextRange shp, sz, clr, role, align
End Sub

Private Sub AddLineShape(ByVal ws As Worksheet, ByVal nm As String, ByVal x1 As Single, ByVal y1 As Single, _
                         ByVal x2 As Single, ByVal y2 As Single, ByVal clr As Long, ByVal wt As Single, ByVal transp As Single)
    Dim shp As Shape
    Set shp = ws.Shapes.AddLine(x1, y1, x2, y2)
    shp.Name = nm
    shp.Placement = xlFreeFloating
    shp.Line.ForeColor.RGB = clr
    shp.Line.Weight = wt
    shp.Line.Transparency = transp
End Sub

Private Function AddButton(ByVal ws As Worksheet, ByVal nm As String, ByVal capText As String, ByVal macroName As String, _
                           ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                           ByVal fillClr As Long, ByVal txtClr As Long, ByVal lineClr As Long, ByVal iconName As String) As Shape
    Dim shp As Shape, ico As Shape
    ' Flagship duotone icons: white or dark on a coloured button, a soft chip on a neutral one
    If Len(iconName) > 0 And gStyle = "flagship" Then
        If fillClr <> C_CARD And fillClr <> C_SURF2 And fillClr <> C_BG Then
            If Lum(fillClr) < 0.5 Then iconName = iconName & "~w" Else iconName = iconName & "~d"
        End If
    End If
    Set shp = AddCard(ws, nm, x, y, w, h, fillClr, 0.5, False)
    If lineClr >= 0 Then
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = lineClr
        shp.Line.Weight = 1
    End If
    SetShapeText shp, capText, 10, txtClr, 2, msoAlignCenter
    If Len(iconName) > 0 Then
        If gRTL Then shp.TextFrame2.MarginRight = h Else shp.TextFrame2.MarginLeft = h
    End If
    shp.OnAction = macroName
    If Len(iconName) > 0 Then
        If gRTL Then
            Set ico = AddSvg(ws, nm & "_ico", iconName, x + w - h + 1, y + 1, h - 2, h - 2)
        Else
            Set ico = AddSvg(ws, nm & "_ico", iconName, x + 3, y + 1, h - 2, h - 2)
        End If
        ico.OnAction = macroName
    End If
    Set AddButton = shp
End Function

Private Sub AddNavButtons(ByVal ws As Worksheet, ByVal currentRole As String)
    Dim caps As Variant, macs As Variant, icons As Variant, roles As Variant
    Dim i As Long
    Dim clr As Long
    caps = Array(T("nav_dash"), T("nav_sum"), T("nav_dq"), T("nav_data"))
    macs = Array("GoDashboard", "GoSummary", "GoQuality", "GoData")
    icons = Array("chartup", "doc", "shield", "table")
    roles = Array("dash", "sum", "dq", "data")
    ws.DisplayRightToLeft = gRTL
    For i = 0 To 3
        If CStr(roles(i)) = currentRole Then clr = C_ACCENT Else clr = C_PRIMARY
        AddButton ws, "nav_" & CStr(macs(i)), CStr(caps(i)), CStr(macs(i)), 8 + i * 122, 4, 116, 24, clr, OnColor(clr), -1, CStr(icons(i))
    Next i
End Sub

Private Function AddSvg(ByVal ws As Worksheet, ByVal nm As String, ByVal svgName As String, ByVal x As Single, _
                        ByVal y As Single, ByVal w As Single, ByVal h As Single) As Shape
    Dim shp As Shape
    Dim f As String
    f = WriteSvgFile(svgName)
    On Error Resume Next
    If Len(f) > 0 Then Set shp = ws.Shapes.AddPicture(f, msoFalse, msoTrue, x, y, w, h)
    Err.Clear
    On Error GoTo 0
    If shp Is Nothing Then
        Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
        shp.Fill.Visible = msoFalse
        shp.Line.Visible = msoFalse
        With shp.TextFrame2
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .VerticalAnchor = msoAnchorMiddle
            .TextRange.Text = ChrW(FallbackSymbol(svgName))
            .TextRange.Font.Name = FONT_SYM
            If h > 40 Then .TextRange.Font.Size = 28 Else .TextRange.Font.Size = h * 0.65
            .TextRange.Font.Fill.ForeColor.RGB = C_ACCENT
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        End With
    End If
    shp.Name = nm
    shp.Placement = xlFreeFloating
    On Error Resume Next
    shp.AlternativeText = "svg:" & svgName
    Err.Clear
    On Error GoTo 0
    Set AddSvg = shp
End Function

Private Function FallbackSymbol(ByVal svgName As String) As Long
    Select Case svgName
        Case "usercheck", "shield": FallbackSymbol = 10004
        Case "exit", "reset": FallbackSymbol = 10006
        Case "percent": FallbackSymbol = 37
        Case "chartup": FallbackSymbol = 9650
        Case "chartdown": FallbackSymbol = 9660
        Case "search": FallbackSymbol = 9906
        Case "calendar", "doc", "table", "clipboard": FallbackSymbol = 9776
        Case "bell", "alert": FallbackSymbol = 9888
        Case "refresh": FallbackSymbol = 8635
        Case "hourglass": FallbackSymbol = 8987
        Case "gear": FallbackSymbol = 9881
        Case "heart": FallbackSymbol = 9829
        Case Else: FallbackSymbol = 9733
    End Select
End Function

Private Function WriteSvgFile(ByVal svgName As String) As String
    Dim p As String
    Dim f As Integer
    On Error GoTo Bad
    p = Environ$("TEMP") & "\dash_" & svgName & ".svg"
    f = FreeFile
    Open p For Output As #f
    Print #f, SvgMarkup(svgName)
    Close #f
    WriteSvgFile = p
    Exit Function
Bad:
    On Error Resume Next
    Close #f
    WriteSvgFile = ""
End Function

Private Sub DeleteTempSvgs()
    On Error Resume Next
    Kill Environ$("TEMP") & "\dash_*.svg"
    Err.Clear
End Sub

Private Function SvgMarkup(ByVal svgName As String) As String
    If gStyle = "flagship" Then
        ' v4: colourful 3D icons; white or dark glyphs only on coloured buttons ("name~w" / "name~d")
        If InStr(svgName, "~") > 0 Then SvgMarkup = DuoIconSvg(svgName) Else SvgMarkup = IconSvg(svgName)
    ElseIf svgName = "hero" Then
        SvgMarkup = HeroSvg()
    Else
        SvgMarkup = IconSvg(svgName)
    End If
End Function

' ==========================================================================
' TEXTS (English / Arabic built from Unicode code points) AND KEYWORDS
' ==========================================================================
Private Function T(ByVal key As String) As String
    Static cacheE As Variant
    Static cacheA As Variant
    If IsEmpty(cacheE) Then
        Set cacheE = CreateObject("Scripting.Dictionary")
        Set cacheA = CreateObject("Scripting.Dictionary")
        LoadTexts cacheE, cacheA
    End If
    T = ""
    If gAR Then
        If cacheA.Exists(key) Then T = cacheA(key)
    End If
    If Len(T) = 0 And cacheE.Exists(key) Then T = cacheE(key)
End Function

Private Sub LoadTexts(ByVal dE As Object, ByVal dA As Object)
    LoadTexts1 dE, dA
    LoadTexts2 dE, dA
    LoadTexts3 dE, dA
    LoadTexts4 dE, dA
    LoadTexts5 dE, dA
    LoadTexts6 dE, dA
End Sub

Private Sub LoadTexts1(ByVal dE As Object, ByVal dA As Object)
    dE("about") = "About this data"
    dA("about") = U("0639 0646") & " " & U("0647 0630 0647") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("about_k") = "Charts show large values in thousands ('000)."
    dA("about_k") = U("0627 0644 0631 0633 0648 0645") & " " & U("062A 0639 0631 0636") & " " & U("0627 0644 0642 064A 0645") & " " & U("0627 0644 0643 0628 064A 0631 0629") & " " & U("0628 0627 0644 0623 0644 0641") & "."
    dE("about_m") = "Arrows compare the selected month with the month before."
    dA("about_m") = U("0627 0644 0623 0633 0647 0645") & " " & U("062A 0642 0627 0631 0646") & " " & U("0627 0644 0634 0647 0631") & " " & U("0627 0644 0645 062E 062A 0627 0631") & " " & U("0628 0627 0644 0634 0647 0631") & " " & U("0627 0644 0633 0627 0628 0642") & "."
    dE("about_main") = "Main measure:"
    dA("about_main") = U("0627 0644 0645 0642 064A 0627 0633") & " " & U("0627 0644 0631 0626 064A 0633 064A") & ":"
    dE("about_n") = "No date column: KPIs show their share of all data."
    dA("about_n") = U("0644 0627") & " " & U("064A 0648 062C 062F") & " " & U("0639 0645 0648 062F") & " " & U("062A 0627 0631 064A 062E") & ": " & U("0627 0644 0645 0624 0634 0631 0627 062A") & " " & U("062A 0639 0631 0636") & " " & U("0646 0633 0628 062A 0647 0627") & " " & U("0645 0646") & " " & U("0625 062C 0645 0627 0644 064A") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & "."
    dE("about_q") = "Arrows compare the selected quarter with the quarter before."
    dA("about_q") = U("0627 0644 0623 0633 0647 0645") & " " & U("062A 0642 0627 0631 0646") & " " & U("0627 0644 0631 0628 0639") & " " & U("0627 0644 0645 062E 062A 0627 0631") & " " & U("0628 0627 0644 0631 0628 0639") & " " & U("0627 0644 0633 0627 0628 0642") & "."
    dE("about_y") = "Arrows compare the selected year with the same months of the year before."
    dA("about_y") = U("0627 0644 0623 0633 0647 0645") & " " & U("062A 0642 0627 0631 0646") & " " & U("0627 0644 0633 0646 0629") & " " & U("0627 0644 0645 062E 062A 0627 0631 0629") & " " & U("0628 0646 0641 0633") & " " & U("0627 0644 0634 0647 0648 0631") & " " & U("0645 0646") & " " & U("0627 0644 0633 0646 0629") & " " & U("0627 0644 0633 0627 0628 0642 0629") & "."
    dE("above_all") = "above overall"
    dA("above_all") = U("0623 0639 0644 0649") & " " & U("0645 0646") & " " & U("0627 0644 0645 062A 0648 0633 0637") & " " & U("0627 0644 0639 0627 0645")
    dE("achievement") = "Target achievement"
    dA("achievement") = U("0646 0633 0628 0629") & " " & U("062A 062D 0642 064A 0642") & " " & U("0627 0644 0647 062F 0641")
    dE("act_blank") = "Left blank:"
    dA("act_blank") = U("062A 064F 0631 0643") & " " & U("0641 0627 0631 063A 064B 0627") & ":"
    dE("act_case") = "Unified"
    dA("act_case") = U("062A 0645") & " " & U("0627 0644 062A 0648 062D 064A 062F")
    dE("act_date") = "Converted to real dates"
    dA("act_date") = U("062A 0645") & " " & U("0627 0644 062A 062D 0648 064A 0644") & " " & U("0625 0644 0649") & " " & U("062A 0648 0627 0631 064A 062E")
    dE("act_helpers") = "Period, record and flag columns for pivots"
    dA("act_helpers") = U("0623 0639 0645 062F 0629") & " " & U("0641 062A 0631 0627 062A") & " " & U("0648 0639 062F 0651") & " " & U("0648 0645 0624 0634 0631 0627 062A") & " " & U("0644 0644 062C 062F 0627 0648 0644") & " " & U("0627 0644 0645 062D 0648 0631 064A 0629")
    dE("act_hier") = "Kept - fix the master data"
    dA("act_hier") = U("062A 0645") & " " & U("0627 0644 0625 0628 0642 0627 0621") & " - " & U("0635 062D 0651 062D") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0627 0644 0623 0633 0627 0633 064A 0629")
    dE("act_keep") = "Kept - review in the source"
    dA("act_keep") = U("062A 0645") & " " & U("0627 0644 0625 0628 0642 0627 0621") & " - " & U("0631 0627 062C 0639") & " " & U("0627 0644 0645 0635 062F 0631")
    dE("act_noissue") = "No issue found"
    dA("act_noissue") = U("0644 0627") & " " & U("062A 0648 062C 062F") & " " & U("0645 0634 0643 0644 0629")
    dE("act_none") = "None found"
    dA("act_none") = U("0644 0627") & " " & U("064A 0648 062C 062F")
    dE("act_num") = "Converted to numbers"
    dA("act_num") = U("062A 0645") & " " & U("0627 0644 062A 062D 0648 064A 0644") & " " & U("0625 0644 0649") & " " & U("0623 0631 0642 0627 0645")
    dE("act_out") = "Kept - check they are real"
    dA("act_out") = U("062A 0645") & " " & U("0627 0644 0625 0628 0642 0627 0621") & " - " & U("062A 0623 0643 062F") & " " & U("0645 0646") & " " & U("0635 062D 062A 0647 0627")
    dE("act_partial") = "Kept; comparisons use the same sub-periods"
    dA("act_partial") = U("062A 0645") & " " & U("0627 0644 0625 0628 0642 0627 0621 061B") & " " & U("0627 0644 0645 0642 0627 0631 0646 0629") & " " & U("062A 0633 062A 062E 062F 0645") & " " & U("0646 0641 0633") & " " & U("0627 0644 0641 062A 0631 0627 062A")
    dE("act_removed") = "Removed"
    dA("act_removed") = U("062A 0645") & " " & U("0627 0644 062D 0630 0641")
    dE("act_renamed") = "Renamed in the clean data"
    dA("act_renamed") = U("062A 0645 062A") & " " & U("0625 0639 0627 062F 0629") & " " & U("0627 0644 062A 0633 0645 064A 0629") & " " & U("0641 064A") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0627 0644 0646 0638 064A 0641 0629")
    dE("act_trim") = "Trimmed, double spaces and hidden marks removed"
    dA("act_trim") = U("062A 0645") & " " & U("062D 0630 0641") & " " & U("0627 0644 0645 0633 0627 0641 0627 062A") & " " & U("0648 0627 0644 0639 0644 0627 0645 0627 062A") & " " & U("0627 0644 0645 062E 0641 064A 0629")
    dE("al_bad") = "{0} is {1}"
    dA("al_bad") = "{0} = {1}"
    dE("al_blank") = "{0} rows without {1}"
    dA("al_blank") = "{0} " & U("0633 062C 0644") & " " & U("0628 062F 0648 0646") & " {1}"
    dE("al_chg") = "{0} {1} vs {2}"
    dA("al_chg") = "{0} {1} " & U("0639 0646") & " {2}"
    dE("al_chg_none") = "Select one period to compare"
    dA("al_chg_none") = U("0627 062E 062A 0631") & " " & U("0641 062A 0631 0629") & " " & U("0648 0627 062D 062F 0629") & " " & U("0644 0644 0645 0642 0627 0631 0646 0629")
    dE("al_conc") = "Top {2} {0} hold {1}"
    dA("al_conc") = U("0623 0639 0644 0649") & " {2} " & U("0641 064A") & " {0} " & U("062A 0645 062B 0644") & " {1}"
    dE("al_dq") = "{0} data issues (see Data Quality)"
    dA("al_dq") = "{0} " & U("0645 0644 0627 062D 0638 0629") & " " & U("0639 0644 0649") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & " (" & U("0631 0627 062C 0639") & " " & U("062C 0648 062F 0629") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & ")"
    dE("al_dq_ok") = "No data quality issues"
    dA("al_dq_ok") = U("0644 0627") & " " & U("062A 0648 062C 062F") & " " & U("0645 0644 0627 062D 0638 0627 062A") & " " & U("0639 0644 0649") & " " & U("062C 0648 062F 0629") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("al_lead") = "Leader {0} holds {1} of {2}"
    dA("al_lead") = "{0} " & U("064A 0633 062A 062D 0648 0630") & " " & U("0639 0644 0649") & " {1} " & U("0645 0646") & " {2}"
    dE("al_out") = "{0} unusual values of {1}"
    dA("al_out") = "{0} " & U("0642 064A 0645 0629") & " " & U("063A 064A 0631") & " " & U("0645 0639 062A 0627 062F 0629") & " " & U("0641 064A") & " {1}"
    dE("al_out_ok") = "No unusual values of {0}"
    dA("al_out_ok") = U("0644 0627") & " " & U("062A 0648 062C 062F") & " " & U("0642 064A 0645") & " " & U("063A 064A 0631") & " " & U("0645 0639 062A 0627 062F 0629") & " " & U("0641 064A") & " {0}"
    dE("alerts") = "Alerts"
    dA("alerts") = U("0627 0644 062A 0646 0628 064A 0647 0627 062A")
    dE("all") = "All"
    dA("all") = U("0627 0644 0643 0644")
    dE("all_avg") = "Same as the overall value"
    dA("all_avg") = U("0645 0633 0627 0648 064D") & " " & U("0644 0644 0642 064A 0645 0629") & " " & U("0627 0644 0639 0627 0645 0629")
    dE("all_data") = "All data"
    dA("all_data") = U("0643 0644") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("and") = " and "
    dA("and") = " " & U("0648")
    dE("avg") = "Avg"
    dA("avg") = U("0645 062A 0648 0633 0637")
    dE("avg_pct") = "{0} {1} {2}"
    dA("avg_pct") = "{0} {1} {2}"
    dE("avg_per") = "Average per"
    dA("avg_per") = U("0627 0644 0645 062A 0648 0633 0637") & " " & U("0644 0643 0644")
    dE("avg_pts") = "{0} {1} pts {2}"
    dA("avg_pts") = "{0} {1} " & U("0646 0642 0637 0629") & " {2}"
    dE("band") = "Band"
    dA("band") = U("0634 0631 064A 062D 0629")
    dE("below_all") = "below overall"
    dA("below_all") = U("0623 0642 0644") & " " & U("0645 0646") & " " & U("0627 0644 0645 062A 0648 0633 0637") & " " & U("0627 0644 0639 0627 0645")
    dE("bot5") = "Bottom 5"
    dA("bot5") = U("0623 0642 0644") & " 5"
    dE("brand2") = "Dashboard"
    dA("brand2") = U("0644 0648 062D 0629") & " " & U("0627 0644 0645 0624 0634 0631 0627 062A")
    dE("brand_education") = "Education"
    dA("brand_education") = U("0627 0644 062A 0639 0644 064A 0645")
    dE("brand_finance") = "Finance"
    dA("brand_finance") = U("0627 0644 0645 0627 0644 064A 0629")
    dE("brand_general") = "Analytics"
    dA("brand_general") = U("0627 0644 062A 062D 0644 064A 0644 0627 062A")
    dE("brand_healthcare") = "Healthcare"
    dA("brand_healthcare") = U("0627 0644 0631 0639 0627 064A 0629") & " " & U("0627 0644 0635 062D 064A 0629")
    dE("brand_hr") = "People"
    dA("brand_hr") = U("0627 0644 0645 0648 0627 0631 062F") & " " & U("0627 0644 0628 0634 0631 064A 0629")
    dE("brand_inventory") = "Inventory"
    dA("brand_inventory") = U("0627 0644 0645 062E 0632 0648 0646")
    dE("brand_logistics") = "Logistics"
    dA("brand_logistics") = U("0627 0644 0634 062D 0646") & " " & U("0648 0627 0644 062A 0648 0635 064A 0644")
    dE("brand_marketing") = "Marketing"
    dA("brand_marketing") = U("0627 0644 062A 0633 0648 064A 0642")
    dE("brand_production") = "Production"
    dA("brand_production") = U("0627 0644 0625 0646 062A 0627 062C")
    dE("brand_projects") = "Projects"
    dA("brand_projects") = U("0627 0644 0645 0634 0631 0648 0639 0627 062A")
    dE("brand_realestate") = "Real Estate"
    dA("brand_realestate") = U("0627 0644 0639 0642 0627 0631 0627 062A")
    dE("brand_sales") = "Sales"
    dA("brand_sales") = U("0627 0644 0645 0628 064A 0639 0627 062A")
    dE("brand_service") = "Service"
    dA("brand_service") = U("062E 062F 0645 0629") & " " & U("0627 0644 0639 0645 0644 0627 0621")
    dE("budget_used") = "Budget used %"
    dA("budget_used") = U("0646 0633 0628 0629") & " " & U("0627 0633 062A 0647 0644 0627 0643") & " " & U("0627 0644 0645 064A 0632 0627 0646 064A 0629")
End Sub

Private Sub LoadTexts2(ByVal dE As Object, ByVal dA As Object)
    dE("c_baddate") = "Text that is not a valid date"
    dA("c_baddate") = U("0646 0635") & " " & U("0644 0627") & " " & U("064A 0645 062B 0644") & " " & U("062A 0627 0631 064A 062E 064B 0627") & " " & U("0635 062D 064A 062D 064B 0627")
    dE("c_badnum") = "Text that is not a number in a numeric column"
    dA("c_badnum") = U("0646 0635") & " " & U("063A 064A 0631") & " " & U("0631 0642 0645 064A") & " " & U("062F 0627 062E 0644") & " " & U("0639 0645 0648 062F") & " " & U("0631 0642 0645 064A")
    dE("c_blank") = "Fully blank rows"
    dA("c_blank") = U("0635 0641 0648 0641") & " " & U("0641 0627 0631 063A 0629") & " " & U("0628 0627 0644 0643 0627 0645 0644")
    dE("c_blankkey") = "Rows without {0} or {1}"
    dA("c_blankkey") = U("0635 0641 0648 0641") & " " & U("0628 062F 0648 0646") & " {0} " & U("0623 0648") & " {1}"
    dE("c_case") = "Values that differ only by upper / lower case"
    dA("c_case") = U("0642 064A 0645") & " " & U("062A 062E 062A 0644 0641") & " " & U("0641 064A") & " " & U("062D 0627 0644 0629") & " " & U("0627 0644 0623 062D 0631 0641") & " " & U("0641 0642 0637")
    dE("c_dupid") = "Duplicate {0}"
    dA("c_dupid") = U("062A 0643 0631 0627 0631") & " {0}"
    dE("c_duprows") = "Fully duplicated rows"
    dA("c_duprows") = U("0635 0641 0648 0641") & " " & U("0645 0643 0631 0631 0629") & " " & U("0628 0627 0644 0643 0627 0645 0644")
    dE("c_helpers") = "Helper columns added"
    dA("c_helpers") = U("0623 0639 0645 062F 0629") & " " & U("0645 0633 0627 0639 062F 0629") & " " & U("0645 0636 0627 0641 0629")
    dE("c_hier") = "{0} recorded under a different {1} than usual"
    dA("c_hier") = "{0} " & U("0645 0633 062C 0644") & " " & U("062A 062D 062A") & " {1} " & U("0645 062E 062A 0644 0641") & " " & U("0639 0646") & " " & U("0627 0644 0645 0639 062A 0627 062F")
    dE("c_hier_none") = "Hierarchy between dimensions"
    dA("c_hier_none") = U("062A 0633 0644 0633 0644") & " " & U("0627 0644 0623 0628 0639 0627 062F")
    dE("c_neg") = "Negative {0}"
    dA("c_neg") = U("0642 064A 0645") & " " & U("0633 0627 0644 0628 0629") & " " & U("0641 064A") & " {0}"
    dE("c_out") = "Unusual values of {0} (above Q3 + 3 x IQR)"
    dA("c_out") = U("0642 064A 0645") & " " & U("063A 064A 0631") & " " & U("0645 0639 062A 0627 062F 0629") & " " & U("0641 064A") & " {0} (" & U("0623 0639 0644 0649") & " " & U("0645 0646") & " " & U("0627 0644 0631 0628 064A 0639") & " " & U("0627 0644 062B 0627 0644 062B") & " + 3 " & U("0623 0636 0639 0627 0641") & " " & U("0627 0644 0645 062F 0649") & " " & U("0627 0644 0631 0628 064A 0639 064A") & ")"
    dE("c_partial") = "Last month only partly covered (data ends {0})"
    dA("c_partial") = U("0622 062E 0631") & " " & U("0634 0647 0631") & " " & U("063A 064A 0631") & " " & U("0645 0643 062A 0645 0644") & " (" & U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("062A 0646 062A 0647 064A") & " {0})"
    dE("c_renamed") = "Headers renamed (blank, duplicate or with quotes)"
    dA("c_renamed") = U("0639 0646 0627 0648 064A 0646") & " " & U("0623 0639 064A 062F 062A") & " " & U("062A 0633 0645 064A 062A 0647 0627") & " (" & U("0641 0627 0631 063A 0629") & " " & U("0623 0648") & " " & U("0645 0643 0631 0631 0629") & ")"
    dE("c_space") = "Text cells with extra spaces or hidden marks"
    dA("c_space") = U("0646 0635 0648 0635") & " " & U("0628 0647 0627") & " " & U("0645 0633 0627 0641 0627 062A") & " " & U("0632 0627 0626 062F 0629") & " " & U("0623 0648") & " " & U("0639 0644 0627 0645 0627 062A") & " " & U("0645 062E 0641 064A 0629")
    dE("c_textdate") = "Dates stored as text"
    dA("c_textdate") = U("062A 0648 0627 0631 064A 062E") & " " & U("0645 062E 0632 0646 0629") & " " & U("0643 0646 0635")
    dE("c_textnum") = "Numbers stored as text (incl. Arabic digits, currencies, %)"
    dA("c_textnum") = U("0623 0631 0642 0627 0645") & " " & U("0645 062E 0632 0646 0629") & " " & U("0643 0646 0635") & " (" & U("0623 0631 0642 0627 0645") & " " & U("0639 0631 0628 064A 0629 060C") & " " & U("0639 0645 0644 0627 062A 060C") & " " & U("0646 0633 0628") & ")"
    dE("change") = "Change"
    dA("change") = U("0627 0644 062A 063A 064A 0631")
    dE("clean_note") = "Cleaned copy built by BuildDashboard - do not edit here; change the source and run BuildDashboard again. Source:"
    dA("clean_note") = U("0646 0633 062E 0629") & " " & U("0645 0646 0638 0641 0629") & " " & U("0623 0646 0634 0623 0647 0627") & " BuildDashboard - " & U("0644 0627") & " " & U("062A 0639 062F 0651 0644") & " " & U("0647 0646 0627 061B") & " " & U("0639 062F 0651 0644") & " " & U("0627 0644 0645 0635 062F 0631") & " " & U("0648 0634 063A 0651 0644") & " BuildDashboard " & U("0645 0631 0629") & " " & U("0623 062E 0631 0649") & ". " & U("0627 0644 0645 0635 062F 0631") & ":"
    dE("cmp_pct") = "{0} {1} vs {2}"
    dA("cmp_pct") = "{0} {1} " & U("0639 0646") & " {2}"
    dE("cmp_pts") = "{0} {1} pts vs {2}"
    dA("cmp_pts") = "{0} {1} " & U("0646 0642 0637 0629") & " " & U("0639 0646") & " {2}"
    dE("col") = "Column"
    dA("col") = U("0639 0645 0648 062F")
    dE("count_of") = "Number of"
    dA("count_of") = U("0639 062F 062F") & " " & U("0642 064A 0645")
    dE("data_from") = "Data from"
    dA("data_from") = U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0645 0646")
    dE("design") = "Design"
    dA("design") = U("0627 0644 062A 0635 0645 064A 0645")
    dE("distinct_note") = "in the current filters"
    dA("distinct_note") = U("0636 0645 0646") & " " & U("0627 0644 0641 0644 0627 062A 0631") & " " & U("0627 0644 062D 0627 0644 064A 0629")
    dE("down") = " down"
    dA("down") = " " & U("0627 0646 062E 0641 0627 0636")
    dE("dq_action") = "Action taken"
    dA("dq_action") = U("0627 0644 0625 062C 0631 0627 0621")
    dE("dq_affected") = "Rows / values"
    dA("dq_affected") = U("0627 0644 0639 062F 062F")
    dE("dq_blank_rows") = "Fully blank rows removed"
    dA("dq_blank_rows") = U("0635 0641 0648 0641") & " " & U("0641 0627 0631 063A 0629") & " " & U("062A 0645") & " " & U("062D 0630 0641 0647 0627")
    dE("dq_blanks") = "Blanks"
    dA("dq_blanks") = U("0641 0627 0631 063A")
    dE("dq_check") = "Check"
    dA("dq_check") = U("0627 0644 0641 062D 0635")
    dE("dq_clean_rows") = "Rows after cleaning"
    dA("dq_clean_rows") = U("0627 0644 0635 0641 0648 0641") & " " & U("0628 0639 062F") & " " & U("0627 0644 062A 0646 0638 064A 0641")
    dE("dq_col") = "Column"
    dA("dq_col") = U("0627 0644 0639 0645 0648 062F")
    dE("dq_distinct") = "Distinct"
    dA("dq_distinct") = U("0642 064A 0645") & " " & U("0645 062E 062A 0644 0641 0629")
    dE("dq_max") = "Max"
    dA("dq_max") = U("0627 0644 0623 0639 0644 0649")
    dE("dq_min") = "Min"
    dA("dq_min") = U("0627 0644 0623 062F 0646 0649")
    dE("dq_n") = "Rows"
    dA("dq_n") = U("0627 0644 0635 0641 0648 0641")
    dE("dq_role") = "Role"
    dA("dq_role") = U("0627 0644 062F 0648 0631")
    dE("dq_rows") = "Row counts"
    dA("dq_rows") = U("0639 062F 062F") & " " & U("0627 0644 0635 0641 0648 0641")
    dE("dq_s1") = "Sample 1"
    dA("dq_s1") = U("0645 062B 0627 0644") & " 1"
    dE("dq_s2") = "Sample 2"
    dA("dq_s2") = U("0645 062B 0627 0644") & " 2"
    dE("dq_s3") = "Sample 3"
    dA("dq_s3") = U("0645 062B 0627 0644") & " 3"
    dE("dq_source") = "Source: sheet '{0}', header row {1}, {2} columns. Text date order: {3}. Activity: {4}."
    dA("dq_source") = U("0627 0644 0645 0635 062F 0631") & ": " & U("0634 064A 062A") & " " & U("00AB") & "{0}" & U("00BB 060C") & " " & U("0635 0641") & " " & U("0627 0644 0639 0646 0627 0648 064A 0646") & " {1}" & U("060C") & " " & U("0639 062F 062F") & " " & U("0627 0644 0623 0639 0645 062F 0629") & " {2}. " & U("062A 0631 062A 064A 0628") & " " & U("0627 0644 062A 0648 0627 0631 064A 062E") & " " & U("0627 0644 0646 0635 064A 0629") & ": {3}. " & U("0627 0644 0646 0634 0627 0637") & ": {4}."
    dE("dq_src_rows") = "Rows in the source (below the header)"
    dA("dq_src_rows") = U("0635 0641 0648 0641") & " " & U("0627 0644 0645 0635 062F 0631") & " (" & U("0623 0633 0641 0644") & " " & U("0627 0644 0639 0646 0627 0648 064A 0646") & ")"
    dE("dq_title") = "Data Quality Report"
    dA("dq_title") = U("062A 0642 0631 064A 0631") & " " & U("062C 0648 062F 0629") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("dq_type") = "Type"
    dA("dq_type") = U("0627 0644 0646 0648 0639")
    dE("dsg_colors") = "Colours"
    dA("dsg_colors") = U("0627 0644 0623 0644 0648 0627 0646")
    dE("dsg_note") = "Click a choice: the dashboard is rebuilt with it in a few seconds and the choice is saved in this file."
    dA("dsg_note") = U("0627 0636 063A 0637") & " " & U("0639 0644 0649") & " " & U("0627 062E 062A 064A 0627 0631") & ": " & U("0627 0644 0644 0648 062D 0629") & " " & U("0647 062A 062A 0628 0646 064A") & " " & U("0645 0646") & " " & U("062C 062F 064A 062F") & " " & U("0628 064A 0647") & " " & U("0641 064A") & " " & U("062B 0648 0627 0646 064A 060C") & " " & U("0648 0627 0644 0627 062E 062A 064A 0627 0631") & " " & U("0628 064A 062A 062D 0641 0638") & " " & U("0641 064A") & " " & U("0627 0644 0645 0644 0641") & "."
    dE("dsg_style") = "Style"
    dA("dsg_style") = U("0627 0644 0634 0643 0644")
    dE("dsg_title") = "Change design"
    dA("dsg_title") = U("062A 063A 064A 064A 0631") & " " & U("0627 0644 062A 0635 0645 064A 0645")
    dE("dsg_wait") = "Applying the new design..."
    dA("dsg_wait") = U("062C 0627 0631 064A") & " " & U("062A 0637 0628 064A 0642") & " " & U("0627 0644 062A 0635 0645 064A 0645") & " " & U("0627 0644 062C 062F 064A 062F") & "..."
    dE("exec_sum") = "Executive Summary"
    dA("exec_sum") = U("0627 0644 0645 0644 062E 0635") & " " & U("0627 0644 062A 0646 0641 064A 0630 064A")
    dE("f_change") = "In {0}, {1} was {2}, {3} versus {4} ({5})."
    dA("f_change") = U("0641 064A") & " {0} " & U("0628 0644 063A") & " {1} {2}" & U("060C") & " " & U("0628 062A 063A 064A 0631") & " {3} " & U("0645 0642 0627 0631 0646 0629") & " " & U("0628 0640") & " {4} ({5})."
    dE("f_dq") = "{0} data issues remain and {1} values were fixed automatically; see the {2} sheet."
    dA("f_dq") = U("062A 0648 062C 062F") & " {0} " & U("0645 0644 0627 062D 0638 0629") & " " & U("0639 0644 0649") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0648 062A 0645") & " " & U("0625 0635 0644 0627 062D") & " {1} " & U("0642 064A 0645 0629") & " " & U("062A 0644 0642 0627 0626 064A 064B 0627 061B") & " " & U("0631 0627 062C 0639") & " " & U("0634 064A 062A") & " {2}."
    dE("f_item") = "The top {0} is {1} ({2}, {3})."
    dA("f_item") = U("0627 0644 0623 0639 0644 0649") & " " & U("0641 064A") & " {0} " & U("0647 0648") & " " & U("00AB") & "{1}" & U("00BB") & " ({2}" & U("060C") & " {3})."
    dE("f_lead") = "{1} leads {0} with {2} of the total."
    dA("f_lead") = U("00AB") & "{1}" & U("00BB") & " " & U("064A 062A 0635 062F 0631") & " {0} " & U("0628 0646 0633 0628 0629") & " {2} " & U("0645 0646") & " " & U("0627 0644 0625 062C 0645 0627 0644 064A") & "."
    dE("f_low") = "{1} is the lowest {0} ({2}, {3} of the total)."
    dA("f_low") = U("00AB") & "{1}" & U("00BB") & " " & U("0647 0648") & " " & U("0627 0644 0623 0642 0644") & " " & U("0641 064A") & " {0} ({2}" & U("060C") & " {3} " & U("0645 0646") & " " & U("0627 0644 0625 062C 0645 0627 0644 064A") & ")."
    dE("f_nochange") = "There is no previous period to compare {0} with."
    dA("f_nochange") = U("0644 0627") & " " & U("062A 0648 062C 062F") & " " & U("0641 062A 0631 0629") & " " & U("0633 0627 0628 0642 0629") & " " & U("0644 0645 0642 0627 0631 0646 0629") & " {0}."
    dE("f_overview") = "{0} reached {1} from {2} {3} between {4} and {5}."
    dA("f_overview") = U("0628 0644 063A") & " {0} {1} " & U("0645 0646") & " {2} {3} " & U("062E 0644 0627 0644") & " " & U("0627 0644 0641 062A 0631 0629") & " " & U("0645 0646") & " {4} " & U("0625 0644 0649") & " {5}."
End Sub

Private Sub LoadTexts3(ByVal dE As Object, ByVal dA As Object)
    dE("f_overview_n") = "{0} reached {1} from {2} {3}."
    dA("f_overview_n") = U("0628 0644 063A") & " {0} {1} " & U("0645 0646") & " {2} {3}."
    dE("filters") = "Filters"
    dA("filters") = U("0627 0644 0641 0644 0627 062A 0631")
    dE("findings") = "Key findings"
    dA("findings") = U("0623 0647 0645") & " " & U("0627 0644 0646 062A 0627 0626 062C")
    dE("footer") = "To refresh after adding data: Data > Refresh All   |   To clear a filter: the " & U("00D7") & " button on top of the slicer   |   Refresh button: re-applies chart formats and alert colours"
    dA("footer") = U("0644 0644 062A 062D 062F 064A 062B") & " " & U("0628 0639 062F") & " " & U("0625 0636 0627 0641 0629") & " " & U("0628 064A 0627 0646 0627 062A") & ": " & U("0628 064A 0627 0646 0627 062A") & " " & U("2190") & " " & U("062A 062D 062F 064A 062B") & " " & U("0627 0644 0643 0644") & "   |   " & U("0644 0645 0633 062D") & " " & U("0641 0644 062A 0631") & ": " & U("0632 0631") & " " & U("00D7") & " " & U("0623 0639 0644 0649") & " " & U("0627 0644 0641 0644 062A 0631") & "   |   " & U("0632 0631") & " " & U("0627 0644 062A 062D 062F 064A 062B") & ": " & U("064A 0639 064A 062F") & " " & U("062A 0646 0633 064A 0642") & " " & U("0627 0644 0631 0633 0648 0645") & " " & U("0648 0623 0644 0648 0627 0646") & " " & U("0627 0644 062A 0646 0628 064A 0647 0627 062A")
    dE("h_band") = "Value band"
    dA("h_band") = U("0634 0631 064A 062D 0629") & " " & U("0627 0644 0642 064A 0645 0629")
    dE("h_day") = "Day"
    dA("h_day") = U("0627 0644 064A 0648 0645")
    dE("h_flag") = "(flag)"
    dA("h_flag") = "(" & U("0645 0624 0634 0631") & ")"
    dE("h_month") = "Month"
    dA("h_month") = U("0627 0644 0634 0647 0631")
    dE("h_monthno") = "Month No"
    dA("h_monthno") = U("0631 0642 0645") & " " & U("0627 0644 0634 0647 0631")
    dE("h_n") = "(count)"
    dA("h_n") = "(" & U("0639 062F 062F") & ")"
    dE("h_qtr") = "Quarter"
    dA("h_qtr") = U("0627 0644 0631 0628 0639")
    dE("h_records") = "Records"
    dA("h_records") = U("0639 062F 062F") & " " & U("0627 0644 0633 062C 0644 0627 062A")
    dE("h_sub") = "Sub period"
    dA("h_sub") = U("0627 0644 0641 062A 0631 0629") & " " & U("0627 0644 0641 0631 0639 064A 0629")
    dE("h_year") = "Year"
    dA("h_year") = U("0627 0644 0633 0646 0629")
    dE("h_ym") = "Year-Month"
    dA("h_ym") = U("0627 0644 0633 0646 0629") & "-" & U("0627 0644 0634 0647 0631")
    dE("h_yq") = "Year-Quarter"
    dA("h_yq") = U("0627 0644 0633 0646 0629") & "-" & U("0627 0644 0631 0628 0639")
    dE("highest") = "Highest"
    dA("highest") = U("0627 0644 0623 0639 0644 0649")
    dE("indicator") = "Indicator"
    dA("indicator") = U("0627 0644 0645 0624 0634 0631")
    dE("ins_avg") = "{0}: {1}"
    dA("ins_avg") = "{0}: {1}"
    dE("ins_bad") = "{0}: {1}"
    dA("ins_bad") = "{0}: {1}"
    dE("ins_best") = "Best period: {0} ({1})"
    dA("ins_best") = U("0623 0641 0636 0644") & " " & U("0641 062A 0631 0629") & ": {0} ({1})"
    dE("ins_conc") = "Top {3} {0} make {1} of {2}"
    dA("ins_conc") = U("0623 0639 0644 0649") & " {3} " & U("0641 064A") & " {0} " & U("062A 0645 062B 0644") & " {1} " & U("0645 0646") & " {2}"
    dE("ins_conc_few") = "Too few items to measure concentration"
    dA("ins_conc_few") = U("0639 062F 062F") & " " & U("0627 0644 0639 0646 0627 0635 0631") & " " & U("0642 0644 064A 0644") & " " & U("0644 0642 064A 0627 0633") & " " & U("0627 0644 062A 0631 0643 0651 0632")
    dE("ins_item") = "Top {0}: {1} - {2} ({3} of total)"
    dA("ins_item") = U("0627 0644 0623 0639 0644 0649") & " " & U("0641 064A") & " {0}: {1} " & U("0628 0642 064A 0645 0629") & " {2} ({3} " & U("0645 0646") & " " & U("0627 0644 0625 062C 0645 0627 0644 064A") & ")"
    dE("ins_lead") = "Top {0}: {1} - {2} of {3}"
    dA("ins_lead") = U("0627 0644 0623 0639 0644 0649") & " " & U("0641 064A") & " {0}: {1} " & U("0628 0646 0633 0628 0629") & " {2} " & U("0645 0646") & " {3}"
    dE("ins_low") = "Lowest {0}: {1} - {2} ({3})"
    dA("ins_low") = U("0627 0644 0623 0642 0644") & " " & U("0641 064A") & " {0}: {1} " & U("0628 0642 064A 0645 0629") & " {2} ({3})"
    dE("ins_rows") = "{0} {1} in the current filters"
    dA("ins_rows") = "{0} {1} " & U("0636 0645 0646") & " " & U("0627 0644 0641 0644 0627 062A 0631") & " " & U("0627 0644 062D 0627 0644 064A 0629")
    dE("ins_trend") = "Latest {0}: {1}, {2} {3} than {4}"
    dA("ins_trend") = U("0622 062E 0631") & " " & U("0641 062A 0631 0629") & " {0}: {1}" & U("060C") & " {3} " & U("0628 0646 0633 0628 0629") & " {2} " & U("0639 0646") & " {4}"
    dE("ins_trend_few") = "Select two or more periods to see the trend"
    dA("ins_trend_few") = U("0627 062E 062A 0631") & " " & U("0641 062A 0631 062A 064A 0646") & " " & U("0623 0648") & " " & U("0623 0643 062B 0631") & " " & U("0644 0639 0631 0636") & " " & U("0627 0644 0627 062A 062C 0627 0647")
    dE("insights") = "Key Insights"
    dA("insights") = U("0623 0647 0645") & " " & U("0627 0644 0645 0644 0627 062D 0638 0627 062A")
    dE("k_unit") = "('000)"
    dA("k_unit") = "(" & U("0628 0627 0644 0623 0644 0641") & ")"
    dE("key_figures") = "Key figures"
    dA("key_figures") = U("0627 0644 0645 0624 0634 0631 0627 062A") & " " & U("0627 0644 0631 0626 064A 0633 064A 0629")
    dE("lbl_month") = "Month"
    dA("lbl_month") = U("0627 0644 0634 0647 0631")
    dE("lbl_qtr") = "Quarter"
    dA("lbl_qtr") = U("0627 0644 0631 0628 0639")
    dE("lbl_year") = "Year"
    dA("lbl_year") = U("0627 0644 0633 0646 0629")
    dE("lead_share") = "Leader share -"
    dA("lead_share") = U("062D 0635 0629") & " " & U("0627 0644 0623 0639 0644 0649") & " -"
    dE("leader_is") = "Leader: {0}"
    dA("leader_is") = U("0627 0644 0623 0639 0644 0649") & ": {0}"
    dE("less") = "less"
    dA("less") = U("0623 0642 0644")
    dE("lowest") = "Lowest"
    dA("lowest") = U("0627 0644 0623 0642 0644")
    dA("m1") = U("064A 0646 0627 064A 0631")
    dA("m10") = U("0623 0643 062A 0648 0628 0631")
    dA("m11") = U("0646 0648 0641 0645 0628 0631")
    dA("m12") = U("062F 064A 0633 0645 0628 0631")
    dA("m2") = U("0641 0628 0631 0627 064A 0631")
    dA("m3") = U("0645 0627 0631 0633")
    dA("m4") = U("0623 0628 0631 064A 0644")
    dA("m5") = U("0645 0627 064A 0648")
    dA("m6") = U("064A 0648 0646 064A 0648")
    dA("m7") = U("064A 0648 0644 064A 0648")
    dA("m8") = U("0623 063A 0633 0637 0633")
    dA("m9") = U("0633 0628 062A 0645 0628 0631")
    dE("margin") = "Margin %"
    dA("margin") = U("0647 0627 0645 0634") & " " & U("0627 0644 0631 0628 062D")
    dE("more") = "more"
    dA("more") = U("0623 0639 0644 0649")
    dE("n_sel") = "{0} selected"
    dA("n_sel") = "{0} " & U("0645 062E 062A 0627 0631 0629")
    dE("nav_dash") = "Dashboard"
    dA("nav_dash") = U("0627 0644 0644 0648 062D 0629")
    dE("nav_data") = "Data"
    dA("nav_data") = U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("nav_dq") = "Data Quality"
    dA("nav_dq") = U("062C 0648 062F 0629") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("nav_sum") = "Summary"
    dA("nav_sum") = U("0627 0644 0645 0644 062E 0635")
    dE("no_data") = "No data for the current filters"
    dA("no_data") = U("0644 0627") & " " & U("062A 0648 062C 062F") & " " & U("0628 064A 0627 0646 0627 062A") & " " & U("0644 0644 0641 0644 0627 062A 0631") & " " & U("0627 0644 062D 0627 0644 064A 0629")
    dE("no_data_for") = "No data for {0}"
    dA("no_data_for") = U("0644 0627") & " " & U("062A 0648 062C 062F") & " " & U("0628 064A 0627 0646 0627 062A") & " " & U("0644 0640") & " {0}"
End Sub

Private Sub LoadTexts4(ByVal dE As Object, ByVal dA As Object)
    dE("no_prev") = "No period before {0}"
    dA("no_prev") = U("0644 0627") & " " & U("062A 0648 062C 062F") & " " & U("0641 062A 0631 0629") & " " & U("0642 0628 0644") & " {0}"
    dE("noun_education") = "Students"
    dA("noun_education") = U("0639 062F 062F") & " " & U("0627 0644 0637 0644 0627 0628")
    dE("noun_finance") = "Transactions"
    dA("noun_finance") = U("0639 062F 062F") & " " & U("0627 0644 0639 0645 0644 064A 0627 062A")
    dE("noun_general") = "Records"
    dA("noun_general") = U("0639 062F 062F") & " " & U("0627 0644 0633 062C 0644 0627 062A")
    dE("noun_healthcare") = "Visits"
    dA("noun_healthcare") = U("0639 062F 062F") & " " & U("0627 0644 0632 064A 0627 0631 0627 062A")
    dE("noun_hr") = "Employees"
    dA("noun_hr") = U("0639 062F 062F") & " " & U("0627 0644 0645 0648 0638 0641 064A 0646")
    dE("noun_inventory") = "Stock records"
    dA("noun_inventory") = U("0633 062C 0644 0627 062A") & " " & U("0627 0644 0645 062E 0632 0648 0646")
    dE("noun_logistics") = "Shipments"
    dA("noun_logistics") = U("0639 062F 062F") & " " & U("0627 0644 0634 062D 0646 0627 062A")
    dE("noun_marketing") = "Records"
    dA("noun_marketing") = U("0639 062F 062F") & " " & U("0627 0644 0633 062C 0644 0627 062A")
    dE("noun_production") = "Records"
    dA("noun_production") = U("0639 062F 062F") & " " & U("0627 0644 0633 062C 0644 0627 062A")
    dE("noun_projects") = "Tasks"
    dA("noun_projects") = U("0639 062F 062F") & " " & U("0627 0644 0645 0647 0627 0645")
    dE("noun_realestate") = "Units"
    dA("noun_realestate") = U("0639 062F 062F") & " " & U("0627 0644 0648 062D 062F 0627 062A")
    dE("noun_sales") = "Transactions"
    dA("noun_sales") = U("0639 062F 062F") & " " & U("0627 0644 0639 0645 0644 064A 0627 062A")
    dE("noun_service") = "Tickets"
    dA("noun_service") = U("0639 062F 062F") & " " & U("0627 0644 0628 0644 0627 063A 0627 062A")
    dE("nouns_education") = "records"
    dA("nouns_education") = U("0633 062C 0644")
    dE("nouns_finance") = "transactions"
    dA("nouns_finance") = U("0639 0645 0644 064A 0629")
    dE("nouns_general") = "records"
    dA("nouns_general") = U("0633 062C 0644")
    dE("nouns_healthcare") = "visits"
    dA("nouns_healthcare") = U("0632 064A 0627 0631 0629")
    dE("nouns_hr") = "employees"
    dA("nouns_hr") = U("0645 0648 0638 0641")
    dE("nouns_inventory") = "records"
    dA("nouns_inventory") = U("0633 062C 0644")
    dE("nouns_logistics") = "shipments"
    dA("nouns_logistics") = U("0634 062D 0646 0629")
    dE("nouns_marketing") = "records"
    dA("nouns_marketing") = U("0633 062C 0644")
    dE("nouns_production") = "records"
    dA("nouns_production") = U("0633 062C 0644")
    dE("nouns_projects") = "tasks"
    dA("nouns_projects") = U("0645 0647 0645 0629")
    dE("nouns_realestate") = "units"
    dA("nouns_realestate") = U("0648 062D 062F 0629")
    dE("nouns_sales") = "transactions"
    dA("nouns_sales") = U("0639 0645 0644 064A 0629")
    dE("nouns_service") = "tickets"
    dA("nouns_service") = U("0628 0644 0627 063A")
    dE("of_all") = "{0} of all data"
    dA("of_all") = "{0} " & U("0645 0646") & " " & U("0625 062C 0645 0627 0644 064A") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("pal_activity") = "Activity"
    dA("pal_activity") = U("0644 0648 0646") & " " & U("0627 0644 0646 0634 0627 0637")
    dE("pal_graphite") = "Graphite & Indigo"
    dA("pal_graphite") = "Graphite & Indigo"
    dE("pal_navy") = "Navy & Gold"
    dA("pal_navy") = "Navy & Gold"
    dE("pal_slate") = "Slate & Teal"
    dA("pal_slate") = "Slate & Teal"
    dE("partial") = "(partial period)"
    dA("partial") = "(" & U("0641 062A 0631 0629") & " " & U("063A 064A 0631") & " " & U("0645 0643 062A 0645 0644 0629") & ")"
    dE("pct_of") = "% of"
    dA("pct_of") = U("0645 0646")
    dE("pivot_note") = "Pivot tables used by the dashboard (source of every number). Built by BuildDashboard - do not move or edit."
    dA("pivot_note") = U("0627 0644 062C 062F 0627 0648 0644") & " " & U("0627 0644 0645 062D 0648 0631 064A 0629") & " " & U("0627 0644 062A 064A") & " " & U("062A 0639 062A 0645 062F") & " " & U("0639 0644 064A 0647 0627") & " " & U("0627 0644 0644 0648 062D 0629") & " (" & U("0645 0635 062F 0631") & " " & U("0643 0644") & " " & U("0631 0642 0645") & "). " & U("0623 0646 0634 0623 0647 0627") & " BuildDashboard - " & U("0644 0627") & " " & U("062A 0646 0642 0644 0647 0627") & " " & U("0648 0644 0627") & " " & U("062A 0639 062F 0651 0644 0647 0627") & "."
    dE("pts") = "pts"
    dA("pts") = U("0646 0642 0637 0629")
    dE("pv_all") = "All data (not filtered)"
    dA("pv_all") = U("0643 0644") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & " (" & U("0628 062F 0648 0646") & " " & U("0641 0644 0627 062A 0631") & ")"
    dE("pv_cmp") = "Comparison - sub-periods x periods"
    dA("pv_cmp") = U("0627 0644 0645 0642 0627 0631 0646 0629") & " - " & U("0627 0644 0641 062A 0631 0627 062A") & " " & U("0627 0644 0641 0631 0639 064A 0629") & " " & U("00D7") & " " & U("0627 0644 0641 062A 0631 0627 062A")
    dE("pv_ins") = "Insight"
    dA("pv_ins") = U("0645 0644 0627 062D 0638 0629")
    dE("pv_kpi") = "KPI totals"
    dA("pv_kpi") = U("0625 062C 0645 0627 0644 064A 0627 062A") & " " & U("0627 0644 0645 0624 0634 0631 0627 062A")
    dE("pv_per") = "Selected period"
    dA("pv_per") = U("0627 0644 0641 062A 0631 0629") & " " & U("0627 0644 0645 062E 062A 0627 0631 0629")
    dE("r_bad") = "Reduce {0}: compare it by {1} and act where it is highest."
    dA("r_bad") = U("062E 0641 0651 0636") & " {0}: " & U("0642 0627 0631 0646 0647") & " " & U("062D 0633 0628") & " {1} " & U("0648 0627 0628 062F 0623") & " " & U("0628 0627 0644 0623 0639 0644 0649") & "."
    dE("r_conc") = "'{0}' alone makes {1} of the total: reduce the dependence on one {2}."
    dA("r_conc") = U("00AB") & "{0}" & U("00BB") & " " & U("0648 062D 062F 0647") & " " & U("064A 0645 062B 0644") & " {1} " & U("0645 0646") & " " & U("0627 0644 0625 062C 0645 0627 0644 064A") & ": " & U("0642 0644 0651 0644") & " " & U("0627 0644 0627 0639 062A 0645 0627 062F") & " " & U("0639 0644 0649") & " " & U("0639 0646 0635 0631") & " " & U("0648 0627 062D 062F") & " " & U("0641 064A") & " {2}."
    dE("r_decline") = "{0} fell {1} versus {2}: start the review with {3} '{4}', the weakest item."
    dA("r_decline") = U("0627 0646 062E 0641 0636") & " {0} " & U("0628 0646 0633 0628 0629") & " {1} " & U("0639 0646") & " {2}: " & U("0627 0628 062F 0623") & " " & U("0627 0644 0645 0631 0627 062C 0639 0629") & " " & U("0628 0640") & " {3} " & U("00AB") & "{4}" & U("00BB") & " " & U("0627 0644 0623 0636 0639 0641") & " " & U("0623 062F 0627 0621 064B") & "."
    dE("r_dq") = "Fix the {0} data issues listed in the Data Quality sheet before using the numbers for decisions."
    dA("r_dq") = U("0623 0635 0644 062D") & " {0} " & U("0645 0644 0627 062D 0638 0629") & " " & U("0641 064A") & " " & U("0634 064A 062A") & " " & U("062C 0648 062F 0629") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0642 0628 0644") & " " & U("0627 0644 0627 0639 062A 0645 0627 062F") & " " & U("0639 0644 0649") & " " & U("0627 0644 0623 0631 0642 0627 0645") & " " & U("0641 064A") & " " & U("0627 0644 0642 0631 0627 0631 0627 062A") & "."
    dE("r_dq_ok") = "The data passed the quality checks: refresh the dashboard after every update."
    dA("r_dq_ok") = U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0627 062C 062A 0627 0632 062A") & " " & U("0641 062D 0648 0635") & " " & U("0627 0644 062C 0648 062F 0629") & ": " & U("062D 062F 0651 062B") & " " & U("0627 0644 0644 0648 062D 0629") & " " & U("0628 0639 062F") & " " & U("0643 0644") & " " & U("0625 0636 0627 0641 0629") & "."
    dE("r_growth") = "{0} grew {1}: protect the lead of '{2}' and copy what works there to the other {3} items."
    dA("r_growth") = U("0627 0631 062A 0641 0639") & " {0} " & U("0628 0646 0633 0628 0629") & " {1}: " & U("062D 0627 0641 0638") & " " & U("0639 0644 0649") & " " & U("062A 0641 0648 0642") & " " & U("00AB") & "{2}" & U("00BB") & " " & U("0648 0627 0646 0642 0644") & " " & U("0645 0627") & " " & U("064A 0646 062C 062D") & " " & U("0641 064A 0647") & " " & U("0625 0644 0649") & " " & U("0628 0627 0642 064A") & " {3}."
    dE("r_low") = "Review '{1}', the weakest {0}, against the leader '{2}'."
    dA("r_low") = U("0631 0627 062C 0639") & " " & U("00AB") & "{1}" & U("00BB") & " " & U("0627 0644 0623 0636 0639 0641") & " " & U("0641 064A") & " {0} " & U("0645 0642 0627 0631 0646 0629") & " " & U("0628 0627 0644 0623 0639 0644 0649") & " " & U("00AB") & "{2}" & U("00BB") & "."
    dE("rank_one") = "{0} ranking ({1})"
    dA("rank_one") = U("062A 0631 062A 064A 0628") & " {0} ({1})"
    dE("rank_title") = "Top / Bottom 5 {0} ({1})"
    dA("rank_title") = U("0623 0639 0644 0649") & " " & U("0648 0623 0642 0644") & " 5 - {0} ({1})"
    dE("rate") = "Rate of"
    dA("rate") = U("0646 0633 0628 0629")
    dE("record1") = "record"
    dA("record1") = U("0639 0645 0644 064A 0629")
    dE("recs") = "Recommendations"
    dA("recs") = U("0627 0644 062A 0648 0635 064A 0627 062A")
    dE("refresh") = "Refresh"
    dA("refresh") = U("062A 062D 062F 064A 062B")
    dE("reset") = "Reset filters"
    dA("reset") = U("0645 0633 062D") & " " & U("0627 0644 0641 0644 0627 062A 0631")
    dE("ro_avg") = "Average measure"
    dA("ro_avg") = U("0645 0642 064A 0627 0633") & " " & U("0645 062A 0648 0633 0637")
    dE("ro_bad") = "Negative measure"
    dA("ro_bad") = U("0645 0642 064A 0627 0633") & " " & U("0633 0644 0628 064A")
    dE("ro_cat") = "Category"
    dA("ro_cat") = U("062A 0635 0646 064A 0641")
    dE("ro_date") = "Main date"
    dA("ro_date") = U("0627 0644 062A 0627 0631 064A 062E") & " " & U("0627 0644 0631 0626 064A 0633 064A")
    dE("ro_dim1") = "Main dimension"
    dA("ro_dim1") = U("0627 0644 0628 064F 0639 062F") & " " & U("0627 0644 0631 0626 064A 0633 064A")
End Sub

Private Sub LoadTexts5(ByVal dE As Object, ByVal dA As Object)
    dE("ro_dim2") = "Second dimension"
    dA("ro_dim2") = U("0628 064F 0639 062F") & " " & U("062B 0627 0646 064D")
    dE("ro_dimd") = "Share dimension"
    dA("ro_dimd") = U("0628 064F 0639 062F") & " " & U("0627 0644 062A 0648 0632 064A 0639")
    dE("ro_empty") = "Empty"
    dA("ro_empty") = U("0641 0627 0631 063A")
    dE("ro_helper") = "Added column"
    dA("ro_helper") = U("0639 0645 0648 062F") & " " & U("0645 0636 0627 0641")
    dE("ro_id") = "ID"
    dA("ro_id") = U("0645 0639 0631 0651 0641")
    dE("ro_item") = "Items (top / bottom)"
    dA("ro_item") = U("0627 0644 0639 0646 0627 0635 0631") & " (" & U("0627 0644 0623 0639 0644 0649") & " " & U("0648 0627 0644 0623 0642 0644") & ")"
    dE("ro_m2") = "Second measure"
    dA("ro_m2") = U("0645 0642 064A 0627 0633") & " " & U("062B 0627 0646 064D")
    dE("ro_m3") = "Third measure"
    dA("ro_m3") = U("0645 0642 064A 0627 0633") & " " & U("062B 0627 0644 062B")
    dE("ro_main") = "Main measure"
    dA("ro_main") = U("0627 0644 0645 0642 064A 0627 0633") & " " & U("0627 0644 0631 0626 064A 0633 064A")
    dE("ro_num") = "Number"
    dA("ro_num") = U("0631 0642 0645")
    dE("ro_period") = "Period"
    dA("ro_period") = U("0641 062A 0631 0629")
    dE("ro_text") = "Text"
    dA("ro_text") = U("0646 0635")
    dE("rows_word") = "rows"
    dA("rows_word") = U("0633 062C 0644")
    dE("same_subs") = "Same sub-periods only (the latest period is not complete)"
    dA("same_subs") = U("0646 0641 0633") & " " & U("0627 0644 0641 062A 0631 0627 062A") & " " & U("0627 0644 0641 0631 0639 064A 0629") & " " & U("0641 0642 0637") & " (" & U("0622 062E 0631") & " " & U("0641 062A 0631 0629") & " " & U("063A 064A 0631") & " " & U("0645 0643 062A 0645 0644 0629") & ")"
    dE("sel_one") = "Select one period to compare"
    dA("sel_one") = U("0627 062E 062A 0631") & " " & U("0641 062A 0631 0629") & " " & U("0648 0627 062D 062F 0629") & " " & U("0644 0644 0645 0642 0627 0631 0646 0629")
    dE("sh_clean") = "Clean Data"
    dA("sh_clean") = U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0627 0644 0646 0638 064A 0641 0629")
    dE("sh_dash") = "Dashboard"
    dA("sh_dash") = U("0644 0648 062D 0629") & " " & U("0627 0644 0645 0624 0634 0631 0627 062A")
    dE("sh_dq") = "Data Quality"
    dA("sh_dq") = U("062C 0648 062F 0629") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A")
    dE("sh_pivot") = "Pivot Tables"
    dA("sh_pivot") = U("0627 0644 062C 062F 0627 0648 0644") & " " & U("0627 0644 0645 062D 0648 0631 064A 0629")
    dE("sh_sum") = "Summary"
    dA("sh_sum") = U("0627 0644 0645 0644 062E 0635") & " " & U("0627 0644 062A 0646 0641 064A 0630 064A")
    dE("share") = "Share"
    dA("share") = U("0627 0644 062D 0635 0629")
    dE("showing") = "Showing:"
    dA("showing") = U("0627 0644 0645 0639 0631 0648 0636") & ":"
    dE("st_crit") = "Critical"
    dA("st_crit") = U("062D 0631 062C")
    dE("st_dark") = "Dark"
    dA("st_dark") = U("063A 0627 0645 0642")
    dE("st_gradient") = "Gradient"
    dA("st_gradient") = U("0645 062A 062F 0631 0651 062C")
    dE("st_light") = "Light"
    dA("st_light") = U("0641 0627 062A 062D")
    dE("st_ok") = "OK"
    dA("st_ok") = U("062C 064A 062F")
    dE("st_soft") = "Soft"
    dA("st_soft") = U("0628 0627 0647 062A")
    dE("st_warn") = "Warning"
    dA("st_warn") = U("062A 0646 0628 064A 0647")
    dE("title_a") = "{0} by {1}"
    dA("title_a") = "{0} " & U("062D 0633 0628") & " {1}"
    dE("title_bt") = "{0} over time"
    dA("title_bt") = "{0} " & U("0639 0628 0631") & " " & U("0627 0644 0641 062A 0631 0627 062A")
    dE("title_d") = "Share of {0} by {1}"
    dA("title_d") = U("062A 0648 0632 064A 0639") & " {0} " & U("062D 0633 0628") & " {1}"
    dE("title_e") = "Top {0} by {1}"
    dA("title_e") = U("062A 0631 062A 064A 0628") & " {0} " & U("062D 0633 0628") & " {1}"
    dE("title_education") = "Student Performance Analysis"
    dA("title_education") = U("062A 062D 0644 064A 0644") & " " & U("0623 062F 0627 0621") & " " & U("0627 0644 0637 0644 0627 0628") & " " & U("0648 0627 0644 0646 062A 0627 0626 062C")
    dE("title_finance") = "Financial Performance Analysis"
    dA("title_finance") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0623 062F 0627 0621") & " " & U("0627 0644 0645 0627 0644 064A") & " " & U("0648 0627 0644 0645 0635 0631 0648 0641 0627 062A")
    dE("title_general") = "Data Performance Analysis"
    dA("title_general") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0628 064A 0627 0646 0627 062A") & " " & U("0648 0645 0624 0634 0631 0627 062A") & " " & U("0627 0644 0623 062F 0627 0621")
    dE("title_healthcare") = "Healthcare Services Analysis"
    dA("title_healthcare") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 062E 062F 0645 0627 062A") & " " & U("0627 0644 0635 062D 064A 0629") & " " & U("0648 0627 0644 0645 0631 0636 0649")
    dE("title_hr") = "HR & Workforce Analysis"
    dA("title_hr") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0645 0648 0627 0631 062F") & " " & U("0627 0644 0628 0634 0631 064A 0629") & " " & U("0648 0627 0644 0642 0648 0649") & " " & U("0627 0644 0639 0627 0645 0644 0629")
    dE("title_inventory") = "Inventory & Stock Analysis"
    dA("title_inventory") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0645 062E 0632 0648 0646") & " " & U("0648 062D 0631 0643 0629") & " " & U("0627 0644 0623 0635 0646 0627 0641")
    dE("title_logistics") = "Logistics & Shipments Analysis"
    dA("title_logistics") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0634 062D 0646 0627 062A") & " " & U("0648 0627 0644 062A 0648 0635 064A 0644")
    dE("title_marketing") = "Marketing Campaigns Analysis"
    dA("title_marketing") = U("062A 062D 0644 064A 0644") & " " & U("0623 062F 0627 0621") & " " & U("0627 0644 062D 0645 0644 0627 062A") & " " & U("0627 0644 062A 0633 0648 064A 0642 064A 0629")
    dE("title_production") = "Production & Quality Analysis"
    dA("title_production") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0625 0646 062A 0627 062C") & " " & U("0648 0627 0644 062C 0648 062F 0629")
    dE("title_projects") = "Projects & Tasks Analysis"
    dA("title_projects") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0645 0634 0631 0648 0639 0627 062A") & " " & U("0648 0627 0644 0645 0647 0627 0645")
    dE("title_q") = "{0} by quarter"
    dA("title_q") = "{0} " & U("062D 0633 0628") & " " & U("0627 0644 0631 0628 0639")
    dE("title_realestate") = "Real Estate Portfolio Analysis"
    dA("title_realestate") = U("062A 062D 0644 064A 0644") & " " & U("0627 0644 0645 062D 0641 0638 0629") & " " & U("0627 0644 0639 0642 0627 0631 064A 0629") & " " & U("0648 0627 0644 0625 064A 062C 0627 0631 0627 062A")
    dE("title_sales") = "Sales Performance Analysis"
    dA("title_sales") = U("062A 062D 0644 064A 0644") & " " & U("0623 062F 0627 0621") & " " & U("0627 0644 0645 0628 064A 0639 0627 062A") & " " & U("0648 0627 0644 0631 0628 062D 064A 0629")
    dE("title_service") = "Customer Service Analysis"
    dA("title_service") = U("062A 062D 0644 064A 0644") & " " & U("062E 062F 0645 0629") & " " & U("0627 0644 0639 0645 0644 0627 0621") & " " & U("0648 0627 0644 0628 0644 0627 063A 0627 062A")
    dE("to") = "to"
    dA("to") = U("0625 0644 0649")
    dE("top5") = "Top 5"
    dA("top5") = U("0623 0639 0644 0649") & " 5"
    dE("total") = "Total"
    dA("total") = U("0625 062C 0645 0627 0644 064A")
    dE("ty_date") = "Date"
    dA("ty_date") = U("062A 0627 0631 064A 062E")
    dE("ty_empty") = "Empty"
    dA("ty_empty") = U("0641 0627 0631 063A")
    dE("ty_mixed") = "Mixed"
    dA("ty_mixed") = U("0645 062E 062A 0644 0637")
    dE("ty_num") = "Number"
    dA("ty_num") = U("0631 0642 0645")
    dE("ty_text") = "Text"
    dA("ty_text") = U("0646 0635")
    dE("u_b") = " B"
    dA("u_b") = " " & U("0645 0644 064A 0627 0631")
    dE("u_m") = " M"
    dA("u_m") = " " & U("0645 0644 064A 0648 0646")
    dE("up") = " up"
    dA("up") = " " & U("0627 0631 062A 0641 0627 0639")
End Sub

Private Sub LoadTexts6(ByVal dE As Object, ByVal dA As Object)
    ' texts of the Flagship design
    dE("fl_headline") = "Headline"
    dA("fl_headline") = U("0627 0644 062E 0644 0627 0635 0629")
    dE("fl_story2") = "{0} and {1} carried {2} of {3}."
    dA("fl_story2") = "{0} " & U("0648") & "{1} " & U("062D 0642 0642 0648 0627") & " " & "{2} " & U("0645 0646") & " " & "{3}."
    dE("fl_peak") = "{0} was the peak at {1}, {2} above the average."
    dA("fl_peak") = U("0648 0643 0627 0646") & " " & "{0} " & U("0627 0644 0623 0639 0644 0649 0020 0628 0642 064A 0645 0629") & " " & "{1}" & U("060C 0020 0623 0639 0644 0649 0020 0645 0646 0020 0627 0644 0645 062A 0648 0633 0637 0020 0628 0646 0633 0628 0629") & " " & "{2}."
    dE("fl_low") = "Low"
    dA("fl_low") = U("0623 0642 0644")
    dE("fl_high") = "High"
    dA("fl_high") = U("0623 0639 0644 0649")
    dE("fl_heat") = "{0} by {1}"
    dA("fl_heat") = "{0} " & U("062D 0633 0628") & " " & "{1}"
    dE("fl_flag") = "Flagship design"
    dA("fl_flag") = U("0627 0644 062A 0635 0645 064A 0645 0020 0627 0644 0631 0627 0626 062F")
    dE("fl_night") = "Night"
    dA("fl_night") = U("0644 064A 0644 064A")
    dE("fl_day") = "Day"
    dA("fl_day") = U("0646 0647 0627 0631 064A")
    dE("fl_classic") = "Classic styles"
    dA("fl_classic") = U("0627 0644 0623 0646 0645 0627 0637 0020 0627 0644 0643 0644 0627 0633 064A 0643 064A 0629")
    dE("fl_cur") = "Selected"
    dA("fl_cur") = U("0627 0644 0645 062D 062F 062F")
    dE("fl_prev") = "Previous"
    dA("fl_prev") = U("0627 0644 0633 0627 0628 0642")
    dE("fl_share") = "of total"
    dA("fl_blank") = "(" & U("0641 0627 0631 063A") & ")"
    dE("fl_blank") = "(blank)"
    dE("fl_lang") = "Language"
    dE("brand_a") = "Universal"
    dA("brand_a") = U("0627 0644 0644 0648 062D 0629 0020 0627 0644 0634 0627 0645 0644 0629")
    dE("brand_b") = "Dashboard"
    dA("brand_b") = U("0644 062A 062D 0644 064A 0644 0020 0627 0644 0628 064A 0627 0646 0627 062A")
    dE("sub_top10") = "Top 10"
    dA("sub_top10") = U("0623 0639 0644 0649 0020 0031 0030")
    dE("sub_top8") = "Top 8"
    dA("sub_top8") = U("0623 0639 0644 0649 0020 0038")
    dE("sub_trend") = "Average, peak and latest value marked"
    dA("sub_trend") = U("0645 0639 0020 0627 0644 0645 062A 0648 0633 0637 0020 0648 0627 0644 0630 0631 0648 0629 0020 0648 0622 062E 0631 0020 0642 064A 0645 0629")
    dE("sub_avg") = "Dashed line: the average"
    dA("sub_avg") = U("0627 0644 062E 0637 0020 0627 0644 0645 062A 0642 0637 0639 003A 0020 0627 0644 0645 062A 0648 0633 0637")
    dE("sub_share") = "Share of the total"
    dA("sub_share") = U("0627 0644 062D 0635 0629 0020 0645 0646 0020 0627 0644 0625 062C 0645 0627 0644 064A")
    dE("sub_period") = "By period"
    dA("sub_period") = U("062D 0633 0628 0020 0627 0644 0641 062A 0631 0629")
    dE("sub_heat") = "Darker means higher"
    dA("sub_heat") = U("0627 0644 0623 063A 0645 0642 0020 0647 0648 0020 0627 0644 0623 0639 0644 0649")
    dE("sub_rank") = "Leaders and their share"
    dA("sub_rank") = U("0627 0644 0623 0648 0627 0626 0644 0020 0648 062D 0635 0635 0647 0645")
    dE("sub_alerts") = "Automatic checks"
    dA("sub_alerts") = U("0641 062D 0648 0635 0627 062A 0020 062A 0644 0642 0627 0626 064A 0629")
    dE("g_target") = "of target"
    dA("g_target") = U("0645 0646 0020 0627 0644 0645 0633 062A 0647 062F 0641")
    dE("g_vs") = "of"
    dA("g_vs") = U("0645 0646")
    dE("present") = "Present"
    dA("present") = U("0627 0639 0631 0636")
    dE("tm_tip") = "Play month by month (Esc stops)"
    dA("tm_tip") = U("062A 0634 063A 064A 0644 0020 0634 0647 0631 0020 0628 0634 0647 0631 0020 0028 0045 0073 0063 0020 0644 0644 0625 064A 0642 0627 0641 0029")
    dE("tour_kpi") = "The six key figures of the period, each against the period before."
    dA("tour_kpi") = U("0627 0644 0645 0624 0634 0631 0627 062A 0020 0627 0644 0633 062A 0629 0020 0627 0644 0631 0626 064A 0633 064A 0629 0020 0644 0644 0641 062A 0631 0629 060C 0020 0643 0644 0020 0648 0627 062D 062F 0020 0645 0642 0627 0631 0646 0629 0020 0628 0627 0644 0641 062A 0631 0629 0020 0627 0644 0633 0627 0628 0642 0629 002E")
    dE("tour_end") = "Esc stops the tour"
    dA("tour_end") = U("0045 0073 0063 0020 0644 0625 064A 0642 0627 0641 0020 0627 0644 0639 0631 0636")
    dE("play") = "Animate"
    dA("play") = U("062A 062D 0631 064A 0643 0020 0627 0644 0631 0633 0648 0645")
    dE("fl_charts") = "Chart look"
    dA("fl_charts") = U("0634 0643 0644 0020 0627 0644 0631 0633 0648 0645 0020 0627 0644 0628 064A 0627 0646 064A 0629")
    dE("ch_3d") = "3D depth"
    dA("ch_3d") = U("0645 062C 0633 0645 0020 062B 0644 0627 062B 064A 0020 0627 0644 0623 0628 0639 0627 062F")
    dE("ch_flat") = "Flat"
    dA("ch_flat") = U("0645 0633 0637 062D")
    dA("fl_lang") = U("0627 0644 0644 063A 0629")
    dE("fl_lang_auto") = "Automatic (from the data)"
    dA("fl_lang_auto") = U("062A 0644 0642 0627 0626 064A") & " " & "(" & U("062D 0633 0628 0020 0627 0644 0628 064A 0627 0646 0627 062A") & ")"
    dE("fl_lang_note") = "Changing the language builds the dashboard again (a few seconds)."
    dA("fl_lang_note") = U("062A 063A 064A 064A 0631 0020 0627 0644 0644 063A 0629 0020 0628 064A 0639 064A 062F 0020 0628 0646 0627 0621 0020 0627 0644 062F 0627 0634 0628 0648 0631 062F") & " " & "(" & U("062B 0648 0627 0646 064A") & ")."
    dE("lang_ar_name") = U("0639 0631 0628 064A")
    dA("lang_ar_name") = U("0639 0631 0628 064A")
    dE("lang_en_name") = "English"
    dA("lang_en_name") = "English"
    dE("fl_note") = "Click a choice. Night, day and the colour sets change in a moment; every choice is saved in this file."
    dA("fl_note") = U("0627 0636 063A 0637 0020 0639 0644 0649 0020 0627 062E 062A 064A 0627 0631") & ". " & U("0627 0644 0644 064A 0644 064A 0020 0648 0627 0644 0646 0647 0627 0631 064A 0020 0648 0645 062C 0645 0648 0639 0627 062A 0020 0627 0644 0623 0644 0648 0627 0646 0020 0628 062A 062A 063A 064A 0631 0020 0641 064A 0020 0644 062D 0638 0629 060C 0020 0648 0643 0644 0020 0627 062E 062A 064A 0627 0631 0020 0628 064A 062A 062D 0641 0638 0020 0641 064A 0020 0627 0644 0645 0644 0641") & "."
    dE("fl_accent") = "Colour set"
    dA("fl_accent") = U("0645 062C 0645 0648 0639 0629 0020 0627 0644 0623 0644 0648 0627 0646")
    dE("acc_indigo") = "Indigo"
    dA("acc_indigo") = U("0646 064A 0644 064A")
    dE("acc_emerald") = "Emerald"
    dA("acc_emerald") = U("0632 0645 0631 062F 064A")
    dE("acc_ocean") = "Ocean"
    dA("acc_ocean") = U("0645 062D 064A 0637 064A")
    dE("acc_rose") = "Rose"
    dA("acc_rose") = U("0648 0631 062F 064A")
    dE("acc_amber") = "Amber"
    dA("acc_amber") = U("0643 0647 0631 0645 0627 0646 064A")
    dE("fl_rebuild") = "Classic styles build the dashboard again (a few seconds on large data)."
    dA("fl_rebuild") = U("0627 0644 0623 0646 0645 0627 0637 0020 0627 0644 0643 0644 0627 0633 064A 0643 064A 0629 0020 0628 062A 0639 064A 062F 0020 0628 0646 0627 0621 0020 0627 0644 062F 0627 0634 0628 0648 0631 062F") & " " & "(" & U("062B 0648 0627 0646 064A 0020 0639 0644 0649 0020 0627 0644 0628 064A 0627 0646 0627 062A 0020 0627 0644 0643 0628 064A 0631 0629") & ")."
    dA("fl_share") = U("0645 0646 0020 0627 0644 0625 062C 0645 0627 0644 064A")
End Sub

Private Function KwList(ByVal listName As String) As String
    Static cache As Variant
    If IsEmpty(cache) Then
        Set cache = CreateObject("Scripting.Dictionary")
        LoadKeywords cache
    End If
    KwList = ""
    If cache.Exists(listName) Then KwList = cache(listName)
End Function

Private Sub LoadKeywords(ByVal d As Object)
    d("act_education") = "student|course|class|exam"
    d("act_education") = d("act_education") & "|score|teacher|school"
    d("act_education") = d("act_education") & "|subject|attendance|" & U("0637 0627 0644 0628")
    d("act_education") = d("act_education") & "|" & U("0645 0627 062F 0647") & "|" & U("0641 0635 0644") & "|" & U("0627 0645 062A 062D 0627 0646") & "|" & U("0645 0639 0644 0645")
    d("act_education") = d("act_education") & "|" & U("0645 062F 0631 0633 0647") & "|" & U("062D 0636 0648 0631") & "|" & U("0646 062A 064A 062C 0647")
    d("act_finance") = "expense|budget|account"
    d("act_finance") = d("act_finance") & "|debit|credit|payment"
    d("act_finance") = d("act_finance") & "|ledger|cost center|^vat"
    d("act_finance") = d("act_finance") & "|^tax|income|^cash"
    d("act_finance") = d("act_finance") & "|transaction|" & U("0645 0635 0631 0648 0641") & "|" & U("0645 0635 0627 0631 064A 0641")
    d("act_finance") = d("act_finance") & "|" & U("0645 064A 0632 0627 0646 064A 0647") & "|" & U("062D 0633 0627 0628") & "|" & U("0645 062F 064A 0646") & "|" & U("062F 0627 0626 0646")
    d("act_finance") = d("act_finance") & "|" & U("062F 0641 0639") & "|" & U("0636 0631 064A 0628 0647") & "|" & U("0642 064A 062F") & "|" & U("0645 0631 0643 0632") & " " & U("062A 0643 0644 0641 0647")
    d("act_healthcare") = "patient|doctor|diagnosis"
    d("act_healthcare") = d("act_healthcare") & "|hospital|clinic|visit"
    d("act_healthcare") = d("act_healthcare") & "|admission|treatment|ward"
    d("act_healthcare") = d("act_healthcare") & "|" & U("0645 0631 064A 0636") & "|" & U("0637 0628 064A 0628") & "|" & U("062A 0634 062E 064A 0635") & "|" & U("0645 0633 062A 0634 0641 064A")
    d("act_healthcare") = d("act_healthcare") & "|" & U("0639 064A 0627 062F 0647") & "|" & U("0632 064A 0627 0631 0647") & "|" & U("0639 0644 0627 062C")
    d("act_hr") = "employee|^emp|salary"
    d("act_hr") = d("act_hr") & "|department|hire|joining"
    d("act_hr") = d("act_hr") & "|attrition|gender|marital"
    d("act_hr") = d("act_hr") & "|grade|experience|reliev"
    d("act_hr") = d("act_hr") & "|" & U("0645 0648 0638 0641") & "|" & U("0631 0627 062A 0628") & "|" & U("0642 0633 0645") & "|" & U("062A 0639 064A 064A 0646") & "|" & U("062C 0646 0633")
    d("act_hr") = d("act_hr") & "|" & U("062E 0628 0631 0647") & "|" & U("0627 062C 062A 0645 0627 0639 064A 0647") & "|" & U("0627 062C 0627 0632 0647")
    d("act_hr") = d("act_hr") & "|" & U("0627 0633 062A 0642 0627 0644 0647")
    d("act_inventory") = "stock|inventory|warehouse"
    d("act_inventory") = d("act_inventory") & "|reorder|^sku|supplier"
    d("act_inventory") = d("act_inventory") & "|on hand|purchase|" & U("0645 062E 0632 0648 0646")
    d("act_inventory") = d("act_inventory") & "|" & U("0645 0633 062A 0648 062F 0639") & "|" & U("0645 062E 0632 0646") & "|" & U("0645 0648 0631 062F") & "|" & U("0631 0635 064A 062F")
    d("act_inventory") = d("act_inventory") & "|" & U("0627 0639 0627 062F 0647") & " " & U("0627 0644 0637 0644 0628") & "|" & U("0645 0634 062A 0631 064A 0627 062A")
    d("act_logistics") = "shipment|delivery|carrier"
    d("act_logistics") = d("act_logistics") & "|route|freight|tracking"
    d("act_logistics") = d("act_logistics") & "|vehicle|" & U("0634 062D 0646 0647") & "|" & U("062A 0648 0635 064A 0644") & "|" & U("0646 0627 0642 0644")
    d("act_logistics") = d("act_logistics") & "|" & U("0645 0633 0627 0631") & "|" & U("0645 0631 0643 0628 0647") & "|" & U("062A 062A 0628 0639")
    d("act_marketing") = "campaign|click|impression"
    d("act_marketing") = d("act_marketing") & "|lead|conversion|^ctr"
    d("act_marketing") = d("act_marketing") & "|^ads|views|subscriber"
    d("act_marketing") = d("act_marketing") & "|watch|likes|audience"
    d("act_marketing") = d("act_marketing") & "|" & U("062D 0645 0644 0647") & "|" & U("0646 0642 0631 0627 062A") & "|" & U("0638 0647 0648 0631")
    d("act_marketing") = d("act_marketing") & "|" & U("0639 0645 0644 0627 0621") & " " & U("0645 062D 062A 0645 0644 064A 0646") & "|" & U("062A 062D 0648 064A 0644")
    d("act_marketing") = d("act_marketing") & "|" & U("0627 0639 0644 0627 0646")
    d("act_production") = "production|machine|^line"
    d("act_production") = d("act_production") & "|shift|batch|defect"
    d("act_production") = d("act_production") & "|output|scrap|downtime"
    d("act_production") = d("act_production") & "|plant|" & U("0627 0646 062A 0627 062C") & "|" & U("0645 0627 0643 064A 0646 0647") & "|" & U("0648 0631 062F 064A 0647")
    d("act_production") = d("act_production") & "|" & U("062F 0641 0639 0647") & "|" & U("0639 064A 0648 0628") & "|" & U("0647 0627 0644 0643") & "|" & U("062A 0648 0642 0641") & "|" & U("0645 0635 0646 0639")
    d("act_projects") = "project|task|milestone"
    d("act_projects") = d("act_projects") & "|phase|assignee|progress"
    d("act_projects") = d("act_projects") & "|deadline|" & U("0645 0634 0631 0648 0639") & "|" & U("0645 0647 0645 0647")
    d("act_projects") = d("act_projects") & "|" & U("0645 0631 062D 0644 0647") & "|" & U("0627 0646 062C 0627 0632") & "|" & U("0645 0648 0639 062F") & "|" & U("062A 0642 062F 0645")
    d("act_realestate") = "property|rent|lease"
    d("act_realestate") = d("act_realestate") & "|tenant|building|floor"
    d("act_realestate") = d("act_realestate") & "|sqm|" & U("0639 0642 0627 0631") & "|" & U("0627 064A 062C 0627 0631") & "|" & U("0645 0633 062A 0627 062C 0631")
    d("act_realestate") = d("act_realestate") & "|" & U("0645 0628 0646 064A") & "|" & U("0645 062A 0631")
    d("act_sales") = "sale|revenue|order"
    d("act_sales") = d("act_sales") & "|invoice|customer|client"
    d("act_sales") = d("act_sales") & "|product|price|discount"
    d("act_sales") = d("act_sales") & "|salesperson|channel"
    d("act_sales") = d("act_sales") & "|" & U("0645 0628 064A 0639 0627 062A") & "|" & U("0641 0627 062A 0648 0631 0647") & "|" & U("0639 0645 064A 0644") & "|" & U("0632 0628 0648 0646")
    d("act_sales") = d("act_sales") & "|" & U("0645 0646 062A 062C") & "|" & U("0633 0639 0631") & "|" & U("062E 0635 0645") & "|" & U("0645 0646 062F 0648 0628") & "|" & U("0642 0646 0627 0647")
    d("act_sales") = d("act_sales") & "|" & U("0628 064A 0639") & "|" & U("0645 0631 062A 062C 0639")
    d("act_service") = "ticket|complaint"
    d("act_service") = d("act_service") & "|resolution|^sla|priority"
    d("act_service") = d("act_service") & "|issue|request|" & U("062A 0630 0643 0631 0647") & "|" & U("0634 0643 0648 064A")
    d("act_service") = d("act_service") & "|" & U("0627 0648 0644 0648 064A 0647") & "|" & U("0628 0644 0627 063A")
    d("avg") = "unit price|unit cost"
    d("avg") = d("avg") & "|per unit|price|^rate"
    d("avg") = d("avg") & "|^rates|rate of|ratio|%"
    d("avg") = d("avg") & "|percent|pct|avg|average"
    d("avg") = d("avg") & "|^mean|^age|score|grade"
    d("avg") = d("avg") & "|rating|satisf|margin"
    d("avg") = d("avg") & "|tenure|experience"
    d("avg") = d("avg") & "|duration|days|hours"
    d("avg") = d("avg") & "|minutes|^time|distance"
    d("avg") = d("avg") & "|temperature|^rank"
    d("avg") = d("avg") & "|ranking|" & U("062A 0631 062A 064A 0628") & "|" & U("0633 0639 0631") & "|" & U("0646 0633 0628 0647")
    d("avg") = d("avg") & "|" & U("0645 0639 062F 0644") & "|" & U("0645 062A 0648 0633 0637") & "|" & U("0639 0645 0631") & "|^" & U("0633 0646") & "|" & U("062F 0631 062C 0647")
    d("avg") = d("avg") & "|" & U("062A 0642 064A 064A 0645") & "|" & U("0631 0636 0627") & "|" & U("0647 0627 0645 0634") & "|" & U("062E 0628 0631 0647") & "|" & U("0645 062F 0647")
    d("avg") = d("avg") & "|" & U("0627 064A 0627 0645") & "|" & U("0633 0627 0639 0627 062A") & "|" & U("062F 0642 0627 0626 0642") & "|" & U("0648 0642 062A")
    d("avg") = d("avg") & "|" & U("0627 0644 0648 062D 062F 0647")
    d("bad1") = "return|refund|loss|defect"
    d("bad1") = d("bad1") & "|scrap|waste|reject"
    d("bad1") = d("bad1") & "|complaint|cancel|absence"
    d("bad1") = d("bad1") & "|absent|overdue|^late"
    d("bad1") = d("bad1") & "|delay|damage|churn|error"
    d("bad1") = d("bad1") & "|fail|claim|" & U("0645 0631 062A 062C 0639") & "|" & U("0627 0631 062A 062C 0627 0639")
    d("bad1") = d("bad1") & "|" & U("0645 0631 062F 0648 062F") & "|" & U("062E 0633 0627 0631 0647") & "|" & U("0639 064A 0628") & "|" & U("0639 064A 0648 0628")
    d("bad1") = d("bad1") & "|" & U("062A 0627 0644 0641") & "|" & U("0647 0627 0644 0643") & "|" & U("0645 0631 0641 0648 0636") & "|" & U("0634 0643 0648 064A")
    d("bad1") = d("bad1") & "|" & U("0627 0644 063A 0627 0621") & "|" & U("0645 0644 063A 064A") & "|" & U("063A 064A 0627 0628") & "|" & U("0645 062A 0627 062E 0631")
    d("bad1") = d("bad1") & "|" & U("062A 0627 062E 064A 0631") & "|" & U("0636 0631 0631") & "|" & U("062E 0637 0627") & "|" & U("0641 0634 0644")
    d("bad2") = "discount|rebate|allowance"
    d("bad2") = d("bad2") & "|" & U("062E 0635 0645") & "|" & U("062A 062E 0641 064A 0636")
    d("bad3") = "cost|expense|spend|cogs"
    d("bad3") = d("bad3") & "|penalty|^fine|" & U("062A 0643 0644 0641 0647")
    d("bad3") = d("bad3") & "|" & U("0645 0635 0631 0648 0641") & "|" & U("0645 0635 0627 0631 064A 0641") & "|" & U("0646 0641 0642 0627 062A") & "|" & U("063A 0631 0627 0645 0647")
    d("badavg") = "delay|^late|wait"
    d("badavg") = d("badavg") & "|lead time|days to"
    d("badavg") = d("badavg") & "|response time"
    d("badavg") = d("badavg") & "|resolution time"
    d("badavg") = d("badavg") & "|defect rate|" & U("062A 0627 062E 064A 0631") & "|" & U("0627 0646 062A 0638 0627 0631")
    d("badavg") = d("badavg") & "|" & U("0645 062F 0647") & " " & U("0627 0644 0627 0633 062A 062C 0627 0628 0647")
    d("badvalue") = "attrition|^left|resigned"
    d("badvalue") = d("badvalue") & "|terminated|^exit|churn"
    d("badvalue") = d("badvalue") & "|cancel|return|refund"
    d("badvalue") = d("badvalue") & "|overdue|^late|delayed"
    d("badvalue") = d("badvalue") & "|failed|^fail|rejected"
    d("badvalue") = d("badvalue") & "|^lost|absent|inactive"
    d("badvalue") = d("badvalue") & "|out of stock|low stock"
    d("badvalue") = d("badvalue") & "|damaged|defective|unpaid"
    d("badvalue") = d("badvalue") & "|" & U("0645 0631 062A 062C 0639") & "|" & U("0645 0644 063A 064A") & "|" & U("0627 0644 063A 0627 0621") & "|" & U("0645 0633 062A 0642 064A 0644")
    d("badvalue") = d("badvalue") & "|" & U("0627 0633 062A 0642 0627 0644 0647") & "|" & U("0645 0646 062A 0647 064A") & "|" & U("0645 062A 0627 062E 0631")
    d("badvalue") = d("badvalue") & "|" & U("0645 0631 0641 0648 0636") & "|" & U("062E 0633 0627 0631 0647") & "|" & U("063A 0627 0626 0628") & "|" & U("062A 0627 0644 0641")
    d("badvalue") = d("badvalue") & "|" & U("0631 0627 0633 0628") & "|" & U("0641 0627 0634 0644") & "|" & U("0646 0641 062F") & "|" & U("063A 064A 0631") & " " & U("0645 062F 0641 0648 0639")
    d("birth") = "birth|^dob|" & U("0645 064A 0644 0627 062F")
    d("budget") = "budget|allocated"
    d("budget") = d("budget") & "|allowance|" & U("0645 064A 0632 0627 0646 064A 0647") & "|" & U("0645 062E 0635 0635")
    d("budget") = d("budget") & "|" & U("0627 0639 062A 0645 0627 062F")
    d("date") = "date|" & U("062A 0627 0631 064A 062E")
    d("dateend") = "end|leave|leaving|exit"
    d("dateend") = d("dateend") & "|reliev|resign|close"
    d("dateend") = d("dateend") & "|closed|due|expir"
    d("dateend") = d("dateend") & "|termination|discharge"
    d("dateend") = d("dateend") & "|" & U("0627 0646 062A 0647 0627 0621") & "|" & U("0646 0647 0627 064A 0647") & "|" & U("0627 0633 062A 0642 0627 0644 0647")
    d("dateend") = d("dateend") & "|" & U("0645 063A 0627 062F 0631 0647") & "|" & U("0627 0633 062A 062D 0642 0627 0642") & "|" & U("062E 0631 0648 062C")
    d("datemain") = "order|invoice|transaction"
    d("datemain") = d("datemain") & "|sale|join|hire|start"
    d("datemain") = d("datemain") & "|created|posting|entry"
    d("datemain") = d("datemain") & "|booking|admission|visit"
    d("datemain") = d("datemain") & "|" & U("0641 0627 062A 0648 0631 0647") & "|" & U("0628 064A 0639") & "|" & U("0637 0644 0628") & "|" & U("062A 0639 064A 064A 0646")
    d("datemain") = d("datemain") & "|" & U("0627 0646 0636 0645 0627 0645") & "|" & U("0628 062F 0627 064A 0647") & "|" & U("062D 0631 0643 0647") & "|" & U("062D 062C 0632")
    d("datemain") = d("datemain") & "|" & U("0632 064A 0627 0631 0647")
    d("daypart") = "^day|^dd|day no"
    d("daypart") = d("daypart") & "|day of month|quarter"
    d("daypart") = d("daypart") & "|^qtr|^week|^wk|^" & U("064A 0648 0645")
    d("daypart") = d("daypart") & "|" & U("0627 0644 064A 0648 0645") & "|" & U("0631 0628 0639") & "|" & U("0627 0633 0628 0648 0639")
    d("dimcat") = "category|type|class|group"
    d("dimcat") = d("dimcat") & "|status|grade|level"
    d("dimcat") = d("dimcat") & "|gender|kind|family"
    d("dimcat") = d("dimcat") & "|sub cat|subcat|" & U("0641 0626 0647") & "|" & U("0646 0648 0639")
    d("dimcat") = d("dimcat") & "|" & U("062A 0635 0646 064A 0641") & "|" & U("0645 062C 0645 0648 0639 0647") & "|" & U("062D 0627 0644 0647") & "|" & U("062F 0631 062C 0647")
    d("dimcat") = d("dimcat") & "|" & U("0645 0633 062A 0648 064A") & "|" & U("062C 0646 0633") & "|" & U("0641 0635 064A 0644 0647")
    d("dimgeo") = "region|city|country|state"
    d("dimgeo") = d("dimgeo") & "|area|zone|branch"
    d("dimgeo") = d("dimgeo") & "|location|territory"
    d("dimgeo") = d("dimgeo") & "|governorate|district"
    d("dimgeo") = d("dimgeo") & "|market|store|" & U("0645 0646 0637 0642 0647") & "|" & U("0645 062F 064A 0646 0647")
    d("dimgeo") = d("dimgeo") & "|" & U("062F 0648 0644 0647") & "|" & U("0645 062D 0627 0641 0638 0647") & "|" & U("0641 0631 0639") & "|" & U("0645 0648 0642 0639") & "|^" & U("062D 064A")
    d("dimgeo") = d("dimgeo") & "|" & U("0627 0642 0644 064A 0645") & "|" & U("0633 0648 0642") & "|" & U("0645 0639 0631 0636")
    d("dimorg") = "department|dept|division"
    d("dimorg") = d("dimorg") & "|team|section|channel"
    d("dimorg") = d("dimorg") & "|segment|warehouse"
    d("dimorg") = d("dimorg") & "|supplier|vendor|company"
    d("dimorg") = d("dimorg") & "|brand|manager|" & U("0642 0633 0645") & "|" & U("0627 062F 0627 0631 0647")
    d("dimorg") = d("dimorg") & "|" & U("0642 0646 0627 0647") & "|" & U("0634 0631 064A 062D 0647") & "|" & U("0645 0633 062A 0648 062F 0639") & "|" & U("0645 062E 0632 0646")
    d("dimorg") = d("dimorg") & "|" & U("0645 0648 0631 062F") & "|" & U("0634 0631 0643 0647") & "|" & U("0645 0627 0631 0643 0647") & "|" & U("0639 0644 0627 0645 0647")
    d("dimorg") = d("dimorg") & "|" & U("0641 0631 064A 0642") & "|" & U("0645 062F 064A 0631")
    d("dimpeople") = "salesperson|sales rep"
    d("dimpeople") = d("dimpeople") & "|employee|agent|^rep"
    d("dimpeople") = d("dimpeople") & "|owner|doctor|teacher"
    d("dimpeople") = d("dimpeople") & "|driver|" & U("0645 0646 062F 0648 0628") & "|" & U("0645 0648 0638 0641") & "|" & U("0628 0627 0626 0639")
    d("dimpeople") = d("dimpeople") & "|" & U("0637 0628 064A 0628") & "|" & U("0645 0639 0644 0645") & "|" & U("0633 0627 0626 0642") & "|" & U("0645 0633 0624 0648 0644")
    d("goodavg") = "satisf|rating|score|grade"
    d("goodavg") = d("goodavg") & "|nps|quality|" & U("062A 0642 064A 064A 0645") & "|" & U("0631 0636 0627")
    d("goodavg") = d("goodavg") & "|" & U("062F 0631 062C 0647") & "|" & U("062C 0648 062F 0647")
    d("id") = "^id|code|^no|^no.|serial"
    d("id") = d("id") & "|^ref|invoice no|order no"
    d("id") = d("id") & "|phone|mobile|zip|postal"
    d("id") = d("id") & "|barcode|^sku|" & U("0631 0642 0645") & "|" & U("0643 0648 062F")
    d("id") = d("id") & "|" & U("0645 0633 0644 0633 0644") & "|" & U("0628 0627 0631 0643 0648 062F") & "|" & U("0647 0627 062A 0641") & "|" & U("062C 0648 0627 0644")
    d("id") = d("id") & "|" & U("0631 0645 0632") & "|" & U("0645 0631 062C 0639")
    d("item") = "product|item|sku|model"
    d("item") = d("item") & "|name|customer|client"
    d("item") = d("item") & "|employee|student|patient"
    d("item") = d("item") & "|project|course|service"
    d("item") = d("item") & "|" & U("0645 0646 062A 062C") & "|" & U("0635 0646 0641") & "|" & U("0627 0633 0645") & "|" & U("0639 0645 064A 0644") & "|" & U("0632 0628 0648 0646")
    d("item") = d("item") & "|" & U("0645 0648 0638 0641") & "|" & U("0637 0627 0644 0628") & "|" & U("0645 0631 064A 0636") & "|" & U("0645 0634 0631 0648 0639")
    d("item") = d("item") & "|" & U("0645 0627 062F 0647") & "|" & U("062E 062F 0645 0647") & "|" & U("0645 0648 062F 064A 0644") & "|" & U("0633 0644 0639 0647")
    d("item") = d("item") & "|" & U("0639 0646 0635 0631")
    d("main") = "sale|revenue|turnover"
    d("main") = d("main") & "|amount| net |total|value"
    d("main") = d("main") & "|income|" & U("0645 0628 064A 0639 0627 062A") & "|" & U("0627 064A 0631 0627 062F") & "|" & U("0635 0627 0641 064A")
    d("main") = d("main") & "|" & U("0627 062C 0645 0627 0644 064A") & "|" & U("0645 0628 0644 063A") & "|" & U("0642 064A 0645 0647") & "|" & U("062F 062E 0644")
    d("main_finance") = "amount|expense|" & U("0645 0628 0644 063A") & "|" & U("0645 0635 0631 0648 0641")
    d("main_hr") = "salary|" & U("0631 0627 062A 0628")
    d("main_inventory") = "inventory|stock value"
    d("main_inventory") = d("main_inventory") & "|" & U("0645 062E 0632 0648 0646")
    d("main_logistics") = "freight|shipping|" & U("0634 062D 0646")
    d("main_marketing") = "revenue|spend|" & U("0627 064A 0631 0627 062F") & "|" & U("0627 0646 0641 0627 0642")
    d("main_realestate") = "rent|" & U("0627 064A 062C 0627 0631")
    d("main_sales") = "sale|revenue|" & U("0645 0628 064A 0639 0627 062A")
    d("money") = "sale|revenue|amount|value"
    d("money") = d("money") & "|price|cost|profit|salary"
    d("money") = d("money") & "|income|expense|budget"
    d("money") = d("money") & "|total| net|gross|payment"
    d("money") = d("money") & "|paid|fee|balance|spend"
    d("money") = d("money") & "|turnover|cogs|" & U("20B9") & "|$|" & U("20AC") & "|" & U("00A3")
    d("money") = d("money") & "|sar|egp|usd|aed|" & U("0645 0628 064A 0639 0627 062A")
    d("money") = d("money") & "|" & U("0627 064A 0631 0627 062F") & "|" & U("0642 064A 0645 0647") & "|" & U("0645 0628 0644 063A") & "|" & U("0633 0639 0631")
    d("money") = d("money") & "|" & U("062A 0643 0644 0641 0647") & "|" & U("0631 0628 062D") & "|" & U("0631 0627 062A 0628") & "|" & U("0627 062C 0631") & "|" & U("062F 062E 0644")
    d("money") = d("money") & "|" & U("0645 0635 0631 0648 0641") & "|" & U("0645 0635 0627 0631 064A 0641") & "|" & U("0645 064A 0632 0627 0646 064A 0647")
    d("money") = d("money") & "|" & U("0627 062C 0645 0627 0644 064A") & "|" & U("0635 0627 0641 064A") & "|" & U("0645 062F 0641 0648 0639") & "|" & U("0631 0633 0648 0645")
    d("money") = d("money") & "|" & U("0631 0635 064A 062F") & "|" & U("062B 0645 0646") & "|" & U("0631 064A 0627 0644") & "|" & U("062C 0646 064A 0647") & "|" & U("062F 0631 0647 0645")
    d("money") = d("money") & "|" & U("062F 064A 0646 0627 0631") & "|" & U("0627 0646 0641 0627 0642")
    d("month") = "month|^mon|" & U("0634 0647 0631")
    d("notes") = "note|comment|remark"
    d("notes") = d("notes") & "|description|^desc|" & U("0645 0644 0627 062D 0638")
    d("notes") = d("notes") & "|" & U("0648 0635 0641") & "|" & U("062A 0639 0644 064A 0642") & "|" & U("0634 0631 062D")
    d("profit") = "profit|earning|" & U("0631 0628 062D") & "|" & U("0627 0631 0628 0627 062D")
    d("qty") = "qty|quantity|units"
    d("qty") = d("qty") & "|unit sold|pcs|pieces"
    d("qty") = d("qty") & "|volume|count|stock|^kg"
    d("qty") = d("qty") & "|weight|tons|liters|boxes"
    d("qty") = d("qty") & "|items|" & U("0643 0645 064A 0647") & "|" & U("0639 062F 062F") & "|" & U("0648 062D 062F 0627 062A") & "|" & U("0642 0637 0639")
    d("qty") = d("qty") & "|" & U("0645 062E 0632 0648 0646") & "|" & U("0648 0632 0646") & "|" & U("0637 0646") & "|" & U("0644 062A 0631") & "|" & U("0643 0631 062A 0648 0646")
    d("strong_education") = "student|exam|teacher"
    d("strong_education") = d("strong_education") & "|school|" & U("0637 0627 0644 0628") & "|" & U("0645 062F 0631 0633 0647") & "|" & U("0627 0645 062A 062D 0627 0646")
    d("strong_education") = d("strong_education") & "|" & U("0645 0639 0644 0645")
    d("strong_finance") = "expense|budget|debit"
    d("strong_finance") = d("strong_finance") & "|credit|ledger|income"
    d("strong_finance") = d("strong_finance") & "|^cash|" & U("0645 0635 0631 0648 0641") & "|" & U("0645 064A 0632 0627 0646 064A 0647") & "|" & U("0645 062F 064A 0646")
    d("strong_finance") = d("strong_finance") & "|" & U("062F 0627 0626 0646") & "|" & U("062F 062E 0644")
    d("strong_healthcare") = "patient|doctor|diagnosis"
    d("strong_healthcare") = d("strong_healthcare") & "|hospital|" & U("0645 0631 064A 0636") & "|" & U("0637 0628 064A 0628") & "|" & U("062A 0634 062E 064A 0635")
    d("strong_hr") = "employee|^emp|salary"
    d("strong_hr") = d("strong_hr") & "|attrition|hire|joining"
    d("strong_hr") = d("strong_hr") & "|" & U("0645 0648 0638 0641") & "|" & U("0631 0627 062A 0628") & "|" & U("062A 0639 064A 064A 0646")
    d("strong_inventory") = "warehouse|reorder"
    d("strong_inventory") = d("strong_inventory") & "|inventory|stock|on hand"
    d("strong_inventory") = d("strong_inventory") & "|" & U("0645 062E 0632 0648 0646") & "|" & U("0645 0633 062A 0648 062F 0639") & "|" & U("0645 062E 0632 0646")
    d("strong_logistics") = "shipment|carrier|freight"
    d("strong_logistics") = d("strong_logistics") & "|ship mode|" & U("0634 062D 0646 0647") & "|" & U("0646 0627 0642 0644")
    d("strong_marketing") = "campaign|views|subscriber"
    d("strong_marketing") = d("strong_marketing") & "|impression|click"
    d("strong_marketing") = d("strong_marketing") & "|watch time|likes|^ctr"
    d("strong_marketing") = d("strong_marketing") & "|" & U("062D 0645 0644 0647") & "|" & U("0645 0634 0627 0647 062F 0627 062A") & "|" & U("0645 0634 062A 0631 0643 064A 0646")
    d("strong_production") = "production|machine|shift"
    d("strong_production") = d("strong_production") & "|batch|downtime|" & U("0627 0646 062A 0627 062C")
    d("strong_production") = d("strong_production") & "|" & U("0645 0627 0643 064A 0646 0647") & "|" & U("0648 0631 062F 064A 0647")
    d("strong_projects") = "project|task|milestone"
    d("strong_projects") = d("strong_projects") & "|" & U("0645 0634 0631 0648 0639") & "|" & U("0645 0647 0645 0647")
    d("strong_realestate") = "property|rent|lease"
    d("strong_realestate") = d("strong_realestate") & "|tenant|" & U("0639 0642 0627 0631") & "|" & U("0627 064A 062C 0627 0631") & "|" & U("0645 0633 062A 0627 062C 0631")
    d("strong_sales") = "invoice|revenue"
    d("strong_sales") = d("strong_sales") & "|salesperson|sales rep"
    d("strong_sales") = d("strong_sales") & "|" & U("0641 0627 062A 0648 0631 0647") & "|" & U("0645 0628 064A 0639 0627 062A") & "|" & U("0645 0646 062F 0648 0628")
    d("strong_service") = "ticket|complaint|^sla"
    d("strong_service") = d("strong_service") & "|^call|" & U("062A 0630 0643 0631 0647") & "|" & U("0634 0643 0648 064A") & "|" & U("0628 0644 0627 063A")
    d("target") = "target|budget|^plan"
    d("target") = d("target") & "|planned|goal|quota"
    d("target") = d("target") & "|forecast|" & U("0647 062F 0641") & "|" & U("0645 0633 062A 0647 062F 0641")
    d("target") = d("target") & "|" & U("0645 064A 0632 0627 0646 064A 0647") & "|" & U("062E 0637 0647") & "|" & U("0645 062E 0637 0637") & "|" & U("0645 062A 0648 0642 0639")
    d("time") = "hour|^day|days|duration"
    d("time") = d("time") & "|^time|minute|" & U("0633 0627 0639 0647") & "|" & U("064A 0648 0645")
    d("time") = d("time") & "|" & U("0627 064A 0627 0645") & "|" & U("0645 062F 0647") & "|" & U("0648 0642 062A") & "|" & U("062F 0642 064A 0642 0647")
    d("total") = "total|^sum|amount|gross"
    d("total") = d("total") & "| net |" & U("0627 062C 0645 0627 0644 064A") & "|" & U("0645 062C 0645 0648 0639") & "|" & U("0635 0627 0641 064A")
    d("total") = d("total") & "|" & U("0645 0628 0644 063A")
    d("year") = "year|^yr|^fy|fiscal|" & U("0633 0646 0647")
    d("year") = d("year") & "|" & U("0639 0627 0645")
    LoadIconKeywords d
End Sub
Private Sub LoadIconKeywords(ByVal d As Object)
    ' v4 smart icons: words that tell what a column is about (Arabic written as Unicode code points)
    d("ico_salary") = "salary|wage|payroll|bonus|allowance"
    d("ico_salary") = d("ico_salary") & "|" & U("0631 0627 062A 0628") & "|" & U("0631 0648 0627 062A 0628") & "|" & "^" & U("0627 062C 0631") & "|" & U("0627 062C 0648 0631")
    d("ico_salary") = d("ico_salary") & "|" & U("0645 0643 0627 0641 0627") & "|" & "^" & U("0628 062F 0644")
    d("ico_cost") = "cost|expense|spend|spent|outflow"
    d("ico_cost") = d("ico_cost") & "|" & U("0645 0635 0631 0648 0641") & "|" & U("0645 0635 0627 0631 064A 0641") & "|" & U("062A 0643 0644 0641") & "|" & U("062A 0643 0627 0644 064A 0641")
    d("ico_cost") = d("ico_cost") & "|" & U("0646 0641 0642 0627 062A") & "|" & U("0627 0646 0641 0627 0642")
    d("ico_discount") = "discount|rebate|promo"
    d("ico_discount") = d("ico_discount") & "|" & U("062E 0635 0645") & "|" & U("062A 062E 0641 064A 0636")
    d("ico_tax") = "^tax|^vat|taxes"
    d("ico_tax") = d("ico_tax") & "|" & U("0636 0631 064A 0628")
    d("ico_price") = "price|unit cost|rate per"
    d("ico_price") = d("ico_price") & "|" & U("0633 0639 0631") & "|" & U("0627 0633 0639 0627 0631")
    d("ico_rating") = "rating|score|satisfaction|stars|^nps|feedback|review"
    d("ico_rating") = d("ico_rating") & "|" & U("062A 0642 064A 064A 0645") & "|" & U("0631 0636 0627") & "|" & U("0645 0631 0627 062C 0639 0647")
    d("ico_age") = "^age|age group"
    d("ico_age") = d("ico_age") & "|" & U("0639 0645 0631") & "|" & U("0627 0639 0645 0627 0631") & "|" & "^" & U("0633 0646")
    d("ico_exp") = "experience|tenure|seniority|years of"
    d("ico_exp") = d("ico_exp") & "|" & U("062E 0628 0631 0647") & "|" & U("0627 0642 062F 0645 064A 0647")
    d("ico_attend") = "attendance|absence|absent|leave|present"
    d("ico_attend") = d("ico_attend") & "|" & U("062D 0636 0648 0631") & "|" & U("063A 064A 0627 0628") & "|" & U("0627 062C 0627 0632")
    d("ico_student") = "student|pupil|learner|trainee"
    d("ico_student") = d("ico_student") & "|" & U("0637 0627 0644 0628") & "|" & U("0637 0644 0627 0628") & "|" & U("062A 0644 0645 064A 0630") & "|" & U("0645 062A 062F 0631 0628")
    d("ico_exam") = "exam|^test|grade|^mark|^marks|result|gpa"
    d("ico_exam") = d("ico_exam") & "|" & U("0627 0645 062A 062D 0627 0646") & "|" & U("0627 062E 062A 0628 0627 0631") & "|" & U("0646 062A 064A 062C") & "|" & U("062F 0631 062C 0647")
    d("ico_exam") = d("ico_exam") & "|" & U("062F 0631 062C 0627 062A") & "|" & U("0645 0639 062F 0644")
    d("ico_course") = "course|subject|lesson|class|program"
    d("ico_course") = d("ico_course") & "|" & U("0645 0627 062F 0647") & "|" & U("0645 0642 0631 0631") & "|" & U("062D 0635 0647") & "|" & U("062F 0648 0631 0647")
    d("ico_course") = d("ico_course") & "|" & U("0628 0631 0646 0627 0645 062C")
    d("ico_patient") = "patient|admission|^case|^cases"
    d("ico_patient") = d("ico_patient") & "|" & U("0645 0631 064A 0636") & "|" & U("0645 0631 0636 064A") & "|" & U("062D 0627 0644 0627 062A") & "|" & U("062F 062E 0648 0644")
    d("ico_doctor") = "doctor|physician|nurse|surgeon|specialist"
    d("ico_doctor") = d("ico_doctor") & "|" & U("0637 0628 064A 0628") & "|" & U("0627 0637 0628 0627 0621") & "|" & U("0645 0645 0631 0636") & "|" & U("062C 0631 0627 062D")
    d("ico_doctor") = d("ico_doctor") & "|" & U("0627 062E 0635 0627 0626 064A")
    d("ico_drug") = "medicine|drug|pharma|dose|prescription"
    d("ico_drug") = d("ico_drug") & "|" & U("062F 0648 0627 0621") & "|" & U("0627 062F 0648 064A 0647") & "|" & U("0639 0644 0627 062C") & "|" & U("0648 0635 0641 0647")
    d("ico_drug") = d("ico_drug") & "|" & U("0635 064A 062F 0644")
    d("ico_views") = "view|impression|reach|watch|visit"
    d("ico_views") = d("ico_views") & "|" & U("0645 0634 0627 0647 062F") & "|" & U("0638 0647 0648 0631") & "|" & U("0648 0635 0648 0644") & "|" & U("0632 064A 0627 0631")
    d("ico_click") = "click|^ctr|engagement|^likes|^like"
    d("ico_click") = d("ico_click") & "|" & U("0646 0642 0631") & "|" & U("0636 063A 0637") & "|" & U("062A 0641 0627 0639 0644") & "|" & U("0627 0639 062C 0627 0628")
    d("ico_click") = d("ico_click") & "|" & U("0645 0634 0627 0631 0643")
    d("ico_lead") = "lead|conversion|signup|sign up|subscriber|follower"
    d("ico_lead") = d("ico_lead") & "|" & U("0645 062D 062A 0645 0644") & "|" & U("062A 062D 0648 064A 0644") & "|" & U("0627 0634 062A 0631 0627 0643") & "|" & U("0645 0634 062A 0631 0643")
    d("ico_lead") = d("ico_lead") & "|" & U("0645 062A 0627 0628 0639")
    d("ico_campaign") = "campaign|^ad|^ads|advert"
    d("ico_campaign") = d("ico_campaign") & "|" & U("062D 0645 0644 0647") & "|" & U("062D 0645 0644 0627 062A") & "|" & U("0627 0639 0644 0627 0646")
    d("ico_ship") = "shipment|delivery|freight|parcel|shipping|dispatch"
    d("ico_ship") = d("ico_ship") & "|" & U("0634 062D 0646") & "|" & U("062A 0648 0635 064A 0644") & "|" & U("0637 0631 062F") & "|" & U("062A 0633 0644 064A 0645")
    d("ico_route") = "route|distance|^km|mileage|trip"
    d("ico_route") = d("ico_route") & "|" & U("0645 0633 0627 0631") & "|" & U("0645 0633 0627 0641 0647") & "|" & U("0631 062D 0644 0647") & "|" & U("0631 062D 0644 0627 062A")
    d("ico_vehicle") = "vehicle|^car|fleet|driver|truck"
    d("ico_vehicle") = d("ico_vehicle") & "|" & U("0645 0631 0643 0628") & "|" & U("0633 064A 0627 0631 0647") & "|" & U("0633 0627 0626 0642") & "|" & U("0627 0633 0637 0648 0644")
    d("ico_defect") = "defect|scrap|reject|waste|error|damage|return"
    d("ico_defect") = d("ico_defect") & "|" & U("0639 064A 0648 0628") & "|" & U("0639 064A 0628") & "|" & U("0647 0627 0644 0643") & "|" & U("0645 0631 0641 0648 0636")
    d("ico_defect") = d("ico_defect") & "|" & U("062A 0627 0644 0641") & "|" & U("0645 0631 062A 062C 0639") & "|" & U("062E 0637 0627")
    d("ico_machine") = "machine|equipment|^line|plant|factory|workshop"
    d("ico_machine") = d("ico_machine") & "|" & U("0645 0643 064A 0646") & "|" & U("0645 0627 0643 064A 0646") & "|" & U("0645 0639 062F 0647") & "|" & U("0645 0639 062F 0627 062A")
    d("ico_machine") = d("ico_machine") & "|" & U("0645 0635 0646 0639") & "|" & U("0648 0631 0634 0647")
    d("ico_downtime") = "downtime|delay|late|overdue|waiting"
    d("ico_downtime") = d("ico_downtime") & "|" & U("062A 0648 0642 0641") & "|" & U("062A 0627 062E 064A 0631") & "|" & U("062A 0627 062E 0631") & "|" & U("0627 0646 062A 0638 0627 0631")
    d("ico_ticket") = "ticket|call|complaint|request|inquiry"
    d("ico_ticket") = d("ico_ticket") & "|" & U("062A 0630 0643 0631") & "|" & U("0645 0643 0627 0644 0645") & "|" & U("0634 0643 0648 064A") & "|" & U("0634 0643 0627 0648 064A")
    d("ico_ticket") = d("ico_ticket") & "|" & U("0627 0633 062A 0641 0633 0627 0631")
    d("ico_rent") = "rent|lease|tenant"
    d("ico_rent") = d("ico_rent") & "|" & U("0627 064A 062C 0627 0631") & "|" & U("0627 062C 0627 0631") & "|" & U("0645 0633 062A 0627 062C 0631")
    d("ico_property") = "property|apartment|villa|building|real estate"
    d("ico_property") = d("ico_property") & "|" & U("0639 0642 0627 0631") & "|" & U("0648 062D 062F 0647") & "|" & U("0634 0642 0647") & "|" & U("0641 064A 0644 0627")
    d("ico_property") = d("ico_property") & "|" & U("0645 0628 0646 064A")
    d("ico_task") = "task|issue|ticket no|milestone|activity"
    d("ico_task") = d("ico_task") & "|" & U("0645 0647 0645 0647") & "|" & U("0645 0647 0627 0645") & "|" & U("0646 0634 0627 0637") & "|" & U("0627 0646 0634 0637 0647")
    d("ico_progress") = "progress|completion|complete|done|achieved"
    d("ico_progress") = d("ico_progress") & "|" & U("0627 0646 062C 0627 0632") & "|" & U("062A 0642 062F 0645") & "|" & U("0627 0643 062A 0645 0627 0644") & "|" & U("0645 0646 062C 0632")
    d("ico_stock") = "stock|on hand|inventory|balance|reorder"
    d("ico_stock") = d("ico_stock") & "|" & U("0645 062E 0632 0648 0646") & "|" & U("0631 0635 064A 062F") & "|" & U("0645 062E 0632 0646")
    d("ico_supplier") = "supplier|vendor|manufacturer"
    d("ico_supplier") = d("ico_supplier") & "|" & U("0645 0648 0631 062F") & "|" & U("0645 0648 0631 062F 064A 0646")
    d("ico_order") = "order|invoice|bill|transaction|receipt"
    d("ico_order") = d("ico_order") & "|" & U("0641 0627 062A 0648 0631") & "|" & U("0637 0644 0628") & "|" & U("0639 0645 0644 064A 0647") & "|" & U("0645 0639 0627 0645 0644")
    d("ico_order") = d("ico_order") & "|" & U("0627 064A 0635 0627 0644")
    d("ico_customer") = "customer|client|buyer|consumer|guest"
    d("ico_customer") = d("ico_customer") & "|" & U("0639 0645 064A 0644") & "|" & U("0639 0645 0644 0627 0621") & "|" & U("0632 0628 0648 0646") & "|" & U("0632 0628 0627 0626 0646")
    d("ico_customer") = d("ico_customer") & "|" & U("0645 0634 062A 0631 064A") & "|" & U("0636 064A 0641")
    d("ico_employee") = "employee|staff|^emp|worker|personnel"
    d("ico_employee") = d("ico_employee") & "|" & U("0645 0648 0638 0641") & "|" & U("0639 0627 0645 0644") & "|" & U("0639 0645 0627 0644") & "|" & U("0643 0627 062F 0631")
    d("ico_product") = "product|item|sku|model|brand"
    d("ico_product") = d("ico_product") & "|" & U("0645 0646 062A 062C") & "|" & U("0635 0646 0641") & "|" & U("0627 0635 0646 0627 0641") & "|" & U("0645 0627 0631 0643 0647")
    d("ico_product") = d("ico_product") & "|" & U("0633 0644 0639 0647")
    d("ico_channel") = "channel|platform|^source|medium|website|online"
    d("ico_channel") = d("ico_channel") & "|" & U("0642 0646 0627 0647") & "|" & U("0645 0646 0635 0647") & "|" & U("0645 0635 062F 0631") & "|" & U("0648 0633 064A 0644 0647")
    d("ico_channel") = d("ico_channel") & "|" & U("0645 0648 0642 0639")
    d("ico_payment") = "payment|method|card|cash|wallet"
    d("ico_payment") = d("ico_payment") & "|" & U("062F 0641 0639") & "|" & U("0633 062F 0627 062F") & "|" & U("0628 0637 0627 0642 0647") & "|" & U("0646 0642 062F 064A")
    d("ico_payment") = d("ico_payment") & "|" & U("0645 062D 0641 0638 0647")
    d("ico_status") = "status|state|stage|phase"
    d("ico_status") = d("ico_status") & "|" & U("062D 0627 0644 0647") & "|" & U("0645 0631 062D 0644 0647")
    d("ico_gender") = "gender|^sex"
    d("ico_gender") = d("ico_gender") & "|" & U("062C 0646 0633") & "|" & U("0630 0643 0631") & "|" & U("0627 0646 062B 064A")
    d("ico_revenue") = "revenue|sales|sale|amount|turnover|income|value|total"
    d("ico_revenue") = d("ico_revenue") & "|" & U("0627 064A 0631 0627 062F") & "|" & U("0645 0628 064A 0639") & "|" & U("0645 0628 0644 063A") & "|" & U("0642 064A 0645 0647")
    d("ico_revenue") = d("ico_revenue") & "|" & U("062F 062E 0644") & "|" & U("0627 062C 0645 0627 0644 064A")
End Sub

' ==========================================================================
' THEME - palette of the activity or of the chosen colours (house design 7.11)
' ==========================================================================
Private Sub ApplyTheme()
    Dim k As String
    ReadDesign
    k = gAct
    If gColors = "slate" Or gColors = "navy" Or gColors = "graphite" Then k = gColors
    Select Case k
        Case "sales"
            C_HDARK = 3151626: C_BG = 16446190: C_PRIMARY = 12541727: C_PRIMARY_LT = 13731675
            C_ACCENT = 2401781: C_ACCENT_SOFT = 9097466: C_BAD = 4007639: C_BAD_LT = 7825379
            C_DN3 = 9346830: C_DN4 = 16199547: C_DN5 = 5970114: C_DN6 = 9399387: C_TINT = 16115677
            C_NODATA = 1707270: C_PANEL_TXT = 15850702
            HX_DARK = "#0A1730": HX_DEEP = "#123469": HX_PRIMARY = "#1F5FBF": HX_ACCENT = "#F5A524"
        Case "inventory"
            C_HDARK = 3021323: C_BG = 16315891: C_PRIMARY = 7949855: C_PRIMARY_LT = 10714971
            C_ACCENT = 2657522: C_ACCENT_SOFT = 9093368: C_BAD = 2832832: C_BAD_LT = 7042259
            C_DN3 = 9411882: C_DN4 = 11885454: C_DN5 = 6997225: C_DN6 = 9009772: C_TINT = 15459549
            C_NODATA = 1641990: C_PANEL_TXT = 14866638
            HX_DARK = "#0B1A2E": HX_DEEP = "#132F4C": HX_PRIMARY = "#1F4E79": HX_ACCENT = "#F28C28"
        Case "hr"
            C_HDARK = 2756114: C_BG = 16446196: C_PRIMARY = 12860763: C_PRIMARY_LT = 14054539
            C_ACCENT = 10926100: C_ACCENT_SOFT = 14476953: C_BAD = 3876004: C_BAD_LT = 7759551
            C_DN3 = 428752: C_DN4 = 10189536: C_DN5 = 8411709: C_DN6 = 2330219: C_TINT = 16179942
            C_NODATA = 1509386: C_PANEL_TXT = 15914203
            HX_DARK = "#120E2A": HX_DEEP = "#2F2168": HX_PRIMARY = "#5B3DC4": HX_ACCENT = "#14B8A6"
        Case "finance"
            C_HDARK = 2757126: C_BG = 16315892: C_PRIMARY = 6830623: C_PRIMARY_LT = 9333591
            C_ACCENT = 3649492: C_ACCENT_SOFT = 9098473: C_BAD = 3876004: C_BAD_LT = 7759551
            C_DN3 = 8879166: C_DN4 = 10050682: C_DN5 = 1082569: C_DN6 = 9399387: C_TINT = 15262173
            C_NODATA = 1509891: C_PANEL_TXT = 14603470
            HX_DARK = "#06122A": HX_DEEP = "#102243": HX_PRIMARY = "#1F3A68": HX_ACCENT = "#D4AF37"
        Case "projects"
            C_HDARK = 2562571: C_BG = 16381683: C_PRIMARY = 9924394: C_PRIMARY_LT = 11637599
            C_ACCENT = 6398708: C_ACCENT_SOFT = 10537208: C_BAD = 4733618: C_BAD_LT = 8353225
            C_DN3 = 9411882: C_DN4 = 9653354: C_DN5 = 6997225: C_DN6 = 11885454: C_TINT = 15722975
            C_NODATA = 1379846: C_PANEL_TXT = 15261648
            HX_DARK = "#0B1A27": HX_DEEP = "#173C54": HX_PRIMARY = "#2A6F97": HX_ACCENT = "#F4A261"
        Case "production"
            C_HDARK = 2236446: C_BG = 15199212: C_PRIMARY = 5258796: C_PRIMARY_LT = 8417633
            C_ACCENT = 1819390: C_ACCENT_SOFT = 9101567: C_BAD = 2832832: C_BAD_LT = 7042259
            C_DN3 = 1211040: C_DN4 = 7893867: C_DN5 = 9411882: C_DN6 = 11885454: C_TINT = 15065823
            C_NODATA = 1249808: C_PANEL_TXT = 14210513
            HX_DARK = "#1E2022": HX_DEEP = "#242C34": HX_PRIMARY = "#2C3E50": HX_ACCENT = "#FEC21B"
        Case "education"
            C_HDARK = 2626319: C_BG = 16446706: C_PRIMARY = 11882815: C_PRIMARY_LT = 13139055
            C_ACCENT = 10927872: C_ACCENT_SOFT = 14214796: C_BAD = 2631878: C_BAD_LT = 6842583
            C_DN3 = 428752: C_DN4 = 11355278: C_DN5 = 10189536: C_DN6 = 8411709: C_TINT = 16049634
            C_NODATA = 1444360: C_PANEL_TXT = 15718869
            HX_DARK = "#0F1328": HX_DEEP = "#222C60": HX_PRIMARY = "#3F51B5": HX_ACCENT = "#00BFA6"
        Case "healthcare"
            C_HDARK = 3353094: C_BG = 16250606: C_PRIMARY = 9141768: C_PRIMARY_LT = 11050566
            C_ACCENT = 7039999: C_ACCENT_SOFT = 11777023: C_BAD = 4733618: C_BAD_LT = 8353225
            C_DN3 = 1082569: C_DN4 = 14184250: C_DN5 = 9653354: C_DN6 = 3308846: C_TINT = 15658202
            C_NODATA = 1840899: C_PANEL_TXT = 15066057
            HX_DARK = "#062A33": HX_DEEP = "#074C56": HX_PRIMARY = "#087E8B": HX_ACCENT = "#FF6B6B"
        Case "marketing"
            C_HDARK = 2758166: C_BG = 15857403: C_PRIMARY = 5337063: C_PRIMARY_LT = 8164333
            C_ACCENT = 15780172: C_ACCENT_SOFT = 16113050: C_BAD = 10360757: C_BAD_LT = 12279243
            C_DN3 = 39633: C_DN4 = 11885454: C_DN5 = 9411882: C_DN6 = 8411709: C_TINT = 15067643
            C_NODATA = 1510412: C_PANEL_TXT = 14278650
            HX_DARK = "#16162A": HX_DEEP = "#6A3A3A": HX_PRIMARY = "#E76F51": HX_ACCENT = "#4CC9F0"
        Case "logistics"
            C_HDARK = 5918466: C_BG = 16184294: C_PRIMARY = 7892491: C_PRIMARY_LT = 10129992
            C_ACCENT = 3848180: C_ACCENT_SOFT = 9098488: C_BAD = 2832832: C_BAD_LT = 7042259
            C_DN3 = 11904274: C_DN4 = 10050682: C_DN5 = 10189536: C_DN6 = 8411709: C_TINT = 15460826
            C_NODATA = 3287809: C_PANEL_TXT = 14802889
            HX_DARK = "#024F5A": HX_DEEP = "#065B66": HX_PRIMARY = "#0B6E78": HX_ACCENT = "#F4B73A"
        Case "service"
            C_HDARK = 1969159: C_BG = 16446190: C_PRIMARY = 14042404: C_PRIMARY_LT = 14709851
            C_ACCENT = 14074648: C_ACCENT_SOFT = 15655823: C_BAD = 4007639: C_BAD_LT = 7825379
            C_DN3 = 428760: C_DN4 = 16199547: C_DN5 = 3308846: C_DN6 = 5970114: C_TINT = 16376798
            C_NODATA = 1050372: C_PANEL_TXT = 16176847
            HX_DARK = "#070C1E": HX_DEEP = "#132368": HX_PRIMARY = "#2445D6": HX_ACCENT = "#18C3D6"
        Case "realestate"
            C_HDARK = 1971989: C_BG = 15528436: C_PRIMARY = 935105: C_PRIMARY_LT = 4879312
            C_ACCENT = 2993910: C_ACCENT_SOFT = 8310520: C_BAD = 2499227: C_BAD_LT = 6775993
            C_DN3 = 8018285: C_DN4 = 10841930: C_DN5 = 9411882: C_DN6 = 3955340: C_TINT = 14410742
            C_NODATA = 1051916: C_PANEL_TXT = 13293297
            HX_DARK = "#15171E": HX_DEEP = "#5A2918": HX_PRIMARY = "#C1440E": HX_ACCENT = "#F6AE2D"
        Case "slate"
            C_HDARK = 2956047: C_BG = 16315891: C_PRIMARY = 7239183: C_PRIMARY_LT = 10199887
            C_ACCENT = 4102857: C_ACCENT_SOFT = 10540009: C_BAD = 3949748: C_BAD_LT = 7897040
            C_DN3 = 8350555: C_DN4 = 12891817: C_DN5 = 10062714: C_DN6 = 10142936: C_TINT = 15330011
            C_NODATA = 1642248: C_PANEL_TXT = 14672330
            HX_DARK = "#0F1B2D": HX_DEEP = "#0F3F47": HX_PRIMARY = "#0F766E": HX_ACCENT = "#C99A3E"
        Case "navy"
            C_HDARK = 3809035: C_BG = 16250356: C_PRIMARY = 6240798: C_PRIMARY_LT = 10122581
            C_ACCENT = 2597577: C_ACCENT_SOFT = 9164008: C_BAD = 3881890: C_BAD_LT = 7632071
            C_DN3 = 10783595: C_DN4 = 13418677: C_DN5 = 3832462: C_DN6 = 8023375: C_TINT = 15196637
            C_NODATA = 2101510: C_PANEL_TXT = 14472398
            HX_DARK = "#0B1F3A": HX_DEEP = "#132A49": HX_PRIMARY = "#1E3A5F": HX_ACCENT = "#C9A227"
        Case "graphite"
            C_HDARK = 2235420: C_BG = 16184564: C_PRIMARY = 15025743: C_PRIMARY_LT = 15631498
            C_ACCENT = 10528014: C_ACCENT_SOFT = 14672799: C_BAD = 5977297: C_BAD_LT = 9796837
            C_DN3 = 11510684: C_DN4 = 3910130: C_DN5 = 8417899: C_DN6 = 16561317: C_TINT = 16507877
            C_NODATA = 1249039: C_PANEL_TXT = 16373464
            HX_DARK = "#1C1C22": HX_DEEP = "#302D70": HX_PRIMARY = "#4F46E5": HX_ACCENT = "#0EA5A0"
        Case Else
            C_HDARK = 2827782: C_BG = 16185071: C_PRIMARY = 8420367: C_PRIMARY_LT = 10920783
            C_ACCENT = 5864191: C_ACCENT_SOFT = 11584255: C_BAD = 4733618: C_BAD_LT = 8353225
            C_DN3 = 1219289: C_DN4 = 12860763: C_DN5 = 8411709: C_DN6 = 10189536: C_TINT = 15526875
            C_NODATA = 1578243: C_PANEL_TXT = 14934730
            HX_DARK = "#06262B": HX_DEEP = "#0A484D": HX_PRIMARY = "#0F7C80": HX_ACCENT = "#FF7A59"
    End Select
    ' surfaces and inks of the classic styles; the Flagship design replaces the whole palette
    C_CARD = C_WHITE: C_INK = C_TEXT: C_INK2 = C_GREY: C_LINE = C_TINT
    C_SURF2 = C_CHIP: C_POS = C_GOOD: C_WARN = C_AMBER
    If gStyle = "flagship" Then FlagshipPalette
    ApplyFrame
End Sub

Private Sub FlagshipPalette()
    ' Executive palette (v4): calm neutrals of the night or day canvas, the chosen colour set, and a
    ' categorical series built from it (tints of the two main colours, a slate and a mute)
    Dim isDay As Boolean
    isDay = (gColors = "day")
    If isDay Then
        C_BG = RGB(244, 245, 248): C_CARD = RGB(255, 255, 254): C_SURF2 = RGB(241, 243, 247)
        C_LINE = RGB(228, 231, 237): C_INK = RGB(16, 24, 40): C_INK2 = RGB(102, 112, 133)
        C_BAD = RGB(196, 38, 70): C_BAD_LT = RGB(234, 140, 158)
        C_POS = RGB(4, 122, 86): C_WARN = RGB(174, 110, 6)
        C_HDARK = RGB(17, 24, 39)
    Else
        C_BG = RGB(11, 15, 25): C_CARD = RGB(19, 25, 39): C_SURF2 = RGB(28, 36, 54)
        C_LINE = RGB(39, 48, 69): C_INK = RGB(235, 238, 245): C_INK2 = RGB(141, 150, 171)
        C_BAD = RGB(241, 113, 129): C_BAD_LT = RGB(247, 170, 181)
        C_POS = RGB(62, 196, 145): C_WARN = RGB(234, 181, 86)
        C_HDARK = RGB(8, 11, 19)
    End If
    AccentRGB gAccent, isDay, C_PRIMARY, C_PRIMARY_LT, C_ACCENT
    If isDay Then C_ACCENT_SOFT = Mix(C_ACCENT, C_WHITE, 0.82) Else C_ACCENT_SOFT = Mix(C_ACCENT, C_WHITE, 0.45)
    ' series colours: the main colour, the accent, then distinct hues of the set (charts get variety)
    C_DN3 = FlagSeries(gAccent, isDay, 1)
    C_DN4 = FlagSeries(gAccent, isDay, 2)
    C_DN5 = FlagSeries(gAccent, isDay, 3)
    C_DN6 = FlagSeries(gAccent, isDay, 4)
    C_TINT = C_SURF2
    C_NODATA = C_INK2
    C_PANEL_TXT = C_INK2
    HX_DARK = HexOf(C_BG): HX_DEEP = HX_DARK: HX_PRIMARY = HexOf(C_PRIMARY): HX_ACCENT = HexOf(C_ACCENT)
End Sub

Private Function PalSwatch(ByVal k As String) As Variant
    ' five colours shown in the design gallery: dark, primary, accent, extra, bad
    Select Case k
        Case "sales": PalSwatch = Array(3151626, 12541727, 2401781, 9346830, 4007639)
        Case "inventory": PalSwatch = Array(3021323, 7949855, 2657522, 9411882, 2832832)
        Case "hr": PalSwatch = Array(2756114, 12860763, 10926100, 428752, 3876004)
        Case "finance": PalSwatch = Array(2757126, 6830623, 3649492, 8879166, 3876004)
        Case "projects": PalSwatch = Array(2562571, 9924394, 6398708, 9411882, 4733618)
        Case "production": PalSwatch = Array(2236446, 5258796, 1819390, 1211040, 2832832)
        Case "education": PalSwatch = Array(2626319, 11882815, 10927872, 428752, 2631878)
        Case "healthcare": PalSwatch = Array(3353094, 9141768, 7039999, 1082569, 4733618)
        Case "marketing": PalSwatch = Array(2758166, 5337063, 15780172, 39633, 10360757)
        Case "logistics": PalSwatch = Array(5918466, 7892491, 3848180, 11904274, 2832832)
        Case "service": PalSwatch = Array(1969159, 14042404, 14074648, 428760, 4007639)
        Case "realestate": PalSwatch = Array(1971989, 935105, 2993910, 8018285, 2499227)
        Case "general": PalSwatch = Array(2827782, 8420367, 5864191, 1219289, 4733618)
        Case "slate": PalSwatch = Array(2956047, 7239183, 4102857, 8350555, 3949748)
        Case "navy": PalSwatch = Array(3809035, 6240798, 2597577, 10783595, 3881890)
        Case "graphite": PalSwatch = Array(2235420, 15025743, 10528014, 11510684, 5977297)
        Case Else: PalSwatch = Array(C_HDARK, C_PRIMARY, C_ACCENT, C_DN3, C_BAD)
    End Select
End Function

Private Function HeroIcons() As Variant
    Select Case gAct
        Case "sales": HeroIcons = Array("bag", "cart", "moneybag", "receipt")
        Case "inventory": HeroIcons = Array("warehouse", "boxes", "cart", "box")
        Case "hr": HeroIcons = Array("people", "idcard", "briefcase", "trophy")
        Case "finance": HeroIcons = Array("wallet", "coin", "moneybag", "doc")
        Case "projects": HeroIcons = Array("clipboard", "calendar", "hourglass", "trophy")
        Case "production": HeroIcons = Array("factory", "boxes", "gear", "shield")
        Case "education": HeroIcons = Array("gradcap", "doc", "medal", "trophy")
        Case "healthcare": HeroIcons = Array("heart", "shield", "people", "calendar")
        Case "marketing": HeroIcons = Array("megaphone", "target", "chartup", "people")
        Case "logistics": HeroIcons = Array("truck", "boxes", "map", "hourglass")
        Case "service": HeroIcons = Array("headset", "bell", "usercheck", "hourglass")
        Case "realestate": HeroIcons = Array("house", "building", "coin", "map")
        Case Else: HeroIcons = Array("chartbars", "table", "search", "target")
    End Select
End Function

' ==========================================================================
' SVG ICONS (3D style) AND HEADER ILLUSTRATION
' ==========================================================================
Private Function IconSvg(ByVal svgName As String) As String
    Select Case svgName
        Case "alert": IconSvg = Svg_alert()
        Case "bag": IconSvg = Svg_bag()
        Case "bell": IconSvg = Svg_bell()
        Case "box": IconSvg = Svg_box()
        Case "boxes": IconSvg = Svg_boxes()
        Case "briefcase": IconSvg = Svg_briefcase()
        Case "building": IconSvg = Svg_building()
        Case "bulb": IconSvg = Svg_bulb()
        Case "cake": IconSvg = Svg_cake()
        Case "calendar": IconSvg = Svg_calendar()
        Case "cart": IconSvg = Svg_cart()
        Case "chartdown": IconSvg = Svg_chartdown()
        Case "chartup": IconSvg = Svg_chartup()
        Case "clipboard": IconSvg = Svg_clipboard()
        Case "coin": IconSvg = Svg_coin()
        Case "doc": IconSvg = Svg_doc()
        Case "exit": IconSvg = Svg_exit()
        Case "folder": IconSvg = Svg_folder()
        Case "gear": IconSvg = Svg_gear()
        Case "gradcap": IconSvg = Svg_gradcap()
        Case "headset": IconSvg = Svg_headset()
        Case "heart": IconSvg = Svg_heart()
        Case "hourglass": IconSvg = Svg_hourglass()
        Case "house": IconSvg = Svg_house()
        Case "idcard": IconSvg = Svg_idcard()
        Case "map": IconSvg = Svg_map()
        Case "medal": IconSvg = Svg_medal()
        Case "megaphone": IconSvg = Svg_megaphone()
        Case "moneybag": IconSvg = Svg_moneybag()
        Case "people": IconSvg = Svg_people()
        Case "percent": IconSvg = Svg_percent()
        Case "receipt": IconSvg = Svg_receipt()
        Case "refresh": IconSvg = Svg_refresh()
        Case "reset": IconSvg = Svg_reset()
        Case "search": IconSvg = Svg_search()
        Case "shield": IconSvg = Svg_shield()
        Case "store": IconSvg = Svg_store()
        Case "table": IconSvg = Svg_table()
        Case "tag": IconSvg = Svg_tag()
        Case "target": IconSvg = Svg_target()
        Case "trophy": IconSvg = Svg_trophy()
        Case "truck": IconSvg = Svg_truck()
        Case "usercheck": IconSvg = Svg_usercheck()
        Case "wallet": IconSvg = Svg_wallet()
        Case "warehouse": IconSvg = Svg_warehouse()
        Case "calculator": IconSvg = Svg_calculator()
        Case "cash": IconSvg = Svg_cash()
        Case "chartbars": IconSvg = Svg_chartbars()
        Case "checkcircle": IconSvg = Svg_checkcircle()
        Case "clock": IconSvg = Svg_clock()
        Case "eye": IconSvg = Svg_eye()
        Case "factory": IconSvg = Svg_factory()
        Case "globe": IconSvg = Svg_globe()
        Case "grid": IconSvg = Svg_grid()
        Case "key": IconSvg = Svg_key()
        Case "layers": IconSvg = Svg_layers()
        Case "pie": IconSvg = Svg_pie()
        Case "pill": IconSvg = Svg_pill()
        Case "pin": IconSvg = Svg_pin()
        Case "play": IconSvg = Svg_play()
        Case "star": IconSvg = Svg_star()
        Case "stethoscope": IconSvg = Svg_stethoscope()
        Case Else: IconSvg = Svg_chartup()
    End Select
End Function

Private Function Svg_alert() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='a' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFD36B'/>"
    s = s & "<stop offset='1' stop-color='#F29A1C'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32 7c2 0 3.5 1 4.5 2.8l20 35c2 3.6-.6 8.2-4.5 8.2h-40c-3.9"
    s = s & " 0-6.5-4.6-4.5-8.2l20-35C28.5 8 30 7 32 7z' fill='url(#a)'/>"
    s = s & "<rect x='29' y='20' width='6' height='18' rx='3' fill='#5A3A00'/>"
    s = s & "<circle cx='32' cy='45' r='3.5' fill='#5A3A00'/>"
    s = s & "<path d='M24 18l-8 14' stroke='#FFFFFF' stroke-width='3' stroke-linecap='round' opacity='0.5'/>"
    s = s & "</svg>"
    Svg_alert = s
End Function

Private Function Svg_bag() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FC4FF'/>"
    s = s & "<stop offset='1' stop-color='#2F7FE0'/></linearGradient>"
    s = s & "<linearGradient id='o' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFC46B'/>"
    s = s & "<stop offset='1' stop-color='#F08A1C'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M40 26v-6a6 6 0 0 1 12 0v6' stroke='#C96A1B' stroke-width='3' fill='none'/>"
    s = s & "<rect x='34' y='24' width='24' height='29' rx='4' fill='url(#o)'/>"
    s = s & "<path d='M18 22v-5a9 9 0 0 1 18 0v5' stroke='#1F5FBF' stroke-width='3.5' fill='none'/>"
    s = s & "<path d='M9 22h36l-2 33H11z' fill='url(#b)'/>"
    s = s & "<rect x='12' y='24' width='6' height='26' rx='3' fill='#FFFFFF' opacity='0.3'/></svg>"
    Svg_bag = s
End Function

Private Function Svg_bell() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='g' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE58A'/>"
    s = s & "<stop offset='1' stop-color='#E39A0A'/></linearGradient>"
    s = s & "<radialGradient id='k' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFE58A'/>"
    s = s & "<stop offset='1' stop-color='#C77F00'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32 8c-10 0-16 8-16 18v10l-5 8h42l-5-8V26c0-10-6-18-16-18z' fill='url(#g)'/>"
    s = s & "<rect x='9' y='43' width='46' height='6' rx='3' fill='#D98A00'/>"
    s = s & "<circle cx='32' cy='52' r='5' fill='url(#k)'/><circle cx='32' cy='7' r='3' fill='#D98A00'/>"
    s = s & "<path d='M22 30c0-7 3-11 7-13' stroke='#FFFFFF' stroke-width='3' fill='none'"
    s = s & " stroke-linecap='round' opacity='0.55'/></svg>"
    Svg_bell = s
End Function

Private Function Svg_box() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#E9C08E'/>"
    s = s & "<stop offset='1' stop-color='#C99561'/></linearGradient>"
    s = s & "<linearGradient id='l' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#D6A673'/>"
    s = s & "<stop offset='1' stop-color='#A8743F'/></linearGradient>"
    s = s & "<linearGradient id='r' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C08A55'/>"
    s = s & "<stop offset='1' stop-color='#8E5D2E'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32 8l22 10-22 10-22-10z' fill='url(#t)'/>"
    s = s & "<path d='M10 18l22 10v27L10 45z' fill='url(#l)'/>"
    s = s & "<path d='M54 18L32 28v27l22-10z' fill='url(#r)'/>"
    s = s & "<path d='M21 13l22 10v8l-6-3v-7L15 16z' fill='#8E5D2E' opacity='0.55'/>"
    s = s & "<rect x='15' y='33' width='9' height='6' rx='1' fill='#FFFFFF' opacity='0.5'/></svg>"
    Svg_box = s
End Function

Private Function Svg_boxes() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#E9C08E'/>"
    s = s & "<stop offset='1' stop-color='#C99561'/></linearGradient>"
    s = s & "<linearGradient id='l' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#D6A673'/>"
    s = s & "<stop offset='1' stop-color='#A8743F'/></linearGradient>"
    s = s & "<linearGradient id='r' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C08A55'/>"
    s = s & "<stop offset='1' stop-color='#8E5D2E'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M20 26l12 6v14l-12-6z' fill='url(#l)'/><path d='M44 26l-12 6v14l12-6z' fill='url(#r)'/>"
    s = s & "<path d='M32 20l12 6-12 6-12-6z' fill='url(#t)'/><path d='M8 40l12 6v12L8 52z' fill='url(#l)'/>"
    s = s & "<path d='M32 40l-12 6v12l12-6z' fill='url(#r)'/>"
    s = s & "<path d='M20 34l12 6-12 6-12-6z' fill='url(#t)'/><path d='M32 46l12 6v6l-12-6z' fill='url(#l)'/>"
    s = s & "<path d='M56 40l-12 6v12l12-6z' fill='url(#r)'/>"
    s = s & "<path d='M44 34l12 6-12 6-12-6z' fill='url(#t)'/>"
    s = s & "<path d='M32 46v6' stroke='#8E5D2E' stroke-width='0'/>"
    s = s & "<rect x='12' y='44' width='5' height='3' fill='#FFFFFF' opacity='0.5'/></svg>"
    Svg_boxes = s
End Function

Private Function Svg_briefcase() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#D9945A'/>"
    s = s & "<stop offset='1' stop-color='#8E4F22'/></linearGradient>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#A8693A'/>"
    s = s & "<stop offset='1' stop-color='#6B3A17'/></linearGradient>"
    s = s & "<linearGradient id='k' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE08A'/>"
    s = s & "<stop offset='1' stop-color='#D9A21C'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M24 18v-4a3 3 0 0 1 3-3h10a3 3 0 0 1 3 3v4' stroke='url(#t)' stroke-width='4'"
    s = s & " fill='none'/><rect x='7' y='18' width='50' height='36' rx='7' fill='url(#b)'/>"
    s = s & "<rect x='7' y='30' width='50' height='4' fill='#6B3A17' opacity='0.35'/>"
    s = s & "<rect x='27' y='27' width='10' height='9' rx='2' fill='url(#k)'/>"
    s = s & "<rect x='11' y='21' width='42' height='6' rx='3' fill='#FFFFFF' opacity='0.25'/></svg>"
    Svg_briefcase = s
End Function

Private Function Svg_building() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='a' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C9D6E8'/>"
    s = s & "<stop offset='1' stop-color='#7E93B3'/></linearGradient>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#AFC0DA'/>"
    s = s & "<stop offset='1' stop-color='#5F7699'/></linearGradient>"
    s = s & "<linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#9ED8FF'/>"
    s = s & "<stop offset='1' stop-color='#3A8EE6'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='23' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='10' y='10' width='28' height='45' rx='3' fill='url(#a)'/>"
    s = s & "<rect x='38' y='24' width='17' height='31' rx='2' fill='url(#b)'/><g fill='url(#w)'>"
    s = s & "<rect x='15' y='15' width='7' height='6' rx='1'/>"
    s = s & "<rect x='26' y='15' width='7' height='6' rx='1'/>"
    s = s & "<rect x='15' y='25' width='7' height='6' rx='1'/>"
    s = s & "<rect x='26' y='25' width='7' height='6' rx='1'/>"
    s = s & "<rect x='15' y='35' width='7' height='6' rx='1'/>"
    s = s & "<rect x='26' y='35' width='7' height='6' rx='1'/>"
    s = s & "<rect x='42' y='29' width='9' height='5' rx='1'/>"
    s = s & "<rect x='42' y='38' width='9' height='5' rx='1'/></g>"
    s = s & "<rect x='20' y='45' width='8' height='10' rx='1' fill='#3D5A80'/>"
    s = s & "<rect x='12' y='12' width='4' height='40' rx='2' fill='#FFFFFF' opacity='0.3'/></svg>"
    Svg_building = s
End Function

Private Function Svg_bulb() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='g' cx='0.4' cy='0.35' r='0.7'><stop offset='0' stop-color='#FFF6C2'/>"
    s = s & "<stop offset='1' stop-color='#FFC21A'/></radialGradient>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C9D1DC'/>"
    s = s & "<stop offset='1' stop-color='#7C8796'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='14' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32 6c-11 0-19 8-19 18 0 7 4 11 7 14 2 2 3 4 3 7h18c0-3 1-5 3-7 3-3 7-7 7-14"
    s = s & " 0-10-8-18-19-18z' fill='url(#g)'/>"
    s = s & "<rect x='23' y='45' width='18' height='5' rx='2' fill='url(#b)'/>"
    s = s & "<rect x='24' y='50' width='16' height='4' rx='2' fill='url(#b)'/>"
    s = s & "<path d='M27 37c0-6 2-9 5-12 3 3 5 6 5 12' stroke='#E08A00' stroke-width='2' fill='none'"
    s = s & " stroke-linecap='round'/><ellipse cx='25' cy='15' rx='5' ry='3.5' fill='#FFFFFF' opacity='0.7'/>"
    s = s & "</svg>"
    Svg_bulb = s
End Function

Private Function Svg_cake() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE3EC'/>"
    s = s & "<stop offset='1' stop-color='#F2A7C0'/></linearGradient>"
    s = s & "<linearGradient id='i' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#F3E3E9'/></linearGradient>"
    s = s & "<linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C9F0FF'/>"
    s = s & "<stop offset='1' stop-color='#4CC9F0'/></linearGradient>"
    s = s & "<linearGradient id='fl' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE58A'/>"
    s = s & "<stop offset='1' stop-color='#FF9F1C'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='10' y='30' width='44' height='24' rx='6' fill='url(#c)'/>"
    s = s & "<path d='M10 36c0-4 3-6 6-6h32c3 0 6 2 6 6 0 3-3 3-5 1s-4-2-5 0-4 3-6 0-4-2-6 0-4 3-6 0-4-2-5"
    s = s & " 0-5 2-6-1z' fill='url(#i)'/><rect x='30' y='17' width='4' height='13' rx='2' fill='url(#p)'/>"
    s = s & "<path d='M32 7c-4 4-4 7 0 9 4-2 4-5 0-9z' fill='url(#fl)'/>"
    s = s & "<circle cx='20' cy='45' r='2' fill='#E5484D'/><circle cx='32' cy='47' r='2' fill='#2FBF71'/>"
    s = s & "<circle cx='44' cy='45' r='2' fill='#2F6FD8'/>"
    s = s & "<rect x='14' y='32' width='14' height='3' rx='1.5' fill='#FFFFFF' opacity='0.6'/></svg>"
    Svg_cake = s
End Function

Private Function Svg_calendar() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DCE3EE'/></linearGradient>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient>"
    s = s & "<linearGradient id='r' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#E6E9EF'/>"
    s = s & "<stop offset='1' stop-color='#9AA4B2'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='23' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='8' y='12' width='48' height='43' rx='7' fill='url(#p)'/>"
    s = s & "<path d='M8 19a7 7 0 0 1 7-7h34a7 7 0 0 1 7 7v7H8z' fill='url(#t)'/><g fill='url(#r)'>"
    s = s & "<rect x='17' y='7' width='5' height='11' rx='2.5'/>"
    s = s & "<rect x='29.5' y='7' width='5' height='11' rx='2.5'/>"
    s = s & "<rect x='42' y='7' width='5' height='11' rx='2.5'/></g><g fill='#8C96A6'>"
    s = s & "<rect x='15' y='32' width='6' height='5' rx='1'/>"
    s = s & "<rect x='25' y='32' width='6' height='5' rx='1'/>"
    s = s & "<rect x='35' y='32' width='6' height='5' rx='1'/>"
    s = s & "<rect x='15' y='42' width='6' height='5' rx='1'/>"
    s = s & "<rect x='25' y='42' width='6' height='5' rx='1'/></g>"
    s = s & "<rect x='35' y='42' width='6' height='5' rx='1' fill='#2F6FD8'/>"
    s = s & "<rect x='12' y='14' width='30' height='4' rx='2' fill='#FFFFFF' opacity='0.35'/></svg>"
    Svg_calendar = s
End Function

Private Function Svg_cart() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FC4FF'/>"
    s = s & "<stop offset='1' stop-color='#2F7FE0'/></linearGradient>"
    s = s & "<radialGradient id='w' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#5A6478'/>"
    s = s & "<stop offset='1' stop-color='#262D3A'/></radialGradient>"
    s = s & "<linearGradient id='h' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFC46B'/>"
    s = s & "<stop offset='1' stop-color='#F08A1C'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M6 12h8l6 28h28l6-20H17' stroke='#3A4A63' stroke-width='4' fill='none'"
    s = s & " stroke-linecap='round' stroke-linejoin='round'/><path d='M18 22h35l-5 16H21z' fill='url(#c)'/>"
    s = s & "<rect x='24' y='14' width='12' height='10' rx='2' fill='url(#h)'/>"
    s = s & "<rect x='38' y='17' width='9' height='7' rx='2' fill='#2EC27E'/>"
    s = s & "<circle cx='24' cy='50' r='5' fill='url(#w)'/><circle cx='45' cy='50' r='5' fill='url(#w)'/>"
    s = s & "<rect x='21' y='25' width='22' height='3' rx='1.5' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_cart = s
End Function

Private Function Svg_chartdown() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DDE3EC'/></linearGradient>"
    s = s & "<linearGradient id='l' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='8' y='10' width='48' height='42' rx='7' fill='url(#c)'/>"
    s = s & "<path d='M15 22l11 9 9-6 14 13' stroke='url(#l)' stroke-width='5' fill='none'"
    s = s & " stroke-linecap='round' stroke-linejoin='round'/><path d='M51 32v10H41z' fill='#D93A3A'/>"
    s = s & "<rect x='12' y='13' width='30' height='4' rx='2' fill='#FFFFFF' opacity='0.8'/></svg>"
    Svg_chartdown = s
End Function

Private Function Svg_chartup() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DCE3EE'/></linearGradient>"
    s = s & "<linearGradient id='b1' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B49CFF'/>"
    s = s & "<stop offset='1' stop-color='#6A45D0'/></linearGradient>"
    s = s & "<linearGradient id='b2' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#6FE0CF'/>"
    s = s & "<stop offset='1' stop-color='#14937F'/></linearGradient>"
    s = s & "<linearGradient id='ar' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7EE08A'/>"
    s = s & "<stop offset='1' stop-color='#24A148'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='7' y='9' width='50' height='45' rx='7' fill='url(#p)'/>"
    s = s & "<rect x='14' y='36' width='8' height='12' rx='2' fill='url(#b1)'/>"
    s = s & "<rect x='26' y='29' width='8' height='19' rx='2' fill='url(#b2)'/>"
    s = s & "<rect x='38' y='22' width='8' height='26' rx='2' fill='url(#b1)'/>"
    s = s & "<path d='M13 30l12-9 8 5 14-11' stroke='url(#ar)' stroke-width='4' fill='none'"
    s = s & " stroke-linecap='round' stroke-linejoin='round'/><path d='M42 13h8v8z' fill='#24A148'/>"
    s = s & "<rect x='11' y='12' width='26' height='3' rx='1.5' fill='#FFFFFF' opacity='0.8'/></svg>"
    Svg_chartup = s
End Function

Private Function Svg_clipboard() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C98B5A'/>"
    s = s & "<stop offset='1' stop-color='#7A4A26'/></linearGradient>"
    s = s & "<linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#E2E8F0'/></linearGradient>"
    s = s & "<linearGradient id='k' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#9AA6B8'/>"
    s = s & "<stop offset='1' stop-color='#5A6478'/></linearGradient>"
    s = s & "<radialGradient id='g' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#7EE08A'/>"
    s = s & "<stop offset='1' stop-color='#24A148'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='21' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='12' y='10' width='38' height='46' rx='6' fill='url(#b)'/>"
    s = s & "<rect x='17' y='16' width='28' height='35' rx='2' fill='url(#p)'/>"
    s = s & "<rect x='23' y='6' width='16' height='9' rx='3' fill='url(#k)'/>"
    s = s & "<path d='M22 26h18M22 33h18M22 40h11' stroke='#7F8FA6' stroke-width='2.5'"
    s = s & " stroke-linecap='round'/><circle cx='45' cy='45' r='9' fill='url(#g)'/>"
    s = s & "<path d='M40.5 45l3 3 6-6' stroke='#FFFFFF' stroke-width='2.8' fill='none'"
    s = s & " stroke-linecap='round' stroke-linejoin='round'/>"
    s = s & "<rect x='15' y='13' width='5' height='34' rx='2.5' fill='#FFFFFF' opacity='0.18'/></svg>"
    Svg_clipboard = s
End Function

Private Function Svg_coin() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='c' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#FFE89A'/>"
    s = s & "<stop offset='1' stop-color='#E0A21C'/></radialGradient>"
    s = s & "<linearGradient id='e' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#D99A12'/>"
    s = s & "<stop offset='1' stop-color='#A8700A'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<ellipse cx='32' cy='34' rx='22' ry='22' fill='url(#e)'/>"
    s = s & "<circle cx='32' cy='31' r='22' fill='url(#c)'/>"
    s = s & "<circle cx='32' cy='31' r='16' fill='none' stroke='#C88A0E' stroke-width='2.5'/>"
    s = s & "<path d='M23 27h18l-9-6zM24 29h16v2H24zM25 32h3v8h-3zM30.5 32h3v8h-3zM36 32h3v8h-3zM23"
    s = s & " 41h18v2H23z' fill='#B07A0A'/>"
    s = s & "<ellipse cx='24' cy='19' rx='7' ry='3.5' fill='#FFFFFF' opacity='0.55'/></svg>"
    Svg_coin = s
End Function

Private Function Svg_doc() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#D9E0EA'/></linearGradient>"
    s = s & "<linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#E6EBF2'/>"
    s = s & "<stop offset='1' stop-color='#AEB8C6'/></linearGradient>"
    s = s & "<linearGradient id='l' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B49CFF'/>"
    s = s & "<stop offset='1' stop-color='#6A45D0'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M14 6h25l12 12v34a4 4 0 0 1-4 4H14a4 4 0 0 1-4-4V10a4 4 0 0 1 4-4z' fill='url(#p)'/>"
    s = s & "<path d='M39 6v10a2 2 0 0 0 2 2h10z' fill='url(#c)'/>"
    s = s & "<rect x='17' y='25' width='26' height='4' rx='2' fill='url(#l)'/>"
    s = s & "<rect x='17' y='33' width='26' height='4' rx='2' fill='#AEB8C6'/>"
    s = s & "<rect x='17' y='41' width='18' height='4' rx='2' fill='#AEB8C6'/>"
    s = s & "<rect x='14' y='9' width='4' height='38' rx='2' fill='#FFFFFF' opacity='0.8'/></svg>"
    Svg_doc = s
End Function

Private Function Svg_exit() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='d' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C98B5A'/>"
    s = s & "<stop offset='1' stop-color='#7A4A26'/></linearGradient>"
    s = s & "<linearGradient id='f' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#F2E3D0'/>"
    s = s & "<stop offset='1' stop-color='#CDB79C'/></linearGradient>"
    s = s & "<linearGradient id='a' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='10' y='8' width='30' height='47' rx='3' fill='url(#f)'/>"
    s = s & "<rect x='14' y='12' width='22' height='43' rx='2' fill='url(#d)'/>"
    s = s & "<circle cx='31' cy='34' r='2' fill='#F6C35B'/>"
    s = s & "<rect x='16' y='14' width='6' height='38' rx='2' fill='#FFFFFF' opacity='0.18'/>"
    s = s & "<path d='M38 33h12' stroke='#E5484D' stroke-width='6' stroke-linecap='round'/>"
    s = s & "<path d='M47 24l10 9-10 9z' fill='url(#a)'/></svg>"
    Svg_exit = s
End Function

Private Function Svg_folder() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#F7C948'/>"
    s = s & "<stop offset='1' stop-color='#D99A12'/></linearGradient>"
    s = s & "<linearGradient id='f' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE07A'/>"
    s = s & "<stop offset='1' stop-color='#F2B51C'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M7 16a4 4 0 0 1 4-4h13l5 5h24a4 4 0 0 1 4 4v29a4 4 0 0 1-4 4H11a4 4 0 0 1-4-4z'"
    s = s & " fill='url(#b)'/><rect x='12' y='19' width='38' height='12' rx='2' fill='#FFFFFF'/>"
    s = s & "<rect x='38' y='14' width='9' height='8' rx='2' fill='#2FBF71'/>"
    s = s & "<rect x='18' y='16' width='9' height='8' rx='2' fill='#E5484D'/>"
    s = s & "<path d='M7 27a4 4 0 0 1 4-4h42a4 4 0 0 1 4 4v23a4 4 0 0 1-4 4H11a4 4 0 0 1-4-4z'"
    s = s & " fill='url(#f)'/>"
    s = s & "<rect x='11' y='27' width='42' height='4' rx='2' fill='#FFFFFF' opacity='0.35'/></svg>"
    Svg_folder = s
End Function

Private Function Svg_gear() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='g' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#C9D3E0'/>"
    s = s & "<stop offset='1' stop-color='#5A6B82'/></radialGradient>"
    s = s & "<radialGradient id='h' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#3A4A63'/>"
    s = s & "<stop offset='1' stop-color='#1C2638'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M56.9 28.3 L56.9 33.7 L50.2 36.3 L48.7 40.1 L51.5 46.7 L47.7 50.5 L41.1 47.7 L37.3"
    s = s & " 49.2 L34.7 55.9 L29.3 55.9 L26.7 49.2 L22.9 47.7 L16.3 50.5 L12.5 46.7 L15.3 40.1 L13.8 36.3"
    s = s & " L7.1 33.7 L7.1 28.3 L13.8 25.7 L15.3 21.9 L12.5 15.3 L16.3 11.5 L22.9 14.3 L26.7 12.8 L29.3"
    s = s & " 6.1 L34.7 6.1 L37.3 12.8 L41.1 14.3 L47.7 11.5 L51.5 15.3 L48.7 21.9 L50.2 25.7z'"
    s = s & " fill='url(#g)'/><circle cx='32' cy='31' r='9' fill='url(#h)'/>"
    s = s & "<circle cx='32' cy='31' r='15' fill='none' stroke='#FFFFFF' stroke-opacity='0.25'"
    s = s & " stroke-width='2'/><ellipse cx='24' cy='19' rx='6' ry='3' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_gear = s
End Function

Private Function Svg_gradcap() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#4A5878'/>"
    s = s & "<stop offset='1' stop-color='#1C2638'/></linearGradient>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#3A4A63'/>"
    s = s & "<stop offset='1' stop-color='#151C2A'/></linearGradient>"
    s = s & "<linearGradient id='g' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE58A'/>"
    s = s & "<stop offset='1' stop-color='#D99A12'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M18 30v12c0 4 6 8 14 8s14-4 14-8V30z' fill='url(#b)'/>"
    s = s & "<path d='M3 26L32 13l29 13-29 13z' fill='url(#t)'/>"
    s = s & "<path d='M32 26l17 6v14' stroke='url(#g)' stroke-width='2.5' fill='none'/>"
    s = s & "<circle cx='49' cy='48' r='3.5' fill='url(#g)'/>"
    s = s & "<path d='M14 24l16-7' stroke='#FFFFFF' stroke-width='2.5' stroke-linecap='round'"
    s = s & " opacity='0.35'/></svg>"
    Svg_gradcap = s
End Function

Private Function Svg_headset() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#5A6B82'/>"
    s = s & "<stop offset='1' stop-color='#2A3446'/></linearGradient>"
    s = s & "<linearGradient id='e' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FC4FF'/>"
    s = s & "<stop offset='1' stop-color='#2F7FE0'/></linearGradient>"
    s = s & "<radialGradient id='m' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M14 34v-6a18 18 0 0 1 36 0v6' stroke='url(#b)' stroke-width='5' fill='none'"
    s = s & " stroke-linecap='round'/><rect x='8' y='30' width='13' height='19' rx='6' fill='url(#e)'/>"
    s = s & "<rect x='43' y='30' width='13' height='19' rx='6' fill='url(#e)'/>"
    s = s & "<path d='M49 48c0 5-5 8-12 8h-4' stroke='#2A3446' stroke-width='3' fill='none'"
    s = s & " stroke-linecap='round'/><circle cx='31' cy='56' r='3.5' fill='url(#m)'/>"
    s = s & "<rect x='11' y='33' width='4' height='12' rx='2' fill='#FFFFFF' opacity='0.4'/></svg>"
    Svg_headset = s
End Function

Private Function Svg_heart() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='h' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#FF9A9A'/>"
    s = s & "<stop offset='1' stop-color='#D62839'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32 54C18 44 7 35 7 23a12 12 0 0 1 25-6 12 12 0 0 1 25 6c0 12-11 21-25 31z'"
    s = s & " fill='url(#h)'/>"
    s = s & "<path d='M12 30h11l4-8 6 15 4-7h15' stroke='#FFFFFF' stroke-width='3' fill='none'"
    s = s & " stroke-linecap='round' stroke-linejoin='round'/>"
    s = s & "<ellipse cx='19' cy='19' rx='6' ry='3.5' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_heart = s
End Function

Private Function Svg_hourglass() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C08552'/>"
    s = s & "<stop offset='1' stop-color='#7A4A26'/></linearGradient>"
    s = s & "<linearGradient id='g' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#E8F4FF'/>"
    s = s & "<stop offset='1' stop-color='#A9CFF0'/></linearGradient>"
    s = s & "<linearGradient id='s' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFD36B'/>"
    s = s & "<stop offset='1' stop-color='#E79A1B'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='18' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='14' y='7' width='36' height='6' rx='3' fill='url(#w)'/>"
    s = s & "<rect x='14' y='51' width='36' height='6' rx='3' fill='url(#w)'/>"
    s = s & "<path d='M19 13h26c0 10-9 14-9 19s9 9 9 19H19c0-10 9-14 9-19s-9-9-9-19z' fill='url(#g)'"
    s = s & " opacity='0.9'/><path d='M23 17h18c-1 5-6 8-9 10-3-2-8-5-9-10z' fill='url(#s)'/>"
    s = s & "<path d='M22 49c2-6 7-8 10-8s8 2 10 8z' fill='url(#s)'/>"
    s = s & "<rect x='21' y='15' width='3' height='32' rx='1.5' fill='#FFFFFF' opacity='0.6'/></svg>"
    Svg_hourglass = s
End Function

Private Function Svg_house() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='r' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#C0392B'/></linearGradient>"
    s = s & "<linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFF6E8'/>"
    s = s & "<stop offset='1' stop-color='#E8D3B5'/></linearGradient>"
    s = s & "<linearGradient id='d' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C98B5A'/>"
    s = s & "<stop offset='1' stop-color='#7A4A26'/></linearGradient>"
    s = s & "<linearGradient id='g' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B9E3FF'/>"
    s = s & "<stop offset='1' stop-color='#5AA9E6'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M6 30L32 9l26 21-4 4L32 17 10 34z' fill='url(#r)'/>"
    s = s & "<path d='M13 31L32 16l19 15v24H13z' fill='url(#w)'/>"
    s = s & "<rect x='27' y='38' width='11' height='17' rx='2' fill='url(#d)'/>"
    s = s & "<rect x='17' y='35' width='8' height='8' rx='1.5' fill='url(#g)'/>"
    s = s & "<rect x='41' y='35' width='8' height='8' rx='1.5' fill='url(#g)'/>"
    s = s & "<circle cx='35.5' cy='47' r='1.2' fill='#F6C35B'/>"
    s = s & "<path d='M10 28l22-17' stroke='#FFFFFF' stroke-width='2.5' stroke-linecap='round'"
    s = s & " opacity='0.45'/></svg>"
    Svg_house = s
End Function

Private Function Svg_idcard() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DDE3EC'/></linearGradient>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B49CFF'/>"
    s = s & "<stop offset='1' stop-color='#6A45D0'/></linearGradient>"
    s = s & "<radialGradient id='h' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFDDBF'/>"
    s = s & "<stop offset='1' stop-color='#E9A574'/></radialGradient>"
    s = s & "<linearGradient id='cl' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='23' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='27' y='4' width='10' height='12' rx='2' fill='url(#cl)'/>"
    s = s & "<rect x='8' y='12' width='48' height='40' rx='6' fill='url(#c)'/>"
    s = s & "<path d='M8 18a6 6 0 0 1 6-6h36a6 6 0 0 1 6 6v4H8z' fill='url(#t)'/>"
    s = s & "<circle cx='22' cy='34' r='6' fill='url(#h)'/>"
    s = s & "<path d='M13 47c0-5 4-8 9-8s9 3 9 8z' fill='#6A45D0'/>"
    s = s & "<rect x='35' y='30' width='15' height='3.5' rx='1.7' fill='#9AA4B2'/>"
    s = s & "<rect x='35' y='37' width='11' height='3.5' rx='1.7' fill='#C3CAD5'/>"
    s = s & "<rect x='35' y='44' width='13' height='3.5' rx='1.7' fill='#C3CAD5'/>"
    s = s & "<rect x='12' y='14' width='26' height='3' rx='1.5' fill='#FFFFFF' opacity='0.4'/></svg>"
    Svg_idcard = s
End Function

Private Function Svg_map() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='m' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DDE6F0'/></linearGradient>"
    s = s & "<linearGradient id='g' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#8EE08A'/>"
    s = s & "<stop offset='1' stop-color='#3FA34D'/></linearGradient>"
    s = s & "<radialGradient id='p' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M8 16l15-6 18 6 15-6v38l-15 6-18-6-15 6z' fill='url(#m)'/>"
    s = s & "<path d='M23 10v38M41 16v38' stroke='#C3CEDC' stroke-width='1.5'/>"
    s = s & "<path d='M10 38c6-4 9 2 14-1s9-8 15-5 9 3 15-1v10l-13 5-18-6-13 5z' fill='url(#g)'"
    s = s & " opacity='0.85'/>"
    s = s & "<path d='M38 6c-6 0-10 4-10 10 0 7 10 16 10 16s10-9 10-16c0-6-4-10-10-10z' fill='url(#p)'/>"
    s = s & "<circle cx='38' cy='16' r='3.5' fill='#FFFFFF'/></svg>"
    Svg_map = s
End Function

Private Function Svg_medal() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='r1' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FF8A8A'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></linearGradient>"
    s = s & "<linearGradient id='r2' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient>"
    s = s & "<radialGradient id='g' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFE89A'/>"
    s = s & "<stop offset='1' stop-color='#D99A12'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='16' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M18 6h11l6 18h-11z' fill='url(#r1)'/><path d='M46 6H35l-6 18h11z' fill='url(#r2)'/>"
    s = s & "<circle cx='32' cy='38' r='16' fill='url(#g)'/>"
    s = s & "<circle cx='32' cy='38' r='11' fill='none' stroke='#B87A0A' stroke-width='2' opacity='0.6'/>"
    s = s & "<path d='M32 31l2.3 4.6 5 .7-3.6 3.5.9 5-4.6-2.4-4.6 2.4.9-5-3.6-3.5 5-.7z' fill='#FFF4C2'/>"
    s = s & "<ellipse cx='26' cy='30' rx='5' ry='2.5' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_medal = s
End Function

Private Function Svg_megaphone() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFC46B'/>"
    s = s & "<stop offset='1' stop-color='#F08A1C'/></linearGradient>"
    s = s & "<linearGradient id='m' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DDE3EC'/></linearGradient>"
    s = s & "<linearGradient id='h' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#5A6B82'/>"
    s = s & "<stop offset='1' stop-color='#2A3446'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M14 24l26-12v36L14 36z' fill='url(#c)'/>"
    s = s & "<rect x='6' y='23' width='10' height='14' rx='3' fill='url(#m)'/>"
    s = s & "<path d='M17 37l4 13h7l-4-12' fill='url(#h)'/>"
    s = s & "<rect x='39' y='10' width='6' height='40' rx='3' fill='#D9741A'/>"
    s = s & "<path d='M50 22c3 2 4 5 4 8s-1 6-4 8M54 16c5 4 7 9 7 14s-2 10-7 14' stroke='#14B8A6'"
    s = s & " stroke-width='3' fill='none' stroke-linecap='round'/>"
    s = s & "<path d='M18 25l18-8' stroke='#FFFFFF' stroke-width='2.5' stroke-linecap='round' opacity='0.5'/>"
    s = s & "</svg>"
    Svg_megaphone = s
End Function

Private Function Svg_moneybag() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='b' cx='0.35' cy='0.35' r='0.75'><stop offset='0' stop-color='#FFD08A'/>"
    s = s & "<stop offset='1' stop-color='#E8892B'/></radialGradient>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#F7B260'/>"
    s = s & "<stop offset='1' stop-color='#C96A1B'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M24 8h16l-4 9H28z' fill='url(#t)'/>"
    s = s & "<rect x='25' y='15' width='14' height='5' rx='2.5' fill='#B85D16'/>"
    s = s & "<path d='M28 20C14 24 9 36 10 45c1 7 8 10 22 10s21-3 22-10c1-9-4-21-18-25z' fill='url(#b)'/>"
    s = s & "<path d='M32 29v20M37 33c-1-2-3-3-5-3-3 0-5 2-5 4 0 5 10 3 10 8 0 2-2 4-5 4-2 0-4-1-5-3'"
    s = s & " stroke='#9A4A0E' stroke-width='3' fill='none' stroke-linecap='round'/>"
    s = s & "<ellipse cx='20' cy='33' rx='4' ry='7' fill='#FFFFFF' opacity='0.35'/></svg>"
    Svg_moneybag = s
End Function

Private Function Svg_people() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='h' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFDDBF'/>"
    s = s & "<stop offset='1' stop-color='#E9A574'/></radialGradient>"
    s = s & "<linearGradient id='b1' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient>"
    s = s & "<linearGradient id='b2' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B49CFF'/>"
    s = s & "<stop offset='1' stop-color='#6A45D0'/></linearGradient>"
    s = s & "<linearGradient id='b3' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#6FE0CF'/>"
    s = s & "<stop offset='1' stop-color='#14937F'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M6 52c0-9 5-15 12-15s12 6 12 15z' fill='url(#b2)'/>"
    s = s & "<circle cx='18' cy='29' r='7' fill='url(#h)'/>"
    s = s & "<path d='M34 52c0-9 5-15 12-15s12 6 12 15z' fill='url(#b3)'/>"
    s = s & "<circle cx='46' cy='29' r='7' fill='url(#h)'/>"
    s = s & "<path d='M17 55c0-11 7-18 15-18s15 7 15 18z' fill='url(#b1)'/>"
    s = s & "<circle cx='32' cy='25' r='9' fill='url(#h)'/>"
    s = s & "<ellipse cx='28.5' cy='21' rx='3.5' ry='2.2' fill='#FFFFFF' opacity='0.45'/>"
    s = s & "<path d='M22 46c2-4 5-6 8-6' stroke='#FFFFFF' stroke-width='2' fill='none'"
    s = s & " stroke-linecap='round' opacity='0.4'/></svg>"
    Svg_people = s
End Function

Private Function Svg_percent() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='c' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#9CC8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></radialGradient>"
    s = s & "<radialGradient id='r' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#E3ECFA'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='19' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<circle cx='32' cy='31' r='24' fill='url(#c)'/><circle cx='32' cy='31' r='18' fill='url(#r)'/>"
    s = s & "<path d='M24 40L40 22' stroke='#2F6FD8' stroke-width='4' stroke-linecap='round'/>"
    s = s & "<circle cx='25' cy='24' r='4' fill='#F4A62A'/><circle cx='39' cy='38' r='4' fill='#F4A62A'/>"
    s = s & "<ellipse cx='24' cy='15' rx='9' ry='4' fill='#FFFFFF' opacity='0.35'/></svg>"
    Svg_percent = s
End Function

Private Function Svg_receipt() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DCE3EE'/></linearGradient>"
    s = s & "<linearGradient id='l' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M14 6h36v48l-5-3-4 3-5-3-4 3-5-3-4 3-5-3-4 3z' fill='url(#p)'/>"
    s = s & "<rect x='20' y='15' width='24' height='4' rx='2' fill='url(#l)'/>"
    s = s & "<rect x='20' y='24' width='24' height='3' rx='1.5' fill='#AEB8C6'/>"
    s = s & "<rect x='20' y='31' width='18' height='3' rx='1.5' fill='#AEB8C6'/>"
    s = s & "<rect x='20' y='38' width='22' height='3' rx='1.5' fill='#AEB8C6'/>"
    s = s & "<rect x='16' y='8' width='4' height='40' rx='2' fill='#FFFFFF' opacity='0.8'/></svg>"
    Svg_receipt = s
End Function

Private Function Svg_refresh() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='a' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#6FE0CF'/>"
    s = s & "<stop offset='1' stop-color='#14937F'/></linearGradient>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B49CFF'/>"
    s = s & "<stop offset='1' stop-color='#6A45D0'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='18' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M50 26A19 19 0 0 0 15 20' stroke='url(#a)' stroke-width='7' fill='none'"
    s = s & " stroke-linecap='round'/><path d='M52 10v17H35z' fill='#14937F'/>"
    s = s & "<path d='M14 38a19 19 0 0 0 35 6' stroke='url(#b)' stroke-width='7' fill='none'"
    s = s & " stroke-linecap='round'/><path d='M12 54V37h17z' fill='#6A45D0'/></svg>"
    Svg_refresh = s
End Function

Private Function Svg_reset() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='f' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient>"
    s = s & "<radialGradient id='x' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M8 10h40L33 29v17l-10 6V29z' fill='url(#f)'/>"
    s = s & "<path d='M12 12h18' stroke='#FFFFFF' stroke-width='3' stroke-linecap='round' opacity='0.5'/>"
    s = s & "<circle cx='46' cy='44' r='11' fill='url(#x)'/>"
    s = s & "<path d='M41.5 39.5l9 9M50.5 39.5l-9 9' stroke='#FFFFFF' stroke-width='3'"
    s = s & " stroke-linecap='round'/></svg>"
    Svg_reset = s
End Function

Private Function Svg_search() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='gl' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#E6FBFF'/>"
    s = s & "<stop offset='1' stop-color='#5EC8F2'/></radialGradient>"
    s = s & "<linearGradient id='rim' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient>"
    s = s & "<linearGradient id='hd' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#9B6BD8'/>"
    s = s & "<stop offset='1' stop-color='#5B2A9E'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='18' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M38 40l13 13' stroke='url(#hd)' stroke-width='8' stroke-linecap='round'/>"
    s = s & "<circle cx='27' cy='27' r='18' fill='url(#rim)'/>"
    s = s & "<circle cx='27' cy='27' r='14' fill='url(#gl)'/>"
    s = s & "<ellipse cx='21' cy='20' rx='6' ry='3.5' fill='#FFFFFF' opacity='0.7'/></svg>"
    Svg_search = s
End Function

Private Function Svg_shield() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='s' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#6FE0CF'/>"
    s = s & "<stop offset='1' stop-color='#0F8F7E'/></linearGradient>"
    s = s & "<linearGradient id='i' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B4F2E8'/>"
    s = s & "<stop offset='1' stop-color='#4CC9B0'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='18' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32 6l21 8v15c0 13-9 22-21 27C20 51 11 42 11 29V14z' fill='url(#s)'/>"
    s = s & "<path d='M32 12l15 6v11c0 9-6 16-15 20-9-4-15-11-15-20V18z' fill='url(#i)' opacity='0.55'/>"
    s = s & "<path d='M23 31l6 6 12-13' stroke='#FFFFFF' stroke-width='4.5' fill='none'"
    s = s & " stroke-linecap='round' stroke-linejoin='round'/>"
    s = s & "<path d='M16 17l14-5' stroke='#FFFFFF' stroke-width='3' stroke-linecap='round' opacity='0.5'/>"
    s = s & "</svg>"
    Svg_shield = s
End Function

Private Function Svg_store() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DCE3EE'/></linearGradient>"
    s = s & "<linearGradient id='a' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></linearGradient>"
    s = s & "<linearGradient id='d' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='10' y='26' width='44' height='29' rx='3' fill='url(#w)'/>"
    s = s & "<path d='M8 14h48l-3 14H11z' fill='url(#a)'/>"
    s = s & "<path d='M14 14l-2 14M22 14l-1 14M30 14v14M38 14l1 14M46 14l2 14' stroke='#FFFFFF'"
    s = s & " stroke-width='3' opacity='0.7'/>"
    s = s & "<rect x='16' y='34' width='12' height='21' rx='1.5' fill='url(#d)'/>"
    s = s & "<rect x='33' y='34' width='15' height='11' rx='1.5' fill='#9ED8FF'/>"
    s = s & "<rect x='12' y='8' width='40' height='6' rx='2' fill='#B5303A'/></svg>"
    Svg_store = s
End Function

Private Function Svg_table() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DCE3EE'/></linearGradient>"
    s = s & "<linearGradient id='h' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#6FE0CF'/>"
    s = s & "<stop offset='1' stop-color='#14937F'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='24' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='7' y='10' width='50' height='44' rx='6' fill='url(#p)'/>"
    s = s & "<path d='M7 16a6 6 0 0 1 6-6h38a6 6 0 0 1 6 6v6H7z' fill='url(#h)'/><g fill='#C3CAD5'>"
    s = s & "<rect x='12' y='27' width='12' height='5' rx='1.5'/>"
    s = s & "<rect x='27' y='27' width='12' height='5' rx='1.5'/>"
    s = s & "<rect x='42' y='27' width='10' height='5' rx='1.5'/>"
    s = s & "<rect x='12' y='36' width='12' height='5' rx='1.5'/>"
    s = s & "<rect x='27' y='36' width='12' height='5' rx='1.5'/>"
    s = s & "<rect x='42' y='36' width='10' height='5' rx='1.5'/>"
    s = s & "<rect x='12' y='45' width='12' height='5' rx='1.5'/>"
    s = s & "<rect x='27' y='45' width='12' height='5' rx='1.5'/>"
    s = s & "<rect x='42' y='45' width='10' height='5' rx='1.5'/></g>"
    s = s & "<rect x='11' y='12' width='24' height='3' rx='1.5' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_table = s
End Function

Private Function Svg_tag() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFC46B'/>"
    s = s & "<stop offset='1' stop-color='#F08A1C'/></linearGradient>"
    s = s & "<radialGradient id='h' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#E6E6E6'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M8 30l22-22h20a4 4 0 0 1 4 4v20L32 54a4 4 0 0 1-6 0L8 36a4 4 0 0 1 0-6z'"
    s = s & " fill='url(#t)'/><circle cx='43' cy='19' r='5' fill='url(#h)'/>"
    s = s & "<path d='M22 34l10-10M26 40l12-12' stroke='#FFFFFF' stroke-width='3' stroke-linecap='round'"
    s = s & " opacity='0.6'/></svg>"
    Svg_tag = s
End Function

Private Function Svg_target() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='o' cx='0.4' cy='0.35' r='0.75'><stop offset='0' stop-color='#FF8A8A'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></radialGradient>"
    s = s & "<radialGradient id='w' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#E9E9EF'/></radialGradient>"
    s = s & "<linearGradient id='d' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<circle cx='30' cy='34' r='22' fill='url(#o)'/><circle cx='30' cy='34' r='16' fill='url(#w)'/>"
    s = s & "<circle cx='30' cy='34' r='10' fill='url(#o)'/><circle cx='30' cy='34' r='4.5' fill='url(#w)'/>"
    s = s & "<path d='M31 33L50 14' stroke='#3A4A63' stroke-width='3' stroke-linecap='round'/>"
    s = s & "<path d='M47 9l9-2-2 9-6 1z' fill='url(#d)'/>"
    s = s & "<ellipse cx='22' cy='22' rx='6' ry='3' fill='#FFFFFF' opacity='0.4'/></svg>"
    Svg_target = s
End Function

Private Function Svg_trophy() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='g' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE58A'/>"
    s = s & "<stop offset='1' stop-color='#D99A12'/></linearGradient>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#8A5A3C'/>"
    s = s & "<stop offset='1' stop-color='#4E2F1C'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='16' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M18 12h28v10c0 9-6 15-14 15s-14-6-14-15z' fill='url(#g)'/>"
    s = s & "<path d='M18 15h-7c0 8 4 12 9 13M46 15h7c0 8-4 12-9 13' stroke='#E0A21C' stroke-width='3.5'"
    s = s & " fill='none'/><rect x='29' y='36' width='6' height='8' fill='#D99A12'/>"
    s = s & "<rect x='20' y='44' width='24' height='10' rx='3' fill='url(#b)'/>"
    s = s & "<rect x='26' y='47' width='12' height='4' rx='1' fill='#F2C14E'/>"
    s = s & "<rect x='22' y='14' width='5' height='17' rx='2.5' fill='#FFFFFF' opacity='0.5'/></svg>"
    Svg_trophy = s
End Function

Private Function Svg_truck() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FC4FF'/>"
    s = s & "<stop offset='1' stop-color='#2F7FE0'/></linearGradient>"
    s = s & "<linearGradient id='k' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFC46B'/>"
    s = s & "<stop offset='1' stop-color='#F08A1C'/></linearGradient>"
    s = s & "<linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#E6F4FF'/>"
    s = s & "<stop offset='1' stop-color='#A9D2F5'/></linearGradient>"
    s = s & "<radialGradient id='t' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#5A6478'/>"
    s = s & "<stop offset='1' stop-color='#262D3A'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='25' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='5' y='16' width='33' height='27' rx='3' fill='url(#c)'/>"
    s = s & "<path d='M38 24h10l8 10v9H38z' fill='url(#k)'/><path d='M41 27h6l5 7H41z' fill='url(#w)'/>"
    s = s & "<rect x='5' y='41' width='51' height='5' rx='2' fill='#3A4A63'/>"
    s = s & "<circle cx='16' cy='47' r='6' fill='url(#t)'/><circle cx='46' cy='47' r='6' fill='url(#t)'/>"
    s = s & "<circle cx='16' cy='47' r='2.2' fill='#C9D3E0'/><circle cx='46' cy='47' r='2.2' fill='#C9D3E0'/>"
    s = s & "<rect x='8' y='19' width='27' height='5' rx='2.5' fill='#FFFFFF' opacity='0.35'/></svg>"
    Svg_truck = s
End Function

Private Function Svg_usercheck() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<radialGradient id='h' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFDDBF'/>"
    s = s & "<stop offset='1' stop-color='#E9A574'/></radialGradient>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient>"
    s = s & "<radialGradient id='g' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#7EE08A'/>"
    s = s & "<stop offset='1' stop-color='#24A148'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='19' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M9 55c0-12 8-20 18-20s18 8 18 20z' fill='url(#b)'/>"
    s = s & "<circle cx='27' cy='22' r='10' fill='url(#h)'/>"
    s = s & "<ellipse cx='23' cy='18' rx='4' ry='2.5' fill='#FFFFFF' opacity='0.45'/>"
    s = s & "<circle cx='46' cy='42' r='11' fill='url(#g)'/>"
    s = s & "<path d='M40.5 42.5l4 4 7-8' stroke='#FFFFFF' stroke-width='3.2' fill='none'"
    s = s & " stroke-linecap='round' stroke-linejoin='round'/>"
    s = s & "<ellipse cx='42.5' cy='36.5' rx='4' ry='2' fill='#FFFFFF' opacity='0.4'/></svg>"
    Svg_usercheck = s
End Function

Private Function Svg_wallet() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#3FBF7F'/>"
    s = s & "<stop offset='1' stop-color='#13794A'/></linearGradient>"
    s = s & "<linearGradient id='f' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#2FA56B'/>"
    s = s & "<stop offset='1' stop-color='#0E5C38'/></linearGradient>"
    s = s & "<radialGradient id='c' cx='0.35' cy='0.3' r='0.75'><stop offset='0' stop-color='#FFE58A'/>"
    s = s & "<stop offset='1' stop-color='#D99A12'/></radialGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='23' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='7' y='18' width='50' height='34' rx='7' fill='url(#w)'/>"
    s = s & "<path d='M7 24c0-6 4-10 10-10h28l4 6H7z' fill='url(#f)'/>"
    s = s & "<rect x='38' y='29' width='19' height='13' rx='4' fill='url(#f)'/>"
    s = s & "<circle cx='45' cy='35.5' r='3.5' fill='url(#c)'/>"
    s = s & "<rect x='11' y='22' width='24' height='4' rx='2' fill='#FFFFFF' opacity='0.3'/></svg>"
    Svg_wallet = s
End Function

Private Function Svg_warehouse() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs>"
    s = s & "<linearGradient id='r' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FF8A80'/>"
    s = s & "<stop offset='1' stop-color='#C0392B'/></linearGradient>"
    s = s & "<linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#D5DCE6'/></linearGradient>"
    s = s & "<linearGradient id='d' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#8C96A6'/>"
    s = s & "<stop offset='1' stop-color='#5A6478'/></linearGradient>"
    s = s & "<linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#E9C08E'/>"
    s = s & "<stop offset='1' stop-color='#B88552'/></linearGradient></defs>"
    s = s & "<ellipse cx='32' cy='57' rx='25' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M5 26L32 10l27 16v4H5z' fill='url(#r)'/>"
    s = s & "<rect x='9' y='28' width='46' height='27' fill='url(#w)'/>"
    s = s & "<rect x='19' y='34' width='26' height='21' fill='url(#d)'/>"
    s = s & "<path d='M19 39h26M19 44h26M19 49h26' stroke='#47505F' stroke-width='1.5'/>"
    s = s & "<rect x='12' y='44' width='9' height='9' rx='1' fill='url(#b)'/>"
    s = s & "<rect x='45' y='46' width='8' height='8' rx='1' fill='url(#b)'/>"
    s = s & "<path d='M10 25l22-12' stroke='#FFFFFF' stroke-width='2.5' stroke-linecap='round'"
    s = s & " opacity='0.5'/></svg>"
    Svg_warehouse = s
End Function

' ---- v4 3D icons: places, time, ratings, health, production, real estate, money ----
Private Function Svg_pin() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><radialGradient id='a' cx='0.35' cy='0.3' r='0.85'><stop offset='0' stop-color='#FF8A7A'/>"
    s = s & "<stop offset='1' stop-color='#E0362C'/></radialGradient><radialGradient id='b' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#E6E9F0'/></radialGradient></defs><ellipse cx='32' cy='57' rx='13' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32 5c-10.5 0-19 7.8-19 18 0 14 19 32 19 32s19-18 19-32C51 12.8 42.5 5 32 5z' fill='url(#a)'/><circle cx='32' cy='23' r='7.5' fill='url(#b)'/>"
    s = s & "<ellipse cx='25' cy='13' rx='5' ry='2.6' fill='#FFFFFF' opacity='0.5'/></svg>"
    Svg_pin = s
End Function
Private Function Svg_globe() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><radialGradient id='s' cx='0.35' cy='0.3' r='0.85'><stop offset='0' stop-color='#8FD8FF'/>"
    s = s & "<stop offset='1' stop-color='#1F6BD6'/></radialGradient><linearGradient id='g' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#9BE89B'/>"
    s = s & "<stop offset='1' stop-color='#2E9E4E'/></linearGradient></defs><ellipse cx='32' cy='57' rx='19' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<circle cx='32' cy='31' r='22' fill='url(#s)'/><g fill='url(#g)'><path d='M17 22c3-5 9-7 13-5s2 6-1 8-2 6-6 7-6-1-7-4 0-4 1-6z'/>"
    s = s & "<path d='M35 30c4-2 9-1 11 2s1 8-2 11-7 3-8 0 0-5-2-7 0-5 1-6z'/><path d='M38 13c3-1 7 0 9 3s-1 4-4 4-6-4-5-7z'/></g>"
    s = s & "<g fill='none' stroke='#FFFFFF' stroke-opacity='0.35' stroke-width='1.2'><ellipse cx='32' cy='31' rx='9' ry='22'/><path d='M10 31h44M13 20h38M13 42h38'/></g>"
    s = s & "<ellipse cx='23' cy='18' rx='7' ry='3.5' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_globe = s
End Function
Private Function Svg_star() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><radialGradient id='a' cx='0.4' cy='0.3' r='0.8'><stop offset='0' stop-color='#FFE89A'/>"
    s = s & "<stop offset='1' stop-color='#F2A20C'/></radialGradient></defs><ellipse cx='32' cy='57' rx='19' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M32.0 10.0L37.9 24.9L53.9 25.9L41.5 36.1L45.5 51.6L32.0 43.0L18.5 51.6L22.5 36.1L10.1 25.9L26.1 24.9z' fill='#C77E06' stroke='#C77E06' stroke-width='3' stroke-linejoin='round'/>"
    s = s & "<path d='M32.0 7.5L37.9 22.4L53.9 23.4L41.5 33.6L45.5 49.1L32.0 40.5L18.5 49.1L22.5 33.6L10.1 23.4L26.1 22.4z' fill='url(#a)' stroke='#F6B732' stroke-width='3' stroke-linejoin='round'/>"
    s = s & "<ellipse cx='26' cy='22' rx='5' ry='2.5' fill='#FFFFFF' opacity='0.55'/></svg>"
    Svg_star = s
End Function
Private Function Svg_clock() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='r' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient><radialGradient id='f' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#E3E8F0'/></radialGradient></defs><ellipse cx='32' cy='57' rx='19' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<circle cx='32' cy='33' r='22' fill='#2457B5'/><circle cx='32' cy='31' r='22' fill='url(#r)'/><circle cx='32' cy='31' r='17' fill='url(#f)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(0 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(30 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(60 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(90 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(120 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(150 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(180 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(210 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(240 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(270 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(300 32 31)'/>"
    s = s & "<rect x='31' y='12.5' width='2' height='4' rx='1' fill='#8C96A6' transform='rotate(330 32 31)'/><path d='M32 31V19' stroke='#2E3A4D' stroke-width='3' stroke-linecap='round'/>"
    s = s & "<path d='M32 31l8 5' stroke='#F05A4A' stroke-width='2.5' stroke-linecap='round'/><circle cx='32' cy='31' r='2.6' fill='#2E3A4D'/>"
    s = s & "<ellipse cx='24' cy='17' rx='6' ry='2.6' fill='#FFFFFF' opacity='0.5'/></svg>"
    Svg_clock = s
End Function
Private Function Svg_pie() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='b' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#8CC0FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient><linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FE6D4'/>"
    s = s & "<stop offset='1' stop-color='#14937F'/></linearGradient><linearGradient id='o' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFC27A'/>"
    s = s & "<stop offset='1' stop-color='#F07F16'/></linearGradient></defs><ellipse cx='32' cy='57' rx='20' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M30.0 35.0L43.5 18.9A21 21 0 1 1 11.8 45.5z' fill='#2350A8'/><path d='M30.0 35.0L11.8 45.5A21 21 0 0 1 22.8 15.3z' fill='#0F7A69'/>"
    s = s & "<path d='M30.69459271066772 31.060768987951167L23.5 11.3A21 21 0 0 1 44.2 15.0z' fill='#C2620E'/><path d='M30.0 31.0L43.5 14.9A21 21 0 1 1 11.8 41.5z' fill='url(#b)'/>"
    s = s & "<path d='M30.0 31.0L11.8 41.5A21 21 0 0 1 22.8 11.3z' fill='url(#t)'/><path d='M30.69459271066772 27.060768987951167L23.5 7.3A21 21 0 0 1 44.2 11.0z' fill='url(#o)'/>"
    s = s & "<ellipse cx='24' cy='20' rx='6' ry='2.6' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_pie = s
End Function
Private Function Svg_layers() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='v' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C2AEFF'/>"
    s = s & "<stop offset='1' stop-color='#7A55E0'/></linearGradient><linearGradient id='u' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#8CC0FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient><linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FE6D4'/>"
    s = s & "<stop offset='1' stop-color='#14937F'/></linearGradient></defs><ellipse cx='32' cy='57' rx='21' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M10 42l22 11 22-11v4l-22 11-22-11z' fill='#0F7A69'/><path d='M32 31l22 11-22 11-22-11z' fill='url(#w)'/><path d='M10 32l22 11 22-11v4l-22 11-22-11z' fill='#2350A8'/>"
    s = s & "<path d='M32 21l22 11-22 11-22-11z' fill='url(#u)'/><path d='M10 22l22 11 22-11v4l-22 11-22-11z' fill='#5B3BBF'/><path d='M32 11l22 11-22 11-22-11z' fill='url(#v)'/>"
    s = s & "<ellipse cx='28' cy='16' rx='6' ry='2.2' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_layers = s
End Function
Private Function Svg_calculator() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='a' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#5E6E86'/>"
    s = s & "<stop offset='1' stop-color='#2B3648'/></linearGradient><linearGradient id='s' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B8F5E4'/>"
    s = s & "<stop offset='1' stop-color='#5CD6B6'/></linearGradient></defs><ellipse cx='32' cy='57' rx='18' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='12' y='7' width='40' height='49' rx='7' fill='#222B3A'/><rect x='12' y='5' width='40' height='49' rx='7' fill='url(#a)'/>"
    s = s & "<rect x='16' y='10' width='32' height='14' rx='3' fill='url(#s)'/><rect x='30' y='15' width='14' height='4' rx='1' fill='#1E6E5B' opacity='0.55'/>"
    s = s & "<rect x='16' y='30' width='7' height='6' rx='1.6' fill='#E7ECF3'/><rect x='25' y='30' width='7' height='6' rx='1.6' fill='#E7ECF3'/>"
    s = s & "<rect x='34' y='30' width='7' height='6' rx='1.6' fill='#E7ECF3'/><rect x='43' y='30' width='7' height='6' rx='1.6' fill='#E7ECF3'/>"
    s = s & "<rect x='16' y='38' width='7' height='6' rx='1.6' fill='#E7ECF3'/><rect x='25' y='38' width='7' height='6' rx='1.6' fill='#E7ECF3'/>"
    s = s & "<rect x='34' y='38' width='7' height='6' rx='1.6' fill='#E7ECF3'/><rect x='43' y='38' width='7' height='6' rx='1.6' fill='#FF9A3C'/>"
    s = s & "<rect x='16' y='46' width='7' height='6' rx='1.6' fill='#E7ECF3'/><rect x='25' y='46' width='7' height='6' rx='1.6' fill='#E7ECF3'/>"
    s = s & "<rect x='34' y='46' width='7' height='6' rx='1.6' fill='#E7ECF3'/><rect x='43' y='46' width='7' height='6' rx='1.6' fill='#FF9A3C'/>"
    s = s & "<ellipse cx='22' cy='8' rx='6' ry='1.6' fill='#FFFFFF' opacity='0.35'/></svg>"
    Svg_calculator = s
End Function
Private Function Svg_factory() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='w' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#AFC3DB'/>"
    s = s & "<stop offset='1' stop-color='#5F7896'/></linearGradient><linearGradient id='r' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#7FB8FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient><linearGradient id='c' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#D9DEE7'/>"
    s = s & "<stop offset='1' stop-color='#8A96A8'/></linearGradient></defs><ellipse cx='32' cy='57' rx='23' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='42' y='8' width='7' height='22' rx='1.5' fill='url(#c)'/><g fill='#DDE3EC' opacity='0.9'><circle cx='46' cy='6' r='3'/><circle cx='51' cy='3.5' r='2.2'/></g>"
    s = s & "<path d='M8 55V30l12-8v8l12-8v8l12-8v33z' fill='url(#w)'/><path d='M44 22h12v33H44z' fill='url(#r)'/><g fill='#FFD45C'><rect x='12' y='38' width='6' height='6' rx='1'/>"
    s = s & "<rect x='22' y='38' width='6' height='6' rx='1'/><rect x='32' y='38' width='6' height='6' rx='1'/></g><rect x='47' y='42' width='6' height='13' rx='1' fill='#1F4FA3'/></svg>"
    Svg_factory = s
End Function
Private Function Svg_stethoscope() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><radialGradient id='m' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#F4F7FB'/>"
    s = s & "<stop offset='1' stop-color='#9AA6B6'/></radialGradient><radialGradient id='n' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#8CC0FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></radialGradient></defs><ellipse cx='32' cy='57' rx='18' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M19 9v13a11 11 0 0 0 22 0V9' fill='none' stroke='#3D5AA8' stroke-width='4.5' stroke-linecap='round'/>"
    s = s & "<path d='M30 33v6a10 10 0 0 0 20 0v-5' fill='none' stroke='#3D5AA8' stroke-width='4.5' stroke-linecap='round'/><circle cx='19' cy='8' r='3.2' fill='#2E3A4D'/>"
    s = s & "<circle cx='41' cy='8' r='3.2' fill='#2E3A4D'/><circle cx='50' cy='29' r='8' fill='url(#m)'/><circle cx='50' cy='29' r='4.5' fill='url(#n)'/>"
    s = s & "<ellipse cx='47' cy='25' rx='2.6' ry='1.4' fill='#FFFFFF' opacity='0.6'/></svg>"
    Svg_stethoscope = s
End Function
Private Function Svg_pill() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='r' x1='0' y1='0' x2='0' y2='1'><stop offset='0' stop-color='#FF8A8A'/>"
    s = s & "<stop offset='1' stop-color='#D93A3A'/></linearGradient><linearGradient id='w' x1='0' y1='0' x2='0' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#D9DFE8'/></linearGradient><radialGradient id='t' cx='0.35' cy='0.3' r='0.8'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#C9D2DE'/></radialGradient></defs><ellipse cx='32' cy='57' rx='21' ry='3.5' fill='#000000' opacity='0.16'/><g transform='rotate(-35 30 30)'>"
    s = s & "<path d='M21 21h10v19H21a9.5 9.5 0 0 1 0-19z' fill='url(#r)'/><path d='M31 21h10a9.5 9.5 0 0 1 0 19H31z' fill='url(#w)'/>"
    s = s & "<rect x='16' y='24' width='26' height='3' rx='1.5' fill='#FFFFFF' opacity='0.45'/></g><ellipse cx='47' cy='46' rx='9' ry='4' fill='#AEB8C6'/>"
    s = s & "<ellipse cx='47' cy='44' rx='9' ry='4.5' fill='url(#t)'/><path d='M41 44h12' stroke='#AEB8C6' stroke-width='1.2'/></svg>"
    Svg_pill = s
End Function
Private Function Svg_key() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='k' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFE08A'/>"
    s = s & "<stop offset='1' stop-color='#E09A12'/></linearGradient><linearGradient id='d' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#C8860A'/>"
    s = s & "<stop offset='1' stop-color='#9A6406'/></linearGradient></defs><ellipse cx='32' cy='57' rx='18' ry='3.5' fill='#000000' opacity='0.16'/><g transform='rotate(-30 32 31)'>"
    s = s & "<path d='M30 25h24v7H30z' fill='url(#d)' transform='translate(0 2)'/>"
    s = s & "<path fill-rule='evenodd' d='M20 15a13 13 0 1 1 0 26 13 13 0 0 1 0-26zm0 8a5 5 0 1 0 0 10 5 5 0 0 0 0-10z' fill='#B97A08' transform='translate(0 2)'/>"
    s = s & "<path fill-rule='evenodd' d='M20 15a13 13 0 1 1 0 26 13 13 0 0 1 0-26zm0 8a5 5 0 1 0 0 10 5 5 0 0 0 0-10z' fill='url(#k)'/>"
    s = s & "<path d='M31 25h24v6H31zM46 31h4v7h-4zM52 31h3v5h-3z' fill='url(#k)'/><ellipse cx='15' cy='20' rx='4' ry='2' fill='#FFFFFF' opacity='0.55'/></g></svg>"
    Svg_key = s
End Function
Private Function Svg_eye() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><radialGradient id='w' cx='0.5' cy='0.4' r='0.7'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DCE3EE'/></radialGradient><radialGradient id='i' cx='0.4' cy='0.35' r='0.75'><stop offset='0' stop-color='#8CC6FF'/>"
    s = s & "<stop offset='1' stop-color='#1F5FC8'/></radialGradient></defs><ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M5 33c6-11 16-17 27-17s21 6 27 17c-6 11-16 17-27 17S11 44 5 33z' fill='#AAB6C8'/><path d='M5 31c6-11 16-17 27-17s21 6 27 17c-6 11-16 17-27 17S11 42 5 31z' fill='url(#w)'/>"
    s = s & "<circle cx='32' cy='31' r='11' fill='url(#i)'/><circle cx='32' cy='31' r='5' fill='#16213A'/><circle cx='36' cy='27' r='2.6' fill='#FFFFFF'/></svg>"
    Svg_eye = s
End Function
Private Function Svg_checkcircle() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><radialGradient id='g' cx='0.35' cy='0.3' r='0.85'><stop offset='0' stop-color='#86EBB0'/>"
    s = s & "<stop offset='1' stop-color='#13A05A'/></radialGradient></defs><ellipse cx='32' cy='57' rx='19' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<circle cx='32' cy='33' r='22' fill='#0E7D45'/><circle cx='32' cy='31' r='22' fill='url(#g)'/>"
    s = s & "<path d='M21 31.5l7.5 7.5L44 23.5' fill='none' stroke='#FFFFFF' stroke-width='5' stroke-linecap='round' stroke-linejoin='round'/>"
    s = s & "<ellipse cx='24' cy='18' rx='7' ry='3' fill='#FFFFFF' opacity='0.45'/></svg>"
    Svg_checkcircle = s
End Function
Private Function Svg_grid() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='p' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#DCE3EE'/></linearGradient></defs><ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<rect x='6' y='8' width='52' height='50' rx='9' fill='#B7C1D0'/><rect x='6' y='6' width='52' height='50' rx='9' fill='url(#p)'/>"
    s = s & "<rect x='11' y='11' width='12.5' height='12.5' rx='3' fill='#DCE9FF'/><rect x='26' y='11' width='12.5' height='12.5' rx='3' fill='#9CC2FF'/>"
    s = s & "<rect x='41' y='11' width='12.5' height='12.5' rx='3' fill='#FFB86B'/><rect x='11' y='26' width='12.5' height='12.5' rx='3' fill='#9CC2FF'/>"
    s = s & "<rect x='26' y='26' width='12.5' height='12.5' rx='3' fill='#5B8DEF'/><rect x='41' y='26' width='12.5' height='12.5' rx='3' fill='#9CC2FF'/>"
    s = s & "<rect x='11' y='41' width='12.5' height='12.5' rx='3' fill='#5B8DEF'/><rect x='26' y='41' width='12.5' height='12.5' rx='3' fill='#2F5FD0'/>"
    s = s & "<rect x='41' y='41' width='12.5' height='12.5' rx='3' fill='#F2704A'/></svg>"
    Svg_grid = s
End Function
Private Function Svg_chartbars() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='b' x1='0' y1='0' x2='0' y2='1'><stop offset='0' stop-color='#8CC0FF'/>"
    s = s & "<stop offset='1' stop-color='#2F6FD8'/></linearGradient><linearGradient id='v' x1='0' y1='0' x2='0' y2='1'><stop offset='0' stop-color='#C2AEFF'/>"
    s = s & "<stop offset='1' stop-color='#7A55E0'/></linearGradient><linearGradient id='t' x1='0' y1='0' x2='0' y2='1'><stop offset='0' stop-color='#7FE6D4'/>"
    s = s & "<stop offset='1' stop-color='#14937F'/></linearGradient></defs><ellipse cx='32' cy='57' rx='23' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<path d='M6 52h52' stroke='#9AA6B6' stroke-width='2.5' stroke-linecap='round'/><path d='M20 34l4-3v18l-4 3z' fill='#2350A8'/><path d='M10 34l4-3h10l-4 3z' fill='#B5D5FF'/>"
    s = s & "<rect x='10' y='34' width='10' height='18' fill='url(#b)'/><path d='M36 22l4-3v30l-4 3z' fill='#5B3BBF'/><path d='M26 22l4-3h10l-4 3z' fill='#DCCFFF'/>"
    s = s & "<rect x='26' y='22' width='10' height='30' fill='url(#v)'/><path d='M52 12l4-3v40l-4 3z' fill='#0F7A69'/><path d='M42 12l4-3h10l-4 3z' fill='#B6F2E6'/>"
    s = s & "<rect x='42' y='12' width='10' height='40' fill='url(#t)'/></svg>"
    Svg_chartbars = s
End Function
Private Function Svg_cash() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><linearGradient id='n1' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#9BE3A8'/>"
    s = s & "<stop offset='1' stop-color='#2E9E55'/></linearGradient><linearGradient id='n2' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#B6F0C0'/>"
    s = s & "<stop offset='1' stop-color='#3CB566'/></linearGradient></defs><ellipse cx='32' cy='57' rx='22' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<g transform='rotate(-10 31 33) translate(0 -2)'><rect x='8' y='20' width='46' height='26' rx='4' fill='url(#n1)'/>"
    s = s & "<rect x='12' y='24' width='38' height='18' rx='2.5' fill='none' stroke='#1D7A3E' stroke-width='1.5' opacity='0.7'/><circle cx='31' cy='33' r='6' fill='#1D7A3E' opacity='0.55'/></g>"
    s = s & "<g transform='rotate(4 31 33) translate(1 4)'><rect x='8' y='20' width='46' height='26' rx='4' fill='url(#n2)'/>"
    s = s & "<rect x='12' y='24' width='38' height='18' rx='2.5' fill='none' stroke='#1D7A3E' stroke-width='1.5' opacity='0.7'/><circle cx='31' cy='33' r='6' fill='#1D7A3E' opacity='0.55'/></g>"
    s = s & "<path d='M33.5 34.5c-.5-.8-1.4-1.2-2.4-1.2-1.3 0-2.2.6-2.2 1.5s.9 1.3 2.2 1.5 2.2.7 2.2 1.6-1 1.6-2.2 1.6c-1 0-1.9-.4-2.4-1.1M31.1 32v8.6' fill='none' stroke='#FFFFFF'"
    s = s & " stroke-width='1.6' stroke-linecap='round' transform='translate(0.5 -0.5)'/><ellipse cx='20' cy='25' rx='6' ry='1.6' fill='#FFFFFF' opacity='0.4'/></svg>"
    Svg_cash = s
End Function
Private Function Svg_play() As String
    Dim s As String
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64' width='64' height='64'><defs><radialGradient id='a' cx='0.35' cy='0.3' r='0.85'><stop offset='0' stop-color='#C4B5FD'/>"
    s = s & "<stop offset='1' stop-color='#6D28D9'/></radialGradient><linearGradient id='t' x1='0' y1='0' x2='1' y2='1'><stop offset='0' stop-color='#FFFFFF'/>"
    s = s & "<stop offset='1' stop-color='#E9E3FF'/></linearGradient></defs><ellipse cx='32' cy='57' rx='19' ry='3.5' fill='#000000' opacity='0.16'/>"
    s = s & "<circle cx='32' cy='33' r='22' fill='#4C1D95'/><circle cx='32' cy='31' r='22' fill='url(#a)'/>"
    s = s & "<path d='M26.5 20.5v21l17-10.5z' fill='url(#t)' stroke='#FFFFFF' stroke-width='2' stroke-linejoin='round'/><ellipse cx='24' cy='18' rx='7' ry='3' fill='#FFFFFF' opacity='0.45'/>"
    s = s & "</svg>"
    Svg_play = s
End Function
Private Function EmbedIcon(ByVal svgName As String, ByVal pfx As String, ByVal tx As Double, ByVal ty As Double, _
                           ByVal sc As Double, ByRef defs As String) As String
    ' one icon inside the hero picture: gradient ids made unique, defs moved to the top
    Dim s As String, body As String
    Dim p1 As Long, p2 As Long
    s = IconSvg(svgName)
    s = Replace(s, "id='", "id='" & pfx)
    s = Replace(s, "url(#", "url(#" & pfx)
    p1 = InStr(s, "<defs>")
    p2 = InStr(s, "</defs>")
    If p1 > 0 And p2 > p1 Then
        defs = defs & Mid$(s, p1 + 6, p2 - p1 - 6)
        body = Mid$(s, p2 + 7)
    Else
        body = Mid$(s, InStr(s, ">") + 1)
    End If
    If Right$(body, 6) = "</svg>" Then body = Left$(body, Len(body) - 6)
    EmbedIcon = "<g transform='translate(" & Num(tx) & " " & Num(ty) & ") scale(" & Num(sc) & ")'>" & body & "</g>"
End Function

Private Function HeroSvg() As String
    ' header illustration: glass dome with four 3D objects of the activity
    Dim s As String, defs As String, objs As String, b As String
    Dim ics As Variant
    Dim i As Long
    Dim xs As Variant, scs As Variant
    ics = HeroIcons()
    xs = Array(232, 316, 404, 488)
    scs = Array(1.25, 1.55, 1.55, 1.25)
    defs = ""
    objs = ""
    For i = 0 To 3
        If gRTL Then
            objs = objs & EmbedIcon(CStr(ics(i)), "h" & i & "_", 600 - xs(i) - 32 * scs(i), 168 - 58 * scs(i), CDbl(scs(i)), defs)
        Else
            objs = objs & EmbedIcon(CStr(ics(i)), "h" & i & "_", xs(i) - 32 * scs(i), 168 - 58 * scs(i), CDbl(scs(i)), defs)
        End If
    Next i
    s = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 600 198' width='600' height='198'><defs>"
    s = s & "<linearGradient id='bg' x1='0' y1='0' x2='1' y2='0'><stop offset='0' stop-color='" & HX_DARK & "'/>"
    s = s & "<stop offset='0.45' stop-color='" & HX_DEEP & "'/><stop offset='1' stop-color='" & HX_DEEP & "'/>"
    s = s & "</linearGradient><radialGradient id='gl' cx='0.5' cy='0.55' r='0.5'>"
    s = s & "<stop offset='0' stop-color='" & HX_PRIMARY & "' stop-opacity='0.6'/>"
    s = s & "<stop offset='1' stop-color='" & HX_PRIMARY & "' stop-opacity='0'/></radialGradient>"
    If gHeroLight Then s = Replace(s, "stop-opacity='0.6'", "stop-opacity='0.18'")
    s = s & defs & "</defs>"
    If gRTL Then
        s = s & "<g transform='translate(600 0) scale(-1 1)'>"
    Else
        s = s & "<g>"
    End If
    b = ""
    b = b & "<rect x='0' y='0' width='600' height='198' rx='16' fill='url(#bg)'/>"
    b = b & "<ellipse cx='360' cy='112' rx='210' ry='100' fill='url(#gl)'/>"
    b = b & "<path d='M150 168 A210 140 0 0 1 570 168' fill='#FFFFFF' fill-opacity='0.06' stroke='#FFFFFF'"
    b = b & " stroke-opacity='0.35' stroke-width='2'/>"
    b = b & "<path d='M186 150 A185 120 0 0 1 262 70' fill='none' stroke='#FFFFFF' stroke-opacity='0.25'"
    b = b & " stroke-width='5' stroke-linecap='round'/>"
    b = b & "<ellipse cx='360' cy='170' rx='205' ry='17' fill='#FFFFFF' fill-opacity='0.12'/>"
    b = b & "<ellipse cx='360' cy='170' rx='175' ry='10' fill='" & HX_PRIMARY & "' fill-opacity='0.45'/>"
    b = b & "<g fill='#FFFFFF'><circle cx='200' cy='22' r='1.8' opacity='0.8'/>"
    b = b & "<circle cx='235' cy='40' r='1.2' opacity='0.5'/><circle cx='300' cy='18' r='1.5' opacity='0.7'/>"
    b = b & "<circle cx='520' cy='52' r='1' opacity='0.4'/><circle cx='548' cy='30' r='2' opacity='0.6'/>"
    b = b & "<circle cx='575' cy='60' r='1.3' opacity='0.5'/><circle cx='420' cy='14' r='1.2' opacity='0.6'/>"
    b = b & "<circle cx='182' cy='78' r='1' opacity='0.4'/><circle cx='470' cy='34' r='1.6' opacity='0.7'/>"
    b = b & "<circle cx='590' cy='70' r='1.1' opacity='0.3'/><circle cx='360' cy='10' r='1.4' opacity='0.6'/>"
    b = b & "</g>"
    If gHeroLight Then
        ' light header: dome, pedestal and stars drawn in the primary colour
        b = Replace(b, "fill='#FFFFFF' fill-opacity='0.06' stroke='#FFFFFF'", "fill='" & HX_PRIMARY & "' fill-opacity='0.04' stroke='" & HX_PRIMARY & "'")
        b = Replace(b, "stroke='#FFFFFF' stroke-opacity='0.25'", "stroke='" & HX_PRIMARY & "' stroke-opacity='0.18'")
        b = Replace(b, "fill='#FFFFFF' fill-opacity='0.12'", "fill='" & HX_PRIMARY & "' fill-opacity='0.08'")
        b = Replace(b, "fill-opacity='0.45'", "fill-opacity='0.18'")
        b = Replace(b, "<g fill='#FFFFFF'>", "<g fill='" & HX_PRIMARY & "'>")
    End If
    s = s & b & "</g>" & objs & "</svg>"
    HeroSvg = s
End Function
