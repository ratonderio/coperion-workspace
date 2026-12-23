Attribute VB_Name = "KPI_Reporting"
'@IgnoreModule ProcedureNotUsed
'@Folder("Modules")
Option Explicit

'Orders released in a date range, with the estimated hours on the released lines.
'Reads the start/end dates (end date inclusive) from the "Order Count" sheet (B3, B4) and fills
'  B6:B8 = orders   (total, PC, ME)
'  C6:C8 = est hours (total, PC, ME)
'
'Definitions (see "Production engineering KPI definitions" in the README before changing any of this):
'  PC Orders  = distinct orders with at least one line whose PC_Act_Rel is in the range.
'  ME Orders  = same, using ME_Act_Rel.
'  PC / ME Est Hours = SUM(PC_Est) / SUM(ME_Est) over only the lines released in the range.
'  Total Est Hours   = PC hours + ME hours (additive, since PC and ME are different work).
'  Total Orders      = orders that are COMPLETE, counted once, in the range where they completed.
'      An order has a PC (or ME) component if any line has a PC1 (or ME1) engineer assigned, or a release date.
'      A component is complete once any of its lines has a real release date.
'      An order is complete when every component it has is complete; its completion date is the later of
'      the components' first release dates. Orders with only PC (or only ME) complete when that one does.
'      So a PC-only completion counts in PC Orders but not in Total Orders if ME is still open.
'Prod_Eng has one row per order line, so everything is counted with DISTINCT order or grouped per order.
Public Sub GetOrderCount()

    Dim ws As Worksheet
    Dim start_date As Date
    Dim end_date As Date
    Dim sql_start As String
    Dim sql_end As String
    Dim pc_in_range As String
    Dim me_in_range As String
    Dim order_summary As String
    Dim sql_query As String
    Dim output_range As Range

    'Unreleased lines hold a placeholder date near 1900 (Schedule.bas treats Act_Rel < 3 as unreleased),
    'so anything on or after this is a real release date.
    Const RELEASED_FLOOR As String = "'19010101'"
    'Orders with no engineer for a component store N/A (order entry also treats 0 and blank as unassigned)
    Const PC_ASSIGNED As String = "(PC1 IS NOT NULL AND PC1 NOT IN ('N/A', '0', ''))"
    Const ME_ASSIGNED As String = "(ME1 IS NOT NULL AND ME1 NOT IN ('N/A', '0', ''))"

    On Error GoTo ErrorHandler

    Set ws = ThisWorkbook.Worksheets("Order Count")
    Set output_range = ws.Range("B6")

    ' Validate input dates
    If Not IsDate(ws.Range("B3").Value) Or _
       Not IsDate(ws.Range("B4").Value) Then

        MsgBox "Please enter valid start and end dates.", vbExclamation
        Exit Sub

    End If

    start_date = DateValue(ws.Range("B3").Value)
    end_date = DateValue(ws.Range("B4").Value)

    If start_date > end_date Then
        MsgBox "Start date cannot be after end date.", vbExclamation
        Exit Sub
    End If

    'End date is inclusive, so the upper bound is midnight at the start of the next day
    sql_start = "'" & Format$(start_date, "yyyymmdd") & "'"
    sql_end = "'" & Format$(DateAdd("d", 1, end_date), "yyyymmdd") & "'"

    pc_in_range = "(PC_Act_Rel >= " & sql_start & " AND PC_Act_Rel < " & sql_end & ")"
    me_in_range = "(ME_Act_Rel >= " & sql_start & " AND ME_Act_Rel < " & sql_end & ")"

    'One row per order: does it have a PC / ME component, and when was each component first released
    order_summary = _
        "SELECT Order_Num, " & _
        "MAX(CASE WHEN " & PC_ASSIGNED & " OR PC_Act_Rel >= " & RELEASED_FLOOR & " THEN 1 ELSE 0 END) AS Has_PC, " & _
        "MAX(CASE WHEN " & ME_ASSIGNED & " OR ME_Act_Rel >= " & RELEASED_FLOOR & " THEN 1 ELSE 0 END) AS Has_ME, " & _
        "MIN(CASE WHEN PC_Act_Rel >= " & RELEASED_FLOOR & " THEN PC_Act_Rel END) AS PC_First_Rel, " & _
        "MIN(CASE WHEN ME_Act_Rel >= " & RELEASED_FLOOR & " THEN ME_Act_Rel END) AS ME_First_Rel " & _
        "FROM dbo.Prod_Eng GROUP BY Order_Num"

    'Add the completion date: the later of the first release dates of the components that have been released
    order_summary = _
        "SELECT Has_PC, Has_ME, PC_First_Rel, ME_First_Rel, " & _
        "CASE WHEN PC_First_Rel IS NULL THEN ME_First_Rel " & _
        "WHEN ME_First_Rel IS NULL THEN PC_First_Rel " & _
        "WHEN PC_First_Rel >= ME_First_Rel THEN PC_First_Rel ELSE ME_First_Rel END AS Completed_On " & _
        "FROM (" & order_summary & ") AS Order_Summary"

    ' Build SQL query: rows 1 = total, 2 = PC, 3 = ME; columns = orders, est hours
    sql_query = _
        "SELECT Total_Orders, Est_Hours FROM (" & _
        "SELECT 1 AS Sort_Order, " & _
        "(SELECT COUNT(*) FROM (" & order_summary & ") AS Order_Completion " & _
        "WHERE (Has_PC = 0 OR PC_First_Rel IS NOT NULL) " & _
        "AND (Has_ME = 0 OR ME_First_Rel IS NOT NULL) " & _
        "AND Completed_On >= " & sql_start & " AND Completed_On < " & sql_end & ") AS Total_Orders, " & _
        "(SELECT COALESCE(SUM(CASE WHEN " & pc_in_range & " THEN PC_Est ELSE 0 END), 0) + " & _
        "COALESCE(SUM(CASE WHEN " & me_in_range & " THEN ME_Est ELSE 0 END), 0) FROM dbo.Prod_Eng) AS Est_Hours " & _
        "UNION ALL " & _
        "SELECT 2, COUNT(DISTINCT Order_Num), COALESCE(SUM(PC_Est), 0) " & _
        "FROM dbo.Prod_Eng " & _
        "WHERE " & pc_in_range & " " & _
        "UNION ALL " & _
        "SELECT 3, COUNT(DISTINCT Order_Num), COALESCE(SUM(ME_Est), 0) " & _
        "FROM dbo.Prod_Eng " & _
        "WHERE " & me_in_range & _
        ") AS Release_Counts ORDER BY Sort_Order;"

    ' Set output labels
    ws.Range("B5").Value = "Orders"
    ws.Range("C5").Value = "Est Hours"
    ws.Range("A6").Value = "Total Orders Released"
    ws.Range("A7").Value = "PC Orders Released"
    ws.Range("A8").Value = "ME Orders Released"

    ' Clear previous results
    ws.Range("B6:C8").ClearContents

    ' Execute query
    get_and_paste_sql_query sql_query, output_range

    Exit Sub

ErrorHandler:

    MsgBox "Error retrieving order count:" & vbCrLf & _
           Err.Description, vbCritical

End Sub


