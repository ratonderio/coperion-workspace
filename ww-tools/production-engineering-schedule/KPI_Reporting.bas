Attribute VB_Name = "KPI_Reporting"
'@IgnoreModule ProcedureNotUsed
'@Folder("Modules")
Option Explicit

Sub CompareBOMs()

    Dim last_row_sap As Long
    Dim last_row_import As Long
    Dim iter_sap_bom As Long
    Dim iter_import_bom As Long
    Dim materialNumber As String
    
    Dim temp_dict As Dictionary: Set temp_dict = New Dictionary
    Dim sap_bom_dict As Dictionary: Set sap_bom_dict = New Dictionary
    Dim import_bom_dict As Dictionary: Set import_bom_dict = New Dictionary
    Dim desc_dict As Dictionary: Set desc_dict = New Dictionary
    
    AddDeleteSupplementWS.Range("A2:S1000").ClearContents
    
    'last row of SAP BOM and IMPORT BOM
    last_row_sap = AddDeleteInfoWS.Cells(AddDeleteInfoWS.Rows.Count, "O").End(xlUp).Row
    last_row_import = AddDeleteInfoWS.Cells(AddDeleteInfoWS.Rows.Count, "S").End(xlUp).Row
    
    
    'iterate through SAP BOM numbers and add to dictionary; if exists sum quantity
    For iter_sap_bom = 2 To last_row_sap
        materialNumber = AddDeleteInfoWS.Cells(iter_sap_bom, "O").Value
        
        If Not sap_bom_dict.Exists(materialNumber) Then
            'Add material number and quantity if material number is not in SAP BOM dict
            sap_bom_dict.Add materialNumber, AddDeleteInfoWS.Cells(iter_sap_bom, "Q").Value
            'Add material description to DESCRIPTION DICT
            desc_dict.Add materialNumber, AddDeleteInfoWS.Cells(iter_sap_bom, "P").Value
            'Add material number and quantity to TEMP DICT
            temp_dict.Add materialNumber, AddDeleteInfoWS.Cells(iter_sap_bom, "Q").Value
        Else
            'add the value in the SAP BOM dict to the quantity of this material number and insert into dict
            sap_bom_dict(materialNumber) = sap_bom_dict(materialNumber) + AddDeleteInfoWS.Cells(iter_sap_bom, "Q").Value
            'add the value in the TEMP DICT to the quantity of this material number and insert into dict
            temp_dict(materialNumber) = temp_dict(materialNumber) + AddDeleteInfoWS.Cells(iter_sap_bom, "Q").Value
        End If
    Next iter_sap_bom
    
    
    'iterate through IMPORT BOM numbers and add to dictionary; if exists sum quantity
    For iter_import_bom = 2 To last_row_import
        materialNumber = AddDeleteInfoWS.Cells(iter_import_bom, "S").Value
        
        If Not import_bom_dict.Exists(materialNumber) Then
            'Add material number and quantity if material number is not in IMPORT BOM DICT
            import_bom_dict.Add materialNumber, AddDeleteInfoWS.Cells(iter_import_bom, "U").Value
        Else
            'add the value in the IMPORT BOM DICT to the quantity of this material number and insert into dict
            import_bom_dict(materialNumber) = import_bom_dict(materialNumber) + AddDeleteInfoWS.Cells(iter_import_bom, "U").Value
        End If
        
        If Not temp_dict.Exists(materialNumber) Then
            'add material number and quantity if material is not in TEMP DICT
            temp_dict.Add materialNumber, AddDeleteInfoWS.Cells(iter_import_bom, "U").Value
        Else
            'subtract the current quantity from the TEMP DICT quantity to get the difference in quantities for difference bom
            temp_dict(materialNumber) = temp_dict(materialNumber) - AddDeleteInfoWS.Cells(iter_import_bom, "U").Value
        End If
        
        If Not desc_dict.Exists(materialNumber) Then
            'add material number and description to DESCRIPTION DICT if material is not in DESCRIPTION DICT
            desc_dict.Add materialNumber, AddDeleteInfoWS.Cells(iter_import_bom, "T").Value
        End If
        
    Next iter_import_bom

    'print material number and quantity from SAP BOM dict to AddDeleteSupplement Worksheet
    Dim iter_key As Variant
    
    'iterator starts at 2
    Dim iter_row As Long: iter_row = 2
    
    'copy SAP BOM dict to AddDeleteSupplement Worksheet
    For Each iter_key In sap_bom_dict
        
        AddDeleteSupplementWS.Cells(iter_row, 2) = iter_key
        AddDeleteSupplementWS.Cells(iter_row, 3) = desc_dict(iter_key)
        AddDeleteSupplementWS.Cells(iter_row, 4) = sap_bom_dict(iter_key)
        
        iter_row = iter_row + 1
        
    Next iter_key
    
    'reset iter row
    iter_row = 2
    'copy IMPORT BOM DICT to AddDeleteSupplement Worksheet
    For Each iter_key In import_bom_dict
        
        AddDeleteSupplementWS.Cells(iter_row, 6) = iter_key
        AddDeleteSupplementWS.Cells(iter_row, 7) = desc_dict(iter_key)
        AddDeleteSupplementWS.Cells(iter_row, 8) = import_bom_dict(iter_key)
        
        iter_row = iter_row + 1
        
    Next iter_key
    
    'reset iter row
    iter_row = 2
    'print material number and quantity from TEMP DICT to AddDeleteSupplement Worksheet
    For Each iter_key In temp_dict
        
        AddDeleteSupplementWS.Cells(iter_row, 10) = iter_key
        AddDeleteSupplementWS.Cells(iter_row, 11) = desc_dict(iter_key)
        AddDeleteSupplementWS.Cells(iter_row, 12) = temp_dict(iter_key)
        
        iter_row = iter_row + 1
        
    Next iter_key


End Sub

Sub get_yearly_eng_orders()

    get_yearly_engineering_orders ("2023")

End Sub

Sub color_code_diff_bom()
    
    Dim anotherIter As Long
    For anotherIter = 2 To 100
    
        Select Case AddDeleteSupplementWS.Range("L" & anotherIter)
            Case Is >= 1: 'Add Parts (RED)
                AddDeleteSupplementWS.Range("J" & anotherIter & ":L" & anotherIter).Interior.color = RGB(30, 90, 220)
            Case Is < 0: 'Delete Parts (BLUE)
                With AddDeleteSupplementWS.Range("J" & anotherIter & ":L" & anotherIter)
                    .Interior.color = RGB(158, 14, 14)
                    .Font.color = vbWhite
                End With
            Case 0: 'No difference (GREEN)
                AddDeleteSupplementWS.Range("J" & anotherIter & ":L" & anotherIter).Interior.color = RGB(0, 220, 0)
        End Select
    
    Next anotherIter
End Sub


Sub get_yearly_engineering_orders(ByVal report_year As String)

    AddDeleteSupplementWS.Range("A2:Z1000").ClearContents

    Dim sql_string As String
    Dim sql_copy_range As Range: Set sql_copy_range = AddDeleteSupplementWS.Range("AA2")
    
    sql_string = "SELECT * FROM (SELECT *, ROW_NUMBER() OVER (PARTITION BY Order_Num ORDER BY Order_Num) as rn " & _
    "FROM Prod_Eng WHERE PC_Act_Rel >= '" & report_year & "' OR ME_Act_Rel >= '" & report_year & "') AS SUBQUERY WHERE rn = 1;"
    
    get_and_paste_sql_query sql_string, sql_copy_range

End Sub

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


