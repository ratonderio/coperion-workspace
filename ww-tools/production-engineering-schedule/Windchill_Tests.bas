Attribute VB_Name = "Windchill_Tests"
'@Folder "__Modules"
Option Explicit

'=====================================================================================
' Manual checks for WindchillObject. Run a Sub from the VBA editor (put the cursor in it, press F5).
' Results go to the Immediate window (Ctrl+G) and a message box.
'
'   test_windchill_read_only   Looks up an order, downloads both release forms to your TEMP folder.
'                              Changes nothing in Windchill.
'   test_windchill_roundtrip   CHANGES Windchill: checks out the customer release, saves your local file
'                              into it (keeping it checked out), then checks it in. Asks before it starts.
'=====================================================================================

Public Sub test_windchill_read_only()

    Dim order_number As String
    order_number = InputBox("Order number to look up (read-only):", "Windchill read-only test")
    If LenB(order_number) = 0 Then Exit Sub

    Dim wc As WindchillObject: Set wc = New WindchillObject
    Dim temp_folder As String: temp_folder = Environ$("TEMP") & "\"
    Dim report As String

    If wc.get_windchill_data(order_number, "PC") Then
        report = "Lookup: both documents found" & vbNewLine
    Else
        report = "Lookup: PROBLEM - " & wc.last_error & vbNewLine
    End If
    report = report & "  " & wc.customer_release_name & "  " & wc.customer_release_OID & vbNewLine
    report = report & "  " & wc.production_release_name & "  " & wc.production_release_OID & vbNewLine

    report = report & download_line("Customer release", wc, wc.download_customer_release(temp_folder), _
                                    temp_folder & wc.customer_release_name & ".xlsm")
    report = report & download_line("Production release", wc, wc.download_production_release(temp_folder), _
                                    temp_folder & wc.production_release_name & ".xlsm")

    report = report & "Folder link: " & wc.GetFolderUrlByOrderNumber(order_number) & vbNewLine

    Debug.Print report
    MsgBox report, vbInformation, "Windchill read-only test"

End Sub

Public Sub test_windchill_roundtrip()

    Dim order_number As String
    order_number = InputBox("Order number to test with (its CUSTOMER release will be changed):", "Windchill round trip")
    If LenB(order_number) = 0 Then Exit Sub

    Dim local_file As String
    local_file = InputBox("Full path of the local .xlsm to save into Windchill:", "Windchill round trip")
    If LenB(local_file) = 0 Then Exit Sub
    If LenB(Dir$(local_file)) = 0 Then
        MsgBox "File not found: " & local_file, vbExclamation
        Exit Sub
    End If

    If MsgBox("This CHANGES Windchill for order " & order_number & ":" & vbNewLine & _
              "  1. check out the customer release" & vbNewLine & _
              "  2. save " & local_file & " into it, keeping it checked out" & vbNewLine & _
              "  3. check it in" & vbNewLine & vbNewLine & _
              "The document's version will go up by two. Continue?", vbYesNo + vbExclamation, "Windchill round trip") <> vbYes Then Exit Sub

    Dim wc As WindchillObject: Set wc = New WindchillObject
    Dim temp_folder As String: temp_folder = Environ$("TEMP") & "\"
    Dim report As String

    If Not wc.get_windchill_data(order_number, "PC") Then
        'A missing production release does not matter here, but a missing customer release does
        If LenB(wc.customer_release_OID) = 0 Then
            MsgBox "Lookup failed: " & wc.last_error, vbExclamation
            Exit Sub
        End If
    End If

    If Not wc.check_out_customer_release("WW Tools test: check out") Then
        MsgBox "Check out failed: " & wc.last_error, vbExclamation
        Exit Sub
    End If
    report = "1. Checked out" & vbNewLine

    If Not wc.check_in_customer_release(local_file, True, "WW Tools test: save, keep checked out") Then
        MsgBox report & "Save (keep checked out) failed: " & wc.last_error, vbExclamation
        Exit Sub
    End If
    report = report & "2. Saved file, still checked out" & vbNewLine

    If Not wc.check_in_customer_release(vbNullString, False, "WW Tools test: final check in") Then
        MsgBox report & "Final check in failed: " & wc.last_error & vbNewLine & _
               "The document may still be checked out to you in Windchill.", vbExclamation
        Exit Sub
    End If
    report = report & "3. Checked in" & vbNewLine

    'Download it back and compare sizes with the local file
    Dim downloaded As String: downloaded = temp_folder & wc.customer_release_name & ".xlsm"
    If wc.download_customer_release(temp_folder) Then
        report = report & "4. Downloaded back: " & FileLen(downloaded) & " bytes (local file: " & FileLen(local_file) & ")" & _
                 IIf(FileLen(downloaded) = FileLen(local_file), " - sizes match", " - SIZES DIFFER") & vbNewLine
    Else
        report = report & "4. Download back failed: " & wc.last_error & vbNewLine
    End If

    Debug.Print report
    MsgBox report, vbInformation, "Windchill round trip"

End Sub

Private Function download_line(ByVal label As String, ByVal wc As WindchillObject, _
                               ByVal succeeded As Boolean, ByVal saved_path As String) As String
    If succeeded Then
        download_line = label & ": downloaded " & FileLen(saved_path) & " bytes to " & saved_path & vbNewLine
    Else
        download_line = label & ": FAILED - " & wc.last_error & vbNewLine
    End If
End Function
