Attribute VB_Name = "WW_Tools_Lib"
'@Folder "__Modules"
Option Explicit
Option Base 1

'Order folders on the file server (was \\USLXA-P-FS01\sabetha before the server move)
Public Const SABETHA_ORDERS_PATH As String = "\\cop.hi.corp\fileserver\CFE\CPS\FS01\sabetha\Orders\Orders\"

'Enum for SAP V Keys
Public Enum V_Keys
    V_Enter = 0
    V_F1 = 1
    V_F2 = 2
    V_Back = 3
    V_F4 = 4
    V_F5 = 5
    V_F6 = 6
    V_F7 = 7
    V_F8 = 8
    V_F9 = 9
    V_F10 = 10
    V_Save = 11
    V_Cancel = 12
    V_Shift_And_F1 = 13
    V_Shift_And_F2 = 14
    V_Exit = 15
    V_Shift_And_F4 = 16
    V_Shift_And_F5 = 17
    V_Shift_And_F6 = 18
    V_Shift_And_F7 = 19
    V_Shift_And_F8 = 20
    V_Shift_And_F9 = 21
    V_Shift_And_Ctrl_And_0 = 22
    V_Shift_And_F11 = 23
    V_Shift_And_F12 = 24
    V_Ctrl_And_F1 = 25
    V_Ctrl_And_F2 = 26
    V_Ctrl_And_F3 = 27 'Select All
    V_Ctrl_And_F4 = 28 'Deselect All
    V_Ctrl_And_F5 = 29
    V_Ctrl_And_F6 = 30
    V_Ctrl_And_F7 = 31
    V_Ctrl_And_F8 = 32
    V_Ctrl_And_F9 = 33
    V_Ctrl_And_F10 = 34
    V_Ctrl_And_F11 = 35
    V_Ctrl_And_F12 = 36
    V_Ctrl_And_Shift_And_F1 = 37
    V_Ctrl_And_Shift_And_F2 = 38
    V_Ctrl_And_Shift_And_F3 = 39
    V_Ctrl_And_Shift_And_F4 = 40
    V_Ctrl_And_Shift_And_F5 = 41
    V_Ctrl_And_Shift_And_F6 = 42
    V_Ctrl_And_Shift_And_F7 = 43
    V_Ctrl_And_Shift_And_F8 = 44
    V_Ctrl_And_Shift_And_F9 = 45
    V_Ctrl_And_Shift_And_F10 = 46
    V_Ctrl_And_Shift_And_F11 = 47
    V_Ctrl_And_Shift_And_F12 = 48
    V_Ctrl_And_E = 70
    V_Ctrl_And_F = 71
    V_Ctrl_And_Forward_Slash = 72
    V_Ctrl_And_Backward_Slash = 73
    V_Ctrl_And_N = 74
    V_Ctrl_And_O = 75
    V_Ctrl_And_X = 76
    V_Ctrl_And_C = 77
    V_Ctrl_And_V = 78
    V_Ctrl_And_Z = 79
    V_First_Page = 80
    V_Previous_Page = 81
    V_Next_Page = 82
    V_Last_Page = 83
    V_Ctrl_And_G = 84
    V_Ctrl_And_R = 85
    V_Ctrl_And_P = 86
End Enum

'Declare SQL constants
Public Const serverName As String = "USLXA-P-SQL01.cps.local"
Public Const CPEdatabaseName As String = "PAC1CPE"
Public Const OrdersDatabaseName As String = "Dashboards"
Public Const databaseUserID As String = "dash"
Public Const databasePassword As String = "manage_DB"

'Default PAC1CPE connection for Prod_Eng table and several other key tables
Public Const PAC1CPE_CONNECTION_STRING As String = "Driver={SQL Server};Server=" _
& serverName & ";Database=" & CPEdatabaseName & ";User ID=" & databaseUserID _
& ";Password=" & databasePassword & ";"

'Database connection to the PAC1Orders
Public Const PAC1OrdersDbConnectionString As String = "Driver={SQL Server};Server=" _
& serverName & ";Database=" & OrdersDatabaseName & ";User ID=" & databaseUserID _
& ";Password=" & databasePassword & ";"

'Declare globals for current user
Global download_directory As String
'Requires importing the WW_User class from WW reference libraries
Global current_ww_user As WW_User

'What to do about files that already exist, chosen once per Get Documents run
Private Const CONFLICT_NOT_ASKED As Long = 0
Private Const CONFLICT_KEEP_ALL As Long = 1
Private Const CONFLICT_OVERWRITE_ALL As Long = 2
Private Const CONFLICT_ASK_EACH As Long = 3
Private conflict_choice As Long

'REQUIRES REFERENCES:
'Microsoft ActiveX Data Objects 6.1 Library
'Provide sql connection string (See constants at top of module), sql query, and the range to copy to
Sub get_sql_recordset(sql_connection_string As String, sql_query As String, sql_copy_range As Range)
    
    'Dimension and set new ADODB Connection
    Dim sql_connection As ADODB.connection: Set sql_connection = New ADODB.connection
    'Assign sql connection string from method input
    sql_connection.ConnectionString = sql_connection_string
    'Open the connection defined by the connection string
    sql_connection.Open
    'Dimension and set sql recordset to the value returned when executing the
    'method query input on the connection defined above
    Dim sql_recordset As ADODB.Recordset: Set sql_recordset = sql_connection.Execute(sql_query)
    'Copy the resulting recordset to the method input range
    sql_copy_range.CopyFromRecordset sql_recordset
    
End Sub

'TODO
'Pass in a collection of sql query strings and the target worksheet to paste
Public Sub get_SQL_by_query_list(ByVal sql_string_collection As Collection, ByRef target_worksheet As Worksheet)

    Dim dbConDash As ADODB.connection: Set dbConDash = New ADODB.connection
    dbConDash.ConnectionString = PAC1CPE_CONNECTION_STRING: dbConDash.Open
    
    Dim utilRS As ADODB.Recordset: Set utilRS = New Recordset
    Dim currentColIter As Long: currentColIter = 1
    Dim sqlStringIter As Long
    'for each sql query in the sql query collection
    For sqlStringIter = 1 To sql_string_collection.Count
        
        'Internal iterator for recordset fields
        Dim tempIter As Long: tempIter = 0
        'set utility recordset to the recordset returned when executing this sql query
        Set utilRS = dbConDash.Execute(sql_string_collection.Item(sqlStringIter))
        'row 3, column current column iterator, copy recordset values
        target_worksheet.Cells(3, currentColIter).CopyFromRecordset utilRS
            
        'for each item in recordset fields
        For tempIter = 0 To utilRS.Fields.Count - 1
            'row 2, add the current item position to the current column
            'this is just iterating through all of the field names and labeling them on the sheet
            target_worksheet.Cells(2, currentColIter + tempIter) = utilRS.Fields(tempIter).Name
        Next tempIter
            
        'current column iterator = current column iterator + the number of fields returned since we
        'are doing them all at once with the values and have already iterated through the field names
        target_worksheet.Cells(1, currentColIter).Value = sql_string_collection.Item(sqlStringIter)
        
        'add current column and the number of fields in the table to continue adding columns from additional tables
        currentColIter = currentColIter + utilRS.Fields.Count
            
    Next sqlStringIter

End Sub

'TODO: Finish log method
Sub log_message(message As String, Optional level As String = "INFO")

    On Error Resume Next
    Dim logPath As String
    Dim msg As String
    logPath = "C:\Logs\Log_" & Format(Now(), "YYYYMMDD") & ".txt"
    
    Dim fileNo As Integer: fileNo = FreeFile
    Open logPath For Append As #fileNo
    Print #fileNo, Format(Now(), "yyyy-mm-dd HH:MM:ss") & " [" & level & "] - " & msg
    Close #fileNo

End Sub


'TODO: Determine if the individual subroutines for each form is how we want to do it
'Still mulling over how to make more generic
'Get all documents related to an order
Public Sub get_documents(order_number As String)
    Dim prod_release_success As Boolean
    Dim cust_release_success As Boolean
    Dim prod_eng_order_success As Boolean
    Dim eng_order_review_success As Boolean
    Dim quote_success As Boolean
    Dim order_text_success As Boolean
    Dim prod_release_skipped As Boolean
    Dim cust_release_skipped As Boolean
    Dim prod_eng_order_skipped As Boolean
    Dim eng_order_review_skipped As Boolean
    Dim quote_skipped As Boolean
    Dim order_text_skipped As Boolean
    
    'Folder for this order's documents: "<order number> - <customer name>" in the user's Documents folder
    Dim order_folder As String: order_folder = get_order_download_folder(order_number)

    conflict_choice = CONFLICT_NOT_ASKED

    'Passing the folder sets the global download_directory used by the downloads below
    download_release_forms order_number, ScheduleWS.Range("AJ2"), prod_release_success, cust_release_success, order_folder, _
                           prod_release_skipped, cust_release_skipped
    download_production_order order_number, prod_eng_order_success, prod_eng_order_skipped
    download_order_review order_number, eng_order_review_success, eng_order_review_skipped
    download_order_entry order_number, quote_success, quote_skipped
    download_order_text order_number, order_text_success, order_text_skipped
    
    Dim messageText As String
    messageText = "Production Release: " & download_status(prod_release_success, prod_release_skipped) & vbNewLine
    messageText = messageText & "Customer Release: " & download_status(cust_release_success, cust_release_skipped) & vbNewLine
    messageText = messageText & "Order Text: " & download_status(order_text_success, order_text_skipped) & vbNewLine
    messageText = messageText & "Sales Quote: " & download_status(quote_success, quote_skipped) & vbNewLine
    messageText = messageText & "Production Order: " & download_status(prod_eng_order_success, prod_eng_order_skipped) & vbNewLine
    messageText = messageText & "Engineering Order Review: " & download_status(eng_order_review_success, eng_order_review_skipped) & vbNewLine
    messageText = messageText & vbNewLine & "Saved to: " & order_folder
    If conflict_choice = CONFLICT_KEEP_ALL Then
        messageText = messageText & vbNewLine & vbNewLine & "Your existing files were kept. The new copies are numbered, e.g. (2)."
    End If
    conflict_choice = CONFLICT_NOT_ASKED

    MsgBox messageText

End Sub

'Get (and create if needed) the folder that an order's documents are saved to.
'Format is "<order number> - <customer name>", e.g. "1100102628 - ADJUVANTS LTD".
'Located in the user's Documents folder; the developer account uses <profile>\Documents\Orders
'Returns the folder path with a trailing backslash
Public Function get_order_download_folder(ByVal order_number As String) As String

    Dim folder_name As String: folder_name = order_number
    Dim customer_name As String: customer_name = sanitize_folder_name(get_customer_name(order_number))
    If LenB(customer_name) > 0 Then folder_name = order_number & " - " & customer_name

    'The developer account keeps order folders in Documents\Orders; everyone else gets their Documents
    'folder. Both login spellings are listed, as in IsDeveloperAccount (ThisWorkbook).
    Dim root_folder As String
    Select Case LCase$(Environ$("USERNAME"))
        Case "jpurdon", "purdon-jos"
            root_folder = Environ$("USERPROFILE") & "\Documents\Orders"
        Case Else
            'SpecialFolders follows folder redirection (e.g. OneDrive) so this is the real Documents location
            root_folder = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    End Select

    'Reuse a folder already made for this order, even if the customer part of its name differs
    If LenB(Dir$(root_folder & "\" & folder_name, vbDirectory)) = 0 Then
        Dim existing_name As String: existing_name = find_order_folder(root_folder, order_number)
        If LenB(existing_name) > 0 Then folder_name = existing_name
    End If

    create_folder_path root_folder & "\" & folder_name
    get_order_download_folder = root_folder & "\" & folder_name & "\"

End Function

'Name of an existing folder for the order under root_folder, or an empty string
Private Function find_order_folder(ByVal root_folder As String, ByVal order_number As String) As String

    If LenB(order_number) = 0 Then Exit Function

    Dim entry_name As String: entry_name = Dir$(root_folder & "\" & order_number & "*", vbDirectory)
    Do While LenB(entry_name) > 0
        'The order number must be the whole name or be followed by a separator
        If Mid$(entry_name & " ", Len(order_number) + 1, 1) Like "[ _-]" Then
            If (GetAttr(root_folder & "\" & entry_name) And vbDirectory) <> 0 Then
                find_order_folder = entry_name
                Exit Function
            End If
        End If
        entry_name = Dir$
    Loop

End Function

'Copy a file into the user's folder without silently replacing anything.
'False when the source is missing or the user chose to skip it (was_skipped tells which).
Private Function save_document(ByVal source_path As String, ByVal target_path As String, _
                               ByRef was_skipped As Boolean) As Boolean

    'A trailing backslash means the file search came up empty. Check before asking about overwriting.
    If Right$(source_path, 1) = "\" Then Exit Function
    If Not file_exists(source_path) Then Exit Function

    target_path = choose_save_path(target_path)
    If LenB(target_path) = 0 Then
        was_skipped = True
        Exit Function
    End If

    FileCopy source_path, target_path
    save_document = True

End Function

'target_path if nothing is there yet, otherwise whatever the user picks. Empty string = skip the file.
'The first clash of a run asks how to treat all of them.
Private Function choose_save_path(ByVal target_path As String) As String

    If Not file_exists(target_path) Then
        choose_save_path = target_path
        Exit Function
    End If

    If conflict_choice = CONFLICT_NOT_ASKED Then
        'Esc or the X button counts as Cancel, which leads to the per file question
        Select Case MsgBox("This order already has files in the folder, for example:" & vbNewLine & target_path & _
                           vbNewLine & vbNewLine & _
                           "Yes = keep all (save each new copy under a numbered name)" & vbNewLine & _
                           "No = overwrite all" & vbNewLine & _
                           "Cancel = ask me about each file", _
                           vbYesNoCancel Or vbQuestion Or vbDefaultButton1, "Files already exist")
            Case vbYes: conflict_choice = CONFLICT_KEEP_ALL
            Case vbNo: conflict_choice = CONFLICT_OVERWRITE_ALL
            Case Else: conflict_choice = CONFLICT_ASK_EACH
        End Select
    End If

    Select Case conflict_choice
        Case CONFLICT_KEEP_ALL: choose_save_path = next_free_path(target_path)
        Case CONFLICT_OVERWRITE_ALL: choose_save_path = target_path
        Case Else: choose_save_path = ask_about_file(target_path)
    End Select

End Function

'Overwrite, rename or skip a single existing file. Empty string = skip it.
Private Function ask_about_file(ByVal target_path As String) As String

    Dim answer As VbMsgBoxResult
    Dim chosen_path As Variant
    Dim extension As String

    Do While file_exists(target_path)
        answer = MsgBox("This file already exists:" & vbNewLine & target_path & vbNewLine & vbNewLine & _
                        "Yes = overwrite it" & vbNewLine & _
                        "No = save under a different name" & vbNewLine & _
                        "Cancel = keep the existing file and skip this download", _
                        vbYesNoCancel Or vbExclamation Or vbDefaultButton2, "File already exists")
        If answer = vbYes Then Exit Do
        If answer <> vbNo Then Exit Function

        'Cancelling the dialog, or picking another existing file, comes back to the question above
        extension = Mid$(target_path, InStrRev(target_path, ".") + 1)
        chosen_path = Application.GetSaveAsFilename(InitialFileName:=next_free_path(target_path), _
                                                    FileFilter:=UCase$(extension) & " files (*." & extension & "), *." & extension, _
                                                    Title:="Save as")
        If VarType(chosen_path) <> vbBoolean Then target_path = chosen_path
    Loop

    ask_about_file = target_path

End Function

'"name.pdf" -> "name (2).pdf", or the next number not already taken
Private Function next_free_path(ByVal file_path As String) As String

    Dim dot_at As Long: dot_at = InStrRev(file_path, ".")
    Dim copy_number As Long: copy_number = 2
    Do
        next_free_path = Left$(file_path, dot_at - 1) & " (" & copy_number & ")" & Mid$(file_path, dot_at)
        copy_number = copy_number + 1
    Loop While file_exists(next_free_path)

End Function

Private Function file_exists(ByVal file_path As String) As Boolean
    file_exists = LenB(Dir$(file_path, vbNormal Or vbReadOnly Or vbHidden)) > 0
End Function

Private Function download_status(ByVal was_successful As Boolean, ByVal was_skipped As Boolean) As String
    If was_skipped Then
        download_status = "Skipped (kept your copy)"
    Else
        download_status = IIf(was_successful, "Success", "Failed")
    End If
End Function

'Move a release form from the staging folder into download_directory
Private Function save_staged_release(ByVal staging_folder As String, ByVal doc_name As String, _
                                     ByRef was_skipped As Boolean) As Boolean

    Dim file_name As String: file_name = doc_name & ".xlsm"

    On Error GoTo save_failed
    save_staged_release = save_document(staging_folder & file_name, download_directory & file_name, was_skipped)

remove_staged_copy:
    On Error Resume Next
    Kill staging_folder & file_name
    Exit Function

save_failed:
    Debug.Print "Could not save " & download_directory & file_name & ": " & Err.Description & " (is it open in Excel?)"
    Resume remove_staged_copy

End Function

'Customer name for the order from Prod_Eng, or an empty string if it can't be found
Private Function get_customer_name(ByVal order_number As String) As String

    Dim name_connection As ADODB.connection
    Dim name_recordset As ADODB.Recordset

    On Error GoTo cleanup
    Set name_connection = New ADODB.connection
    name_connection.ConnectionString = PAC1CPE_CONNECTION_STRING
    name_connection.Open
    Set name_recordset = name_connection.Execute("SELECT DISTINCT Customer_Name FROM Prod_Eng WHERE Order_Num = '" & _
                                                 Replace(order_number, "'", "''") & "'")
    If Not name_recordset.EOF Then get_customer_name = Trim$(name_recordset.Fields(0).Value & vbNullString)

cleanup:
    On Error Resume Next
    name_recordset.Close
    name_connection.Close

End Function

'Replace characters that Windows doesn't allow in folder names and trim trailing dots/spaces
Private Function sanitize_folder_name(ByVal raw_name As String) As String

    Dim invalid_chars As Variant: invalid_chars = Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbCr, vbLf, vbTab)
    Dim invalid_char As Variant
    For Each invalid_char In invalid_chars
        raw_name = Replace(raw_name, invalid_char, " ")
    Next invalid_char

    raw_name = Trim$(raw_name)
    Do While Right$(raw_name, 1) = "."
        raw_name = Trim$(Left$(raw_name, Len(raw_name) - 1))
    Loop

    sanitize_folder_name = raw_name

End Function

'Create a folder, creating any missing parent folders first
Private Sub create_folder_path(ByVal folder_path As String)

    If Dir(folder_path, vbDirectory) <> vbNullString Then Exit Sub

    Dim parent_path As String: parent_path = Left$(folder_path, InStrRev(folder_path, "\") - 1)
    If Len(parent_path) > 2 Then create_folder_path parent_path

    MkDir folder_path

End Sub

'Update user directory by creating a new ww_user for the current user
'and running "ww_registry_update" where passing in true will also
'download the 3 orders workbooks to user cache
Sub update_user_registry(update_cache As Boolean)
    
    'Set new global ww_user if one doesn't exist
    If current_ww_user Is Nothing Then Set current_ww_user = New WW_User
    
    'Update current user's registry
    current_ww_user.ww_registry_update update_cache

End Sub

'Download Production Order from \\cop.hi.corp\fileserver\CFE\CPS\WWQ-FS01\orders\Common Files\CPE_Schedule\Processed\
'TODO: Use registry entries or sql entries
Public Sub download_production_order(order_number As String, ByRef was_successful As Boolean, _
           Optional ByRef was_skipped As Boolean)
    Dim source_address As String
    
    On Error GoTo inError
    source_address = "\\cop.hi.corp\fileserver\CFE\CPS\WWQ-FS01\orders\Common Files\CPE_Schedule\Processed\" & Left$(order_number, 7) & "xxx\" & order_number & "-0.pdf"
    was_successful = save_document(source_address, download_directory & order_number & "-0.pdf", was_skipped)
    
    Exit Sub

inError:
    was_successful = False
    
End Sub

'Download
Public Sub download_order_review(order_number As String, ByRef was_successful As Boolean, _
           Optional ByRef was_skipped As Boolean)
    Dim source_address As String
    Dim file_found As String
    
    On Error GoTo inError
    source_address = SABETHA_ORDERS_PATH & Left$(order_number, 7) & "000\"
    file_found = Dir((source_address & order_number & "*"), vbDirectory)
    
    If (ScheduleWS.Range("AJ2") = "PC") Then
        source_address = source_address & file_found & "\Sales\Internal_Communication\OrderReview  " & order_number & "_EE.pdf"
        If Dir(source_address, vbDirectory) <> vbNullString Then
            was_successful = save_document(source_address, download_directory & "OrderReview " & order_number & "_EE.pdf", was_skipped)
        Else: Exit Sub
        End If
    ElseIf (ScheduleWS.Range("AJ2") = "ME") Then
        source_address = source_address & file_found & "\Sales\Internal_Communication\OrderReview  " & order_number & "_ME.pdf"
        If Dir(source_address, vbDirectory) <> vbNullString Then
            was_successful = save_document(source_address, download_directory & "OrderReview " & order_number & "_ME.pdf", was_skipped)
        End If
    Else: Exit Sub
    End If
    
    Exit Sub

inError:
    was_successful = False
    
End Sub

Public Sub download_order_entry(order_number As String, ByRef was_successful As Boolean, _
           Optional ByRef was_skipped As Boolean)
    Dim source_address_ordentry As String
    Dim source_address_ihco As String
    Dim file_found_ordentry As String
    Dim file_found_ihco As String
    
    On Error GoTo inError
    source_address_ordentry = SABETHA_ORDERS_PATH & Left$(order_number, 7) & "000\"
    file_found_ordentry = Dir((source_address_ordentry & order_number & "*"), vbDirectory)
    
    source_address_ordentry = source_address_ordentry & file_found_ordentry & "\Sales\Quote Cost Sheet\"
    file_found_ordentry = Dir((source_address_ordentry & "*OrderEntry.pdf"), vbDirectory)
    file_found_ihco = Dir((source_address_ordentry & "*IHCO*.pdf"), vbDirectory)
    
    source_address_ordentry = source_address_ordentry & file_found_ordentry
    source_address_ihco = source_address_ordentry & file_found_ihco
    
    If Dir(source_address_ordentry, vbDirectory) <> vbNullString And Dir(source_address_ordentry, vbDirectory) <> "." Then
        was_successful = save_document(source_address_ordentry, download_directory & order_number & "_Quote Cost Sheet.pdf", was_skipped)
    ElseIf Dir(source_address_ihco, vbDirectory) <> vbNullString And Dir(source_address_ihco, vbDirectory) <> "." Then
        was_successful = save_document(source_address_ihco, download_directory & order_number & "_Quote Cost Sheet.pdf", was_skipped)
    Else: Exit Sub
    End If
    
    Exit Sub

inError:
    was_successful = False
    
End Sub

'Download order text
Public Sub download_order_text(order_number As String, ByRef was_successful As Boolean, _
           Optional ByRef was_skipped As Boolean)
    Dim source_address As String
    Dim file_found As String
    
    On Error GoTo inError
    source_address = SABETHA_ORDERS_PATH & Left$(order_number, 7) & "000\"
    file_found = Dir((source_address & order_number & "*"), vbDirectory)
    
    source_address = source_address & file_found & "\Engineering Documents\Order_Text\"
    file_found = Dir((source_address & "Order_" & order_number & ".pdf"), vbDirectory)
    
    source_address = source_address & file_found
    
    If Dir(source_address, vbDirectory) <> vbNullString Then
        was_successful = save_document(source_address, download_directory & "Order_" & order_number & ".pdf", was_skipped)
    Else: Exit Sub
    End If
    
    Exit Sub
inError:
    was_successful = False
    
End Sub

'Provide column letter and worksheet to get last row in the column
Function get_last_row_in_column(column_letter As String, worksheet_ As Worksheet) As Long

    get_last_row_in_column = worksheet_.Cells(worksheet_.Rows.Count, column_letter).End(xlUp).Row

End Function

'Provide worksheet to get last used column
Function get_last_column_on_worksheet(worksheet_ As Worksheet) As Long

    get_last_column_on_worksheet = worksheet_.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column

End Function '




'=================================================================
'WINDCHILL METHODS
'=================================================================

'Download the customer and production release forms for an order from Windchill.
'Supply the order number and engineer type as either "PC" or "ME".
'Optionally supply a target directory (with trailing backslash); if omitted the files go to the registry cache.
'The folder used is also stored in the global download_directory, which the other download subs rely on.
'A supplied folder is the user's own, so existing files there are only replaced if the user agrees.
'The cache is overwritten without asking.
'All Windchill work happens in WindchillObject; on a failure its reason is printed to the Immediate window.
Public Sub download_release_forms(ByVal order_number As String, _
                                  ByVal eng_type As String, _
                                  Optional ByRef prod_release_success As Boolean = False, _
                                  Optional ByRef cust_release_success As Boolean = False, _
                                  Optional ByVal target_directory As String = vbNullString, _
                                  Optional ByRef prod_release_skipped As Boolean = False, _
                                  Optional ByRef cust_release_skipped As Boolean = False)

    If LenB(target_directory) > 0 Then
        download_directory = target_directory
    Else
        download_directory = GetSetting("WW_Tools", "Directories", "Local WW Cache")

        'TODO:This needs to be more robust; probably this will now reference the registry update from WW_User
        If (Dir(download_directory, vbDirectory) = vbNullString) Then
            update_user_registry True
        End If
    End If

    Dim windchill_order As WindchillObject: Set windchill_order = New WindchillObject

    'The lookup reports one combined result; each download below checks its own document
    windchill_order.get_windchill_data order_number, eng_type

    'For the user's own folder, fetch into TEMP first so nothing is overwritten by the download itself
    Dim fetch_directory As String: fetch_directory = download_directory
    If LenB(target_directory) > 0 Then
        fetch_directory = Environ$("TEMP") & "\WW_Tools_Download\"
        create_folder_path Environ$("TEMP") & "\WW_Tools_Download"
    End If

    cust_release_success = windchill_order.download_customer_release(fetch_directory)
    If Not cust_release_success Then
        Debug.Print "Customer release download failed: " & windchill_order.last_error
    ElseIf fetch_directory <> download_directory Then
        cust_release_success = save_staged_release(fetch_directory, windchill_order.customer_release_name, cust_release_skipped)
    End If

    prod_release_success = windchill_order.download_production_release(fetch_directory)
    If Not prod_release_success Then
        Debug.Print "Production release download failed: " & windchill_order.last_error
    ElseIf fetch_directory <> download_directory Then
        prod_release_success = save_staged_release(fetch_directory, windchill_order.production_release_name, prod_release_skipped)
    End If

End Sub


'==========================================================
'SAP METHODS
'==========================================================
Public Sub Set_SAP_Table_Position_And_Refresh(ByRef sap_session As GuiSession, ByRef SAP_Window As GuiMainWindow, ByRef SAP_Table As GuiTableControl, ByVal SAP_Table_ID As String, ByVal SAP_Scroll_Location As Long)
    
    Set SAP_Window = sap_session.FindById("wnd[0]")
    Set SAP_Table = SAP_Window.FindById(SAP_Table_ID)
    
    SAP_Table.VerticalScrollbar.Position = SAP_Scroll_Location
    
    Set SAP_Window = sap_session.FindById("wnd[0]")
    Set SAP_Table = SAP_Window.FindById(SAP_Table_ID)

End Sub

Public Function renew_main_window(ByRef sap_session As GuiSession) As GuiMainWindow

    Set renew_main_window = sap_session.FindById("wnd[0]")

End Function

Public Function Renew_Table(ByRef sap_session As GuiSession, ByVal SAP_Table_ID As String) As GuiTableControl

    Set Renew_Table = sap_session.FindById("wnd[0]/" & SAP_Table_ID)
    
End Function

Sub get_sap_parameters_for_login()
Attribute get_sap_parameters_for_login.VB_ProcData.VB_Invoke_Func = "g\n14"
    
    Dim sap_username As String: sap_username = GetSetting("WW_Tools", "Directories", "SAP Username")
    Dim sap_password As String: sap_password = GetSetting("WW_Tools", "Directories", "SAP Password")
    
    open_sap_and_logon sap_username, sap_password

End Sub

'Take username and password as input to login to SAOP
Sub open_sap_and_logon(sap_username As String, sap_password As String)

    Dim sap_com_dispatch
    Dim sap_application As GuiApplication
    Dim connection As GuiConnection
    Dim session As GuiSession
    Dim WSHShell

    Shell "C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe", vbNormalFocus

    Set WSHShell = CreateObject("WScript.Shell")

    Do Until WSHShell.AppActivate("SAP Logon ")
        Application.Wait Now + TimeValue("0:00:01")
    Loop

    Set WSHShell = Nothing

    Set sap_com_dispatch = GetObject("SAPGUI")
    Set sap_application = sap_com_dispatch.GetScriptingEngine
    Set connection = sap_application.OpenConnection("SFP - (Production)", True)
    Set session = connection.Children(0)

    session.FindById("wnd[0]/usr/txtRSYST-MANDT").Text = "001"
    session.FindById("wnd[0]/usr/txtRSYST-BNAME").Text = sap_username
    session.FindById("wnd[0]/usr/pwdRSYST-BCODE").Text = sap_password
    session.FindById("wnd[0]").SendVKey 0

    Set session = Nothing
    Set connection = Nothing
    Set sap_com_dispatch = Nothing

End Sub

'Quick tool to change descriptions
'TODO
Sub get_sap_object()

    Dim sap_object As New sap_object
    sap_object.sap_session.StartTransaction "MM02"
    
    Dim sap_main_window As GuiMainWindow: Set sap_main_window = sap_object.SAP_MainWindow
    
    Dim parts_iter As Long
    Dim last_row As Long: last_row = get_last_row_in_column("B", SAP_DescriptionsUpdateWS)
    
    For parts_iter = 2 To last_row
    
        sap_main_window.FindByName("RMMG1-MATNR", "GuiCTextField").Text = SAP_DescriptionsUpdateWS.Range("B" & parts_iter).Value
        sap_main_window.SendVKey V_F7
        sap_main_window.FindByName("MAKT-MAKTX", "GuiTextField").Text = SAP_DescriptionsUpdateWS.Range("C" & parts_iter).Value
        sap_main_window.SendVKey V_Save
        
        Stop
        
    Next parts_iter
    
    MsgBox "Done.  Probably?"

End Sub


'Clear out local user cache
'Open, Parts, and Shipped xls files will be the only remaining files
Sub clear_cache()
    Dim cache_folder_path As String
    Dim file_name As String

    ' Retrieve the cache folder path
    cache_folder_path = GetSetting("WW_Tools", "Directories", "Local WW Cache", Environ$("localappdata") & "\WW_Tools\Tools Cache")

    ' Check if the path is valid
    If Dir(cache_folder_path, vbDirectory) = "" Then
        MsgBox "Cache folder path not found.", vbExclamation
        Exit Sub
    End If

    ' Iterate through all files in the directory
    file_name = Dir(cache_folder_path & "\*.*")
    Do While file_name <> ""
        ' Check if the file is not one of the files to keep
        If file_name <> "Open.XLS" And file_name <> "Parts.XLS" And file_name <> "Shipped.XLS" Then
            ' Delete the file
            Kill cache_folder_path & "\" & file_name
        End If
        file_name = Dir ' Get next file
    Loop

    MsgBox "Tools Cache Cleared." & vbNewLine & "Files Not Deleted When Clearing Cache:" & vbNewLine & _
                                        "Open.XLS" & vbNewLine & _
                                        "Parts.XLS" & vbNewLine & _
                                        "Shipped.XLS"
End Sub

Sub clear_cache_button_press()

    clear_cache

End Sub

Sub hide_worksheets()

    'Another thing that might be doable is just marking some cell on every
    'worksheet that indicates whether it should typically be hidden or not
    hide_worksheet FullDatabaseDumpWS
    hide_worksheet QueryResultsWS
    hide_worksheet QueryResults2WS
    hide_worksheet DevToolsWS
    hide_worksheet SAP_DescriptionsUpdateWS

    'Email text read by EmailTemplates.bas; users do not normally edit it
    hide_worksheet EmailTemplatesWS
    'KPI report filled in by GetOrderCount; it must stay visible (this also un-hides a very hidden sheet)
    If OrderCountWS.Visible <> xlSheetVisible Then OrderCountWS.Visible = xlSheetVisible

End Sub

'Hide input worksheet
Private Sub hide_worksheet(input_worksheet As Worksheet)

    If input_worksheet.Visible = xlSheetVisible Then input_worksheet.Visible = xlSheetHidden

End Sub

'Unhide all worksheets in workbook
Sub unhide_worksheets()

    Dim o_worksheet As Worksheet
    For Each o_worksheet In ThisWorkbook.Worksheets
        o_worksheet.Visible = xlSheetVisible
    Next o_worksheet

End Sub

'Update SAP Parameters stored in registry, this is dev utility
Public Sub update_sap_parameters(sap_username As String, sap_password As String)
    ' Update the SAP Username
    SaveSetting "WW_Tools", "Directories", "SAP Username", sap_username
    ' Update the SAP Password
    SaveSetting "WW_Tools", "Directories", "SAP Password", sap_password
End Sub




Sub get_ww_users(department As String, target_range As Range)

    Dim sql_string As String
    sql_string = "SELECT * FROM WW_Prod_Eng_Names WHERE WW_Active = 'Y' AND WW_Initials <> 'N/A' AND WW_Department = '" & department & "'"

    get_sql_recordset PAC1CPE_CONNECTION_STRING, sql_string, target_range

End Sub
