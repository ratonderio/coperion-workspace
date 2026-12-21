VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "WindchillObject"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@Folder "__Modules"
Option Explicit
'@IgnoreModule ProcedureNotUsed

'=====================================================================================
' WindchillObject
'
' Looks up an order's customer and production release forms in Windchill, downloads them,
' checks them out, and checks them back in (optionally with a new file and optionally
' keeping them checked out).
'
' Every order has two release documents (the Windchill document NAME is the order number
' plus a suffix):
'     PC engineer:  customer release  <order>E    production release  <order>ER
'     ME engineer:  customer release  <order>M    production release  <order>MR
' Each document's primary content is an .xlsm named <document name>.xlsm.
'
' Typical use:
'     Dim wc As WindchillObject: Set wc = New WindchillObject
'     If Not wc.get_windchill_data("1100601119", "PC") Then Debug.Print wc.last_error
'     If wc.check_out_customer_release Then
'         ...edit the local file...
'         wc.check_in_customer_release "C:\...\1100601119E.xlsm", True    'save, stay checked out
'         wc.check_in_customer_release , False                            'final check in
'     End If
'
' Every action returns True on success. On False read last_error for the reason.
'
' Two Windchill APIs are used (see windchill/usage-in-ww-tools.md in the repo):
'   REST  /servlet/rest        search by name, file download
'   OData /servlet/odata/...   CSRF token, check out, upload, check in, undo check out
'
' Requires: JsonConverter module, Microsoft Scripting Runtime (Dictionary).
'=====================================================================================

'Windchill locations. OData versions come from windchill/odata.json (DocMgmt v7, PTC v5).
Private Const M_URL_WINDCHILL As String = "https://windchill.fcpm.biz/Windchill"
Private Const M_URL_REST As String = M_URL_WINDCHILL & "/servlet/rest"
Private Const M_URL_ODATA_DOCMGMT As String = M_URL_WINDCHILL & "/servlet/odata/v7/DocMgmt"
Private Const M_URL_ODATA_PTC As String = M_URL_WINDCHILL & "/servlet/odata/v5/PTC"
Private Const M_URL_APP_INFO_PAGE As String = M_URL_WINDCHILL & "/app/#ptc1/tcomp/infoPage?oid="

Private Const M_DOCUMENT_TYPE As String = "wt.doc.WTDocument"
Private Const M_FOLDER_TYPE As String = "wt.folder.SubFolder"
Private Const M_RELEASE_EXTENSION As String = "xlsm"
Private Const M_MIME_XLSM As String = "application/vnd.ms-excel.sheet.macroenabled.12"

'ADODB.Stream constants (late bound, so no extra reference is needed)
Private Const M_STREAM_BINARY As Long = 1
Private Const M_STREAM_SAVE_OVERWRITE As Long = 2

'What this object knows about one Windchill document
Private Type WindchillDoc
    doc_name As String          'Windchill document name, for example 1100601119E
    oid As String               'OID of the checked-in document found by the name search
    working_oid As String       'OID of the working copy while this object has it checked out
    is_checked_out As Boolean   'True while this object holds the check-out
End Type

Private m_order_number As String
Private m_customer As WindchillDoc
Private m_production As WindchillDoc

'Result of the most recent HTTP call
Private m_http_status As Long
Private m_http_text As String
Private m_http_body As Variant

Private m_last_error As String

'===================================================
'                 PUBLIC PROPERTIES
'===================================================

'Why the last action returned False (empty after a success)
Public Property Get last_error() As String
    last_error = m_last_error
End Property

Property Get order_number() As String
    order_number = m_order_number
End Property

Property Get customer_release_name() As String
    customer_release_name = m_customer.doc_name
End Property

Property Get production_release_name() As String
    production_release_name = m_production.doc_name
End Property

Property Get customer_release_OID() As String
    customer_release_OID = m_customer.oid
End Property

Property Get production_release_OID() As String
    production_release_OID = m_production.oid
End Property

'===================================================
'                 PUBLIC: LOOKUP
'===================================================

'Find the customer and production release documents for an order.
'eng_type is "PC" or "ME". Returns True only if BOTH documents were found; the individual
'actions below also work when only one was found.
Public Function get_windchill_data(ByVal order_number_input As String, ByVal eng_type As String) As Boolean

    Dim blank_doc As WindchillDoc
    m_customer = blank_doc
    m_production = blank_doc
    m_last_error = vbNullString
    m_order_number = Trim$(order_number_input)

    If LenB(m_order_number) = 0 Then
        m_last_error = "No order number was supplied."
        Exit Function
    End If

    Select Case UCase$(Trim$(eng_type))
        Case "PC"
            m_customer.doc_name = m_order_number & "E"
            m_production.doc_name = m_order_number & "ER"
        Case "ME"
            m_customer.doc_name = m_order_number & "M"
            m_production.doc_name = m_order_number & "MR"
        Case Else
            m_last_error = "Unknown engineer type '" & eng_type & "' (expected PC or ME)."
            Exit Function
    End Select

    Dim customer_error As String
    m_customer.oid = find_document_oid(m_customer.doc_name)
    customer_error = m_last_error
    m_production.oid = find_document_oid(m_production.doc_name)
    If LenB(customer_error) > 0 Then m_last_error = Trim$(customer_error & " " & m_last_error)

    get_windchill_data = (LenB(m_customer.oid) > 0 And LenB(m_production.oid) > 0)

End Function

'Link to the Windchill folder for an order (folder name = order number). Empty if not found.
Public Function GetFolderUrlByOrderNumber(ByVal orderNumber As String) As String

    Dim folder_oid As String
    folder_oid = search_first_oid(Trim$(orderNumber), M_FOLDER_TYPE)
    GetFolderUrlByOrderNumber = BuildWindchillInfoPageUrl(folder_oid)

End Function

Public Function BuildWindchillInfoPageUrl(ByVal objectOid As String) As String
    If LenB(objectOid) = 0 Then
        BuildWindchillInfoPageUrl = vbNullString
    Else
        BuildWindchillInfoPageUrl = M_URL_APP_INFO_PAGE & url_encode(objectOid)
    End If
End Function

'===================================================
'          PUBLIC: CUSTOMER RELEASE (E / M)
'===================================================

Public Function check_out_customer_release(Optional ByVal note As String = "Checked out from WW Tools") As Boolean
    check_out_customer_release = check_out_doc(m_customer, note)
End Function

Public Function download_customer_release(ByVal target_directory As String) As Boolean
    download_customer_release = download_doc(m_customer, target_directory)
End Function

'Check in the customer release. If local_file is supplied it replaces the document's file first.
'If the document is not checked out yet it is checked out first.
'keep_checked_out = True saves a new version but leaves the document checked out to you.
Public Function check_in_customer_release(Optional ByVal local_file As String = vbNullString, _
                                          Optional ByVal keep_checked_out As Boolean = False, _
                                          Optional ByVal note As String = "Checked in from WW Tools") As Boolean
    check_in_customer_release = check_in_doc(m_customer, local_file, keep_checked_out, note)
End Function

Public Function undo_check_out_customer_release() As Boolean
    undo_check_out_customer_release = undo_check_out_doc(m_customer)
End Function

'===================================================
'         PUBLIC: PRODUCTION RELEASE (ER / MR)
'===================================================

Public Function check_out_production_release(Optional ByVal note As String = "Checked out from WW Tools") As Boolean
    check_out_production_release = check_out_doc(m_production, note)
End Function

Public Function download_production_release(ByVal target_directory As String) As Boolean
    download_production_release = download_doc(m_production, target_directory)
End Function

Public Function check_in_production_release(Optional ByVal local_file As String = vbNullString, _
                                            Optional ByVal keep_checked_out As Boolean = False, _
                                            Optional ByVal note As String = "Checked in from WW Tools") As Boolean
    check_in_production_release = check_in_doc(m_production, local_file, keep_checked_out, note)
End Function

Public Function undo_check_out_production_release() As Boolean
    undo_check_out_production_release = undo_check_out_doc(m_production)
End Function

'===================================================
'          DOCUMENT ACTIONS (shared by both)
'===================================================

Private Function check_out_doc(ByRef doc As WindchillDoc, ByVal note As String) As Boolean

    m_last_error = vbNullString
    If Not doc_is_found(doc) Then Exit Function

    If doc.is_checked_out Then
        check_out_doc = True
        Exit Function
    End If

    'Only touch a document that is plainly checked in; otherwise say what Windchill reports
    Dim checkout_state As String
    If Not read_checkout_state(doc.oid, checkout_state) Then Exit Function
    If StrComp(checkout_state, "Checked in", vbTextCompare) <> 0 Then
        m_last_error = "'" & doc.doc_name & "' is not checked in (Windchill says: " & checkout_state & "). " & _
                       "Check it in or undo the check-out in Windchill first."
        Exit Function
    End If

    If Not http_send("POST", doc_url(doc.oid) & "/PTC.DocMgmt.CheckOut", _
                     "{""CheckOutNote"":""" & json_escape(note) & """}", "application/json", True) Then Exit Function

    'The check-out creates a working copy with its OWN OID; everything after this uses it
    Dim result As Object: Set result = parse_response()
    If result Is Nothing Then Exit Function
    Dim working_oid As String: working_oid = json_text(result, "ID")
    If LenB(working_oid) = 0 Then
        m_last_error = "Windchill checked out '" & doc.doc_name & "' but did not return the working copy ID."
        Exit Function
    End If

    doc.working_oid = working_oid
    doc.is_checked_out = True
    check_out_doc = True

End Function

Private Function check_in_doc(ByRef doc As WindchillDoc, ByVal local_file As String, _
                              ByVal keep_checked_out As Boolean, ByVal note As String) As Boolean

    m_last_error = vbNullString
    If Not doc_is_found(doc) Then Exit Function

    If Not doc.is_checked_out Then
        If Not check_out_doc(doc, note) Then Exit Function
    End If

    'If a new file was supplied it replaces the primary file of the working copy.
    'replace_doc_file undoes the check-out itself if it fails, so nothing is left half done.
    If LenB(local_file) > 0 Then
        If Not replace_doc_file(doc, local_file) Then Exit Function
    End If

    Dim body As String
    body = "{""CheckInNote"":""" & json_escape(note) & """,""KeepCheckedOut"":" & IIf(keep_checked_out, "true", "false") & "}"
    If Not http_send("POST", doc_url(doc.working_oid) & "/PTC.DocMgmt.CheckIn", body, "application/json", True) Then Exit Function

    Dim result As Object: Set result = parse_response()
    If result Is Nothing Then Exit Function
    Dim returned_oid As String: returned_oid = json_text(result, "ID")
    If LenB(returned_oid) = 0 Then
        m_last_error = "Windchill checked in '" & doc.doc_name & "' but did not return its ID."
        Exit Function
    End If

    If keep_checked_out Then
        'Windchill saved a new version and gave back a NEW working copy to keep editing
        doc.working_oid = returned_oid
    Else
        doc.oid = returned_oid
        doc.working_oid = vbNullString
        doc.is_checked_out = False
    End If
    check_in_doc = True

End Function

Private Function undo_check_out_doc(ByRef doc As WindchillDoc) As Boolean

    m_last_error = vbNullString
    If Not doc.is_checked_out Then
        m_last_error = "'" & doc.doc_name & "' is not checked out by this object, so there is nothing to undo here."
        Exit Function
    End If

    If Not http_send("POST", doc_url(doc.working_oid) & "/PTC.DocMgmt.UndoCheckOut", "{}", "application/json", True) Then Exit Function

    doc.working_oid = vbNullString
    doc.is_checked_out = False
    undo_check_out_doc = True

End Function

Private Function download_doc(ByRef doc As WindchillDoc, ByVal target_directory As String) As Boolean

    m_last_error = vbNullString
    If Not doc_is_found(doc) Then Exit Function

    If LenB(target_directory) = 0 Then
        m_last_error = "No download folder was supplied."
        Exit Function
    End If
    If Right$(target_directory, 1) <> "\" Then target_directory = target_directory & "\"
    If LenB(Dir$(target_directory, vbDirectory)) = 0 Then
        m_last_error = "Download folder does not exist: " & target_directory
        Exit Function
    End If

    'While checked out, the working copy holds the newest content
    Dim file_name As String: file_name = doc.doc_name & "." & M_RELEASE_EXTENSION
    Dim url As String
    url = M_URL_REST & "/files/downloadDoc/" & effective_oid(doc) & "/" & url_encode(file_name)
    If Not http_send("GET", url, , , False, True) Then Exit Function

    On Error GoTo save_failed

    'A real .xlsm is a zip file ("PK"). Anything else is an error page, not a workbook.
    If IsEmpty(m_http_body) Then
        m_last_error = "Windchill returned an empty file for '" & doc.doc_name & "'."
        Exit Function
    End If
    Dim bytes() As Byte: bytes = m_http_body
    If UBound(bytes) < 3 Then
        m_last_error = "Windchill returned an empty file for '" & doc.doc_name & "'."
        Exit Function
    End If
    If bytes(0) <> 80 Or bytes(1) <> 75 Then
        m_last_error = "Windchill did not return a workbook for '" & doc.doc_name & "' (the response was not an .xlsm file)."
        Exit Function
    End If

    write_file_bytes target_directory & file_name, m_http_body
    download_doc = True
    Exit Function

save_failed:
    m_last_error = "Could not save " & target_directory & file_name & ": " & Err.Description & _
                   " (is the file open in Excel?)"

End Function

'Replace the primary file of a CHECKED-OUT document with a local file.
'Windchill refuses a second primary file, so the old one is removed from the WORKING COPY first
'(the checked-in version is untouched). If any step after that fails, the check-out is undone so
'the working copy can never be checked in without its file.
Private Function replace_doc_file(ByRef doc As WindchillDoc, ByVal local_file As String) As Boolean

    Dim file_name As String
    Dim file_bytes As Variant
    Dim body_stream As Object
    Dim body_bytes As Variant
    Dim boundary As String
    Dim preamble As String
    Dim stage1 As Object
    Dim cache As Object
    Dim stream_id As String
    Dim file_slot As String
    Dim master_url As String
    Dim replica_url As String
    Dim stage2 As Object
    Dim content_info As Object
    Dim original_error As String

    If Not doc.is_checked_out Then
        m_last_error = "'" & doc.doc_name & "' must be checked out before its file can be replaced."
        Exit Function
    End If
    If LenB(Dir$(local_file)) = 0 Then
        m_last_error = "File not found: " & local_file
        Exit Function
    End If
    If StrComp(Mid$(local_file, InStrRev(local_file, ".") + 1), M_RELEASE_EXTENSION, vbTextCompare) <> 0 Then
        m_last_error = "Release forms must be ." & M_RELEASE_EXTENSION & " files: " & local_file
        Exit Function
    End If

    'Read the local file before touching Windchill, so an unreadable file cannot strand anything.
    On Error GoTo read_failed
    file_bytes = read_file_bytes(local_file)
    On Error GoTo 0

    file_name = doc.doc_name & "." & M_RELEASE_EXTENSION

    On Error GoTo unexpected

    'Remove the old primary file from the working copy (404 = it had none, which is fine)
    If Not http_send("DELETE", doc_url(doc.working_oid) & "/PrimaryContent", , , True, , 404) Then GoTo failed

    'Stage 1: ask Windchill where to put the file
    If Not http_send("POST", doc_url(doc.working_oid) & "/PTC.DocMgmt.UploadStage1Action", _
                     "{""NoOfFiles"":1}", "application/json", True) Then GoTo failed
    Set stage1 = parse_response()
    If stage1 Is Nothing Then GoTo failed
    Set cache = stage1.Item("value").Item(1)
    stream_id = value_text(cache.Item("StreamIds").Item(1))
    file_slot = value_text(cache.Item("FileNames").Item(1))
    master_url = CStr(cache.Item("MasterUrl"))
    replica_url = CStr(cache.Item("ReplicaUrl"))

    'Stage 2: send the bytes as multipart form data. The order of the parts matters.
    boundary = "----WWToolsBoundary" & Format$(Now, "yyyymmddhhnnss") & CStr(CLng(Timer * 1000))
    preamble = "--" & boundary & vbCrLf & _
               "Content-Disposition: form-data; name=""Master_URL""" & vbCrLf & vbCrLf & master_url & vbCrLf & _
               "--" & boundary & vbCrLf & _
               "Content-Disposition: form-data; name=""CacheDescriptor_array""" & vbCrLf & vbCrLf & _
               stream_id & ":" & file_slot & ":" & stream_id & ";" & vbCrLf & _
               "--" & boundary & vbCrLf & _
               "Content-Disposition: form-data; name=""" & stream_id & """; filename=""" & file_name & """" & vbCrLf & _
               "Content-Type: " & M_MIME_XLSM & vbCrLf & vbCrLf

    Set body_stream = CreateObject("ADODB.Stream")
    With body_stream
        .Type = M_STREAM_BINARY
        .Open
        .Write ansi_bytes(preamble)
        .Write file_bytes
        .Write ansi_bytes(vbCrLf & "--" & boundary & "--" & vbCrLf)
        .Position = 0
        body_bytes = .Read
        .Close
    End With

    If Not http_send("POST", replica_url, body_bytes, "multipart/form-data; boundary=" & boundary) Then GoTo failed
    Set stage2 = parse_response()
    If stage2 Is Nothing Then GoTo failed
    Set content_info = stage2.Item("contentInfos").Item(1)

    'Stage 3: attach the uploaded file to the working copy as its primary content
    If Not http_send("POST", doc_url(doc.working_oid) & "/PTC.DocMgmt.UploadStage3Action", _
                     "{""ContentInfo"":[{""StreamId"":" & value_text(content_info.Item("streamId")) & _
                     ",""EncodedInfo"":""" & json_escape(CStr(content_info.Item("encodedInfo"))) & """" & _
                     ",""FileName"":""" & json_escape(file_name) & """" & _
                     ",""PrimaryContent"":true" & _
                     ",""MimeType"":""" & M_MIME_XLSM & """" & _
                     ",""FileSize"":" & value_text(content_info.Item("fileSize")) & "}]}", _
                     "application/json", True) Then GoTo failed

    replace_doc_file = True
    Exit Function

read_failed:
    m_last_error = "Could not read " & local_file & ": " & Err.Description
    Exit Function

unexpected:
    m_last_error = "Unexpected problem while uploading '" & doc.doc_name & "': " & Err.Description
    Resume failed

failed:
    On Error GoTo 0
    original_error = m_last_error
    If undo_check_out_doc(doc) Then
        m_last_error = original_error & " The check-out was undone, so Windchill still has the original file."
    Else
        m_last_error = original_error & " The automatic undo of the check-out also failed (" & m_last_error & _
                       "). Undo the check-out of '" & doc.doc_name & "' in Windchill before continuing."
    End If

End Function

'===================================================
'              WINDCHILL LOOKUPS
'===================================================

Private Function doc_is_found(ByRef doc As WindchillDoc) As Boolean
    If LenB(doc.oid) = 0 Then
        If LenB(doc.doc_name) = 0 Then
            m_last_error = "Call get_windchill_data first."
        Else
            m_last_error = "'" & doc.doc_name & "' was not found in Windchill."
        End If
    Else
        doc_is_found = True
    End If
End Function

'The OID to download from: the working copy while checked out, otherwise the checked-in document
Private Function effective_oid(ByRef doc As WindchillDoc) As String
    If doc.is_checked_out Then
        effective_oid = doc.working_oid
    Else
        effective_oid = doc.oid
    End If
End Function

Private Function find_document_oid(ByVal doc_name As String) As String
    find_document_oid = search_first_oid(doc_name, M_DOCUMENT_TYPE)
    If LenB(find_document_oid) = 0 And LenB(m_last_error) = 0 Then
        m_last_error = "'" & doc_name & "' was not found in Windchill."
    End If
End Function

'Search Windchill by exact name and return the OID of the first match ("" if none or on error)
Private Function search_first_oid(ByVal object_name As String, ByVal type_id As String) As String

    m_last_error = vbNullString
    If LenB(object_name) = 0 Then Exit Function

    Dim url As String
    url = M_URL_REST & "/search/objects?$filter=" & url_encode("name eq '" & Replace(object_name, "'", "''") & "'") & _
          "&typeId=" & url_encode(type_id)
    If Not http_send("GET", url) Then Exit Function

    Dim result As Object: Set result = parse_response()
    If result Is Nothing Then Exit Function

    On Error GoTo bad_response
    If result.Item("items").Count > 0 Then search_first_oid = CStr(result.Item("items").Item(1).Item("id"))
    Exit Function

bad_response:
    m_last_error = "Unexpected search response from Windchill: " & Err.Description

End Function

Private Function read_checkout_state(ByVal oid As String, ByRef checkout_state As String) As Boolean

    If Not http_send("GET", doc_url(oid) & "?$select=CheckoutState") Then Exit Function

    Dim result As Object: Set result = parse_response()
    If result Is Nothing Then Exit Function

    checkout_state = json_text(result, "CheckoutState")
    read_checkout_state = True

End Function

'===================================================
'                  HTTP (one place)
'===================================================

'Send one request. Returns True for any 2xx status (or also_ok_status). Otherwise returns False and
'fills last_error. The reply is left in m_http_status and m_http_text (or m_http_body for binary).
'with_csrf fetches a fresh CSRF token first and sends it; Windchill requires it on every write.
Private Function http_send(ByVal method As String, ByVal url As String, _
                           Optional ByVal body As Variant, _
                           Optional ByVal content_type As String = vbNullString, _
                           Optional ByVal with_csrf As Boolean = False, _
                           Optional ByVal want_binary As Boolean = False, _
                           Optional ByVal also_ok_status As Long = 0) As Boolean

    Dim csrf_name As String
    Dim csrf_value As String
    If with_csrf Then
        If Not get_csrf_token(csrf_name, csrf_value) Then Exit Function
    End If

    m_http_status = 0
    m_http_text = vbNullString
    m_http_body = Empty

    Dim http_request As Object
    On Error GoTo send_failed
    Set http_request = CreateObject("MSXML2.XMLHTTP")
    With http_request
        .Open method, url, False
        If want_binary Then
            .setRequestHeader "Accept", "*/*"
        Else
            .setRequestHeader "Accept", "application/json"
        End If
        'MSXML2.XMLHTTP uses the Internet Explorer cache. Without these headers a repeated GET (such as
        'the name search after a check-in, when the OID has changed) can be answered with a stale copy.
        If method = "GET" Then
            .setRequestHeader "Cache-Control", "no-cache"
            .setRequestHeader "If-Modified-Since", "Sat, 1 Jan 2000 00:00:00 GMT"
        End If
        If LenB(content_type) > 0 Then .setRequestHeader "Content-Type", content_type
        If with_csrf Then .setRequestHeader csrf_name, csrf_value
        If IsMissing(body) Then
            .send
        Else
            .send body
        End If
        m_http_status = .Status
        If want_binary And .Status = 200 Then
            m_http_body = .responseBody
        Else
            m_http_text = .responseText
        End If
    End With
    On Error GoTo 0

    If (m_http_status >= 200 And m_http_status < 300) Or (also_ok_status <> 0 And m_http_status = also_ok_status) Then
        http_send = True
    Else
        m_last_error = method & " " & short_url(url) & " failed: HTTP " & m_http_status & " - " & http_error_text(m_http_text)
    End If
    Exit Function

send_failed:
    m_last_error = method & " " & short_url(url) & " could not be sent: " & Err.Description

End Function

Private Function get_csrf_token(ByRef header_name As String, ByRef header_value As String) As Boolean

    If Not http_send("GET", M_URL_ODATA_PTC & "/GetCSRFToken()") Then Exit Function

    Dim token As Object: Set token = parse_response()
    If token Is Nothing Then Exit Function

    header_name = json_text(token, "NonceKey")
    header_value = json_text(token, "NonceValue")
    If LenB(header_name) = 0 Or LenB(header_value) = 0 Then
        m_last_error = "Windchill did not return a CSRF token."
        Exit Function
    End If
    get_csrf_token = True

End Function

'===================================================
'                    HELPERS
'===================================================

Private Function doc_url(ByVal oid As String) As String
    doc_url = M_URL_ODATA_DOCMGMT & "/Documents('" & oid & "')"
End Function

Private Function parse_response() As Object
    On Error GoTo parse_failed
    Set parse_response = JsonConverter.ParseJson(m_http_text)
    Exit Function
parse_failed:
    m_last_error = "Windchill sent a reply that could not be read: " & Left$(Replace(m_http_text, vbCrLf, " "), 200)
End Function

'Text of a key in a parsed JSON object ("" if the key is missing or null)
Private Function json_text(ByVal node As Object, ByVal key As String) As String
    If node.Exists(key) Then
        If Not IsNull(node.Item(key)) Then json_text = CStr(node.Item(key))
    End If
End Function

'JSON numbers can arrive as Double or String; write whole numbers without exponent or decimals
Private Function value_text(ByVal value As Variant) As String
    If IsNumeric(value) Then
        value_text = Format$(CDbl(value), "0")
    Else
        value_text = CStr(value)
    End If
End Function

Private Function http_error_text(ByVal response_text As String) As String
    'OData errors look like {"error":{"code":"...","message":"..."}}
    Dim parsed As Object
    On Error Resume Next
    Set parsed = JsonConverter.ParseJson(response_text)
    If Not parsed Is Nothing Then
        If parsed.Exists("error") Then http_error_text = CStr(parsed.Item("error").Item("message"))
    End If
    On Error GoTo 0
    If LenB(http_error_text) = 0 Then http_error_text = Left$(Replace(response_text, vbCrLf, " "), 200)
End Function

Private Function short_url(ByVal url As String) As String
    short_url = Replace(Left$(url, InStr(url & "?", "?") - 1), M_URL_WINDCHILL, vbNullString)
End Function

Private Function json_escape(ByVal text As String) As String
    text = Replace(text, "\", "\\")
    text = Replace(text, """", "\""")
    text = Replace(text, vbCrLf, "\n")
    text = Replace(text, vbCr, "\n")
    text = Replace(text, vbLf, "\n")
    text = Replace(text, vbTab, "\t")
    json_escape = text
End Function

'Percent-encode text for use in a URL (UTF-8)
Private Function url_encode(ByVal text As String) As String

    Dim i As Long
    Dim code As Long
    Dim result As String

    For i = 1 To Len(text)
        code = AscW(Mid$(text, i, 1))
        If code < 0 Then code = code + 65536
        Select Case code
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126    '0-9 A-Z a-z - . _ ~
                result = result & Chr$(code)
            Case Is < 128
                result = result & "%" & Right$("0" & Hex$(code), 2)
            Case Is < 2048
                result = result & "%" & Hex$(192 + code \ 64) & "%" & Hex$(128 + code Mod 64)
            Case Else
                result = result & "%" & Hex$(224 + code \ 4096) & "%" & Hex$(128 + (code \ 64) Mod 64) & "%" & Hex$(128 + code Mod 64)
        End Select
    Next i

    url_encode = result

End Function

'Text as a byte array (ANSI). StrConv returns a String, which a binary ADODB.Stream will not accept,
'so it is copied into a Byte() first.
Private Function ansi_bytes(ByVal text As String) As Variant
    Dim converted() As Byte
    converted = StrConv(text, vbFromUnicode)
    ansi_bytes = converted
End Function

Private Function read_file_bytes(ByVal path As String) As Variant
    Dim file_stream As Object: Set file_stream = CreateObject("ADODB.Stream")
    With file_stream
        .Type = M_STREAM_BINARY
        .Open
        .LoadFromFile path
        read_file_bytes = .Read
        .Close
    End With
End Function

Private Sub write_file_bytes(ByVal path As String, ByVal bytes As Variant)
    Dim file_stream As Object: Set file_stream = CreateObject("ADODB.Stream")
    With file_stream
        .Type = M_STREAM_BINARY
        .Open
        .Write bytes
        .SaveToFile path, M_STREAM_SAVE_OVERWRITE
        .Close
    End With
End Sub
