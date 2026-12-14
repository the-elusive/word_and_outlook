Attribute VB_Name = "modExportMailForSpecificPeriod"
Option Explicit
' *** buymeacoffee.com/the.elusive ***

'==============================================================================
' ExportMailForSpecificPeriod  (v20)
'
' Asks for a period (last 48 hours / 7/30/90/180 days or year; Esc = 48 hours), walks every mail folder
' in your Outlook profile and builds one workbook on your Desktop:
'   "Folder Counts"  one row per folder (message counts, 0s greyed) - tblFolderCounts
'   "Messages"       one row per message, with an "Open" link       - tblMessages
'   "Attachments"    one row per attachment (EntryID + name)        - tblAttachments
'   "About IDs"      text box explaining the ID columns
'
' The Messages tab's columns are set in MessageColumns: one line per column,
' apostrophe a line to leave that column out.
'
' The workbook also gets two pieces of VBA:
'   ThisWorkbook  - click "Open" on a message row to open it in Outlook
'   modFormatLO   - FormatLO macro for tidying the active sheet's table
' so it is saved as .xlsm. Writing that VBA requires Excel's "Trust access to
' the VBA project object model" option. If it's off, the file is saved as
' .xlsx without the links or FormatLO; you can still select a row in Excel and
' run OpenSelectedExcelMessage here in Outlook to open that row's message.
'
' "Last 48 hours" = the 48 hours up to the moment you run it.
' "Last N days" = today plus the previous N-1 days, from 00:00.
' "Last year"   = from tomorrow's date one year ago (e.g. run on 2 Dec 2026 ->
'                from 3 Dec 2025), so a 29 Feb in the period doesn't shift it.
' Only real mail items are exported; drafts / unsent items, meeting requests
' and delivery reports are skipped.
'==============================================================================

'----- Settings ---------------------------------------------------------------
Private Const INCLUDE_ALL_STORES As Boolean = True   ' False = default mailbox only
Private Const RESOLVE_SMTP As Boolean = True         ' True = real SMTP addresses (slower on Exchange)
Private Const SKIP_FOLDERS As String = "|Sync Issues|Conflicts|Local Failures|Server Failures|"
Private Const MAX_COL_WIDTH As Double = 60           ' cap for auto-fitted column widths

'----- Look of every tab that holds a table -----------------------------------
Private Const TABLE_ROW As Long = 7                  ' table starts at B7:
Private Const TABLE_COL As Long = 2                  '   rows 1-6 (button, visible rows) and column A as margins
Private Const LABEL_ROW As Long = 5                  ' "Visible rows: n." goes in B5
Private Const BUTTON_TOP_ROW As Long = 2             ' Format button covers rows 2-3 ...
Private Const BUTTON_ROWS As Long = 2
Private Const BUTTON_WIDTH As Double = 56.25         ' ... and is as wide as a width-10 column
Private Const STRIPE_FILL As Long = &HEFCEF2         ' RGB(242, 206, 239) - Stripe / One columns
Private Const MARGIN_COL_WIDTH As Double = 2         ' width of column A
Private Const SHEET_BG As Long = &H8B3D48            ' RGB(72, 61, 139) - sheet background

'----- MAPI property tags -----------------------------------------------------
Private Const PR_SMTP_ADDRESS As String = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"
Private Const PR_SENDER_SMTP_ADDRESS As String = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
Private Const PR_INTERNET_MESSAGE_ID As String = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
Private Const PR_LAST_VERB_EXECUTED As String = "http://schemas.microsoft.com/mapi/proptag/0x10810003"
Private Const PR_LAST_VERB_EXECUTION_TIME As String = "http://schemas.microsoft.com/mapi/proptag/0x10820040"
Private Const PR_ATTACHMENT_HIDDEN As String = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"
Private Const PR_ATTACH_FLAGS As String = "http://schemas.microsoft.com/mapi/proptag/0x37140003"

'----- Excel number formats ---------------------------------------------------
Private Const F_TEXT As String = "@"
Private Const F_DATE As String = "yyyy-mm-dd hh:mm:ss"
Private Const F_INT As String = "0"
Private Const F_DEC As String = "0.0"
Private Const F_GEN As String = "General"   ' needed for formula columns

'----- Module state -----------------------------------------------------------
Private m_Detail As Collection      ' each item = Variant array (one message)
Private m_Summary As Collection     ' each item = Variant array (one folder)
Private m_StartDate As Date
Private m_Period As String          ' e.g. "7 days", "1 year"
Private m_Attach As Collection      ' each item = Array(Stripe, EntryID, Attachment Name)

'----- Period picker (Windows task dialog) ------------------------------------
Private Declare PtrSafe Function TaskDialogIndirect Lib "comctl32.dll" (ByVal pTaskConfig As LongPtr, _
    ByRef pnButton As Long, ByVal pnRadioButton As LongPtr, ByVal pfVerificationFlagChecked As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, _
    ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
#If Win64 Then
Private Const PTR_SIZE As Long = 8
#Else
Private Const PTR_SIZE As Long = 4
#End If

'----- Bringing Excel to the front --------------------------------------------
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long

'----- Message fields (slots in each collected row; NOT the output order) -----
Private Enum MsgField
    mfOpen = 0
    mfMailbox
    mfFolder
    mfFolderPath
    mfReceived
    mfSent
    mfFromName
    mfFromEmail
    mfTo
    mfCC
    mfBCC
    mfPriority
    mfSubject
    mfUnread
    mfFlag
    mfCategories
    mfAttachments
    mfAttachmentNames
    mfSizeKB
    mfSensitivity
    mfLastAction
    mfLastActionTime
    mfConversation
    mfMessageClass
    mfInternetMessageID
    mfEntryID
    mfStoreID
    mfStripe            ' formula column, filled in Excel
    mfCount             ' keep last: number of fields
End Enum


'==============================================================================
' MESSAGES TAB LAYOUT
' One line per column, in output order. To leave a column out, put an
' apostrophe at the start of its line. Lines can also be moved to reorder.
' Note: Open, EntryID and StoreID are all needed for the click-to-open links;
'       Stripe needs Folder.
'==============================================================================
Private Function MessageColumns() As Collection
    Dim c As New Collection
    '         field                 header                  format
    AddCol c, mfStripe,             "Stripe",               F_GEN
    AddCol c, mfOpen,               "Open",                 F_TEXT
    AddCol c, mfMailbox,            "Mailbox",              F_TEXT
    AddCol c, mfFolder,             "Folder",               F_TEXT
    AddCol c, mfFolderPath,         "Folder Path",          F_TEXT
    AddCol c, mfReceived,           "Received",             F_DATE
    AddCol c, mfSent,               "Sent",                 F_DATE
    AddCol c, mfFromName,           "From Name",            F_TEXT
    AddCol c, mfFromEmail,          "From Email",           F_TEXT
    AddCol c, mfTo,                 "To",                   F_TEXT
    AddCol c, mfCC,                 "CC",                   F_TEXT
    AddCol c, mfBCC,                "BCC",                  F_TEXT
    AddCol c, mfPriority,           "Priority",             F_TEXT
    AddCol c, mfSubject,            "Subject",              F_TEXT
    AddCol c, mfUnread,             "Unread",               F_TEXT
    AddCol c, mfFlag,               "Flag",                 F_TEXT
    AddCol c, mfCategories,         "Categories",           F_TEXT
    AddCol c, mfAttachments,        "Attachments",          F_INT
    AddCol c, mfAttachmentNames,    "Attachment Names",     F_TEXT
    AddCol c, mfSizeKB,             "Size (KB)",            F_DEC
    AddCol c, mfSensitivity,        "Sensitivity",          F_TEXT
    AddCol c, mfLastAction,         "Last Action",          F_TEXT
    AddCol c, mfLastActionTime,     "Last Action Time",     F_DATE
    AddCol c, mfConversation,       "Conversation",         F_TEXT
    AddCol c, mfMessageClass,       "Message Class",        F_TEXT
    AddCol c, mfInternetMessageID,  "Internet Message-ID",  F_TEXT
    AddCol c, mfEntryID,            "EntryID",              F_TEXT
    AddCol c, mfStoreID,            "StoreID",              F_TEXT
    Set MessageColumns = c
End Function

Private Sub AddCol(ByVal c As Collection, ByVal fld As MsgField, ByVal header As String, ByVal fmt As String)
    c.Add Array(fld, header, fmt)
End Sub


'==============================================================================
' ENTRY POINT - run this one
'==============================================================================
Public Sub ExportMailForSpecificPeriod()
    Dim t As Single, desk As String, basePath As String, savedPath As String
    Dim hasCode As Boolean, hasLinks As Boolean, msg As String
    Dim st As Outlook.Store

    m_StartDate = ChoosePeriod(m_Period)        ' 48 hours / 7 / 30 / 90 / 180 days or 1 year (Esc = 48 hours)

    t = Timer
    Set m_Detail = New Collection
    Set m_Summary = New Collection
    Set m_Attach = New Collection

    ' Works with OneDrive-redirected desktops too
    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    basePath = desk & "\" & Format(Now, "yyyy-mm-dd_hh-nn-ss") & _
               "_Outlook_Mail_last_" & Replace(m_Period, " ", "_")   ' extension added on save

    '--- 1. Scan Outlook ------------------------------------------------------
    If INCLUDE_ALL_STORES Then
        For Each st In Application.Session.Stores
            ProcessStore st
        Next st
    Else
        ProcessStore Application.Session.DefaultStore
    End If

    '--- 2. Write the workbook -----------------------------------------------
    If Not WriteWorkbook(basePath, savedPath, hasCode, hasLinks) Then Exit Sub

    msg = "Done in " & Format(Timer - t, "0.0") & " seconds." & vbCrLf & vbCrLf & _
          m_Detail.Count & " messages from the last " & m_Period & vbCrLf & _
          "(since " & Format(m_StartDate, "dd mmm yyyy") & ") across " & m_Summary.Count & " folders," & vbCrLf & _
          "with " & m_Attach.Count & " attachments." & vbCrLf & vbCrLf & _
          "Saved to your Desktop:" & vbCrLf & Mid$(savedPath, InStrRev(savedPath, "\") + 1)

    If hasCode And Not hasLinks Then
        msg = msg & vbCrLf & vbCrLf & _
              "No 'Open' links: the Open, EntryID or StoreID column is switched" & vbCrLf & _
              "off in MessageColumns."
    ElseIf Not hasCode Then
        msg = msg & vbCrLf & vbCrLf & _
              "The 'Open' links and the FormatLO macro weren't added because Excel" & vbCrLf & _
              "blocks macros from writing code. To get them, tick this in Excel and" & vbCrLf & _
              "run the export again:" & vbCrLf & _
              "File > Options > Trust Center > Trust Center Settings > Macro Settings >" & vbCrLf & _
              "'Trust access to the VBA project object model'" & vbCrLf & vbCrLf & _
              "Meanwhile: select a row on the Messages sheet, then run" & vbCrLf & _
              "OpenSelectedExcelMessage in Outlook."
    End If

    msg = msg & vbCrLf & vbCrLf & "Press OK to open the spreadsheet (or Escape to cancel)."

    If MsgBox(msg, vbOKCancel + vbInformation, "Outlook export") = vbOK Then
        OpenInExcel savedPath
    Else
        MsgBox "You opted not to open """ & Mid$(savedPath, InStrRev(savedPath, "\") + 1) & """." & vbCrLf & _
               "It's on your desktop should you need it.", vbInformation, "Outlook export"
    End If

    Set m_Detail = Nothing
    Set m_Summary = Nothing
    Set m_Attach = Nothing
End Sub


'==============================================================================
' Period picker: a Windows task dialog with six buttons. Esc (or the X) and
' Enter both give the last 48 hours. Returns the start (now minus 48 hours, or 00:00 for day periods) and sets
' label to e.g. "30 days" / "1 year". If the task dialog isn't available, a
' numbered InputBox is used instead.
'==============================================================================
Private Function ChoosePeriod(ByRef label As String) As Date
    Const TDF_POSITION_RELATIVE_TO_WINDOW As Long = &H1000
    Const TDF_ALLOW_DIALOG_CANCELLATION As Long = &H8
    Const TDF_USE_COMMAND_LINKS As Long = &H10
    Dim ids As Variant, caps As Variant, sCaps(0 To 5) As String
    Dim sTitle As String, sMain As String, sContent As String
    Dim btn() As Byte, cfg() As Byte, P As Long, bSize As Long, cfgSize As Long
    Dim i As Long, n As Long, chosen As Long, hr As Long

    caps = Array("Last 48 hours", "Last 7 days", "Last 30 days", "Last 90 days", "Last 180 days", "Last year")
    ids = Array(1048, 1007, 1030, 1090, 1180, 1365)
    n = UBound(ids) + 1
    P = PTR_SIZE

    ' TASKDIALOG_BUTTON[] (1-byte packed): int id, PCWSTR text
    bSize = 4 + P
    ReDim btn(0 To bSize * n - 1)
    For i = 0 To n - 1
        sCaps(i) = caps(i)
        PutLong btn, i * bSize, CLng(ids(i))
        PutPtr btn, i * bSize + 4, StrPtr(sCaps(i))
    Next i

    sTitle = "Outlook export"
    sMain = "Export messages received in the:"
    sContent = "Last year starts " & Format(DateAdd("yyyy", -1, Date) + 1, "d mmm yyyy") & "." & vbLf & _
               "Esc = last 48 hours."

    ' TASKDIALOGCONFIG (1-byte packed); offsets work for 32- and 64-bit Office
    cfgSize = 32 + 16 * P
    ReDim cfg(0 To cfgSize - 1)
    PutLong cfg, 0, cfgSize                                   ' cbSize
    PutPtr cfg, 4, GetForegroundWindow()                      ' hwndParent
    PutLong cfg, 4 + 2 * P, TDF_ALLOW_DIALOG_CANCELLATION Or TDF_USE_COMMAND_LINKS _
                            Or TDF_POSITION_RELATIVE_TO_WINDOW  ' dwFlags
    PutPtr cfg, 12 + 2 * P, StrPtr(sTitle)                    ' pszWindowTitle
    PutPtr cfg, 12 + 4 * P, StrPtr(sMain)                     ' pszMainInstruction
    PutPtr cfg, 12 + 5 * P, StrPtr(sContent)                  ' pszContent
    PutLong cfg, 12 + 6 * P, n                                ' cButtons
    PutPtr cfg, 16 + 6 * P, VarPtr(btn(0))                    ' pButtons
    PutLong cfg, 16 + 7 * P, CLng(ids(0))                     ' nDefaultButton

    On Error Resume Next
    hr = TaskDialogIndirect(VarPtr(cfg(0)), chosen, 0, 0)
    If Err.Number <> 0 Or hr <> 0 Then chosen = PeriodFromInputBox()
    On Error GoTo 0

    Select Case chosen
        Case 1007: label = "7 days":   ChoosePeriod = Date - 6
        Case 1030: label = "30 days":  ChoosePeriod = Date - 29
        Case 1090: label = "90 days":  ChoosePeriod = Date - 89
        Case 1180: label = "180 days": ChoosePeriod = Date - 179
        Case 1365: label = "1 year":   ChoosePeriod = DateAdd("yyyy", -1, Date) + 1   ' tomorrow, a year ago
        Case Else: label = "48 hours": ChoosePeriod = Now - 2                        ' Esc / X / anything else
    End Select
End Function

' Fallback if the task dialog can't be shown
Private Function PeriodFromInputBox() As Long
    Dim ans As String
    ans = InputBox("Export messages received in the:" & vbLf & vbLf & _
                   "1 = Last 48 hours" & vbLf & "2 = Last 7 days" & vbLf & "3 = Last 30 days" & vbLf & _
                   "4 = Last 90 days" & vbLf & "5 = Last 180 days" & vbLf & "6 = Last year" & vbLf & vbLf & _
                   "(Esc = last 48 hours)", _
                   "Outlook export", "1")
    Select Case Trim$(ans)
        Case "2": PeriodFromInputBox = 1007
        Case "3": PeriodFromInputBox = 1030
        Case "4": PeriodFromInputBox = 1090
        Case "5": PeriodFromInputBox = 1180
        Case "6": PeriodFromInputBox = 1365
        Case Else: PeriodFromInputBox = 1048
    End Select
End Function

Private Sub PutLong(ByRef b() As Byte, ByVal off As Long, ByVal v As Long)
    CopyMemory VarPtr(b(off)), VarPtr(v), 4
End Sub

Private Sub PutPtr(ByRef b() As Byte, ByVal off As Long, ByVal v As LongPtr)
    CopyMemory VarPtr(b(off)), VarPtr(v), PTR_SIZE
End Sub

'==============================================================================
' Opens the saved workbook in Excel and brings Excel to the front
'==============================================================================
Private Sub OpenInExcel(ByVal path As String)
    Dim xl As Object, wb As Object, h As LongPtr

    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    If xl Is Nothing Then Set xl = CreateObject("Excel.Application")
    On Error GoTo Fail
    If xl Is Nothing Then GoTo Fail

    Set wb = xl.Workbooks.Open(path)
    xl.Visible = True
    xl.UserControl = True                       ' stays open after this macro lets go of it
    wb.Activate

    On Error Resume Next                        ' focus is a nicety
    h = xl.Hwnd
    If IsIconic(h) Then ShowWindow h, 9         ' SW_RESTORE if minimised
    SetForegroundWindow h
    Exit Sub

Fail:
    MsgBox "Couldn't open the spreadsheet in Excel:" & vbCrLf & path & vbCrLf & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbExclamation, "Outlook export"
End Sub


'==============================================================================
' Fallback opener, run from OUTLOOK: opens the message for the row that's
' currently selected on the Messages sheet in Excel.
'==============================================================================
Public Sub OpenSelectedExcelMessage()
    Dim xl As Object, ws As Object, lo As Object, itm As Object
    Dim r As Long, eid As String, sid As String, where As String
    Dim eCol As Long, sCol As Long

    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    If xl Is Nothing Then
        MsgBox "Excel isn't running.", vbExclamation, "Open message"
        Exit Sub
    End If
    Set ws = xl.ActiveSheet

    ' With 2+ export workbooks open, say which file/sheet Outlook is looking at
    If CountExportWorkbooks(xl) >= 2 Then
        where = vbCrLf & vbCrLf & "Currently looking at:" & vbCrLf & _
                "File:  " & xl.ActiveWorkbook.Name & vbCrLf & _
                "Tab:   " & ws.Name
    End If

    Set lo = ws.ListObjects("tblMessages")
    If lo Is Nothing Then
        MsgBox "Select a row on the Messages tab first." & where, vbExclamation, "Open message"
        Exit Sub
    End If

    eCol = 0: eCol = lo.ListColumns("EntryID").Range.Column
    sCol = 0: sCol = lo.ListColumns("StoreID").Range.Column
    If eCol = 0 Or sCol = 0 Then
        MsgBox "This export doesn't include both the EntryID and StoreID columns, " & _
               "so messages can't be opened from it." & where, vbExclamation, "Open message"
        Exit Sub
    End If

    r = xl.ActiveCell.Row
    eid = CStr(ws.Cells(r, eCol).Value)
    sid = CStr(ws.Cells(r, sCol).Value)
    If Len(eid) = 0 Or r = lo.HeaderRowRange.Row Then
        MsgBox "Select a message row on the Messages tab (not the header)." & where, vbExclamation, "Open message"
        Exit Sub
    End If

    Err.Clear
    Set itm = Application.Session.GetItemFromID(eid, sid)
    If itm Is Nothing Then
        MsgBox "Outlook couldn't find this message. It has probably been moved or deleted " & _
               "since the export (moving a message gives it a new EntryID).", vbExclamation, "Open message"
    Else
        itm.Display
    End If
End Sub

' Number of open workbooks (in this Excel instance) that contain tblMessages
Private Function CountExportWorkbooks(ByVal xl As Object) As Long
    Dim wb As Object, ws As Object, lo As Object, n As Long
    On Error Resume Next
    For Each wb In xl.Workbooks
        For Each ws In wb.Worksheets
            Set lo = Nothing
            Set lo = ws.ListObjects("tblMessages")
            If Not lo Is Nothing Then
                n = n + 1
                Exit For
            End If
        Next ws
    Next wb
    CountExportWorkbooks = n
End Function


'==============================================================================
' Excel output
'==============================================================================
Private Function WriteWorkbook(ByVal basePath As String, ByRef savedPath As String, _
                               ByRef hasCode As Boolean, ByRef hasLinks As Boolean) As Boolean
    Dim xl As Object, wb As Object, wsSum As Object, wsMsg As Object, wsAtt As Object, wsAbout As Object
    Dim sinceTxt As String, createdXl As Boolean
    Dim cols As Collection, hdr() As Variant, fmt() As Variant, src() As Variant
    Dim i As Long, loMsg As Object, openCol As Long

    ' Reuse a running Excel so all exports share one instance; otherwise
    ' OpenSelectedExcelMessage (GetObject) might look at the wrong one.
    On Error Resume Next
    Set xl = GetObject(, "Excel.Application")
    If xl Is Nothing Then
        Set xl = CreateObject("Excel.Application")
        createdXl = True
    End If
    On Error GoTo Fail
    If xl Is Nothing Then
        MsgBox "Couldn't start Excel - is it installed?", vbExclamation, "Outlook export"
        Exit Function
    End If

    xl.ScreenUpdating = False
    xl.DisplayAlerts = False

    Set wb = xl.Workbooks.Add(-4167)            ' xlWBATWorksheet = one sheet
    Set wsSum = wb.Worksheets(1)
    wsSum.Name = "Folder Counts"
    Set wsMsg = wb.Worksheets.Add(After:=wsSum)
    wsMsg.Name = "Messages"
    Set wsAtt = wb.Worksheets.Add(After:=wsMsg)
    wsAtt.Name = "Attachments"
    Set wsAbout = wb.Worksheets.Add(After:=wsAtt)
    wsAbout.Name = "About IDs"

    sinceTxt = Format(m_StartDate, "yyyy-mm-dd")

    DumpToSheet wsSum, _
        Array("Mailbox", "Folder", "Folder Path", _
              "Messages since " & sinceTxt, "Unread since " & sinceTxt, _
              "Total items in folder", "Note"), _
        Array(F_TEXT, F_TEXT, F_TEXT, F_INT, F_INT, F_INT, F_TEXT), _
        m_Summary, "tblFolderCounts"
    SortTableDesc wsSum.ListObjects("tblFolderCounts"), "Total items in folder"
    GreyOutZeros wsSum.ListObjects("tblFolderCounts")
    AddOneAndVisibleRows wsSum.ListObjects("tblFolderCounts")

    ' Messages: columns come from MessageColumns (one line per column)
    Set cols = MessageColumns()
    ReDim hdr(0 To cols.Count - 1)
    ReDim fmt(0 To cols.Count - 1)
    ReDim src(0 To cols.Count - 1)
    For i = 1 To cols.Count
        src(i - 1) = cols(i)(0)
        hdr(i - 1) = cols(i)(1)
        fmt(i - 1) = cols(i)(2)
    Next i
    DumpToSheet wsMsg, hdr, fmt, m_Detail, "tblMessages", src
    AddOneAndVisibleRows wsMsg.ListObjects("tblMessages")
    AddStripes wsMsg.ListObjects("tblMessages"), "Folder"

    ' Attachments: one row per attachment, striped on EntryID
    DumpToSheet wsAtt, _
        Array("Stripe", "EntryID", "Attachment Name"), _
        Array(F_GEN, F_TEXT, F_TEXT), _
        m_Attach, "tblAttachments"
    AddOneAndVisibleRows wsAtt.ListObjects("tblAttachments")
    AddStripes wsAtt.ListObjects("tblAttachments"), "EntryID"

    BuildAboutSheet wsAbout

    ' Event macro + FormatLO (only possible if VBA project access is trusted)
    hasCode = InjectWorkbookCode(wb)

    ' Format buttons run FormatLO, so they only make sense if the code went in
    If hasCode Then
        AddFormatButton wsSum
        AddFormatButton wsMsg
        AddFormatButton wsAtt
    End If

    ' Open links need the Open, EntryID and StoreID columns
    Set loMsg = wsMsg.ListObjects("tblMessages")
    openCol = HeaderColumn(loMsg, "Open")
    hasLinks = hasCode And openCol > 0 And HeaderColumn(loMsg, "EntryID") > 0 _
                                       And HeaderColumn(loMsg, "StoreID") > 0
    If hasLinks Then AddOpenLinks wsMsg, m_Detail.Count, openCol
    If openCol > 0 Then wsMsg.Columns(openCol).ColumnWidth = 7

    FreezeHeaderRow wsSum
    FreezeHeaderRow wsMsg
    FreezeHeaderRow wsAtt

    wsSum.Activate
    If hasCode Then
        savedPath = basePath & ".xlsm"
        wb.SaveAs savedPath, 52                 ' xlOpenXMLWorkbookMacroEnabled
    Else
        savedPath = basePath & ".xlsx"
        wb.SaveAs savedPath, 51                 ' xlOpenXMLWorkbook
    End If

    xl.ScreenUpdating = True
    xl.DisplayAlerts = True
    ' Close it for now; it's only opened if you press OK in the final dialog
    wb.Close False
    If createdXl Then xl.Quit                   ' never quit an Excel you already had open
    WriteWorkbook = True
    Exit Function

Fail:
    MsgBox "Excel error " & Err.Number & ": " & Err.Description, vbExclamation, "Outlook export"
    On Error Resume Next
    xl.ScreenUpdating = True
    xl.DisplayAlerts = True
    xl.Visible = True                           ' let you see / rescue what was written
End Function

Private Sub DumpToSheet(ByVal ws As Object, ByVal headers As Variant, ByVal fmts As Variant, _
                        ByVal rows As Collection, ByVal tableName As String, _
                        Optional ByVal srcIdx As Variant)
    ' srcIdx (optional): for each output column, which slot of the row to take.
    ' Omitted = take slots in order (0, 1, 2, ...).
    Dim nC As Long, nR As Long, r As Long, c As Long, useMap As Boolean
    Dim a() As Variant, rw As Variant, rng As Object, lo As Object, col As Object

    nC = UBound(headers) - LBound(headers) + 1
    nR = rows.Count
    If nR = 0 Then nR = 1                       ' keep one blank row so the table can exist

    ReDim a(1 To nR + 1, 1 To nC)
    For c = 1 To nC
        a(1, c) = headers(LBound(headers) + c - 1)
    Next c

    useMap = Not IsMissing(srcIdx)
    r = 1
    For Each rw In rows
        r = r + 1
        For c = 1 To nC
            If useMap Then
                a(r, c) = CellValue(rw(srcIdx(LBound(srcIdx) + c - 1)))
            Else
                a(r, c) = CellValue(rw(c - 1))
            End If
        Next c
    Next rw

    ' Formats first, so text columns stay text ("=..." subjects, "00123" etc.)
    For c = 1 To nC
        ws.Columns(TABLE_COL + c - 1).NumberFormat = fmts(LBound(fmts) + c - 1)
    Next c

    Set rng = ws.Cells(TABLE_ROW, TABLE_COL).Resize(nR + 1, nC)
    rng.Value = a                               ' one write = fast

    Set lo = ws.ListObjects.Add(1, rng, , 1)    ' xlSrcRange, xlYes (has headers)
    lo.Name = tableName
    lo.TableStyle = "TableStyleMedium7"

    rng.Columns.AutoFit
    For Each col In rng.Columns
        If col.ColumnWidth > MAX_COL_WIDTH Then col.ColumnWidth = MAX_COL_WIDTH
    Next col

    StyleTableSheet ws, lo
End Sub

' Purple sheet with the table sitting on it at B7: column A 2 wide, no filter
' buttons, headers wrapped and top-aligned (as FormatLO does)
Private Sub StyleTableSheet(ByVal ws As Object, ByVal lo As Object)
    On Error Resume Next                        ' cosmetic only
    ws.Cells.Interior.Color = SHEET_BG
    lo.Range.Interior.Pattern = -4142           ' xlNone: let the table style show through
    ws.Columns(1).ColumnWidth = MARGIN_COL_WIDTH
    lo.ShowAutoFilter = False
    With lo.HeaderRowRange
        .WrapText = True
        .VerticalAlignment = -4160              ' xlTop
        .Rows.AutoFit
    End With
End Sub

'------------------------------------------------------------------------------
' Stripe column: purple fill, calculated column that alternates "Blue" /
' "Yellow" each time keyHeader changes, plus two conditional formats that shade
' the rest of the row. NOT(ISFORMULA()) stops them recolouring Stripe itself.
'------------------------------------------------------------------------------
Private Sub AddStripes(ByVal lo As Object, ByVal keyHeader As String)
    Dim sc As Long, rng As Object, fc As Object, xl As Object, oldStyle As Long
    On Error GoTo Done                          ' cosmetic only

    sc = HeaderColumn(lo, "Stripe")
    If sc = 0 Or HeaderColumn(lo, keyHeader) = 0 Then Exit Sub

    With lo.ListColumns("Stripe").DataBodyRange
        .Formula = StripeFormula(lo.Name, keyHeader)   ' whole column = calculated column
        .Interior.Color = STRIPE_FILL           ' purple
        .ColumnWidth = 8
    End With

    ' R1C1 makes "this cell" / "Stripe on this row" independent of the active cell
    Set xl = lo.Parent.Application
    oldStyle = xl.ReferenceStyle
    xl.ReferenceStyle = -4150                   ' xlR1C1
    Set rng = lo.DataBodyRange

    Set fc = rng.FormatConditions.Add(2, , "=AND(NOT(ISFORMULA(RC)),RC" & sc & "=""Yellow"")")   ' xlExpression
    fc.Interior.Color = RGB(255, 255, 204)      ' yellow
    Set fc = rng.FormatConditions.Add(2, , "=AND(NOT(ISFORMULA(RC)),RC" & sc & "=""Blue"")")
    fc.Interior.Color = RGB(204, 236, 255)      ' blue

Done:
    If Not xl Is Nothing Then xl.ReferenceStyle = IIf(oldStyle = 0, 1, oldStyle)   ' back to A1 (or as it was)
End Sub

Private Function StripeFormula(ByVal tbl As String, ByVal key As String) As String
    Dim n As String: n = vbLf                   ' line breaks keep the formula bar readable
    StripeFormula = "=IF(" & n & _
        "  OFFSET([@" & key & "],-1,0) = " & tbl & "[[#Headers],[" & key & "]]," & n & _
        "  ""Blue""," & n & _
        "  IF(" & n & _
        "    OFFSET([@" & key & "],-1,0) = [@" & key & "]," & n & _
        "    OFFSET([@Stripe],-1,0)," & n & _
        "    IF(" & n & _
        "      OFFSET([@Stripe],-1,0) = ""Blue""," & n & _
        "      ""Yellow""," & n & _
        "      ""Blue""" & n & _
        "    )" & n & _
        "  )" & n & _
        ")"
End Function

' Freeze everything down to the table's header row
Private Sub FreezeHeaderRow(ByVal ws As Object)
    Dim w As Object, hdrRow As Long
    On Error Resume Next                        ' cosmetic only
    ws.Activate
    Set w = ws.Parent.Windows(1)
    w.FreezePanes = False
    w.ScrollRow = 1
    w.ScrollColumn = 1
    hdrRow = TABLE_ROW
    hdrRow = ws.ListObjects(1).HeaderRowRange.Row
    w.SplitColumn = 0
    w.SplitRow = hdrRow
    w.FreezePanes = True
End Sub

' Ordinary (Form control) button at B2:B3 that runs FormatLO, caption in bold
Private Sub AddFormatButton(ByVal ws As Object)
    Dim anchor As Object, b As Object
    On Error Resume Next                        ' cosmetic only
    Set anchor = ws.Cells(BUTTON_TOP_ROW, TABLE_COL).Resize(BUTTON_ROWS, 1)
    Set b = ws.Buttons.Add(anchor.Left, anchor.Top, BUTTON_WIDTH, anchor.Height)
    b.Name = "btnFormat"
    b.Caption = "Format"
    b.Font.Bold = True
    b.OnAction = "FormatLO"
    b.Placement = 2                             ' xlMove: moves with cells but keeps its size
End Sub

' Adds a purple "One" column (=1 on every row) to the end of the table, and a
' "Visible rows: n." label in B5 that sums it with SUBTOTAL, so it follows
' any filtering. The label is white, bold and 3pt bigger than the default font.
Private Sub AddOneAndVisibleRows(ByVal lo As Object)
    Dim lc As Object, ws As Object
    On Error Resume Next                        ' cosmetic only
    Set ws = lo.Parent

    Set lc = lo.ListColumns.Add                 ' new last column
    lc.Name = "One"
    lc.Range.Interior.Pattern = -4142           ' clear the sheet background picked up from outside the table
    lc.Range.NumberFormat = "General"
    lc.DataBodyRange.Formula = "=1"             ' formula, not the value 1 (calculated column)
    lc.DataBodyRange.Interior.Color = STRIPE_FILL
    lc.Range.ColumnWidth = 8

    With ws.Cells(LABEL_ROW, TABLE_COL)
        .NumberFormat = "General"               ' column may be Text-formatted
        .Formula = "=""Visible rows: "" & TEXT(SUBTOTAL(9, " & lo.Name & "[One]), ""#,##0"") & ""."""
        .HorizontalAlignment = -4131            ' xlLeft
        .WrapText = False
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .Font.Size = ws.Parent.Application.StandardFontSize + 3
    End With
End Sub

' Sort a table on one column, largest first
Private Sub SortTableDesc(ByVal lo As Object, ByVal header As String)
    On Error Resume Next                        ' cosmetic only
    With lo.Sort
        .SortFields.Clear
        .SortFields.Add lo.ListColumns(header).DataBodyRange, 0, 2   ' xlSortOnValues, xlDescending
        .Header = 1                                                  ' xlYes
        .Apply
    End With
End Sub

' Conditional format: grey cell background for 0 in the three count columns
Private Sub GreyOutZeros(ByVal lo As Object)
    Dim rng As Object, fc As Object
    On Error Resume Next                        ' cosmetic only
    Set rng = lo.ListColumns(4).DataBodyRange.Resize(, 3)   ' Messages / Unread / Total
    Set fc = rng.FormatConditions.Add(1, 3, "=0")           ' xlCellValue, xlEqual
    fc.Interior.Color = RGB(191, 191, 191)   ' light grey fill
End Sub

' Strips line breaks and trims anything over Excel's 32,767-character cell limit
Private Function CellValue(ByVal v As Variant) As Variant
    Dim s As String
    If VarType(v) = vbString Then
        s = Replace(Replace(Replace(v, vbCrLf, " "), vbCr, " "), vbLf, " ")
        If Len(s) > 32767 Then s = Left$(s, 32767)
        CellValue = s
    Else
        CellValue = v
    End If
End Function

' Sheet column number of a table header, or 0 if that column isn't there
Private Function HeaderColumn(ByVal lo As Object, ByVal header As String) As Long
    On Error Resume Next
    HeaderColumn = lo.ListColumns(header).Range.Column
End Function

' Each "Open" link points at its own cell, so clicking it doesn't move anywhere;
' the workbook's SheetFollowHyperlink event then opens the message.
Private Sub AddOpenLinks(ByVal ws As Object, ByVal n As Long, ByVal openCol As Long)
    Dim r As Long, c As Object, firstRow As Long
    firstRow = ws.ListObjects("tblMessages").DataBodyRange.Row
    For r = firstRow To firstRow + n - 1
        Set c = ws.Cells(r, openCol)
        ws.Hyperlinks.Add c, "", "'" & ws.Name & "'!" & c.Address(False, False), _
                          "Open this message in Outlook", "Open"
        If r Mod 500 = 0 Then DoEvents
    Next r
End Sub

Private Sub BuildAboutSheet(ByVal ws As Object)
    Dim shp As Object, tr As Object, txt As String, arrow As String
    Dim head As String, k1 As String, k2 As String, p As Long, box As Object

    arrow = ChrW(&H2192)                        ' right arrow (kept out of the source for ANSI import)
    head = "What is each ID column?"
    k1 = "EntryID"
    k2 = "Internet Message-ID"

    txt = head & vbLf & _
          vbLf & _
          " " & k1 & vbLf & _
          "  " & arrow & " Used by MS Exchange to identify a message AND the folder it's saved to." & vbLf & _
          "  " & arrow & " ie The same message saved to a different folder will have a different EntryID." & vbLf & _
          vbLf & _
          " " & k2 & vbLf & _
          "  " & arrow & " Copies of the same message saved to 2 different folders will have the same Internet Message-ID"

    ' Same margins as the table tabs, then the box fills B2:K11 exactly
    ws.Columns(1).ColumnWidth = MARGIN_COL_WIDTH
    Set box = ws.Range("B2:K11")
    Set shp = ws.Shapes.AddTextbox(1, box.Left, box.Top, box.Width, box.Height)   ' msoTextOrientationHorizontal
    shp.Name = "txtAboutIDs"
    shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
    shp.Line.Visible = 0                                   ' msoFalse: no outline
    shp.Placement = 2                                      ' xlMove
    With shp.TextFrame2
        .WordWrap = -1                                     ' msoTrue
        .AutoSize = 0                                      ' msoAutoSizeNone: keep B2:K11
        .MarginLeft = 10: .MarginRight = 10: .MarginTop = 8: .MarginBottom = 8
        Set tr = .TextRange
    End With
    tr.Text = txt
    tr.Font.Size = 11
    tr.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)

    ' Heading
    tr.Characters(1, Len(head)).Font.Bold = -1
    tr.Characters(1, Len(head)).Font.Size = 14

    ' Bold the two column names (each on its own line)
    p = InStr(1, txt, vbLf & " " & k1 & vbLf)
    If p > 0 Then tr.Characters(p + 2, Len(k1)).Font.Bold = -1
    p = InStr(1, txt, vbLf & " " & k2 & vbLf)
    If p > 0 Then tr.Characters(p + 2, Len(k2)).Font.Bold = -1

    On Error Resume Next                        ' cosmetic only
    ws.Cells.Interior.Color = SHEET_BG          ' RGB(72, 61, 139)
    ws.Activate
    ws.Parent.Windows(1).DisplayGridlines = False
End Sub


'==============================================================================
' Writes the click-to-open event macro and the FormatLO module into the new
' workbook. Returns False if Excel doesn't allow access to the VBA project.
'==============================================================================
Private Function InjectWorkbookCode(ByVal wb As Object) As Boolean
    Dim vbp As Object, comp As Object, cm As Object, n As Long, ok As Boolean

    On Error Resume Next
    Set vbp = wb.VBProject
    n = vbp.VBComponents.Count                  ' fails here if access isn't trusted
    If Err.Number <> 0 Or vbp Is Nothing Then Exit Function
    Err.Clear

    ' CodeName is only populated once the VBProject has been touched
    Set comp = vbp.VBComponents(wb.CodeName)
    If comp Is Nothing Then Set comp = vbp.VBComponents("ThisWorkbook")
    If comp Is Nothing Then Exit Function

    Set cm = comp.CodeModule
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines   ' avoid duplicate Option Explicit
    cm.AddFromString ExcelEventCode()
    ok = (Err.Number = 0)
    Err.Clear

    ' Standard module holding FormatLO
    Set comp = Nothing
    Set comp = vbp.VBComponents.Add(1)          ' vbext_ct_StdModule
    If Not comp Is Nothing Then
        comp.Name = "modFormatLO"
        Set cm = comp.CodeModule
        If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
        cm.AddFromString FormatLOCode()
    End If

    InjectWorkbookCode = ok
End Function

' Toki's FormatLO macro (latest version: message box only when there's no table)
Private Function FormatLOCode() As String
    Dim s As String
    s = s & "Sub FormatLO()" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "    Dim msg$" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    If ActiveSheet.ListObjects.Count = 0 Then" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "        msg = ""No list objects on tab "" & Chr(34) & ActiveSheet.Name & Chr(34) & "".""" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "        Cells.ColumnWidth = 10" & vbCrLf
    s = s & "        " & vbCrLf
    s = s & "        With ActiveSheet.ListObjects(1)" & vbCrLf
    s = s & "        " & vbCrLf
    s = s & "            .ShowAutoFilter = False" & vbCrLf
    s = s & "            " & vbCrLf
    s = s & "            With .HeaderRowRange" & vbCrLf
    s = s & "        " & vbCrLf
    s = s & "                .WrapText = True" & vbCrLf
    s = s & "                .VerticalAlignment = xlTop" & vbCrLf
    s = s & "        " & vbCrLf
    s = s & "            End With" & vbCrLf
    s = s & "            " & vbCrLf
    s = s & "            msg = ""List object "" & Chr(34) & .Name & Chr(34) & "" on tab "" & Chr(34) & ActiveSheet.Name & Chr(34) & "" was formatted.""" & vbCrLf
    s = s & "        " & vbCrLf
    s = s & "        End With" & vbCrLf
    s = s & "        " & vbCrLf
    s = s & "        Columns(1).ColumnWidth = 2" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    Debug.Print msg" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    If Left(msg, 2) = ""No"" Then" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "        MsgBox msg" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "End Sub" & vbCrLf
    FormatLOCode = s
End Function

Private Function ExcelEventCode() As String
    Dim s As String
    s = s & "Option Explicit" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "' Added by the Outlook export: clicking 'Open' on the Messages sheet opens that message in Outlook." & vbCrLf
    s = s & "Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)" & vbCrLf
    s = s & "    Dim lo As ListObject, r As Long" & vbCrLf
    s = s & "    On Error GoTo Fail" & vbCrLf
    s = s & "    If Sh.Name <> ""Messages"" Then Exit Sub" & vbCrLf
    s = s & "    Set lo = Sh.ListObjects(""tblMessages"")" & vbCrLf
    s = s & "    If Target.Range.Column <> lo.ListColumns(""Open"").Range.Column Then Exit Sub" & vbCrLf
    s = s & "    r = Target.Range.Row" & vbCrLf
    s = s & "    OpenOutlookItem CStr(Sh.Cells(r, lo.ListColumns(""EntryID"").Range.Column).Value), _" & vbCrLf
    s = s & "                    CStr(Sh.Cells(r, lo.ListColumns(""StoreID"").Range.Column).Value)" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "Fail:" & vbCrLf
    s = s & "    MsgBox ""Couldn't open the message: "" & Err.Description, vbExclamation, ""Open in Outlook""" & vbCrLf
    s = s & "End Sub" & vbCrLf
    s = s & "" & vbCrLf
    s = s & "Private Sub OpenOutlookItem(ByVal entryId As String, ByVal storeId As String)" & vbCrLf
    s = s & "    Dim ol As Object, itm As Object" & vbCrLf
    s = s & "    If Len(entryId) = 0 Then Exit Sub" & vbCrLf
    s = s & "    Set ol = CreateObject(""Outlook.Application"")" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Set itm = ol.Session.GetItemFromID(entryId, storeId)" & vbCrLf
    s = s & "    On Error GoTo 0" & vbCrLf
    s = s & "    If itm Is Nothing Then" & vbCrLf
    s = s & "        MsgBox ""Outlook couldn't find this message. It has probably been moved or deleted "" & _" & vbCrLf
    s = s & "               ""since the export (moving a message gives it a new EntryID)."", vbExclamation, ""Open in Outlook""" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        itm.Display" & vbCrLf
    s = s & "        On Error Resume Next" & vbCrLf
    s = s & "        itm.GetInspector.Activate" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf
    ExcelEventCode = s
End Function


'==============================================================================
' Walking stores and folders
'==============================================================================
Private Sub ProcessStore(ByVal st As Outlook.Store)
    Dim root As Outlook.Folder, storeName As String
    On Error Resume Next
    If st.ExchangeStoreType = olExchangePublicFolder Then Exit Sub
    storeName = st.DisplayName
    Set root = st.GetRootFolder
    If root Is Nothing Then Exit Sub
    On Error GoTo 0
    ProcessFolder root, storeName, True
End Sub

Private Sub ProcessFolder(ByVal fld As Outlook.Folder, ByVal storeName As String, ByVal isRoot As Boolean)
    Dim subFld As Outlook.Folder
    On Error Resume Next

    If InStr(1, SKIP_FOLDERS, "|" & fld.Name & "|", vbTextCompare) > 0 Then Exit Sub

    If Not isRoot Then
        If fld.DefaultItemType = olMailItem Then ExportFolder fld, storeName
    End If

    For Each subFld In fld.Folders
        ProcessFolder subFld, storeName, False
    Next subFld
End Sub

Private Sub ExportFolder(ByVal fld As Outlook.Folder, ByVal storeName As String)
    Dim itms As Outlook.Items, obj As Object
    Dim nMsgs As Long, nUnread As Long, nTotal As Long, note As String
    Dim storeId As String

    On Error GoTo Fail
    nTotal = fld.Items.Count
    storeId = fld.StoreID

    ' Jet filter in the format Microsoft documents for Restrict (locale-safe)
    Set itms = fld.Items.Restrict("[ReceivedTime] >= '" & Format(m_StartDate, "ddddd h:nn AMPM") & "'")
    itms.Sort "[ReceivedTime]", False      ' oldest first

    Set obj = itms.GetFirst
    Do While Not obj Is Nothing
        If TypeOf obj Is Outlook.MailItem Then
            If IsWanted(obj) Then
                AddMessage obj, fld, storeName, storeId
                nMsgs = nMsgs + 1
                If obj.UnRead Then nUnread = nUnread + 1
            End If
        End If
        Set obj = itms.GetNext
    Loop
    GoTo Done

Fail:
    note = "Error " & Err.Number & ": " & Err.Description
    Resume Done

Done:
    On Error Resume Next
    m_Summary.Add Array(storeName, fld.Name, fld.FolderPath, nMsgs, nUnread, nTotal, note)
End Sub

Private Function IsWanted(ByVal m As Outlook.MailItem) As Boolean
    On Error GoTo Nope
    If Not m.Sent Then Exit Function                    ' drafts / outbox
    If m.ReceivedTime < m_StartDate Then Exit Function  ' double-check the Restrict
    IsWanted = True
Nope:
End Function


'==============================================================================
' One message -> one row
' Each field is read on its own line so one bad property can't drop the row.
'==============================================================================
Private Sub AddMessage(ByVal m As Outlook.MailItem, ByVal fld As Outlook.Folder, _
                       ByVal storeName As String, ByVal storeId As String)
    Dim r(0 To mfCount - 1) As Variant
    Dim pa As Outlook.PropertyAccessor
    Dim toS As String, ccS As String, bccS As String
    Dim attCount As Long, attNames As String
    Dim v As Variant

    On Error Resume Next
    Set pa = m.PropertyAccessor

    GetRecipients m, toS, ccS, bccS
    GetAttachments m, attCount, attNames, m.EntryID

    r(mfOpen) = Empty                           ' "Open" link added in Excel
    r(mfMailbox) = storeName
    r(mfFolder) = fld.Name
    r(mfFolderPath) = fld.FolderPath
    r(mfReceived) = AsDate(m.ReceivedTime)
    r(mfSent) = AsDate(m.SentOn)
    r(mfFromName) = m.SenderName
    r(mfFromEmail) = SenderSmtp(m)
    r(mfTo) = toS
    r(mfCC) = ccS
    r(mfBCC) = bccS
    r(mfPriority) = ImportanceName(m.Importance)
    r(mfSubject) = m.Subject
    r(mfUnread) = IIf(m.UnRead, "Yes", "No")
    r(mfFlag) = FlagText(m)
    r(mfCategories) = m.Categories
    r(mfAttachments) = attCount
    r(mfAttachmentNames) = attNames
    r(mfSizeKB) = Round(m.Size / 1024, 1)
    r(mfSensitivity) = SensitivityName(m.Sensitivity)

    v = Empty: v = pa.GetProperty(PR_LAST_VERB_EXECUTED)
    If Not IsEmpty(v) Then r(mfLastAction) = VerbName(CLng(v))
    v = Empty: v = pa.GetProperty(PR_LAST_VERB_EXECUTION_TIME)
    If Not IsEmpty(v) Then r(mfLastActionTime) = AsDate(pa.UTCToLocalTime(v))

    r(mfConversation) = m.ConversationTopic
    r(mfMessageClass) = m.MessageClass
    r(mfInternetMessageID) = pa.GetProperty(PR_INTERNET_MESSAGE_ID)
    r(mfEntryID) = m.EntryID
    r(mfStoreID) = storeId
    r(mfStripe) = Empty                         ' formula added in Excel
    Err.Clear

    m_Detail.Add r

    If m_Detail.Count Mod 250 = 0 Then
        Debug.Print m_Detail.Count & " messages..."
        DoEvents
    End If
End Sub


'==============================================================================
' Field helpers
'==============================================================================
Private Sub GetRecipients(ByVal m As Outlook.MailItem, ByRef toS As String, ByRef ccS As String, ByRef bccS As String)
    Dim rc As Outlook.Recipient, s As String
    On Error Resume Next
    For Each rc In m.Recipients
        s = RecipientText(rc)
        Select Case rc.Type
            Case olTo:  toS = AppendList(toS, s)
            Case olCC:  ccS = AppendList(ccS, s)
            Case olBCC: bccS = AppendList(bccS, s)
        End Select
    Next rc
End Sub

Private Function RecipientText(ByVal rc As Outlook.Recipient) As String
    Dim nm As String, addr As String, eu As Outlook.ExchangeUser
    On Error Resume Next
    nm = rc.Name

    If RESOLVE_SMTP Then
        addr = rc.PropertyAccessor.GetProperty(PR_SMTP_ADDRESS)
        If Len(addr) = 0 Then
            Set eu = rc.AddressEntry.GetExchangeUser
            If Not eu Is Nothing Then addr = eu.PrimarySmtpAddress
        End If
    End If
    If Len(addr) = 0 Then
        If InStr(rc.Address, "@") > 0 Then addr = rc.Address
    End If

    If Len(addr) = 0 Or StrComp(addr, nm, vbTextCompare) = 0 Then
        RecipientText = IIf(Len(nm) > 0, nm, addr)
    Else
        RecipientText = nm & " <" & addr & ">"
    End If
End Function

Private Function SenderSmtp(ByVal m As Outlook.MailItem) As String
    Dim s As String, ae As Outlook.AddressEntry, eu As Outlook.ExchangeUser
    On Error Resume Next
    If m.SenderEmailType = "EX" Then
        If RESOLVE_SMTP Then
            s = m.PropertyAccessor.GetProperty(PR_SENDER_SMTP_ADDRESS)
            If Len(s) = 0 Then
                Set ae = m.Sender
                If Not ae Is Nothing Then Set eu = ae.GetExchangeUser
                If Not eu Is Nothing Then s = eu.PrimarySmtpAddress
            End If
        End If
    Else
        s = m.SenderEmailAddress
    End If
    SenderSmtp = s
End Function

' Counts "real" attachments, ignoring hidden / inline-rendered images
' and adds one row per attachment to m_Attach for the Attachments tab
Private Sub GetAttachments(ByVal m As Outlook.MailItem, ByRef n As Long, ByRef names As String, _
                           ByVal entryId As String)
    Dim a As Outlook.Attachment, hidden As Boolean, flags As Long
    On Error Resume Next
    For Each a In m.Attachments
        hidden = False: flags = 0
        hidden = a.PropertyAccessor.GetProperty(PR_ATTACHMENT_HIDDEN)
        flags = a.PropertyAccessor.GetProperty(PR_ATTACH_FLAGS)
        If Not hidden And (flags And 4) = 0 Then
            n = n + 1
            names = AppendList(names, a.FileName)
            m_Attach.Add Array(Empty, entryId, a.FileName)   ' Stripe formula added in Excel
        End If
    Next a
End Sub

Private Function ImportanceName(ByVal i As Long) As String
    Select Case i
        Case olImportanceLow:  ImportanceName = "Low"
        Case olImportanceHigh: ImportanceName = "High"
        Case Else:             ImportanceName = "Normal"
    End Select
End Function

Private Function SensitivityName(ByVal s As Long) As String
    Select Case s
        Case olPersonal:     SensitivityName = "Personal"
        Case olPrivate:      SensitivityName = "Private"
        Case olConfidential: SensitivityName = "Confidential"
        Case Else:           SensitivityName = "Normal"
    End Select
End Function

Private Function FlagText(ByVal m As Outlook.MailItem) As String
    On Error Resume Next
    Select Case m.FlagStatus
        Case olFlagMarked
            FlagText = "Flagged"
            If m.TaskDueDate < #1/1/4500# Then FlagText = FlagText & " (due " & Format(m.TaskDueDate, "yyyy-mm-dd") & ")"
        Case olFlagComplete
            FlagText = "Completed"
    End Select
End Function

Private Function VerbName(ByVal v As Long) As String
    Select Case v
        Case 102: VerbName = "Replied"
        Case 103: VerbName = "Replied to all"
        Case 104: VerbName = "Forwarded"
        Case Else: VerbName = ""
    End Select
End Function

' Real Date value for Excel, or Empty for Outlook's "none" date (1 Jan 4501)
Private Function AsDate(ByVal d As Variant) As Variant
    On Error Resume Next
    AsDate = Empty
    If IsDate(d) Then
        If d > 0 And d < #1/1/4500# Then AsDate = CDate(d)
    End If
End Function

Private Function AppendList(ByVal lst As String, ByVal item As String) As String
    If Len(item) = 0 Then
        AppendList = lst
    ElseIf Len(lst) = 0 Then
        AppendList = item
    Else
        AppendList = lst & "; " & item
    End If
End Function
