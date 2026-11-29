Attribute VB_Name = "modCollectionsEligibility"
'==============================================================================
' Collections eligibility macro (Option B1, Excel-only)
'
' RunCollectionsEligibility reads AR_Data and Controls!B2 (As Of Date) and
' applies the same rules as the Python engine (ingest.py + eligibility.py):
'
'   * only Document Numbers starting "INV-" are invoices (trimmed, any case)
'   * Aging Days is recomputed as max(As Of - Due Date, 0); a cached value
'     that disagrees is logged and the recomputed value wins
'   * aging 0 -> IGNORED / NOT_OVERDUE
'   * aging 4 / 6 / 8 / 10 -> Initial / R1 / R2 / R3, aging > 10 -> Escalation
'   * aging 1-3, 5, 7, 9 -> IGNORED / BETWEEN_STAGES
'   * blank doc number, bad or <= 0 amount, unusable due date -> FAILED
'   * exact duplicate -> IGNORED; conflicting duplicate -> FAILED, and the
'     kept row is flagged for review
'   * eligible invoice with a missing or invalid email -> FAILED / INVALID_CONTACT
'
' Output sheets (created or refreshed; a sheet of the same name that this
' macro did not create is never overwritten):
'   EM Initial, EM R1, EM R2, EM R3, EM Escalation  - one list per stage
'   EM Mail List   - every invoice that gets a collection email, with the
'                    To address, subject and planned action (Send / Review)
'   EM Recipients  - one row per customer email: who gets mail, how many
'                    invoices, total amount, highest stage
'   EM Ignored     - every row that is not mailed, with the reason
'   EM Summary     - counts and data warnings
'
' The planned action uses only what the workbook shows: an open credit memo
' for the same customer, a conflicting duplicate or a blank customer name
' means Review. Customer replies are not read here; the Python agent / API
' (Option A / B2) adds reply analysis on top of this list.
'
' Works on Windows and Mac Excel: no Scripting.Dictionary, no RegExp, no
' Outlook. Nothing is sent.
'==============================================================================
Option Explicit

Private Const AR_SHEET As String = "AR_Data"
Private Const CONTROLS_SHEET As String = "Controls"
Private Const OWNER_MARK As String = "CollectionsMacroOwned"
Private Const SHEET_PREFIX As String = "EM "
Private Const INVOICE_PREFIX As String = "INV-"
Private Const ESCALATION_AFTER As Long = 10

Private Type ArRow
    SourceRow As Long
    CustomerName As String
    Email As String
    DocNo As String
    AmountRaw As Variant
    Amount As Double
    IssueDate As Date
    HasIssue As Boolean
    DueDate As Date
    HasDue As Boolean
    Aging As Long
    Stage As String          ' INITIAL / R1 / R2 / R3 / ESCALATION, "" if none
    Outcome As String        ' "" = eligible, else IGNORED / FAILED
    ReasonCode As String
    Reason As String
    EmailValid As Boolean
    DupConflict As Boolean
    CreditDocs As String
    CreditAmount As Double
End Type

Private mRows() As ArRow
Private mCount As Long
Private mWarnings As Collection
Private mWb As Workbook

'------------------------------------------------------------------------------
' Entry point (assign this to a button: Developer > Insert > Button)
'------------------------------------------------------------------------------
Public Sub RunCollectionsEligibility()
    Dim asOf As Date
    Dim calc As XlCalculation
    Dim stageNames As Variant, i As Long

    stageNames = Array("INITIAL", "R1", "R2", "R3", "ESCALATION")
    Set mWb = ActiveWorkbook
    Set mWarnings = New Collection
    mCount = 0
    Erase mRows

    calc = Application.Calculation
    Application.ScreenUpdating = False
    On Error GoTo Fail

    CheckOutputSheetsAreOurs
    asOf = ReadAsOf()
    LoadRows asOf
    If mCount = 0 Then Err.Raise vbObjectError + 513, , "AR_Data has no data rows"

    MarkDuplicates
    AttachCredits
    AssignStages
    CheckContacts

    Application.Calculation = xlCalculationManual
    For i = LBound(stageNames) To UBound(stageNames)
        WriteStageSheet CStr(stageNames(i))
    Next i
    WriteMailList
    WriteRecipients
    WriteIgnored
    WriteSummary asOf

    Application.Calculation = calc
    Application.ScreenUpdating = True
    mWb.Worksheets(SHEET_PREFIX & "Summary").Activate
    MsgBox "Eligibility done for As Of " & Format$(asOf, "yyyy-mm-dd") & "." & vbLf & vbLf & _
           CountEligible() & " invoices get a collection email, to " & CountRecipients() & " recipients." & vbLf & _
           "See the 'EM Mail List' and 'EM Recipients' sheets.", vbInformation, "Collections eligibility"
    Exit Sub

Fail:
    Application.Calculation = calc
    Application.ScreenUpdating = True
    MsgBox "The eligibility run stopped: " & Err.Description, vbExclamation, "Collections eligibility"
End Sub

'------------------------------------------------------------------------------
' Input
'------------------------------------------------------------------------------
Private Function ReadAsOf() As Date
    Dim ws As Worksheet, data As Variant, r As Long, d As Date

    If SheetExists(CONTROLS_SHEET) Then
        Set ws = mWb.Worksheets(CONTROLS_SHEET)
        data = ws.UsedRange.Value
        If IsArray(data) Then
            For r = LBound(data, 1) To UBound(data, 1)
                If UBound(data, 2) >= 2 Then
                    If NormHeader(data(r, 1)) = "as of date" Then
                        If ParseDate(data(r, 2), d) Then
                            ReadAsOf = d
                            Exit Function
                        End If
                        mWarnings.Add "Controls 'As Of Date' value '" & CStr(data(r, 2)) & "' is not a date"
                        Exit For
                    End If
                End If
            Next r
        End If
    End If
    ReadAsOf = Date
    mWarnings.Add "No usable As Of Date in Controls; using today's date " & Format$(Date, "yyyy-mm-dd")
End Function

Private Function FindArSheet() As Worksheet
    Dim ws As Worksheet, c As Long, lastCol As Long

    If SheetExists(AR_SHEET) Then
        Set FindArSheet = mWb.Worksheets(AR_SHEET)
        Exit Function
    End If
    For Each ws In mWb.Worksheets
        lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastCol
            If ColumnField(NormHeader(ws.Cells(1, c).Value)) = "document_number" Then
                Set FindArSheet = ws
                Exit Function
            End If
        Next c
    Next ws
    Err.Raise vbObjectError + 514, , "No sheet with a 'Document Number' column was found"
End Function

' Header spellings accepted for each field (same list as ingest.py COLUMNS)
Private Function ColumnField(ByVal h As String) As String
    Select Case h
        Case "customer name", "customer", "name": ColumnField = "customer_name"
        Case "customer email", "email", "customer e mail": ColumnField = "customer_email"
        Case "document number", "doc number", "document no", "invoice number": ColumnField = "document_number"
        Case "invoice amount", "amount", "outstanding amount": ColumnField = "amount"
        Case "issue date", "invoice date": ColumnField = "issue_date"
        Case "due date": ColumnField = "due_date"
        Case "aging days", "ageing days", "days overdue": ColumnField = "aging_days"
        Case Else: ColumnField = ""
    End Select
End Function

Private Sub LoadRows(ByVal asOf As Date)
    Dim ws As Worksheet, data As Variant
    Dim lastRow As Long, lastCol As Long, r As Long, c As Long
    Dim cName As Long, cEmail As Long, cDoc As Long, cAmt As Long
    Dim cIssue As Long, cDue As Long, cAging As Long
    Dim missing As String, f As String

    Set ws = FindArSheet()
    If ws.Cells.Find(What:="*", LookIn:=xlValues) Is Nothing Then Exit Sub
    lastRow = ws.Cells.Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    lastCol = ws.Cells.Find(What:="*", LookIn:=xlValues, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    If lastRow < 2 Then Exit Sub
    data = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Value

    For c = 1 To lastCol
        f = ColumnField(NormHeader(data(1, c)))
        Select Case f
            Case "customer_name": If cName = 0 Then cName = c
            Case "customer_email": If cEmail = 0 Then cEmail = c
            Case "document_number": If cDoc = 0 Then cDoc = c
            Case "amount": If cAmt = 0 Then cAmt = c
            Case "issue_date": If cIssue = 0 Then cIssue = c
            Case "due_date": If cDue = 0 Then cDue = c
            Case "aging_days": If cAging = 0 Then cAging = c
        End Select
    Next c
    If cEmail = 0 Then missing = missing & ", Customer Email"
    If cDoc = 0 Then missing = missing & ", Document Number"
    If cAmt = 0 Then missing = missing & ", Invoice Amount"
    If cDue = 0 Then missing = missing & ", Due Date"
    If Len(missing) > 0 Then Err.Raise vbObjectError + 515, , "Missing required column(s): " & Mid$(missing, 3)

    ReDim mRows(1 To lastRow - 1)
    For r = 2 To lastRow
        If Not RowIsBlank(data, r, lastCol) Then
            mCount = mCount + 1
            ValidateRow mRows(mCount), r, asOf, _
                Cell(data, r, cName), Cell(data, r, cEmail), Cell(data, r, cDoc), Cell(data, r, cAmt), _
                Cell(data, r, cIssue), Cell(data, r, cDue), Cell(data, r, cAging)
        End If
    Next r
End Sub

Private Sub ValidateRow(ByRef x As ArRow, ByVal sourceRow As Long, ByVal asOf As Date, _
                        ByVal vName As Variant, ByVal vEmail As Variant, ByVal vDoc As Variant, _
                        ByVal vAmt As Variant, ByVal vIssue As Variant, ByVal vDue As Variant, _
                        ByVal vAging As Variant)
    Dim cached As Long, hasCached As Boolean, computed As Long

    x.SourceRow = sourceRow
    x.DocNo = UCase$(Trim$(CellText(vDoc)))
    x.CustomerName = Trim$(CellText(vName))
    x.Email = LCase$(Trim$(CellText(vEmail)))
    x.AmountRaw = vAmt
    x.HasDue = ParseDate(vDue, x.DueDate)
    x.HasIssue = ParseDate(vIssue, x.IssueDate)

    If Len(x.DocNo) = 0 Then
        SetOutcome x, "FAILED", "MISSING_DOC_NUMBER", "Document Number is blank"
        Exit Sub
    End If
    If Left$(x.DocNo, Len(INVOICE_PREFIX)) <> INVOICE_PREFIX Then
        SetOutcome x, "IGNORED", "NON_INVOICE", "Document type '" & Split(x.DocNo, "-")(0) & "' is not an invoice"
        ParseAmount vAmt, x.Amount          ' kept for the credit-memo total
        Exit Sub
    End If
    If Not ParseAmount(vAmt, x.Amount) Then
        SetOutcome x, "FAILED", "INVALID_AMOUNT", "Invoice Amount '" & CellText(vAmt) & "' is not a number"
        Exit Sub
    End If
    If x.Amount <= 0 Then
        SetOutcome x, "FAILED", "NON_POSITIVE_AMOUNT", "Invoice Amount " & x.Amount & " is not positive"
        Exit Sub
    End If
    x.Amount = Round(x.Amount, 2)

    hasCached = ParseWholeNumber(vAging, cached)
    If x.HasDue Then
        computed = CLng(Int(asOf) - Int(x.DueDate))
        If computed < 0 Then computed = 0
        If hasCached And cached <> computed Then
            mWarnings.Add "Row " & sourceRow & " " & x.DocNo & ": cached Aging Days " & cached & _
                          " <> recomputed " & computed & "; using " & computed
        End If
        x.Aging = computed
    ElseIf hasCached And cached >= 0 Then
        x.Aging = cached
        x.DueDate = Int(asOf) - cached
        mWarnings.Add "Row " & sourceRow & " " & x.DocNo & ": Due Date missing or invalid; using cached Aging Days " & cached
    Else
        SetOutcome x, "FAILED", "INVALID_DUE_DATE", "Due Date '" & CellText(vDue) & "' is missing or invalid and no aging value exists"
        Exit Sub
    End If

    If x.HasIssue And x.HasDue Then
        If x.IssueDate > x.DueDate Then
            mWarnings.Add "Row " & sourceRow & " " & x.DocNo & ": Issue Date is after Due Date"
        End If
    End If
    x.EmailValid = IsValidEmail(x.Email)
End Sub

'------------------------------------------------------------------------------
' Rules
'------------------------------------------------------------------------------
Public Function AssignStage(ByVal agingDays As Long) As String
    If agingDays > ESCALATION_AFTER Then
        AssignStage = "ESCALATION"
    Else
        Select Case agingDays
            Case 4: AssignStage = "INITIAL"
            Case 6: AssignStage = "R1"
            Case 8: AssignStage = "R2"
            Case 10: AssignStage = "R3"
            Case Else: AssignStage = ""
        End Select
    End If
End Function

' Keep the first row per invoice number. Identical repeats are ignored;
' conflicting repeats fail and flag the kept row for review.
Private Sub MarkDuplicates()
    Dim seen As New Collection, i As Long, k As Long

    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 Then
            k = LookupIndex(seen, mRows(i).DocNo)
            If k = 0 Then
                seen.Add i, mRows(i).DocNo
            ElseIf mRows(k).Email = mRows(i).Email And mRows(k).Amount = mRows(i).Amount _
                   And mRows(k).DueDate = mRows(i).DueDate Then
                SetOutcome mRows(i), "IGNORED", "DUPLICATE_ROW", "Exact duplicate of row " & mRows(k).SourceRow
            Else
                SetOutcome mRows(i), "FAILED", "DUPLICATE_CONFLICT", _
                           "Same Document Number as row " & mRows(k).SourceRow & " with different values"
                mRows(k).DupConflict = True
            End If
        End If
    Next i
End Sub

' Credit memos are not eligible, but an open credit for the same customer
' means the reminder should be reviewed before it goes out.
Private Sub AttachCredits()
    Dim i As Long, j As Long

    For i = 1 To mCount
        If mRows(i).ReasonCode = "NON_INVOICE" And IsCreditMemo(mRows(i).DocNo) And Len(mRows(i).Email) > 0 Then
            For j = 1 To mCount
                If Len(mRows(j).Outcome) = 0 And mRows(j).Email = mRows(i).Email Then
                    If Len(mRows(j).CreditDocs) > 0 Then mRows(j).CreditDocs = mRows(j).CreditDocs & ", "
                    mRows(j).CreditDocs = mRows(j).CreditDocs & mRows(i).DocNo
                    mRows(j).CreditAmount = Round(mRows(j).CreditAmount + Abs(mRows(i).Amount), 2)
                End If
            Next j
        End If
    Next i
End Sub

Private Function IsCreditMemo(ByVal docNo As String) As Boolean
    IsCreditMemo = (Left$(docNo, 4) = "CRD-" Or Left$(docNo, 3) = "CM-" Or Left$(docNo, 4) = "CRN-")
End Function

Private Sub AssignStages()
    Dim i As Long

    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 Then
            If mRows(i).Aging = 0 Then
                SetOutcome mRows(i), "IGNORED", "NOT_OVERDUE", "Aging Days is 0"
            Else
                mRows(i).Stage = AssignStage(mRows(i).Aging)
                If Len(mRows(i).Stage) = 0 Then
                    SetOutcome mRows(i), "IGNORED", "BETWEEN_STAGES", _
                               "Aging " & mRows(i).Aging & " days matches no reminder rule (4/6/8/10/>10)"
                End If
            End If
        End If
    Next i
End Sub

' An eligible invoice with no usable address cannot be mailed.
Private Sub CheckContacts()
    Dim i As Long

    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 And Not mRows(i).EmailValid Then
            SetOutcome mRows(i), "FAILED", "INVALID_CONTACT", _
                       "Customer email '" & mRows(i).Email & "' is missing or invalid; fix contact data"
        End If
    Next i
End Sub

' Workbook-only review signals (the same codes as policy.py)
Private Function ReviewCodes(ByRef x As ArRow) As String
    Dim s As String
    If x.DupConflict Then s = s & ", DUPLICATE_CONFLICT"
    If Len(x.CreditDocs) > 0 Then s = s & ", OPEN_CREDIT"
    If Len(x.CustomerName) = 0 Then s = s & ", MISSING_CUSTOMER_NAME"
    If Len(s) > 0 Then ReviewCodes = Mid$(s, 3)
End Function

Private Function ReviewReason(ByRef x As ArRow) As String
    Dim s As String
    If x.DupConflict Then s = s & "; Another AR row has the same invoice number with different values"
    If Len(x.CreditDocs) > 0 Then s = s & "; Customer has open credit memo(s) " & x.CreditDocs & _
                                      " (" & Format$(x.CreditAmount, "#,##0.00") & "); offset may apply"
    If Len(x.CustomerName) = 0 Then s = s & "; Customer name is blank"
    If Len(s) > 0 Then
        ReviewReason = Mid$(s, 3)
    Else
        ReviewReason = "No review signal in the workbook; eligible for this reminder stage"
    End If
End Function

Private Function Subject(ByRef x As ArRow) As String
    Select Case x.Stage
        Case "INITIAL": Subject = "Friendly reminder: invoice " & x.DocNo & " is now overdue"
        Case "R1": Subject = "Payment reminder: invoice " & x.DocNo
        Case "R2": Subject = "Second reminder: invoice " & x.DocNo & " is " & x.Aging & " days overdue"
        Case "R3": Subject = "Final reminder: invoice " & x.DocNo & " requires immediate attention"
        Case "ESCALATION": Subject = "Escalation: invoice " & x.DocNo & " is " & x.Aging & " days past due"
    End Select
End Function

Private Function StageLabel(ByVal stage As String) As String
    Select Case stage
        Case "INITIAL": StageLabel = "Initial Reminder"
        Case "R1": StageLabel = "1st Reminder"
        Case "R2": StageLabel = "2nd Reminder"
        Case "R3": StageLabel = "3rd Reminder"
        Case "ESCALATION": StageLabel = "Escalation"
    End Select
End Function

Private Function StageRank(ByVal stage As String) As Long
    Select Case stage
        Case "INITIAL": StageRank = 1
        Case "R1": StageRank = 2
        Case "R2": StageRank = 3
        Case "R3": StageRank = 4
        Case "ESCALATION": StageRank = 5
    End Select
End Function

Private Function StageSheetName(ByVal stage As String) As String
    If stage = "ESCALATION" Then
        StageSheetName = SHEET_PREFIX & "Escalation"
    ElseIf stage = "INITIAL" Then
        StageSheetName = SHEET_PREFIX & "Initial"
    Else
        StageSheetName = SHEET_PREFIX & stage
    End If
End Function

'------------------------------------------------------------------------------
' Output
'------------------------------------------------------------------------------
Private Sub WriteStageSheet(ByVal stage As String)
    Dim out() As Variant, i As Long, n As Long

    ReDim out(1 To MaxRows(), 1 To 8)
    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 And mRows(i).Stage = stage Then
            n = n + 1
            out(n, 1) = SafeText(mRows(i).CustomerName)
            out(n, 2) = SafeText(mRows(i).Email)
            out(n, 3) = SafeText(mRows(i).DocNo)
            out(n, 4) = mRows(i).Amount
            out(n, 5) = mRows(i).DueDate
            out(n, 6) = mRows(i).Aging
            out(n, 7) = StageLabel(stage)
            out(n, 8) = mRows(i).SourceRow
        End If
    Next i
    WriteTable StageSheetName(stage), _
        Array("Customer Name", "Customer Email", "Document Number", "Invoice Amount", "Due Date", _
              "Aging Days", "Reminder Stage", "AR_Data Row"), out, n, 4, 5
End Sub

Private Sub WriteMailList()
    Dim out() As Variant, i As Long, n As Long, s As Long, codes As String
    Dim stages As Variant

    stages = Array("INITIAL", "R1", "R2", "R3", "ESCALATION")
    ReDim out(1 To MaxRows(), 1 To 12)
    For s = LBound(stages) To UBound(stages)
        For i = 1 To mCount
            If Len(mRows(i).Outcome) = 0 And mRows(i).Stage = stages(s) Then
                n = n + 1
                codes = ReviewCodes(mRows(i))
                out(n, 1) = StageLabel(mRows(i).Stage)
                out(n, 2) = SafeText(mRows(i).CustomerName)
                out(n, 3) = SafeText(mRows(i).Email)
                out(n, 4) = SafeText(mRows(i).DocNo)
                out(n, 5) = mRows(i).Amount
                out(n, 6) = mRows(i).DueDate
                out(n, 7) = mRows(i).Aging
                out(n, 8) = SafeText(Subject(mRows(i)))
                out(n, 9) = IIf(Len(codes) > 0, "Draft for review", "Send")
                out(n, 10) = IIf(Len(codes) > 0, codes, "NO_RESPONSE_AUTO_SEND")
                out(n, 11) = SafeText(ReviewReason(mRows(i)))
                out(n, 12) = mRows(i).SourceRow
            End If
        Next i
    Next s
    WriteTable SHEET_PREFIX & "Mail List", _
        Array("Reminder Stage", "Customer Name", "To", "Document Number", "Invoice Amount", "Due Date", _
              "Aging Days", "Subject", "Planned Action", "Reason Code", "Reason", "AR_Data Row"), out, n, 5, 6
End Sub

' One row per customer email that gets at least one collection email
Private Sub WriteRecipients()
    Dim keys As New Collection, k As Long, i As Long, n As Long
    Dim out() As Variant, rank() As Long, toSend() As Long, toReview() As Long, docs() As String

    ReDim out(1 To MaxRows(), 1 To 11)
    ReDim rank(1 To MaxRows()): ReDim toSend(1 To MaxRows()): ReDim toReview(1 To MaxRows())
    ReDim docs(1 To MaxRows())
    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 Then
            k = LookupIndex(keys, mRows(i).Email)
            If k = 0 Then
                n = n + 1
                k = n
                keys.Add k, mRows(i).Email
                out(k, 1) = SafeText(mRows(i).CustomerName)
                out(k, 2) = SafeText(mRows(i).Email)
                out(k, 3) = 0
                out(k, 4) = 0#
                out(k, 6) = 0
            End If
            out(k, 3) = out(k, 3) + 1
            out(k, 4) = Round(out(k, 4) + mRows(i).Amount, 2)
            If StageRank(mRows(i).Stage) > rank(k) Then
                rank(k) = StageRank(mRows(i).Stage)
                out(k, 5) = StageLabel(mRows(i).Stage)
            End If
            If mRows(i).Aging > out(k, 6) Then out(k, 6) = mRows(i).Aging
            If Len(ReviewCodes(mRows(i))) > 0 Then
                toReview(k) = toReview(k) + 1
            Else
                toSend(k) = toSend(k) + 1
            End If
            If Len(docs(k)) > 0 Then docs(k) = docs(k) & ", "
            docs(k) = docs(k) & mRows(i).DocNo
        End If
    Next i
    For k = 1 To n
        If toReview(k) = 0 Then
            out(k, 7) = "Send"
            out(k, 10) = ""
        Else
            out(k, 7) = IIf(toSend(k) > 0, "Send + review", "Review")
            out(k, 10) = "Open credit, duplicate or missing name: see EM Mail List"
        End If
        out(k, 8) = toSend(k)
        out(k, 9) = toReview(k)
        out(k, 11) = SafeText(docs(k))
    Next k
    WriteTable SHEET_PREFIX & "Recipients", _
        Array("Customer Name", "Customer Email", "Invoices", "Total Amount", "Highest Stage", "Max Aging Days", _
              "Planned Action", "To Send", "To Review", "Review Note", "Invoices (Document Numbers)"), out, n, 4, 0
End Sub

Private Sub WriteIgnored()
    Dim out() As Variant, i As Long, n As Long

    ReDim out(1 To MaxRows(), 1 To 9)
    For i = 1 To mCount
        If Len(mRows(i).Outcome) > 0 Then
            n = n + 1
            out(n, 1) = mRows(i).SourceRow
            out(n, 2) = SafeText(mRows(i).DocNo)
            out(n, 3) = SafeText(mRows(i).CustomerName)
            out(n, 4) = SafeText(mRows(i).Email)
            out(n, 5) = SafeText(CellText(mRows(i).AmountRaw))
            If mRows(i).HasDue Then out(n, 6) = mRows(i).DueDate Else out(n, 6) = ""
            out(n, 7) = mRows(i).Outcome
            out(n, 8) = mRows(i).ReasonCode
            out(n, 9) = SafeText(mRows(i).Reason)
        End If
    Next i
    WriteTable SHEET_PREFIX & "Ignored", _
        Array("AR_Data Row", "Document Number", "Customer Name", "Customer Email", "Amount (as given)", _
              "Due Date", "Final Action", "Reason Code", "Reason"), out, n, 0, 6
End Sub

Private Sub WriteSummary(ByVal asOf As Date)
    Dim out() As Variant, n As Long, w As Variant, stages As Variant, s As Long
    Dim codes As Variant, c As Long

    stages = Array("INITIAL", "R1", "R2", "R3", "ESCALATION")
    codes = Array("NOT_OVERDUE", "BETWEEN_STAGES", "NON_INVOICE", "DUPLICATE_ROW", _
                  "MISSING_DOC_NUMBER", "INVALID_AMOUNT", "NON_POSITIVE_AMOUNT", "INVALID_DUE_DATE", _
                  "DUPLICATE_CONFLICT", "INVALID_CONTACT")
    ReDim out(1 To 40 + mWarnings.Count, 1 To 2)

    n = n + 1: out(n, 1) = "As Of Date": out(n, 2) = Format$(asOf, "yyyy-mm-dd")
    n = n + 1: out(n, 1) = "Run at": out(n, 2) = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    n = n + 1: out(n, 1) = "Input rows (non-blank)": out(n, 2) = mCount
    For s = LBound(stages) To UBound(stages)
        n = n + 1: out(n, 1) = "Eligible: " & StageLabel(CStr(stages(s))): out(n, 2) = CountStage(CStr(stages(s)))
    Next s
    n = n + 1: out(n, 1) = "Invoices that get a collection email": out(n, 2) = CountEligible()
    n = n + 1: out(n, 1) = "  planned Send": out(n, 2) = CountEligible() - CountReview()
    n = n + 1: out(n, 1) = "  planned Draft for review": out(n, 2) = CountReview()
    n = n + 1: out(n, 1) = "Distinct recipients (customer emails)": out(n, 2) = CountRecipients()
    For c = LBound(codes) To UBound(codes)
        n = n + 1: out(n, 1) = OutcomeOf(CStr(codes(c))) & ": " & codes(c): out(n, 2) = CountCode(CStr(codes(c)))
    Next c
    n = n + 1: out(n, 1) = "Note": out(n, 2) = "Customer replies are not read by this macro; the collections agent re-checks each invoice for replies before sending."
    n = n + 1: out(n, 1) = "Data warnings": out(n, 2) = mWarnings.Count
    For Each w In mWarnings
        n = n + 1: out(n, 1) = "  warning": out(n, 2) = SafeText(CStr(w))
    Next w
    WriteTable SHEET_PREFIX & "Summary", Array("Item", "Value"), out, n, 0, 0
End Sub

Private Function OutcomeOf(ByVal code As String) As String
    Select Case code
        Case "NOT_OVERDUE", "BETWEEN_STAGES", "NON_INVOICE", "DUPLICATE_ROW": OutcomeOf = "IGNORED"
        Case Else: OutcomeOf = "FAILED"
    End Select
End Function

' Writes headers + rows to a macro-owned sheet in one block.
Private Sub WriteTable(ByVal sheetName As String, ByVal headers As Variant, ByRef data() As Variant, _
                       ByVal n As Long, ByVal amountCol As Long, ByVal dateCol As Long)
    Dim ws As Worksheet, cols As Long

    Set ws = OwnedSheet(sheetName)
    cols = UBound(headers) - LBound(headers) + 1
    ws.Range(ws.Cells(1, 1), ws.Cells(1, cols)).Value = headers
    ws.Range(ws.Cells(1, 1), ws.Cells(1, cols)).Font.Bold = True
    If n > 0 Then
        ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, cols)).Value = SliceRows(data, n, cols)
        If amountCol > 0 Then ws.Range(ws.Cells(2, amountCol), ws.Cells(n + 1, amountCol)).NumberFormat = "#,##0.00"
        If dateCol > 0 Then ws.Range(ws.Cells(2, dateCol), ws.Cells(n + 1, dateCol)).NumberFormat = "yyyy-mm-dd"
    End If
    ws.Range(ws.Cells(1, 1), ws.Cells(n + 1, cols)).AutoFilter
    ws.Columns.AutoFit
End Sub

Private Function SliceRows(ByRef data() As Variant, ByVal n As Long, ByVal cols As Long) As Variant
    Dim out() As Variant, r As Long, c As Long
    ReDim out(1 To n, 1 To cols)
    For r = 1 To n
        For c = 1 To cols
            out(r, c) = data(r, c)
        Next c
    Next r
    SliceRows = out
End Function

' Returns the sheet, cleared, creating and marking it if needed. Refuses to
' touch a same-named sheet that this macro did not create.
Private Function OwnedSheet(ByVal sheetName As String) As Worksheet
    Dim ws As Worksheet

    If SheetExists(sheetName) Then
        Set ws = mWb.Worksheets(sheetName)
        If Not IsOwned(ws) Then Err.Raise vbObjectError + 516, , _
            "Sheet '" & sheetName & "' already exists and was not created by this macro; rename it and run again"
        If ws.AutoFilterMode Then ws.AutoFilterMode = False
        ws.Cells.Clear
    Else
        Set ws = mWb.Worksheets.Add(After:=mWb.Worksheets(mWb.Worksheets.Count))
        ws.Name = sheetName
        ws.Names.Add Name:=OWNER_MARK, RefersTo:="=TRUE", Visible:=False
    End If
    Set OwnedSheet = ws
End Function

Private Sub CheckOutputSheetsAreOurs()
    Dim outputNames As Variant, i As Long
    outputNames = Array("Initial", "R1", "R2", "R3", "Escalation", "Mail List", "Recipients", "Ignored", "Summary")
    For i = LBound(outputNames) To UBound(outputNames)
        If SheetExists(SHEET_PREFIX & outputNames(i)) Then
            If Not IsOwned(mWb.Worksheets(SHEET_PREFIX & outputNames(i))) Then
                Err.Raise vbObjectError + 516, , "Sheet '" & SHEET_PREFIX & outputNames(i) & _
                    "' already exists and was not created by this macro; rename it and run again"
            End If
        End If
    Next i
End Sub

Private Function IsOwned(ByVal ws As Worksheet) As Boolean
    Dim nm As Name
    On Error Resume Next
    Set nm = ws.Names(OWNER_MARK)
    IsOwned = Not nm Is Nothing
    On Error GoTo 0
End Function

'------------------------------------------------------------------------------
' Counters
'------------------------------------------------------------------------------
Private Function CountStage(ByVal stage As String) As Long
    Dim i As Long
    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 And mRows(i).Stage = stage Then CountStage = CountStage + 1
    Next i
End Function

Private Function CountEligible() As Long
    Dim i As Long
    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 Then CountEligible = CountEligible + 1
    Next i
End Function

Private Function CountReview() As Long
    Dim i As Long
    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 Then
            If Len(ReviewCodes(mRows(i))) > 0 Then CountReview = CountReview + 1
        End If
    Next i
End Function

Private Function CountRecipients() As Long
    Dim seen As New Collection, i As Long
    For i = 1 To mCount
        If Len(mRows(i).Outcome) = 0 Then
            If LookupIndex(seen, mRows(i).Email) = 0 Then
                seen.Add i, mRows(i).Email
                CountRecipients = CountRecipients + 1
            End If
        End If
    Next i
End Function

Private Function CountCode(ByVal code As String) As Long
    Dim i As Long
    For i = 1 To mCount
        If mRows(i).ReasonCode = code Then CountCode = CountCode + 1
    Next i
End Function

Private Function MaxRows() As Long
    MaxRows = IIf(mCount > 0, mCount, 1)
End Function

'------------------------------------------------------------------------------
' Parsing helpers
'------------------------------------------------------------------------------
Private Sub SetOutcome(ByRef x As ArRow, ByVal outcome As String, ByVal code As String, ByVal reason As String)
    x.Outcome = outcome
    x.ReasonCode = code
    x.Reason = reason
End Sub

Private Function Cell(ByRef data As Variant, ByVal r As Long, ByVal c As Long) As Variant
    If c = 0 Then
        Cell = Empty
    Else
        Cell = data(r, c)
    End If
End Function

Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then
        CellText = "#ERROR"
    ElseIf IsNull(v) Or IsEmpty(v) Then
        CellText = ""
    Else
        CellText = CStr(v)
    End If
End Function

Private Function RowIsBlank(ByRef data As Variant, ByVal r As Long, ByVal lastCol As Long) As Boolean
    Dim c As Long
    For c = 1 To lastCol
        If Len(Trim$(CellText(data(r, c)))) > 0 Then Exit Function
    Next c
    RowIsBlank = True
End Function

Private Function NormHeader(ByVal v As Variant) As String
    Dim s As String, i As Long, ch As String, out As String, lastSpace As Boolean
    s = LCase$(CellText(v))
    lastSpace = True
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            out = out & ch
            lastSpace = False
        ElseIf Not lastSpace Then
            out = out & " "
            lastSpace = True
        End If
    Next i
    NormHeader = Trim$(out)
End Function

Private Function ParseAmount(ByVal v As Variant, ByRef amount As Double) As Boolean
    Dim s As String, negative As Boolean

    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) = vbBoolean Then Exit Function
    If IsNumeric(v) And VarType(v) <> vbString Then
        amount = CDbl(v)
        ParseAmount = True
        Exit Function
    End If
    s = UCase$(CStr(v))
    s = Replace(Replace(Replace(Replace(s, "USD", ""), "EUR", ""), "GBP", ""), " ", "")
    s = Replace(Replace(Replace(Replace(s, "$", ""), ChrW(8364), ""), ChrW(163), ""), ",", "")
    If Len(s) = 0 Then Exit Function
    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then
        negative = True
        s = Mid$(s, 2, Len(s) - 2)
    End If
    If Not IsPlainNumber(s) Then Exit Function
    amount = Val(s)
    If negative Then amount = -amount
    ParseAmount = True
End Function

' digits with an optional leading minus and at most one "." (locale-independent)
Private Function IsPlainNumber(ByVal s As String) As Boolean
    Dim i As Long, ch As String, dots As Long, digits As Long
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits + 1
        ElseIf ch = "." Then
            dots = dots + 1
            If dots > 1 Then Exit Function
        ElseIf ch = "-" And i = 1 Then
            ' sign
        Else
            Exit Function
        End If
    Next i
    IsPlainNumber = digits > 0
End Function

Private Function ParseWholeNumber(ByVal v As Variant, ByRef n As Long) As Boolean
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Or VarType(v) = vbBoolean Then Exit Function
    If IsNumeric(v) And VarType(v) <> vbString Then
        If CDbl(v) = Int(CDbl(v)) Then
            n = CLng(v)
            ParseWholeNumber = True
        End If
        Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) > 0 And InStr(s, ".") = 0 And IsPlainNumber(s) Then
        n = CLng(Val(s))
        ParseWholeNumber = True
    End If
End Function

Private Function ParseDate(ByVal v As Variant, ByRef d As Date) As Boolean
    Dim s As String, parts() As String, y As Long, m As Long, dd As Long

    If IsError(v) Or IsEmpty(v) Or IsNull(v) Or VarType(v) = vbBoolean Then Exit Function
    If VarType(v) = vbDate Then
        d = Int(CDate(v))
        ParseDate = True
        Exit Function
    End If
    If IsNumeric(v) And VarType(v) <> vbString Then
        If CDbl(v) > 20000 And CDbl(v) < 80000 Then      ' Excel serial date
            d = CDate(Int(CDbl(v)))
            ParseDate = True
        End If
        Exit Function
    End If
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    ' ISO yyyy-mm-dd (or yyyy/mm/dd) first: unambiguous on any locale
    parts = Split(Split(Replace(s, "/", "-"), " ")(0), "-")
    If UBound(parts) = 2 Then
        If Len(parts(0)) = 4 And IsDigits(parts(0)) And IsDigits(parts(1)) And IsDigits(parts(2)) Then
            y = CLng(parts(0)): m = CLng(parts(1)): dd = CLng(parts(2))
            If m >= 1 And m <= 12 And dd >= 1 And dd <= 31 Then
                d = DateSerial(y, m, dd)
                ParseDate = (Month(d) = m And Day(d) = dd)
            End If
            Exit Function
        End If
    End If
    ' anything else: let Excel read it with the system locale
    If IsDate(s) Then
        d = Int(CDate(s))
        ParseDate = True
    End If
End Function

Private Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Or Len(s) > 4 Then Exit Function
    For i = 1 To Len(s)
        If Not Mid$(s, i, 1) Like "#" Then Exit Function
    Next i
    IsDigits = True
End Function

Public Function IsValidEmail(ByVal e As String) As Boolean
    Dim atPos As Long, localPart As String, domain As String, i As Long, ch As String, lastDot As Long

    e = Trim$(e)
    atPos = InStr(e, "@")
    If atPos < 2 Or InStr(atPos + 1, e, "@") > 0 Then Exit Function
    localPart = Left$(e, atPos - 1)
    domain = Mid$(e, atPos + 1)
    For i = 1 To Len(localPart)
        ch = Mid$(localPart, i, 1)
        If Not (ch Like "[A-Za-z0-9]" Or InStr("._%+'-", ch) > 0) Then Exit Function
    Next i
    For i = 1 To Len(domain)
        ch = Mid$(domain, i, 1)
        If Not (ch Like "[A-Za-z0-9]" Or ch = "." Or ch = "-") Then Exit Function
    Next i
    lastDot = InStrRev(domain, ".")
    If lastDot < 2 Then Exit Function
    If Len(domain) - lastDot < 2 Then Exit Function
    For i = lastDot + 1 To Len(domain)
        If Not Mid$(domain, i, 1) Like "[A-Za-z]" Then Exit Function
    Next i
    IsValidEmail = True
End Function

' Customer text is untrusted: never let it become a formula.
Private Function SafeText(ByVal s As String) As String
    If Len(s) > 0 Then
        If InStr("=+-@", Left$(s, 1)) > 0 Or Left$(s, 1) = vbTab Or Left$(s, 1) = vbCr Then
            SafeText = "'" & s
            Exit Function
        End If
    End If
    SafeText = s
End Function

Private Function SheetExists(ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = mWb.Worksheets(sheetName)
    SheetExists = Not ws Is Nothing
    On Error GoTo 0
End Function

' Collection lookup without Scripting.Dictionary (Mac has none). 0 = absent.
Private Function LookupIndex(ByVal c As Collection, ByVal key As String) As Long
    On Error Resume Next
    LookupIndex = c(key)
    If Err.Number <> 0 Then LookupIndex = 0
    On Error GoTo 0
End Function
