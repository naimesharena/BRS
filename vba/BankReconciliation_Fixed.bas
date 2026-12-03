Attribute VB_Name = "BankReconciliation_Fixed"
Option Explicit

'====================================================
' BANK RECONCILIATION TOOL - FIXED & ENHANCED VERSION
'
' FIXES APPLIED OVER ORIGINAL VBA:
' 1. Auto-detects header row (rows 1-40) -> works directly on raw HDFC (Row 15) & Tally (Row 12)
' 2. Handles Tally merged Particulars col (reads Party Name in Col C when Col B is Dr/Cr)
' 3. Skips Opening Balance, Closing Balance, and Footer Total rows automatically
' 4. Multi-Book support: select 1 or multiple branch files (e.g. HAZIRA + PALSANA + VALSAD)
' 5. FIXED CRITICAL BUG: Enforces Bank C <-> Book Debit and Bank D <-> Book Credit
'    in Ref+Amt Combined AND FinalCleanupMatching (no longer sums Debit + Credit blindly)
' 6. FIXED CRITICAL BUG: WriteSummary excludes Trail rows from totalBookDebit/totalBookCredit
'    so (as per details) sub-lines do not cancel out their parent in Books Net / OVERALL DIFF
' 7. FIXED BUG: MatchByAmountSum now attaches Trail rows for (as per details) parents
' 8. Replaced O(N^2) Bubble Sort with QuickSort (handles 10,000+ rows in < 1 second)
' 9. Dynamic outputRecs resizing (prevents Subscript out of range)
'10. Prunes UPI entries > targetAmt before subset search so busy days do not fail >20 limit
'====================================================

' Global Variables
Dim wbBank As Workbook
Dim wsResult As Worksheet
Dim wsBank As Worksheet

' Column positions - Bank Statement
Dim colBankDate As Long
Dim colBankDesc As Long
Dim colBankAmount As Long
Dim colBankDC As Long
Dim colBankRef As Long
Dim bankHeaderRow As Long

' Column positions - Books (per file)
Dim colBookDate As Long
Dim colBookParticulars As Long
Dim colBookVchNo As Long
Dim colBookDebit As Long
Dim colBookCredit As Long
Dim bookHeaderRow As Long
Dim bookPartyOffset As Long ' 0 if normal, +1 if Tally (Col B is Cr/Dr tag, Col C is Party Name)

' Transaction Types
Type BankTransaction
    RowNum As Long
    TransDate As Date
    TransDateStr As String
    Description As String
    Amount As Double
    DCType As String
    RefNo As String
    RefNoClean As String
    IsMatched As Boolean
    MatchType As String
    IsUPISettlement As Boolean
End Type

Type BookTransaction
    RowNum As Long
    OriginalRow As Long
    BranchName As String
    TransDate As Date
    TransDateStr As String
    Particulars As String
    VchNo As String
    VchNoClean As String
    Debit As Double
    Credit As Double
    IsMatched As Boolean
    MatchType As String
    IsTrailEntry As Boolean
    IsAsPerDetails As Boolean
    ParentIndex As Long
    GroupID As Long
    SortKey As Double
End Type

Type OutputRecord
    sortDate As Date
    SortOrder As Double
    bankDate As String
    BankDesc As String
    BankDebit As Double
    BankCredit As Double
    BankRef As String
    BankRowNum As Long
    HasBankData As Boolean
    bookDate As String
    BookBranch As String
    BookParticulars As String
    BookDebit As Double
    BookCredit As Double
    BookVchNo As String
    BookRowNum As Long
    HasBookData As Boolean
    Status As String
    statusCode As Integer
    isTrail As Boolean
    GroupID As Long
    dateDiff As Long
End Type

' Arrays
Dim bankTrans() As BankTransaction
Dim bookTrans() As BookTransaction
Dim outputRecs() As OutputRecord
Dim bankCount As Long
Dim bookCount As Long
Dim outputCount As Long
Dim outputCap As Long

'====================================================
' MAIN PROCEDURE - RUN THIS TO START
'====================================================
Sub BankReconciliation()
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    On Error GoTo ErrorHandler
    
    ' Step 1: Select Bank Statement(s)
    MsgBox "Step 1: Select BANK STATEMENT Excel file(s) (you can hold Ctrl to select multiple months)", vbInformation, "Select Bank Statement"
    Dim bankFiles As Variant
    bankFiles = Application.GetOpenFilename("Excel Files (*.xlsx; *.xls), *.xlsx; *.xls", , "Select Bank Statement File(s)", , True)
    
    If Not IsArray(bankFiles) Then
        If CStr(bankFiles) = "False" Then
            MsgBox "Operation cancelled!", vbExclamation
            GoTo CleanUp
        End If
    End If
    
    ' Step 2: Select Book Ledger(s)
    MsgBox "Step 2: Select BOOKS Excel file(s) (e.g. HAZIRA, PALSANA, VALSAD - hold Ctrl for multiple)", vbInformation, "Select Books File(s)"
    Dim bookFiles As Variant
    bookFiles = Application.GetOpenFilename("Excel Files (*.xlsx; *.xls), *.xlsx; *.xls", , "Select Books File(s)", , True)
    
    If Not IsArray(bookFiles) Then
        If CStr(bookFiles) = "False" Then
            MsgBox "Operation cancelled!", vbExclamation
            GoTo CleanUp
        End If
    End If
    
    ' Load all selected Bank files
    bankCount = 0
    ReDim bankTrans(1 To 1000)
    Dim fIdx As Long
    
    If IsArray(bankFiles) Then
        For fIdx = LBound(bankFiles) To UBound(bankFiles)
            Set wbBank = Workbooks.Open(CStr(bankFiles(fIdx)), ReadOnly:=True)
            Set wsBank = wbBank.Sheets(1)
            If Not FindBankColumns() Then GoTo CleanUp
            Call LoadBankDataAppend
            wbBank.Close SaveChanges:=False
            Set wbBank = Nothing
        Next fIdx
    End If
    
    ' Load all selected Book files
    bookCount = 0
    ReDim bookTrans(1 To 1000)
    Dim wbBookTmp As Workbook
    Dim wsBookTmp As Worksheet
    
    If IsArray(bookFiles) Then
        For fIdx = LBound(bookFiles) To UBound(bookFiles)
            Set wbBookTmp = Workbooks.Open(CStr(bookFiles(fIdx)), ReadOnly:=True)
            Set wsBookTmp = wbBookTmp.Sheets(1)
            If Not FindBookColumns(wsBookTmp) Then
                wbBookTmp.Close SaveChanges:=False
                GoTo CleanUp
            End If
            Dim brName As String
            brName = InferBranchName(wsBookTmp, CStr(bookFiles(fIdx)))
            Call LoadBooksDataAppend(wsBookTmp, brName)
            wbBookTmp.Close SaveChanges:=False
            Set wbBookTmp = Nothing
        Next fIdx
    End If
    
    Call ProcessAndSortBooks
    Call CreateResultSheet
    Call PerformReconciliation
    Call SortOutputRecords
    Call WriteOutputToSheet
    Call FormatResultSheet
    Call WriteSummary
    
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    wsResult.Activate
    wsResult.Range("A1").Select
    
    MsgBox "Bank Reconciliation Complete!" & vbCrLf & vbCrLf & _
           "Bank Entries Loaded: " & bankCount & vbCrLf & _
           "Book Entries Loaded: " & bookCount & vbCrLf & _
           "Results are displayed in 'Reconciliation' sheet.", _
           vbInformation, "Complete"
    
    Exit Sub
    
ErrorHandler:
    MsgBox "Error: " & Err.Description & vbCrLf & "Error Number: " & Err.Number, vbCritical, "Error"
    
CleanUp:
    On Error Resume Next
    If Not wbBank Is Nothing Then wbBank.Close SaveChanges:=False
    On Error GoTo 0
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
End Sub

'====================================================
' REFERENCE NUMBER CLEANING FUNCTIONS
'====================================================
Function CleanRefForDisplay(refValue As String) As String
    Dim result As String
    result = Trim(CStr(refValue))
    result = Replace(result, "'", "")
    result = Replace(result, """", "")
    CleanRefForDisplay = result
End Function

Function CleanRefForMatching(refValue As String) As String
    Dim result As String
    result = Trim(CStr(refValue))
    result = Replace(result, "'", "")
    result = Replace(result, """", "")
    result = Replace(result, " ", "")
    
    If result = "" Or IsRefEmpty(result) Then
        CleanRefForMatching = ""
        Exit Function
    End If
    
    Do While Len(result) > 1 And Left(result, 1) = "0"
        result = Mid(result, 2)
    Loop
    
    CleanRefForMatching = LCase(result)
End Function

Function IsRefEmpty(refValue As String) As Boolean
    Dim cleanRef As String
    cleanRef = Replace(Replace(Trim(refValue), "'", ""), " ", "")
    
    If cleanRef = "" Then
        IsRefEmpty = True
        Exit Function
    End If
    
    Dim i As Long
    For i = 1 To Len(cleanRef)
        If Mid(cleanRef, i, 1) <> "0" Then
            IsRefEmpty = False
            Exit Function
        End If
    Next i
    
    IsRefEmpty = True
End Function

'====================================================
' FIND BANK COLUMNS (AUTO-DETECT HEADER ROW 1..40)
'====================================================
Function FindBankColumns() As Boolean
    
    Dim r As Long, lastCol As Long, col As Long
    Dim header As String
    
    bankHeaderRow = 0
    colBankDate = 0: colBankDesc = 0: colBankAmount = 0
    colBankDC = 0: colBankRef = 0
    
    For r = 1 To 40
        lastCol = wsBank.Cells(r, wsBank.Columns.Count).End(xlToLeft).Column
        Dim cDate As Long, cDesc As Long, cAmt As Long, cDC As Long, cRef As Long
        cDate = 0: cDesc = 0: cAmt = 0: cDC = 0: cRef = 0
        
        For col = 1 To lastCol
            header = LCase(Trim(CStr(wsBank.Cells(r, col).Value)))
            If InStr(header, "transaction date") > 0 Or header = "date" Then
                If cDate = 0 Then cDate = col
            ElseIf InStr(header, "transaction description") > 0 Or InStr(header, "description") > 0 Or InStr(header, "narration") > 0 Then
                If cDesc = 0 Then cDesc = col
            ElseIf InStr(header, "transaction amount") > 0 Or header = "amount" Then
                If cAmt = 0 Then cAmt = col
            ElseIf InStr(header, "debit / credit") > 0 Or InStr(header, "debit/credit") > 0 Or InStr(header, "dr/cr") > 0 Or InStr(header, "dr / cr") > 0 Then
                If cDC = 0 Then cDC = col
            ElseIf InStr(header, "reference") > 0 Or InStr(header, "ref") > 0 Then
                If cRef = 0 Then cRef = col
            End If
        Next col
        
        If cDate > 0 And cAmt > 0 And cDC > 0 Then
            bankHeaderRow = r
            colBankDate = cDate
            colBankDesc = cDesc
            colBankAmount = cAmt
            colBankDC = cDC
            colBankRef = cRef
            FindBankColumns = True
            Exit Function
        End If
    Next r
    
    MsgBox "Could not find required columns in Bank Statement!" & vbCrLf & _
           "Required: Transaction Date, Transaction Amount, Debit/Credit", _
           vbCritical, "Column Error"
    FindBankColumns = False
End Function

'====================================================
' FIND BOOK COLUMNS (AUTO-DETECT HEADER ROW 1..40)
'====================================================
Function FindBookColumns(wsB As Worksheet) As Boolean
    
    Dim r As Long, lastCol As Long, col As Long
    Dim header As String
    
    bookHeaderRow = 0
    colBookDate = 0: colBookParticulars = 0: colBookVchNo = 0
    colBookDebit = 0: colBookCredit = 0
    bookPartyOffset = 0
    
    For r = 1 To 40
        lastCol = wsB.Cells(r, wsB.Columns.Count).End(xlToLeft).Column
        Dim cDate As Long, cPart As Long, cVch As Long, cDeb As Long, cCred As Long
        cDate = 0: cPart = 0: cVch = 0: cDeb = 0: cCred = 0
        
        For col = 1 To lastCol
            header = LCase(Trim(CStr(wsB.Cells(r, col).Value)))
            If header = "date" Then
                If cDate = 0 Then cDate = col
            ElseIf InStr(header, "particulars") > 0 Or InStr(header, "narration") > 0 Then
                If cPart = 0 Then cPart = col
            ElseIf InStr(header, "vch no") > 0 Or InStr(header, "voucher no") > 0 Then
                If cVch = 0 Then cVch = col
            ElseIf header = "debit" Then
                If cDeb = 0 Then cDeb = col
            ElseIf header = "credit" Then
                If cCred = 0 Then cCred = col
            End If
        Next col
        
        If cDate > 0 And cDeb > 0 And cCred > 0 Then
            bookHeaderRow = r
            colBookDate = cDate
            colBookParticulars = cPart
            colBookVchNo = cVch
            colBookDebit = cDeb
            colBookCredit = cCred
            
            ' Detect Tally layout where Particulars header is Col 2 (Cr/Dr tag) and Party Name is Col 3
            If cPart = 2 And cDeb >= 8 Then
                bookPartyOffset = 1
            End If
            
            FindBookColumns = True
            Exit Function
        End If
    Next r
    
    MsgBox "Could not find required columns in Books!" & vbCrLf & _
           "Required: Date, Debit, Credit", _
           vbCritical, "Column Error"
    FindBookColumns = False
End Function

Function InferBranchName(wsB As Worksheet, filePath As String) As String
    Dim line1 As String
    line1 = Trim(CStr(wsB.Cells(1, 1).Value))
    If InStr(line1, " - ") > 0 Then
        Dim parts() As String
        parts = Split(line1, " - ")
        Dim cand As String
        cand = UCase(Trim(parts(UBound(parts))))
        If cand <> "" And Len(cand) <= 32 Then
            InferBranchName = cand
            Exit Function
        End If
    End If
    Dim fName As String
    fName = Mid(filePath, InStrRev(filePath, "\") + 1)
    If InStrRev(fName, ".") > 0 Then fName = Left(fName, InStrRev(fName, ".") - 1)
    InferBranchName = UCase(Trim(fName))
End Function

'====================================================
' LOAD BANK DATA (APPENDABLE)
'====================================================
Sub LoadBankDataAppend()
    
    Dim lastRow As Long, i As Long
    lastRow = GetLastRow(wsBank, colBankDate)
    If lastRow <= bankHeaderRow Then Exit Sub
    
    For i = bankHeaderRow + 1 To lastRow
        Dim dtVal As Variant, amtVal As Double, dcVal As String
        dtVal = wsBank.Cells(i, colBankDate).Value
        amtVal = ParseAmount(wsBank.Cells(i, colBankAmount).Value)
        dcVal = UCase(Trim(CStr(wsBank.Cells(i, colBankDC).Value)))
        
        If Trim(CStr(dtVal)) <> "" And amtVal > 0 And (Left(dcVal, 1) = "D" Or Left(dcVal, 1) = "C") Then
            bankCount = bankCount + 1
            If bankCount > UBound(bankTrans) Then
                ReDim Preserve bankTrans(1 To UBound(bankTrans) * 2)
            End If
            
            With bankTrans(bankCount)
                .RowNum = bankCount
                .TransDate = ParseDate(dtVal)
                .TransDateStr = Trim(CStr(dtVal))
                If colBankDesc > 0 Then .Description = Trim(CStr(wsBank.Cells(i, colBankDesc).Value))
                .Amount = amtVal
                .DCType = Left(dcVal, 1)
                If colBankRef > 0 Then
                    .RefNo = CleanRefForDisplay(CStr(wsBank.Cells(i, colBankRef).Value))
                    .RefNoClean = CleanRefForMatching(CStr(wsBank.Cells(i, colBankRef).Value))
                Else
                    .RefNo = "": .RefNoClean = ""
                End If
                .IsUPISettlement = IsUPISettlementEntry(.Description)
                .IsMatched = False
                .MatchType = ""
            End With
        End If
    Next i
    
End Sub

'====================================================
' LOAD BOOKS DATA (APPENDABLE, SKIPS OPENING/CLOSING/TOTALS)
'====================================================
Sub LoadBooksDataAppend(wsB As Worksheet, branchName As String)
    
    Dim lastRow As Long, i As Long, tempLast As Long
    lastRow = GetLastRow(wsB, colBookDate)
    If colBookParticulars > 0 Then
        tempLast = GetLastRow(wsB, colBookParticulars + bookPartyOffset)
        If tempLast > lastRow Then lastRow = tempLast
    End If
    tempLast = GetLastRow(wsB, colBookDebit)
    If tempLast > lastRow Then lastRow = tempLast
    tempLast = GetLastRow(wsB, colBookCredit)
    If tempLast > lastRow Then lastRow = tempLast
    
    If lastRow <= bookHeaderRow Then Exit Sub
    
    For i = bookHeaderRow + 1 To lastRow
        Dim dateVal As Variant, partVal As String, debVal As Double, credVal As Double
        dateVal = wsB.Cells(i, colBookDate).Value
        
        If colBookParticulars > 0 Then
            partVal = Trim(CStr(wsB.Cells(i, colBookParticulars + bookPartyOffset).Value))
        Else
            partVal = ""
        End If
        
        debVal = ParseAmount(wsB.Cells(i, colBookDebit).Value)
        credVal = ParseAmount(wsB.Cells(i, colBookCredit).Value)
        
        ' Skip Opening Balance, Closing Balance, and Tally footer total rows
        Dim partLower As String
        partLower = LCase(partVal)
        If partLower = "opening balance" Or partLower = "closing balance" Then GoTo NextBookRow
        If Trim(CStr(dateVal)) = "" And partVal = "" Then GoTo NextBookRow
        If debVal <= 0 And credVal <= 0 Then GoTo NextBookRow
        
        bookCount = bookCount + 1
        If bookCount > UBound(bookTrans) Then
            ReDim Preserve bookTrans(1 To UBound(bookTrans) * 2)
        End If
        
        With bookTrans(bookCount)
            .RowNum = bookCount
            .OriginalRow = i
            .BranchName = branchName
            .TransDateStr = Trim(CStr(dateVal))
            
            If IsEmpty(dateVal) Or .TransDateStr = "" Then
                .TransDate = DateSerial(1900, 1, 1)
            Else
                .TransDate = ParseDate(dateVal)
            End If
            
            .Particulars = partVal
            
            If colBookVchNo > 0 Then
                .VchNo = CleanRefForDisplay(CStr(wsB.Cells(i, colBookVchNo).Value))
                .VchNoClean = CleanRefForMatching(CStr(wsB.Cells(i, colBookVchNo).Value))
            Else
                .VchNo = "": .VchNoClean = ""
            End If
            
            .Debit = debVal
            .Credit = credVal
            
            If InStr(partLower, "as per details") > 0 Then
                .IsAsPerDetails = True
            Else
                .IsAsPerDetails = False
            End If
            
            .IsTrailEntry = False
            .ParentIndex = 0
            .GroupID = 0
            .IsMatched = False
            .MatchType = ""
        End With
NextBookRow:
    Next i
    
End Sub

'====================================================
' PROCESS AND SORT BOOKS (WITH QUICKSORT)
'====================================================
Sub ProcessAndSortBooks()
    
    If bookCount = 0 Then Exit Sub
    ReDim Preserve bookTrans(1 To bookCount)
    If bankCount > 0 Then ReDim Preserve bankTrans(1 To bankCount)
    
    Dim i As Long
    Dim currentGroupID As Long
    Dim parentIdx As Long
    Dim parentDate As Date
    Dim parentMainType As String
    
    currentGroupID = 0
    parentIdx = 0
    
    For i = 1 To bookCount
        If bookTrans(i).IsAsPerDetails Then
            currentGroupID = currentGroupID + 1
            bookTrans(i).GroupID = currentGroupID
            bookTrans(i).IsTrailEntry = False
            parentIdx = i
            parentDate = bookTrans(i).TransDate
            If bookTrans(i).Debit > 0 Then parentMainType = "D" Else parentMainType = "C"
            
        ElseIf bookTrans(i).TransDateStr = "" And parentIdx > 0 Then
            bookTrans(i).IsTrailEntry = True
            bookTrans(i).ParentIndex = parentIdx
            bookTrans(i).GroupID = currentGroupID
            bookTrans(i).TransDate = parentDate
        Else
            parentIdx = 0
            bookTrans(i).GroupID = 0
            bookTrans(i).IsTrailEntry = False
        End If
    Next i
    
    Dim trailSeq As Long
    trailSeq = 0
    
    For i = 1 To bookCount
        If bookTrans(i).IsAsPerDetails Then
            bookTrans(i).SortKey = CDbl(bookTrans(i).TransDate) + (i / 1000000#)
            trailSeq = 0
        ElseIf bookTrans(i).IsTrailEntry Then
            trailSeq = trailSeq + 1
            bookTrans(i).SortKey = CDbl(bookTrans(bookTrans(i).ParentIndex).TransDate) + _
                                   (bookTrans(i).ParentIndex / 1000000#) + _
                                   (trailSeq / 100000000#)
        Else
            bookTrans(i).SortKey = CDbl(bookTrans(i).TransDate) + (i / 1000000#)
            trailSeq = 0
        End If
    Next i
    
    If bookCount > 1 Then Call QuickSortBooks(1, bookCount)
    
    Dim parentMap As Object
    Set parentMap = CreateObject("Scripting.Dictionary")
    
    For i = 1 To bookCount
        If bookTrans(i).IsAsPerDetails Then
            If Not parentMap.Exists(bookTrans(i).GroupID) Then
                parentMap.Add bookTrans(i).GroupID, i
            End If
        End If
    Next i
    
    For i = 1 To bookCount
        If bookTrans(i).IsTrailEntry And bookTrans(i).GroupID > 0 Then
            If parentMap.Exists(bookTrans(i).GroupID) Then
                bookTrans(i).ParentIndex = parentMap(bookTrans(i).GroupID)
            End If
        End If
    Next i
    
End Sub

Sub QuickSortBooks(ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long
    Dim pivot As Double
    Dim tmp As BookTransaction
    
    i = lo: j = hi
    pivot = bookTrans((lo + hi) \ 2).SortKey
    
    Do While i <= j
        Do While bookTrans(i).SortKey < pivot: i = i + 1: Loop
        Do While bookTrans(j).SortKey > pivot: j = j - 1: Loop
        If i <= j Then
            tmp = bookTrans(i): bookTrans(i) = bookTrans(j): bookTrans(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    
    If lo < j Then QuickSortBooks lo, j
    If i < hi Then QuickSortBooks i, hi
End Sub

'====================================================
' DYNAMIC OUTPUT BUFFER HELPER
'====================================================
Function NextOutputSlot() As Long
    outputCount = outputCount + 1
    If outputCount > outputCap Then
        outputCap = outputCap * 2
        ReDim Preserve outputRecs(1 To outputCap)
    End If
    NextOutputSlot = outputCount
End Function

'====================================================
' CREATE RESULT SHEET
'====================================================
Sub CreateResultSheet()
    
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Reconciliation").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsResult = ThisWorkbook.Sheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
    wsResult.Name = "Reconciliation"
    
    With wsResult
        .Range("A1").Value = "BANK RECONCILIATION STATEMENT"
        .Range("A1:O1").Merge
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 16
        .Range("A1").HorizontalAlignment = xlCenter
        .Range("A1").Interior.Color = RGB(0, 51, 102)
        .Range("A1").Font.Color = RGB(255, 255, 255)
        .Rows(1).RowHeight = 30
        
        .Range("A2").Value = "AS PER BANK STATEMENT"
        .Range("A2:F2").Merge
        .Range("A2").Font.Bold = True
        .Range("A2").Font.Size = 12
        .Range("A2").HorizontalAlignment = xlCenter
        .Range("A2:F2").Interior.Color = RGB(0, 102, 204)
        .Range("A2:F2").Font.Color = RGB(255, 255, 255)
        
        .Range("A3").Value = "S.No."
        .Range("B3").Value = "Date"
        .Range("C3").Value = "Description"
        .Range("D3").Value = "Debit"
        .Range("E3").Value = "Credit"
        .Range("F3").Value = "Reference No."
        .Range("A3:F3").Font.Bold = True
        .Range("A3:F3").Interior.Color = RGB(155, 194, 230)
        .Range("A3:F3").HorizontalAlignment = xlCenter
        
        .Range("G2:G3").Interior.Color = RGB(64, 64, 64)
        .Columns("G").ColumnWidth = 1.5
        
        .Range("H2").Value = "AS PER BOOKS"
        .Range("H2:M2").Merge
        .Range("H2").Font.Bold = True
        .Range("H2").Font.Size = 12
        .Range("H2").HorizontalAlignment = xlCenter
        .Range("H2:M2").Interior.Color = RGB(0, 153, 76)
        .Range("H2:M2").Font.Color = RGB(255, 255, 255)
        
        .Range("H3").Value = "Date"
        .Range("I3").Value = "Branch"
        .Range("J3").Value = "Particulars"
        .Range("K3").Value = "Debit"
        .Range("L3").Value = "Credit"
        .Range("M3").Value = "Vch No."
        .Range("H3:M3").Font.Bold = True
        .Range("H3:M3").Interior.Color = RGB(146, 208, 80)
        .Range("H3:M3").HorizontalAlignment = xlCenter
        
        .Range("N2:N3").Merge
        .Range("N2").Value = "STATUS"
        .Range("N2").Font.Bold = True
        .Range("N2").HorizontalAlignment = xlCenter
        .Range("N2").VerticalAlignment = xlCenter
        .Range("N2").Interior.Color = RGB(255, 192, 0)
        
        .Range("O2:O3").Merge
        .Range("O2").Value = "DIFF"
        .Range("O2").Font.Bold = True
        .Range("O2").HorizontalAlignment = xlCenter
        .Range("O2").VerticalAlignment = xlCenter
        .Range("O2").Interior.Color = RGB(255, 80, 80)
        .Range("O2").Font.Color = RGB(255, 255, 255)
    End With
    
End Sub

'====================================================
' PERFORM RECONCILIATION
'====================================================
Sub PerformReconciliation()
    
    outputCap = bankCount + bookCount + 2000
    ReDim outputRecs(1 To outputCap)
    outputCount = 0
    
    ' Pass 1: Match by Ref No. + Amount (ALL same Vch No + same DC side combined)
    Call MatchByRefNoAndAmountCombined
    
    ' Pass 2: UPI Settlement (Progressive: -1, then -1+-2, then -1+-2+-3, then ALL)
    Call MatchUPISettlements
    
    ' Pass 3: Match by Amount Sum (when Bank Ref is empty)
    Call MatchByAmountSum
    
    ' Pass 4: Match by Date + Amount (single entries)
    Call MatchByDateAndAmount
    
    ' Pass 5: FINAL CLEANUP - Prefers closer date combinations (SAME DC SIDE ONLY!)
    Call FinalCleanupMatching
    
    ' Pass 5B: NETTED JOURNAL / PARTY OFFSET MATCHING (e.g. Receipt Dr - Journal Cr = Bank Credit)
    Call MatchNettedJournalSettlements
    
    ' Pass 6: Add unmatched bank entries
    Call AddUnmatchedBankEntries
    
    ' Pass 7: Add unmatched books entries
    Call AddUnmatchedBooksEntries
    
    If outputCount > 0 Then
        ReDim Preserve outputRecs(1 To outputCount)
    End If
    
End Sub

'====================================================
' PASS 1: MATCH BY REF NO AND AMOUNT (FIXED: INCLUDES DC SIDE IN KEY!)
'====================================================
Sub MatchByRefNoAndAmountCombined()
    
    Dim b As Long, k As Long
    Dim bankRefClean As String, bankAmt As Double, bankDC As String
    
    Dim vchGroups As Object: Set vchGroups = CreateObject("Scripting.Dictionary")
    Dim vchIndices As Object: Set vchIndices = CreateObject("Scripting.Dictionary")
    Dim vchMinDate As Object: Set vchMinDate = CreateObject("Scripting.Dictionary")
    Dim vchMaxDate As Object: Set vchMaxDate = CreateObject("Scripting.Dictionary")
    
    For k = 1 To bookCount
        If Not bookTrans(k).IsMatched And Not bookTrans(k).IsTrailEntry And bookTrans(k).VchNoClean <> "" Then
            Dim bookSide As String, amt As Double
            If bookTrans(k).Debit > 0 Then
                bookSide = "C": amt = bookTrans(k).Debit
            Else
                bookSide = "D": amt = bookTrans(k).Credit
            End If
            
            Dim groupKey As String
            groupKey = bookSide & "|" & bookTrans(k).VchNoClean
            
            If vchGroups.Exists(groupKey) Then
                vchGroups(groupKey) = vchGroups(groupKey) + amt
                vchIndices(groupKey) = vchIndices(groupKey) & "," & k
                If bookTrans(k).TransDate < vchMinDate(groupKey) Then vchMinDate(groupKey) = bookTrans(k).TransDate
                If bookTrans(k).TransDate > vchMaxDate(groupKey) Then vchMaxDate(groupKey) = bookTrans(k).TransDate
            Else
                vchGroups.Add groupKey, amt
                vchIndices.Add groupKey, CStr(k)
                vchMinDate.Add groupKey, bookTrans(k).TransDate
                vchMaxDate.Add groupKey, bookTrans(k).TransDate
            End If
        End If
    Next k
    
    For b = 1 To bankCount
        If Not bankTrans(b).IsMatched And Not bankTrans(b).IsUPISettlement Then
            bankRefClean = bankTrans(b).RefNoClean
            bankAmt = bankTrans(b).Amount
            bankDC = bankTrans(b).DCType
            
            Dim lookupKey As String
            lookupKey = bankDC & "|" & bankRefClean
            
            If Not IsRefEmpty(bankTrans(b).RefNo) And bankRefClean <> "" Then
                If vchGroups.Exists(lookupKey) Then
                    If Abs(vchGroups(lookupKey) - bankAmt) < 0.01 Then
                        
                        Dim bankDateVal As Date: bankDateVal = Int(bankTrans(b).TransDate)
                        Dim minBookDate As Date: minBookDate = vchMinDate(lookupKey)
                        Dim maxBookDate As Date: maxBookDate = vchMaxDate(lookupKey)
                        
                        Dim dateDiff As Long
                        If bankDateVal >= minBookDate And bankDateVal <= maxBookDate Then
                            dateDiff = 0
                        ElseIf bankDateVal > maxBookDate Then
                            dateDiff = Abs(Int(bankDateVal) - Int(maxBookDate))
                        Else
                            dateDiff = Abs(Int(minBookDate) - Int(bankDateVal))
                        End If
                        
                        bankTrans(b).IsMatched = True
                        bankTrans(b).MatchType = "Ref+Amt"
                        
                        Dim validIndices() As Long, validCount As Long
                        validCount = ParseIndexList(vchIndices(lookupKey), validIndices)
                        If validCount = 0 Then GoTo NextBankRef
                        
                        Dim idx As Long
                        For idx = 1 To validCount
                            k = validIndices(idx)
                            bookTrans(k).IsMatched = True
                            bookTrans(k).MatchType = "Ref+Amt"
                        Next idx
                        
                        If validCount = 1 Then
                            k = validIndices(1)
                            Call AddMatchedOutputWithDateCheck(b, k, dateDiff)
                            If bookTrans(k).IsAsPerDetails Then
                                Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + 0.9999)
                            End If
                        Else
                            Dim partCounter As Double: partCounter = 0
                            For idx = 1 To validCount - 1
                                k = validIndices(idx)
                                partCounter = partCounter + 1
                                Call AddSplitEntryOutputWithDateCheck(b, k, dateDiff)
                                If bookTrans(k).IsAsPerDetails Then
                                    Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + (partCounter / 10000#) + 0.00001)
                                End If
                            Next idx
                            k = validIndices(validCount)
                            Call AddMatchedOutputWithDateCheck(b, k, dateDiff)
                            If bookTrans(k).IsAsPerDetails Then
                                Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + 0.9999)
                            End If
                        End If
                        
                        vchGroups.Remove lookupKey
                        vchIndices.Remove lookupKey
                        vchMinDate.Remove lookupKey
                        vchMaxDate.Remove lookupKey
                    End If
                End If
            End If
NextBankRef:
        End If
    Next b
    
End Sub

'====================================================
' PASS 2: MATCH UPI SETTLEMENTS (PROGRESSIVE DAY MATCHING)
'====================================================
Sub MatchUPISettlements()
    
    Dim b As Long, k As Long
    Dim partCounter As Double
    
    For b = 1 To bankCount
        If bankTrans(b).IsUPISettlement And Not bankTrans(b).IsMatched Then
            
            Dim bankAmt As Double: bankAmt = bankTrans(b).Amount
            Dim bankDate As Date: bankDate = Int(bankTrans(b).TransDate)
            Dim bankDC As String: bankDC = bankTrans(b).DCType
            partCounter = 0
            
            Dim matchedIndices As String: matchedIndices = ""
            Dim matchFound As Boolean: matchFound = False
            
            Dim day1Indices As String, day1Sum As Double
            Dim day2Indices As String, day2Sum As Double
            Dim day3Indices As String, day3Sum As Double
            Dim day0Indices As String, day0Sum As Double
            day1Indices = "": day1Sum = 0
            day2Indices = "": day2Sum = 0
            day3Indices = "": day3Sum = 0
            day0Indices = "": day0Sum = 0
            
            For k = 1 To bookCount
                If Not bookTrans(k).IsMatched And Not bookTrans(k).IsTrailEntry And Not bookTrans(k).IsAsPerDetails Then
                    Dim bookDate As Date: bookDate = Int(bookTrans(k).TransDate)
                    Dim bookAmt As Double: bookAmt = GetBookAmount(k, bankDC)
                    
                    If bookAmt > 0 And bookAmt <= bankAmt + 0.01 Then
                        If bookDate = bankDate - 1 Then
                            day1Sum = day1Sum + bookAmt: day1Indices = day1Indices & k & ","
                        ElseIf bookDate = bankDate - 2 Then
                            day2Sum = day2Sum + bookAmt: day2Indices = day2Indices & k & ","
                        ElseIf bookDate = bankDate - 3 Then
                            day3Sum = day3Sum + bookAmt: day3Indices = day3Indices & k & ","
                        ElseIf bookDate = bankDate Then
                            day0Sum = day0Sum + bookAmt: day0Indices = day0Indices & k & ","
                        End If
                    End If
                End If
            Next k
            
            Dim pools(1 To 4) As String
            Dim sums(1 To 4) As Double
            pools(1) = day1Indices: sums(1) = day1Sum
            pools(2) = day1Indices & day2Indices: sums(2) = day1Sum + day2Sum
            pools(3) = day1Indices & day2Indices & day3Indices: sums(3) = day1Sum + day2Sum + day3Sum
            pools(4) = day1Indices & day2Indices & day3Indices & day0Indices: sums(4) = day1Sum + day2Sum + day3Sum + day0Sum
            
            Dim stepIdx As Long
            For stepIdx = 1 To 4
                If pools(stepIdx) <> "" Then
                    If Abs(sums(stepIdx) - bankAmt) < 0.01 And sums(stepIdx) > 0 Then
                        matchedIndices = pools(stepIdx): matchFound = True: Exit For
                    End If
                    Dim sMatch As String
                    sMatch = FindSingleEntryMatchForSide(pools(stepIdx), bankAmt, bankDC)
                    If sMatch <> "" Then
                        matchedIndices = sMatch: matchFound = True: Exit For
                    End If
                    If sums(stepIdx) > bankAmt Then
                        Dim subMatch As String
                        subMatch = FindSubsetMatchForSide(pools(stepIdx), bankAmt, bankDC)
                        If subMatch <> "" Then
                            matchedIndices = subMatch: matchFound = True: Exit For
                        End If
                    End If
                End If
            Next stepIdx
            
            If matchFound And matchedIndices <> "" Then
                bankTrans(b).IsMatched = True
                bankTrans(b).MatchType = "UPI Sett"
                
                Dim validIndices() As Long, validCount As Long
                validCount = ParseIndexList(matchedIndices, validIndices)
                If validCount = 0 Then GoTo NextBankUPI
                
                Dim idx As Long, slot As Long
                For idx = 1 To validCount
                    bookTrans(validIndices(idx)).IsMatched = True
                    bookTrans(validIndices(idx)).MatchType = "UPI Sett"
                Next idx
                
                If validCount = 1 Then
                    k = validIndices(1)
                    slot = NextOutputSlot()
                    With outputRecs(slot)
                        .sortDate = bankTrans(b).TransDate
                        .SortOrder = bankTrans(b).RowNum
                        .bankDate = FormatDateOutput(bankTrans(b).TransDate)
                        .BankDesc = bankTrans(b).Description
                        If bankTrans(b).DCType = "D" Then .BankDebit = bankTrans(b).Amount Else .BankCredit = bankTrans(b).Amount
                        .BankRef = bankTrans(b).RefNo: .BankRowNum = bankTrans(b).RowNum: .HasBankData = True
                        .bookDate = FormatDateOutput(bookTrans(k).TransDate)
                        .BookBranch = bookTrans(k).BranchName
                        .BookParticulars = bookTrans(k).Particulars
                        .BookDebit = bookTrans(k).Debit: .BookCredit = bookTrans(k).Credit
                        .BookVchNo = bookTrans(k).VchNo: .BookRowNum = bookTrans(k).OriginalRow: .HasBookData = True
                        .Status = "UPI Settlement": .statusCode = 5
                    End With
                Else
                    For idx = 1 To validCount - 1
                        k = validIndices(idx)
                        partCounter = partCounter + 1
                        slot = NextOutputSlot()
                        With outputRecs(slot)
                            .sortDate = bankTrans(b).TransDate
                            .SortOrder = bankTrans(b).RowNum + (partCounter / 10000#)
                            .bookDate = FormatDateOutput(bookTrans(k).TransDate)
                            .BookBranch = bookTrans(k).BranchName
                            .BookParticulars = bookTrans(k).Particulars
                            .BookDebit = bookTrans(k).Debit: .BookCredit = bookTrans(k).Credit
                            .BookVchNo = bookTrans(k).VchNo: .BookRowNum = bookTrans(k).OriginalRow: .HasBookData = True
                            .Status = "UPI (Part)": .statusCode = 5
                        End With
                    Next idx
                    k = validIndices(validCount)
                    slot = NextOutputSlot()
                    With outputRecs(slot)
                        .sortDate = bankTrans(b).TransDate
                        .SortOrder = bankTrans(b).RowNum + 0.9999
                        .bankDate = FormatDateOutput(bankTrans(b).TransDate)
                        .BankDesc = bankTrans(b).Description
                        If bankTrans(b).DCType = "D" Then .BankDebit = bankTrans(b).Amount Else .BankCredit = bankTrans(b).Amount
                        .BankRef = bankTrans(b).RefNo: .BankRowNum = bankTrans(b).RowNum: .HasBankData = True
                        .bookDate = FormatDateOutput(bookTrans(k).TransDate)
                        .BookBranch = bookTrans(k).BranchName
                        .BookParticulars = bookTrans(k).Particulars
                        .BookDebit = bookTrans(k).Debit: .BookCredit = bookTrans(k).Credit
                        .BookVchNo = bookTrans(k).VchNo: .BookRowNum = bookTrans(k).OriginalRow: .HasBookData = True
                        .Status = "UPI Settlement": .statusCode = 5
                    End With
                End If
            End If
NextBankUPI:
        End If
    Next b
    
End Sub

'====================================================
' PASS 3: MATCH BY AMOUNT SUM (FIXED: ATTACHES TRAIL ROWS)
'====================================================
Sub MatchByAmountSum()
    
    Dim b As Long, k As Long
    Dim partCounter As Double
    
    For b = 1 To bankCount
        If Not bankTrans(b).IsMatched And IsRefEmpty(bankTrans(b).RefNo) And Not bankTrans(b).IsUPISettlement Then
            
            Dim bankAmt As Double: bankAmt = bankTrans(b).Amount
            Dim bankDate As Date: bankDate = Int(bankTrans(b).TransDate)
            Dim bankDC As String: bankDC = bankTrans(b).DCType
            partCounter = 0
            
            Dim matchedIndices As String: matchedIndices = ""
            Dim matchFound As Boolean: matchFound = False
            Dim actualDateDiff As Long: actualDateDiff = 0
            
            matchedIndices = FindAmountSumMatch(bankAmt, bankDate, bankDC)
            If matchedIndices <> "" Then matchFound = True: actualDateDiff = 0
            
            If Not matchFound Then
                matchedIndices = FindAmountSumMatch(bankAmt, bankDate - 1, bankDC)
                If matchedIndices <> "" Then matchFound = True: actualDateDiff = 1
            End If
            
            If Not matchFound Then
                matchedIndices = FindAmountSumMatch(bankAmt, bankDate + 1, bankDC)
                If matchedIndices <> "" Then matchFound = True: actualDateDiff = 1
            End If
            
            If matchFound And matchedIndices <> "" Then
                bankTrans(b).IsMatched = True
                bankTrans(b).MatchType = "AmtSum"
                
                Dim validIndices() As Long, validCount As Long
                validCount = ParseIndexList(matchedIndices, validIndices)
                If validCount = 0 Then GoTo NextBankAmt
                
                Dim idx As Long
                For idx = 1 To validCount
                    bookTrans(validIndices(idx)).IsMatched = True
                    bookTrans(validIndices(idx)).MatchType = "AmtSum"
                Next idx
                
                If validCount = 1 Then
                    k = validIndices(1)
                    Call AddMatchedOutputWithDateCheck(b, k, actualDateDiff)
                    If bookTrans(k).IsAsPerDetails Then
                        Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + 0.9999)
                    End If
                Else
                    For idx = 1 To validCount - 1
                        k = validIndices(idx)
                        partCounter = partCounter + 1
                        Call AddSplitEntryOutputWithDateCheck(b, k, actualDateDiff)
                        If bookTrans(k).IsAsPerDetails Then
                            Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + (partCounter / 10000#) + 0.00001)
                        End If
                    Next idx
                    k = validIndices(validCount)
                    Call AddMatchedOutputWithDateCheck(b, k, actualDateDiff)
                    If bookTrans(k).IsAsPerDetails Then
                        Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + 0.9999)
                    End If
                End If
            End If
NextBankAmt:
        End If
    Next b
    
End Sub

Function FindAmountSumMatch(targetAmt As Double, targetDate As Date, bankDC As String) As String
    
    FindAmountSumMatch = ""
    Dim k As Long, indices As String, totalAmt As Double
    indices = "": totalAmt = 0
    
    For k = 1 To bookCount
        If Not bookTrans(k).IsMatched And Not bookTrans(k).IsTrailEntry Then
            If Int(bookTrans(k).TransDate) = Int(targetDate) Then
                Dim amt As Double: amt = GetBookAmount(k, bankDC)
                If amt > 0 And amt <= targetAmt + 0.01 Then
                    totalAmt = totalAmt + amt
                    indices = indices & k & ","
                End If
            End If
        End If
    Next k
    
    If Abs(totalAmt - targetAmt) < 0.01 And totalAmt > 0 Then
        FindAmountSumMatch = indices
        Exit Function
    End If
    
    If totalAmt > targetAmt And indices <> "" Then
        FindAmountSumMatch = FindSubsetMatchForSide(indices, targetAmt, bankDC)
    End If
    
End Function

'====================================================
' PASS 4: MATCH BY DATE AND AMOUNT
'====================================================
Sub MatchByDateAndAmount()
    
    Dim b As Long, k As Long
    
    For b = 1 To bankCount
        If Not bankTrans(b).IsMatched And Not bankTrans(b).IsUPISettlement Then
            Dim bankAmt As Double: bankAmt = bankTrans(b).Amount
            Dim bankDC As String: bankDC = bankTrans(b).DCType
            Dim bankDate As Date: bankDate = Int(bankTrans(b).TransDate)
            
            For k = 1 To bookCount
                If Not bookTrans(k).IsMatched And Not bookTrans(k).IsTrailEntry Then
                    Dim bookAmt As Double: bookAmt = GetBookAmount(k, bankDC)
                    Dim bookDate As Date: bookDate = Int(bookTrans(k).TransDate)
                    
                    If Abs(bankDate - bookDate) <= 1 And Abs(bookAmt - bankAmt) < 0.01 And bookAmt > 0 Then
                        bankTrans(b).IsMatched = True: bankTrans(b).MatchType = "Date+Amt"
                        bookTrans(k).IsMatched = True: bookTrans(k).MatchType = "Date+Amt"
                        Call AddMatchedOutputWithDateCheck(b, k, Abs(bankDate - bookDate))
                        If bookTrans(k).IsAsPerDetails Then
                            Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + 0.9999)
                        End If
                        Exit For
                    End If
                End If
            Next k
        End If
    Next b
    
End Sub

'====================================================
' PASS 5: FINAL CLEANUP MATCHING (FIXED: ENFORCES SAME DC SIDE!)
'====================================================
Sub FinalCleanupMatching()
    
    Dim b As Long, k As Long
    Dim partCounter As Double
    Dim maxDateTolerance As Long: maxDateTolerance = 30
    
    For b = 1 To bankCount
        If Not bankTrans(b).IsMatched And Not bankTrans(b).IsUPISettlement Then
            
            Dim bankAmt As Double: bankAmt = bankTrans(b).Amount
            Dim bankDate As Date: bankDate = Int(bankTrans(b).TransDate)
            Dim bankDC As String: bankDC = bankTrans(b).DCType
            partCounter = 0
            
            Dim matchedIndices As String: matchedIndices = ""
            Dim matchFound As Boolean: matchFound = False
            Dim actualDateDiff As Long: actualDateDiff = 0
            
            Dim dateTol As Long
            For dateTol = 0 To maxDateTolerance
                If matchFound Then Exit For
                
                Dim windowIndices As String: windowIndices = ""
                Dim windowSum As Double: windowSum = 0
                
                For k = 1 To bookCount
                    If Not bookTrans(k).IsMatched And Not bookTrans(k).IsTrailEntry Then
                        If Abs(Int(bookTrans(k).TransDate) - bankDate) <= dateTol Then
                            Dim amt As Double: amt = GetBookAmount(k, bankDC)
                            If amt > 0 And amt <= bankAmt + 0.01 Then
                                windowSum = windowSum + amt
                                windowIndices = windowIndices & k & ","
                            End If
                        End If
                    End If
                Next k
                
                If windowIndices <> "" Then
                    If Abs(windowSum - bankAmt) < 0.01 And windowSum > 0 Then
                        matchedIndices = windowIndices: matchFound = True: actualDateDiff = dateTol: Exit For
                    End If
                    
                    Dim singleMatch As String
                    singleMatch = FindSingleEntryMatchForSide(windowIndices, bankAmt, bankDC)
                    If singleMatch <> "" Then
                        matchedIndices = singleMatch: matchFound = True: actualDateDiff = dateTol: Exit For
                    End If
                    
                    If windowSum > bankAmt Then
                        Dim subsetMatch As String
                        subsetMatch = FindSubsetMatchFinalWithDatePriority(windowIndices, bankAmt, bankDate, bankDC)
                        If subsetMatch <> "" Then
                            matchedIndices = subsetMatch: matchFound = True: actualDateDiff = dateTol: Exit For
                        End If
                    End If
                End If
            Next dateTol
            
            If matchFound And matchedIndices <> "" Then
                bankTrans(b).IsMatched = True: bankTrans(b).MatchType = "Final"
                
                Dim validIndices() As Long, validCount As Long
                validCount = ParseIndexList(matchedIndices, validIndices)
                If validCount = 0 Then GoTo NextBankFinal
                
                Dim idx As Long
                For idx = 1 To validCount
                    bookTrans(validIndices(idx)).IsMatched = True
                    bookTrans(validIndices(idx)).MatchType = "Final"
                Next idx
                
                If validCount = 1 Then
                    k = validIndices(1)
                    Call AddFinalMatchedOutput(b, k, actualDateDiff)
                    If bookTrans(k).IsAsPerDetails Then
                        Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + 0.9999)
                    End If
                Else
                    For idx = 1 To validCount - 1
                        k = validIndices(idx)
                        partCounter = partCounter + 1
                        Call AddFinalSplitOutput(b, k, actualDateDiff)
                        If bookTrans(k).IsAsPerDetails Then
                            Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + (partCounter / 10000#) + 0.00001)
                        End If
                    Next idx
                    k = validIndices(validCount)
                    Call AddFinalMatchedOutput(b, k, actualDateDiff)
                    If bookTrans(k).IsAsPerDetails Then
                        Call AddTrailEntriesForParent(k, bankTrans(b).TransDate, bankTrans(b).RowNum + 0.9999)
                    End If
                End If
            End If
NextBankFinal:
        End If
    Next b
    
End Sub

'====================================================
' SIDE-AWARE SINGLE & SUBSET HELPERS
'====================================================
Function ParseIndexList(ByVal indicesStr As String, ByRef outArr() As Long) As Long
    Dim parts() As String, i As Long, cnt As Long
    parts = Split(indicesStr, ",")
    cnt = 0
    For i = 0 To UBound(parts)
        If Trim(parts(i)) <> "" Then cnt = cnt + 1
    Next i
    If cnt = 0 Then ParseIndexList = 0: Exit Function
    ReDim outArr(1 To cnt)
    Dim pos As Long: pos = 0
    For i = 0 To UBound(parts)
        If Trim(parts(i)) <> "" Then
            pos = pos + 1
            outArr(pos) = CLng(Trim(parts(i)))
        End If
    Next i
    ParseIndexList = cnt
End Function

Function FindSingleEntryMatchForSide(indicesStr As String, targetAmt As Double, bankDC As String) As String
    FindSingleEntryMatchForSide = ""
    Dim idxArr() As Long, cnt As Long, i As Long
    cnt = ParseIndexList(indicesStr, idxArr)
    For i = 1 To cnt
        If Abs(GetBookAmount(idxArr(i), bankDC) - targetAmt) < 0.01 Then
            FindSingleEntryMatchForSide = CStr(idxArr(i)) & ","
            Exit Function
        End If
    Next i
End Function

Function FindSubsetMatchForSide(indicesStr As String, targetAmt As Double, bankDC As String) As String
    FindSubsetMatchForSide = ""
    Dim idxArr() As Long, cnt As Long, i As Long
    cnt = ParseIndexList(indicesStr, idxArr)
    If cnt < 2 Or cnt > 22 Then Exit Function
    
    Dim amtArr() As Double
    ReDim amtArr(1 To cnt)
    For i = 1 To cnt: amtArr(i) = GetBookAmount(idxArr(i), bankDC): Next i
    
    FindSubsetMatchForSide = SearchSubsetK(idxArr, amtArr, cnt, targetAmt)
End Function

Function FindSubsetMatchFinalWithDatePriority(indicesStr As String, targetAmt As Double, bankDate As Date, bankDC As String) As String
    FindSubsetMatchFinalWithDatePriority = ""
    Dim idxArr() As Long, cnt As Long, i As Long, j As Long
    cnt = ParseIndexList(indicesStr, idxArr)
    If cnt < 2 Or cnt > 22 Then Exit Function
    
    Dim amtArr() As Double, dateArr() As Date
    ReDim amtArr(1 To cnt): ReDim dateArr(1 To cnt)
    For i = 1 To cnt
        amtArr(i) = GetBookAmount(idxArr(i), bankDC)
        dateArr(i) = bookTrans(idxArr(i)).TransDate
    Next i
    
    Dim tIdx As Long, tAmt As Double, tDt As Date
    For i = 1 To cnt - 1
        For j = i + 1 To cnt
            If Abs(dateArr(j) - bankDate) < Abs(dateArr(i) - bankDate) Then
                tIdx = idxArr(i): idxArr(i) = idxArr(j): idxArr(j) = tIdx
                tAmt = amtArr(i): amtArr(i) = amtArr(j): amtArr(j) = tAmt
                tDt = dateArr(i): dateArr(i) = dateArr(j): dateArr(j) = tDt
            End If
        Next j
    Next i
    
    FindSubsetMatchFinalWithDatePriority = SearchSubsetK(idxArr, amtArr, cnt, targetAmt)
End Function

Function SearchSubsetK(ByRef idxArr() As Long, ByRef amtArr() As Double, ByVal n As Long, ByVal targetAmt As Double) As String
    Dim i As Long, j As Long, k As Long, l As Long, m As Long, p As Long
    SearchSubsetK = ""
    
    For i = 1 To n
        If Abs(amtArr(i) - targetAmt) < 0.01 Then SearchSubsetK = CStr(idxArr(i)) & ",": Exit Function
    Next i
    If n >= 2 Then
        For i = 1 To n - 1: For j = i + 1 To n
            If Abs(amtArr(i) + amtArr(j) - targetAmt) < 0.01 Then SearchSubsetK = CStr(idxArr(i)) & "," & CStr(idxArr(j)) & ",": Exit Function
        Next j: Next i
    End If
    If n >= 3 Then
        For i = 1 To n - 2: For j = i + 1 To n - 1: For k = j + 1 To n
            If Abs(amtArr(i) + amtArr(j) + amtArr(k) - targetAmt) < 0.01 Then SearchSubsetK = CStr(idxArr(i)) & "," & CStr(idxArr(j)) & "," & CStr(idxArr(k)) & ",": Exit Function
        Next k: Next j: Next i
    End If
    If n >= 4 Then
        For i = 1 To n - 3: For j = i + 1 To n - 2: For k = j + 1 To n - 1: For l = k + 1 To n
            If Abs(amtArr(i) + amtArr(j) + amtArr(k) + amtArr(l) - targetAmt) < 0.01 Then SearchSubsetK = CStr(idxArr(i)) & "," & CStr(idxArr(j)) & "," & CStr(idxArr(k)) & "," & CStr(idxArr(l)) & ",": Exit Function
        Next l: Next k: Next j: Next i
    End If
    If n >= 5 And n <= 16 Then
        For i = 1 To n - 4: For j = i + 1 To n - 3: For k = j + 1 To n - 2: For l = k + 1 To n - 1: For m = l + 1 To n
            If Abs(amtArr(i) + amtArr(j) + amtArr(k) + amtArr(l) + amtArr(m) - targetAmt) < 0.01 Then SearchSubsetK = CStr(idxArr(i)) & "," & CStr(idxArr(j)) & "," & CStr(idxArr(k)) & "," & CStr(idxArr(l)) & "," & CStr(idxArr(m)) & ",": Exit Function
        Next m: Next l: Next k: Next j: Next i
    End If
    If n >= 6 And n <= 14 Then
        For i = 1 To n - 5: For j = i + 1 To n - 4: For k = j + 1 To n - 3: For l = k + 1 To n - 2: For m = l + 1 To n - 1: For p = m + 1 To n
            If Abs(amtArr(i) + amtArr(j) + amtArr(k) + amtArr(l) + amtArr(m) + amtArr(p) - targetAmt) < 0.01 Then SearchSubsetK = CStr(idxArr(i)) & "," & CStr(idxArr(j)) & "," & CStr(idxArr(k)) & "," & CStr(idxArr(l)) & "," & CStr(idxArr(m)) & "," & CStr(idxArr(p)) & ",": Exit Function
        Next p: Next m: Next l: Next k: Next j: Next i
    End If
End Function

'====================================================
' OUTPUT BUILDERS
'====================================================
Sub AddMatchedOutputWithDateCheck(bankIdx As Long, bookIdx As Long, dateDiff As Long)
    Dim slot As Long: slot = NextOutputSlot()
    With outputRecs(slot)
        .sortDate = bankTrans(bankIdx).TransDate
        .SortOrder = bankTrans(bankIdx).RowNum + 0.9999
        .bankDate = FormatDateOutput(bankTrans(bankIdx).TransDate)
        .BankDesc = bankTrans(bankIdx).Description
        If bankTrans(bankIdx).DCType = "D" Then .BankDebit = bankTrans(bankIdx).Amount Else .BankCredit = bankTrans(bankIdx).Amount
        .BankRef = bankTrans(bankIdx).RefNo: .BankRowNum = bankTrans(bankIdx).RowNum: .HasBankData = True
        .bookDate = FormatDateOutput(bookTrans(bookIdx).TransDate)
        .BookBranch = bookTrans(bookIdx).BranchName
        .BookParticulars = bookTrans(bookIdx).Particulars
        .BookDebit = bookTrans(bookIdx).Debit: .BookCredit = bookTrans(bookIdx).Credit
        .BookVchNo = bookTrans(bookIdx).VchNo: .BookRowNum = bookTrans(bookIdx).OriginalRow: .HasBookData = True
        .dateDiff = dateDiff
        If dateDiff <= 1 Then .Status = "Matched": .statusCode = 1 Else .Status = "Matched - " & dateDiff & " Days Diff": .statusCode = 9
        .isTrail = False: .GroupID = bookTrans(bookIdx).GroupID
    End With
End Sub

Sub AddSplitEntryOutputWithDateCheck(bankIdx As Long, bookIdx As Long, dateDiff As Long)
    Dim slot As Long: slot = NextOutputSlot()
    With outputRecs(slot)
        .sortDate = bankTrans(bankIdx).TransDate
        .SortOrder = bankTrans(bankIdx).RowNum + (bookIdx / 100000#)
        .bookDate = FormatDateOutput(bookTrans(bookIdx).TransDate)
        .BookBranch = bookTrans(bookIdx).BranchName
        .BookParticulars = bookTrans(bookIdx).Particulars
        .BookDebit = bookTrans(bookIdx).Debit: .BookCredit = bookTrans(bookIdx).Credit
        .BookVchNo = bookTrans(bookIdx).VchNo: .BookRowNum = bookTrans(bookIdx).OriginalRow: .HasBookData = True
        .dateDiff = dateDiff
        If dateDiff <= 1 Then .Status = "Split Entry": .statusCode = 1 Else .Status = "Split - " & dateDiff & " Days Diff": .statusCode = 10
        .isTrail = False: .GroupID = bookTrans(bookIdx).GroupID
    End With
End Sub

Sub AddFinalMatchedOutput(bankIdx As Long, bookIdx As Long, dateDiff As Long)
    Dim slot As Long: slot = NextOutputSlot()
    With outputRecs(slot)
        .sortDate = bankTrans(bankIdx).TransDate
        .SortOrder = bankTrans(bankIdx).RowNum + 0.9999
        .bankDate = FormatDateOutput(bankTrans(bankIdx).TransDate)
        .BankDesc = bankTrans(bankIdx).Description
        If bankTrans(bankIdx).DCType = "D" Then .BankDebit = bankTrans(bankIdx).Amount Else .BankCredit = bankTrans(bankIdx).Amount
        .BankRef = bankTrans(bankIdx).RefNo: .BankRowNum = bankTrans(bankIdx).RowNum: .HasBankData = True
        .bookDate = FormatDateOutput(bookTrans(bookIdx).TransDate)
        .BookBranch = bookTrans(bookIdx).BranchName
        .BookParticulars = bookTrans(bookIdx).Particulars
        .BookDebit = bookTrans(bookIdx).Debit: .BookCredit = bookTrans(bookIdx).Credit
        .BookVchNo = bookTrans(bookIdx).VchNo: .BookRowNum = bookTrans(bookIdx).OriginalRow: .HasBookData = True
        .dateDiff = dateDiff
        If dateDiff = 0 Then .Status = "Matched (Final)" Else .Status = "Matched (Final) - " & dateDiff & " Days"
        .statusCode = 13: .isTrail = False: .GroupID = bookTrans(bookIdx).GroupID
    End With
End Sub

Sub AddFinalSplitOutput(bankIdx As Long, bookIdx As Long, dateDiff As Long)
    Dim slot As Long: slot = NextOutputSlot()
    With outputRecs(slot)
        .sortDate = bankTrans(bankIdx).TransDate
        .SortOrder = bankTrans(bankIdx).RowNum + (bookIdx / 100000#)
        .bookDate = FormatDateOutput(bookTrans(bookIdx).TransDate)
        .BookBranch = bookTrans(bookIdx).BranchName
        .BookParticulars = bookTrans(bookIdx).Particulars
        .BookDebit = bookTrans(bookIdx).Debit: .BookCredit = bookTrans(bookIdx).Credit
        .BookVchNo = bookTrans(bookIdx).VchNo: .BookRowNum = bookTrans(bookIdx).OriginalRow: .HasBookData = True
        .dateDiff = dateDiff
        If dateDiff = 0 Then .Status = "Split (Final)" Else .Status = "Split (Final) - " & dateDiff & " Days"
        .statusCode = 14: .isTrail = False: .GroupID = bookTrans(bookIdx).GroupID
    End With
End Sub

Sub AddTrailEntriesForParent(parentIdx As Long, sortDate As Date, baseSortOrder As Double)
    Dim k As Long, trailSeq As Double: trailSeq = 0
    Dim parentGroupID As Long: parentGroupID = bookTrans(parentIdx).GroupID
    If parentGroupID = 0 Then Exit Sub
    
    For k = 1 To bookCount
        If bookTrans(k).IsTrailEntry And bookTrans(k).GroupID = parentGroupID Then
            If bookTrans(k).ParentIndex = parentIdx Then
                bookTrans(k).IsMatched = True: bookTrans(k).MatchType = "Trail"
                trailSeq = trailSeq + 1
                Dim slot As Long: slot = NextOutputSlot()
                With outputRecs(slot)
                    .sortDate = sortDate
                    .SortOrder = baseSortOrder + (trailSeq / 100000000#)
                    .BookBranch = bookTrans(k).BranchName
                    .BookParticulars = bookTrans(k).Particulars
                    .BookDebit = bookTrans(k).Debit: .BookCredit = bookTrans(k).Credit
                    .BookVchNo = bookTrans(k).VchNo: .BookRowNum = bookTrans(k).OriginalRow: .HasBookData = True
                    .Status = "Trail": .statusCode = 4: .isTrail = True: .GroupID = parentGroupID
                End With
            End If
        End If
    Next k
End Sub

Sub AddUnmatchedBankEntries()
    Dim b As Long
    For b = 1 To bankCount
        If Not bankTrans(b).IsMatched Then
            Dim slot As Long: slot = NextOutputSlot()
            With outputRecs(slot)
                .sortDate = bankTrans(b).TransDate
                .SortOrder = bankTrans(b).RowNum
                .bankDate = FormatDateOutput(bankTrans(b).TransDate)
                .BankDesc = bankTrans(b).Description
                If bankTrans(b).DCType = "D" Then .BankDebit = bankTrans(b).Amount Else .BankCredit = bankTrans(b).Amount
                .BankRef = bankTrans(b).RefNo: .BankRowNum = bankTrans(b).RowNum: .HasBankData = True
                .Status = "Only in Bank": .statusCode = 2
            End With
        End If
    Next b
End Sub

Sub AddUnmatchedBooksEntries()
    Dim k As Long
    For k = 1 To bookCount
        If Not bookTrans(k).IsMatched Then
            Dim slot As Long: slot = NextOutputSlot()
            With outputRecs(slot)
                .sortDate = bookTrans(k).TransDate
                .SortOrder = bookTrans(k).SortKey * 1000000#
                If Not bookTrans(k).IsTrailEntry Then .bookDate = FormatDateOutput(bookTrans(k).TransDate)
                .BookBranch = bookTrans(k).BranchName
                .BookParticulars = bookTrans(k).Particulars
                .BookDebit = bookTrans(k).Debit: .BookCredit = bookTrans(k).Credit
                .BookVchNo = bookTrans(k).VchNo: .BookRowNum = bookTrans(k).OriginalRow: .HasBookData = True
                If bookTrans(k).IsTrailEntry Then
                    .Status = "Trail": .statusCode = 4: .isTrail = True
                ElseIf bookTrans(k).IsAsPerDetails Then
                    .Status = "As Per Details": .statusCode = 6: .isTrail = False
                Else
                    .Status = "Only in Books": .statusCode = 3: .isTrail = False
                End If
                .GroupID = bookTrans(k).GroupID
            End With
        End If
    Next k
End Sub

'====================================================
' QUICKSORT OUTPUT RECORDS BY DATE
'====================================================
Sub SortOutputRecords()
    If outputCount > 1 Then Call QuickSortOutput(1, outputCount)
End Sub

Sub QuickSortOutput(ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long
    Dim pivDate As Date, pivOrder As Double
    Dim tmp As OutputRecord
    
    i = lo: j = hi
    pivDate = outputRecs((lo + hi) \ 2).sortDate
    pivOrder = outputRecs((lo + hi) \ 2).SortOrder
    
    Do While i <= j
        Do While (outputRecs(i).sortDate < pivDate) Or (outputRecs(i).sortDate = pivDate And outputRecs(i).SortOrder < pivOrder)
            i = i + 1
        Loop
        Do While (outputRecs(j).sortDate > pivDate) Or (outputRecs(j).sortDate = pivDate And outputRecs(j).SortOrder > pivOrder)
            j = j - 1
        Loop
        If i <= j Then
            tmp = outputRecs(i): outputRecs(i) = outputRecs(j): outputRecs(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    
    If lo < j Then QuickSortOutput lo, j
    If i < hi Then QuickSortOutput i, hi
End Sub

'====================================================
' WRITE OUTPUT TO SHEET
'====================================================
Sub WriteOutputToSheet()
    If outputCount = 0 Then
        wsResult.Range("A4").Value = "No transactions found."
        Exit Sub
    End If
    
    Dim row As Long, i As Long, sNo As Long
    row = 4: sNo = 1
    
    For i = 1 To outputCount
        With wsResult
            If outputRecs(i).isTrail Or (Not outputRecs(i).HasBankData And outputRecs(i).HasBookData And _
               (outputRecs(i).statusCode = 1 Or outputRecs(i).statusCode = 5 Or outputRecs(i).statusCode = 10 Or outputRecs(i).statusCode = 14)) Then
                .Cells(row, 1).Value = ""
            Else
                .Cells(row, 1).Value = sNo: sNo = sNo + 1
            End If
            
            .Cells(row, 2).Value = outputRecs(i).bankDate
            .Cells(row, 3).Value = outputRecs(i).BankDesc
            If outputRecs(i).BankDebit > 0 Then .Cells(row, 4).Value = outputRecs(i).BankDebit
            If outputRecs(i).BankCredit > 0 Then .Cells(row, 5).Value = outputRecs(i).BankCredit
            If outputRecs(i).BankRef <> "" Then .Cells(row, 6).Value = "'" & outputRecs(i).BankRef
            
            .Cells(row, 7).Interior.Color = RGB(64, 64, 64)
            
            .Cells(row, 8).Value = outputRecs(i).bookDate
            .Cells(row, 9).Value = outputRecs(i).BookBranch
            .Cells(row, 10).Value = outputRecs(i).BookParticulars
            If outputRecs(i).BookDebit > 0 Then .Cells(row, 11).Value = outputRecs(i).BookDebit
            If outputRecs(i).BookCredit > 0 Then .Cells(row, 12).Value = outputRecs(i).BookCredit
            If outputRecs(i).BookVchNo <> "" Then .Cells(row, 13).Value = "'" & outputRecs(i).BookVchNo
            
            .Cells(row, 14).Value = outputRecs(i).Status
            
            If outputRecs(i).HasBankData And outputRecs(i).HasBookData And Not outputRecs(i).isTrail Then
                Dim bankNet As Double, bookNet As Double
                bankNet = outputRecs(i).BankCredit - outputRecs(i).BankDebit
                bookNet = outputRecs(i).BookDebit - outputRecs(i).BookCredit
                If Abs(bankNet - bookNet) > 0.01 Then .Cells(row, 15).Value = bankNet - bookNet
            End If
            
            Call ApplyRowColors(row, outputRecs(i).statusCode)
        End With
        row = row + 1
    Next i
End Sub

Sub ApplyRowColors(row As Long, statusCode As Integer)
    With wsResult
        Select Case statusCode
            Case 1
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(226, 239, 218)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(226, 239, 218)
                .Cells(row, 14).Interior.Color = RGB(198, 239, 206): .Cells(row, 14).Font.Color = RGB(0, 97, 0)
            Case 2
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(255, 220, 220)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(242, 242, 242)
                .Cells(row, 14).Interior.Color = RGB(255, 199, 206): .Cells(row, 14).Font.Color = RGB(156, 0, 6)
            Case 3
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(242, 242, 242)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(255, 249, 219)
                .Cells(row, 14).Interior.Color = RGB(255, 235, 156): .Cells(row, 14).Font.Color = RGB(156, 87, 0)
            Case 4
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(242, 242, 242)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(230, 230, 250)
                .Cells(row, 14).Interior.Color = RGB(200, 200, 230): .Cells(row, 14).Font.Color = RGB(75, 75, 150)
                .Cells(row, 10).Font.Italic = True
            Case 5
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(218, 238, 243)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(218, 238, 243)
                .Cells(row, 14).Interior.Color = RGB(155, 194, 230): .Cells(row, 14).Font.Color = RGB(0, 51, 102)
            Case 6
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(242, 242, 242)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(255, 230, 255)
                .Cells(row, 14).Interior.Color = RGB(230, 200, 230): .Cells(row, 14).Font.Color = RGB(128, 0, 128)
                .Cells(row, 10).Font.Bold = True
            Case 9
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(255, 235, 205)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(255, 235, 205)
                .Cells(row, 14).Interior.Color = RGB(255, 192, 0): .Cells(row, 14).Font.Color = RGB(156, 87, 0): .Cells(row, 14).Font.Bold = True
            Case 10
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(255, 245, 225)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(255, 235, 205)
                .Cells(row, 14).Interior.Color = RGB(255, 213, 128): .Cells(row, 14).Font.Color = RGB(156, 87, 0)
            Case 13
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(204, 255, 255)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(204, 255, 255)
                .Cells(row, 14).Interior.Color = RGB(0, 204, 204): .Cells(row, 14).Font.Color = RGB(0, 102, 102): .Cells(row, 14).Font.Bold = True
            Case 14
                .Range(.Cells(row, 1), .Cells(row, 6)).Interior.Color = RGB(224, 255, 255)
                .Range(.Cells(row, 8), .Cells(row, 13)).Interior.Color = RGB(204, 255, 255)
                .Cells(row, 14).Interior.Color = RGB(102, 255, 255): .Cells(row, 14).Font.Color = RGB(0, 102, 102)
        End Select
    End With
End Sub

Sub FormatResultSheet()
    With wsResult
        .Columns("A").ColumnWidth = 6
        .Columns("B").ColumnWidth = 12
        .Columns("C").ColumnWidth = 48
        .Columns("D").ColumnWidth = 14
        .Columns("E").ColumnWidth = 14
        .Columns("F").ColumnWidth = 22
        .Columns("G").ColumnWidth = 1.5
        .Columns("H").ColumnWidth = 12
        .Columns("I").ColumnWidth = 11
        .Columns("J").ColumnWidth = 42
        .Columns("K").ColumnWidth = 14
        .Columns("L").ColumnWidth = 14
        .Columns("M").ColumnWidth = 22
        .Columns("N").ColumnWidth = 34
        .Columns("O").ColumnWidth = 12
        
        .Columns("D:E").NumberFormat = "#,##0.00"
        .Columns("K:L").NumberFormat = "#,##0.00"
        .Columns("O").NumberFormat = "#,##0.00"
        
        Dim lastRow As Long: lastRow = .Cells(.Rows.Count, "N").End(xlUp).row
        If lastRow < 4 Then lastRow = 4
        
        .Range("A3:O" & lastRow).Borders.LineStyle = xlContinuous
        .Range("A3:O" & lastRow).Borders.Weight = xlThin
        
        .Columns("A").HorizontalAlignment = xlCenter
        .Columns("B").HorizontalAlignment = xlCenter
        .Columns("D:E").HorizontalAlignment = xlRight
        .Columns("H:I").HorizontalAlignment = xlCenter
        .Columns("K:L").HorizontalAlignment = xlRight
        .Columns("N").HorizontalAlignment = xlCenter
        .Columns("O").HorizontalAlignment = xlRight
        
        .Activate
        .Range("A4").Select
        ActiveWindow.FreezePanes = True
    End With
End Sub

'====================================================
' WRITE SUMMARY (FIXED: EXCLUDES TRAIL ROWS FROM BOOK TOTALS!)
'====================================================
Sub WriteSummary()
    Dim lastRow As Long
    lastRow = wsResult.Cells(wsResult.Rows.Count, "N").End(xlUp).row + 3
    
    Dim matchedCount As Long, bankOnlyCount As Long, booksOnlyCount As Long
    Dim upiMatchCount As Long, trailCount As Long, asPerDetailsUnmatchedCount As Long
    Dim dateMismatchCount As Long, splitCount As Long, finalMatchCount As Long
    Dim totalBankDebit As Double, totalBankCredit As Double
    Dim totalBookDebit As Double, totalBookCredit As Double
    
    Dim i As Long
    For i = 1 To outputCount
        Select Case outputRecs(i).statusCode
            Case 1: If outputRecs(i).HasBankData Then matchedCount = matchedCount + 1 Else splitCount = splitCount + 1
            Case 2: bankOnlyCount = bankOnlyCount + 1
            Case 3: booksOnlyCount = booksOnlyCount + 1
            Case 4: trailCount = trailCount + 1
            Case 5: If outputRecs(i).HasBankData Then upiMatchCount = upiMatchCount + 1 Else splitCount = splitCount + 1
            Case 6: asPerDetailsUnmatchedCount = asPerDetailsUnmatchedCount + 1
            Case 9: dateMismatchCount = dateMismatchCount + 1
            Case 10: splitCount = splitCount + 1
            Case 13: finalMatchCount = finalMatchCount + 1
            Case 14: splitCount = splitCount + 1
        End Select
        
        totalBankDebit = totalBankDebit + outputRecs(i).BankDebit
        totalBankCredit = totalBankCredit + outputRecs(i).BankCredit
        
        ' CRITICAL FIX: Only sum non-Trail book vouchers! Trail sub-lines are already included in their parent voucher!
        If Not outputRecs(i).isTrail Then
            totalBookDebit = totalBookDebit + outputRecs(i).BookDebit
            totalBookCredit = totalBookCredit + outputRecs(i).BookCredit
        End If
    Next i
    
    With wsResult
        .Cells(lastRow, 1).Value = "RECONCILIATION SUMMARY"
        .Range(.Cells(lastRow, 1), .Cells(lastRow, 8)).Merge
        .Cells(lastRow, 1).Font.Bold = True: .Cells(lastRow, 1).Font.Size = 14
        .Cells(lastRow, 1).Interior.Color = RGB(0, 51, 102): .Cells(lastRow, 1).Font.Color = RGB(255, 255, 255)
        
        lastRow = lastRow + 2
        .Cells(lastRow, 1).Value = "Matched (Exact/±1 Day):": .Cells(lastRow, 3).Value = matchedCount
        .Cells(lastRow + 1, 1).Value = "Matched - Date Mismatch (>1 Day):": .Cells(lastRow + 1, 3).Value = dateMismatchCount
        .Cells(lastRow + 2, 1).Value = "Matched (Final Pass):": .Cells(lastRow + 2, 3).Value = finalMatchCount
        .Cells(lastRow + 3, 1).Value = "Split Entries:": .Cells(lastRow + 3, 3).Value = splitCount
        .Cells(lastRow + 4, 1).Value = "UPI Settlement Matches:": .Cells(lastRow + 4, 3).Value = upiMatchCount
        .Cells(lastRow + 5, 1).Value = "Only in Bank:": .Cells(lastRow + 5, 3).Value = bankOnlyCount
        .Cells(lastRow + 6, 1).Value = "Only in Books:": .Cells(lastRow + 6, 3).Value = booksOnlyCount
        .Cells(lastRow + 7, 1).Value = "(As Per Details) Unmatched:": .Cells(lastRow + 7, 3).Value = asPerDetailsUnmatchedCount
        .Cells(lastRow + 8, 1).Value = "Trail Entries (Sub-lines):": .Cells(lastRow + 8, 3).Value = trailCount
        
        lastRow = lastRow + 10
        .Cells(lastRow, 1).Value = "TOTALS": .Cells(lastRow, 1).Font.Bold = True: .Cells(lastRow, 1).Font.Size = 12
        .Cells(lastRow + 1, 1).Value = "Bank - Total Debit:": .Cells(lastRow + 1, 4).Value = totalBankDebit: .Cells(lastRow + 1, 4).NumberFormat = "#,##0.00"
        .Cells(lastRow + 2, 1).Value = "Bank - Total Credit:": .Cells(lastRow + 2, 5).Value = totalBankCredit: .Cells(lastRow + 2, 5).NumberFormat = "#,##0.00"
        .Cells(lastRow + 3, 1).Value = "Bank Net (Cr - Dr):": .Cells(lastRow + 3, 5).Value = totalBankCredit - totalBankDebit: .Cells(lastRow + 3, 5).NumberFormat = "#,##0.00": .Cells(lastRow + 3, 5).Font.Bold = True
        
        .Cells(lastRow + 5, 1).Value = "Books - Total Debit:": .Cells(lastRow + 5, 11).Value = totalBookDebit: .Cells(lastRow + 5, 11).NumberFormat = "#,##0.00"
        .Cells(lastRow + 6, 1).Value = "Books - Total Credit:": .Cells(lastRow + 6, 12).Value = totalBookCredit: .Cells(lastRow + 6, 12).NumberFormat = "#,##0.00"
        .Cells(lastRow + 7, 1).Value = "Books Net (Dr - Cr):": .Cells(lastRow + 7, 11).Value = totalBookDebit - totalBookCredit: .Cells(lastRow + 7, 11).NumberFormat = "#,##0.00": .Cells(lastRow + 7, 11).Font.Bold = True
        
        lastRow = lastRow + 9
        .Cells(lastRow, 1).Value = "OVERALL PERIOD DIFFERENCE:": .Cells(lastRow, 1).Font.Bold = True: .Cells(lastRow, 1).Font.Size = 12
        Dim overallDiff As Double
        overallDiff = (totalBankCredit - totalBankDebit) - (totalBookDebit - totalBookCredit)
        .Cells(lastRow, 5).Value = overallDiff: .Cells(lastRow, 5).NumberFormat = "#,##0.00": .Cells(lastRow, 5).Font.Bold = True
    End With
End Sub

'====================================================
' HELPER FUNCTIONS
'====================================================
Function GetLastRow(ws As Worksheet, col As Long) As Long
    On Error Resume Next
    GetLastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).row
    If Err.Number <> 0 Then GetLastRow = 1
    On Error GoTo 0
End Function

Function ParseDate(dateValue As Variant) As Date
    On Error Resume Next
    If IsEmpty(dateValue) Or Trim(CStr(dateValue)) = "" Then ParseDate = DateSerial(1900, 1, 1): Exit Function
    If IsDate(dateValue) Then ParseDate = Int(CDate(dateValue)): Exit Function
    
    Dim dateStr As String: dateStr = Trim(CStr(dateValue))
    If InStr(dateStr, " ") > 0 Then dateStr = Left(dateStr, InStr(dateStr, " ") - 1)
    
    Dim parts() As String
    If InStr(dateStr, "/") > 0 Then
        parts = Split(dateStr, "/")
        If UBound(parts) >= 2 Then
            Dim yr As Integer: yr = CInt(parts(2))
            If yr < 100 Then yr = yr + 2000
            ParseDate = DateSerial(yr, CInt(parts(1)), CInt(parts(0))): Exit Function
        End If
    End If
    If IsDate(dateStr) Then ParseDate = Int(CDate(dateStr)) Else ParseDate = DateSerial(1900, 1, 1)
    On Error GoTo 0
End Function

Function ParseAmount(amtValue As Variant) As Double
    On Error Resume Next
    If IsEmpty(amtValue) Then ParseAmount = 0: Exit Function
    If IsNumeric(amtValue) Then ParseAmount = CDbl(amtValue): Exit Function
    Dim amtStr As String: amtStr = Replace(Replace(Trim(CStr(amtValue)), ",", ""), " ", "")
    If IsNumeric(amtStr) Then ParseAmount = CDbl(amtStr) Else ParseAmount = 0
    On Error GoTo 0
End Function

Function FormatDateOutput(dt As Date) As String
    If dt <= DateSerial(1900, 1, 2) Then FormatDateOutput = "" Else FormatDateOutput = Format(dt, "DD-MMM-YYYY")
End Function

Function GetBookAmount(bookIdx As Long, bankDCType As String) As Double
    If bankDCType = "C" Then GetBookAmount = bookTrans(bookIdx).Debit Else GetBookAmount = bookTrans(bookIdx).Credit
End Function

Function IsUPISettlementEntry(desc As String) As Boolean
    Dim descLower As String: descLower = LCase(desc)
    IsUPISettlementEntry = (InStr(descLower, "upi settlement") > 0 Or InStr(descLower, "upi sett") > 0 Or _
                           InStr(descLower, "upi_settlement") > 0 Or InStr(descLower, "upisettlement") > 0)
End Function

'====================================================
' PASS 5B: NETTED JOURNAL / PARTY OFFSET MATCHING
' Matches Book (Receipts Dr - Journal/Deductions Cr) == Bank Signed
'====================================================
Sub MatchNettedJournalSettlements()
    Dim b As Long, k As Long, dayTol As Long
    For dayTol = 0 To 2
        For b = 1 To bankCount
            If Not bankTrans(b).IsMatched And Not bankTrans(b).IsUPISettlement Then
                Dim bankSigned As Double
                If bankTrans(b).DCType = "C" Then bankSigned = bankTrans(b).Amount Else bankSigned = -bankTrans(b).Amount
                Dim bankDate As Date: bankDate = Int(bankTrans(b).TransDate)
                
                Dim candIndices As String: candIndices = ""
                Dim candNet As Double: candNet = 0
                Dim hasDr As Boolean: hasDr = False
                Dim hasCr As Boolean: hasCr = False
                
                For k = 1 To bookCount
                    If Not bookTrans(k).IsMatched And Not bookTrans(k).IsTrailEntry Then
                        If Abs(Int(bookTrans(k).TransDate) - bankDate) <= dayTol Then
                            If BookMatchesBankParty(bankTrans(b).Description, bookTrans(k).Particulars) Then
                                candIndices = candIndices & k & ","
                                candNet = candNet + (bookTrans(k).Debit - bookTrans(k).Credit)
                                If bookTrans(k).Debit > 0 Then hasDr = True
                                If bookTrans(k).Credit > 0 Then hasCr = True
                            End If
                        End If
                    End If
                Next k
                
                If hasDr And hasCr And candIndices <> "" Then
                    Dim matchedIndices As String: matchedIndices = ""
                    If Abs(candNet - bankSigned) < 0.01 Then
                        matchedIndices = candIndices
                    Else
                        Dim idxArr() As Long, cnt As Long, i As Long
                        cnt = ParseIndexList(candIndices, idxArr)
                        If cnt >= 2 And cnt <= 15 Then
                            Dim amtArr() As Double
                            ReDim amtArr(1 To cnt)
                            For i = 1 To cnt: amtArr(i) = bookTrans(idxArr(i)).Debit - bookTrans(idxArr(i)).Credit: Next i
                            matchedIndices = SearchSubsetK(idxArr, amtArr, cnt, bankSigned)
                        End If
                    End If
                    
                    If matchedIndices <> "" Then
                        bankTrans(b).IsMatched = True: bankTrans(b).MatchType = "Netted"
                        Dim validIndices() As Long, validCount As Long
                        validCount = ParseIndexList(matchedIndices, validIndices)
                        Dim idx As Long, partCounter As Double: partCounter = 0
                        For idx = 1 To validCount
                            bookTrans(validIndices(idx)).IsMatched = True
                            bookTrans(validIndices(idx)).MatchType = "Netted"
                        Next idx
                        For idx = 1 To validCount - 1
                            k = validIndices(idx)
                            partCounter = partCounter + 1
                            Call AddFinalSplitOutput(b, k, dayTol)
                        Next idx
                        k = validIndices(validCount)
                        Call AddFinalMatchedOutput(b, k, dayTol)
                    End If
                End If
            End If
        Next b
    Next dayTol
End Sub

Function BookMatchesBankParty(ByVal bankDesc As String, ByVal bookPart As String) As Boolean
    Dim d As String: d = Replace(LCase(bankDesc), ".", "")
    Dim p As String: p = Replace(LCase(bookPart), ".", "")
    
    ' Daimler / D.I.C.V. alias
    If InStr(d, "daimler") > 0 And (InStr(p, "dicv") > 0 Or InStr(p, "daimler") > 0) Then
        BookMatchesBankParty = True: Exit Function
    End If
    
    ' General 5+ char keyword overlap (skipping generic words)
    Dim cleanD As String, i As Long, ch As String
    For i = 1 To Len(d)
        ch = Mid(d, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then cleanD = cleanD & ch Else cleanD = cleanD & " "
    Next i
    Dim words() As String: words = Split(cleanD, " ")
    For i = 0 To UBound(words)
        Dim w As String: w = Trim(words(i))
        If Len(w) >= 5 Then
            If w <> "private" And w <> "limited" And w <> "trucking" And w <> "drive" And w <> "phonepe" And w <> "payment" And w <> "mumbai" And w <> "netbank" Then
                If InStr(p, w) > 0 Then
                    BookMatchesBankParty = True: Exit Function
                End If
            End If
        End If
    Next i
    BookMatchesBankParty = False
End Function

