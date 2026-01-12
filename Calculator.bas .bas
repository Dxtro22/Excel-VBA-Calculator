Attribute VB_Name = "Module1"
Option Explicit

Sub CalculateAllVintages()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    On Error GoTo ErrorHandler

    Dim wsHist As Worksheet
    Dim wsMap As Worksheet
    Dim wsRef As Worksheet
    
    ' Check if worksheets exist
    On Error Resume Next
    Set wsHist = ThisWorkbook.Sheets("Sheet1")
    Set wsMap = ThisWorkbook.Sheets("PostingCodes")
    Set wsRef = ThisWorkbook.Sheets("ReferenceDate")
    On Error GoTo 0
    
    If wsHist Is Nothing Then
        MsgBox "Sheet 'Sheet1' not found!", vbCritical
        Exit Sub
    End If
    
    If wsMap Is Nothing Then
        MsgBox "Sheet 'PostingCodes' not found!", vbCritical
        Exit Sub
    End If
    
    If wsRef Is Nothing Then
        MsgBox "Sheet 'ReferenceDate' not found!", vbCritical
        Exit Sub
    End If

    Dim mapArray() As Variant
    Dim lastRowHist As Long, i As Long, colIndex As Long, j As Long
    Dim postingName As String, dateStr As String
    Dim postDate As Date, refDate As Date
    Dim currentCumLoc As String, currentSector As String
    Dim runStartDateLoc As Date, runStartDateSec As Date
    Dim foundLastLoc As Boolean, foundLastSec As Boolean
    Dim key As String

    Const SECTOR_THRESHOLD As Long = 1075
    
    Dim refDateStr As String
    refDateStr = Trim(CStr(wsRef.Range("B1").Value))
    
    If refDateStr <> "" Then
        If InStr(refDateStr, ".") > 0 Then
            refDate = ConvertDate(refDateStr)
        ElseIf IsDate(refDateStr) Then
            refDate = CDate(refDateStr)
        Else
            MsgBox "Invalid reference date format. Using default date (31/05/2026).", vbExclamation
            refDate = DateSerial(2026, 5, 31)
        End If
    Else
        MsgBox "Reference date is empty. Using default date (31/05/2026).", vbExclamation
        refDate = DateSerial(2026, 5, 31)
    End If

    Dim lastRowMap As Long
    lastRowMap = wsMap.Cells(wsMap.Rows.Count, "A").End(xlUp).Row
    If lastRowMap < 2 Then
        MsgBox "PostingCodes sheet looks empty.", vbExclamation
        GoTo Cleanup
    End If
    mapArray = wsMap.Range("A2:G" & lastRowMap).Value

    ' Headers
    wsHist.Cells(1, 22).Value = "Location Vintage"
    wsHist.Cells(1, 23).Value = "Sector Vintage"
    wsHist.Cells(1, 24).Value = "Simple Cumulative Vintage"
    wsHist.Cells(1, 25).Value = "Cluster Cumulative Vintage"
    wsHist.Cells(1, 26).Value = "Other Sector Count"
    wsHist.Cells(1, 27).Value = "NE Count"
    wsHist.Cells(1, 28).Value = "Total Sector Count"

    ' Set number format to General
    wsHist.Columns(22).NumberFormat = "General"
    wsHist.Columns(23).NumberFormat = "General"
    wsHist.Columns(24).NumberFormat = "General"
    wsHist.Columns(25).NumberFormat = "General"
    wsHist.Columns(26).NumberFormat = "General"
    wsHist.Columns(27).NumberFormat = "General"
    wsHist.Columns(28).NumberFormat = "General"

    lastRowHist = wsHist.Cells(wsHist.Rows.Count, "A").End(xlUp).Row
    
    For i = 2 To lastRowHist
        foundLastLoc = False
        foundLastSec = False
        currentCumLoc = ""
        currentSector = ""
        runStartDateLoc = #1/1/1900#
        runStartDateSec = #1/1/1900#

        Dim lastPostingCol As Long
        lastPostingCol = 0
        
        For colIndex = 100 To 2 Step -2
            If wsHist.Cells(i, colIndex).Value <> "" Then
                lastPostingCol = colIndex
                Exit For
            End If
        Next colIndex
        
        If lastPostingCol = 0 Then GoTo NextRow

        ' ---------------- LOCATION VINTAGE ----------------
        For colIndex = lastPostingCol To 2 Step -2
            postingName = Trim(CStr(wsHist.Cells(i, colIndex).Value))
            dateStr = Trim(CStr(wsHist.Cells(i, colIndex + 1).Value))

            If postingName <> "" And dateStr <> "" And dateStr <> "00.00.0000" Then
                If IsValidDate(dateStr) Then
                    postDate = ConvertDate(dateStr)

                    key = UCase(postingName)
                    Dim locHere As String
                    locHere = "UNKNOWN"

                    For j = LBound(mapArray, 1) To UBound(mapArray, 1)
                        If UCase(Trim(CStr(mapArray(j, 1)))) = key Then
                            locHere = UCase(Trim(CStr(mapArray(j, 4))))
                            Exit For
                        End If
                    Next j

                    If Not foundLastLoc Then
                        foundLastLoc = True
                        currentCumLoc = locHere
                        runStartDateLoc = postDate
                    Else
                        If locHere = currentCumLoc Then
                            runStartDateLoc = postDate
                        Else
                            Exit For
                        End If
                    End If
                End If
            End If
        Next colIndex

        ' ---------------- SECTOR VINTAGE ----------------
        For colIndex = lastPostingCol To 2 Step -2
            postingName = Trim(CStr(wsHist.Cells(i, colIndex).Value))
            dateStr = Trim(CStr(wsHist.Cells(i, colIndex + 1).Value))

            If postingName <> "" And dateStr <> "" And dateStr <> "00.00.0000" Then
                If IsValidDate(dateStr) Then
                    postDate = ConvertDate(dateStr)

                    key = UCase(postingName)
                    Dim sectorHere As String
                    sectorHere = "UNKNOWN"

                    For j = LBound(mapArray, 1) To UBound(mapArray, 1)
                        If UCase(Trim(CStr(mapArray(j, 1)))) = key Then
                            sectorHere = UCase(Trim(CStr(mapArray(j, 3))))
                            Exit For
                        End If
                    Next j
                    
                    ' Apply Hazira special case for sector vintage calculation
                    If InStr(1, postingName, "HAZ", vbTextCompare) > 0 Then
                        If postDate < DateSerial(2013, 3, 26) Then
                            sectorHere = "MS"
                        Else
                            sectorHere = "WS"
                        End If
                    End If

                    If Not foundLastSec Then
                        foundLastSec = True
                        currentSector = sectorHere
                        runStartDateSec = postDate
                    Else
                        If sectorHere = currentSector Then
                            runStartDateSec = postDate
                        Else
                            Exit For
                        End If
                    End If
                End If
            End If
        Next colIndex

        ' ---------------- CUMULATIVE CALCULATIONS ----------------
        Dim lastCumLoc As String, lastSimpleLoc As String
        Dim postings() As Variant
        Dim numPostings As Integer
        Dim startDate As Date, endDate As Date
        Dim periodDays As Long
        Dim cumTotalDays As Long, simpleCumTotalDays As Long

        lastCumLoc = ""
        lastSimpleLoc = ""
        For colIndex = lastPostingCol To 2 Step -2
            postingName = Trim(CStr(wsHist.Cells(i, colIndex).Value))
            dateStr = Trim(CStr(wsHist.Cells(i, colIndex + 1).Value))

            If postingName <> "" And dateStr <> "" And dateStr <> "00.00.0000" Then
                If IsValidDate(dateStr) Then
                    key = UCase(postingName)
                    For j = LBound(mapArray, 1) To UBound(mapArray, 1)
                        If UCase(Trim(CStr(mapArray(j, 1)))) = key Then
                            lastCumLoc = UCase(Trim(CStr(mapArray(j, 5))))
                            lastSimpleLoc = UCase(Trim(CStr(mapArray(j, 4))))
                            Exit For
                        End If
                    Next j
                    Exit For
                End If
            End If
        Next colIndex

        cumTotalDays = 0
        simpleCumTotalDays = 0

        If lastCumLoc <> "" Then
            Dim maxPostings As Integer
            maxPostings = (lastPostingCol - 2) / 2 + 1
            ReDim postings(1 To maxPostings, 1 To 5)
            numPostings = 0

            For colIndex = 2 To lastPostingCol Step 2
                postingName = Trim(CStr(wsHist.Cells(i, colIndex).Value))
                dateStr = Trim(CStr(wsHist.Cells(i, colIndex + 1).Value))

                If postingName <> "" And dateStr <> "" And dateStr <> "00.00.0000" Then
                    If IsValidDate(dateStr) Then
                        numPostings = numPostings + 1
                        If numPostings > UBound(postings, 1) Then
                            ReDim Preserve postings(1 To numPostings, 1 To 5)
                        End If
                        
                        postings(numPostings, 1) = postingName
                        postings(numPostings, 2) = ConvertDate(dateStr)

                        key = UCase(postingName)
                        postings(numPostings, 3) = "UNKNOWN"
                        postings(numPostings, 4) = "UNKNOWN"
                        postings(numPostings, 5) = "UNKNOWN"
                        For j = LBound(mapArray, 1) To UBound(mapArray, 1)
                            If UCase(Trim(CStr(mapArray(j, 1)))) = key Then
                                postings(numPostings, 3) = UCase(Trim(CStr(mapArray(j, 5))))
                                postings(numPostings, 4) = UCase(Trim(CStr(mapArray(j, 3))))
                                postings(numPostings, 5) = UCase(Trim(CStr(mapArray(j, 4))))
                                Exit For
                            End If
                        Next j

                        ' Apply Hazira special case for cumulative calculations
                        If InStr(1, postings(numPostings, 1), "HAZ", vbTextCompare) > 0 Then
                            If postings(numPostings, 2) < DateSerial(2013, 3, 26) Then
                                postings(numPostings, 4) = "MS"
                            Else
                                postings(numPostings, 4) = "WS"
                            End If
                        End If
                    End If
                End If
            Next colIndex

            If numPostings > 0 Then
                ' Cluster Cumulative Days (cum_location groups)
                For j = 1 To numPostings
                    If postings(j, 3) = lastCumLoc Then
                        startDate = postings(j, 2)
                        If j < numPostings Then
                            endDate = postings(j + 1, 2)
                        Else
                            endDate = refDate
                        End If
                        If endDate > startDate Then
                            periodDays = DateDiff("d", startDate, endDate)
                            cumTotalDays = cumTotalDays + periodDays
                        End If
                    End If
                Next j

                ' Simple Cumulative Days (location groups)
                For j = 1 To numPostings
                    If postings(j, 5) = lastSimpleLoc Then
                        startDate = postings(j, 2)
                        If j < numPostings Then
                            endDate = postings(j + 1, 2)
                        Else
                            endDate = refDate
                        End If
                        If endDate > startDate Then
                            periodDays = DateDiff("d", startDate, endDate)
                            simpleCumTotalDays = simpleCumTotalDays + periodDays
                        End If
                    End If
                Next j

                ' Sector Count Calculation (excluding NE sector)
                Dim sectorCount As Long
                sectorCount = 0
                Dim dictCompleted As Collection
                Set dictCompleted = New Collection

                Dim r As Long, s As Long
                r = 1
                Do While r <= numPostings
                    Dim thisSector As String
                    thisSector = postings(r, 4)
                    
                    ' Skip NE sector entirely
                    If thisSector = "NE" Then
                        ' Find the end of this NE run
                        s = r
                        Do While s <= numPostings And postings(s, 4) = "NE"
                            s = s + 1
                        Loop
                        r = s ' Move to the next non-NE sector
                    Else
                        Dim runDays As Long
                        runDays = 0
                        s = r
                        Do While s <= numPostings And postings(s, 4) = thisSector
                            If s < numPostings Then
                                endDate = postings(s + 1, 2)
                            Else
                                endDate = refDate
                            End If
                            startDate = postings(s, 2)
                            If endDate > startDate Then
                                runDays = runDays + DateDiff("d", startDate, endDate)
                            End If
                            s = s + 1
                        Loop

                        Dim isLatestRun As Boolean
                        isLatestRun = (s > numPostings)

                        If Not CollExists(dictCompleted, thisSector) Then
                            If isLatestRun Then
                                sectorCount = sectorCount + 1
                            Else
                                If runDays >= SECTOR_THRESHOLD Then
                                    sectorCount = sectorCount + 1
                                    On Error Resume Next
                                    dictCompleted.Add True, thisSector
                                    On Error GoTo 0
                                End If
                            End If
                        End If
                        r = s
                    End If
                Loop

                ' NE Sector Count Calculation
                Dim neCount As Long
                neCount = CalculateNECount(postings, numPostings, refDate)
                
                ' Special cases for specific CPF numbers
                Dim cpf As String
                cpf = Trim(CStr(wsHist.Cells(i, 1).Value))
                If cpf = "75593" Or cpf = "75594" Or cpf = "82256" Or cpf = "82257" Or cpf = "82258" Or cpf = "95710" Then
                    neCount = neCount + 1
                End If

                ' Calculate Total Sector Count
                Dim totalSectorCount As Long
                totalSectorCount = sectorCount + Application.WorksheetFunction.Min(neCount, 2)

                ' Write results in the correct order
                If foundLastLoc Then
                    wsHist.Cells(i, 22).Value = DateDiff("d", runStartDateLoc, refDate) ' Location Vintage
                Else
                    wsHist.Cells(i, 22).Value = ""
                End If
                
                If foundLastSec Then
                    wsHist.Cells(i, 23).Value = DateDiff("d", runStartDateSec, refDate) ' Sector Vintage
                Else
                    wsHist.Cells(i, 23).Value = ""
                End If
                
                wsHist.Cells(i, 24).Value = simpleCumTotalDays ' Simple Cumulative Days
                wsHist.Cells(i, 25).Value = cumTotalDays ' Cluster Cumulative Days
                wsHist.Cells(i, 26).Value = sectorCount ' Other Sector Count
                wsHist.Cells(i, 27).Value = neCount ' NE Count
                wsHist.Cells(i, 28).Value = totalSectorCount ' Total Sector Count
            Else
                wsHist.Cells(i, 22).Value = "" ' Location Vintage
                wsHist.Cells(i, 23).Value = "" ' Sector Vintage
                wsHist.Cells(i, 24).Value = 0 ' Simple Cumulative Days
                wsHist.Cells(i, 25).Value = 0 ' Cluster Cumulative Days
                wsHist.Cells(i, 26).Value = 0 ' Other Sector Count
                wsHist.Cells(i, 27).Value = 0 ' NE Count
                wsHist.Cells(i, 28).Value = 0 ' Total Sector Count
            End If
        Else
            wsHist.Cells(i, 22).Value = "" ' Location Vintage
            wsHist.Cells(i, 23).Value = "" ' Sector Vintage
            wsHist.Cells(i, 24).Value = 0 ' Simple Cumulative Days
            wsHist.Cells(i, 25).Value = 0 ' Cluster Cumulative Days
            wsHist.Cells(i, 26).Value = 0 ' Other Sector Count
            wsHist.Cells(i, 27).Value = 0 ' NE Count
            wsHist.Cells(i, 28).Value = 0 ' Total Sector Count
        End If

NextRow:
    Next i

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "All vintage calculations completed! Reference date used: " & Format(refDate, "dd/mm/yyyy"), vbInformation
    Exit Sub

ErrorHandler:
    MsgBox "Error " & Err.Number & ": " & Err.Description & vbCrLf & _
           "Occurred at row " & i & ", column " & colIndex & vbCrLf & _
           "Posting: " & postingName & ", Date: " & dateStr, vbCritical
    Resume Cleanup
End Sub

Function CalculateNECount(postings() As Variant, numPostings As Integer, refDate As Date) As Long
    Dim neCount As Long
    neCount = 0
    
    ' Key dates from Python code
    Dim neDate As Date: neDate = #8/21/2008#
    Dim hardDutyCircularDate As Date: hardDutyCircularDate = #11/8/2024#
    Dim ne_insurgency_start As Date: ne_insurgency_start = #1/1/1991#
    Dim ne_insurgency_end As Date: ne_insurgency_end = #5/31/1992#
    Dim special_date_start As Date: special_date_start = #5/1/2024#
    Dim special_date_end As Date: special_date_end = #12/31/2024#
    Dim special_fromtime_end As Date: special_fromtime_end = #7/31/2021#
    
    ' First, group consecutive NE postings to calculate total duration in NE
    Dim neStints As Collection
    Set neStints = New Collection
    
    Dim i As Long
    Dim currentNEStart As Date
    Dim currentNEEnd As Date
    Dim inNEStint As Boolean
    inNEStint = False
    
    For i = 1 To numPostings
        If postings(i, 4) = "NE" Then
            If Not inNEStint Then
                ' Start of a new NE stint
                currentNEStart = postings(i, 2)
                inNEStint = True
            End If
            ' Update the end date for the current stint
            If i < numPostings Then
                currentNEEnd = postings(i + 1, 2)
            Else
                currentNEEnd = refDate
            End If
        Else
            If inNEStint Then
                ' End of NE stint, add to collection
                neStints.Add Array(currentNEStart, currentNEEnd)
                inNEStint = False
            End If
        End If
    Next i
    
    ' Add the last stint if we're still in one
    If inNEStint Then
        neStints.Add Array(currentNEStart, currentNEEnd)
    End If
    
    ' Now calculate NE count based on the Python logic
    Dim ne_double_flag As Boolean
    ne_double_flag = False
    
    For i = 1 To neStints.Count
        Dim stintStart As Date
        Dim stintEnd As Date
        stintStart = neStints(i)(0)
        stintEnd = neStints(i)(1)
        
        Dim duration As Long
        duration = DateDiff("d", stintStart, stintEnd)
        
        ' Check if this is the last stint in the career
        Dim isLastStint As Boolean
        isLastStint = (i = neStints.Count And stintEnd = refDate)
        
        If stintEnd >= neDate Then
            If stintEnd <= hardDutyCircularDate Then
                If duration >= 2130 Then
                    If ne_double_flag Then
                        neCount = neCount + 1
                    Else
                        neCount = neCount + 2
                        ne_double_flag = True
                    End If
                ElseIf duration >= 1035 Then
                    neCount = neCount + 1
                Else
                    ' Special case: Joined NE before Jul 2021 and left after May 2024 with less than 1035 days
                    If stintEnd >= special_date_start And stintStart <= special_fromtime_end And stintEnd <= special_date_end Then
                        neCount = neCount + 1
                    End If
                End If
            ElseIf stintStart < hardDutyCircularDate And stintEnd >= hardDutyCircularDate Then
                ' Stint spans the hard duty circular date
                Dim daysToHardDuty As Long
                daysToHardDuty = DateDiff("d", stintStart, hardDutyCircularDate)
                
                If daysToHardDuty >= 2130 Or duration >= (365 * 6 - 20) Then
                    If ne_double_flag Then
                        neCount = neCount + 1
                    Else
                        neCount = neCount + 2
                        ne_double_flag = True
                    End If
                ElseIf daysToHardDuty >= 1035 Or duration >= (365 * 3 - 20) Or isLastStint Then
                    neCount = neCount + 1
                End If
            ElseIf stintStart >= hardDutyCircularDate Then
                If duration >= (365 * 6 - 20) Then
                    If ne_double_flag Then
                        neCount = neCount + 1
                    Else
                        neCount = neCount + 2
                        ne_double_flag = True
                    End If
                ElseIf duration >= (365 * 3 - 20) Or isLastStint Then
                    neCount = neCount + 1
                End If
            End If
        ElseIf stintEnd >= ne_insurgency_start And stintEnd <= ne_insurgency_end Then
            If duration >= 365 * 2 Then
                neCount = neCount + 1
            End If
        Else
            If duration >= 1035 Then
                neCount = neCount + 1
            End If
        End If
    Next i
    
    CalculateNECount = neCount
End Function

Function ConvertDate(dateStr As String) As Date
    Dim parts() As String
    parts = Split(dateStr, ".")
    ConvertDate = DateSerial(CInt(parts(2)), CInt(parts(1)), CInt(parts(0)))
End Function

Function IsValidDate(dateStr As String) As Boolean
    Dim parts() As String
    parts = Split(dateStr, ".")
    If UBound(parts) <> 2 Then
        IsValidDate = False
        Exit Function
    End If

    Dim dayPart As Integer, monthPart As Integer, yearPart As Integer
    On Error Resume Next
    dayPart = CInt(parts(0))
    monthPart = CInt(parts(1))
    yearPart = CInt(parts(2))
    If Err.Number <> 0 Then
        IsValidDate = False
        Err.Clear
        Exit Function
    End If
    On Error GoTo 0

    If dayPart < 1 Or dayPart > 31 Then IsValidDate = False: Exit Function
    If monthPart < 1 Or monthPart > 12 Then IsValidDate = False: Exit Function
    If yearPart < 1900 Or yearPart > 2100 Then IsValidDate = False: Exit Function

    If IsDate(DateSerial(yearPart, monthPart, dayPart)) Then
        IsValidDate = True
    Else
        IsValidDate = False
    End If
End Function

Function CollExists(col As Collection, key As String) As Boolean
    On Error Resume Next
    Dim tmp As Variant
    tmp = col(key)
    CollExists = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0
End Function

