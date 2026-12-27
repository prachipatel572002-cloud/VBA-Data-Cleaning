Attribute VB_Name = "Module1"

Sub FillNullValuesAllColumns()

    Dim ws As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim c As Long, r As Long
    Dim cell As Range
    Dim dataType As String
    Dim sampleValue As Variant
    Dim filledCount As Long

    Set ws = ActiveSheet

    'Find last used row and column
    Dim lastCell As Range

    Set lastCell = ws.Cells.Find("*", LookIn:=xlFormulas, _
        SearchOrder:=xlByRows, SearchDirection:=xlPrevious)

    If lastCell Is Nothing Then Exit Sub
    lastRow = lastCell.Row

    Set lastCell = ws.Cells.Find("*", LookIn:=xlFormulas, _
        SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)

    lastCol = lastCell.Column

    'Check each column
    For c = 1 To lastCol

        dataType = ""

        'Identify column type using first nonblank value
        For r = 2 To lastRow

            sampleValue = ws.Cells(r, c).Value

            If Not IsError(sampleValue) Then
                If Len(Trim(CStr(sampleValue))) > 0 Then

                    If IsDate(sampleValue) And _
                       (VarType(sampleValue) = vbDate Or _
                       (IsNumeric(sampleValue) And _
                       ws.Cells(r, c).NumberFormat Like "*d*")) Then

                        dataType = "Date"

                    ElseIf IsNumeric(sampleValue) Then
                        dataType = "Number"

                    Else
                        dataType = "Text"

                    End If

                    Exit For
                End If
            End If

        Next r

        'Fill missing cells
        For r = 2 To lastRow

            Set cell = ws.Cells(r, c)

            If Not IsError(cell.Value) Then

                If Len(Trim(CStr(cell.Value))) = 0 Then

                    Select Case dataType

                        Case "Text"
                            cell.Value = "Not Available"

                        Case "Number"
                            cell.Value = 0

                        Case "Date"
                            cell.Value = DateSerial(1900, 1, 1)
                            cell.NumberFormat = "dd-mm-yyyy"

                    End Select

                    filledCount = filledCount + 1

                End If

            End If

        Next r

    Next c

    MsgBox filledCount & " missing values filled!", vbInformation

End Sub



Sub DeleteBlankRows()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long

    Set ws = ActiveSheet

    'Check whether sheet contains data
    If ws.Cells.Find("*") Is Nothing Then Exit Sub

    'Find last used row and column
    lastRow = ws.Cells.Find("*", _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious).Row

    lastCol = ws.Cells.Find("*", _
        SearchOrder:=xlByColumns, _
        SearchDirection:=xlPrevious).Column

    'Delete completely blank rows
    For r = lastRow To 2 Step -1

        If Application.WorksheetFunction.CountA( _
            ws.Range(ws.Cells(r, 1), _
                     ws.Cells(r, lastCol))) = 0 Then

            ws.Rows(r).Delete

        End If

    Next r

    MsgBox "Blank rows deleted successfully!"

End Sub

Sub ProperCaseAndTrim_ExceptEmail()

    Dim ws As Worksheet
    Dim cell As Range
    Dim headerCell As Range
    Dim emailCol As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim col As Long

    Set ws = ActiveSheet

    ' Find Email column
    emailCol = 0
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column

    For Each headerCell In ws.Range(ws.Cells(1, 1), ws.Cells(1, lastCol))
        If LCase(Trim(headerCell.Value)) = "email" Then
            emailCol = headerCell.Column
            Exit For
        End If
    Next headerCell

    ' Find last used row
    lastRow = ws.Cells.Find("*", SearchOrder:=xlByRows, _
                SearchDirection:=xlPrevious).Row

    ' Apply Proper Case and Trim
    For col = 1 To lastCol

        ' Skip Email column
        If col <> emailCol Then

            For Each cell In ws.Range(ws.Cells(2, col), _
                                      ws.Cells(lastRow, col))

                If Not IsError(cell.Value) Then

                    If VarType(cell.Value) = vbString Then

                        cell.Value = Application.WorksheetFunction.Proper( _
                                     Application.WorksheetFunction.Trim( _
                                     Replace(cell.Value, Chr(160), " ")))

                    End If

                End If

            Next cell

        End If

    Next col

    MsgBox "Text cleaning completed. Email column skipped!", vbInformation

End Sub

Sub ConvertTextToNumbers()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim col As Long
    Dim r As Long
    Dim cell As Range
    Dim txt As String
    Dim hasTextNumber As Boolean
    Dim hasOtherText As Boolean

    Set ws = ActiveSheet

    'Check whether sheet contains data
    If ws.Cells.Find("*") Is Nothing Then Exit Sub

    'Find last used row and column
    lastRow = ws.Cells.Find("*", _
        SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious).Row

    lastCol = ws.Cells.Find("*", _
        SearchOrder:=xlByColumns, _
        SearchDirection:=xlPrevious).Column

    'Check each column
    For col = 1 To lastCol

        hasTextNumber = False
        hasOtherText = False

        'Identify numeric text columns
        For r = 2 To lastRow

            Set cell = ws.Cells(r, col)

            If Not IsError(cell.Value) Then

                If VarType(cell.Value) = vbString Then

                    txt = Trim(CStr(cell.Value))

                    If txt <> "" And LCase(txt) <> "null" Then

                        If IsNumeric(Replace(txt, ",", "")) Then
                            hasTextNumber = True
                        Else
                            hasOtherText = True
                        End If

                    End If

                End If

            End If

        Next r

        'Convert only columns containing numeric text
        If hasTextNumber And Not hasOtherText Then

            For r = 2 To lastRow

                Set cell = ws.Cells(r, col)

                If Not IsError(cell.Value) Then

                    If VarType(cell.Value) = vbString Then

                        txt = Trim(CStr(cell.Value))

                        If txt <> "" And LCase(txt) <> "null" Then

                            txt = Replace(txt, ",", "")

                            If IsNumeric(txt) Then

                                cell.Value = CDbl(txt)
                                cell.Interior.ColorIndex = xlNone

                            Else

                                cell.Interior.Color = vbYellow

                            End If

                        End If

                    End If

                End If

            Next r

        End If

    Next col

    MsgBox "Text numbers converted successfully!"

End Sub


Sub CleanDiscountColumn()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim col As Variant
    Dim cell As Range
    Dim val As String

    Set ws = ActiveSheet

    'Find Discount column
    col = Application.Match("Discount", ws.Rows(1), 0)

    If IsError(col) Then
        MsgBox "Discount column not found!"
        Exit Sub
    End If

    lastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row

    For Each cell In ws.Range(ws.Cells(2, col), ws.Cells(lastRow, col))

        If Not IsError(cell.Value) And Len(cell.Value) > 0 Then

            val = Trim(CStr(cell.Value))

            'Remove only % symbol
            val = Replace(val, "%", "")

            'Convert into number
            If IsNumeric(val) Then
                cell.Value = CDbl(val)
                cell.NumberFormat = "0.00"
            End If

        End If

    Next cell

    MsgBox "Discount column cleaned successfully!"

End Sub


Sub CleanDateColumn()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim lastCol As Long
    Dim colNum As Long
    Dim headerName As String
    Dim cell As Range
    Dim txt As String
    Dim dt As Date
    Dim dateCount As Long
    Dim invalidCount As Long

    Set ws = ActiveSheet

    'Enter the exact date column header
    headerName = "Order Date"

    'Find the date column
    colNum = 0

    On Error Resume Next
    colNum = Application.Match(headerName, ws.Rows(1), 0)
    On Error GoTo 0

    If colNum = 0 Then
        MsgBox "Date column not found!", vbExclamation
        Exit Sub
    End If

    lastRow = ws.Cells(ws.Rows.Count, colNum).End(xlUp).Row

    For Each cell In ws.Range(ws.Cells(2, colNum), _
                              ws.Cells(lastRow, colNum))

        If Not IsError(cell.Value) Then

            If Len(Trim(CStr(cell.Value))) > 0 Then

                txt = Trim(CStr(cell.Value))

                'Handle text dates
                If IsDate(txt) Then

                    dt = CDate(txt)

                    cell.Value = dt
                    cell.NumberFormat = "dd-mm-yyyy"

                    dateCount = dateCount + 1

                Else

                    invalidCount = invalidCount + 1

                End If

            End If

        End If

    Next cell

    MsgBox "Date cleaning completed!" & vbCrLf & _
           "Dates formatted: " & dateCount & vbCrLf & _
           "Invalid dates kept unchanged: " & invalidCount, _
           vbInformation

End Sub



Sub RemoveExactDuplicateRows()

    Dim ws As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim lastCell As Range
    Dim dict As Object
    Dim duplicateRows() As Long
    Dim duplicateCount As Long
    Dim r As Long, c As Long
    Dim cellValue As Variant
    Dim rowKey As String
    Dim valueText As String
    Dim i As Long

    Set ws = ActiveSheet
    Set dict = CreateObject("Scripting.Dictionary")

    'Find last used row
    Set lastCell = ws.Cells.Find("*", LookIn:=xlFormulas, _
                    SearchOrder:=xlByRows, _
                    SearchDirection:=xlPrevious)

    If lastCell Is Nothing Then
        MsgBox "No data found!"
        Exit Sub
    End If

    lastRow = lastCell.Row

    'Find last used column
    Set lastCell = ws.Cells.Find("*", LookIn:=xlFormulas, _
                    SearchOrder:=xlByColumns, _
                    SearchDirection:=xlPrevious)

    lastCol = lastCell.Column

    If lastRow < 2 Then
        MsgBox "No data rows found!"
        Exit Sub
    End If

    ReDim duplicateRows(1 To lastRow - 1)

    'Check every row against previous rows
    For r = 2 To lastRow

        rowKey = ""

        For c = 1 To lastCol

            cellValue = ws.Cells(r, c).Value2

            If IsError(cellValue) Then
                valueText = ws.Cells(r, c).Text
            ElseIf IsEmpty(cellValue) Then
                valueText = ""
            Else
                valueText = CStr(cellValue)
            End If

            'Include data type and length to avoid key collisions
            rowKey = rowKey & VarType(cellValue) & ":" & _
                     Len(valueText) & ":" & valueText & "|"

        Next c

        If dict.Exists(rowKey) Then

            duplicateCount = duplicateCount + 1
            duplicateRows(duplicateCount) = r

        Else

            dict.Add rowKey, True

        End If

    Next r

    'Delete duplicate rows from bottom to top
    For i = duplicateCount To 1 Step -1
        ws.Rows(duplicateRows(i)).Delete
    Next i

    MsgBox duplicateCount & " completely identical rows removed!", _
           vbInformation, "Duplicate Removal"

End Sub


Sub CleanContactNumbers()

    Dim ws As Worksheet
    Dim lastRow As Long
    Dim colNum As Variant
    Dim cell As Range
    Dim phone As String
    Dim digits As String
    Dim i As Long

    Set ws = ActiveSheet

    'Find Contact Number column
    colNum = Application.Match("Phone", ws.Rows(1), 0)

    If IsError(colNum) Then
        MsgBox "Contact Number column not found!", vbExclamation
        Exit Sub
    End If

    lastRow = ws.Cells(ws.Rows.Count, CLng(colNum)).End(xlUp).Row

    For Each cell In ws.Range(ws.Cells(2, CLng(colNum)), _
                              ws.Cells(lastRow, CLng(colNum)))

        If Not IsError(cell.Value) Then

            phone = Trim(CStr(cell.Value))
            digits = ""

            'Extract numbers only
            For i = 1 To Len(phone)

                If Mid(phone, i, 1) Like "#" Then
                    digits = digits & Mid(phone, i, 1)
                End If

            Next i

            'Take last 10 digits and convert to Number
            If Len(digits) >= 10 Then

                cell.Value = CDbl(Right(digits, 10))
                cell.NumberFormat = "0"

            ElseIf Len(digits) > 0 Then

                cell.Value = CDbl(digits)
                cell.NumberFormat = "0"

            End If

        End If

    Next cell

    MsgBox "Contact numbers cleaned and converted to Number!", _
           vbInformation

End Sub


