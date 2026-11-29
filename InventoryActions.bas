Attribute VB_Name = "InventoryActions"
Option Explicit

Public Sub RegisterMovement()
    RegisterEntry True
End Sub

Public Sub RegisterSku()
    RegisterEntry False
End Sub

Private Sub RegisterEntry(ByVal isMovement As Boolean)
    Dim form As Worksheet, area As Range, target As Range, notice As Range
    Dim payload() As Variant, field As Variant, status As Variant
    Dim formColumn As Long, statusColumn As Long, fieldCount As Long, index As Long
    Dim wrote As Boolean, previousEvents As Boolean, restoreEvents As Boolean
    On Error GoTo Failed

    Set form = NamedRange("EntrySheet").Worksheet
    If isMovement Then
        Set area = NamedRange("MovementInputs")
        Set notice = form.Range("A18")
        formColumn = 2
        fieldCount = 7
        statusColumn = 11
    Else
        Set area = NamedRange("ItemInputs")
        Set notice = form.Range("E18")
        formColumn = 6
        fieldCount = 6
        statusColumn = 7
    End If

    notice.MergeArea.ClearContents
    form.Calculate
    Set target = FirstFreeRow(area)
    If target Is Nothing Then
        notice.Value2 = MessageAt(2)
        Exit Sub
    End If

    ReDim payload(1 To 1, 1 To fieldCount)
    For index = 1 To fieldCount
        field = form.Cells(index + 5, formColumn).Value2
        If IsError(field) Then
            notice.Value2 = MessageAt(3)
            Exit Sub
        End If
        If (isMovement And (index = 1 Or index = 5)) Or (Not isMovement And index = 6) Then
            payload(1, index) = field
        ElseIf Len(Trim$(CStr(field))) > 0 Then
            payload(1, index) = "'" & Trim$(CStr(field))
        End If
    Next index

    previousEvents = Application.EnableEvents
    Application.EnableEvents = False
    restoreEvents = True
    wrote = True
    target.Value2 = payload
    Application.Calculate
    status = area.Worksheet.Cells(target.Row, statusColumn).Value2
    If IsError(status) Then
        status = MessageAt(3)
    ElseIf Len(CStr(status)) = 0 Then
        status = MessageAt(3)
    End If

    If CStr(status) <> MessageAt(1) Then
        target.ClearContents
        wrote = False
        Application.Calculate
        notice.Value2 = status
    Else
        wrote = False
        For index = 1 To fieldCount
            If Not (isMovement And index = 1) Then
                form.Cells(index + 5, formColumn).MergeArea.ClearContents
            End If
        Next index
        notice.Value2 = MessageAt(4) & " " & target.Row
        Application.Calculate
    End If

    Application.EnableEvents = previousEvents
    Exit Sub

Failed:
    On Error Resume Next
    If wrote Then target.ClearContents
    If restoreEvents Then Application.EnableEvents = previousEvents
    If Not notice Is Nothing Then notice.Value2 = MessageAt(3)
    Application.Calculate
End Sub

Private Function NamedRange(ByVal key As String) As Range
    Set NamedRange = ThisWorkbook.Names(key).RefersToRange
End Function

Private Function MessageAt(ByVal position As Long) As String
    MessageAt = CStr(NamedRange("InventoryMessages").Cells(position, 1).Value2)
End Function

Private Function FirstFreeRow(ByVal area As Range) As Range
    Dim row As Range
    For Each row In area.Rows
        If Application.CountA(row) = 0 Then
            Set FirstFreeRow = row
            Exit Function
        End If
    Next row
End Function
