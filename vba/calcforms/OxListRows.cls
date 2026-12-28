Option Explicit

' The rows and columns of a ListBox or ComboBox. Rows and columns count from 0 here and in MSForms.
' The rules come from Excel 16.0.20625's recorded answers (DNA Calc dc-3ir9d, f6-values).

Private mRows() As Variant ' each a String array of its cells
Private mCount As Long
Private mWidths As String
Private mHeads As Variant
' The cells of a sheet's ListFillRange as they are, beside their texts in mRows. Empty without one.
Private mCells As Variant
' AddItem's rows have ten columns to write to, whatever ColumnCount is (Excel 16.0).
Private Const MAX_COLUMNS As Long = 10

Private Sub Class_Initialize()
    mCount = 0
End Sub

Public Property Get Count() As Long
    Count = mCount
End Property

' Null for a cell that was never made.
Public Function Cell(ByVal Row As Long, ByVal Column As Long) As Variant
    Dim Cells() As String
    Cell = Null
    If Row < 0 Or Row >= mCount Or Column < 0 Then Exit Function
    Cells = mRows(Row)
    If Column <= UBound(Cells) Then Cell = Cells(Column)
End Function

Public Function Text(ByVal Row As Long, ByVal Column As Long) As String
    Dim Found As Variant
    Found = Cell(Row, Column)
    If Not IsNull(Found) Then Text = Found
End Function

' What code gets: a list on a sheet gives a number of its cells as a Double, a date too, and an empty cell as
' Empty (Excel 16.0.20729). Every other cell is a text.
Public Function Given(ByVal Row As Long, ByVal Column As Long) As Variant
    Given = Cell(Row, Column)
    If IsNull(Given) Or IsEmpty(mCells) Then Exit Function
    If IsArray(mCells) Then
        Given = mCells(LBound(mCells, 1) + Row, LBound(mCells, 2) + Column)
    Else
        Given = mCells
    End If
    If IsError(Given) Then Given = Cell(Row, Column)
End Function

' A sheet's cell as its list has it: dates and currency are plain numbers.
Public Function Plain(ByVal Value As Variant) As Variant
    Plain = Value
    If VarType(Value) = vbDate Or VarType(Value) = vbCurrency Then Plain = CDbl(Value)
End Function

' The column heads: the cells above a RowSource, or Empty.
Public Function HeadText(ByVal Column As Long) As String
    If Not IsArray(mHeads) Then
        If Column = 0 Then HeadText = CellText(mHeads)
    ElseIf LBound(mHeads, 2) + Column <= UBound(mHeads, 2) Then
        HeadText = CellText(mHeads(LBound(mHeads, 1), LBound(mHeads, 2) + Column))
    End If
End Function

' True when a head's text changed.
Public Function TakeHeads(ByVal Value As Variant) As Boolean
    Dim Before As String
    Before = JoinedHeads()
    mHeads = Value
    TakeHeads = (JoinedHeads() <> Before)
End Function

Private Function JoinedHeads() As String
    Dim Column As Long
    If Not IsArray(mHeads) Then
        JoinedHeads = HeadText(0)
        Exit Function
    End If
    For Column = 0 To UBound(mHeads, 2) - LBound(mHeads, 2)
        JoinedHeads = JoinedHeads & HeadText(Column) & vbLf
    Next Column
End Function

' The row whose cell in Column has this text, or -1.
Public Function Find(ByVal Value As String, ByVal Column As Long, ByVal Compare As VbCompareMethod) As Long
    Dim Row As Long, Found As Variant
    For Row = 0 To mCount - 1
        Found = Cell(Row, Column)
        If Not IsNull(Found) Then
            If StrComp(Found, Value, Compare) = 0 Then
                Find = Row
                Exit Function
            End If
        End If
    Next Row
    Find = -1
End Function

' AddItem. Gives the new row's number.
Public Function Add(ByVal Item As Variant, ByVal Index As Variant, ByVal Columns As Long) As Long
    Dim Cells() As String, At As Long, Row As Long
    At = mCount
    If Not IsMissing(Index) Then At = CLng(Index)
    If At < 0 Or At > mCount Then Err.Raise -2147024809, "CalcForms", "Invalid argument."
    If Columns < 1 Then Columns = 1
    mCells = Empty
    ReDim Cells(0 To Columns - 1)
    If Not IsMissing(Item) Then Cells(0) = CStr(Item)
    Grow mCount + 1
    For Row = mCount - 1 To At + 1 Step -1
        mRows(Row) = mRows(Row - 1)
    Next Row
    mRows(At) = Cells
    Add = At
End Function

Public Sub Remove(ByVal Index As Long)
    Dim Row As Long
    If Index < 0 Or Index >= mCount Then Err.Raise -2147024809, "CalcForms", "Invalid argument."
    For Row = Index To mCount - 2
        mRows(Row) = mRows(Row + 1)
    Next Row
    mCount = mCount - 1
    mCells = Empty
End Sub

Public Sub Clear()
    mCount = 0
    mCells = Empty
End Sub

' List(Row, Column) = Value
Public Sub SetCell(ByVal Row As Long, ByVal Column As Long, ByVal Value As String)
    Dim Cells() As String
    If Row < 0 Or Row >= mCount Or Column < 0 Then RaiseBadIndex
    Cells = mRows(Row)
    If Column > UBound(Cells) Then
        If Column >= MAX_COLUMNS Then Err.Raise 380, "CalcForms", "Could not set the List property. Invalid property value."
        ReDim Preserve Cells(0 To Column)
    End If
    Cells(Column) = Value
    mRows(Row) = Cells
    mCells = Empty
End Sub

' All rows from an array: one dimension is one column, two are rows by columns.
Public Sub Assign(ByVal Values As Variant)
    Dim Cells() As String, Row As Long, Column As Long, Columns As Long
    If Not IsArray(Values) Then RaiseBadIndex
    Columns = SecondCount(Values)
    Clear
    Grow UBound(Values, 1) - LBound(Values, 1) + 1
    For Row = 0 To mCount - 1
        If Columns = 0 Then
            ReDim Cells(0 To 0)
            Cells(0) = CellText(Values(LBound(Values, 1) + Row))
        Else
            ReDim Cells(0 To Columns - 1)
            For Column = 0 To Columns - 1
                Cells(Column) = CellText(Values(LBound(Values, 1) + Row, LBound(Values, 2) + Column))
            Next Column
        End If
        mRows(Row) = Cells
    Next Row
End Sub

' A range's Value: an array, or one cell's value. False when these are the rows already.
' A list on a sheet keeps the cells' own values too.
Public Function AssignRange(ByVal Value As Variant, ByVal KeepCells As Boolean) As Boolean
    Dim Before As String, Row As Long, Column As Long
    Before = Joined("|", vbLf)
    If KeepCells And IsArray(Value) Then
        For Row = LBound(Value, 1) To UBound(Value, 1)
            For Column = LBound(Value, 2) To UBound(Value, 2)
                Value(Row, Column) = Plain(Value(Row, Column))
            Next Column
        Next Row
    ElseIf KeepCells Then
        Value = Plain(Value)
    End If
    If IsArray(Value) Then
        Assign Value
    Else
        Clear
        Add CellText(Value), 0, 1
    End If
    If KeepCells Then mCells = Value
    AssignRange = (Joined("|", vbLf) <> Before)
End Function

' The whole list as List gives it without arguments: rows by columns, or Null when empty.
Public Function ToArray(ByVal Columns As Long) As Variant
    Dim Values() As Variant, Row As Long, Column As Long
    ToArray = Null
    If mCount = 0 Then Exit Function
    If Columns < 1 Then Columns = 1
    ReDim Values(0 To mCount - 1, 0 To Columns - 1)
    For Row = 0 To mCount - 1
        For Column = 0 To Columns - 1
            Values(Row, Column) = Given(Row, Column)
        Next Column
    Next Row
    ToArray = Values
End Function

' The same array with rows and columns changed over, for the Column property. One dimension is one row.
Public Function Turned(ByVal Values As Variant) As Variant
    Dim Cells() As Variant, Row As Long, Column As Long, Columns As Long
    If IsNull(Values) Then
        Turned = Null
        Exit Function
    End If
    If Not IsArray(Values) Then RaiseBadIndex
    Columns = SecondCount(Values)
    If Columns = 0 Then
        ReDim Cells(0 To 0, 0 To UBound(Values, 1) - LBound(Values, 1))
        For Column = 0 To UBound(Cells, 2)
            Cells(0, Column) = Values(LBound(Values, 1) + Column)
        Next Column
    Else
        ReDim Cells(0 To Columns - 1, 0 To UBound(Values, 1) - LBound(Values, 1))
        For Row = 0 To Columns - 1
            For Column = 0 To UBound(Cells, 2)
                Cells(Row, Column) = Values(LBound(Values, 1) + Column, LBound(Values, 2) + Row)
            Next Column
        Next Row
    End If
    Turned = Cells
End Function

Public Function Joined(ByVal BetweenRows As String, ByVal BetweenCells As String) As String
    Dim Row As Long, Cells() As String
    For Row = 0 To mCount - 1
        Cells = mRows(Row)
        If Row > 0 Then Joined = Joined & BetweenRows
        Joined = Joined & Join(Cells, BetweenCells)
    Next Row
End Function

Private Sub Grow(ByVal Rows As Long)
    Dim Room As Long
    If Rows > 0 Then
        Room = -1
        If mCount > 0 Then Room = UBound(mRows)
        If mCount = 0 Then
            ReDim mRows(0 To Rows + 7)
        ElseIf Rows - 1 > Room Then
            ReDim Preserve mRows(0 To Rows * 2)
        End If
    End If
    mCount = Rows
End Sub

Private Function SecondCount(ByVal Values As Variant) As Long
    On Error GoTo OneDimension
    SecondCount = UBound(Values, 2) - LBound(Values, 2) + 1
OneDimension:
End Function

Private Function CellText(ByVal Value As Variant) As String
    If Not (IsNull(Value) Or IsError(Value)) Then CellText = CStr(Value)
End Function

Private Sub RaiseBadIndex()
    Err.Raise 381, "CalcForms", "Could not set the List property. Invalid property array index."
End Sub

' ColumnWidths: a width for each column, with a unit or in points, separated by semicolons. A column
' that is left out, blank or -1 shares the room that is left, with at least an inch.
Public Property Get ColumnWidths() As String
    ColumnWidths = mWidths
End Property
Public Property Let ColumnWidths(ByVal Value As String)
    Dim Part() As String, At As Long, Width As Double
    mWidths = ""
    If Len(Trim$(Value)) = 0 Then Exit Property
    Part = Split(Value, ";")
    For At = 0 To UBound(Part)
        If At > 0 Then mWidths = mWidths & ";"
        Width = PointsOf(Trim$(Part(At)))
        If Width >= 0 Then mWidths = mWidths & CStr(Width) & " pt"
    Next At
End Property

Private Function PointsOf(ByVal Text As String) As Double
    Dim Number As Double
    PointsOf = -1
    If Len(Text) = 0 Then Exit Function
    Number = Val(Replace(Text, ",", "."))
    Select Case LCase$(Right$(Text, 2))
        Case "in": Number = Number * 72
        Case "cm": Number = Number * 72 / 2.54
    End Select
    If Number >= 0 Then PointsOf = Int(Number * 20 + 0.5) / 20
End Function

' Where each column starts, from 0, and after the last one where it ends.
Public Function ColumnEdges(ByVal Columns As Long, ByVal Room As Single) As Single()
    Dim Edges() As Single, Part() As String, Width() As Single, At As Long, Open_ As Long, Share As Single
    If Columns < 1 Then Columns = 1
    ReDim Edges(0 To Columns)
    ReDim Width(0 To Columns - 1)
    Part = Split(mWidths, ";")
    For At = 0 To Columns - 1
        Width(At) = -1
        If At <= UBound(Part) Then Width(At) = PointsOf(Part(At))
        If Width(At) < 0 Then
            Open_ = Open_ + 1
        Else
            Share = Share + Width(At)
        End If
    Next At
    If Open_ > 0 Then
        Share = (Room - Share) / Open_
        If Columns > 1 And Share < 72 Then Share = 72
    End If
    For At = 0 To Columns - 1
        If Width(At) < 0 Then Width(At) = Share
        Edges(At + 1) = Edges(At) + Width(At)
    Next At
    ColumnEdges = Edges
End Function

' The first row from Row on whose text in the column starts with these letters, in any case; the
' search goes on from the top. -1 for none.
Public Function FindStart(ByVal Letters As String, ByVal Column As Long, ByVal Row As Long) As Long
    Dim Step_ As Long, At As Long
    FindStart = -1
    For Step_ = 0 To mCount - 1
        At = (Row + Step_) Mod mCount
        If StrComp(Mid$(Text(At, Column), 1, Len(Letters)), Letters, vbTextCompare) = 0 Then
            FindStart = At
            Exit Function
        End If
    Next Step_
End Function
