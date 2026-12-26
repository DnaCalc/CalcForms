Option Explicit
' The editor lives in this project. Hosts deliver input in points, supply
' lossless records, paint the returned scenes and perform file/clipboard I/O.
Private Type Site
    Id As String
    Kind As String
    Owner As Long
    X As Double
    Y As Double
    W As Double
    H As Double
    LocalX As Double
    LocalY As Double
    TabNumber As Long
    ActiveTab As Long
    Tabs As Long
    Picked As Long
    Group As Long
    Shown As Boolean
    Title As String
End Type
Private Items() As Site
Private Count As Long, LastPick As Long, Ref As Long, Picks As Long
Private WinW As Double, WinH As Double, Zoom As Double
Private OriginX As Double, OriginY As Double, ClientW As Double, ClientH As Double
Private GridX As Double, GridY As Double, ShowDots As Boolean
Private RightPanel As Double, ToolHeight As Double, DarkMode As Boolean
Private Face As Long, Shade As Long, Ink As Long, Muted As Long, Mark As Long, Accent As Long, Ground As Long
Private Tool As Long, Sticky As Boolean
Private Status As String, Dirty As Boolean, Hosted As Boolean, Pending As String
Private Tools As Variant, Toolbar As Variant
Private Grid As PropertyGrid, Categorized As Boolean, Folded As String, FirstRow As Long
Private Type Field
    Key As String
    Content As String
    Kind As String
    Section As String
    Choices As String
    Matches As Long
End Type
Private Fields() As Field, FieldCount As Long
Private Editing As String, Draft As String, ReplaceDraft As Boolean
Private MenuKind As String, Choices As Variant, Choice As Long, MenuX As Double, MenuY As Double, MenuW As Double, MenuH As Double
Private MenuFirst As Long, MenuCapacity As Long, MenuField As String
Private Drag As String, StartX As Double, StartY As Double, DeltaX As Double, DeltaY As Double, Handle As Long
Private TabList() As String, TabCount As Long, TabPick As Long, TabOwner As String
Private GroupId As Long, BeforeNames As String, NextName As String, Selection As String
Private StoredProcedures As String
Private FileName As String, CloseAfterSave As Boolean
Private Type UndoPoint
    Before As String
    After As String
End Type
Private History() As UndoPoint
Private CursorIndex As Long, HistoryCount As Long
Private GroupMap As String, RenameWarning As String
Private Type Part
    Dialog As String
    Id As String
    Kind As String
    Caption As String
    X As Double
    Y As Double
    W As Double
    H As Double
End Type
Private PartsList(0 To 127) As Part
Private PartCount As Long, FontFamily As String, FontSize As String, Effects As Long, FocusPart As String
Private PaletteView As CalcFormsExtra.OxPaletteView
Private ColorSpec As String
Private OrderTop As Long
Private ReadProblem As String
Private PanelLayout As String
Private AlignX() As Double, AlignY() As Double, Neighbours As Long
Private Const Bar As Long = &H492D16

Public Sub StartDesigner(ByVal HasHost As Boolean)
    Hosted = HasHost
    Tools = Split("Pointer|Label|TextBox|ComboBox|ListBox|CheckBox|OptionButton|ToggleButton|Frame|CommandButton|TabStrip|MultiPage|ScrollBar|SpinButton|Image", "|")
    Toolbar = Split("Save|Undo|Redo|Edit|Format|View|Page", "|")
    GridX = 6
    GridY = 6
    ShowDots = True
    OriginX = 145.5
    OriginY = 88.5
    Zoom = 1
    Status = "Ready"
    ReDim Items(0 To 0)
    ReDim History(0 To 31)
    SetPalette False
End Sub

Public Sub SetPalette(ByVal Dark As Boolean)
    DarkMode = Dark
    If Dark Then
        Ground = &H342519
        Face = &H473324
        Shade = &H584230
        Ink = &HFCEDE4
        Muted = &HD9C1AD
        Mark = &H8B5724
        Accent = &HFFF7F0
    Else
        Ground = &HF4ECE5
        Face = &HFFFFFF
        Shade = &HFAF6F3
        Ink = &H4B3522
        Muted = &H7D6754
        Mark = &HFFE9D7
        Accent = &HA95E09
    End If
End Sub

Private Function Small(ByVal A As Double, ByVal B As Double) As Double
    Small = A
    If B < A Then Small = B
End Function
Private Function Large(ByVal A As Double, ByVal B As Double) As Double
    Large = A
    If B > A Then Large = B
End Function
Private Function N(ByVal V As Double) As String
    N = Replace(Trim$(Str$(Round(V, 4))), ",", ".")
    If Left$(N, 1) = "." Then N = "0" & N
    If Left$(N, 2) = "-." Then N = "-0" & Mid$(N, 2)
End Function
Private Function Q(ByVal V As String) As String
    Dim T As String
    T = Replace(V, "\", "\\")
    T = Replace(T, Chr$(34), "\" & Chr$(34))
    T = Replace(T, vbCr, "\r")
    T = Replace(T, vbLf, "\n")
    T = Replace(T, vbTab, "\t")
    Q = Chr$(34) & T & Chr$(34)
End Function
Private Sub Send(ByVal Line As String)
    Pending = Pending & Line & vbLf
End Sub
Public Function TakeRequests() As String
    TakeRequests = Pending
    Pending = ""
End Function
Public Sub Notice(ByVal Message As String, ByVal Changed As Boolean)
    Status = Message
    Dirty = Changed
End Sub
Public Sub Viewport(ByVal W As Double, ByVal H As Double)
    WinW = Large(520, W)
    WinH = Large(270, H)
    RightPanel = WinW - 217.5
    ToolHeight = Small(25.5, (WinH - 107.25) / 15)
End Sub

Private Function FindSite(ByVal Id As String) As Long
    Dim I As Long
    If Id = "" Then Exit Function
    For I = 1 To Count
        If Items(I).Id = Id Then
            FindSite = I
            Exit Function
        End If
    Next I
End Function

' Skip rebuilding the entire site list for an edit on a flat form.
Public Sub UpdateSites(ByVal W As Double, ByVal H As Double, ByVal Changed As Boolean)
    ClientW = W
    ClientH = H
    Dirty = Changed
End Sub

Public Sub BeginSites(ByVal Total As Long, ByVal W As Double, ByVal H As Double, ByVal Changed As Boolean)
    ClientW = W
    ClientH = H
    Dirty = Changed
    Dim I As Long
    GroupMap = ""
    For I = 1 To Count
        If Items(I).Group > 0 Then GroupMap = GroupMap & vbTab & Items(I).Id & "=" & Items(I).Group
    Next I
    Count = 0
    ReDim Items(0 To Total)
End Sub

Public Sub SiteData(ByVal I As Long, ByVal Id As String, ByVal Kind As String, ByVal ParentName As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double, ByVal Tab As Long, ByVal Active As Long, ByVal Pages As Long, ByVal Title As String)
    Dim P As Long, J As Long, PageNumber As Long
    P = FindSite(ParentName)
    If I > Count Then Count = I
    With Items(I)
        .Id = Id
        J = InStr(GroupMap, vbTab & Id & "=")
        If J > 0 Then .Group = Val(Mid$(GroupMap, J + Len(Id) + 2))
        .Kind = Kind
        .Owner = P
        .LocalX = L
        .LocalY = T
        .X = L
        .Y = T
        .W = W
        .H = H
        .Title = Title
        .TabNumber = Tab
        .ActiveTab = Active
        .Tabs = Pages
        .Shown = True
        If P > 0 Then
            .X = L + Items(P).X
            .Y = T + Items(P).Y
            .Shown = Items(P).Shown
            If Kind = "Page" Then
                For J = P + 1 To I - 1
                    If Items(J).Owner = P Then PageNumber = PageNumber + 1
                Next J
                .Shown = .Shown And PageNumber = Items(P).ActiveTab
                .X = Items(P).X + 2
                .Y = Items(P).Y + 18
                .W = Items(P).W - 4
                .H = Items(P).H - 20
            End If
        End If
        If I = 0 Then
            .LocalX = W - ClientW
            .LocalY = H - ClientH
            .W = ClientW
            .H = ClientH
        End If
    End With
End Sub

Private Sub ClearPick()
    Dim I As Long
    For I = 1 To Count
        Items(I).Picked = 0
    Next I
    Ref = 0
    Picks = 0
    LastPick = 0
End Sub
Private Sub ChooseSite(ByVal I As Long)
    If I = 0 Then Exit Sub
    If Items(I).Picked = 0 Then Picks = Picks + 1
    LastPick = LastPick + 1
    Items(I).Picked = LastPick
    Ref = I
End Sub
Private Function PickNames() As String
    Dim I As Long, J As Long
    For J = 1 To LastPick
        For I = 1 To Count
            If Items(I).Picked = J Then PickNames = PickNames & Items(I).Id & vbTab
        Next I
    Next J
End Function
Public Function SelectedNames() As String
    SelectedNames = PickNames()
End Function
Private Sub SelectionChanged()
    Selection = PickNames()
    FirstRow = 0
    With Items(Ref)
        Status = .Id & "     " & N(Round(.LocalX, 2)) & ", " & N(Round(.LocalY, 2)) & " pt     " & N(Round(.W, 2)) & " x " & N(Round(.H, 2)) & " pt"
        If Ref = 0 Then Status = .Id & "     " & N(.W + .LocalX) & " x " & N(.H + .LocalY) & " pt"
    End With
    Send "selection" & vbTab & Selection
End Sub
Public Sub SelectNames(ByVal Names As String)
    Dim A As Variant, I As Long
    ClearPick
    A = Split(Names & vbTab, vbTab)
    For I = 0 To UBound(A)
        ChooseSite FindSite(CStr(A(I)))
    Next I
    SelectionChanged
End Sub
Public Sub EndSites()
    Dim I As Long
    If NextName = "*" Then
        NextName = ""
        For I = 1 To Count
            If InStr(BeforeNames, vbTab & Items(I).Id & vbTab) = 0 Then
                NextName = Items(I).Id
                Exit For
            End If
        Next I
    End If
    If Len(NextName) > 0 Then Selection = NextName
    NextName = ""
    Editing = ""
    SelectNames Selection
    If CursorIndex > 0 Then History(CursorIndex).After = Selection
    If RenameWarning <> "" Then
        Status = "Procedures unchanged  " & RenameWarning
        RenameWarning = ""
    End If
End Sub

' File snapshots remain opaque. The editor owns the history cursor and
' restores the corresponding selection after each committed transaction.
Public Sub Committed(ByVal Op As String, ByVal Changed As Boolean)
    If Not Changed Then Exit Sub
    If Op = "undo" Then
        If CursorIndex > 0 Then
            Selection = History(CursorIndex).Before
            CursorIndex = CursorIndex - 1
        End If
    ElseIf Op = "redo" Then
        If CursorIndex < HistoryCount Then
            CursorIndex = CursorIndex + 1
            Selection = History(CursorIndex).After
        End If
    Else
        CursorIndex = CursorIndex + 1
        If CursorIndex > UBound(History) Then ReDim Preserve History(0 To CursorIndex * 2)
        History(CursorIndex).Before = Selection
        HistoryCount = CursorIndex
    End If
End Sub

Public Sub BeginFields()
    ReDim Fields(0 To 127)
    FieldCount = 0
End Sub
Public Sub SupplyField(ByVal Key As String, ByVal Value As String, ByVal Kind As String, ByVal Options As String)
    Dim I As Long
    For I = 1 To FieldCount
        If Fields(I).Key = Key Then
            If Fields(I).Kind <> Kind Then Exit Sub
            Fields(I).Matches = Fields(I).Matches + 1
            If Fields(I).Content <> Value Then Fields(I).Content = ""
            Exit Sub
        End If
    Next I
    If FieldCount = UBound(Fields) Then Exit Sub
    FieldCount = FieldCount + 1
    With Fields(FieldCount)
        .Key = Key
        .Content = Value
        .Kind = Kind
        .Choices = Options
        Select Case Key
            Case "BorderStyle"
                .Choices = "0 - fmBorderStyleNone|1 - fmBorderStyleSingle"
            Case "SpecialEffect"
                .Choices = "0 - fmSpecialEffectFlat|1 - fmSpecialEffectRaised|2 - fmSpecialEffectSunken|3 - fmSpecialEffectEtched|6 - fmSpecialEffectBump"
            Case "ScrollBars"
                .Choices = "0 - fmScrollBarsNone|1 - fmScrollBarsHorizontal|2 - fmScrollBarsVertical|3 - fmScrollBarsBoth"
            Case "MultiSelect"
                .Choices = "0 - fmMultiSelectSingle|1 - fmMultiSelectMulti|2 - fmMultiSelectExtended"
            Case "ListStyle"
                .Choices = "0 - fmListStylePlain|1 - fmListStyleOption"
            Case "Orientation"
                .Choices = "-1 - fmOrientationAuto|0 - fmOrientationVertical|1 - fmOrientationHorizontal"
            Case "PictureSizeMode"
                .Choices = "0 - fmPictureSizeModeClip|1 - fmPictureSizeModeStretch|3 - fmPictureSizeModeZoom"
            Case "PictureAlignment"
                .Choices = "0 - Top left|1 - Top right|2 - Center|3 - Bottom left|4 - Bottom right"
            Case "TabOrientation"
                .Choices = "0 - Top|1 - Bottom|2 - Left|3 - Right"
            Case "Style"
                .Choices = "0 - Tabs|1 - Buttons|2 - None"
                If Items(Ref).Kind = "ComboBox" Then .Choices = "0 - fmStyleDropDownCombo|2 - fmStyleDropDownList"
            Case "Alignment"
                .Choices = "0 - fmAlignmentLeft|1 - fmAlignmentRight"
            Case "BackStyle"
                .Choices = "0 - fmBackStyleTransparent|1 - fmBackStyleOpaque"
            Case "Cycle"
                .Choices = "0 - fmCycleAllForms|2 - fmCycleCurrentForm"
            Case "DragBehavior"
                .Choices = "0 - fmDragBehaviorDisabled|1 - fmDragBehaviorEnabled"
            Case "DropButtonStyle"
                .Choices = "0 - fmDropButtonStylePlain|1 - fmDropButtonStyleArrow|2 - fmDropButtonStyleEllipsis|3 - fmDropButtonStyleReduce"
            Case "EnterFieldBehavior"
                .Choices = "0 - fmEnterFieldBehaviorSelectAll|1 - fmEnterFieldBehaviorRecallSelection"
            Case "KeepScrollBarsVisible"
                .Choices = "0 - fmScrollBarsNone|1 - fmScrollBarsHorizontal|2 - fmScrollBarsVertical|3 - fmScrollBarsBoth"
            Case "MatchEntry"
                .Choices = "0 - fmMatchEntryFirstLetter|1 - fmMatchEntryComplete|2 - fmMatchEntryNone"
            Case "MousePointer"
                .Choices = "0 - fmMousePointerDefault|1 - fmMousePointerArrow|2 - fmMousePointerCross|3 - fmMousePointerIBeam|6 - fmMousePointerSizeNESW|7 - fmMousePointerSizeNS|8 - fmMousePointerSizeNWSE|9 - fmMousePointerSizeWE|10 - fmMousePointerUpArrow|11 - fmMousePointerHourglass|12 - fmMousePointerNoDrop|13 - fmMousePointerAppStarting|14 - fmMousePointerHelp|15 - fmMousePointerSizeAll|99 - fmMousePointerCustom"
            Case "PicturePosition"
                .Choices = "0 - fmPicturePositionLeftTop|1 - fmPicturePositionLeftCenter|2 - fmPicturePositionLeftBottom|3 - fmPicturePositionRightTop|4 - fmPicturePositionRightCenter|5 - fmPicturePositionRightBottom|6 - fmPicturePositionAboveLeft|7 - fmPicturePositionAboveCenter|8 - fmPicturePositionAboveRight|9 - fmPicturePositionBelowLeft|10 - fmPicturePositionBelowCenter|11 - fmPicturePositionBelowRight|12 - fmPicturePositionCenter"
            Case "ShowDropButtonWhen"
                .Choices = "0 - fmShowDropButtonWhenNever|1 - fmShowDropButtonWhenFocus|2 - fmShowDropButtonWhenAlways"
            Case "StartUpPosition"
                .Choices = "0 - Manual|1 - CenterOwner|2 - CenterScreen|3 - Windows Default"
            Case "TextAlign"
                .Choices = "1 - fmTextAlignLeft|2 - fmTextAlignCenter|3 - fmTextAlignRight"
            Case "VerticalScrollBarSide"
                .Choices = "0 - fmVerticalScrollBarSideRight|1 - fmVerticalScrollBarSideLeft"
        End Select
        .Matches = 1
        Select Case Key
            Case "Left", "Top", "Width", "Height", "Zoom", "ScrollLeft", "ScrollTop", "ScrollWidth", "ScrollHeight", "StartUpPosition"
                .Section = "Position"
            Case "BackColor", "ForeColor", "BorderColor", "Font", "Caption", "SpecialEffect", "BorderStyle", "Picture", "Alignment", "BackStyle", "TextAlign", "PicturePosition"
                .Section = "Appearance"
            Case "Value", "RowSource", "ControlSource", "ColumnCount", "BoundColumn", "ColumnHeads", "ColumnWidths", "ListWidth", "TextColumn"
                .Section = "Data"
            Case Else
                .Section = "Behavior"
        End Select
    End With
End Sub
Private Function Common(ByVal I As Long) As Boolean
    Common = Fields(I).Matches = Large(Picks, 1) And Not (Picks > 1 And Fields(I).Key = "Name")
End Function

Private Sub DrawProperties(ByVal Reuse As Boolean)
    Dim I As Long, J As Long, Sections As Variant, E As String, S As String, V As String
    If Reuse Then
        Grid.Clear
    Else
        Set Grid = New PropertyGrid
        CurrentBoard.Controls.AddControl Grid, "Properties"
        Grid.Left = RightPanel + 7.5
        Grid.Top = 127.5
        Grid.Width = 201
        Grid.Height = WinH - 152
        Grid.Font.Name = "Segoe UI"
        Grid.Font.Size = 9
        Grid.Dark = DarkMode
    End If
    Sections = Split("Appearance|Behavior|Data|Position", "|")
    For J = 0 To UBound(Sections)
        S = CStr(Sections(J))
        If Categorized Then Grid.AddRow S, "", "heading", InStr(Folded, "|" & S & "|") > 0
        For I = 1 To FieldCount
            If Common(I) And (Not Categorized Or Fields(I).Section = S) Then
                With Fields(I)
                    E = "text"
                    V = DisplayValue(.Key, .Content, .Kind, .Choices)
                    If Len(.Choices) > 0 Or .Kind = "bool" Then E = "list"
                    If Right$(.Key, 5) = "Color" Then E = "color"
                    If .Key = "Font" Or .Key = "Picture" Then E = "dialog"
                    Grid.AddRow .Key, V, E
                End With
            End If
        Next I
        If Not Categorized Then Exit For
    Next J
    Grid.Refresh
    Grid.FirstRow = FirstRow
    FirstRow = Grid.FirstRow
    If Len(Editing) > 0 Then Grid.EditValue Editing, Draft
End Sub

Public Sub DrawEditor()
    Dim I As Long, R As Double, Label As String, Mode As Long, T As String, Back As Long, Fore As Long
    Dim Palette As CalcFormsExtra.Gallery
    Dim Layout As String, Title As String, Message As String
    R = RightPanel
    Label = Items(Ref).Id & "   -   " & Items(Ref).Kind
    If Picks > 1 Then Label = CStr(Picks) & " controls"
    Title = Items(0).Title
    If Dirty Then Title = Title & "  *"
    Message = Status
    If Editing <> "" Then Message = Editing & "   " & Draft & "|    " & Status
    ' Only geometry, tool and view settings require rebuilding the panels.
    Layout = N(WinW) & "|" & N(WinH) & "|" & N(OriginX) & "|" & N(OriginY) & "|" & N(ClientW) & "|" & N(Zoom)
    Layout = Layout & "|" & N(GridX) & "|" & N(GridY) & "|" & Tool & "|" & CStr(DarkMode) & "|" & CStr(Categorized) & "|" & Items(0).Id
    If Layout = PanelLayout And ReadProblem = "" Then
        ChooseBoard 1
        PanelText "Objects", "  " & Label
        PanelText "Message", "  " & Message
        If OriginX < R And OriginY > 62 Then PanelText "WindowTitle", "  " & Title
        DrawProperties True
        DrawBoard
        Exit Sub
    End If
    PanelLayout = ""
    StartBoard 1, "Designer", WinW, WinH, Ground
    If ReadProblem <> "" Then
        PanelRow "Reason", "Cannot edit this form", 18, 20, WinW - 36, 25, Ground, Ink, True, 14
        PanelRow "Detail", ReadProblem, 18, 60, WinW - 36, 48, Ground, Ink, False, 10
        DrawBoard
        Exit Sub
    End If
    PanelRow "TopBar", "", 0, 0, WinW, 40, Bar, Ink, False, 9
    PanelRow "Brand", "  CalcForms", 7, 11, 98, 24, Bar, &HFFFFFF, True, 13
    For I = 0 To 6
        Back = Bar
        If I = 0 Then Back = &HC06F22
        PanelRow "Button" & I, "  " & Toolbar(I), 115.5 + I * 54.75, 10.5, 51, 21, Back, &HFFFFFF, True, 10
    Next I
    PanelRow "Scale", " -     " & N(Zoom * 100) & "%     + ", WinW - 110, 11, 110, 22, Bar, &HFFFFFF, True, 11
    PanelRow "LeftSide", "", 0, 40.5, 120, WinH - 62.25, Face, Ink, False, 9
    PanelRow "ToolTitle", "TOOLBOX", 10, 54, 107, 20, Face, Muted, True, 9
    Set Palette = New CalcFormsExtra.Gallery
    CurrentBoard.Controls.AddControl Palette, "Toolbox"
    Palette.Left = 4.5
    Palette.Top = 78.75
    Palette.Width = 111
    Palette.Height = 15 * ToolHeight + 6
    Palette.Columns = 1
    Palette.Captions = 1
    Palette.ItemWidth = 103
    Palette.ItemHeight = ToolHeight
    For I = 0 To 14
        Palette.AddItem CStr(I), CStr(Tools(I))
    Next I
    Palette.ListIndex = Tool
    PanelRow "Side", "", R, 40.5, 217.5, WinH - 62.25, Face, Ink, False, 9
    PanelRow "PropertyTitle", "PROPERTIES", R + 11, 53, 187, 18, Face, Muted, True, 9
    PanelRow "Objects", "  " & Label, R + 8, 75, 200, 21, Shade, Ink, True, 10
    For I = 0 To 1
        Back = Shade
        Fore = Muted
        If Categorized = (I = 1) Then
            Back = Mark
            Fore = Accent
        End If
        T = "Alphabetic"
        If I = 1 Then T = "Categorized"
        PanelRow "Category" & I, "  " & T, R + 8 + I * 100, 100.5, 98, 18, Back, Fore, False, 9
    Next I
    DrawProperties False
    T = Title
    If OriginX < R And OriginY > 62 Then PanelRow "WindowTitle", "  " & T, Large(120, OriginX), OriginY - 21, Large(1, Small(OriginX + ClientW * Zoom, R) - Large(120, OriginX)), 21, &H7B5435, &HFFFFFF, True, 10
    PanelRow "Foot", "", 0, WinH - 21, WinW, 21, Bar, Ink, False, 9
    T = Message
    PanelRow "Message", "  " & T, 2, WinH - 18, WinW - 200, 18, Bar, &HFFFFFF, False, 9
    PanelRow "Spacing", "Grid  " & N(GridX) & " x " & N(GridY) & " pt     " & Items(0).Id, WinW - 190, WinH - 18, 190, 18, Bar, &HFAE8D8, False, 9
    DrawBoard
    PanelLayout = Layout
End Sub

' Simple scene instructions for the transparent layer above the two UserForms.
Private Function RectLine(ByVal Kind As String, ByVal X As Double, ByVal Y As Double, ByVal W As Double, ByVal H As Double) As String
    RectLine = Kind & " " & N(X) & " " & N(Y) & " " & N(W) & " " & N(H) & vbLf
End Function
Private Function HX(ByVal I As Long) As Double
    HX = (I Mod 3) / 2
End Function
Private Function HY(ByVal I As Long) As Double
    HY = Fix(I / 3) / 2
End Function
Private Function CanSize(ByVal I As Long) As Boolean
    CanSize = I <> 4 And (Ref > 0 Or (HX(I) > 0 And HY(I) > 0))
End Function
Private Function Inside(ByVal I As Long, ByVal X As Double, ByVal Y As Double) As Boolean
    With Items(I)
        Inside = .Shown And X >= .X And Y >= .Y And X <= .X + .W And Y <= .Y + .H
    End With
End Function
Private Function Container(ByVal I As Long) As Boolean
    Container = Items(I).Kind = "Frame" Or Items(I).Kind = "Page"
End Function
Private Function Hit(ByVal X As Double, ByVal Y As Double, ByVal OnlyContainer As Boolean) As Long
    Dim I As Long, P As Long, Skip As Boolean
    For I = Count To 1 Step -1
        If Inside(I, X, Y) Then
            Skip = False
            If OnlyContainer Then
                Skip = Not Container(I)
                P = I
                Do While P > 0
                    If Tool = 0 And Items(P).Picked > 0 Then Skip = True
                    P = Items(P).Owner
                Loop
            End If
            If Not Skip Then
                Hit = I
                Exit Function
            End If
        End If
    Next I
End Function
Private Sub Preview(ByVal I As Long, ByRef X As Double, ByRef Y As Double, ByRef W As Double, ByRef H As Double)
    With Items(I)
        X = .X
        Y = .Y
        W = .W
        H = .H
    End With
    If Drag = "move" Then
        X = X + DeltaX
        Y = Y + DeltaY
    ElseIf Drag = "size" Then
        If HX(Handle) = 0 Then X = X + Small(W - 1, DeltaX)
        If HY(Handle) = 0 Then Y = Y + Small(H - 1, DeltaY)
        W = Large(1, W + (2 * HX(Handle) - 1) * DeltaX)
        H = Large(1, H + (2 * HY(Handle) - 1) * DeltaY)
    End If
End Sub
Public Function Layers() As String
    Dim I As Long, J As Long, L As Double, T As Double, W As Double, H As Double, Lines As String, Style As String
    If ReadProblem <> "" Then Exit Function
    Lines = RectLine("clip", 120, 40.5, RightPanel - 120, WinH - 62)
    Lines = Lines & RectLine("form", OriginX, OriginY, ClientW * Zoom, ClientH * Zoom)
    If Drag = "move" Then
        Preview Ref, L, T, W, H
        For I = 1 To Neighbours
            If Abs(AlignX(I) - L) < 0.5 Then
                Lines = Lines & RectLine("guide", OriginX + L * Zoom, OriginY, 0.5, ClientH * Zoom)
                Exit For
            End If
        Next I
        For I = 1 To Neighbours
            If Abs(AlignY(I) - T) < 0.5 Then
                Lines = Lines & RectLine("guide", OriginX, OriginY + T * Zoom, ClientW * Zoom, 0.5)
                Exit For
            End If
        Next I
    End If
    If ShowDots Then Lines = Lines & RectLine("grid", GridX * Zoom, GridY * Zoom, 0, 0)
    Dim First As Long, Last As Long
    Last = Count
    If Picks <= 1 Then
        First = Ref
        Last = Ref
    End If
    For I = First To Last
        If (I = 0 And Picks = 0) Or Items(I).Picked > 0 Then
            Preview I, L, T, W, H
            L = OriginX + L * Zoom
            T = OriginY + T * Zoom
            W = W * Zoom
            H = H * Zoom
            Lines = Lines & RectLine("stroke", L, T, W, H)
            Style = "secondary"
            If I = Ref Then Style = "primary"
            For J = 0 To 8
                If CanSize(J) Then Lines = Lines & RectLine(Style, L + W * HX(J) - 2.5, T + H * HY(J) - 2.5, 5, 5)
            Next J
        End If
    Next I
    If Drag = "box" Or Drag = "tool" Then
        Lines = Lines & RectLine("stroke", OriginX + (StartX + Small(0, DeltaX)) * Zoom, OriginY + (StartY + Small(0, DeltaY)) * Zoom, Abs(DeltaX) * Zoom, Abs(DeltaY) * Zoom)
    End If
    If MenuKind <> "" Then Lines = Lines & RectLine("menu", MenuX, MenuY, MenuW, MenuH)
    Layers = Lines
End Function

Private Function Snap(ByVal Position As Double, ByVal Pitch As Double, ByVal Shift As Long) As Double
    Snap = Position
    If (Shift And 4) = 0 Then Snap = Sgn(Position) * Int(Abs(Position) / Pitch + 0.5) * Pitch
End Function
Private Sub TogglePick(ByVal I As Long)
    Dim J As Long
    If Items(I).Picked = 0 Then
        ChooseSite I
    Else
        Items(I).Picked = 0
        Picks = Picks - 1
        Ref = 0
        For J = 1 To Count
            If Items(J).Picked > Items(Ref).Picked Then Ref = J
        Next J
    End If
    SelectionChanged
End Sub
Private Sub PressSurface(ByVal X As Double, ByVal Y As Double, ByVal Shift As Long)
    Dim I As Long, J As Long, P As Long, K As Long
    StartX = X
    StartY = Y
    DeltaX = 0
    DeltaY = 0
    If Tool > 0 Then
        If Inside(0, X, Y) Then Drag = "tool"
        Exit Sub
    End If
    With Items(Ref)
        For J = 0 To 8
            If CanSize(J) And Abs(X - .X - .W * HX(J)) * Zoom <= 4.5 And Abs(Y - .Y - .H * HY(J)) * Zoom <= 4.5 Then
                Handle = J
                Drag = "size"
                Exit Sub
            End If
        Next J
    End With
    If Not Inside(0, X, Y) Then Exit Sub
    I = Hit(X, Y, False)
    If Items(I).Tabs > 0 And Y - Items(I).Y < 20 Then
        K = Small(Items(I).Tabs - 1, Fix((X - Items(I).X) / 55))
        Items(I).ActiveTab = K
        Send "page" & vbTab & Items(I).Id & vbTab & CStr(K)
    End If
    If I = 0 Or (Container(I) And Y - Items(I).Y > 14) Or Items(I).Kind = "Page" Then
        ClearPick
        ChooseSite I
        SelectionChanged
        Drag = "box"
    ElseIf (Shift And 3) <> 0 Then
        TogglePick I
    Else
        If Items(I).Picked = 0 Then
            ClearPick
            P = Items(I).Group
            If P > 0 Then
                For J = 1 To Count
                    If Items(J).Group = P And J <> I Then ChooseSite J
                Next J
            End If
            ChooseSite I
            SelectionChanged
        End If
        Drag = "move"
        ' Neighbour positions stay fixed throughout a drag.
        ReDim AlignX(0 To Count)
        ReDim AlignY(0 To Count)
        Neighbours = 0
        For J = 1 To Count
            If Items(J).Shown And Items(J).Picked = 0 And Items(J).Owner = Items(Ref).Owner Then
                Neighbours = Neighbours + 1
                AlignX(Neighbours) = Items(J).X
                AlignY(Neighbours) = Items(J).Y
            End If
        Next J
    End If
End Sub
Private Sub Track(ByVal X As Double, ByVal Y As Double, ByVal Shift As Long)
    DeltaX = X - StartX
    DeltaY = Y - StartY
    If Drag = "move" Or Drag = "size" Then
        If (Shift And 1) <> 0 Then
            If Abs(DeltaX) > Abs(DeltaY) Then DeltaY = 0 Else DeltaX = 0
        End If
        DeltaX = Snap(DeltaX, GridX, Shift)
        DeltaY = Snap(DeltaY, GridY, Shift)
    End If
End Sub
Private Sub Command(ByVal Data As String)
    Send "command" & vbTab & Data
End Sub
Private Function BeginOp(ByVal Op As String, ByVal I As Long) As String
    BeginOp = "{""op"":" & Q(Op) & ",""name"":" & Q(Items(I).Id)
End Function
Private Function ParentId(ByVal P As Long) As String
    If P > 0 Then ParentId = Items(P).Id
End Function
Private Sub AddOp(ByRef Batch As String, ByVal Op As String)
    If Len(Batch) > 0 Then Batch = Batch & ","
    Batch = Batch & Op & "}"
End Sub
Private Sub Submit(ByVal Batch As String)
    If Batch <> "" Then Command "[" & Batch & "]"
End Sub
Private Function Position(ByVal X As Double, ByVal Y As Double) As String
    Position = ",""left"":" & N(X) & ",""top"":" & N(Y)
End Function
Private Function SizePair(ByVal W As Double, ByVal H As Double) As String
    SizePair = ",""width"":" & N(W) & ",""height"":" & N(H)
End Function
Private Sub InsertTool(ByVal P As Long, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double, ByVal Shift As Long)
    Dim Op As String, I As Long
    BeforeNames = vbTab
    For I = 1 To Count
        BeforeNames = BeforeNames & Items(I).Id & vbTab
    Next I
    NextName = "*"
    Op = "{""op"":""add"",""kind"":" & Q(CStr(Tools(Tool))) & ",""parent"":" & Q(ParentId(P))
    Op = Op & Position(Snap(L, GridX, Shift), Snap(T, GridY, Shift))
    If W > 4 And H > 4 Then Op = Op & SizePair(Large(1, Snap(W, GridX, Shift)), Large(1, Snap(H, GridY, Shift)))
    Command Op & "}"
    If Not Sticky Then Tool = 0
End Sub

Private Sub DropAt(ByVal X As Double, ByVal Y As Double, ByVal Shift As Long)
    Dim I As Long, P As Long, Batch As String, Op As String, L As Double, T As Double, W As Double, H As Double
    Track X, Y, Shift
    If Drag = "tool" Or Drag = "palette" Then
        If Inside(0, X, Y) Then
            If Drag = "palette" Then
                StartX = X
                StartY = Y
                DeltaX = 0
                DeltaY = 0
            End If
            P = Hit(StartX, StartY, True)
            InsertTool P, StartX + Small(0, DeltaX) - Items(P).X, StartY + Small(0, DeltaY) - Items(P).Y, Abs(DeltaX), Abs(DeltaY), Shift
        End If
    ElseIf Abs(DeltaX) + Abs(DeltaY) > 0.5 Then
        If Drag = "box" Then
            P = Ref
            ClearPick
            For I = 1 To Count
                With Items(I)
                    If .Shown And .Owner = P And .X >= Small(X, StartX) And .X <= Large(X, StartX) And .Y >= Small(Y, StartY) And .Y <= Large(Y, StartY) Then ChooseSite I
                End With
            Next I
            SelectionChanged
        Else
            P = Hit(X, Y, True)
            For I = 0 To Count
                If Items(I).Picked > 0 Or (I = 0 And Picks = 0) Then
                    Preview I, L, T, W, H
                    If Drag = "size" Then
                        If I = 0 Then
                            Op = BeginOp("resize", 0) & SizePair(Items(0).LocalX + W, Items(0).LocalY + H)
                        Else
                            Op = BeginOp("resize", I) & Position(L - Items(Items(I).Owner).X, T - Items(Items(I).Owner).Y) & SizePair(W, H)
                        End If
                    Else
                        Op = BeginOp("move", I)
                        If P <> Items(I).Owner Then Op = BeginOp("reparent", I) & ",""parent"":" & Q(ParentId(P))
                        Op = Op & Position(L - Items(P).X, T - Items(P).Y)
                    End If
                    AddOp Batch, Op
                End If
            Next I
            Submit Batch
        End If
    End If
    Drag = ""
End Sub

Public Sub ExportName(ByVal Path As String)
    FileName = Path
End Sub
Public Sub Location(ByVal Proc As String, ByVal Line As Long)
    Status = Proc & "   Line " & Line & "   " & FileName
    If Dirty Then Status = "After save   " & Status
End Sub
Public Sub DidSave()
    If CloseAfterSave Then Send "quit"
    CloseAfterSave = False
End Sub
Public Sub Failed(ByVal Message As String)
    CloseAfterSave = False
    Status = Message
    Drag = ""
    NextName = ""
    RenameWarning = ""
End Sub
Public Sub Procedures(ByVal Names As String)
    StoredProcedures = Names
End Sub

Private Sub Popup(ByVal Kind As String, ByVal Text As String, ByVal X As Double, ByVal Y As Double, Optional ByVal Index As Long)
    If Len(Text) = 0 Then Exit Sub
    MenuKind = Kind
    Choices = Split(Text, "|")
    Choice = Index
    MenuCapacity = Small(UBound(Choices) + 1, Fix((WinH - 24) / 16.5))
    MenuFirst = Large(0, Choice - MenuCapacity + 1)
    MenuW = 178
    MenuH = MenuCapacity * 16.5 + 4.5
    MenuX = Large(0, Small(X, WinW - MenuW - 3))
    MenuY = Large(0, Small(Y, WinH - MenuH - 3))
End Sub
Public Sub DrawPopup()
    Dim List As New CalcFormsExtra.MenuList, I As Long
    If MenuKind = "swatches" Then
        PaintColors
        Exit Sub
    End If
    If IsDialog() Then
        PaintDialog
        Exit Sub
    End If
    StartBoard 2, "Menu", MenuW, MenuH, Face
    CurrentBoard.Controls.AddControl List, "Commands"
    List.Width = MenuW
    List.Height = MenuH
    List.Font.Name = "Segoe UI"
    List.Font.Size = 9
    For I = MenuFirst To MenuFirst + MenuCapacity - 1
        List.AddRow CStr(I), Replace(CStr(Choices(I)), "&", "&&")
    Next I
    List.ListIndex = Choice - MenuFirst
    DrawBoard
End Sub
Private Sub ShowMenu(ByVal Title As String, ByVal X As Double, ByVal Y As Double)
    Dim Entries As String, I As Long
    Select Case Title
        Case "Edit"
            Entries = "Undo|Redo|Cut|Copy|Paste|Delete|Select all"
        Case "Format"
            Entries = "Lefts|Centers|Rights|Tops|Middles|Bottoms|Align grid|Width|Height|Both|Fit|Size grid|Horizontal equal|Horizontal increase|Horizontal decrease|Horizontal remove|Vertical equal|Vertical increase|Vertical decrease|Vertical remove|Center X|Center Y|Arrange bottom|Arrange right|Group|Ungroup|Front|Back|Forward|Backward"
        Case "View"
            Entries = "Code|Tab order|Grid|Grid spacing|Zoom in|Zoom out|100%"
        Case "Page"
            Entries = "New|Delete page|Rename page|Move left|Move right"
        Case "Tools"
            Entries = Join(Tools, "|")
        Case "Properties"
            For I = 1 To FieldCount
                If Common(I) Then Entries = Entries & "|" & Fields(I).Key
            Next I
            Entries = Mid$(Entries, 2)
        Case "Objects"
            For I = 0 To Count
                Entries = Entries & "|" & Items(I).Id
            Next I
            Entries = Mid$(Entries, 2)
    End Select
    Popup Title, Entries, X, Y
End Sub
Private Function OwnerForInsert() As Long
    OwnerForInsert = Items(Ref).Owner
    If Container(Ref) Then OwnerForInsert = Ref
End Function
Private Sub StartField(ByVal Key As String, ByVal V As String)
    Editing = Key
    Draft = V
    ReplaceDraft = True
    Status = "Enter to apply, Escape to cancel"
End Sub
Private Function FieldNumber(ByVal Key As String) As Long
    Dim I As Long
    For I = 1 To FieldCount
        If Fields(I).Key = Key And Common(I) Then
            FieldNumber = I
            Exit Function
        End If
    Next I
End Function
Private Sub EditField(ByVal Key As String)
    Dim I As Long, V As String
    I = FieldNumber(Key)
    If I = 0 Then Exit Sub
    MenuField = Key
    V = Fields(I).Content
    If Key = "Font" Then
        OpenFont V
    ElseIf Fields(I).Kind = "bool" Then
        Popup "list", "True|False", RightPanel, 120
    ElseIf Fields(I).Choices <> "" Then
        Popup "list", Fields(I).Choices, RightPanel, 120
    ElseIf Right$(Key, 5) = "Color" Then
        OpenColors
    ElseIf Key = "Picture" Then
        Popup "picture", "Load picture...|Clear picture", RightPanel, 120
    Else
        StartField Key, V
    End If
End Sub

Private Sub ApplyField(ByVal Key As String, ByVal V As String)
    Dim I As Long, J As Long, T As String, Batch As String, Parts As Variant
    If Key = "Grid spacing" Then
        Parts = Split(V, ",")
        If UBound(Parts) = 1 Then
            If Val(Parts(0)) >= 2 And Val(Parts(0)) <= 60 And Val(Parts(1)) >= 2 And Val(Parts(1)) <= 60 Then
                GridX = Val(Parts(0))
                GridY = Val(Parts(1))
                Editing = ""
                Status = "Grid updated"
                Exit Sub
            End If
        End If
        Status = "Enter two spacings from 2 to 60"
        Exit Sub
    End If
    If Key = "Tab caption" Then
        Command BeginOp("rename_page", Ref) & ",""index"":" & N(Items(Ref).ActiveTab) & ",""caption"":" & Q(V) & "}"
        Exit Sub
    End If
    If Key = "Name" Then
        NextName = V
        Parts = Split(StoredProcedures & vbTab, vbTab)
        RenameWarning = ""
        For I = 0 To UBound(Parts)
            If LCase$(Left$(Parts(I), Len(Items(Ref).Id) + 1)) = LCase$(Items(Ref).Id & "_") Then RenameWarning = RenameWarning & " " & Parts(I)
        Next I
        Command BeginOp("rename", Ref) & ",""new"":" & Q(V) & "}"
        Exit Sub
    End If
    J = FieldNumber(Key)
    If J = 0 Then Exit Sub
    Select Case Fields(J).Kind
        Case "bool"
            T = LCase$(V)
        Case "number"
            If Not IsNumeric(V) Then
                Status = "Enter a number"
                Exit Sub
            End If
            T = N(CDbl(V))
        Case Else
            T = Q(V)
    End Select
    For I = 0 To Count
        If Items(I).Picked > 0 Or (I = 0 And Picks = 0) Then AddOp Batch, BeginOp("set", I) & ",""property"":" & Q(Key) & ",""value"":" & T
    Next I
    Submit Batch
End Sub

Private Sub ShowOrder(ByVal Build As Boolean)
    Dim P As Long, I As Long, J As Long, T As String
    If Build Then
        P = OwnerForInsert()
        TabOwner = ParentId(P)
        ReDim TabList(0 To Count)
        TabCount = 0
        TabPick = 0
        For I = 1 To Count
            If Items(I).Owner = P Then
                J = TabCount
                Do While J > 0
                    If Items(FindSite(TabList(J - 1))).TabNumber <= Items(I).TabNumber Then Exit Do
                    TabList(J) = TabList(J - 1)
                    J = J - 1
                Loop
                TabList(J) = Items(I).Id
                TabCount = TabCount + 1
            End If
        Next I
    End If
    If TabCount = 0 Then
        Status = "No controls in this container"
        Exit Sub
    End If
    OpenDialog "order"
End Sub
Private Sub ChooseOrder(ByVal Index As Long)
    Dim I As Long, J As Long, T As String
    If Index = TabCount + 2 Then
        MenuKind = ""
        For I = 0 To TabCount - 1
            T = T & "," & Q(TabList(I))
        Next I
        Command "{""op"":""tab_order"",""parent"":" & Q(TabOwner) & ",""names"":[" & Mid$(T, 2) & "]}"
        Exit Sub
    End If
    If Index < TabCount Then
        TabPick = Index
    Else
        J = TabPick - 1
        If Index = TabCount + 1 Then J = TabPick + 1
        If J >= 0 And J < TabCount Then
            T = TabList(J)
            TabList(J) = TabList(TabPick)
            TabList(TabPick) = T
            TabPick = J
        End If
    End If
    ShowOrder False
End Sub
Private Sub ChooseMenu(ByVal Index As Long)
    Dim K As String, V As String, Colors As Variant
    K = MenuKind
    MenuKind = ""
    If Index < 0 Or Index > UBound(Choices) Then Exit Sub
    V = CStr(Choices(Index))
    Select Case K
        Case "Tools"
            Tool = Index
            If Tool > 0 Then InsertTool OwnerForInsert(), GridX, 3 * GridY, 0, 0, 0
        Case "Objects"
            SelectNames V
        Case "Properties"
            EditField V
        Case "list"
            If InStr(V, " - ") > 0 Then V = Left$(V, InStr(V, " - ") - 1)
            ApplyField MenuField, V
        Case "convert"
            If Index = 0 Then PlacePicture "bmp" Else Status = "Cancelled"
        Case "picture"
            If Index = 0 Then Send "picture" Else ApplyField "Picture", ""
        Case "swatches"
            If Index < PaletteView.Count Then
                ApplyField MenuField, N(OleFromPalette(PaletteView.ColorOf(Index)))
            ElseIf Index = PaletteView.Count Then
                Popup "system", "Scroll bar|Desktop|Active title bar|Inactive title bar|Menu|Window|Window frame|Menu text|Window text|Title text|Active border|Inactive border|Application area|Highlight|Highlight text|Button face|Button shadow|Gray text|Button text|Inactive title text|Button highlight|Dark shadow|Light shadow|Info text|Info background", RightPanel, 100
            Else
                StartField MenuField, Fields(FieldNumber(MenuField)).Content
            End If
        Case "system"
            ApplyField MenuField, N(2147483648# + Index)
        Case "order"
            ChooseOrder Index
        Case "close"
            If Index = 1 Then Send "quit"
            If Index = 0 Then
                CloseAfterSave = True
                Send "save"
            End If
        Case Else
            Action V
    End Select
End Sub


Public Sub Action(ByVal Title As String)
    RunAction Title
End Sub

Private Sub EventCode(ByVal WithEvent As Boolean)
    Dim Control As String, EventName As String, Declaration As String
    Control = Items(Ref).Id
    If Ref = 0 Then Control = "UserForm"
    If WithEvent Then
        Select Case Items(Ref).Kind
            Case "TextBox", "ComboBox", "ScrollBar", "SpinButton", "MultiPage", "TabStrip"
                EventName = "Change"
            Case Else
                EventName = "Click"
        End Select
        Declaration = "Private Sub " & Control & "_" & EventName & "()"
    End If
    If Hosted Then
        Send "notify" & vbTab & "{""type"":""open_code"",""control"":" & Q(Control) & ",""event"":" & Q(EventName) & ",""declaration"":" & Q(Declaration) & "}"
    ElseIf WithEvent Then
        Command BeginOp("event", Ref) & "}"
        Send "locate" & vbTab & Control & "_" & EventName
    Else
        Status = "Open " & FileName & " in your code editor"
    End If
End Sub

Private Sub RunAction(ByVal Title As String)
    Dim I As Long, J As Long, P As Long, Batch As String, Op As String, T As String
    P = Items(Ref).Owner
    Select Case LCase$(Title)
        Case "save"
            Send "save"
        Case "undo", "redo"
            If (LCase$(Title) = "undo" And CursorIndex = 0) Or (LCase$(Title) = "redo" And CursorIndex = HistoryCount) Then
                If Dirty Then
                    Send "notify" & vbTab & "{""type"":""changed"",""changed"":true}"
                Else
                    Send "notify" & vbTab & "{""type"":""changed"",""changed"":false}"
                End If
                Exit Sub
            End If
            Command "{""op"":" & Q(LCase$(Title)) & "}"
        Case "copy", "cut"
            If Picks > 0 Then Send "copy" & vbTab & PickNames()
            If Title = "Cut" Then RunAction "Delete"
        Case "paste"
            Send "paste"
        Case "delete", "front", "back", "forward", "backward"
            For I = 1 To Count
                If Items(I).Picked > 0 Then
                    Op = BeginOp("delete", I)
                    If LCase$(Title) <> "delete" Then Op = BeginOp("order", I) & ",""direction"":" & Q(LCase$(Title))
                    AddOp Batch, Op
                End If
            Next I
            Submit Batch
        Case "select all"
            ClearPick
            For I = 1 To Count
                If Items(I).Owner = P Then ChooseSite I
            Next I
            SelectionChanged
        Case "group", "ungroup"
            If LCase$(Title) = "group" Then
                If Picks < 2 Then
                    Status = "Select at least two controls"
                    Exit Sub
                End If
                GroupId = GroupId + 1
                J = GroupId
            End If
            For I = 1 To Count
                If Items(I).Picked > 0 Then Items(I).Group = J
            Next I
            Status = Title
        Case "code"
            EventCode False
        Case "tab order"
            ShowOrder True
        Case "grid"
            ShowDots = Not ShowDots
        Case "grid spacing"
            StartField "Grid spacing", N(GridX) & "," & N(GridY)
        Case "zoom in"
            Zoom = Small(4, Zoom + 0.25)
        Case "zoom out"
            Zoom = Large(0.25, Zoom - 0.25)
        Case "100%"
            Zoom = 1
        Case "new", "delete page", "rename page", "move left", "move right"
            If Items(Ref).Kind <> "TabStrip" And Items(Ref).Kind <> "MultiPage" Then
                Status = "Select a MultiPage or TabStrip"
                Exit Sub
            End If
            I = Items(Ref).ActiveTab
            Select Case Title
                Case "New"
                    Command BeginOp("add_page", Ref) & "}"
                Case "Delete page"
                    Command BeginOp("delete_page", Ref) & ",""index"":" & N(I) & "}"
                Case "Rename page"
                    StartField "Tab caption", ""
                Case Else
                    J = I + 1
                    If Title = "Move left" Then J = I - 1
                    Command BeginOp("move_page", Ref) & ",""index"":" & N(I) & ",""to"":" & N(J) & "}"
            End Select
        Case Else
            FormatSelection LCase$(Title)
    End Select
End Sub

Private Sub MoveKey(ByVal Key As String, ByVal Shift As Long)
    Dim I As Long, DX As Double, DY As Double, Op As String, Batch As String
    DX = GridX
    DY = GridY
    If (Shift And 2) <> 0 Then
        DX = 0.75
        DY = 0.75
    End If
    Select Case Key
        Case "ArrowLeft"
            DX = -DX
            DY = 0
        Case "ArrowRight"
            DY = 0
        Case "ArrowUp"
            DX = 0
            DY = -DY
        Case "ArrowDown"
            DX = 0
    End Select
    For I = 0 To Count
        If Items(I).Picked > 0 Or (I = 0 And Picks = 0 And (Shift And 1) <> 0) Then
            With Items(I)
                If (Shift And 1) <> 0 Then
                    If I = 0 Then
                        Op = BeginOp("resize", I) & SizePair(.W + .LocalX + DX, .H + .LocalY + DY)
                    Else
                        Op = BeginOp("resize", I) & SizePair(.W + DX, .H + DY)
                    End If
                Else
                    Op = BeginOp("move", I) & Position(.LocalX + DX, .LocalY + DY)
                End If
            End With
            AddOp Batch, Op
        End If
    Next I
    Submit Batch
End Sub

Private Sub NextControl(ByVal Shift As Long)
    Dim I As Long, J As Long, Order() As Long, Total As Long, At As Long
    ReDim Order(0 To Count)
    For I = 1 To Count
        If Items(I).Shown Then
            J = Total
            Do While J > 0
                If Items(Order(J - 1)).TabNumber <= Items(I).TabNumber Then Exit Do
                Order(J) = Order(J - 1)
                J = J - 1
            Loop
            Order(J) = I
            Total = Total + 1
        End If
    Next I
    If Total = 0 Then Exit Sub
    At = -1
    For I = 0 To Total - 1
        If Order(I) = Ref Then At = I
    Next I
    If (Shift And 1) <> 0 Then
        If At < 0 Then At = 0
        At = (At + Total - 1) Mod Total
    Else
        At = (At + 1) Mod Total
    End If
    If (Shift And 2) = 0 Then ClearPick
    ChooseSite Order(At)
    SelectionChanged
End Sub
Private Sub KeyPress(ByVal Key As String, ByVal Shift As Long)
    Dim L As String, I As Long
    L = LCase$(Key)
    If IsDialog() Then
        DialogKey Key, Shift
        Exit Sub
    End If
    If MenuKind <> "" Then
        If MenuKind = "swatches" Then
            Select Case Key
                Case "ArrowLeft"
                    Choice = Large(0, Choice - 1)
                Case "ArrowRight"
                    Choice = Small(UBound(Choices), Choice + 1)
                Case "ArrowUp"
                    Choice = Large(0, Choice - 8)
                Case "ArrowDown"
                    Choice = Small(UBound(Choices), Choice + 8)
                Case "Home"
                    Choice = 0
                Case "End"
                    Choice = UBound(Choices)
                Case "Escape"
                    MenuKind = ""
                Case "Enter"
                    ChooseMenu Choice
            End Select
            If MenuKind = "swatches" Then Status = CStr(Choices(Choice))
            Exit Sub
        End If
        Select Case Key
            Case "Escape"
                MenuKind = ""
                Exit Sub
            Case "Enter"
                If MenuKind = "Objects" And (Shift And 2) <> 0 And Choice > 0 Then
                    MenuKind = ""
                    TogglePick Choice
                Else
                    ChooseMenu Choice
                End If
                Exit Sub
            Case "ArrowDown", "Tab"
                Choice = (Choice + 1) Mod (UBound(Choices) + 1)
            Case "ArrowUp"
                Choice = (Choice + UBound(Choices)) Mod (UBound(Choices) + 1)
            Case "Home"
                Choice = 0
            Case "End"
                Choice = UBound(Choices)
            Case Else
                For I = 1 To UBound(Choices) + 1
                    If LCase$(Left$(CStr(Choices((Choice + I) Mod (UBound(Choices) + 1))), 1)) = L Then
                        Choice = (Choice + I) Mod (UBound(Choices) + 1)
                        Exit For
                    End If
                Next I
        End Select
        MenuFirst = Small(MenuFirst, Choice)
        MenuFirst = Large(MenuFirst, Choice - MenuCapacity + 1)
        Exit Sub
    End If
    If Editing <> "" Then
        Select Case Key
            Case "Escape"
                Editing = ""
                Status = "Cancelled"
            Case "Enter", "Tab"
                ApplyField Editing, Draft
            Case "Delete", "Backspace"
                If ReplaceDraft Then Draft = ""
                ReplaceDraft = False
                If Key = "Backspace" And Len(Draft) > 0 Then Draft = Left$(Draft, Len(Draft) - 1)
            Case Else
                If (Shift And 2) <> 0 And L = "a" Then ReplaceDraft = True
                If (Shift And 2) <> 0 And L = "v" Then Send "paste"
        End Select
        Exit Sub
    End If
    If (Shift And 4) <> 0 Then
        Select Case L
            Case "e"
                ShowMenu "Edit", 280, 36
            Case "o"
                ShowMenu "Format", 333, 36
            Case "v"
                ShowMenu "View", 390, 36
            Case "p"
                ShowMenu "Page", 444, 36
            Case "b"
                ShowMenu "Objects", RightPanel, 98
            Case "t"
                ShowMenu "Tools", 12, 72
        End Select
        Exit Sub
    End If
    If (Shift And 2) <> 0 Then
        Select Case L
            Case "s"
                RunAction "Save"
            Case "z"
                If (Shift And 1) <> 0 Then RunAction "Redo" Else RunAction "Undo"
            Case "y"
                RunAction "Redo"
            Case "a"
                RunAction "Select all"
            Case "j"
                RunAction "Front"
            Case "k"
                RunAction "Back"
            Case "x"
                RunAction "Cut"
            Case "c"
                RunAction "Copy"
            Case "v"
                RunAction "Paste"
        End Select
    End If
    Select Case Key
        Case "F2"
            EditField "Name"
        Case "F4"
            ShowMenu "Properties", RightPanel, 98
        Case "F7"
            EventCode False
        Case "Enter"
            EventCode True
        Case "Delete"
            RunAction "Delete"
        Case "Escape"
            Tool = 0
            Sticky = False
            Drag = ""
            SelectNames ParentId(Items(Ref).Owner)
        Case "Tab"
            NextControl Shift
        Case "ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"
            MoveKey Key, Shift
    End Select
End Sub
Private Sub Press(ByVal X As Double, ByVal Y As Double, ByVal Shift As Long)
    Dim I As Long, K As String, S As String
    If MenuKind = "swatches" Then
        If X < MenuX Or Y < MenuY Or X > MenuX + MenuW Or Y > MenuY + MenuH Then
            MenuKind = ""
            Exit Sub
        End If
        I = PaletteView.PartAt(X - MenuX, Y - MenuY)
        If I = -3 Then I = PaletteView.Count
        If I = -4 Then I = PaletteView.Count + 1
        If I >= 0 Then ChooseMenu I
        Exit Sub
    End If
    If IsDialog() Then
        DialogClick X - MenuX, Y - MenuY
        Exit Sub
    End If
    If MenuKind <> "" Then
        If X < MenuX Or X > MenuX + MenuW Or Y < MenuY Or Y > MenuY + MenuH Then
            MenuKind = ""
        Else
            ChooseMenu MenuFirst + Fix((Y - MenuY - 2.25) / 16.5)
        End If
        Exit Sub
    End If
    If Editing <> "" Then
        ApplyField Editing, Draft
        Exit Sub
    End If
    If Y <= 40 Then
        If X > WinW - 110 Then
            If X < WinW - 84 Then
                RunAction "Zoom out"
            ElseIf X > WinW - 40 Then
                RunAction "Zoom in"
            Else
                RunAction "100%"
            End If
        ElseIf X >= 115.5 And X < 498.75 Then
            I = Fix((X - 115.5) / 54.75)
            If I < 3 Then RunAction CStr(Toolbar(I)) Else ShowMenu CStr(Toolbar(I)), 115.5 + I * 54.75, 36
        End If
    ElseIf X < 120 Then
        If Y >= 78.75 And Y < 78.75 + ToolHeight * 15 Then
            Tool = Fix((Y - 78.75) / ToolHeight)
            Sticky = False
            Status = CStr(Tools(Tool))
            If Tool > 0 Then Drag = "palette"
        End If
    ElseIf X >= RightPanel Then
        If Y >= 75 And Y < 98 Then
            ShowMenu "Objects", RightPanel, 98
        ElseIf Y >= 100 And Y <= 120 Then
            Categorized = X > RightPanel + 106
            FirstRow = 0
        ElseIf Y >= Grid.Top Then
            K = Grid.Pick(Y - Grid.Top)
            If Grid.CurrentEditor = "heading" And K <> "" Then
                S = "|" & K & "|"
                If InStr(Folded, S) > 0 Then Folded = Replace(Folded, S, "") Else Folded = Folded & S
            ElseIf K <> "" Then
                EditField K
            End If
        End If
    Else
        PressSurface (X - OriginX) / Zoom, (Y - OriginY) / Zoom, Shift
    End If
End Sub
Public Function InputEvent(ByVal Kind As String, ByVal X As Double, ByVal Y As Double, ByVal Shift As Long, ByVal Text As String) As String
    If ReadProblem <> "" Then
        If Kind = "close" Then Send "quit"
        Exit Function
    End If
    Dim OldX As Double, OldY As Double
    InputEvent = "all"
    Select Case Kind
        Case "down"
            Press X, Y, Shift
        Case "move", "up"
            If Drag = "" Then
                InputEvent = ""
            ElseIf Kind = "move" Then
                OldX = DeltaX
                OldY = DeltaY
                Track (X - OriginX) / Zoom, (Y - OriginY) / Zoom, Shift
                If OldX <> DeltaX Or OldY <> DeltaY Then InputEvent = "overlay"
            Else
                DropAt (X - OriginX) / Zoom, (Y - OriginY) / Zoom, Shift
            End If
        Case "double"
            Drag = ""
            If MenuKind <> "" Or Editing <> "" Then Exit Function
            If X < 120 And Tool > 0 Then
                Sticky = True
                Status = "Draw " & Tools(Tool) & " controls. Escape to finish"
            ElseIf X >= 120 And X < RightPanel And Y > 60 Then
                EventCode True
            Else
                Press X, Y, Shift
            End If
        Case "access"
            UseAccessible Text
        Case "context"
            ShowMenu "Edit", X, Y
        Case "key"
            If Text = "Control" Or Text = "Alt" Or Text = "Shift" Or Text = "Meta" Then InputEvent = "": Exit Function
            KeyPress Text, Shift
        Case "text", "paste"
            If MenuKind = "font" Then
                FontInput Text
            ElseIf Editing <> "" Then
                If ReplaceDraft Then Draft = ""
                ReplaceDraft = False
                Draft = Draft & Text
            ElseIf Kind = "paste" Then
                Send "clipboard" & vbTab & Q(ParentId(OwnerForInsert())) & vbTab & N(GridX) & vbTab & N(GridY) & vbTab & Text
            Else
                InputEvent = ""
            End If
        Case "wheel"
            If (Shift And 2) <> 0 Then
                If Val(Text) < 0 Then RunAction "Zoom in" Else RunAction "Zoom out"
            ElseIf X >= RightPanel Then
                FirstRow = Large(0, FirstRow + 3 * Sgn(Val(Text)))
            ElseIf (Shift And 1) <> 0 Then
                OriginX = OriginX - Val(Text)
            Else
                OriginY = OriginY - Val(Text)
            End If
        Case "close"
            If Dirty Then
                Popup "close", "Save|Discard changes|Cancel", WinW / 2 - 90, 90
            Else
                Send "quit"
            End If
    End Select
End Function

' Use the last selected control as the reference. Work in the common
' container's coordinates and submit the entire layout as one transaction.
Private Sub FormatSelection(ByVal Mode As String)
    Dim I As Long, J As Long, K As Long, P As Long, Index() As Long, Vertical As Boolean
    Dim A() As Double, B() As Double, Extent() As Double, Cross() As Double
    Dim Pitch As Double, Other As Double, Span As Double, High As Double
    Dim First As Double, Last As Double, Total As Double, Gap As Double, Cursor As Double
    Dim L As Double, T As Double, W As Double, H As Double, Batch As String, Factor As Double
    If Picks = 0 Then
        Status = "Select a control"
        Exit Sub
    End If
    Vertical = Left$(Mode, 9) = "vertical "
    Select Case Mode
        Case "tops", "middles", "bottoms", "height", "center y", "arrange right"
            Vertical = True
    End Select
    P = Items(Ref).Owner
    Span = Items(P).W
    High = Items(P).H
    Pitch = GridX
    Other = GridY
    If Vertical Then
        Span = Items(P).H
        High = Items(P).W
        Pitch = GridY
        Other = GridX
    End If
    ReDim Index(0 To Picks)
    ReDim A(0 To Count)
    ReDim B(0 To Count)
    ReDim Extent(0 To Count)
    ReDim Cross(0 To Count)
    First = 100000
    Last = -100000
    For I = 1 To Count
        If Items(I).Picked > 0 Then
            If Items(I).Owner <> P Then
                Status = "Select controls in one container"
                Exit Sub
            End If
            With Items(I)
                If Vertical Then
                    A(I) = .LocalY
                    B(I) = .LocalX
                    Extent(I) = .H
                    Cross(I) = .W
                Else
                    A(I) = .LocalX
                    B(I) = .LocalY
                    Extent(I) = .W
                    Cross(I) = .H
                End If
            End With
            First = Small(First, A(I))
            Last = Large(Last, A(I) + Extent(I))
            Total = Total + Extent(I)
            J = K
            Do While J > 0
                If A(Index(J - 1)) <= A(I) Then Exit Do
                Index(J) = Index(J - 1)
                J = J - 1
            Loop
            Index(J) = I
            K = K + 1
        End If
    Next I
    If K > 1 Then Gap = (Last - First - Total) / (K - 1)
    Cursor = First
    If Mode = "centers" Or Mode = "middles" Then Factor = 0.5
    If Mode = "rights" Or Mode = "bottoms" Then Factor = 1
    For J = 0 To K - 1
        I = Index(J)
        L = A(I)
        T = B(I)
        W = Extent(I)
        H = Cross(I)
        Select Case Mode
            Case "lefts", "centers", "rights", "tops", "middles", "bottoms"
                L = A(Ref) + Factor * (Extent(Ref) - W)
            Case "width", "height", "both"
                W = Extent(Ref)
                If Mode = "both" Then H = Cross(Ref)
            Case "fit"
                W = Len(Items(I).Title) * 5.25 + 16
                H = 20
            Case "align grid"
                L = Snap(L, Pitch, 0)
                T = Snap(T, Other, 0)
            Case "size grid"
                W = Large(Pitch, Snap(W, Pitch, 0))
                H = Large(Other, Snap(H, Other, 0))
            Case "arrange bottom", "arrange right"
                W = Extent(Ref)
                H = Cross(Ref)
                L = Span - (K - J) * (W + Pitch)
                T = High - H - Other
            Case "center x", "center y"
                L = L + (Span - First - Last) / 2
            Case "horizontal equal", "vertical equal", "horizontal remove", "vertical remove"
                L = Cursor
                Cursor = L + W
                If Right$(Mode, 5) = "equal" Then Cursor = Cursor + Gap
            Case "horizontal increase", "vertical increase"
                L = L + J * Pitch
            Case "horizontal decrease", "vertical decrease"
                L = L - J * Pitch
            Case Else
                Status = "Unknown format command"
                Exit Sub
        End Select
        If Vertical Then
            AddOp Batch, BeginOp("resize", I) & Position(T, L) & SizePair(H, W)
        Else
            AddOp Batch, BeginOp("resize", I) & Position(L, T) & SizePair(W, H)
        End If
    Next J
    Submit Batch
End Sub

' The host mirrors these names in its platform accessibility tree.
Public Function Accessible() As String
    Dim I As Long, S As String, Marked As String
    If ReadProblem <> "" Then
        Accessible = "error" & vbTab & "0" & vbTab & ReadProblem
        Exit Function
    End If
    If IsDialog() Then
        For I = 1 To PartCount
            If PartsList(I).Dialog = MenuKind And PartsList(I).Id <> "" Then S = S & "d" & I & vbTab & "0" & vbTab & PartsList(I).Id & " " & PartsList(I).Caption & vbLf
        Next I
    ElseIf MenuKind <> "" Then
        For I = 0 To UBound(Choices)
            S = S & "m" & I & vbTab & Abs(CInt(I = Choice)) & vbTab & Choices(I) & vbLf
        Next I
    Else
        For I = 0 To 6
            S = S & "b" & I & vbTab & "0" & vbTab & Toolbar(I) & vbLf
        Next I
        For I = 0 To 14
            S = S & "t" & I & vbTab & Abs(CInt(I = Tool)) & vbTab & Tools(I) & vbLf
        Next I
        For I = 0 To Count
            With Items(I)
                Marked = "0"
                If .Picked > 0 Or (I = 0 And Picks = 0) Then Marked = "1"
                If .Shown Then S = S & "s" & I & vbTab & Marked & vbTab & .Id & " " & .Kind & " " & N(.LocalX) & ", " & N(.LocalY) & vbLf
            End With
        Next I
        For I = 1 To FieldCount
            If Common(I) Then S = S & "p" & I & vbTab & "0" & vbTab & Fields(I).Key & " " & Replace(Fields(I).Content, vbLf, " ") & vbLf
        Next I
    End If
    Accessible = S
End Function
Private Sub UseAccessible(ByVal Id As String)
    Dim I As Long
    I = Val(Mid$(Id, 2))
    Select Case Left$(Id, 1)
        Case "d"
            DialogChoose PartsList(I).Id
        Case "b"
            Press 120 + 54.75 * I, 20, 0
        Case "t"
            Tool = I
        Case "m"
            ChooseMenu I
        Case "s"
            SelectNames Items(I).Id
        Case "p"
            EditField Fields(I).Key
    End Select
End Sub

Public Sub PickedPicture(ByVal IsPng As Boolean)
    If IsPng Then
        Status = "PNG needs conversion to BMP. Transparency will be lost."
        Popup "convert", "Convert to opaque BMP|Cancel", RightPanel, 120
    Else
        PlacePicture "original"
    End If
End Sub
Private Sub PlacePicture(ByVal Mode As String)
    Dim Targets As String
    Targets = PickNames()
    If Picks = 0 Then Targets = Items(0).Id
    Send "image" & vbTab & Mode & vbTab & Targets
End Sub

' These are the two trusted form resources, loaded at startup. The dialog
' follows the positions in the edited .frx for painting and hit testing.
Public Sub DialogPart(ByVal Dialog As String, ByVal Id As String, ByVal Kind As String, ByVal Caption As String, ByVal L As Double, ByVal T As Double, ByVal W As Double, ByVal H As Double)
    PartCount = PartCount + 1
    With PartsList(PartCount)
        .Dialog = Dialog
        .Id = Id
        .Kind = Kind
        .Caption = Caption
        .X = L
        .Y = T
        .W = W
        .H = H
    End With
End Sub
Private Function IsDialog() As Boolean
    IsDialog = MenuKind = "font" Or MenuKind = "order"
End Function
Private Sub OpenDialog(ByVal Id As String)
    Dim I As Long
    For I = 1 To PartCount
        With PartsList(I)
            If .Id = "" And .Dialog = Id Then
                MenuKind = Id
                MenuW = .W
                MenuH = .H
                MenuX = (WinW - MenuW) / 2
                MenuY = (WinH - MenuH) / 2
                Exit Sub
            End If
        End With
    Next I
End Sub
Private Sub OpenFont(ByVal Description As String)
    Dim Fields As Variant, I As Long
    Fields = Split(Description & "   ", " ")
    FontSize = CStr(Fields(0))
    Effects = Val(Fields(1))
    FontFamily = ""
    For I = 3 To UBound(Fields)
        FontFamily = FontFamily & " " & Fields(I)
    Next I
    FontFamily = Trim$(FontFamily)
    If FontSize = "" Then FontSize = "8.25"
    If FontFamily = "" Then FontFamily = "Tahoma"
    FocusPart = "Family"
    ReplaceDraft = True
    OpenDialog "font"
End Sub
Private Function FontBit(ByVal Id As String) As Long
    Select Case Id
        Case "Bold"
            FontBit = 1
        Case "Italic"
            FontBit = 2
        Case "Underline"
            FontBit = 4
        Case "Strike"
            FontBit = 8
    End Select
End Function
Private Sub PaintDialog()
    Dim I As Long, J As Long, C As MSForms.IOxControl, V As Object
    Dim List As MSForms.ListBox, T As String, F As MSForms.UserForm
    StartBoard 2, "Dialog", MenuW, MenuH, Shade
    Set F = CurrentBoard()
    For I = 1 To PartCount
        With PartsList(I)
            If .Dialog = MenuKind And .Id <> "" Then
                Set C = F.Controls.Add("Forms." & .Kind & ".1", .Id)
                Set V = C
                C.Core.Left = .X
                C.Core.Top = .Y
                C.Core.Width = .W
                C.Core.Height = .H
                Select Case .Kind
                    Case "ListBox"
                        Set List = C
                        List.IntegralHeight = False
                        List.Font.Size = 9
                        For J = 0 To TabCount - 1
                            List.AddItem N(J + 1) & "    " & TabList(J)
                        Next J
                        List.ListIndex = TabPick
                        List.TopIndex = Large(0, TabPick - 12)
                        OrderTop = Large(0, List.TopIndex)
                    Case "TextBox"
                        T = FontFamily
                        If .Id = "Points" Then T = FontSize
                        If .Id = FocusPart Then T = T & "|"
                        V.Text = T
                    Case Else
                        V.Caption = .Caption
                        If .Kind = "CheckBox" Then V.Value = (Effects And FontBit(.Id)) <> 0
                        If .Kind <> "CommandButton" Then
                            C.Core.BackColor = Shade
                            C.Core.ForeColor = Ink
                        End If
                        If .Id = "Heading" Then
                            V.Font.Bold = True
                            V.Font.Size = 11
                        End If
                End Select
            End If
        End With
    Next I
    DrawBoard
End Sub
Private Sub DialogChoose(ByVal Id As String)
    Dim Weight As String
    Select Case Id
        Case "Dismiss"
            MenuKind = ""
            Status = "Cancelled"
        Case "Accept"
            If MenuKind = "order" Then
                ChooseOrder TabCount + 2
            Else
                If Trim$(FontFamily) = "" Or Not IsNumeric(FontSize) Or Val(FontSize) < 1 Or Val(FontSize) > 999 Then
                    Status = "Enter a font name and a size from 1 to 999"
                    Exit Sub
                End If
                Weight = "400"
                If (Effects And 1) <> 0 Then Weight = "700"
                MenuKind = ""
                ApplyField "Font", N(Val(FontSize)) & " " & N(Effects) & " " & Weight & " " & Trim$(FontFamily)
            End If
        Case "MoveUp"
            ChooseOrder TabCount
        Case "MoveDown"
            ChooseOrder TabCount + 1
        Case "Family", "Points"
            FocusPart = Id
            ReplaceDraft = True
        Case Else
            Effects = Effects Xor FontBit(Id)
    End Select
End Sub
Private Sub DialogClick(ByVal X As Double, ByVal Y As Double)
    Dim I As Long
    For I = 1 To PartCount
        With PartsList(I)
            If .Dialog = MenuKind And .Id <> "" And X >= .X And X < .X + .W And Y >= .Y And Y < .Y + .H Then
                If .Id = "Order" Then
                    TabPick = Small(TabCount - 1, OrderTop + Large(0, Fix((Y - .Y - 2) / 10.5)))
                Else
                    DialogChoose .Id
                End If
                Exit Sub
            End If
        End With
    Next I
End Sub
Private Sub FontInput(ByVal T As String)
    If FocusPart = "Family" Then
        If ReplaceDraft Then FontFamily = ""
        FontFamily = FontFamily & T
    Else
        If ReplaceDraft Then FontSize = ""
        FontSize = FontSize & T
    End If
    ReplaceDraft = False
End Sub
Private Sub DialogKey(ByVal Key As String, ByVal Shift As Long)
    If Key = "Escape" Then
        DialogChoose "Dismiss"
    ElseIf Key = "Enter" Then
        DialogChoose "Accept"
    ElseIf MenuKind = "order" Then
        If Key = "ArrowUp" Then
            If Shift <> 0 Then DialogChoose "MoveUp" Else TabPick = Large(0, TabPick - 1)
        ElseIf Key = "ArrowDown" Then
            If Shift <> 0 Then DialogChoose "MoveDown" Else TabPick = Small(TabCount - 1, TabPick + 1)
        End If
    ElseIf Key = "Tab" Then
        If FocusPart = "Family" Then DialogChoose "Points" Else DialogChoose "Family"
    ElseIf Key = "Backspace" Then
        If FocusPart = "Family" Then
            If Len(FontFamily) > 0 Then FontFamily = Left$(FontFamily, Len(FontFamily) - 1)
        Else
            If Len(FontSize) > 0 Then FontSize = Left$(FontSize, Len(FontSize) - 1)
        End If
        ReplaceDraft = False
    ElseIf (Shift And 2) <> 0 Then
        Select Case LCase$(Key)
            Case "b"
                DialogChoose "Bold"
            Case "i"
                DialogChoose "Italic"
            Case "u"
                DialogChoose "Underline"
        End Select
    End If
End Sub

Private Function DisplayValue(ByVal Key As String, ByVal Content As String, ByVal Kind As String, ByVal Options As String) As String
    Dim A As Variant, I As Long, C As Double, Family As String
    DisplayValue = Content
    If Content = "" Then Exit Function
    If Kind = "number" Then DisplayValue = N(Round(Val(Content), 2))
    If Right$(Key, 5) = "Color" Then
        C = Val(Content)
        If C > 2147483647# Then C = C - 4294967296#
        DisplayValue = "&H" & Right$("00000000" & Hex$(CLng(C)), 8)
    ElseIf Key = "Font" Then
        A = Split(Content, " ")
        For I = 3 To UBound(A)
            Family = Family & " " & A(I)
        Next I
        DisplayValue = Trim$(Family) & ", " & A(0) & " pt"
    ElseIf Key = "Picture" And InStr(Content, "#") > 0 Then
        DisplayValue = Trim$(Left$(Content, InStr(Content, "#") - 1))
    ElseIf Options <> "" Then
        A = Split(Options, "|")
        For I = 0 To UBound(A)
            If Left$(A(I), Len(Content) + 3) = Content & " - " Then DisplayValue = A(I)
        Next I
    End If
End Function

' CalcFormsExtra palettes store RRGGBB. VBA persists OLE_COLOR as BBGGRR.
Private Function OleFromPalette(ByVal C As Long) As Long
    OleFromPalette = (C And 255&) * 65536& + (C And 65280&) + (C \ 65536&)
End Function

Private Sub OpenColors()
    Dim Texts As Collection, I As Long, Names As String
    ColorSpec = "Colors" & vbTab & "000000 Black" & vbTab & "FFFFFF White" & vbTab & "FF0000 Red" & vbTab & "008000 Green" & vbTab & "0000FF Blue" & vbTab & "FFFF00 Yellow" & vbTab & "00FFFF Cyan" & vbTab & "FF00FF Magenta"
    ColorSpec = ColorSpec & vbTab & "606060 Gray" & vbTab & "C0C0C0 Silver" & vbTab & "800000 Maroon" & vbTab & "008080 Teal" & vbTab & "000080 Navy" & vbTab & "FFC000 Gold" & vbTab & "FF8000 Orange" & vbTab & "800080 Purple"
    ColorSpec = ColorSpec & vbTab & "E7E6E6 Mist" & vbTab & "D9E1F2 Sky" & vbTab & "F8CBAD Peach" & vbTab & "C6E0B4 Mint" & vbTab & "BDD7EE Powder" & vbTab & "FFF2CC Ivory" & vbTab & "FCE4D6 Sand" & vbTab & "E4DFEC Lilac"
    Set PaletteView = New CalcFormsExtra.OxPaletteView
    PaletteView.Read ColorSpec
    Set Texts = PaletteView.LayOut(8, "", "System colors", "Custom value...")
    For I = 0 To PaletteView.Count - 1
        Names = Names & PaletteView.NameOf(I) & "|"
    Next I
    Popup "swatches", Names & "System colors|Custom value...", RightPanel, 130
    MenuW = PaletteView.Width
    MenuH = PaletteView.Height
    MenuY = Small(130, WinH - MenuH - 10)
End Sub
Private Sub PaintColors()
    Dim C As New CalcFormsExtra.ColorPalette
    StartBoard 2, "Colors", MenuW, MenuH, Face
    CurrentBoard.Controls.AddControl C, "Palette"
    C.Columns = 8
    C.Colors = ColorSpec
    C.AutomaticCaption = ""
    C.NoColorCaption = "System colors"
    C.MoreCaption = "Custom value..."
    C.Width = MenuW
    C.Height = MenuH
    If Choice < PaletteView.Count Then C.Value = Choice
    DrawBoard
End Sub

Public Sub ReadOnlyView(ByVal Reason As String)
    ReadProblem = Reason
End Sub
