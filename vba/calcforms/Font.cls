Option Explicit

' FM20 Font (the stdole font shape every MSForms control returns from its Font property):
' Name, Size (Currency), Bold, Italic, Underline, Strikethrough, Weight, Charset. A control
' owns one; a write that changes a value tells the owner. Writing the value a property already
' holds is quiet (native: no layout effect). The default is the MSForms default, Tahoma 8.25.

Private mName As String
Private mSize As Currency
Private mBold As Boolean
Private mItalic As Boolean
Private mUnderline As Boolean
Private mStrikethrough As Boolean
Private mWeight As Integer
Private mCharset As Integer
Private mOwner As OxControlCore
Private mOfForm As Boolean

Private Sub Class_Initialize()
    Set mOwner = Nothing
    mName = "Tahoma"
    mSize = 8.25
    mBold = False
    mItalic = False
    mUnderline = False
    mStrikethrough = False
    mWeight = 400
    mCharset = 0
End Sub

' Called by the owning control's core when it creates the control's Font.
Friend Sub Attach(ByVal Owner As OxControlCore)
    Set mOwner = Owner
End Sub

' A form's own Font holds what a screen font has: whole pixels at 96 dpi, the weights 400 and 700, and
' no default character set (native, round 14).
Friend Sub HoldAsForm()
    mOfForm = True
End Sub

' Whether it is the font that every new control has by itself.
Friend Property Get IsPlain() As Boolean
    IsPlain = mName = "Tahoma" And mSize = 8.25 And mWeight = 400 And Not (mItalic Or mUnderline Or mStrikethrough)
End Property

Private Sub Match()
    If Not mOfForm Then Exit Sub
    mSize = CLng(mSize / 0.75) * 0.75
    If mWeight >= 600 Then mWeight = 700 Else mWeight = 400
    If mCharset = 1 Then mCharset = 0
End Sub

' Bring the object up to date with the core's font state without telling the owner (the core
' keeps the name and size; the control may also have been sized through Core.FontSize).
Friend Sub Sync(ByVal NewName As String, ByVal NewSize As Single)
    mName = NewName
    mSize = NewSize
End Sub

Public Property Get Name() As String
    Name = mName
End Property
Attribute Name.VB_UserMemId = 0
Public Property Let Name(ByVal Value As String)
    If mName = Value Then Exit Property
    mName = Value
    Changed
End Property

Public Property Get Size() As Currency
    Size = mSize
End Property
Public Property Let Size(ByVal Value As Currency)
    If Value < 0 Or (mOfForm And Value = 0) Then Err.Raise 380, "Font", "Could not set the Size property. Invalid property value"
    If mSize = Value Then Exit Property
    mSize = Value
    Changed
End Property

Public Property Get Bold() As Boolean
    Bold = mBold
End Property
Public Property Let Bold(ByVal Value As Boolean)
    If mBold = Value Then Exit Property
    mBold = Value
    If Value Then mWeight = 700 Else mWeight = 400
    Changed
End Property

Public Property Get Italic() As Boolean
    Italic = mItalic
End Property
Public Property Let Italic(ByVal Value As Boolean)
    If mItalic = Value Then Exit Property
    mItalic = Value
    Changed
End Property

Public Property Get Underline() As Boolean
    Underline = mUnderline
End Property
Public Property Let Underline(ByVal Value As Boolean)
    If mUnderline = Value Then Exit Property
    mUnderline = Value
    Changed
End Property

Public Property Get Strikethrough() As Boolean
    Strikethrough = mStrikethrough
End Property
Public Property Let Strikethrough(ByVal Value As Boolean)
    If mStrikethrough = Value Then Exit Property
    mStrikethrough = Value
    Changed
End Property

Public Property Get Weight() As Integer
    Weight = mWeight
End Property
Public Property Let Weight(ByVal Value As Integer)
    If Value < 0 Or Value > 1000 Then Err.Raise 380, "Font", "Could not set the Weight property. Invalid property value"
    If mWeight = Value Then Exit Property
    mWeight = Value
    mBold = (Value >= 600)
    Changed
End Property

Public Property Get Charset() As Integer
    Charset = mCharset
End Property
Public Property Let Charset(ByVal Value As Integer)
    If Value < 0 Or Value > 255 Then Err.Raise 380, "Font", "Could not set the Charset property. Invalid property value"
    If mCharset = Value Then Exit Property
    mCharset = Value
    Changed
End Property

' Copy every value from another Font (Set Control.Font = Other) and tell the owner once.
Friend Sub Assign(ByVal Source As Font)
    mName = Source.Name
    mSize = Source.Size
    mBold = Source.Bold
    mItalic = Source.Italic
    mUnderline = Source.Underline
    mStrikethrough = Source.Strikethrough
    mWeight = Source.Weight
    mCharset = Source.Charset
    Changed
End Sub

Private Sub Changed()
    Match
    If Not mOwner Is Nothing Then mOwner.NoteFontChanged Me
End Sub
