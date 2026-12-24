Option Explicit

' Representative MSForms Tab object owned by a TabStrip Tabs collection.

Private mOwner As TabStrip
Private mIndex As Long
Private mCaption As String
Private mName As String
Private mVisible As Boolean
Private mEnabled As Boolean
Private mTag As String
Private mControlTipText As String
Private mAccelerator As String

Private Sub Class_Initialize()
    Set mOwner = Nothing
    mVisible = True
    mEnabled = True
End Sub

Public Sub Init(ByVal Owner As TabStrip, ByVal Index As Long, ByVal Caption As String)
    Set mOwner = Owner
    mIndex = Index
    mCaption = Caption
    mName = "Tab" & CStr(Index + 1)
End Sub

Friend Sub Dissolve()
    Set mOwner = Nothing
End Sub

Public Property Get Name() As String
    Name = mName
End Property
Public Property Let Name(ByVal Value As String)
    mName = Value
End Property

Public Property Get Index() As Long
    Index = mIndex
End Property

Public Sub SetIndex(ByVal Value As Long)
    mIndex = Value
End Sub

Public Property Get Caption() As String
    Caption = mCaption
End Property
Public Property Let Caption(ByVal Value As String)
    If mCaption <> Value Then
        mCaption = Value
        mOwner.NotifyTabChanged
    End If
End Property

Public Property Get Selected() As Boolean
    Selected = (mOwner.Value = mIndex)
End Property
Public Property Let Selected(ByVal Value As Boolean)
    If Value Then mOwner.Value = mIndex
End Property

Public Property Get Visible() As Boolean
    Visible = mVisible
End Property
Public Property Let Visible(ByVal Value As Boolean)
    If mVisible = Value Then Exit Property
    mVisible = Value
    mOwner.NotifyTabShown mIndex
End Property

Public Property Get Enabled() As Boolean
    Enabled = mEnabled
End Property
Public Property Let Enabled(ByVal Value As Boolean)
    mEnabled = Value
    mOwner.NotifyTabChanged
End Property

Public Property Get Tag() As String
    Tag = mTag
End Property
Public Property Let Tag(ByVal Value As String)
    mTag = Value
End Property

Public Property Get ControlTipText() As String
    ControlTipText = mControlTipText
End Property
Public Property Let ControlTipText(ByVal Value As String)
    mControlTipText = Value
End Property

Public Property Get Accelerator() As String
    Accelerator = mAccelerator
End Property
Public Property Let Accelerator(ByVal Value As String)
    mAccelerator = Left$(Value, 1)
End Property
