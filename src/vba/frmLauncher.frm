VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmLauncher 
   Caption         =   "Table Styler & Report Launcher"
   ClientHeight    =   4800
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   7200
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmLauncher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' UserForm: frmLauncher (Pure-Text Option 2 - Zero .frx Binary)
' Description: Dynamic DPI-aware launcher wired to cTableStyler & cRunReport.
'              All controls are constructed at runtime via Me.Controls.Add and
'              scaled/clamped via mDpiHelper.
' ==============================================================================

Private Const BASE_FORM_W As Double = 360#
Private Const BASE_FORM_H As Double = 260#

Private mHandlers As Collection
Private mRunReport As cRunReport
Private mControlsBuilt As Boolean

Private mLblTitle As MSForms.Label
Private mLblTable As MSForms.Label
Private mCmbTable As MSForms.ComboBox
Private mLblTheme As MSForms.Label
Private mCmbTheme As MSForms.ComboBox
Private mLblOutFolder As MSForms.Label
Private mTxtOutFolder As MSForms.TextBox
Private mBtnApplyStyle As MSForms.CommandButton
Private mBtnRefresh As MSForms.CommandButton
Private mBtnClose As MSForms.CommandButton
Private mLblStatus As MSForms.Label

Private Sub UserForm_Initialize()
    Set mRunReport = New cRunReport
    mRunReport.StartRun "Launcher"
    BuildDynamicControls
    PopulateTables
    PopulateThemes
    RebuildLayout -1#
End Sub

Private Sub UserForm_Terminate()
    Set mHandlers = Nothing
    Set mRunReport = Nothing
End Sub

Private Sub BuildDynamicControls()
    If mControlsBuilt Then Exit Sub

    Set mHandlers = New Collection

    Set mLblTitle = Me.Controls.Add("Forms.Label.1", "lblTitle", True)
    With mLblTitle
        .Caption = "Table Styler & Report Launcher"
        .Font.Name = "Segoe UI"
        .Font.Bold = True
    End With

    Set mLblTable = Me.Controls.Add("Forms.Label.1", "lblTable", True)
    With mLblTable
        .Caption = "Target Table:"
        .Font.Name = "Segoe UI"
    End With

    Set mCmbTable = Me.Controls.Add("Forms.ComboBox.1", "cmbTable", True)
    With mCmbTable
        .Style = fmStyleDropDownList
        .Font.Name = "Segoe UI"
    End With

    Set mLblTheme = Me.Controls.Add("Forms.Label.1", "lblTheme", True)
    With mLblTheme
        .Caption = "Theme:"
        .Font.Name = "Segoe UI"
    End With

    Set mCmbTheme = Me.Controls.Add("Forms.ComboBox.1", "cmbTheme", True)
    With mCmbTheme
        .Style = fmStyleDropDownList
        .Font.Name = "Segoe UI"
    End With

    Set mLblOutFolder = Me.Controls.Add("Forms.Label.1", "lblOutFolder", True)
    With mLblOutFolder
        .Caption = "Output Folder:"
        .Font.Name = "Segoe UI"
    End With

    Set mTxtOutFolder = Me.Controls.Add("Forms.TextBox.1", "txtOutFolder", True)
    With mTxtOutFolder
        .Text = Environ$("TEMP")
        .Font.Name = "Segoe UI"
    End With

    Set mBtnApplyStyle = Me.Controls.Add("Forms.CommandButton.1", "btnApplyStyle", True)
    With mBtnApplyStyle
        .Caption = "Apply Style"
        .Font.Name = "Segoe UI"
        .Font.Bold = True
    End With
    RegisterButton mBtnApplyStyle, "APPLY_STYLE"

    Set mBtnRefresh = Me.Controls.Add("Forms.CommandButton.1", "btnRefresh", True)
    With mBtnRefresh
        .Caption = "Refresh"
        .Font.Name = "Segoe UI"
    End With
    RegisterButton mBtnRefresh, "REFRESH"

    Set mBtnClose = Me.Controls.Add("Forms.CommandButton.1", "btnClose", True)
    With mBtnClose
        .Caption = "Close"
        .Font.Name = "Segoe UI"
    End With
    RegisterButton mBtnClose, "CLOSE"

    Set mLblStatus = Me.Controls.Add("Forms.Label.1", "lblStatus", True)
    With mLblStatus
        .Caption = "Ready"
        .Font.Name = "Segoe UI"
        .WordWrap = True
    End With

    mControlsBuilt = True
End Sub

Private Sub RegisterButton(ByVal BtnCtrl As Object, ByVal ActionKey As String)
    Dim h As New cFormControlHandler
    h.Init Me, BtnCtrl, ActionKey
    mHandlers.Add h
End Sub

Private Sub PopulateTables()
    If mCmbTable Is Nothing Then Exit Sub
    mCmbTable.Clear

    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Set wb = ThisWorkbook
    If wb Is Nothing Then Exit Sub

    Dim ws As Object
    Dim lo As Object
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            mCmbTable.AddItem lo.Name
        Next lo
    Next ws

    If mCmbTable.ListCount > 0 Then
        mCmbTable.ListIndex = 0
    End If
End Sub

Private Sub PopulateThemes()
    If mCmbTheme Is Nothing Then Exit Sub
    mCmbTheme.Clear
    mCmbTheme.AddItem "NAVY"
    mCmbTheme.AddItem "EMERALD"
    mCmbTheme.AddItem "SLATE"
    mCmbTheme.AddItem "CRIMSON"
    mCmbTheme.AddItem "CORPORATE_BLUE"
    mCmbTheme.ListIndex = 0
End Sub

Public Sub RebuildLayout(Optional ByVal CustomScale As Double = -1#)
    If Not mControlsBuilt Then BuildDynamicControls

    Dim s As Double
    If CustomScale > 0# Then
        s = CustomScale
    Else
        s = mDpiHelper.GetDpiScaleFactor()
    End If

    Me.Width = mDpiHelper.ScalePt(BASE_FORM_W, s)
    Me.Height = mDpiHelper.ScalePt(BASE_FORM_H, s)

    ApplyRect mLblTitle, 16#, 12#, 320#, 22#, 12#, s
    ApplyRect mLblTable, 16#, 44#, 90#, 18#, 9.5, s
    ApplyRect mCmbTable, 112#, 42#, 224#, 20#, 9.5, s
    ApplyRect mLblTheme, 16#, 74#, 90#, 18#, 9.5, s
    ApplyRect mCmbTheme, 112#, 72#, 224#, 20#, 9.5, s
    ApplyRect mLblOutFolder, 16#, 104#, 90#, 18#, 9.5, s
    ApplyRect mTxtOutFolder, 112#, 102#, 224#, 20#, 9.5, s

    ApplyRect mBtnApplyStyle, 16#, 140#, 110#, 26#, 9.5, s
    ApplyRect mBtnRefresh, 134#, 140#, 96#, 26#, 9.5, s
    ApplyRect mBtnClose, 238#, 140#, 98#, 26#, 9.5, s

    ApplyRect mLblStatus, 16#, 178#, 320#, 42#, 9#, s

    mDpiHelper.ClampFormDimensions Me
End Sub

Private Sub ApplyRect(ByVal Ctrl As Object, _
                      ByVal BaseLeft As Double, _
                      ByVal BaseTop As Double, _
                      ByVal BaseWidth As Double, _
                      ByVal BaseHeight As Double, _
                      ByVal BaseFontSize As Double, _
                      ByVal ScaleFactor As Double)
    If Ctrl Is Nothing Then Exit Sub
    On Error Resume Next
    Ctrl.Left = mDpiHelper.ScalePt(BaseLeft, ScaleFactor)
    Ctrl.Top = mDpiHelper.ScalePt(BaseTop, ScaleFactor)
    Ctrl.Width = mDpiHelper.ScalePt(BaseWidth, ScaleFactor)
    Ctrl.Height = mDpiHelper.ScalePt(BaseHeight, ScaleFactor)
    Ctrl.Font.Size = mDpiHelper.ScalePt(BaseFontSize, ScaleFactor)
    On Error GoTo 0
End Sub

Public Sub ExecuteAction(ByVal ActionKey As String)
    If mRunReport Is Nothing Then
        Set mRunReport = New cRunReport
        mRunReport.StartRun "Launcher"
    End If

    Select Case UCase$(Trim$(ActionKey))
        Case "APPLY_STYLE"
            HandleApplyStyle
        Case "REFRESH"
            PopulateTables
            If Not mLblStatus Is Nothing Then
                mLblStatus.Caption = "Refreshed (" & CStr(mCmbTable.ListCount) & " tables)"
            End If
        Case "CLOSE"
            Unload Me
    End Select
End Sub

Private Sub HandleApplyStyle()
    On Error GoTo ErrHandler

    Dim tblName As String
    Dim themeName As String
    tblName = Trim$(CStr(mCmbTable.Value))
    themeName = Trim$(CStr(mCmbTheme.Value))
    If Len(themeName) = 0 Then themeName = "NAVY"

    If Len(tblName) = 0 Then
        mRunReport.AddError "Launcher", 5&, "No table selected."
        mLblStatus.Caption = mRunReport.Summary()
        Exit Sub
    End If

    Dim lo As Object
    Set lo = FindListObjectByName(tblName)
    If lo Is Nothing Then
        mRunReport.AddError tblName, 91&, "ListObject not found: " & tblName
        mLblStatus.Caption = mRunReport.Summary()
        Exit Sub
    End If

    Dim styler As New cTableStyler
    styler.AttachListObject(lo).ApplyTheme(themeName).AutoFitWithLimits

    mRunReport.RecordSuccess tblName, "Theme=" & themeName
    mLblStatus.Caption = mRunReport.Summary()
    Exit Sub

ErrHandler:
    mRunReport.AddError tblName, Err.Number, Err.Description
    If Not mLblStatus Is Nothing Then
        mLblStatus.Caption = mRunReport.Summary()
    End If
End Sub

Private Function FindListObjectByName(ByVal TableName As String) As Object
    Dim wb As Object
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Set wb = ThisWorkbook
    If wb Is Nothing Then Exit Function

    Dim ws As Object
    Dim lo As Object
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, TableName, vbTextCompare) = 0 Then
                Set FindListObjectByName = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function
