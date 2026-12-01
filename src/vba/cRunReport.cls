VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cRunReport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' cRunReport: Stateful Batch & Pipeline Execution Report
' ==============================================================================
' Tracks successes, warnings, and errors across multi-step batch operations
' (e.g., ApplyBatchStylesFromTable, ExportSplitPDF) and exports structured
' execution logs to cDataFrame or Excel worksheets.
' ==============================================================================

Private mOperationName As String
Private mStartedAt As Date
Private mTotalProcessed As Long
Private mSucceededCount As Long
Private mWarningCount As Long
Private mErrorCount As Long
Private mEntries As Collection

Private Sub Class_Initialize()
    mOperationName = "Run"
    mStartedAt = Now
    Set mEntries = New Collection
End Sub

Public Property Get OperationName() As String
    OperationName = mOperationName
End Property

Public Property Get StartedAt() As Date
    StartedAt = mStartedAt
End Property

Public Property Get TotalProcessed() As Long
    TotalProcessed = mTotalProcessed
End Property

Public Property Get SucceededCount() As Long
    SucceededCount = mSucceededCount
End Property

Public Property Get WarningCount() As Long
    WarningCount = mWarningCount
End Property

Public Property Get ErrorCount() As Long
    ErrorCount = mErrorCount
End Property

Public Property Get HasErrors() As Boolean
    HasErrors = (mErrorCount > 0&)
End Property

Public Property Get HasWarnings() As Boolean
    HasWarnings = (mWarningCount > 0&)
End Property

Public Property Get IsClean() As Boolean
    IsClean = (mErrorCount = 0& And mWarningCount = 0&)
End Property

Public Function StartRun(ByVal OpName As String) As cRunReport
    mOperationName = OpName
    mStartedAt = Now
    mTotalProcessed = 0&
    mSucceededCount = 0&
    mWarningCount = 0&
    mErrorCount = 0&
    Set mEntries = New Collection
    Set StartRun = Me
End Function

Public Sub RecordSuccess(Optional ByVal TargetName As String = "", _
                         Optional ByVal Detail As String = "")
    mTotalProcessed = mTotalProcessed + 1&
    mSucceededCount = mSucceededCount + 1&
    AppendEntry "OK", TargetName, 0&, 0&, Detail
End Sub

Public Sub AddWarning(ByVal TargetName As String, _
                      ByVal Message As String, _
                      Optional ByVal RowRef As Long = 0&)
    mTotalProcessed = mTotalProcessed + 1&
    mWarningCount = mWarningCount + 1&
    AppendEntry "WARN", TargetName, RowRef, 0&, Message
End Sub

Public Sub AddError(ByVal TargetName As String, _
                    ByVal ErrNumber As Long, _
                    ByVal Message As String, _
                    Optional ByVal RowRef As Long = 0&)
    mTotalProcessed = mTotalProcessed + 1&
    mErrorCount = mErrorCount + 1&
    AppendEntry "ERROR", TargetName, RowRef, ErrNumber, Message
End Sub

Public Function Summary() As String
    Summary = "[" & mOperationName & "] Processed=" & CStr(mTotalProcessed) & _
              ", OK=" & CStr(mSucceededCount) & _
              ", Warn=" & CStr(mWarningCount) & _
              ", Err=" & CStr(mErrorCount)
End Function

Public Function ToDataFrame() As cDataFrame
    Dim df As New cDataFrame
    df.AddColumn "Timestamp"
    df.AddColumn "Level"
    df.AddColumn "Target"
    df.AddColumn "RowRef"
    df.AddColumn "ErrCode"
    df.AddColumn "Message"

    Dim entry As Variant
    Dim vTs As Date, vLvl As String, vTgt As String
    Dim vRow As Long, vErr As Long, vMsg As String
    For Each entry In mEntries
        vTs = CDate(entry(0))
        vLvl = CStr(entry(1))
        vTgt = CStr(entry(2))
        vRow = CLng(entry(3))
        vErr = CLng(entry(4))
        vMsg = CStr(entry(5))
        df.AddRow vTs, vLvl, vTgt, vRow, vErr, vMsg
    Next entry

    Set ToDataFrame = df
End Function

Public Function ToLogSheet(ByVal TargetWs As Object, _
                           Optional ByVal TopLeftCell As String = "A1") As Object
    If TargetWs Is Nothing Then
        Err.Raise 91, "cRunReport.ToLogSheet", "TargetWs cannot be Nothing."
    End If

    Dim df As cDataFrame
    Set df = Me.ToDataFrame()

    Dim topCell As Object
    Set topCell = TargetWs.Range(TopLeftCell)
    df.ToRange topCell, IncludeHeaders:=True

    Set ToLogSheet = topCell.Resize(df.RowCount + 1&, df.ColumnCount)
End Function

Private Sub AppendEntry(ByVal Level As String, _
                        ByVal TargetName As String, _
                        ByVal RowRef As Long, _
                        ByVal ErrCode As Long, _
                        ByVal Message As String)
    mEntries.Add Array(Now, Level, TargetName, RowRef, ErrCode, Message)
End Sub
