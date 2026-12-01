Attribute VB_Name = "mSafeGuard"
Option Explicit

' ==============================================================================
' Module: mSafeGuard
' Description: Stateless guard helpers for safe Variant conversion and array
'              inspection without Type Mismatch (Error 13) or Subscript Out of
'              Range (Error 9) crashes on Error/Null/Empty/unallocated values.
' ==============================================================================

Public Function SafeStr(ByVal V As Variant, Optional ByVal DefaultVal As String = "") As String
    If IsEmpty(V) Or IsNull(V) Or IsError(V) Then
        SafeStr = DefaultVal
    Else
        On Error Resume Next
        SafeStr = CStr(V)
        If Err.Number <> 0 Then
            SafeStr = DefaultVal
            Err.Clear
        End If
        On Error GoTo 0
    End If
End Function

Public Function SafeLng(ByVal V As Variant, Optional ByVal DefaultVal As Long = 0&) As Long
    If IsError(V) Or IsNull(V) Or IsEmpty(V) Then
        SafeLng = DefaultVal
    ElseIf IsNumeric(V) Then
        On Error Resume Next
        SafeLng = CLng(V)
        If Err.Number <> 0 Then
            SafeLng = DefaultVal
            Err.Clear
        End If
        On Error GoTo 0
    Else
        SafeLng = DefaultVal
    End If
End Function

Public Function SafeDbl(ByVal V As Variant, Optional ByVal DefaultVal As Double = 0#) As Double
    If IsError(V) Or IsNull(V) Or IsEmpty(V) Then
        SafeDbl = DefaultVal
    ElseIf IsNumeric(V) Then
        On Error Resume Next
        SafeDbl = CDbl(V)
        If Err.Number <> 0 Then
            SafeDbl = DefaultVal
            Err.Clear
        End If
        On Error GoTo 0
    Else
        SafeDbl = DefaultVal
    End If
End Function

Public Function SafeBool(ByVal V As Variant, Optional ByVal DefaultVal As Boolean = False) As Boolean
    If IsError(V) Or IsNull(V) Or IsEmpty(V) Then
        SafeBool = DefaultVal
        Exit Function
    End If
    If VarType(V) = vbBoolean Then
        SafeBool = CBool(V)
        Exit Function
    End If
    If IsNumeric(V) Then
        On Error Resume Next
        SafeBool = (CDbl(V) <> 0#)
        If Err.Number <> 0 Then
            SafeBool = DefaultVal
            Err.Clear
        End If
        On Error GoTo 0
        Exit Function
    End If

    Dim s As String
    s = UCase$(Trim$(SafeStr(V)))
    Select Case s
        Case "TRUE", "YES", "Y", "1"
            SafeBool = True
        Case "FALSE", "NO", "N", "0"
            SafeBool = False
        Case Else
            SafeBool = DefaultVal
    End Select
End Function

Public Function SafeDate(ByVal V As Variant, Optional ByVal DefaultVal As Variant = Empty) As Variant
    If IsError(V) Or IsNull(V) Or IsEmpty(V) Then
        SafeDate = DefaultVal
    ElseIf IsDate(V) Then
        On Error Resume Next
        SafeDate = CDate(V)
        If Err.Number <> 0 Then
            SafeDate = DefaultVal
            Err.Clear
        End If
        On Error GoTo 0
    Else
        SafeDate = DefaultVal
    End If
End Function

Public Function IsArrayAllocated(ByRef Arr As Variant) As Boolean
    If Not IsArray(Arr) Then
        IsArrayAllocated = False
        Exit Function
    End If
    On Error Resume Next
    Dim lb As Long, ub As Long
    lb = LBound(Arr, 1)
    ub = UBound(Arr, 1)
    If Err.Number = 0 Then
        IsArrayAllocated = (lb <= ub)
    Else
        IsArrayAllocated = False
        Err.Clear
    End If
    On Error GoTo 0
End Function

Public Function SafeArrayDimCount(ByRef Arr As Variant) As Long
    If Not IsArrayAllocated(Arr) Then
        SafeArrayDimCount = 0&
        Exit Function
    End If
    Dim d As Long, tmp As Long
    d = 0&
    On Error Resume Next
    Do
        d = d + 1&
        tmp = UBound(Arr, d)
    Loop While Err.Number = 0
    Err.Clear
    On Error GoTo 0
    SafeArrayDimCount = d - 1&
End Function
