Attribute VB_Name = "mPipeline"
Option Explicit

' ==============================================================================
' Module: mPipeline
' Purpose: Table-driven end-to-end ETL, formula, styling, and reporting pipeline.
' ==============================================================================

Public Function RunPipeline(ByVal StepsConfig As Variant, _
                            Optional ByVal InitialDf As cDataFrame = Nothing, _
                            Optional ByVal TargetWorkbook As Object = Nothing, _
                            Optional ByVal Report As cRunReport = Nothing) As cDataFrame
    Dim targetWb As Object
    If TargetWorkbook Is Nothing Then
        Set targetWb = ThisWorkbook
    Else
        Set targetWb = TargetWorkbook
    End If

    Dim rpt As cRunReport
    If Report Is Nothing Then
        Set rpt = New cRunReport
        rpt.StartRun "Pipeline"
    Else
        Set rpt = Report
    End If

    Dim cfgDf As cDataFrame
    Set cfgDf = ResolveConfigDf(StepsConfig, targetWb)
    If cfgDf Is Nothing Or cfgDf.RowCount = 0 Then
        Set RunPipeline = InitialDf
        Exit Function
    End If

    Dim colStep As String, colTarget As String
    Dim colP1 As String, colP2 As String, colP3 As String, colEnabled As String
    colStep = FindConfigColumn(cfgDf, Array("Step", "Action", "RuleType"))
    colTarget = FindConfigColumn(cfgDf, Array("Target", "TargetCol", "TargetRange"))
    colP1 = FindConfigColumn(cfgDf, Array("Param1", "Parameter1", "Arg1"))
    colP2 = FindConfigColumn(cfgDf, Array("Param2", "Parameter2", "Arg2"))
    colP3 = FindConfigColumn(cfgDf, Array("Param3", "Parameter3", "Arg3"))
    colEnabled = FindConfigColumn(cfgDf, Array("Enabled", "Active", "IsEnabled"))

    If Len(colStep) = 0 Then
        Err.Raise 5, "mPipeline.RunPipeline", "StepsConfig must contain a Step, Action, or RuleType column."
    End If

    Dim df As cDataFrame
    Set df = InitialDf
    Dim activeLo As Object
    Dim activeRange As Object

    Dim r As Long
    For r = 1 To cfgDf.RowCount
        If Len(colEnabled) > 0 Then
            If Not ParseBool(cfgDf.Item(r, colEnabled), True) Then
                GoTo NextStep
            End If
        End If

        Dim stepName As String
        stepName = UCase$(Trim$(SafeStr(cfgDf.Item(r, colStep))))
        If Len(stepName) = 0 Then GoTo NextStep

        Dim targetStr As String
        targetStr = ""
        If Len(colTarget) > 0 Then targetStr = Trim$(SafeStr(cfgDf.Item(r, colTarget)))

        Dim p1Raw As Variant, p2Raw As Variant, p3Raw As Variant
        p1Raw = Empty: p2Raw = Empty: p3Raw = Empty
        If Len(colP1) > 0 Then p1Raw = cfgDf.Item(r, colP1)
        If Len(colP2) > 0 Then p2Raw = cfgDf.Item(r, colP2)
        If Len(colP3) > 0 Then p3Raw = cfgDf.Item(r, colP3)

        Dim p1Str As String, p2Str As String, p3Str As String
        p1Str = Trim$(SafeStr(p1Raw))
        p2Str = Trim$(SafeStr(p2Raw))
        p3Str = Trim$(SafeStr(p3Raw))

        On Error GoTo StepError
        Select Case stepName
            Case "LOAD_RANGE"
                Dim srcRng As Object
                Set srcRng = ResolveRange(targetWb, targetStr)
                Dim hasHdrs As Boolean
                hasHdrs = ParseBool(p1Raw, True)
                Set df = New cDataFrame
                df.LoadFromRange srcRng, hasHdrs
                Set activeRange = srcRng
                Set activeLo = Nothing
                rpt.RecordSuccess stepName, targetStr

            Case "LOAD_TABLE"
                Dim srcLo As Object
                Set srcLo = FindListObject(targetWb, targetStr)
                If srcLo Is Nothing Then Err.Raise 5, "mPipeline", "ListObject not found: " & targetStr
                Set df = New cDataFrame
                df.LoadFromListObject srcLo
                Set activeLo = srcLo
                Set activeRange = srcLo.Range
                rpt.RecordSuccess stepName, targetStr

            Case "CLEAN_HEADERS"
                EnsureDf df, stepName
                df.CleanHeaders
                rpt.RecordSuccess stepName, "Headers cleaned"

            Case "DROP_EMPTY_ROWS"
                EnsureDf df, stepName
                Set df = df.DropEmptyRows()
                rpt.RecordSuccess stepName, "Rows=" & df.RowCount

            Case "FILL_NA"
                EnsureDf df, stepName
                If Len(targetStr) = 0 Or UCase$(targetStr) = "ALL" Then
                    df.FillNAAll p1Raw
                Else
                    df.FillNA p1Raw, targetStr
                End If
                rpt.RecordSuccess stepName, IIf(Len(targetStr) = 0, "ALL", targetStr)

            Case "SORT"
                EnsureDf df, stepName
                df.Sort targetStr, ParseBool(p1Raw, True)
                rpt.RecordSuccess stepName, targetStr

            Case "FILTER"
                EnsureDf df, stepName
                Set df = df.Filter(targetStr, p1Str, p2Raw)
                rpt.RecordSuccess stepName, targetStr & " " & p1Str & " " & p2Str

            Case "VALIDATE"
                EnsureDf df, stepName
                Dim rulesSrc As Object
                Set rulesSrc = ResolveObjectSource(targetWb, targetStr)
                Dim dv As New cDataValidator
                dv.AddRulesFromTable rulesSrc
                If dv.Validate(df) Then
                    rpt.RecordSuccess stepName, "Validation passed"
                Else
                    rpt.AddWarning stepName, "Validation failed (" & dv.ErrorCount & " errors)"
                End If

            Case "TO_TABLE"
                EnsureDf df, stepName
                Dim tblCell As Object
                Set tblCell = ResolveRange(targetWb, targetStr).Cells(1, 1)
                Set activeLo = df.ToListObject(tblCell, p1Str)
                Set activeRange = activeLo.Range
                rpt.RecordSuccess stepName, IIf(Len(p1Str) > 0, p1Str, targetStr)

            Case "TO_RANGE"
                EnsureDf df, stepName
                Dim rngCell As Object
                Set rngCell = ResolveRange(targetWb, targetStr).Cells(1, 1)
                df.ToRange rngCell, True
                Set activeRange = rngCell.Resize(df.RowCount + 1&, df.ColumnCount)
                Set activeLo = Nothing
                If Len(p1Str) > 0 Then
                    Dim stRng As New cTableStyler
                    stRng.AttachRange activeRange, True
                    stRng.ApplyTheme p1Str
                End If
                rpt.RecordSuccess stepName, targetStr

            Case "FORMULA_XLOOKUP"
                Dim feX As cFormulaEngine
                Set feX = AttachFormulaEngine(activeLo, activeRange)
                Dim xParts() As String
                xParts = Split(p2Str, "|")
                If UBound(xParts) < 1 Then Err.Raise 5, "mPipeline", "FORMULA_XLOOKUP Param2 must be 'Sheet!LookupRng|ReturnRng[|IfNotFound]'."
                Dim lkpSheet As String, lkpAddr As String, retAddr As String, ifNotFound As String
                SplitSheetAndAddress Trim$(xParts(0)), activeRange.Worksheet.Name, lkpSheet, lkpAddr
                Dim dummySheet As String
                SplitSheetAndAddress Trim$(xParts(1)), lkpSheet, dummySheet, retAddr
                ifNotFound = ""
                If UBound(xParts) >= 2 Then ifNotFound = Trim$(xParts(2))
                feX.SetXLookup targetStr, p1Str, lkpSheet, lkpAddr, retAddr, ifNotFound
                Set activeRange = feX.TableRange
                rpt.RecordSuccess stepName, targetStr

            Case "FORMULA_RUNNING_TOTAL"
                Dim feRT As cFormulaEngine
                Set feRT = AttachFormulaEngine(activeLo, activeRange)
                feRT.SetRunningTotalFormula targetStr, p1Str
                Set activeRange = feRT.TableRange
                rpt.RecordSuccess stepName, targetStr

            Case "STYLE_THEME"
                Dim stTheme As cTableStyler
                Set stTheme = AttachStyler(activeLo, activeRange)
                stTheme.ApplyTheme IIf(Len(targetStr) > 0, targetStr, "NAVY")
                rpt.RecordSuccess stepName, targetStr

            Case "STYLE_AUTOTAGS"
                Dim stTags As cTableStyler
                Set stTags = AttachStyler(activeLo, activeRange)
                stTags.AutoColorTags targetStr
                rpt.RecordSuccess stepName, targetStr

            Case "STYLE_TABLE"
                Dim stTbl As cTableStyler
                Set stTbl = AttachStyler(activeLo, activeRange)
                Dim styleSrc As Object
                Set styleSrc = ResolveObjectSource(targetWb, targetStr)
                stTbl.ApplyStyleFromTable styleSrc
                rpt.RecordSuccess stepName, targetStr

            Case "AUTOFIT"
                Dim stFit As cTableStyler
                Set stFit = AttachStyler(activeLo, activeRange)
                Dim minW As Double, maxW As Double
                minW = 8#: maxW = 45#
                If IsNumeric(p1Raw) And Len(p1Str) > 0 Then minW = CDbl(p1Raw)
                If IsNumeric(p2Raw) And Len(p2Str) > 0 Then maxW = CDbl(p2Raw)
                stFit.AutoFitWithLimits minW, maxW
                rpt.RecordSuccess stepName, CStr(minW) & ".." & CStr(maxW)

            Case "SPLIT_PDF"
                EnsureDf df, stepName
                Dim rb As New cReportBuilder
                Dim pdfPrefix As String
                pdfPrefix = IIf(Len(p2Str) > 0, p2Str, "Report_")
                rb.ExportSplitPDF df, targetStr, p1Str, pdfPrefix, Report:=rpt
                rpt.RecordSuccess stepName, targetStr

            Case "LOG_REPORT"
                Dim logCell As Object
                Set logCell = ResolveRange(targetWb, targetStr).Cells(1, 1)
                rpt.ToLogSheet logCell.Worksheet, logCell.Address(False, False)
                rpt.RecordSuccess stepName, targetStr

            Case Else
                rpt.AddWarning "Step " & r, "Unknown pipeline step: " & stepName
        End Select
        On Error GoTo 0
        GoTo NextStep

StepError:
        rpt.AddError stepName, Err.Number, Err.Description, r
        Err.Clear
        On Error GoTo 0

NextStep:
    Next r

    Set RunPipeline = df
End Function

' ------------------------------------------------------------------------------
' Internal Helpers
' ------------------------------------------------------------------------------

Private Function ResolveConfigDf(ByVal StepsConfig As Variant, ByVal TargetWb As Object) As cDataFrame
    Dim df As New cDataFrame
    If IsObject(StepsConfig) Then
        Select Case TypeName(StepsConfig)
            Case "cDataFrame"
                Set ResolveConfigDf = StepsConfig
                Exit Function
            Case "ListObject"
                df.LoadFromListObject StepsConfig
                Set ResolveConfigDf = df
                Exit Function
            Case "Range"
                df.LoadFromRange StepsConfig, True
                Set ResolveConfigDf = df
                Exit Function
            Case Else
                Err.Raise 13, "mPipeline.ResolveConfigDf", "Unsupported StepsConfig object type: " & TypeName(StepsConfig)
        End Select
    ElseIf VarType(StepsConfig) = vbString Then
        Dim srcObj As Object
        Set srcObj = ResolveObjectSource(TargetWb, CStr(StepsConfig))
        If TypeName(srcObj) = "ListObject" Then
            df.LoadFromListObject srcObj
        Else
            df.LoadFromRange srcObj, True
        End If
        Set ResolveConfigDf = df
    Else
        Err.Raise 13, "mPipeline.ResolveConfigDf", "Unsupported StepsConfig type: " & TypeName(StepsConfig)
    End If
End Function

Private Function FindConfigColumn(ByVal CfgDf As cDataFrame, ByVal Candidates As Variant) As String
    Dim cols() As String
    cols = CfgDf.ColumnNames()
    Dim i As Long, j As Long
    For j = LBound(Candidates) To UBound(Candidates)
        For i = LBound(cols) To UBound(cols)
            If StrComp(Trim$(cols(i)), CStr(Candidates(j)), vbTextCompare) = 0 Then
                FindConfigColumn = cols(i)
                Exit Function
            End If
        Next i
    Next j
    FindConfigColumn = ""
End Function

Private Sub EnsureDf(ByVal Df As cDataFrame, ByVal StepName As String)
    If Df Is Nothing Then
        Err.Raise 91, "mPipeline", "No active cDataFrame for step '" & StepName & "'. Load data first."
    End If
End Sub

Private Function AttachFormulaEngine(ByVal ActiveLo As Object, ByVal ActiveRange As Object) As cFormulaEngine
    Dim fe As New cFormulaEngine
    If Not (ActiveLo Is Nothing) Then
        fe.AttachListObject ActiveLo
    ElseIf Not (ActiveRange Is Nothing) Then
        fe.Attach ActiveRange, True
    Else
        Err.Raise 91, "mPipeline", "No active table or range for formula step."
    End If
    Set AttachFormulaEngine = fe
End Function

Private Function AttachStyler(ByVal ActiveLo As Object, ByVal ActiveRange As Object) As cTableStyler
    Dim st As New cTableStyler
    If Not (ActiveLo Is Nothing) Then
        st.AttachListObject ActiveLo
    ElseIf Not (ActiveRange Is Nothing) Then
        st.AttachRange ActiveRange, True
    Else
        Err.Raise 91, "mPipeline", "No active table or range for styling step."
    End If
    Set AttachStyler = st
End Function

Private Function ResolveObjectSource(ByVal TargetWb As Object, ByVal RefName As String) As Object
    Dim lo As Object
    Set lo = FindListObject(TargetWb, RefName)
    If Not (lo Is Nothing) Then
        Set ResolveObjectSource = lo
    Else
        Set ResolveObjectSource = ResolveRange(TargetWb, RefName)
    End If
End Function

Private Function FindListObject(ByVal TargetWb As Object, ByVal TableName As String) As Object
    Dim cleanName As String
    cleanName = Trim$(TableName)
    If Len(cleanName) = 0 Then Exit Function
    Dim ws As Object, lo As Object
    For Each ws In TargetWb.Worksheets
        On Error Resume Next
        Set lo = ws.ListObjects(cleanName)
        On Error GoTo 0
        If Not (lo Is Nothing) Then
            Set FindListObject = lo
            Exit Function
        End If
    Next ws
End Function

Private Function ResolveRange(ByVal TargetWb As Object, ByVal RefStr As String) As Object
    Dim cleanRef As String
    cleanRef = Trim$(RefStr)
    If Len(cleanRef) = 0 Then
        Err.Raise 5, "mPipeline.ResolveRange", "Range reference cannot be empty."
    End If
    Dim bangPos As Long
    bangPos = InStr(1, cleanRef, "!", vbBinaryCompare)
    If bangPos > 0 Then
        Dim wsName As String, addr As String
        wsName = Trim$(Left$(cleanRef, bangPos - 1))
        If Left$(wsName, 1) = "'" And Right$(wsName, 1) = "'" And Len(wsName) >= 2 Then
            wsName = Mid$(wsName, 2, Len(wsName) - 2)
            wsName = Replace(wsName, "''", "'")
        End If
        addr = Trim$(Mid$(cleanRef, bangPos + 1))
        Set ResolveRange = TargetWb.Worksheets(wsName).Range(addr)
    Else
        Set ResolveRange = TargetWb.ActiveSheet.Range(cleanRef)
    End If
End Function

Private Sub SplitSheetAndAddress(ByVal FullRef As String, _
                                 ByVal DefaultSheet As String, _
                                 ByRef OutSheet As String, _
                                 ByRef OutAddr As String)
    Dim bangPos As Long
    bangPos = InStr(1, FullRef, "!", vbBinaryCompare)
    If bangPos > 0 Then
        OutSheet = Trim$(Left$(FullRef, bangPos - 1))
        If Left$(OutSheet, 1) = "'" And Right$(OutSheet, 1) = "'" And Len(OutSheet) >= 2 Then
            OutSheet = Mid$(OutSheet, 2, Len(OutSheet) - 2)
            OutSheet = Replace(OutSheet, "''", "'")
        End If
        OutAddr = Trim$(Mid$(FullRef, bangPos + 1))
    Else
        OutSheet = DefaultSheet
        OutAddr = Trim$(FullRef)
    End If
End Sub

Private Function SafeStr(ByVal Val As Variant) As String
    If IsError(Val) Or IsNull(Val) Or IsEmpty(Val) Then
        SafeStr = ""
    Else
        SafeStr = CStr(Val)
    End If
End Function

Private Function ParseBool(ByVal Val As Variant, ByVal DefaultVal As Boolean) As Boolean
    If IsError(Val) Or IsNull(Val) Or IsEmpty(Val) Then
        ParseBool = DefaultVal
        Exit Function
    End If
    If VarType(Val) = vbBoolean Then
        ParseBool = CBool(Val)
        Exit Function
    End If
    Dim s As String
    s = UCase$(Trim$(CStr(Val)))
    If Len(s) = 0 Then
        ParseBool = DefaultVal
    ElseIf s = "TRUE" Or s = "1" Or s = "YES" Or s = "Y" Then
        ParseBool = True
    ElseIf s = "FALSE" Or s = "0" Or s = "NO" Or s = "N" Then
        ParseBool = False
    Else
        ParseBool = DefaultVal
    End If
End Function
