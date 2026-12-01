VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cTableStyler"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' ==============================================================================
' Class: cTableStyler
' Description: High-Performance Fluent Excel Cell & Range Styling Engine for cDataFrame.
'              Decouples presentation/formatting concerns from the core in-memory
'              data structure. Provides single-COM-call header theming, border
'              application, vectorized column number formatting, multi-column
'              formatting, batch-union zebra striping, total row highlighting,
'              flexible row/column sizing (uniform group widths, wildcard pattern
'              matching, section row height control), conditional status highlighting,
'              freeze panes, typography/font control, and screen updating management.
' Author: Korn (AI Backend Developer, Technodevmoo)
' Architecture: Kit (Tech Lead)
' ==============================================================================

Private mTopLeftCell As Object         ' Excel.Range (top-left anchor cell)
Private mWorksheet As Object           ' Excel.Worksheet parent
Private mRowCount As Long              ' Number of data rows (excluding header)
Private mColumnCount As Long           ' Number of columns
Private mHasHeaders As Boolean         ' True if header row is present
Private mColIndexMap As Object         ' Scripting.Dictionary (ColName -> 1-based ColIndex)
Private mTableRange As Object          ' Excel.Range spanning entire styled table
Private mHeaderRange As Object         ' Excel.Range spanning header row (or Nothing)
Private mDataBodyRange As Object       ' Excel.Range spanning data body rows (or Nothing)
Private mTotalRowHighlighted As Boolean' Track if total row has been highlighted
Private mInBatchOperation As Boolean   ' Track screen updating & environment suppression
Private mPrevScreenUpdating As Boolean ' Stored ScreenUpdating state
Private mPrevCalculation As Long       ' Stored Calculation state
Private mPrevEnableEvents As Boolean   ' Stored EnableEvents state
Private mPrevDisplayAlerts As Boolean  ' Stored DisplayAlerts state
Private mCustomThemes As Object        ' Scripting.Dictionary (ThemeName -> Array(HeaderBg, HeaderFont, ZebraBg, BorderColor, AccentColor))
Private mListObject As Object          ' Excel.ListObject (cached table reference if converted)

' ------------------------------------------------------------------------------
' Lifecycle
' ------------------------------------------------------------------------------

Private Sub Class_Initialize()
    Set mColIndexMap = CreateObject("Scripting.Dictionary")
    mColIndexMap.CompareMode = 1      ' vbTextCompare (default)
    Set mCustomThemes = CreateObject("Scripting.Dictionary")
    mCustomThemes.CompareMode = 1
    mRowCount = 0
    mColumnCount = 0
    mHasHeaders = True
    mTotalRowHighlighted = False
    mInBatchOperation = False
    mPrevScreenUpdating = True
    mPrevCalculation = -4105 ' xlCalculationAutomatic
    mPrevEnableEvents = True
    mPrevDisplayAlerts = True
    Set mTopLeftCell = Nothing
    Set mWorksheet = Nothing
    Set mTableRange = Nothing
    Set mHeaderRange = Nothing
    Set mDataBodyRange = Nothing
    Set mListObject = Nothing
End Sub

Private Sub Class_Terminate()
    If mInBatchOperation Then
        EndUpdate
    End If
    Set mColIndexMap = Nothing
    Set mCustomThemes = Nothing
    Set mTopLeftCell = Nothing
    Set mWorksheet = Nothing
    Set mTableRange = Nothing
    Set mHeaderRange = Nothing
    Set mDataBodyRange = Nothing
    Set mListObject = Nothing
End Sub

' ------------------------------------------------------------------------------
' Public Properties (Range References & Dimensions)
' ------------------------------------------------------------------------------

Public Property Get TableRange() As Object
    Set TableRange = mTableRange
End Property

Public Property Get HeaderRange() As Object
    Set HeaderRange = mHeaderRange
End Property

Public Property Get DataBodyRange() As Object
    Set DataBodyRange = mDataBodyRange
End Property

Public Property Get TopLeftCell() As Object
    Set TopLeftCell = mTopLeftCell
End Property

Public Property Get Worksheet() As Object
    Set Worksheet = mWorksheet
End Property

Public Property Get RowCount() As Long
    RowCount = mRowCount
End Property

Public Property Get ColumnCount() As Long
    ColumnCount = mColumnCount
End Property

Public Property Get HasHeaders() As Boolean
    HasHeaders = mHasHeaders
End Property

' ------------------------------------------------------------------------------
' Fluent Attachment
' ------------------------------------------------------------------------------

Public Function Attach(ByVal TargetRangeOrTopLeft As Object, _
                       ByVal SourceDataFrame As cDataFrame, _
                       Optional ByVal HasHeaders As Boolean = True) As cTableStyler
    If TargetRangeOrTopLeft Is Nothing Then
        Err.Raise 91, "cTableStyler.Attach", "TargetRangeOrTopLeft cannot be Nothing."
    End If
    If SourceDataFrame Is Nothing Then
        Err.Raise 91, "cTableStyler.Attach", "SourceDataFrame cannot be Nothing."
    End If

    Set mTopLeftCell = TargetRangeOrTopLeft.Cells(1, 1)
    Set mWorksheet = mTopLeftCell.Worksheet
    If mWorksheet.ProtectContents Then
        Err.Raise 1004, "cTableStyler.Attach", _
            "Cannot attach styler: Worksheet '" & mWorksheet.Name & "' is protected."
    End If
    mRowCount = SourceDataFrame.RowCount
    mColumnCount = SourceDataFrame.ColumnCount
    mHasHeaders = HasHeaders
    mTotalRowHighlighted = False

    mColIndexMap.RemoveAll
    ' Synchronize CompareMode with DataFrame CaseSensitive setting
    mColIndexMap.CompareMode = IIf(SourceDataFrame.CaseSensitive, 0, 1)

    Dim colNames() As String
    colNames = SourceDataFrame.ColumnNames()
    Dim i As Long
    If mColumnCount > 0 Then
        For i = LBound(colNames) To UBound(colNames)
            mColIndexMap.Item(colNames(i)) = (i - LBound(colNames) + 1)
        Next i
    End If

    Dim totalRows As Long
    totalRows = mRowCount + IIf(mHasHeaders, 1, 0)

    If mColumnCount > 0 And totalRows > 0 Then
        Set mTableRange = mTopLeftCell.Resize(totalRows, mColumnCount)
        If mHasHeaders Then
            Set mHeaderRange = mTopLeftCell.Resize(1, mColumnCount)
            If mRowCount > 0 Then
                Set mDataBodyRange = mTopLeftCell.Offset(1, 0).Resize(mRowCount, mColumnCount)
            Else
                Set mDataBodyRange = Nothing
            End If
        Else
            Set mHeaderRange = Nothing
            If mRowCount > 0 Then
                Set mDataBodyRange = mTopLeftCell.Resize(mRowCount, mColumnCount)
            Else
                Set mDataBodyRange = Nothing
            End If
        End If
    Else
        Set mTableRange = Nothing
        Set mHeaderRange = Nothing
        Set mDataBodyRange = Nothing
    End If

    Set Attach = Me
End Function

' Binds styler to an existing Excel Range (worksheet range or table) without requiring a cDataFrame instance.
' Automatically inspects header names, row/column counts, and populates column name map.
Public Function AttachRange(ByVal SourceRange As Object, _
                            Optional ByVal HasHeaders As Boolean = True) As cTableStyler
    If SourceRange Is Nothing Then
        Err.Raise 91, "cTableStyler.AttachRange", "SourceRange cannot be Nothing."
    End If

    Dim target As Object
    Set target = SourceRange

    ' If a single cell is passed, expand to CurrentRegion if it has content
    If target.Rows.Count = 1 And target.Columns.Count = 1 Then
        If Not IsEmpty(target.Value2) Then
            Set target = target.CurrentRegion
        End If
    End If

    Set mTopLeftCell = target.Cells(1, 1)
    Set mWorksheet = mTopLeftCell.Worksheet
    If mWorksheet.ProtectContents Then
        Err.Raise 1004, "cTableStyler.AttachRange", _
            "Cannot attach styler: Worksheet '" & mWorksheet.Name & "' is protected."
    End If
    mHasHeaders = HasHeaders
    mTotalRowHighlighted = False

    Dim totalRows As Long, totalCols As Long
    totalRows = target.Rows.Count
    totalCols = target.Columns.Count
    mColumnCount = totalCols

    If mHasHeaders Then
        mRowCount = totalRows - 1
        If mRowCount < 0 Then mRowCount = 0
    Else
        mRowCount = totalRows
    End If

    mColIndexMap.RemoveAll
    mColIndexMap.CompareMode = 1 ' vbTextCompare (case-insensitive)

    If mColumnCount > 0 And totalRows > 0 Then
        Set mTableRange = target
        Dim c As Long
        If mHasHeaders Then
            Set mHeaderRange = target.Rows(1)
            If mRowCount > 0 Then
                Set mDataBodyRange = target.Offset(1, 0).Resize(mRowCount, mColumnCount)
            Else
                Set mDataBodyRange = Nothing
            End If

            ' Read header row values into mColIndexMap safely
            Dim headerVals As Variant
            headerVals = mHeaderRange.Value2
            Dim hName As String, rawH As Variant
            For c = 1 To mColumnCount
                If mColumnCount = 1 Then
                    rawH = headerVals
                Else
                    rawH = headerVals(1, c)
                End If
                If IsError(rawH) Then
                    hName = "Col" & CStr(c)
                ElseIf IsNull(rawH) Or IsEmpty(rawH) Then
                    hName = "Col" & CStr(c)
                Else
                    hName = Trim$(CStr(rawH))
                    If Len(hName) = 0 Then hName = "Col" & CStr(c)
                End If
                If Not mColIndexMap.Exists(hName) Then
                    mColIndexMap.Item(hName) = c
                End If
            Next c
        Else
            Set mHeaderRange = Nothing
            If mRowCount > 0 Then
                Set mDataBodyRange = target
            Else
                Set mDataBodyRange = Nothing
            End If
            For c = 1 To mColumnCount
                mColIndexMap.Item("Col" & CStr(c)) = c
            Next c
        End If
    Else
        Set mTableRange = Nothing
        Set mHeaderRange = Nothing
        Set mDataBodyRange = Nothing
    End If

    Set AttachRange = Me
End Function

' Binds styler directly to an existing Excel ListObject (Table).
Public Function AttachListObject(ByVal TableObj As Object) As cTableStyler
    If TableObj Is Nothing Then
        Err.Raise 91, "cTableStyler.AttachListObject", "TableObj cannot be Nothing."
    End If
    Dim hasHdrs As Boolean
    hasHdrs = True
    On Error Resume Next
    hasHdrs = TableObj.ShowHeaders
    On Error GoTo 0
    AttachRange TableObj.Range, HasHeaders:=hasHdrs
    Set mListObject = TableObj
    Set AttachListObject = Me
End Function

' Binds styler directly by Excel Table Name (supports "TableName" across workbook or "Sheet!TableName").
Public Function AttachTable(ByVal TableName As String, _
                            Optional ByVal SheetOrWorkbook As Object = Nothing) As cTableStyler
    Dim lo As Object
    Set lo = FindListObjectByName(TableName, SheetOrWorkbook)
    AttachListObject lo
    Set AttachTable = Me
End Function

' ------------------------------------------------------------------------------
' Screen Updating Optimization Helpers
' ------------------------------------------------------------------------------

' Suppresses Excel screen updates, events, and automatic calculation for batch styling operations.
' Crash-safe RAII design: Class_Terminate automatically invokes EndUpdate to guarantee state restoration.
Public Function BeginUpdate() As cTableStyler
    If Not mInBatchOperation And Not mWorksheet Is Nothing Then
        On Error Resume Next
        Dim appObj As Object
        Set appObj = mWorksheet.Application
        mPrevScreenUpdating = appObj.ScreenUpdating
        mPrevCalculation = appObj.Calculation
        mPrevEnableEvents = appObj.EnableEvents
        mPrevDisplayAlerts = appObj.DisplayAlerts

        appObj.ScreenUpdating = False
        appObj.Calculation = -4135 ' xlCalculationManual
        appObj.EnableEvents = False
        mInBatchOperation = True
        On Error GoTo 0
    End If
    Set BeginUpdate = Me
End Function

' Restores previous Excel screen updating, calculation mode, and events state
Public Function EndUpdate() As cTableStyler
    If mInBatchOperation And Not mWorksheet Is Nothing Then
        On Error Resume Next
        Dim appObj As Object
        Set appObj = mWorksheet.Application
        appObj.Calculation = mPrevCalculation
        appObj.EnableEvents = mPrevEnableEvents
        appObj.DisplayAlerts = mPrevDisplayAlerts
        appObj.ScreenUpdating = mPrevScreenUpdating
        mInBatchOperation = False
        On Error GoTo 0
    End If
    Set EndUpdate = Me
End Function

' ------------------------------------------------------------------------------
' Fluent Styling Methods
' ------------------------------------------------------------------------------

' Resolves 5-element color palette (HeaderBg, HeaderFont, ZebraBg, BorderColor, AccentColor)
' for any built-in or custom registered theme.
Public Sub GetThemeColors(ByVal ThemeName As String, _
                          ByRef OutHeaderBg As Long, _
                          ByRef OutHeaderFont As Long, _
                          ByRef OutZebraBg As Long, _
                          ByRef OutBorderColor As Long, _
                          ByRef OutAccentColor As Long)
    Dim ucName As String
    ucName = UCase$(Trim$(ThemeName))

    If Not mCustomThemes Is Nothing Then
        If mCustomThemes.Exists(ucName) Then
            Dim cArr As Variant
            cArr = mCustomThemes.Item(ucName)
            OutHeaderBg = CLng(cArr(0))
            OutHeaderFont = CLng(cArr(1))
            OutZebraBg = CLng(cArr(2))
            OutBorderColor = CLng(cArr(3))
            OutAccentColor = CLng(cArr(4))
            Exit Sub
        End If
    End If

    Select Case ucName
        Case "NAVY", "CORPORATE_NAVY"
            OutHeaderBg = RGB(31, 78, 121)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(242, 247, 250)
            OutBorderColor = RGB(217, 225, 232)
            OutAccentColor = RGB(47, 85, 151)

        Case "SLATE", "MODERN_CHARCOAL", "CHARCOAL"
            OutHeaderBg = RGB(52, 73, 94)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(248, 249, 250)
            OutBorderColor = RGB(226, 230, 234)
            OutAccentColor = RGB(65, 91, 118)

        Case "EMERALD", "GREEN", "FOREST"
            OutHeaderBg = RGB(39, 110, 80)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(240, 247, 244)
            OutBorderColor = RGB(210, 229, 220)
            OutAccentColor = RGB(46, 204, 113)

        Case "MIDNIGHT", "DARK"
            OutHeaderBg = RGB(26, 29, 32)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(244, 245, 247)
            OutBorderColor = RGB(222, 226, 230)
            OutAccentColor = RGB(52, 152, 219)

        Case "NORDIC_TEAL"
            OutHeaderBg = RGB(0, 91, 96)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(235, 245, 245)
            OutBorderColor = RGB(198, 226, 227)
            OutAccentColor = RGB(0, 128, 128)

        Case "TEAL"
            OutHeaderBg = RGB(0, 128, 128)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(235, 245, 245)
            OutBorderColor = RGB(198, 226, 227)
            OutAccentColor = RGB(0, 128, 128)

        Case "CHARCOAL_GOLD", "GOLD", "EXECUTIVE_GOLD"
            OutHeaderBg = RGB(44, 62, 80)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(253, 251, 247)
            OutBorderColor = RGB(232, 228, 218)
            OutAccentColor = RGB(212, 175, 55)

        Case "CRIMSON", "BURGUNDY", "RUBY"
            OutHeaderBg = RGB(128, 0, 32)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(253, 242, 242)
            OutBorderColor = RGB(236, 200, 200)
            OutAccentColor = RGB(231, 76, 60)

        Case "INDIGO"
            OutHeaderBg = RGB(63, 81, 181)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(245, 246, 253)
            OutBorderColor = RGB(218, 222, 245)
            OutAccentColor = RGB(92, 107, 192)

        Case "MINIMAL", "CLASSIC_GRAY", "MONOCHROME", "MONO"
            OutHeaderBg = RGB(220, 224, 230)
            OutHeaderFont = RGB(40, 40, 40)
            OutZebraBg = RGB(248, 249, 250)
            OutBorderColor = RGB(206, 212, 218)
            OutAccentColor = RGB(73, 80, 87)

        Case Else
            OutHeaderBg = RGB(31, 78, 121)
            OutHeaderFont = RGB(255, 255, 255)
            OutZebraBg = RGB(242, 247, 250)
            OutBorderColor = RGB(217, 225, 232)
            OutAccentColor = RGB(47, 85, 151)
    End Select
End Sub

' Registers a custom corporate or brand color theme dynamically.
Public Function RegisterTheme(ByVal ThemeName As String, _
                              ByVal HeaderBgColor As Long, _
                              Optional ByVal HeaderFontColor As Long = 16777215, _
                              Optional ByVal ZebraColor As Long = 16316664, _
                              Optional ByVal BorderColor As Long = 14277081, _
                              Optional ByVal AccentColor As Long = -1) As cTableStyler
    Dim cleanName As String
    cleanName = UCase$(Trim$(ThemeName))
    If Len(cleanName) = 0 Then
        Err.Raise 5, "cTableStyler.RegisterTheme", "ThemeName cannot be empty."
    End If

    If mCustomThemes Is Nothing Then
        Set mCustomThemes = CreateObject("Scripting.Dictionary")
        mCustomThemes.CompareMode = 1
    End If

    Dim actualAccent As Long
    If AccentColor < 0 Then actualAccent = HeaderBgColor Else actualAccent = AccentColor

    mCustomThemes.Item(cleanName) = Array(HeaderBgColor, HeaderFontColor, ZebraColor, BorderColor, actualAccent)
    Set RegisterTheme = Me
End Function

' Applies an entire unified visual theme (Header, Zebra stripes, and Modern borders) in one call.
Public Function ApplyFullTheme(Optional ByVal ThemeName As String = "NAVY", _
                               Optional ByVal ApplyZebra As Boolean = True, _
                               Optional ByVal ApplyBorders As Boolean = True, _
                               Optional ByVal ModernBorders As Boolean = True) As cTableStyler
    Dim hBg As Long, hFont As Long, zBg As Long, bColor As Long, accColor As Long
    GetThemeColors ThemeName, hBg, hFont, zBg, bColor, accColor

    ' 1. Header
    Call ApplyTheme(ThemeName, hBg, hFont)

    ' 2. Zebra
    If ApplyZebra And mRowCount > 1 Then
        Call ApplyZebraStripes(zBg)
    End If

    ' 3. Borders
    If ApplyBorders And Not mTableRange Is Nothing Then
        If ModernBorders Then
            Call Me.ApplyModernBorders(bColor, -4138, -4138, False)
        Else
            Call Me.ApplyBorders(bColor)
        End If
    End If

    Set ApplyFullTheme = Me
End Function

' Applies pre-configured theme colors or custom RGB values to the header row in 1 COM call.
Public Function ApplyTheme(Optional ByVal ThemeName As String = "NAVY", _
                           Optional ByVal CustomHeaderBgColor As Long = -1, _
                           Optional ByVal CustomFontColor As Long = -1, _
                           Optional ByVal Alignment As Long = -4108) As cTableStyler
    If mHeaderRange Is Nothing Then
        Set ApplyTheme = Me
        Exit Function
    End If

    Dim headerBgColor As Long
    Dim fontColor As Long
    Dim isBold As Boolean

    isBold = True

    If CustomHeaderBgColor >= 0 Then
        headerBgColor = CustomHeaderBgColor
        If CustomFontColor >= 0 Then
            fontColor = CustomFontColor
        Else
            fontColor = RGB(255, 255, 255)
        End If
    Else
        Dim zDum As Long, bDum As Long, aDum As Long
        GetThemeColors ThemeName, headerBgColor, fontColor, zDum, bDum, aDum
    End If

    With mHeaderRange
        .Interior.Color = headerBgColor
        .Font.Color = fontColor
        .Font.Bold = isBold
        .HorizontalAlignment = Alignment
    End With

    Set ApplyTheme = Me
End Function

' Sets NumberFormat on data cells for a given column (or 1D array/pattern of columns) in a single COM call.
Public Function FormatColumn(ByVal ColumnKey As Variant, ByVal NumberFormatString As String) As cTableStyler
    If mDataBodyRange Is Nothing Or mRowCount = 0 Then
        Set FormatColumn = Me
        Exit Function
    End If

    If IsArray(ColumnKey) Then
        FormatColumns ColumnKey, NumberFormatString
        Set FormatColumn = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKey)
    If UBound(colIndices) >= LBound(colIndices) Then
        Dim i As Long
        For i = LBound(colIndices) To UBound(colIndices)
            Dim colIdx As Long
            colIdx = colIndices(i)
            If colIdx >= 1 And colIdx <= mColumnCount Then
                mDataBodyRange.Columns(colIdx).NumberFormat = NumberFormatString
            End If
        Next i
    End If

    Set FormatColumn = Me
End Function

' Sets NumberFormat on data cells for multiple columns (array, comma-delimited string, or wildcard).
Public Function FormatColumns(ByVal ColumnKeys As Variant, ByVal NumberFormatString As String) As cTableStyler
    If mDataBodyRange Is Nothing Or mRowCount = 0 Then
        Set FormatColumns = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeys)
    If UBound(colIndices) >= LBound(colIndices) Then
        Dim i As Long
        For i = LBound(colIndices) To UBound(colIndices)
            Dim colIdx As Long
            colIdx = colIndices(i)
            If colIdx >= 1 And colIdx <= mColumnCount Then
                mDataBodyRange.Columns(colIdx).NumberFormat = NumberFormatString
            End If
        Next i
    End If

    Set FormatColumns = Me
End Function

' Sets HorizontalAlignment on data cells (or entire column including header) for a given column or group.
Public Function AlignColumn(ByVal ColumnKeyOrPattern As Variant, ByVal Alignment As Long, _
                            Optional ByVal IncludeHeader As Boolean = False) As cTableStyler
    If mTableRange Is Nothing Then
        Set AlignColumn = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    If UBound(colIndices) >= LBound(colIndices) Then
        Dim i As Long
        For i = LBound(colIndices) To UBound(colIndices)
            Dim colIdx As Long
            colIdx = colIndices(i)
            If colIdx >= 1 And colIdx <= mColumnCount Then
                If IncludeHeader Then
                    mTableRange.Columns(colIdx).HorizontalAlignment = Alignment
                ElseIf Not mDataBodyRange Is Nothing Then
                    mDataBodyRange.Columns(colIdx).HorizontalAlignment = Alignment
                End If
            End If
        Next i
    End If

    Set AlignColumn = Me
End Function

' Applies thin continuous borders across the entire table range.
' If PreserveTotalRow is True and HighlightTotalRow was already called, it restores total row styling.
Public Function ApplyBorders(Optional ByVal BorderColor As Long = 14277081, _
                             Optional ByVal PreserveTotalRow As Boolean = True) As cTableStyler
    If mTableRange Is Nothing Then
        Set ApplyBorders = Me
        Exit Function
    End If

    Const xlContinuous As Long = 1
    Const xlThin As Long = 2

    With mTableRange.Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = BorderColor
    End With

    If PreserveTotalRow And mTotalRowHighlighted Then
        HighlightTotalRow TopBorder:=True, DoubleBottomBorder:=True
    End If

    Set ApplyBorders = Me
End Function

' Applies modern, clean executive borders: thick/medium outer frame, prominent header underline,
' subtle horizontal row dividers, and no vertical bars (optional) for optimal readability.
Public Function ApplyModernBorders(Optional ByVal BorderColor As Long = -1, _
                                   Optional ByVal HeaderUnderlineWeight As Long = -4138, _
                                   Optional ByVal OuterBoxWeight As Long = -4138, _
                                   Optional ByVal ShowVerticalBorders As Boolean = False) As cTableStyler
    If mTableRange Is Nothing Then
        Set ApplyModernBorders = Me
        Exit Function
    End If

    Dim actualColor As Long
    If BorderColor < 0 Then actualColor = RGB(217, 225, 232) Else actualColor = BorderColor

    Dim actOuter As Long, actUnderline As Long
    If OuterBoxWeight = 3 Then actOuter = -4138 Else actOuter = OuterBoxWeight
    If HeaderUnderlineWeight = 3 Then actUnderline = -4138 Else actUnderline = HeaderUnderlineWeight

    Const xlInsideVertical As Long = 11
    Const xlInsideHorizontal As Long = 12
    Const xlEdgeBottom As Long = 9

    On Error Resume Next
    ' 1. Clear existing borders
    mTableRange.Borders.LineStyle = -4142

    ' 2. Outer Box frame
    ApplyBoxBorders mTableRange, actOuter, actualColor

    ' 3. Header Underline (prominent accent)
    If Not mHeaderRange Is Nothing Then
        With mHeaderRange.Borders(xlEdgeBottom)
            .LineStyle = 1
            .Weight = actUnderline
            .Color = actualColor
        End With
    End If

    ' 4. Inside Horizontal row dividers
    If Not mDataBodyRange Is Nothing And mRowCount > 1 Then
        With mDataBodyRange.Borders(xlInsideHorizontal)
            .LineStyle = 1
            .Weight = 2 ' xlThin
            .Color = actualColor
        End With
    End If

    ' 5. Inside Vertical dividers (optional)
    If ShowVerticalBorders Then
        With mTableRange.Borders(xlInsideVertical)
            .LineStyle = 1
            .Weight = 2 ' xlThin
            .Color = actualColor
        End With
    End If

    ' 6. Preserve Total row double bottom border if present
    If mTotalRowHighlighted Then
        HighlightTotalRow TopBorder:=True, DoubleBottomBorder:=True
    End If
    On Error GoTo 0

    Set ApplyModernBorders = Me
End Function

' Applies a medium or thick framing border around the outer perimeter of the table.
Public Function ApplyOuterBorder(Optional ByVal BorderColor As Long = 0, _
                                 Optional ByVal Weight As Long = -4138) As cTableStyler
    If mTableRange Is Nothing Then
        Set ApplyOuterBorder = Me
        Exit Function
    End If

    Dim actWeight As Long
    If Weight = 3 Then actWeight = -4138 Else actWeight = Weight

    On Error Resume Next
    ApplyBoxBorders mTableRange, actWeight, BorderColor
    On Error GoTo 0

    Set ApplyOuterBorder = Me
End Function

' Clears all borders from the table range in 1 COM call.
Public Function ClearBorders() As cTableStyler
    If Not mTableRange Is Nothing Then
        On Error Resume Next
        mTableRange.Borders.LineStyle = -4142 ' xlNone
        On Error GoTo 0
    End If
    Set ClearBorders = Me
End Function

' Applies alternating light background fill to even data rows.
' Uses batch-union to color even rows in minimal COM roundtrips (100x faster than row-by-row loops).
Public Function ApplyZebraStripes(Optional ByVal StripeColor As Long = 16316664) As cTableStyler
    If mDataBodyRange Is Nothing Or mRowCount < 2 Then
        Set ApplyZebraStripes = Me
        Exit Function
    End If

    Dim appObj As Object
    Set appObj = mWorksheet.Application

    Dim unionRng As Object
    Dim r As Long, batchCount As Long

    ' Batch Union in chunks of 30 to avoid Excel COM Union stack limits on massive tables
    For r = 2 To mRowCount Step 2
        If unionRng Is Nothing Then
            Set unionRng = mDataBodyRange.Rows(r)
        Else
            Set unionRng = appObj.Union(unionRng, mDataBodyRange.Rows(r))
        End If
        batchCount = batchCount + 1

        If batchCount >= 30 Then
            unionRng.Interior.Color = StripeColor
            Set unionRng = Nothing
            batchCount = 0
        End If
    Next r

    If Not unionRng Is Nothing Then
        unionRng.Interior.Color = StripeColor
        Set unionRng = Nothing
    End If

    Set ApplyZebraStripes = Me
End Function

' Highlights the final data row as a Total/Summary row with bold font and double bottom border.
Public Function HighlightTotalRow(Optional ByVal TopBorder As Boolean = True, _
                                  Optional ByVal DoubleBottomBorder As Boolean = True) As cTableStyler
    If mDataBodyRange Is Nothing Or mRowCount = 0 Then
        Set HighlightTotalRow = Me
        Exit Function
    End If

    Dim lastRowRng As Object
    Set lastRowRng = mDataBodyRange.Rows(mRowCount)
    lastRowRng.Font.Bold = True

    Const xlEdgeTop As Long = 8
    Const xlEdgeBottom As Long = 9
    Const xlContinuous As Long = 1
    Const xlDouble As Long = -4119
    Const xlThin As Long = 2

    If TopBorder Then
        With lastRowRng.Borders(xlEdgeTop)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
    End If

    If DoubleBottomBorder Then
        With lastRowRng.Borders(xlEdgeBottom)
            .LineStyle = xlDouble
        End With
    End If

    mTotalRowHighlighted = True

    Set HighlightTotalRow = Me
End Function

' Dynamically writes a summary Total Row below the data body with live Excel formulas (SUBTOTAL or SUM/AVERAGE/COUNTA),
' copies column number formats, expands table dimensions, and formats with bold font and accounting double bottom border.
Public Function AddTotalRow(Optional ByVal SumColumns As Variant, _
                            Optional ByVal AvgColumns As Variant, _
                            Optional ByVal CountColumns As Variant, _
                            Optional ByVal LabelColumn As Variant = 1, _
                            Optional ByVal LabelText As String = "Total", _
                            Optional ByVal UseSubtotal As Boolean = True, _
                            Optional ByVal TopBorder As Boolean = True, _
                            Optional ByVal DoubleBottomBorder As Boolean = True) As cTableStyler
    If mTableRange Is Nothing Or mRowCount = 0 Or mDataBodyRange Is Nothing Then
        Set AddTotalRow = Me
        Exit Function
    End If

    ' Locate target row directly below current table range
    Dim totalRowRng As Object
    Set totalRowRng = mTableRange.Rows(mTableRange.Rows.Count + 1)

    ' 1. Write summary label
    If Not IsMissing(LabelColumn) And Not IsEmpty(LabelColumn) Then
        Dim labelColIdx As Long
        labelColIdx = ResolveColIndex(LabelColumn)
        If labelColIdx >= 1 And labelColIdx <= mColumnCount Then
            totalRowRng.Cells(1, labelColIdx).Value2 = LabelText
        End If
    End If

    Dim i As Long, cIdx As Long, colAddr As String

    ' 2. Process SUM / SUBTOTAL(9)
    If Not IsMissing(SumColumns) And Not IsEmpty(SumColumns) Then
        Dim sumIndices As Variant
        sumIndices = ResolveColIndices(SumColumns)
        If UBound(sumIndices) >= LBound(sumIndices) Then
            For i = LBound(sumIndices) To UBound(sumIndices)
                cIdx = sumIndices(i)
                If cIdx >= 1 And cIdx <= mColumnCount Then
                    colAddr = mDataBodyRange.Columns(cIdx).Address(RowAbsolute:=False, ColumnAbsolute:=False)
                    If UseSubtotal Then
                        totalRowRng.Cells(1, cIdx).Formula = "=SUBTOTAL(9," & colAddr & ")"
                    Else
                        totalRowRng.Cells(1, cIdx).Formula = "=SUM(" & colAddr & ")"
                    End If
                    On Error Resume Next
                    totalRowRng.Cells(1, cIdx).NumberFormat = mDataBodyRange.Columns(cIdx).Cells(1, 1).NumberFormat
                    On Error GoTo 0
                End If
            Next i
        End If
    End If

    ' 3. Process AVERAGE / SUBTOTAL(1)
    If Not IsMissing(AvgColumns) And Not IsEmpty(AvgColumns) Then
        Dim avgIndices As Variant
        avgIndices = ResolveColIndices(AvgColumns)
        If UBound(avgIndices) >= LBound(avgIndices) Then
            For i = LBound(avgIndices) To UBound(avgIndices)
                cIdx = avgIndices(i)
                If cIdx >= 1 And cIdx <= mColumnCount Then
                    colAddr = mDataBodyRange.Columns(cIdx).Address(RowAbsolute:=False, ColumnAbsolute:=False)
                    If UseSubtotal Then
                        totalRowRng.Cells(1, cIdx).Formula = "=SUBTOTAL(1," & colAddr & ")"
                    Else
                        totalRowRng.Cells(1, cIdx).Formula = "=AVERAGE(" & colAddr & ")"
                    End If
                    On Error Resume Next
                    totalRowRng.Cells(1, cIdx).NumberFormat = mDataBodyRange.Columns(cIdx).Cells(1, 1).NumberFormat
                    On Error GoTo 0
                End If
            Next i
        End If
    End If

    ' 4. Process COUNTA / SUBTOTAL(3)
    If Not IsMissing(CountColumns) And Not IsEmpty(CountColumns) Then
        Dim cntIndices As Variant
        cntIndices = ResolveColIndices(CountColumns)
        If UBound(cntIndices) >= LBound(cntIndices) Then
            For i = LBound(cntIndices) To UBound(cntIndices)
                cIdx = cntIndices(i)
                If cIdx >= 1 And cIdx <= mColumnCount Then
                    colAddr = mDataBodyRange.Columns(cIdx).Address(RowAbsolute:=False, ColumnAbsolute:=False)
                    If UseSubtotal Then
                        totalRowRng.Cells(1, cIdx).Formula = "=SUBTOTAL(3," & colAddr & ")"
                    Else
                        totalRowRng.Cells(1, cIdx).Formula = "=COUNTA(" & colAddr & ")"
                    End If
                End If
            Next i
        End If
    End If

    ' 5. Expand internal table range to include new total row
    mRowCount = mRowCount + 1
    Dim totalRows As Long
    totalRows = mRowCount + IIf(mHasHeaders, 1, 0)
    Set mTableRange = mTopLeftCell.Resize(totalRows, mColumnCount)
    Set mDataBodyRange = mTopLeftCell.Offset(IIf(mHasHeaders, 1, 0), 0).Resize(mRowCount, mColumnCount)

    ' 6. Apply total row styling
    HighlightTotalRow TopBorder:=TopBorder, DoubleBottomBorder:=DoubleBottomBorder

    Set AddTotalRow = Me
End Function

' ------------------------------------------------------------------------------
' Flexible Row & Column Sizing Methods
' ------------------------------------------------------------------------------

' Auto-fits all table columns and applies extra width padding.
Public Function AutoFitColumns(Optional ByVal Padding As Double = 3#) As cTableStyler
    If mTableRange Is Nothing Then
        Set AutoFitColumns = Me
        Exit Function
    End If

    On Error Resume Next
    mTableRange.EntireColumn.AutoFit

    If Padding > 0# Then
        Dim c As Long
        For c = 1 To mColumnCount
            mTableRange.Columns(c).ColumnWidth = mTableRange.Columns(c).ColumnWidth + Padding
        Next c
    End If
    On Error GoTo 0

    Set AutoFitColumns = Me
End Function

' Auto-fits row heights across the table (useful after text wrapping).
Public Function AutoFitRows() As cTableStyler
    If Not mTableRange Is Nothing Then
        On Error Resume Next
        mTableRange.EntireRow.AutoFit
        On Error GoTo 0
    End If
    Set AutoFitRows = Me
End Function

' Sets ColumnWidth for specific columns by name, 1-based index, array, comma-list, or wildcard pattern ("Day *").
Public Function SetColumnWidth(ByVal ColumnKeyOrPattern As Variant, ByVal Width As Double) As cTableStyler
    If mTableRange Is Nothing Or Width <= 0# Then
        Set SetColumnWidth = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    If UBound(colIndices) >= LBound(colIndices) Then
        Dim i As Long
        For i = LBound(colIndices) To UBound(colIndices)
            Dim colIdx As Long
            colIdx = colIndices(i)
            If colIdx >= 1 And colIdx <= mColumnCount Then
                mTableRange.Columns(colIdx).ColumnWidth = Width
            End If
        Next i
    End If

    Set SetColumnWidth = Me
End Function

' Auto-fits columns in a matching group (e.g. "Day *", Array(...)), measures the maximum width,
' and sets ALL columns in that group to that exact same uniform width (+ optional padding).
Public Function SetUniformColumnWidth(ByVal ColumnKeyOrPattern As Variant, _
                                     Optional ByVal Padding As Double = 1.5#, _
                                     Optional ByVal MinWidth As Double = 0#) As cTableStyler
    If mTableRange Is Nothing Then
        Set SetUniformColumnWidth = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    If UBound(colIndices) < LBound(colIndices) Then
        Set SetUniformColumnWidth = Me
        Exit Function
    End If

    ' 1. AutoFit only the columns in this group to calculate natural content widths
    Dim i As Long, colIdx As Long
    Dim maxW As Double
    maxW = MinWidth

    On Error Resume Next
    For i = LBound(colIndices) To UBound(colIndices)
        colIdx = colIndices(i)
        If colIdx >= 1 And colIdx <= mColumnCount Then
            mTableRange.Columns(colIdx).EntireColumn.AutoFit
            Dim curW As Double
            curW = mTableRange.Columns(colIdx).ColumnWidth
            If curW > maxW Then maxW = curW
        End If
    Next i
    On Error GoTo 0

    ' 2. Apply uniform width across the entire group
    Dim targetW As Double
    targetW = maxW + Padding
    For i = LBound(colIndices) To UBound(colIndices)
        colIdx = colIndices(i)
        If colIdx >= 1 And colIdx <= mColumnCount Then
            mTableRange.Columns(colIdx).ColumnWidth = targetW
        End If
    Next i

    Set SetUniformColumnWidth = Me
End Function

' Sets a uniform column width across all columns in the table in 1 COM call.
Public Function SetAllColumnWidths(ByVal Width As Double) As cTableStyler
    If Not mTableRange Is Nothing And Width > 0# Then
        mTableRange.Columns.ColumnWidth = Width
    End If
    Set SetAllColumnWidths = Me
End Function

' Hides or unhides specific table columns by key or pattern (e.g. "D06,D07" or "*Notes*").
Public Function HideColumn(ByVal ColumnKeyOrPattern As Variant, _
                           Optional ByVal IsHidden As Boolean = True) As cTableStyler
    If mTableRange Is Nothing Or mColumnCount = 0 Then
        Set HideColumn = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    Dim i As Long, cIdx As Long
    For i = LBound(colIndices) To UBound(colIndices)
        cIdx = colIndices(i)
        If cIdx >= 1 And cIdx <= mColumnCount Then
            mTableRange.Columns(cIdx).EntireColumn.Hidden = IsHidden
        End If
    Next i

    Set HideColumn = Me
End Function

' Highlights entire row when cell condition in ColumnKey is satisfied.
Public Function HighlightRowCondition(ByVal ColumnKey As Variant, _
                                      ByVal Op As String, _
                                      ByVal Val As Variant, _
                                      Optional ByVal FillColor As Long = 13561798, _
                                      Optional ByVal FontColor As Long = 1875718, _
                                      Optional ByVal Bold As Boolean = False) As cTableStyler
    If mDataBodyRange Is Nothing Or mColumnCount = 0 Then
        Set HighlightRowCondition = Me
        Exit Function
    End If

    Dim cIdx As Long
    cIdx = ResolveColIndex(ColumnKey)
    If cIdx < 1 Or cIdx > mColumnCount Then
        Set HighlightRowCondition = Me
        Exit Function
    End If

    Dim colLetter As String
    colLetter = ColLetterFromIndex(mTopLeftCell.Column + cIdx - 1)
    Dim firstRow As Long
    firstRow = mDataBodyRange.Row

    Dim fmla As String
    Dim valStr As String
    If IsNumeric(Val) Then
        valStr = CStr(Val)
    Else
        valStr = """" & Replace(CStr(Val), """", """""") & """"
    End If

    Select Case UCase$(Trim$(Op))
        Case "=", "==", "EQUALS": fmla = "=$" & colLetter & firstRow & "=" & valStr
        Case "<>", "!=", "NOT_EQUALS": fmla = "=$" & colLetter & firstRow & "<>" & valStr
        Case ">", "GREATER": fmla = "=$" & colLetter & firstRow & ">" & valStr
        Case ">=", "GREATER_OR_EQUAL": fmla = "=$" & colLetter & firstRow & ">=" & valStr
        Case "<", "LESS": fmla = "=$" & colLetter & firstRow & "<" & valStr
        Case "<=", "LESS_OR_EQUAL": fmla = "=$" & colLetter & firstRow & "<=" & valStr
        Case Else: fmla = "=$" & colLetter & firstRow & "=" & valStr
    End Select

    On Error Resume Next
    Dim fc As Object
    ' xlExpression = 2
    Set fc = mDataBodyRange.FormatConditions.Add(2, , fmla)
    If Not fc Is Nothing Then
        If FillColor >= 0 Then fc.Interior.Color = FillColor
        If FontColor >= 0 Then fc.Font.Color = FontColor
        If Bold Then fc.Font.Bold = True
    End If
    On Error GoTo 0

    Set HighlightRowCondition = Me
End Function

' Adds an Excel In-Cell Data Bar to a column.
Public Function ApplyDataBars(ByVal ColumnKey As Variant, _
                              Optional ByVal BarColor As Long = 15773696) As cTableStyler
    If mDataBodyRange Is Nothing Or mColumnCount = 0 Then
        Set ApplyDataBars = Me
        Exit Function
    End If

    Dim cIdx As Long
    cIdx = ResolveColIndex(ColumnKey)
    If cIdx < 1 Or cIdx > mColumnCount Then
        Set ApplyDataBars = Me
        Exit Function
    End If

    Dim colRng As Object
    Set colRng = mDataBodyRange.Columns(cIdx)

    On Error Resume Next
    Dim db As Object
    ' xlDatabar = 4
    Set db = colRng.FormatConditions.AddDatabar
    If Not db Is Nothing Then
        db.BarColor.Color = BarColor
    End If
    On Error GoTo 0

    Set ApplyDataBars = Me
End Function

' Adds a 2-color gradient Color Scale across a column (e.g. Min to Max heatmap).
Public Function ApplyColorScale(ByVal ColumnKey As Variant, _
                                Optional ByVal MinColor As Long = 16777215, _
                                Optional ByVal MaxColor As Long = 13561798) As cTableStyler
    If mDataBodyRange Is Nothing Or mColumnCount = 0 Then
        Set ApplyColorScale = Me
        Exit Function
    End If

    Dim cIdx As Long
    cIdx = ResolveColIndex(ColumnKey)
    If cIdx < 1 Or cIdx > mColumnCount Then
        Set ApplyColorScale = Me
        Exit Function
    End If

    Dim colRng As Object
    Set colRng = mDataBodyRange.Columns(cIdx)

    On Error Resume Next
    Dim cs As Object
    ' xlColorScale = 3
    Set cs = colRng.FormatConditions.AddColorScale(2)
    If Not cs Is Nothing Then
        If MinColor >= 0 Then cs.ColorScaleCriteria(1).FormatColor.Color = MinColor
        If MaxColor >= 0 Then cs.ColorScaleCriteria(2).FormatColor.Color = MaxColor
    End If
    On Error GoTo 0

    Set ApplyColorScale = Me
End Function

' Sets row height specifically on the header row in 1 COM call.
Public Function SetHeaderRowHeight(ByVal Height As Double) As cTableStyler
    If Not mHeaderRange Is Nothing And Height > 0# Then
        mHeaderRange.RowHeight = Height
    End If
    Set SetHeaderRowHeight = Me
End Function

' Sets row height uniformly across all data rows (employee records) in 1 COM call.
Public Function SetDataRowHeight(ByVal Height As Double) As cTableStyler
    If Not mDataBodyRange Is Nothing And Height > 0# Then
        mDataBodyRange.RowHeight = Height
    End If
    Set SetDataRowHeight = Me
End Function

' Identifies section divider rows in a column by pattern (e.g. "[ TEAM: * ]" or "[ * ]")
' and sets their row height and optional styling (e.g. larger height or background for section dividers).
Public Function SetSectionRowHeight(ByVal ColumnKey As Variant, _
                                    ByVal MatchPattern As String, _
                                    ByVal Height As Double, _
                                    Optional ByVal Bold As Boolean = True, _
                                    Optional ByVal BgColor As Long = -1, _
                                    Optional ByVal FontColor As Long = -1) As cTableStyler
    If mDataBodyRange Is Nothing Or mRowCount = 0 Or Height <= 0# Then
        Set SetSectionRowHeight = Me
        Exit Function
    End If

    Dim colIdx As Long
    colIdx = ResolveColIndex(ColumnKey)
    If colIdx < 1 Or colIdx > mColumnCount Then
        Err.Raise 9, "cTableStyler.SetSectionRowHeight", "Column index out of range: " & CStr(ColumnKey)
    End If

    Dim didBegin As Boolean
    If Not mInBatchOperation Then
        Me.BeginUpdate
        didBegin = True
    End If
    On Error GoTo CleanUp

    ' Read entire column values in 1 COM call
    Dim colVals As Variant
    colVals = mDataBodyRange.Columns(colIdx).Value2

    Dim appObj As Object
    Set appObj = mWorksheet.Application

    Dim uSection As Object, cSection As Long, flushRng As Object
    Dim r As Long, rowText As String
    For r = 1 To mRowCount
        If mRowCount = 1 Then
            rowText = mSafeGuard.SafeStr(colVals)
        Else
            rowText = mSafeGuard.SafeStr(colVals(r, 1))
        End If

        Dim isMatch As Boolean
        isMatch = (rowText Like MatchPattern)
        If Not isMatch And (InStr(MatchPattern, "[") > 0 Or InStr(MatchPattern, "]") > 0) Then
            Dim safePat As String
            safePat = Replace(MatchPattern, "[", Chr$(1))
            safePat = Replace(safePat, "]", "[]]")
            safePat = Replace(safePat, Chr$(1), "[[]")
            isMatch = (rowText Like safePat)
        End If
        If Not isMatch And InStr(MatchPattern, "*") = 0 And InStr(MatchPattern, "?") = 0 Then
            isMatch = (InStr(1, rowText, MatchPattern, vbTextCompare) > 0)
        End If

        If isMatch Then
            Set flushRng = AppendToUnionBucket(appObj, uSection, cSection, mDataBodyRange.Rows(r), 50)
            If Not flushRng Is Nothing Then
                ApplySectionRowStyle flushRng, Height, Bold, BgColor, FontColor
            End If
        End If
    Next r

    If Not uSection Is Nothing Then
        ApplySectionRowStyle uSection, Height, Bold, BgColor, FontColor
        Set uSection = Nothing
    End If

CleanUp:
    Dim errNum As Long, errDesc As String, errSrc As String
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    If didBegin Then Me.EndUpdate
    On Error GoTo 0
    If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
    Set SetSectionRowHeight = Me
End Function

' Sets WrapText property for specific columns (array, pattern, or single column).
Public Function SetWrapText(ByVal ColumnKeyOrPattern As Variant, Optional ByVal Wrap As Boolean = True) As cTableStyler
    If mTableRange Is Nothing Then
        Set SetWrapText = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    If UBound(colIndices) >= LBound(colIndices) Then
        Dim i As Long
        For i = LBound(colIndices) To UBound(colIndices)
            Dim colIdx As Long
            colIdx = colIndices(i)
            If colIdx >= 1 And colIdx <= mColumnCount Then
                If Not mDataBodyRange Is Nothing Then
                    mDataBodyRange.Columns(colIdx).WrapText = Wrap
                End If
            End If
        Next i
    End If

    Set SetWrapText = Me
End Function

' Sets WrapText on the header row to allow multi-line column titles.
Public Function SetHeaderWrapText(Optional ByVal Wrap As Boolean = True) As cTableStyler
    If Not mHeaderRange Is Nothing Then
        mHeaderRange.WrapText = Wrap
    End If
    Set SetHeaderWrapText = Me
End Function

' ------------------------------------------------------------------------------
' Conditional Status Highlighting, Freeze Panes & Typography
' ------------------------------------------------------------------------------

' Applies conditional formatting rule on specified column(s) matching a status or KPI value.
' Supports exact text/numeric comparison. ColumnKeyOrPattern can be name, index, array, or wildcard ("Day *").
Public Function HighlightValues(ByVal ColumnKeyOrPattern As Variant, _
                                ByVal ValueToMatch As Variant, _
                                ByVal BgColor As Long, _
                                Optional ByVal FontColor As Long = -1, _
                                Optional ByVal Bold As Boolean = False) As cTableStyler
    If mDataBodyRange Is Nothing Or mRowCount = 0 Then
        Set HighlightValues = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    If UBound(colIndices) < LBound(colIndices) Then
        Set HighlightValues = Me
        Exit Function
    End If

    Const xlCellValue As Long = 1
    Const xlEqual As Long = 3

    Dim formulaStr As String
    If VarType(ValueToMatch) = vbString Then
        formulaStr = Chr$(34) & CStr(ValueToMatch) & Chr$(34)
    Else
        formulaStr = CStr(ValueToMatch)
    End If

    Dim i As Long, colIdx As Long
    For i = LBound(colIndices) To UBound(colIndices)
        colIdx = colIndices(i)
        If colIdx >= 1 And colIdx <= mColumnCount Then
            Dim colRng As Object
            Set colRng = mDataBodyRange.Columns(colIdx)

            Dim fc As Object
            Set fc = colRng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:=formulaStr)
            fc.Interior.Color = BgColor
            If FontColor >= 0 Then fc.Font.Color = FontColor
            If Bold Then fc.Font.Bold = True
        End If
    Next i

    Set HighlightValues = Me
End Function

' Applies conditional formatting based on comparison operators (>, <, >=, <=, =, <>, BETWEEN, NOT_BETWEEN).
' Supports numeric thresholds and range boundaries across single columns, comma-delimited strings, or wildcards.
Public Function HighlightCondition(ByVal ColumnKeyOrPattern As Variant, _
                                   ByVal Operator As Variant, _
                                   ByVal Formula1 As Variant, _
                                   ByVal BgColor As Long, _
                                   Optional ByVal FontColor As Long = -1, _
                                   Optional ByVal Bold As Boolean = False, _
                                   Optional ByVal Formula2 As Variant) As cTableStyler
    If mDataBodyRange Is Nothing Or mRowCount = 0 Then
        Set HighlightCondition = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    If UBound(colIndices) < LBound(colIndices) Then
        Set HighlightCondition = Me
        Exit Function
    End If

    Const xlCellValue As Long = 1
    Const xlBetween As Long = 1
    Const xlNotBetween As Long = 2
    Const xlEqual As Long = 3
    Const xlNotEqual As Long = 4
    Const xlGreater As Long = 5
    Const xlLess As Long = 6
    Const xlGreaterEqual As Long = 7
    Const xlLessEqual As Long = 8

    Dim opCode As Long
    If IsNumeric(Operator) Then
        opCode = CLng(Operator)
    Else
        Select Case UCase$(Trim$(CStr(Operator)))
            Case ">", "GT", "GREATER": opCode = xlGreater
            Case "<", "LT", "LESS": opCode = xlLess
            Case ">=", "GTE", "GE", "GREATER_EQUAL": opCode = xlGreaterEqual
            Case "<=", "LTE", "LE", "LESS_EQUAL": opCode = xlLessEqual
            Case "=", "==", "EQ", "EQUAL": opCode = xlEqual
            Case "<>", "!=", "NE", "NOT_EQUAL": opCode = xlNotEqual
            Case "BETWEEN": opCode = xlBetween
            Case "NOT_BETWEEN", "NOT BETWEEN": opCode = xlNotBetween
            Case Else: opCode = xlEqual
        End Select
    End If

    Dim f1Str As String, f2Str As String
    If VarType(Formula1) = vbString And Not IsNumeric(Formula1) Then
        f1Str = Chr$(34) & CStr(Formula1) & Chr$(34)
    Else
        f1Str = CStr(Formula1)
    End If

    If Not IsMissing(Formula2) And Not IsEmpty(Formula2) Then
        If VarType(Formula2) = vbString And Not IsNumeric(Formula2) Then
            f2Str = Chr$(34) & CStr(Formula2) & Chr$(34)
        Else
            f2Str = CStr(Formula2)
        End If
    End If

    Dim i As Long, cIdx As Long
    For i = LBound(colIndices) To UBound(colIndices)
        cIdx = colIndices(i)
        If cIdx >= 1 And cIdx <= mColumnCount Then
            Dim colRng As Object
            Set colRng = mDataBodyRange.Columns(cIdx)
            Dim fc As Object
            If opCode = xlBetween Or opCode = xlNotBetween Then
                Set fc = colRng.FormatConditions.Add(Type:=xlCellValue, Operator:=opCode, Formula1:=f1Str, Formula2:=f2Str)
            Else
                Set fc = colRng.FormatConditions.Add(Type:=xlCellValue, Operator:=opCode, Formula1:=f1Str)
            End If
            fc.Interior.Color = BgColor
            If FontColor >= 0 Then fc.Font.Color = FontColor
            If Bold Then fc.Font.Bold = True
        End If
    Next i

    Set HighlightCondition = Me
End Function

' Freezes worksheet panes at the boundary of the table (header row and leading columns).
Public Function FreezePanes(Optional ByVal FreezeRows As Long = 1, _
                            Optional ByVal FreezeCols As Long = 0) As cTableStyler
    If mTopLeftCell Is Nothing Then
        Set FreezePanes = Me
        Exit Function
    End If

    On Error Resume Next
    Dim appObj As Object
    Set appObj = mWorksheet.Application
    mWorksheet.Activate
    appObj.ActiveWindow.FreezePanes = False

    Dim splitRow As Long, splitCol As Long
    splitRow = mTopLeftCell.Row + FreezeRows
    splitCol = mTopLeftCell.Column + FreezeCols

    mWorksheet.Cells(splitRow, splitCol).Select
    appObj.ActiveWindow.FreezePanes = True
    On Error GoTo 0

    Set FreezePanes = Me
End Function

' Sets font name and sizes across the entire table, data body, and header row.
Public Function SetFont(Optional ByVal FontName As String = "Segoe UI", _
                        Optional ByVal DataSize As Double = 10#, _
                        Optional ByVal HeaderSize As Double = 11#) As cTableStyler
    If Not mTableRange Is Nothing And Len(Trim$(FontName)) > 0 Then
        mTableRange.Font.Name = FontName
    End If
    If Not mDataBodyRange Is Nothing And DataSize > 0# Then
        mDataBodyRange.Font.Size = DataSize
    End If
    If Not mHeaderRange Is Nothing And HeaderSize > 0# Then
        mHeaderRange.Font.Size = HeaderSize
    End If
    Set SetFont = Me
End Function

' Toggles worksheet gridlines visibility.
Public Function SetGridlines(Optional ByVal Visible As Boolean = True) As cTableStyler
    If Not mWorksheet Is Nothing Then
        On Error Resume Next
        mWorksheet.Activate
        mWorksheet.Application.ActiveWindow.DisplayGridlines = Visible
        On Error GoTo 0
    End If
    Set SetGridlines = Me
End Function

' Renders super-header group banners (using xlCenterAcrossSelection) above table columns.
' GroupSpecs: array of Array(Label, StartColKey, EndColKey [, BgColor]).
Public Function ApplyColumnGroupBanner(ByVal GroupSpecs As Variant, _
                                       Optional ByVal HeaderRowOffset As Long = -1, _
                                       Optional ByVal RowHeight As Double = 20#, _
                                       Optional ByVal FontColor As Long = 16777215) As cTableStyler
    If mTableRange Is Nothing Or mColumnCount = 0 Or Not IsArray(GroupSpecs) Then
        Set ApplyColumnGroupBanner = Me
        Exit Function
    End If

    Dim bannerRow As Long
    bannerRow = mTopLeftCell.Row + HeaderRowOffset
    If bannerRow < 1 Then
        Set ApplyColumnGroupBanner = Me
        Exit Function
    End If

    If RowHeight > 0# Then mWorksheet.Rows(bannerRow).RowHeight = RowHeight

    Dim i As Long, idxNum As Long
    idxNum = 0
    For i = LBound(GroupSpecs) To UBound(GroupSpecs)
        Dim spec As Variant
        spec = GroupSpecs(i)
        If IsArray(spec) Then
            idxNum = idxNum + 1
            Dim lb As Long, ub As Long
            lb = LBound(spec)
            ub = UBound(spec)
            Dim lbl As String, cStart As Long, cEnd As Long, bgClr As Long
            lbl = CStr(spec(lb))
            cStart = ResolveColIndex(spec(lb + 1))
            cEnd = ResolveColIndex(spec(lb + 2))
            If ub >= lb + 3 Then
                bgClr = CLng(spec(lb + 3))
            Else
                bgClr = IIf((idxNum Mod 2) = 1, RGB(30, 41, 59), RGB(51, 65, 85))
            End If

            If cStart >= 1 And cEnd >= cStart And cEnd <= mColumnCount Then
                Dim absColStart As Long, absColEnd As Long
                absColStart = mTopLeftCell.Column + cStart - 1
                absColEnd = mTopLeftCell.Column + cEnd - 1
                Dim grpRng As Object
                Set grpRng = mWorksheet.Range(mWorksheet.Cells(bannerRow, absColStart), mWorksheet.Cells(bannerRow, absColEnd))
                mWorksheet.Cells(bannerRow, absColStart).Value = lbl
                grpRng.HorizontalAlignment = IIf(absColEnd > absColStart, 7, -4108) ' xlCenterAcrossSelection / xlCenter
                grpRng.VerticalAlignment = -4108
                grpRng.Font.Name = "Segoe UI"
                grpRng.Font.Size = 9
                grpRng.Font.Bold = True
                grpRng.Font.Color = FontColor
                grpRng.Interior.Color = bgClr
                ApplyBoxBorders grpRng, 2, RGB(148, 163, 184)
            End If
        End If
    Next i

    Set ApplyColumnGroupBanner = Me
End Function

' Applies vertical xlMedium divider borders across column groups and subtle alternating fill on even groups.
' GroupSpecs: array of Array(LabelOrUnused, StartColKey, EndColKey [, BgColor]).
Public Function ApplyColumnGroupGrid(ByVal GroupSpecs As Variant, _
                                     Optional ByVal SuperHeaderRowOffset As Long = -1, _
                                     Optional ByVal DividerColor As Long = 6903111, _
                                     Optional ByVal EvenGroupFillColor As Long = 16381425, _
                                     Optional ByVal IncludeLeftEdge As Boolean = True) As cTableStyler
    If mTableRange Is Nothing Or mColumnCount = 0 Or Not IsArray(GroupSpecs) Then
        Set ApplyColumnGroupGrid = Me
        Exit Function
    End If

    Const xlContinuous As Long = 1
    Const xlMedium As Long = -4138
    Const xlEdgeLeft As Long = 7
    Const xlEdgeRight As Long = 10

    Dim topRow As Long, bottomRow As Long
    topRow = mTopLeftCell.Row + SuperHeaderRowOffset
    If topRow < 1 Then topRow = mTopLeftCell.Row
    bottomRow = mTopLeftCell.Row + IIf(mHasHeaders, 1, 0) + mRowCount - 1
    Dim pureRows As Long
    pureRows = PureDataRowCount()

    Dim i As Long, grpNum As Long
    grpNum = 0
    For i = LBound(GroupSpecs) To UBound(GroupSpecs)
        Dim spec As Variant
        spec = GroupSpecs(i)
        If IsArray(spec) Then
            grpNum = grpNum + 1
            Dim lb As Long
            lb = LBound(spec)
            Dim cStart As Long, cEnd As Long
            cStart = ResolveColIndex(spec(lb + 1))
            cEnd = ResolveColIndex(spec(lb + 2))
            If cStart >= 1 And cEnd >= cStart And cEnd <= mColumnCount Then
                Dim absColStart As Long, absColEnd As Long
                absColStart = mTopLeftCell.Column + cStart - 1
                absColEnd = mTopLeftCell.Column + cEnd - 1

                If grpNum = 1 And IncludeLeftEdge Then
                    Dim leftRng As Object
                    Set leftRng = mWorksheet.Range(mWorksheet.Cells(topRow, absColStart), mWorksheet.Cells(bottomRow, absColStart))
                    With leftRng.Borders(xlEdgeLeft)
                        .LineStyle = xlContinuous
                        .Weight = xlMedium
                        .Color = DividerColor
                    End With
                End If

                If (grpNum Mod 2) = 0 And pureRows > 0 And Not mDataBodyRange Is Nothing Then
                    Dim bodyStartRow As Long
                    bodyStartRow = mDataBodyRange.Row
                    Dim fillRng As Object
                    Set fillRng = mWorksheet.Range(mWorksheet.Cells(bodyStartRow, absColStart), mWorksheet.Cells(bodyStartRow + pureRows - 1, absColEnd))
                    fillRng.Interior.Color = EvenGroupFillColor
                End If

                Dim rightRng As Object
                Set rightRng = mWorksheet.Range(mWorksheet.Cells(topRow, absColEnd), mWorksheet.Cells(bottomRow, absColEnd))
                With rightRng.Borders(xlEdgeRight)
                    .LineStyle = xlContinuous
                    .Weight = xlMedium
                    .Color = DividerColor
                End With
            End If
        End If
    Next i

    Set ApplyColumnGroupGrid = Me
End Function

' Convenience preset for monthly daily calendar grids (WEEK 1..W5 + SUMMARY, weekly borders, active highlights, unused day dimming).
Public Function ApplyWeeklyCalendarGrid(ByVal FirstDayColKey As Variant, _
                                        ByVal DaysInMonth As Long, _
                                        Optional ByVal MaxDayCols As Long = 31, _
                                        Optional ByVal SummaryStartColKey As Variant = Empty, _
                                        Optional ByVal SummaryEndColKey As Variant = Empty, _
                                        Optional ByVal SuperHeaderRowOffset As Long = -1) As cTableStyler
    If mTableRange Is Nothing Or mColumnCount = 0 Or DaysInMonth < 1 Then
        Set ApplyWeeklyCalendarGrid = Me
        Exit Function
    End If

    Dim firstDayIdx As Long, lastActiveDayIdx As Long
    firstDayIdx = ResolveColIndex(FirstDayColKey)
    If firstDayIdx < 1 Or firstDayIdx > mColumnCount Then
        Set ApplyWeeklyCalendarGrid = Me
        Exit Function
    End If
    lastActiveDayIdx = firstDayIdx + DaysInMonth - 1
    If lastActiveDayIdx > mColumnCount Then lastActiveDayIdx = mColumnCount
    If lastActiveDayIdx < firstDayIdx Then
        Set ApplyWeeklyCalendarGrid = Me
        Exit Function
    End If

    Dim pureRows As Long
    pureRows = PureDataRowCount()

    ' Center daily values and apply >=1 emerald highlight on active day columns
    If pureRows > 0 And Not mDataBodyRange Is Nothing Then
        Dim activeDataRng As Object
        Set activeDataRng = mWorksheet.Range(mDataBodyRange.Cells(1, firstDayIdx), mDataBodyRange.Cells(pureRows, lastActiveDayIdx))
        activeDataRng.HorizontalAlignment = -4108
        activeDataRng.NumberFormat = "#,##0;-#,##0;""-"""

        On Error Resume Next
        activeDataRng.FormatConditions.Delete
        Dim cf As Object
        Set cf = activeDataRng.FormatConditions.Add(1, 5, "1") ' xlCellValue, xlGreaterEqual
        If Not cf Is Nothing Then
            cf.Interior.Color = RGB(220, 252, 231)
            cf.Font.Color = RGB(22, 101, 52)
            cf.Font.Bold = True
        End If
        On Error GoTo 0
    End If

    ' Center total row daily values
    If mTotalRowHighlighted And Not mDataBodyRange Is Nothing Then
        Dim totalDayRng As Object
        Set totalDayRng = mWorksheet.Range(mDataBodyRange.Cells(mRowCount, firstDayIdx), mDataBodyRange.Cells(mRowCount, lastActiveDayIdx))
        totalDayRng.HorizontalAlignment = -4108
        totalDayRng.NumberFormat = "#,##0"
    End If

    ' Build week group descriptors (W1..W5)
    Dim weekSpecs() As Variant
    Dim specCount As Long
    specCount = 0
    Dim w As Long, wkStartDay As Long, wkEndDay As Long
    For w = 1 To 5
        wkStartDay = (w - 1) * 7 + 1
        If wkStartDay <= DaysInMonth Then
            wkEndDay = w * 7
            If wkEndDay > DaysInMonth Then wkEndDay = DaysInMonth

            Dim wkLabel As String
            If (wkEndDay - wkStartDay + 1) >= 4 Then
                wkLabel = "WEEK " & CStr(w) & " (D" & Format$(wkStartDay, "00") & "-D" & Format$(wkEndDay, "00") & ")"
            ElseIf (wkEndDay - wkStartDay + 1) >= 2 Then
                wkLabel = "W" & CStr(w) & " (" & Format$(wkStartDay, "00") & "-" & Format$(wkEndDay, "00") & ")"
            Else
                wkLabel = "W" & CStr(w)
            End If

            specCount = specCount + 1
            ReDim Preserve weekSpecs(0 To specCount - 1)
            weekSpecs(specCount - 1) = Array(wkLabel, firstDayIdx + wkStartDay - 1, firstDayIdx + wkEndDay - 1, _
                                             IIf((w Mod 2) = 1, RGB(30, 41, 59), RGB(51, 65, 85)))
        End If
    Next w

    If specCount > 0 Then
        ApplyColumnGroupBanner weekSpecs, SuperHeaderRowOffset, 20#, RGB(255, 255, 255)
        ApplyColumnGroupGrid weekSpecs, SuperHeaderRowOffset, RGB(71, 85, 105), RGB(241, 245, 249), True
    End If

    ' Dim trailing padded day columns if month has fewer days than MaxDayCols
    If DaysInMonth < MaxDayCols Then
        Dim padStartIdx As Long, padEndIdx As Long
        padStartIdx = firstDayIdx + DaysInMonth
        padEndIdx = firstDayIdx + MaxDayCols - 1
        If padEndIdx > mColumnCount Then padEndIdx = mColumnCount
        If padEndIdx >= padStartIdx Then
            Dim padDividerRng As Object
            Dim topPadRow As Long, botPadRow As Long
            topPadRow = mTopLeftCell.Row + SuperHeaderRowOffset
            If topPadRow < 1 Then topPadRow = mTopLeftCell.Row
            botPadRow = mTopLeftCell.Row + IIf(mHasHeaders, 1, 0) + mRowCount - 1

            DimColumns padStartIdx, padEndIdx, "-", RGB(226, 232, 240), RGB(148, 163, 184), SuperHeaderRowOffset
            Set padDividerRng = mWorksheet.Range(mWorksheet.Cells(topPadRow, mTopLeftCell.Column + padEndIdx - 1), _
                                                 mWorksheet.Cells(botPadRow, mTopLeftCell.Column + padEndIdx - 1))
            With padDividerRng.Borders(10) ' xlEdgeRight
                .LineStyle = 1
                .Weight = -4138 ' xlMedium
                .Color = RGB(71, 85, 105)
            End With
        End If
    End If

    ' Format optional Summary super-header & columns
    If Not IsMissing(SummaryStartColKey) And Not IsEmpty(SummaryStartColKey) Then
        Dim sumStartIdx As Long, sumEndIdx As Long
        sumStartIdx = ResolveColIndex(SummaryStartColKey)
        If IsMissing(SummaryEndColKey) Or IsEmpty(SummaryEndColKey) Then
            sumEndIdx = sumStartIdx
        Else
            sumEndIdx = ResolveColIndex(SummaryEndColKey)
        End If
        Dim sumSpec(0 To 0) As Variant
        sumSpec(0) = Array("SUMMARY", sumStartIdx, sumEndIdx, RGB(15, 23, 42))
        ApplyColumnGroupBanner sumSpec, SuperHeaderRowOffset, 20#, RGB(255, 255, 255)

        If Not mDataBodyRange Is Nothing Then
            mDataBodyRange.Columns(sumStartIdx).NumberFormat = "#,##0"
            mDataBodyRange.Columns(sumStartIdx).Font.Bold = True
            If sumEndIdx > sumStartIdx Then
                mDataBodyRange.Columns(sumEndIdx).NumberFormat = "0.0"
            End If
        End If
    End If

    Set ApplyWeeklyCalendarGrid = Me
End Function

' Spotlights a specific column (e.g., Today) with distinct header fill, body tint, and medium vertical borders.
Public Function SpotlightColumn(ByVal ColumnKey As Variant, _
                                Optional ByVal HeaderBgColor As Long = 423897, _
                                Optional ByVal BodyBgColor As Long = 13104382, _
                                Optional ByVal BorderColor As Long = 423897, _
                                Optional ByVal HeaderFontColor As Long = 16777215) As cTableStyler
    If mTableRange Is Nothing Or mColumnCount = 0 Then
        Set SpotlightColumn = Me
        Exit Function
    End If

    Dim cIdx As Long
    cIdx = ResolveColIndex(ColumnKey)
    If cIdx < 1 Or cIdx > mColumnCount Then
        Set SpotlightColumn = Me
        Exit Function
    End If

    If Not mHeaderRange Is Nothing Then
        With mHeaderRange.Cells(1, cIdx)
            .Interior.Color = HeaderBgColor
            .Font.Color = HeaderFontColor
            .Font.Bold = True
        End With
    End If

    Dim pureRows As Long
    pureRows = PureDataRowCount()
    If pureRows > 0 And Not mDataBodyRange Is Nothing Then
        Dim bodyRng As Object
        Set bodyRng = mWorksheet.Range(mDataBodyRange.Cells(1, cIdx), mDataBodyRange.Cells(pureRows, cIdx))
        bodyRng.Interior.Color = BodyBgColor
    End If

    Dim fullColRng As Object
    Set fullColRng = mTableRange.Columns(cIdx)
    With fullColRng.Borders(7) ' xlEdgeLeft
        .LineStyle = 1
        .Weight = -4138 ' xlMedium
        .Color = BorderColor
    End With
    With fullColRng.Borders(10) ' xlEdgeRight
        .LineStyle = 1
        .Weight = -4138 ' xlMedium
        .Color = BorderColor
    End With

    Set SpotlightColumn = Me
End Function

' Dims trailing or inactive columns (across optional super-header, header, data, and total row).
Public Function DimColumns(ByVal FromColKey As Variant, _
                           ByVal ToColKey As Variant, _
                           Optional ByVal PlaceholderText As String = "-", _
                           Optional ByVal BgColor As Long = 15788258, _
                           Optional ByVal FontColor As Long = 12100498, _
                           Optional ByVal SuperHeaderRowOffset As Long = -1) As cTableStyler
    If mTableRange Is Nothing Or mColumnCount = 0 Then
        Set DimColumns = Me
        Exit Function
    End If

    Dim cFrom As Long, cTo As Long
    cFrom = ResolveColIndex(FromColKey)
    cTo = ResolveColIndex(ToColKey)
    If cFrom < 1 Or cTo < cFrom Or cTo > mColumnCount Then
        Set DimColumns = Me
        Exit Function
    End If

    Dim didBegin As Boolean
    If Not mInBatchOperation Then
        Me.BeginUpdate
        didBegin = True
    End If
    On Error GoTo CleanUp

    Dim absFrom As Long, absTo As Long
    absFrom = mTopLeftCell.Column + cFrom - 1
    absTo = mTopLeftCell.Column + cTo - 1

    Dim topRow As Long, bottomRow As Long
    topRow = mTopLeftCell.Row + SuperHeaderRowOffset
    If topRow < 1 Then topRow = mTopLeftCell.Row
    bottomRow = mTopLeftCell.Row + IIf(mHasHeaders, 1, 0) + mRowCount - 1

    Dim dimRng As Object
    Set dimRng = mWorksheet.Range(mWorksheet.Cells(topRow, absFrom), mWorksheet.Cells(bottomRow, absTo))
    dimRng.Interior.Color = BgColor
    dimRng.Font.Color = FontColor
    dimRng.HorizontalAlignment = -4108

    If Len(PlaceholderText) > 0 And Not mDataBodyRange Is Nothing Then
        mWorksheet.Range(mDataBodyRange.Cells(1, cFrom), mDataBodyRange.Cells(mRowCount, cTo)).Value = PlaceholderText
    End If

CleanUp:
    Dim errNum As Long, errDesc As String, errSrc As String
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    If didBegin Then Me.EndUpdate
    On Error GoTo 0
    If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
    Set DimColumns = Me
End Function

' Applies styling rules read from an Excel Table (ListObject or Table Name across any sheet),
' Range, or cDataFrame. Supports Scope wildcards/lists, Priority sorting, {{param}} substitution,
' and BeginUpdate/EndUpdate batching for full performance.
Public Function ApplyStyleFromTable(ByVal StyleTableOrDf As Variant, _
                                     Optional ByVal TargetScope As String = "", _
                                     Optional ByVal Params As Variant = Empty, _
                                     Optional ByVal BatchUpdate As Boolean = True) As cTableStyler
    If mTableRange Is Nothing Or mColumnCount = 0 Then
        Set ApplyStyleFromTable = Me
        Exit Function
    End If

    Dim cfgDf As cDataFrame
    Set cfgDf = ResolveStyleConfigDf(StyleTableOrDf)
    If cfgDf.RowCount = 0 Then
        Set ApplyStyleFromTable = Me
        Exit Function
    End If

    Dim ruleCol As String, targetCol As String, valCol As String
    Dim opCol As String, fillCol As String, fontCol As String, enabledCol As String, scopeCol As String
    Dim prioCol As String, boldCol As String
    ruleCol = FindStyleColName(cfgDf, Array("RuleType", "Action", "Type", "Rule"))
    If Len(ruleCol) = 0 Then
        Err.Raise 5, "cTableStyler.ApplyStyleFromTable", "Style table requires a 'RuleType' (or 'Action'/'Type') column."
    End If

    targetCol = FindStyleColName(cfgDf, Array("Target", "Column", "ColumnKey", "Columns"))
    valCol = FindStyleColName(cfgDf, Array("Value", "Param", "Param1", "Format", "StyleValue"))
    opCol = FindStyleColName(cfgDf, Array("Operator", "Op", "Condition", "Param2"))
    fillCol = FindStyleColName(cfgDf, Array("FillColor", "BgColor", "Background", "Fill"))
    fontCol = FindStyleColName(cfgDf, Array("FontColor", "TextColor", "Color"))
    enabledCol = FindStyleColName(cfgDf, Array("Enabled", "Active", "IsEnabled"))
    scopeCol = FindStyleColName(cfgDf, Array("Scope", "Section", "TargetTable", "TableScope"))
    prioCol = FindStyleColName(cfgDf, Array("Priority", "Order", "Seq", "Sequence"))
    boldCol = FindStyleColName(cfgDf, Array("Bold", "IsBold"))

    ' Optional deterministic priority ordering (in-memory sort)
    If Len(prioCol) > 0 And cfgDf.RowCount > 1 Then
        Dim execDf As cDataFrame
        Set execDf = cfgDf.Clone()
        execDf.Sort prioCol, True
        Set cfgDf = execDf
    End If

    Dim paramDict As Object
    Set paramDict = BuildStyleParamDict(Params)

    Dim didBegin As Boolean
    didBegin = False
    If BatchUpdate And Not mInBatchOperation Then
        Me.BeginUpdate
        didBegin = True
    End If

    On Error GoTo ErrStyleTable
    Dim r As Long
    For r = 1 To cfgDf.RowCount
        If Len(enabledCol) > 0 Then
            If Not ParseStyleBool(cfgDf.Item(r, enabledCol), True) Then GoTo NextStyleRow
        End If

        ' Filter by Scope if specified (supports comma-separated lists and wildcards)
        If Len(scopeCol) > 0 And Len(Trim$(TargetScope)) > 0 Then
            If Not ScopeMatchesTarget(mSafeGuard.SafeStr(cfgDf.Item(r, scopeCol)), TargetScope) Then
                GoTo NextStyleRow
            End If
        End If

        Dim ruleType As String
        ruleType = UCase$(Trim$(mSafeGuard.SafeStr(cfgDf.Item(r, ruleCol))))
        If Len(ruleType) = 0 Then GoTo NextStyleRow

        Dim targetVal As String, paramVal As String, opVal As String
        If Len(targetCol) > 0 Then targetVal = Trim$(mSafeGuard.SafeStr(cfgDf.Item(r, targetCol))) Else targetVal = ""
        If Len(valCol) > 0 Then paramVal = Trim$(mSafeGuard.SafeStr(cfgDf.Item(r, valCol))) Else paramVal = ""
        If Len(opCol) > 0 Then opVal = Trim$(mSafeGuard.SafeStr(cfgDf.Item(r, opCol))) Else opVal = ""

        If Not paramDict Is Nothing Then
            targetVal = SubstituteStyleParams(targetVal, paramDict)
            paramVal = SubstituteStyleParams(paramVal, paramDict)
            opVal = SubstituteStyleParams(opVal, paramDict)
        End If

        Dim rawFill As Variant, rawFont As Variant
        If Len(fillCol) > 0 Then
            rawFill = cfgDf.Item(r, fillCol)
            If Not paramDict Is Nothing And VarType(rawFill) = vbString Then rawFill = SubstituteStyleParams(CStr(rawFill), paramDict)
        End If
        If Len(fontCol) > 0 Then
            rawFont = cfgDf.Item(r, fontCol)
            If Not paramDict Is Nothing And VarType(rawFont) = vbString Then rawFont = SubstituteStyleParams(CStr(rawFont), paramDict)
        End If

        Dim fillClr As Long, fontClr As Long
        If Len(fillCol) > 0 Then fillClr = ParseStyleColor(rawFill, -1) Else fillClr = -1
        If Len(fontCol) > 0 Then fontClr = ParseStyleColor(rawFont, -1) Else fontClr = -1

        Dim isRowBold As Boolean
        isRowBold = False
        If Len(boldCol) > 0 Then isRowBold = ParseStyleBool(cfgDf.Item(r, boldCol), False)

        Select Case ruleType
            Case "THEME"
                Dim thmName As String
                thmName = IIf(Len(paramVal) > 0, paramVal, targetVal)
                If Len(thmName) > 0 Then Me.ApplyTheme thmName
            Case "REGISTERTHEME"
                If Len(targetVal) > 0 And fillClr >= 0 Then
                    Dim regFont As Long, regZebra As Long, regBorder As Long
                    regFont = IIf(fontClr >= 0, fontClr, RGB(255, 255, 255))
                    regZebra = ParseStyleColor(paramVal, RGB(242, 244, 248))
                    regBorder = ParseStyleColor(opVal, RGB(217, 225, 232))
                    Me.RegisterTheme targetVal, fillClr, regFont, regZebra, regBorder
                End If
            Case "FONT"
                Dim fntName As String
                fntName = IIf(Len(paramVal) > 0, paramVal, targetVal)
                If Len(fntName) > 0 Then Me.SetFont fntName, mSafeGuard.SafeDbl(opVal, 11#)
            Case "ZEBRA", "ZEBRASTRIPES"
                If fillClr >= 0 Then Me.ApplyZebraStripes fillClr Else Me.ApplyZebraStripes
            Case "BORDERS"
                If fillClr >= 0 Then Me.ApplyBorders fillClr Else Me.ApplyBorders
            Case "OUTERBORDER", "BOXBORDER"
                Dim boxClr As Long
                boxClr = IIf(fillClr >= 0, fillClr, IIf(fontClr >= 0, fontClr, 14277081))
                Dim boxWt As Long
                Dim bVal As String
                bVal = UCase$(Trim$(IIf(Len(targetVal) > 0 And Not IsNumeric(targetVal), targetVal, paramVal)))
                Select Case bVal
                    Case "THICK": boxWt = 4& ' xlThick
                    Case "MEDIUM": boxWt = -4138 ' xlMedium
                    Case "HAIRLINE": boxWt = 1& ' xlHairline
                    Case Else
                        If IsNumeric(bVal) Then boxWt = CLng(bVal) Else boxWt = 2& ' xlThin
                End Select
                ApplyBoxBorders mTableRange, boxWt, boxClr
            Case "FREEZE", "FREEZEPANES"
                Dim frzR As Long, frzC As Long
                frzR = mSafeGuard.SafeLng(paramVal, 1&)
                frzC = mSafeGuard.SafeLng(opVal, 0&)
                Me.FreezePanes frzR, frzC
            Case "GRIDLINES"
                Me.SetGridlines ParseStyleBool(paramVal, True)
            Case "FORMAT", "NUMBERFORMAT"
                If Len(targetVal) > 0 And Len(paramVal) > 0 Then Me.FormatColumns targetVal, paramVal
            Case "FORMAT_CURRENCY", "CURRENCY", "MONEY"
                If Len(targetVal) > 0 Then Me.FormatAsCurrency targetVal, IIf(Len(paramVal) > 0, paramVal, "$")
            Case "FORMAT_PERCENT", "PERCENT", "PCT"
                If Len(targetVal) > 0 Then Me.FormatAsPercent targetVal, mSafeGuard.SafeLng(paramVal, 1&)
            Case "FORMAT_DATE", "DATE"
                If Len(targetVal) > 0 Then Me.FormatAsDate targetVal, IIf(Len(paramVal) > 0, paramVal, "yyyy-mm-dd")
            Case "ALIGN", "ALIGNMENT"
                If Len(targetVal) > 0 And Len(paramVal) > 0 Then Me.AlignColumn targetVal, ParseAlignCode(paramVal)
            Case "WIDTH", "COLWIDTH"
                If Len(targetVal) > 0 And IsNumeric(paramVal) Then Me.SetColumnWidth targetVal, CDbl(paramVal)
            Case "UNIFORMWIDTH"
                If Len(targetVal) > 0 And IsNumeric(paramVal) Then Me.SetUniformColumnWidth targetVal, CDbl(paramVal)
            Case "WRAP", "WRAPTEXT"
                If Len(targetVal) > 0 Then Me.SetWrapText targetVal, ParseStyleBool(paramVal, True)
            Case "HEADERHEIGHT"
                If IsNumeric(paramVal) Then Me.SetHeaderRowHeight CDbl(paramVal)
            Case "ROWHEIGHT", "DATAROWHEIGHT"
                If IsNumeric(paramVal) Then Me.SetDataRowHeight CDbl(paramVal)
            Case "HIDE", "HIDDEN", "HIDECOLUMN"
                If Len(targetVal) > 0 Then Me.HideColumn targetVal, True
            Case "SHOW", "UNHIDE"
                If Len(targetVal) > 0 Then Me.HideColumn targetVal, False
            Case "HIGHLIGHT", "HIGHLIGHTVALUES"
                If Len(targetVal) > 0 Then
                    Me.HighlightValues targetVal, paramVal, _
                        IIf(fillClr >= 0, fillClr, 13561798), _
                        IIf(fontClr >= 0, fontClr, 1875718)
                End If
            Case "HIGHLIGHTCOND", "HIGHLIGHTCONDITION"
                If Len(targetVal) > 0 And Len(opVal) > 0 Then
                    Me.HighlightCondition targetVal, opVal, paramVal, _
                        IIf(fillClr >= 0, fillClr, 13561798), _
                        IIf(fontClr >= 0, fontClr, 1875718)
                End If
            Case "HIGHLIGHTROW"
                If Len(targetVal) > 0 And Len(opVal) > 0 Then
                    Me.HighlightRowCondition targetVal, opVal, paramVal, _
                        IIf(fillClr >= 0, fillClr, 13561798), _
                        IIf(fontClr >= 0, fontClr, 1875718), isRowBold
                End If
            Case "HIGHLIGHTBLANKS"
                If Len(targetVal) > 0 Then Me.HighlightBlanks targetVal, IIf(fillClr >= 0, fillClr, 10284031)
            Case "HIGHLIGHTDUPLICATES"
                If Len(targetVal) > 0 Then Me.HighlightDuplicates targetVal, IIf(fillClr >= 0, fillClr, 13551615)
            Case "ICONSET", "ICONSETS"
                If Len(targetVal) > 0 Then Me.ApplyIconSets targetVal, mSafeGuard.SafeLng(paramVal, 4&)
            Case "COLORSCALE"
                If Len(targetVal) > 0 Then
                    Me.ApplyColorScale targetVal, fillClr, fontClr
                End If
            Case "DATABAR", "DATABARS"
                If Len(targetVal) > 0 Then
                    Me.ApplyDataBars targetVal, IIf(fillClr >= 0, fillClr, RGB(99, 102, 241))
                End If
            Case "SPOTLIGHT"
                If Len(targetVal) > 0 Then
                    Me.SpotlightColumn targetVal, _
                        IIf(fillClr >= 0, fillClr, 16772566), _
                        IIf(fontClr >= 0, fontClr, 9453854)
                End If
            Case "DIM", "DIMCOLUMNS"
                If Len(targetVal) > 0 And Len(opVal) > 0 Then
                    Me.DimColumns targetVal, opVal, IIf(Len(paramVal) > 0, paramVal, "-"), _
                        IIf(fillClr >= 0, fillClr, 15788258), _
                        IIf(fontClr >= 0, fontClr, 12100498)
                End If
            Case "WEEKLYGRID", "WEEKLYCALENDARGRID"
                Dim daysInM As Long, maxDayC As Long
                daysInM = mSafeGuard.SafeLng(paramVal, 31&)
                maxDayC = mSafeGuard.SafeLng(opVal, 31&)
                If Len(targetVal) > 0 Then
                    Me.ApplyWeeklyCalendarGrid targetVal, daysInM, maxDayC
                End If
            Case "GROUPGRID", "COLUMNGROUPGRID"
                If Len(targetVal) > 0 And Len(opVal) > 0 Then
                    Dim gSpec(0 To 0) As Variant
                    gSpec(0) = Array(paramVal, targetVal, opVal)
                    Me.ApplyColumnGroupGrid gSpec, -1, _
                        IIf(fontClr >= 0, fontClr, 6903111), _
                        IIf(fillClr >= 0, fillClr, 16381425), True
                End If
            Case "GROUPBANNER", "SUPERHEADER"
                If Len(targetVal) > 0 And Len(opVal) > 0 Then
                    Dim bSpec(0 To 0) As Variant
                    bSpec(0) = Array(paramVal, targetVal, opVal, IIf(fillClr >= 0, fillClr, RGB(30, 41, 59)))
                    Me.ApplyColumnGroupBanner bSpec, -1, 20#, IIf(fontClr >= 0, fontClr, 16777215)
                End If
            Case "TOTALROW", "ADDTOTALROW"
                If Len(targetVal) > 0 Then
                    Me.AddTotalRow targetVal, IIf(Len(paramVal) > 0, paramVal, "Total")
                Else
                    Me.AddTotalRow
                End If
            Case "AUTOFIT"
                Me.AutoFitColumns mSafeGuard.SafeDbl(paramVal, 3#)
            Case "AUTOFITWITHLIMITS"
                Dim minW As Double, maxW As Double
                minW = mSafeGuard.SafeDbl(paramVal, 8#)
                maxW = mSafeGuard.SafeDbl(opVal, 45#)
                Me.AutoFitWithLimits minW, maxW
            Case "CONVERTTOTABLE", "LISTOBJECT"
                Me.ConvertToTable targetVal, IIf(Len(paramVal) > 0, paramVal, "TableStyleMedium2")
            Case "CLEARFORMATS"
                Me.ClearFormats
            Case "FULLTHEME"
                Dim ftName As String
                ftName = IIf(Len(paramVal) > 0, paramVal, IIf(Len(targetVal) > 0, targetVal, "NAVY"))
                Me.ApplyFullTheme ftName, True, True, True
            Case "MODERNBORDERS"
                If fillClr >= 0 Then Me.ApplyModernBorders fillClr Else Me.ApplyModernBorders
            Case "CLEARBORDERS"
                Me.ClearBorders
            Case "DIFFSTYLE", "APPLYDIFFSTYLING"
                Me.ApplyDiffStyling
            Case "AUTOSTYLE"
                Dim asTheme As String
                asTheme = IIf(Len(paramVal) > 0, paramVal, IIf(Len(targetVal) > 0, targetVal, "NAVY"))
                Me.AutoStyle asTheme, opVal
            Case "AUTOTAGS", "AUTOCOLORTAGS"
                If Len(targetVal) > 0 Then Me.AutoColorTags targetVal
            Case "SLICER", "SLICERS"
                If Len(targetVal) > 0 Then Me.AddSlicers Split(targetVal, ",")
            Case "STYLESPEC", "SPEC"
                Dim specTxt As String
                specTxt = IIf(Len(paramVal) > 0, paramVal, targetVal)
                If Len(specTxt) > 0 Then Me.ApplyStyleSpec specTxt
            Case "LISTOBJECTSTYLE", "TABLESTYLE"
                Me.ConfigureListObjectStyle targetVal, _
                    ParseInlineOptionBool(paramVal, "rowstripes"), _
                    ParseInlineOptionBool(paramVal, "colstripes"), _
                    ParseInlineOptionBool(paramVal, "firstcol"), _
                    ParseInlineOptionBool(paramVal, "lastcol"), _
                    ParseInlineOptionBool(paramVal, "autofilter"), _
                    ParseInlineOptionBool(paramVal, "totals")
        End Select
NextStyleRow:
    Next r

    If didBegin Then Me.EndUpdate
    Set ApplyStyleFromTable = Me
    Exit Function

ErrStyleTable:
    Dim errNum As Long, errSrc As String, errDesc As String
    errNum = Err.Number: errSrc = Err.Source: errDesc = Err.Description
    If didBegin Then Me.EndUpdate
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Function

' ------------------------------------------------------------------------------
' Internal Helpers
' ------------------------------------------------------------------------------

Private Function ResolveStyleConfigDf(ByVal Source As Variant) As cDataFrame
    Dim df As New cDataFrame

    If VarType(Source) = vbString Then
        Dim strName As String
        strName = Trim$(CStr(Source))
        If Len(strName) = 0 Then
            Err.Raise 5, "cTableStyler.ApplyStyleFromTable", "TableName string cannot be blank."
        End If
        Dim bangPos As Long
        bangPos = InStr(1, strName, "!", vbBinaryCompare)
        If bangPos > 1 Then
            Dim sheetToken As String, tblToken As String, targetWb As Object
            sheetToken = Trim$(Left$(strName, bangPos - 1))
            If Left$(sheetToken, 1) = "'" And Right$(sheetToken, 1) = "'" And Len(sheetToken) >= 2 Then
                sheetToken = Mid$(sheetToken, 2, Len(sheetToken) - 2)
            End If
            tblToken = Trim$(Mid$(strName, bangPos + 1))
            Set targetWb = IIf(Not mWorksheet Is Nothing, mWorksheet.Parent, Application.ActiveWorkbook)
            df.LoadFromTableName targetWb.Worksheets(sheetToken), tblToken
        ElseIf Not mWorksheet Is Nothing Then
            df.LoadFromTableName mWorksheet.Parent, strName
        Else
            df.LoadFromTableName Application.ActiveWorkbook, strName
        End If
        Set ResolveStyleConfigDf = df
        Exit Function
    End If

    If Not IsObject(Source) Then
        Err.Raise 5, "cTableStyler.ApplyStyleFromTable", "StyleTableOrDf must be a Table Name string, cDataFrame, ListObject, or Range."
    End If
    If Source Is Nothing Then
        Err.Raise 91, "cTableStyler.ApplyStyleFromTable", "StyleTableOrDf cannot be Nothing."
    End If

    If TypeOf Source Is cDataFrame Then
        Set ResolveStyleConfigDf = Source
        Exit Function
    End If

    On Error Resume Next
    Dim loTest As Object
    Set loTest = Source.ListColumns
    On Error GoTo 0
    If Not loTest Is Nothing Then
        df.LoadFromListObject Source
    Else
        df.LoadFromRange Source, True
    End If
    Set ResolveStyleConfigDf = df
End Function

Private Function FindStyleColName(ByVal Df As cDataFrame, ByVal Candidates As Variant) As String
    Dim names() As String
    names = Df.ColumnNames()
    Dim i As Long, j As Long
    For j = LBound(Candidates) To UBound(Candidates)
        For i = LBound(names) To UBound(names)
            If StrComp(Trim$(names(i)), CStr(Candidates(j)), vbTextCompare) = 0 Then
                FindStyleColName = names(i)
                Exit Function
            End If
        Next i
    Next j
End Function

Private Function ParseStyleColor(ByVal ColorVal As Variant, ByVal DefaultColor As Long) As Long
    If IsEmpty(ColorVal) Or IsNull(ColorVal) Then
        ParseStyleColor = DefaultColor
        Exit Function
    End If
    Dim s As String
    s = Trim$(CStr(ColorVal))
    If Len(s) = 0 Then
        ParseStyleColor = DefaultColor
        Exit Function
    End If
    If Left$(s, 1) = "#" Then s = Mid$(s, 2)
    If Len(s) = 6 And Not IsNumeric(s) Then
        On Error Resume Next
        Dim rHex As Long, gHex As Long, bHex As Long
        rHex = CLng("&H" & Left$(s, 2))
        gHex = CLng("&H" & Mid$(s, 3, 2))
        bHex = CLng("&H" & Right$(s, 2))
        If Err.Number = 0 Then
            ParseStyleColor = RGB(rHex, gHex, bHex)
            On Error GoTo 0
            Exit Function
        End If
        On Error GoTo 0
    End If
    If IsNumeric(s) Then
        ParseStyleColor = CLng(s)
    Else
        ParseStyleColor = DefaultColor
    End If
End Function

Private Function ParseAlignCode(ByVal AlignVal As String) As Long
    Select Case UCase$(Trim$(AlignVal))
        Case "LEFT", "L": ParseAlignCode = -4131
        Case "CENTER", "CENTRE", "C", "MID": ParseAlignCode = -4108
        Case "RIGHT", "R": ParseAlignCode = -4152
        Case Else
            If IsNumeric(AlignVal) Then ParseAlignCode = CLng(AlignVal) Else ParseAlignCode = -4131
    End Select
End Function

Private Function ParseStyleBool(ByVal Val As Variant, Optional ByVal DefaultVal As Boolean = True) As Boolean
    If IsEmpty(Val) Or IsNull(Val) Then
        ParseStyleBool = DefaultVal
        Exit Function
    End If
    If VarType(Val) = vbBoolean Then
        ParseStyleBool = CBool(Val)
        Exit Function
    End If
    Dim s As String
    s = UCase$(Trim$(CStr(Val)))
    If Len(s) = 0 Then
        ParseStyleBool = DefaultVal
    ElseIf s = "TRUE" Or s = "YES" Or s = "Y" Or s = "1" Or s = "ON" Then
        ParseStyleBool = True
    ElseIf s = "FALSE" Or s = "NO" Or s = "N" Or s = "0" Or s = "OFF" Then
        ParseStyleBool = False
    Else
        ParseStyleBool = DefaultVal
    End If
End Function

Private Function PureDataRowCount() As Long
    If mTotalRowHighlighted And mRowCount > 0 Then
        PureDataRowCount = mRowCount - 1
    Else
        PureDataRowCount = mRowCount
    End If
End Function

Private Sub ApplyBoxBorders(ByVal Rng As Object, ByVal Weight As Long, ByVal BorderColor As Long)
    Dim b As Variant
    For Each b In Array(7, 8, 9, 10) ' Left, Top, Bottom, Right
        With Rng.Borders(CLng(b))
            .LineStyle = 1
            .Weight = Weight
            .Color = BorderColor
        End With
    Next b
End Sub

Private Function ColLetterFromIndex(ByVal ColIndex As Long) As String
    If ColIndex < 1 Then Exit Function
    If Not mWorksheet Is Nothing Then
        ColLetterFromIndex = Split(mWorksheet.Cells(1, ColIndex).Address(True, False), "$")(0)
    Else
        Dim s As String
        Dim n As Long
        n = ColIndex
        Do While n > 0
            Dim m As Long
            m = (n - 1) Mod 26
            s = Chr$(65 + m) & s
            n = (n - m) \ 26
        Loop
        ColLetterFromIndex = s
    End If
End Function

Private Function ResolveColIndex(ByVal ColumnKey As Variant) As Long
    If VarType(ColumnKey) = vbString Then
        If mColIndexMap.Exists(ColumnKey) Then
            ResolveColIndex = mColIndexMap.Item(ColumnKey)
        Else
            Err.Raise 5, "cTableStyler", "Column name '" & ColumnKey & "' not found in table."
        End If
    ElseIf IsNumeric(ColumnKey) Then
        ResolveColIndex = CLng(ColumnKey)
    Else
        If mColIndexMap.Exists(CStr(ColumnKey)) Then
            ResolveColIndex = mColIndexMap.Item(CStr(ColumnKey))
        Else
            Err.Raise 5, "cTableStyler", "Column '" & CStr(ColumnKey) & "' not found in table."
        End If
    End If
End Function

Private Function ResolveColIndices(ByVal ColumnKeyOrPattern As Variant) As Variant
    Dim result() As Long
    Dim count As Long
    count = 0

    If IsArray(ColumnKeyOrPattern) Then
        Dim i As Long
        For i = LBound(ColumnKeyOrPattern) To UBound(ColumnKeyOrPattern)
            Dim subIndices As Variant
            subIndices = ResolveColIndices(ColumnKeyOrPattern(i))
            Dim s As Long
            For s = LBound(subIndices) To UBound(subIndices)
                count = count + 1
                ReDim Preserve result(1 To count)
                result(count) = subIndices(s)
            Next s
        Next i
    ElseIf VarType(ColumnKeyOrPattern) = vbString Then
        Dim patternStr As String
        patternStr = CStr(ColumnKeyOrPattern)
        If InStr(patternStr, ",") > 0 Then
            Dim parts() As String
            parts = Split(patternStr, ",")
            Dim p As Long
            For p = LBound(parts) To UBound(parts)
                Dim pIndices As Variant
                pIndices = ResolveColIndices(Trim$(parts(p)))
                For s = LBound(pIndices) To UBound(pIndices)
                    count = count + 1
                    ReDim Preserve result(1 To count)
                    result(count) = pIndices(s)
                Next s
            Next p
        ElseIf InStr(patternStr, "*") > 0 Or InStr(patternStr, "?") > 0 Then
            ' Wildcard pattern matching against all column names in mColIndexMap
            Dim colKey As Variant
            For Each colKey In mColIndexMap.Keys
                If CStr(colKey) Like patternStr Then
                    count = count + 1
                    ReDim Preserve result(1 To count)
                    result(count) = mColIndexMap.Item(colKey)
                End If
            Next colKey
        Else
            ' Exact column name
            count = 1
            ReDim result(1 To 1)
            result(1) = ResolveColIndex(patternStr)
        End If
    ElseIf IsNumeric(ColumnKeyOrPattern) Then
        count = 1
        ReDim result(1 To 1)
        result(1) = CLng(ColumnKeyOrPattern)
    End If

    If count = 0 Then
        ResolveColIndices = Array()
        Exit Function
    End If
    ResolveColIndices = result
End Function

' ------------------------------------------------------------------------------
' Table Conversion, Validation Highlighting, Presets & Extended Conditional Formatting
' ------------------------------------------------------------------------------

' Converts the attached styled range into an official Excel ListObject table.
Public Function ConvertToTable(Optional ByVal TableName As String = "", _
                               Optional ByVal TableStyle As String = "TableStyleMedium2") As Object
    CheckAttached "ConvertToTable"
    If Not mListObject Is Nothing Then
        Set ConvertToTable = mListObject
        Exit Function
    End If

    Dim hasHdr As Long
    hasHdr = IIf(mHasHeaders, 1, 2) ' 1=xlYes, 2=xlNo
    Dim lo As Object
    Set lo = mWorksheet.ListObjects.Add(1, mTableRange, , hasHdr) ' 1=xlSrcRange
    If Len(Trim$(TableName)) > 0 Then
        On Error Resume Next
        lo.Name = Trim$(TableName)
        On Error GoTo 0
    End If
    If Len(Trim$(TableStyle)) > 0 Then
        On Error Resume Next
        lo.TableStyle = Trim$(TableStyle)
        On Error GoTo 0
    End If

    Set mListObject = lo
    Set ConvertToTable = lo
End Function

' Creates an interactive Excel Slicer bound to the attached table (auto-converts to ListObject if needed).
Public Function AddSlicer(ByVal ColumnKey As Variant, _
                          Optional ByVal TopLeftCell As Object = Nothing, _
                          Optional ByVal SlicerWidth As Double = 155#, _
                          Optional ByVal SlicerHeight As Double = 175#, _
                          Optional ByVal NumberOfColumns As Long = 1, _
                          Optional ByVal SlicerCaption As String = "", _
                          Optional ByVal SlicerStyle As String = "") As Object
    CheckAttached "AddSlicer"
    If mListObject Is Nothing Then
        ConvertToTable
    End If

    Dim colIdx As Long
    colIdx = ResolveColIndex(ColumnKey)
    If colIdx < 1 Or colIdx > mColumnCount Then
        Err.Raise 5, "cTableStyler.AddSlicer", "Column '" & CStr(ColumnKey) & "' not found."
    End If

    Dim fieldName As String
    fieldName = CStr(mListObject.ListColumns(colIdx).Name)

    Dim anchor As Object
    If Not TopLeftCell Is Nothing Then
        Set anchor = TopLeftCell
    Else
        Set anchor = mTableRange.Offset(0, mColumnCount + 1).Cells(1, 1)
    End If

    Dim wb As Object
    Set wb = mWorksheet.Parent

    Dim sc As Object
    Dim add2Err As String, add1Err As String
    On Error Resume Next
    Set sc = wb.SlicerCaches.Add2(mWorksheet.ListObjects(mListObject.Name), CStr(fieldName))
    If Err.Number <> 0 Then add2Err = Err.Description
    If sc Is Nothing Then
        Err.Clear
        Set sc = wb.SlicerCaches.Add(mWorksheet.ListObjects(mListObject.Name), CStr(fieldName))
        If Err.Number <> 0 Then add1Err = Err.Description
    End If
    On Error GoTo 0
    If sc Is Nothing Then
        Err.Raise 1004, "cTableStyler.AddSlicer", "Failed to create SlicerCache for column '" & fieldName & "' (" & add2Err & " / " & add1Err & ")."
    End If

    Dim cap As String
    cap = IIf(Len(Trim$(SlicerCaption)) > 0, Trim$(SlicerCaption), fieldName)

    Dim sl As Object
    Set sl = sc.Slicers.Add(wb.Worksheets(mWorksheet.Name))
    sl.Caption = cap
    sl.Top = anchor.Top
    sl.Left = anchor.Left
    sl.Width = SlicerWidth
    sl.Height = SlicerHeight
    If NumberOfColumns > 1 Then sl.NumberOfColumns = NumberOfColumns
    If Len(Trim$(SlicerStyle)) > 0 Then
        On Error Resume Next
        sl.Style = Trim$(SlicerStyle)
        On Error GoTo 0
    End If

    Set AddSlicer = sl
End Function

' Creates and tiles multiple interactive Slicers neatly without overlapping.
Public Function AddSlicers(ByVal ColumnKeys As Variant, _
                           Optional ByVal AnchorCell As Object = Nothing, _
                           Optional ByVal SlicerWidth As Double = 155#, _
                           Optional ByVal SlicerHeight As Double = 175#, _
                           Optional ByVal Gap As Double = 10#, _
                           Optional ByVal HorizontalLayout As Boolean = True, _
                           Optional ByVal SlicerStyle As String = "") As cTableStyler
    CheckAttached "AddSlicers"
    Dim keys As Variant
    If IsArray(ColumnKeys) Then
        keys = ColumnKeys
    Else
        keys = Array(ColumnKeys)
    End If

    Dim startCell As Object
    If Not AnchorCell Is Nothing Then
        Set startCell = AnchorCell
    Else
        Set startCell = mTableRange.Offset(0, mColumnCount + 1).Cells(1, 1)
    End If

    Dim curLeft As Double, curTop As Double
    curLeft = startCell.Left
    curTop = startCell.Top

    Dim i As Long, sl As Object, keyArg As Variant
    For i = LBound(keys) To UBound(keys)
        If VarType(keys(i)) = vbString Then keyArg = Trim$(CStr(keys(i))) Else keyArg = keys(i)
        Set sl = AddSlicer(keyArg, startCell, SlicerWidth, SlicerHeight, 1, "", SlicerStyle)
        sl.Left = curLeft
        sl.Top = curTop
        If HorizontalLayout Then
            curLeft = curLeft + SlicerWidth + Gap
        Else
            curTop = curTop + SlicerHeight + Gap
        End If
    Next i

    Set AddSlicers = Me
End Function

' Highlights cells in DataBodyRange corresponding to validation errors in Validator.Errors.
Public Function HighlightValidationErrors(ByVal Validator As cDataValidator, _
                                          Optional ByVal FillColor As Long = 13551615, _
                                          Optional ByVal AddComments As Boolean = True) As cTableStyler
    CheckAttached "HighlightValidationErrors"
    If Validator Is Nothing Or mDataBodyRange Is Nothing Then
        Set HighlightValidationErrors = Me
        Exit Function
    End If

    Dim errDf As cDataFrame
    Set errDf = Validator.Errors
    If errDf.RowCount = 0 Then
        Set HighlightValidationErrors = Me
        Exit Function
    End If

    Dim r As Long, rowIdx As Long, colName As String, msg As String, colIdx As Long
    Dim targetCell As Object
    For r = 1 To errDf.RowCount
        If IsNumeric(errDf(r, "RowIndex")) Then
            rowIdx = CLng(errDf(r, "RowIndex"))
            colName = CStr(errDf(r, "ColumnName"))
            msg = CStr(errDf(r, "ErrorMessage"))
            If rowIdx >= 1 And rowIdx <= mRowCount Then
                On Error Resume Next
                colIdx = ResolveColIndex(colName)
                If Err.Number = 0 And colIdx >= 1 And colIdx <= mColumnCount Then
                    Set targetCell = mDataBodyRange.Cells(rowIdx, colIdx)
                    targetCell.Interior.Color = FillColor
                    If AddComments Then
                        targetCell.ClearComments
                        targetCell.AddComment msg
                    End If
                End If
                Err.Clear
                On Error GoTo 0
            End If
        End If
    Next r

    Set HighlightValidationErrors = Me
End Function

' Semantic formatting presets
Public Function FormatAsCurrency(ByVal ColumnKeyOrPattern As Variant, _
                                 Optional ByVal Symbol As String = "$", _
                                 Optional ByVal Decimals As Long = 2) As cTableStyler
    Dim decPart As String
    If Decimals > 0 Then decPart = "." & String$(Decimals, "0") Else decPart = ""
    Me.FormatColumn ColumnKeyOrPattern, Symbol & "#,##0" & decPart
    Set FormatAsCurrency = Me
End Function

Public Function FormatAsPercent(ByVal ColumnKeyOrPattern As Variant, _
                                Optional ByVal Decimals As Long = 1) As cTableStyler
    Dim decPart As String
    If Decimals > 0 Then decPart = "." & String$(Decimals, "0") Else decPart = ""
    Me.FormatColumn ColumnKeyOrPattern, "0" & decPart & "%"
    Set FormatAsPercent = Me
End Function

Public Function FormatAsDate(ByVal ColumnKeyOrPattern As Variant, _
                             Optional ByVal DateFormat As String = "yyyy-mm-dd") As cTableStyler
    Me.FormatColumn ColumnKeyOrPattern, DateFormat
    Set FormatAsDate = Me
End Function

Public Function ClearFormats() As cTableStyler
    CheckAttached "ClearFormats"
    mTableRange.ClearFormats
    Set ClearFormats = Me
End Function

' Highlights duplicate values within target columns using Excel UniqueValues FormatCondition.
Public Function HighlightDuplicates(ByVal ColumnKeyOrPattern As Variant, _
                                    Optional ByVal FillColor As Long = 13551615, _
                                    Optional ByVal FontColor As Long = 1875718) As cTableStyler
    CheckAttached "HighlightDuplicates"
    If mDataBodyRange Is Nothing Then
        Set HighlightDuplicates = Me
        Exit Function
    End If

    Dim indices As Variant
    indices = ResolveColIndices(ColumnKeyOrPattern)
    Dim i As Long, rng As Object, uv As Object, fmlaStr As String
    For i = LBound(indices) To UBound(indices)
        Set rng = mDataBodyRange.Columns(indices(i))
        fmlaStr = "=COUNTIF(" & rng.Address(True, True) & "," & rng.Cells(1, 1).Address(False, False) & ")>1"
        On Error Resume Next
        Set uv = rng.FormatConditions.Add(Type:=2, Formula1:=fmlaStr) ' 2=xlExpression
        If Not uv Is Nothing Then
            uv.Interior.Color = FillColor
            If FontColor >= 0 Then uv.Font.Color = FontColor
        End If
        On Error GoTo 0
    Next i
    Set HighlightDuplicates = Me
End Function

' Highlights blank/empty cells within target columns.
Public Function HighlightBlanks(ByVal ColumnKeyOrPattern As Variant, _
                                Optional ByVal FillColor As Long = 10284031) As cTableStyler
    CheckAttached "HighlightBlanks"
    If mDataBodyRange Is Nothing Then
        Set HighlightBlanks = Me
        Exit Function
    End If

    Dim indices As Variant
    indices = ResolveColIndices(ColumnKeyOrPattern)
    Dim i As Long, rng As Object, fc As Object, firstAddr As String
    For i = LBound(indices) To UBound(indices)
        Set rng = mDataBodyRange.Columns(indices(i))
        firstAddr = rng.Cells(1, 1).Address(False, False)
        On Error Resume Next
        Set fc = rng.FormatConditions.Add(Type:=2, Formula1:="=ISBLANK(" & firstAddr & ")") ' 2=xlExpression
        If Not fc Is Nothing Then
            fc.Interior.Color = FillColor
        End If
        On Error GoTo 0
    Next i
    Set HighlightBlanks = Me
End Function

' Applies Excel Icon Sets (e.g. 4=xl3TrafficLights1, 1=xl3Arrows).
Public Function ApplyIconSets(ByVal ColumnKeyOrPattern As Variant, _
                              Optional ByVal IconSetId As Long = 4) As cTableStyler
    CheckAttached "ApplyIconSets"
    If mDataBodyRange Is Nothing Then
        Set ApplyIconSets = Me
        Exit Function
    End If

    Dim indices As Variant
    indices = ResolveColIndices(ColumnKeyOrPattern)
    Dim i As Long, rng As Object, iconCond As Object
    For i = LBound(indices) To UBound(indices)
        Set rng = mDataBodyRange.Columns(indices(i))
        On Error Resume Next
        Set iconCond = rng.FormatConditions.AddIconSetCondition
        If Not iconCond Is Nothing Then
            iconCond.IconSet = mWorksheet.Application.IconSets(IconSetId)
        End If
        On Error GoTo 0
    Next i
    Set ApplyIconSets = Me
End Function

' Auto-fits columns of the attached table and clamps each ColumnWidth within [MinWidth, MaxWidth].
Public Function AutoFitWithLimits(Optional ByVal MinWidth As Double = 8, _
                                  Optional ByVal MaxWidth As Double = 45) As cTableStyler
    CheckAttached "AutoFitWithLimits"
    If mTableRange Is Nothing Then
        Set AutoFitWithLimits = Me
        Exit Function
    End If

    On Error Resume Next
    mTableRange.EntireColumn.AutoFit
    Dim c As Long, curW As Double
    For c = 1 To mColumnCount
        curW = mTableRange.Columns(c).ColumnWidth
        If curW < MinWidth Then
            mTableRange.Columns(c).ColumnWidth = MinWidth
        ElseIf curW > MaxWidth Then
            mTableRange.Columns(c).ColumnWidth = MaxWidth
        End If
    Next c
    On Error GoTo 0
    Set AutoFitWithLimits = Me
End Function

' Freezes panes right below the header row (and optionally after FreezeColumns).
Public Function FreezeHeader(Optional ByVal FreezeColumns As Long = 0) As cTableStyler
    CheckAttached "FreezeHeader"
    If mHeaderRange Is Nothing Then
        Set FreezeHeader = Me
        Exit Function
    End If

    On Error Resume Next
    If mWorksheet.Application.Visible Then
        Dim win As Object
        Set win = mWorksheet.Application.ActiveWindow
        If Not win Is Nothing Then
            mWorksheet.Activate
            win.FreezePanes = False
            win.SplitRow = mHeaderRange.Row - win.ScrollRow + 1
            If FreezeColumns > 0 Then
                win.SplitColumn = (mHeaderRange.Column + FreezeColumns - 1) - win.ScrollColumn + 1
            Else
                win.SplitColumn = 0
            End If
            win.FreezePanes = True
        End If
    End If
    On Error GoTo 0
    Set FreezeHeader = Me
End Function

' Applies a 2-color or 3-color Heatmap across a 2D Matrix Range (or the attached matrix data area).
Public Function ApplyMatrixHeatmap(Optional ByVal MatrixRange As Object = Nothing, _
                                   Optional ByVal PresetName As String = "RED_YELLOW_GREEN", _
                                   Optional ByVal HasRowHeaders As Boolean = True, _
                                   Optional ByVal HasColHeaders As Boolean = True) As cTableStyler
    Dim targetRng As Object
    If Not MatrixRange Is Nothing Then
        Set targetRng = MatrixRange
    ElseIf Not mDataBodyRange Is Nothing Then
        Set targetRng = mDataBodyRange
    Else
        Set ApplyMatrixHeatmap = Me
        Exit Function
    End If

    ' Compute numeric data area (excluding header row and header column if requested)
    Dim numRows As Long, numCols As Long
    numRows = targetRng.Rows.Count
    numCols = targetRng.Columns.Count

    Dim startR As Long, startC As Long
    startR = IIf(HasColHeaders, 2, 1)
    startC = IIf(HasRowHeaders, 2, 1)

    If startR > numRows Or startC > numCols Then
        Set ApplyMatrixHeatmap = Me
        Exit Function
    End If

    Dim dataArea As Object
    Set dataArea = targetRng.Worksheet.Range(targetRng.Cells(startR, startC), targetRng.Cells(numRows, numCols))

    Dim ucPreset As String
    ucPreset = UCase$(Trim$(PresetName))

    On Error Resume Next
    Dim cs As Object
    Select Case ucPreset
        Case "RED_YELLOW_GREEN", "KPI", "TASK", "COMPLETION"
            ' Low = Red, Mid = Yellow, High = Green
            Set cs = dataArea.FormatConditions.AddColorScale(3)
            If Not cs Is Nothing Then
                cs.ColorScaleCriteria(1).FormatColor.Color = RGB(248, 105, 107) ' Red
                cs.ColorScaleCriteria(2).FormatColor.Color = RGB(255, 235, 132) ' Yellow
                cs.ColorScaleCriteria(3).FormatColor.Color = RGB(99, 190, 123)  ' Green
            End If

        Case "GREEN_YELLOW_RED", "COST", "RISK", "DEFECT"
            ' Low = Green, Mid = Yellow, High = Red
            Set cs = dataArea.FormatConditions.AddColorScale(3)
            If Not cs Is Nothing Then
                cs.ColorScaleCriteria(1).FormatColor.Color = RGB(99, 190, 123)  ' Green
                cs.ColorScaleCriteria(2).FormatColor.Color = RGB(255, 235, 132) ' Yellow
                cs.ColorScaleCriteria(3).FormatColor.Color = RGB(248, 105, 107) ' Red
            End If

        Case "BLUES", "BLUE"
            Set cs = dataArea.FormatConditions.AddColorScale(2)
            If Not cs Is Nothing Then
                cs.ColorScaleCriteria(1).FormatColor.Color = RGB(235, 243, 250) ' Light Blue
                cs.ColorScaleCriteria(2).FormatColor.Color = RGB(49, 112, 183)  ' Deep Blue
            End If

        Case "GREENS", "GREEN"
            Set cs = dataArea.FormatConditions.AddColorScale(2)
            If Not cs Is Nothing Then
                cs.ColorScaleCriteria(1).FormatColor.Color = RGB(232, 245, 233) ' Light Green
                cs.ColorScaleCriteria(2).FormatColor.Color = RGB(56, 142, 60)   ' Deep Green
            End If

        Case "HEAT", "ORANGE", "FIRE"
            Set cs = dataArea.FormatConditions.AddColorScale(3)
            If Not cs Is Nothing Then
                cs.ColorScaleCriteria(1).FormatColor.Color = RGB(255, 255, 255) ' White
                cs.ColorScaleCriteria(2).FormatColor.Color = RGB(255, 165, 0)   ' Orange
                cs.ColorScaleCriteria(3).FormatColor.Color = RGB(220, 20, 60)   ' Crimson Red
            End If

        Case Else
            ' Default 3-color scale
            Set cs = dataArea.FormatConditions.AddColorScale(3)
            If Not cs Is Nothing Then
                cs.ColorScaleCriteria(1).FormatColor.Color = RGB(248, 105, 107)
                cs.ColorScaleCriteria(2).FormatColor.Color = RGB(255, 235, 132)
                cs.ColorScaleCriteria(3).FormatColor.Color = RGB(99, 190, 123)
            End If
    End Select
    On Error GoTo 0

    Set ApplyMatrixHeatmap = Me
End Function

' Applies in-cell data bars across a 2D Matrix Range (or attached matrix data area).
Public Function ApplyMatrixDataBars(Optional ByVal MatrixRange As Object = Nothing, _
                                    Optional ByVal BarColor As Long = 5287936, _
                                    Optional ByVal HasRowHeaders As Boolean = True, _
                                    Optional ByVal HasColHeaders As Boolean = True, _
                                    Optional ByVal ShowValueOnly As Boolean = False) As cTableStyler
    Dim targetRng As Object
    If Not MatrixRange Is Nothing Then
        Set targetRng = MatrixRange
    ElseIf Not mDataBodyRange Is Nothing Then
        Set targetRng = mDataBodyRange
    Else
        Set ApplyMatrixDataBars = Me
        Exit Function
    End If

    Dim numRows As Long, numCols As Long
    numRows = targetRng.Rows.Count
    numCols = targetRng.Columns.Count

    Dim startR As Long, startC As Long
    startR = IIf(HasColHeaders, 2, 1)
    startC = IIf(HasRowHeaders, 2, 1)

    If startR > numRows Or startC > numCols Then
        Set ApplyMatrixDataBars = Me
        Exit Function
    End If

    Dim dataArea As Object
    Set dataArea = targetRng.Worksheet.Range(targetRng.Cells(startR, startC), targetRng.Cells(numRows, numCols))

    On Error Resume Next
    Dim db As Object
    Set db = dataArea.FormatConditions.AddDatabar()
    If Not db Is Nothing Then
        db.BarColor.Color = BarColor
        If ShowValueOnly Then db.ShowValue = False
    End If
    On Error GoTo 0

    Set ApplyMatrixDataBars = Me
End Function

' Highlights an attached Row-Level Diff output table (produced by cDataFrame.Diff) in minimal COM calls:
' - ADDED rows: soft green; REMOVED rows: soft red; MODIFIED rows: soft amber + exact changed cells highlighted & bolded.
Public Function ApplyDiffStyling(Optional ByVal StatusColKey As Variant = "DiffStatus", _
                                 Optional ByVal ChangedColsKey As Variant = "ChangedColumns", _
                                 Optional ByVal AddedColor As Long = -1, _
                                 Optional ByVal ModifiedRowColor As Long = -1, _
                                 Optional ByVal ModifiedCellColor As Long = -1, _
                                 Optional ByVal RemovedColor As Long = -1) As cTableStyler
    CheckAttached "ApplyDiffStyling"
    If mDataBodyRange Is Nothing Or mRowCount = 0 Then
        Set ApplyDiffStyling = Me
        Exit Function
    End If

    Dim statusColIdx As Long, changedColIdx As Long
    statusColIdx = ResolveColIndex(StatusColKey)
    changedColIdx = ResolveColIndex(ChangedColsKey)
    If statusColIdx < 1 Or statusColIdx > mColumnCount Then
        Err.Raise 5, "cTableStyler.ApplyDiffStyling", "Status column not found."
    End If

    Dim didBegin As Boolean
    If Not mInBatchOperation Then
        Me.BeginUpdate
        didBegin = True
    End If
    On Error GoTo CleanUp

    Dim clrAdd As Long, clrModRow As Long, clrModCell As Long, clrRem As Long
    clrAdd = IIf(AddedColor >= 0, AddedColor, RGB(220, 252, 231))        ' Soft emerald
    clrModRow = IIf(ModifiedRowColor >= 0, ModifiedRowColor, RGB(254, 249, 195)) ' Soft amber
    clrModCell = IIf(ModifiedCellColor >= 0, ModifiedCellColor, RGB(253, 224, 71)) ' Vivid amber
    clrRem = IIf(RemovedColor >= 0, RemovedColor, RGB(254, 226, 226))    ' Soft rose

    Dim bodyVals As Variant
    If mRowCount = 1 And mColumnCount = 1 Then
        ReDim bodyVals(1 To 1, 1 To 1)
        bodyVals(1, 1) = mDataBodyRange.Value2
    Else
        bodyVals = mDataBodyRange.Value2
    End If

    Dim appObj As Object
    Set appObj = mWorksheet.Application

    Dim uAdd As Object, cAdd As Long
    Dim uModRow As Object, cModRow As Long
    Dim uModCell As Object, cModCell As Long
    Dim uRem As Object, cRem As Long

    Dim r As Long, st As String, chgStr As String
    Dim chgParts As Variant, pIdx As Long, colName As String, targetColIdx As Long
    For r = 1 To mRowCount
        st = UCase$(Trim$(mSafeGuard.SafeStr(bodyVals(r, statusColIdx))))
        Select Case st
            Case "ADDED"
                AppendUnionAndFlush appObj, uAdd, cAdd, mDataBodyRange.Rows(r), clrAdd, False
            Case "REMOVED"
                AppendUnionAndFlush appObj, uRem, cRem, mDataBodyRange.Rows(r), clrRem, False
            Case "MODIFIED"
                AppendUnionAndFlush appObj, uModRow, cModRow, mDataBodyRange.Rows(r), clrModRow, False
                If changedColIdx >= 1 And changedColIdx <= mColumnCount Then
                    chgStr = Trim$(mSafeGuard.SafeStr(bodyVals(r, changedColIdx)))
                    If Len(chgStr) > 0 Then
                        chgParts = Split(chgStr, ",")
                        For pIdx = LBound(chgParts) To UBound(chgParts)
                            colName = Trim$(CStr(chgParts(pIdx)))
                            If mColIndexMap.Exists(colName) Then
                                targetColIdx = mColIndexMap.Item(colName)
                                AppendUnionAndFlush appObj, uModCell, cModCell, mDataBodyRange.Cells(r, targetColIdx), clrModCell, True
                            End If
                        Next pIdx
                    End If
                End If
        End Select
    Next r

    FlushUnionFill uAdd, clrAdd, False
    FlushUnionFill uRem, clrRem, False
    FlushUnionFill uModRow, clrModRow, False
    FlushUnionFill uModCell, clrModCell, True

CleanUp:
    Dim errNum As Long, errDesc As String, errSrc As String
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    If didBegin Then Me.EndUpdate
    On Error GoTo 0
    If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
    Set ApplyDiffStyling = Me
End Function

Private Function AppendToUnionBucket(ByVal AppObj As Object, _
                                     ByRef UnionRng As Object, _
                                     ByRef BatchCount As Long, _
                                     ByVal AddRng As Object, _
                                     Optional ByVal ChunkLimit As Long = 50) As Object
    If UnionRng Is Nothing Then
        Set UnionRng = AddRng
    Else
        Set UnionRng = AppObj.Union(UnionRng, AddRng)
    End If
    BatchCount = BatchCount + 1
    If BatchCount >= ChunkLimit Then
        Set AppendToUnionBucket = UnionRng
        Set UnionRng = Nothing
        BatchCount = 0
    Else
        Set AppendToUnionBucket = Nothing
    End If
End Function

Private Sub AppendUnionAndFlush(ByVal AppObj As Object, _
                                ByRef UnionRng As Object, _
                                ByRef BatchCount As Long, _
                                ByVal CellOrRowRng As Object, _
                                ByVal FillColor As Long, _
                                ByVal MakeBold As Boolean)
    Dim flushRng As Object
    Set flushRng = AppendToUnionBucket(AppObj, UnionRng, BatchCount, CellOrRowRng, 50)
    If Not flushRng Is Nothing Then
        FlushUnionFill flushRng, FillColor, MakeBold
    End If
End Sub

Private Sub FlushUnionFill(ByRef UnionRng As Object, ByVal FillColor As Long, ByVal MakeBold As Boolean)
    If Not UnionRng Is Nothing Then
        UnionRng.Interior.Color = FillColor
        If MakeBold Then UnionRng.Font.Bold = True
        Set UnionRng = Nothing
    End If
End Sub

Private Sub ApplySectionRowStyle(ByVal TargetRng As Object, _
                                 ByVal Height As Double, _
                                 ByVal Bold As Boolean, _
                                 ByVal BgColor As Long, _
                                 ByVal FontColor As Long)
    TargetRng.RowHeight = Height
    If Bold Then TargetRng.Font.Bold = True
    If BgColor >= 0 Then TargetRng.Interior.Color = BgColor
    If FontColor >= 0 Then TargetRng.Font.Color = FontColor
End Sub

Private Sub ApplyTagBucketStyle(ByVal TargetRng As Object, _
                                ByVal FillColor As Long, _
                                ByVal FontColor As Long, _
                                ByVal BoldText As Boolean)
    TargetRng.Interior.Color = FillColor
    TargetRng.Font.Color = FontColor
    If BoldText Then TargetRng.Font.Bold = True
End Sub

' ==============================================================================
' Dynamic Zero-Config & DSL Styling (AutoStyle, AutoColorTags, ApplyStyleSpec)
' ==============================================================================

' Automatically styles an entire table by inspecting headers and sample cell types:
' applies executive theme + modern borders + zebra, formats money/percent/date columns,
' highlights status keywords, styles Total last row, and auto-fits columns.
Public Function AutoStyle(Optional ByVal ThemeName As String = "NAVY", _
                          Optional ByVal CurrencySymbol As String = "", _
                          Optional ByVal AddDataBarsOnPct As Boolean = True, _
                          Optional ByVal AutoFit As Boolean = True, _
                          Optional ByVal FreezeHdr As Boolean = False) As cTableStyler
    CheckAttached "AutoStyle"
    Me.ApplyFullTheme ThemeName, ApplyZebra:=True, ApplyBorders:=True, ModernBorders:=True

    If mDataBodyRange Is Nothing Or mRowCount = 0 Or mColumnCount = 0 Then
        If AutoFit Then Me.AutoFitWithLimits 10, 42
        Set AutoStyle = Me
        Exit Function
    End If

    Dim hdrNames() As String
    ReDim hdrNames(1 To mColumnCount)
    Dim c As Long
    If Not mHeaderRange Is Nothing Then
        Dim hVals As Variant
        If mColumnCount = 1 Then
            hdrNames(1) = mSafeGuard.SafeStr(mHeaderRange.Value2)
        Else
            hVals = mHeaderRange.Value2
            For c = 1 To mColumnCount
                hdrNames(c) = mSafeGuard.SafeStr(hVals(1, c))
            Next c
        End If
    End If

    Dim bodyVals As Variant
    If mRowCount = 1 And mColumnCount = 1 Then
        ReDim bodyVals(1 To 1, 1 To 1)
        bodyVals(1, 1) = mDataBodyRange.Value2
    Else
        bodyVals = mDataBodyRange.Value2
    End If

    Dim ucHdr As String, sampleNum As Boolean, sampleDate As Boolean, r As Long, v As Variant
    Dim sampleLimit As Long
    sampleLimit = IIf(mRowCount < 20, mRowCount, 20)

    For c = 1 To mColumnCount
        ucHdr = UCase$(Trim$(hdrNames(c)))
        sampleNum = False
        sampleDate = False
        For r = 1 To sampleLimit
            v = bodyVals(r, c)
            If Not IsEmpty(v) And Not IsNull(v) And Not IsError(v) Then
                If VarType(v) = vbDate Then
                    sampleDate = True
                ElseIf IsNumeric(v) And VarType(v) <> vbBoolean And VarType(v) <> vbString Then
                    sampleNum = True
                End If
            End If
        Next r

        If MatchesAnyPattern(ucHdr, Array("*PCT*", "*PERCENT*", "*RATE*", "*%*", "*PROGRESS*", "*COMPLETION*", "*MARGIN*", "*RATIO*", "*SHARE*")) And sampleNum Then
            Me.FormatAsPercent c, 1
            Me.AlignColumn c, -4152 ' xlRight
            If AddDataBarsOnPct Then Me.ApplyDataBars c
        ElseIf MatchesAnyPattern(ucHdr, Array("*BUDGET*", "*SALARY*", "*AMOUNT*", "*PRICE*", "*REVENUE*", "*COST*", "*VARIANCE*", "*SALES*", "*PROFIT*", "*INCOME*", "*EXPENSE*", "*TOTAL*")) And sampleNum Then
            If Len(CurrencySymbol) > 0 Then
                Me.FormatAsCurrency c, CurrencySymbol
            Else
                Me.FormatColumn c, "#,##0.00"
            End If
            Me.AlignColumn c, -4152 ' xlRight
        ElseIf MatchesAnyPattern(ucHdr, Array("*DATE*", "*DUE*", "*DEADLINE*", "*CREATED*", "*UPDATED*", "*START*", "*END*")) Or sampleDate Then
            Me.FormatAsDate c, "yyyy-mm-dd"
            Me.AlignColumn c, -4108 ' xlCenter
        ElseIf MatchesAnyPattern(ucHdr, Array("*STATUS*", "*STATE*", "*RESULT*", "*HEALTH*", "*PRIORITY*")) Then
            Me.AlignColumn c, -4108 ' xlCenter
            HighlightStatusKeywords c
        ElseIf MatchesAnyPattern(ucHdr, Array("ID", "*_ID", "*CODE*", "*KEY*")) Then
            Me.AlignColumn c, -4108 ' xlCenter
        ElseIf sampleNum Then
            Me.AlignColumn c, -4152 ' xlRight
        End If
    Next c

    ' Auto-detect Total / Summary last row
    If mRowCount >= 2 Then
        Dim lastFirst As String
        lastFirst = UCase$(Trim$(mSafeGuard.SafeStr(bodyVals(mRowCount, 1))))
        If Left$(lastFirst, 5) = "TOTAL" Or Left$(lastFirst, 11) = "GRAND TOTAL" Or Left$(lastFirst, 7) = "SUMMARY" Then
            Me.HighlightTotalRow TopBorder:=True, DoubleBottomBorder:=True
        End If
    End If

    If AutoFit Then Me.AutoFitWithLimits 10, 42
    If FreezeHdr Then Me.FreezeHeader
    Set AutoStyle = Me
End Function

' Assigns distinct Notion/Airtable-style pastel badge colors per unique value in ColumnKeyOrPattern.
Public Function AutoColorTags(ByVal ColumnKeyOrPattern As Variant, _
                              Optional ByVal BoldText As Boolean = True) As cTableStyler
    CheckAttached "AutoColorTags"
    If mDataBodyRange Is Nothing Or mRowCount = 0 Then
        Set AutoColorTags = Me
        Exit Function
    End If

    Dim colIndices As Variant
    colIndices = ResolveColIndices(ColumnKeyOrPattern)
    If UBound(colIndices) < LBound(colIndices) Then
        Set AutoColorTags = Me
        Exit Function
    End If

    Dim didBegin As Boolean
    If Not mInBatchOperation Then
        Me.BeginUpdate
        didBegin = True
    End If
    On Error GoTo CleanUp

    Dim bodyVals As Variant
    If mRowCount = 1 And mColumnCount = 1 Then
        ReDim bodyVals(1 To 1, 1 To 1)
        bodyVals(1, 1) = mDataBodyRange.Value2
    Else
        bodyVals = mDataBodyRange.Value2
    End If

    ' 10 curated pastel badge pairs (FillColor, FontColor)
    Dim palFills(0 To 9) As Long, palFonts(0 To 9) As Long
    palFills(0) = RGB(224, 242, 254): palFonts(0) = RGB(7, 89, 133)    ' Sky
    palFills(1) = RGB(220, 252, 231): palFonts(1) = RGB(22, 101, 52)   ' Emerald
    palFills(2) = RGB(254, 243, 199): palFonts(2) = RGB(146, 64, 14)   ' Amber
    palFills(3) = RGB(254, 226, 226): palFonts(3) = RGB(153, 27, 27)   ' Rose
    palFills(4) = RGB(243, 232, 255): palFonts(4) = RGB(107, 33, 168)  ' Purple
    palFills(5) = RGB(204, 251, 241): palFonts(5) = RGB(17, 94, 89)    ' Teal
    palFills(6) = RGB(224, 231, 255): palFonts(6) = RGB(55, 48, 163)   ' Indigo
    palFills(7) = RGB(255, 237, 213): palFonts(7) = RGB(154, 52, 18)   ' Orange
    palFills(8) = RGB(252, 231, 243): palFonts(8) = RGB(157, 23, 77)   ' Pink
    palFills(9) = RGB(241, 245, 249): palFonts(9) = RGB(51, 65, 85)    ' Slate

    Dim tagMap As Object
    Set tagMap = CreateObject("Scripting.Dictionary")
    tagMap.CompareMode = vbTextCompare

    Dim appObj As Object
    Set appObj = mWorksheet.Application

    Dim unionArr(0 To 9) As Object
    Dim batchArr(0 To 9) As Long
    Dim nextPalIdx As Long
    nextPalIdx = 0

    Dim i As Long, cIdx As Long, r As Long, keyStr As String, pSlot As Long, flushRng As Object
    For i = LBound(colIndices) To UBound(colIndices)
        cIdx = colIndices(i)
        If cIdx >= 1 And cIdx <= mColumnCount Then
            For r = 1 To mRowCount
                If Not IsEmpty(bodyVals(r, cIdx)) And Not IsNull(bodyVals(r, cIdx)) And Not IsError(bodyVals(r, cIdx)) Then
                    keyStr = Trim$(mSafeGuard.SafeStr(bodyVals(r, cIdx)))
                    If Len(keyStr) > 0 Then
                        If tagMap.Exists(keyStr) Then
                            pSlot = CLng(tagMap.Item(keyStr))
                        Else
                            pSlot = nextPalIdx Mod 10
                            tagMap.Add keyStr, pSlot
                            nextPalIdx = nextPalIdx + 1
                        End If

                        Set flushRng = AppendToUnionBucket(appObj, unionArr(pSlot), batchArr(pSlot), mDataBodyRange.Cells(r, cIdx), 50)
                        If Not flushRng Is Nothing Then
                            ApplyTagBucketStyle flushRng, palFills(pSlot), palFonts(pSlot), BoldText
                        End If
                    End If
                End If
            Next r
        End If
    Next i

    For pSlot = 0 To 9
        If Not unionArr(pSlot) Is Nothing Then
            ApplyTagBucketStyle unionArr(pSlot), palFills(pSlot), palFonts(pSlot), BoldText
            Set unionArr(pSlot) = Nothing
        End If
    Next pSlot

CleanUp:
    Dim errNum As Long, errDesc As String, errSrc As String
    errNum = Err.Number: errDesc = Err.Description: errSrc = Err.Source
    If didBegin Then Me.EndUpdate
    On Error GoTo 0
    If errNum <> 0 Then Err.Raise errNum, errSrc, errDesc
    Set AutoColorTags = Me
End Function

' Parses a compact semicolon-delimited DSL string and applies styling dynamically in 1 call.
' Example: "theme=CHARCOAL_GOLD; borders=modern; auto=true; tags=Department; autofit=true"
Public Function ApplyStyleSpec(ByVal SpecString As String) As cTableStyler
    CheckAttached "ApplyStyleSpec"
    Dim cleanSpec As String
    cleanSpec = Trim$(SpecString)
    If Len(cleanSpec) = 0 Then
        Set ApplyStyleSpec = Me
        Exit Function
    End If

    Dim parts As Variant, p As Variant, eqPos As Long
    Dim k As String, v As String, themeUsed As String
    themeUsed = "NAVY"
    parts = Split(cleanSpec, ";")

    For Each p In parts
        eqPos = InStr(1, CStr(p), "=", vbBinaryCompare)
        If eqPos > 0 Then
            k = LCase$(Trim$(Left$(CStr(p), eqPos - 1)))
            v = Trim$(Mid$(CStr(p), eqPos + 1))
            Select Case k
                Case "theme"
                    themeUsed = v
                    Me.ApplyFullTheme themeUsed, True, True, True
                Case "auto", "autostyle", "autoformat"
                    If ParseStyleBool(v, True) Then Me.AutoStyle themeUsed, "", True, False, False
                Case "borders"
                    Select Case LCase$(v)
                        Case "modern": Me.ApplyModernBorders
                        Case "thin": Me.ApplyBorders
                        Case "outer": Me.ApplyOuterBorder
                        Case "none", "clear": Me.ClearBorders
                    End Select
                Case "zebra"
                    If LCase$(v) = "true" Then
                        Me.ApplyZebraStripes
                    ElseIf LCase$(v) <> "false" Then
                        Dim zClr As Long
                        zClr = ParseStyleColor(v, -1)
                        If zClr >= 0 Then Me.ApplyZebraStripes zClr
                    End If
                Case "font"
                    If Len(v) > 0 Then Me.SetFont v
                Case "money", "currency"
                    If Len(v) > 0 Then Me.FormatAsCurrency v
                Case "pct", "percent"
                    If Len(v) > 0 Then Me.FormatAsPercent v
                Case "date"
                    If Len(v) > 0 Then Me.FormatAsDate v
                Case "tags", "autotags"
                    If Len(v) > 0 Then Me.AutoColorTags v
                Case "databars"
                    If Len(v) > 0 Then Me.ApplyDataBars v
                Case "colorscale"
                    If Len(v) > 0 Then Me.ApplyColorScale v
                Case "total"
                    If ParseStyleBool(v, True) Then Me.HighlightTotalRow TopBorder:=True, DoubleBottomBorder:=True
                Case "diff"
                    If ParseStyleBool(v, True) Then Me.ApplyDiffStyling
                Case "slicers", "slicer"
                    If Len(v) > 0 Then Me.AddSlicers Split(v, ",")
                Case "headerheight"
                    If IsNumeric(v) Then Me.SetHeaderRowHeight CDbl(v)
                Case "rowheight"
                    If IsNumeric(v) Then Me.SetDataRowHeight CDbl(v)
                Case "autofit"
                    If ParseStyleBool(v, True) Then Me.AutoFitWithLimits 10, 42
                Case "freeze"
                    If ParseStyleBool(v, False) Then
                        Me.FreezeHeader
                    ElseIf IsNumeric(v) Then
                        Me.FreezeHeader CLng(v)
                    End If
            End Select
        End If
    Next p

    Set ApplyStyleSpec = Me
End Function

Private Function MatchesAnyPattern(ByVal UpperText As String, ByVal Patterns As Variant) As Boolean
    Dim pat As Variant
    For Each pat In Patterns
        If UpperText Like CStr(pat) Then
            MatchesAnyPattern = True
            Exit Function
        End If
    Next pat
End Function

Private Sub HighlightStatusKeywords(ByVal ColIdx As Long)
    Dim posVals As Variant, warnVals As Variant, negVals As Variant
    posVals = Array("Done", "Pass", "Passed", "OK", "On Track", "Approved", "Active", "Complete", "Completed", "Under Budget")
    warnVals = Array("Pending", "Monitoring", "In Progress", "Warning", "Review", "Hold")
    negVals = Array("Fail", "Failed", "Over Budget", "Blocked", "Error", "Critical", "Delayed", "Rejected", "Cancelled", "Cancel")

    Dim val As Variant
    For Each val In posVals
        Me.HighlightValues ColIdx, CStr(val), RGB(220, 252, 231), RGB(22, 101, 52)
    Next val
    For Each val In warnVals
        Me.HighlightValues ColIdx, CStr(val), RGB(254, 243, 199), RGB(146, 64, 14)
    Next val
    For Each val In negVals
        Me.HighlightValues ColIdx, CStr(val), RGB(254, 226, 226), RGB(153, 27, 27)
    Next val
End Sub

Private Function BuildStyleParamDict(ByVal Params As Variant) As Object
    If IsEmpty(Params) Or IsNull(Params) Then Exit Function
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    If IsObject(Params) Then
        If Params Is Nothing Then Exit Function
        If TypeOf Params Is cDataFrame Then
            Dim cfgDf As cDataFrame
            Set cfgDf = Params
            If cfgDf.ColumnCount >= 2 Then
                Dim rIdx As Long
                For rIdx = 1 To cfgDf.RowCount
                    d(Trim$(CStr(cfgDf.Item(rIdx, 1)))) = CStr(cfgDf.Item(rIdx, 2))
                Next rIdx
            End If
            Set BuildStyleParamDict = d
            Exit Function
        Else
            On Error Resume Next
            Dim kItem As Variant
            For Each kItem In Params.Keys
                d(Trim$(CStr(kItem))) = CStr(Params.Item(kItem))
            Next kItem
            On Error GoTo 0
            Set BuildStyleParamDict = d
            Exit Function
        End If
    ElseIf VarType(Params) = vbString Then
        Dim parts As Variant, p As Variant, eqPos As Long
        parts = Split(CStr(Params), ";")
        For Each p In parts
            eqPos = InStr(1, CStr(p), "=", vbBinaryCompare)
            If eqPos > 1 Then
                d(Trim$(Left$(CStr(p), eqPos - 1))) = Trim$(Mid$(CStr(p), eqPos + 1))
            End If
        Next p
        Set BuildStyleParamDict = d
    End If
End Function

Private Function SubstituteStyleParams(ByVal RawText As String, ByVal ParamDict As Object) As String
    Dim s As String
    s = RawText
    If ParamDict Is Nothing Or InStr(1, s, "{{", vbBinaryCompare) = 0 Then
        SubstituteStyleParams = s
        Exit Function
    End If
    Dim k As Variant
    For Each k In ParamDict.Keys
        s = Replace$(s, "{{" & CStr(k) & "}}", CStr(ParamDict.Item(k)), 1, -1, vbTextCompare)
    Next k
    SubstituteStyleParams = s
End Function

Private Function ScopeMatchesTarget(ByVal RowScopeRaw As String, ByVal TargetScope As String) As Boolean
    Dim ucRow As String, ucTarget As String
    ucRow = UCase$(Trim$(RowScopeRaw))
    ucTarget = UCase$(Trim$(TargetScope))
    If Len(ucRow) = 0 Or ucRow = "ALL" Or ucRow = "*" Then
        ScopeMatchesTarget = True
        Exit Function
    End If

    Dim tokens As Variant, tok As Variant, cleanTok As String
    tokens = Split(ucRow, ",")
    For Each tok In tokens
        cleanTok = Trim$(CStr(tok))
        If Len(cleanTok) > 0 Then
            If ucTarget Like cleanTok Then
                ScopeMatchesTarget = True
                Exit Function
            End If
        End If
    Next tok
    ScopeMatchesTarget = False
End Function

' ==============================================================================
' TableName Format Painter, Batch Workbook Styling & ListObject Style Controls
' ==============================================================================

' Copies visual styling (header fill/font/alignment, zebra, column widths, number formats, borders)
' from a template TableName, ListObject, or Range onto the attached table.
Public Function CopyStyleFromTable(ByVal TemplateTableOrRange As Variant, _
                                   Optional ByVal CopyColumnWidths As Boolean = True, _
                                   Optional ByVal CopyNumberFormats As Boolean = True, _
                                   Optional ByVal CopyBorders As Boolean = True) As cTableStyler
    CheckAttached "CopyStyleFromTable"
    If mTableRange Is Nothing Or mColumnCount = 0 Then
        Set CopyStyleFromTable = Me
        Exit Function
    End If

    Dim srcRange As Object, srcHasHdr As Boolean
    srcHasHdr = True
    If VarType(TemplateTableOrRange) = vbString Then
        Dim srcLo As Object
        Set srcLo = FindListObjectByName(CStr(TemplateTableOrRange))
        Set srcRange = srcLo.Range
        On Error Resume Next
        srcHasHdr = srcLo.ShowHeaders
        On Error GoTo 0
    ElseIf IsObject(TemplateTableOrRange) Then
        If TemplateTableOrRange Is Nothing Then
            Err.Raise 91, "cTableStyler.CopyStyleFromTable", "TemplateTableOrRange cannot be Nothing."
        End If
        On Error Resume Next
        Dim testLo As Object
        Set testLo = TemplateTableOrRange.ListColumns
        On Error GoTo 0
        If Not testLo Is Nothing Then
            Set srcRange = TemplateTableOrRange.Range
            On Error Resume Next
            srcHasHdr = TemplateTableOrRange.ShowHeaders
            On Error GoTo 0
        Else
            Set srcRange = TemplateTableOrRange
        End If
    Else
        Err.Raise 5, "cTableStyler.CopyStyleFromTable", "TemplateTableOrRange must be a TableName string, ListObject, or Range."
    End If

    Dim srcCols As Long, srcRows As Long
    srcCols = srcRange.Columns.Count
    srcRows = srcRange.Rows.Count
    If srcCols = 0 Or srcRows = 0 Then
        Set CopyStyleFromTable = Me
        Exit Function
    End If

    Dim didBegin As Boolean
    If Not mInBatchOperation Then
        Me.BeginUpdate
        didBegin = True
    End If

    On Error GoTo ErrCopyStyle
    ' 1. Copy Header visual style
    If srcHasHdr And Not mHeaderRange Is Nothing Then
        With srcRange.Rows(1).Cells(1, 1)
            mHeaderRange.Interior.Color = .Interior.Color
            mHeaderRange.Font.Name = .Font.Name
            mHeaderRange.Font.Size = .Font.Size
            mHeaderRange.Font.Color = .Font.Color
            mHeaderRange.Font.Bold = .Font.Bold
            mHeaderRange.HorizontalAlignment = .HorizontalAlignment
            mHeaderRange.RowHeight = srcRange.Rows(1).RowHeight
        End With
    End If

    ' 2. Copy Body font, height, and zebra stripe if template has >= 2 data rows
    Dim srcDataStart As Long
    srcDataStart = IIf(srcHasHdr, 2, 1)
    If srcRows >= srcDataStart And Not mDataBodyRange Is Nothing Then
        With srcRange.Rows(srcDataStart).Cells(1, 1)
            mDataBodyRange.Font.Name = .Font.Name
            mDataBodyRange.Font.Size = .Font.Size
            mDataBodyRange.RowHeight = srcRange.Rows(srcDataStart).RowHeight
        End With
        If srcRows >= srcDataStart + 1 Then
            Dim c1 As Long, c2 As Long
            c1 = CLng(srcRange.Rows(srcDataStart).Cells(1, 1).Interior.Color)
            c2 = CLng(srcRange.Rows(srcDataStart + 1).Cells(1, 1).Interior.Color)
            If c1 <> c2 Then Me.ApplyZebraStripes c2
        End If
    End If

    ' 3. Map template header names -> template column index for smart name-based matching
    Dim srcHdrMap As Object
    Set srcHdrMap = CreateObject("Scripting.Dictionary")
    srcHdrMap.CompareMode = vbTextCompare
    Dim sc As Long, hTxt As String
    If srcHasHdr Then
        For sc = 1 To srcCols
            hTxt = Trim$(mSafeGuard.SafeStr(srcRange.Cells(1, sc).Value2))
            If Len(hTxt) > 0 And Not srcHdrMap.Exists(hTxt) Then srcHdrMap.Add hTxt, sc
        Next sc
    End If

    ' 4. Copy ColumnWidths & NumberFormats per matching column (header name first, positional fallback)
    Dim tc As Long, matchCol As Long, tgtHdr As String
    For tc = 1 To mColumnCount
        matchCol = 0
        If mHasHeaders And Not mHeaderRange Is Nothing Then
            tgtHdr = Trim$(mSafeGuard.SafeStr(mHeaderRange.Cells(1, tc).Value2))
            If srcHdrMap.Exists(tgtHdr) Then matchCol = CLng(srcHdrMap.Item(tgtHdr))
        End If
        If matchCol = 0 And tc <= srcCols Then matchCol = tc

        If matchCol > 0 Then
            If CopyColumnWidths Then
                mTableRange.Columns(tc).ColumnWidth = srcRange.Columns(matchCol).ColumnWidth
            End If
            If CopyNumberFormats And Not mDataBodyRange Is Nothing And srcRows >= srcDataStart Then
                mDataBodyRange.Columns(tc).NumberFormat = srcRange.Cells(srcDataStart, matchCol).NumberFormat
                mDataBodyRange.Columns(tc).HorizontalAlignment = srcRange.Cells(srcDataStart, matchCol).HorizontalAlignment
            End If
        End If
    Next tc

    ' 5. Copy Borders
    If CopyBorders Then
        Dim bEdge As Variant
        On Error Resume Next
        For Each bEdge In Array(7, 8, 9, 10)
            With srcRange.Borders(CLng(bEdge))
                If .LineStyle <> -4142 Then
                    mTableRange.Borders(CLng(bEdge)).LineStyle = .LineStyle
                    mTableRange.Borders(CLng(bEdge)).Weight = .Weight
                    mTableRange.Borders(CLng(bEdge)).Color = .Color
                Else
                    mTableRange.Borders(CLng(bEdge)).LineStyle = -4142
                End If
            End With
        Next bEdge
        If srcHasHdr And Not mHeaderRange Is Nothing Then
            With srcRange.Rows(1).Borders(9)
                If .LineStyle <> -4142 Then
                    mHeaderRange.Borders(9).LineStyle = .LineStyle
                    mHeaderRange.Borders(9).Weight = .Weight
                    mHeaderRange.Borders(9).Color = .Color
                End If
            End With
        End If
        If srcRows >= srcDataStart + 1 And Not mDataBodyRange Is Nothing And mRowCount > 1 Then
            With srcRange.Rows(srcDataStart & ":" & srcRows).Borders(12)
                If .LineStyle <> -4142 Then
                    mDataBodyRange.Borders(12).LineStyle = .LineStyle
                    mDataBodyRange.Borders(12).Weight = .Weight
                    mDataBodyRange.Borders(12).Color = .Color
                End If
            End With
        End If
        On Error GoTo ErrCopyStyle
    End If

    If didBegin Then Me.EndUpdate
    Set CopyStyleFromTable = Me
    Exit Function

ErrCopyStyle:
    Dim eN As Long, eS As String, eD As String
    eN = Err.Number: eS = Err.Source: eD = Err.Description
    If didBegin Then Me.EndUpdate
    On Error GoTo 0
    Err.Raise eN, eS, eD
End Function

' Configures native Excel ListObject table style properties (auto-converts Range to Table if needed).
Public Function ConfigureListObjectStyle(Optional ByVal TableStyleName As String = "", _
                                         Optional ByVal ShowRowStripes As Variant = Empty, _
                                         Optional ByVal ShowColumnStripes As Variant = Empty, _
                                         Optional ByVal ShowFirstColumn As Variant = Empty, _
                                         Optional ByVal ShowLastColumn As Variant = Empty, _
                                         Optional ByVal ShowAutoFilter As Variant = Empty, _
                                         Optional ByVal ShowTotals As Variant = Empty) As cTableStyler
    CheckAttached "ConfigureListObjectStyle"
    If mListObject Is Nothing Then
        ConvertToTable
    End If

    On Error Resume Next
    If Len(Trim$(TableStyleName)) > 0 Then mListObject.TableStyle = Trim$(TableStyleName)
    If Not IsEmpty(ShowRowStripes) Then mListObject.ShowTableStyleRowStripes = CBool(ShowRowStripes)
    If Not IsEmpty(ShowColumnStripes) Then mListObject.ShowTableStyleColumnStripes = CBool(ShowColumnStripes)
    If Not IsEmpty(ShowFirstColumn) Then mListObject.ShowTableStyleFirstColumn = CBool(ShowFirstColumn)
    If Not IsEmpty(ShowLastColumn) Then mListObject.ShowTableStyleLastColumn = CBool(ShowLastColumn)
    If Not IsEmpty(ShowAutoFilter) Then mListObject.ShowAutoFilter = CBool(ShowAutoFilter)
    If Not IsEmpty(ShowTotals) Then mListObject.ShowTotals = CBool(ShowTotals)
    On Error GoTo 0

    Set ConfigureListObjectStyle = Me
End Function

' Scans all Excel Tables (ListObjects) in the Workbook and applies matching rules from ConfigTableOrDf
' based on TargetTable/Scope wildcard patterns. Returns the number of styled tables.
Public Function ApplyBatchStylesFromTable(ByVal ConfigTableOrDf As Variant, _
                                          Optional ByVal SheetOrWorkbook As Object = Nothing, _
                                          Optional ByVal Params As Variant = Empty, _
                                          Optional ByVal Report As cRunReport = Nothing) As Long
    Dim targetWb As Object
    If Not SheetOrWorkbook Is Nothing Then
        On Error Resume Next
        Dim wsTest As Object
        Set wsTest = SheetOrWorkbook.Worksheets
        On Error GoTo 0
        If Not wsTest Is Nothing Then
            Set targetWb = SheetOrWorkbook
        Else
            Set targetWb = SheetOrWorkbook.Parent
        End If
    ElseIf Not mWorksheet Is Nothing Then
        Set targetWb = mWorksheet.Parent
    Else
        Set targetWb = Application.ActiveWorkbook
    End If

    Dim prevWs As Object
    Set prevWs = mWorksheet
    If mWorksheet Is Nothing Then Set mWorksheet = targetWb.Worksheets(1)
    Dim cfgDf As cDataFrame
    Set cfgDf = ResolveStyleConfigDf(ConfigTableOrDf)
    Set mWorksheet = prevWs

    If cfgDf.RowCount = 0 Then
        If Not Report Is Nothing Then Report.AddWarning "Config", "Style configuration is empty; no tables styled."
        ApplyBatchStylesFromTable = 0
        Exit Function
    End If

    Dim scopeCol As String, enabledCol As String
    scopeCol = FindStyleColName(cfgDf, Array("TargetTable", "TableName", "Scope", "Section", "TableScope"))
    enabledCol = FindStyleColName(cfgDf, Array("Enabled", "Active", "IsEnabled"))

    Dim cfgTableName As String
    If VarType(ConfigTableOrDf) = vbString Then
        cfgTableName = Trim$(CStr(ConfigTableOrDf))
        If InStr(1, cfgTableName, "!", vbBinaryCompare) > 0 Then
            cfgTableName = Trim$(Mid$(cfgTableName, InStr(1, cfgTableName, "!", vbBinaryCompare) + 1))
        End If
    ElseIf IsObject(ConfigTableOrDf) Then
        On Error Resume Next
        If Not ConfigTableOrDf.ListColumns Is Nothing Then cfgTableName = ConfigTableOrDf.Name
        On Error GoTo 0
    End If

    Dim styledCount As Long
    styledCount = 0
    Dim ws As Object, lo As Object, r As Long, rowPat As String, isMatch As Boolean, st As cTableStyler
    For Each ws In targetWb.Worksheets
        If ws.ProtectContents Then
            If Not Report Is Nothing Then Report.AddWarning ws.Name, "Worksheet is protected; skipped."
            GoTo NextBatchWs
        End If
        For Each lo In ws.ListObjects
            If Len(cfgTableName) > 0 And StrComp(lo.Name, cfgTableName, vbTextCompare) = 0 Then
                GoTo NextBatchLo
            End If

            isMatch = False
            If Len(scopeCol) = 0 Then
                isMatch = True
            Else
                For r = 1 To cfgDf.RowCount
                    If Len(enabledCol) > 0 Then
                        If Not ParseStyleBool(cfgDf.Item(r, enabledCol), True) Then GoTo NextCfgCheck
                    End If
                    rowPat = mSafeGuard.SafeStr(cfgDf.Item(r, scopeCol))
                    If ScopeMatchesTarget(rowPat, lo.Name) Then
                        isMatch = True
                        Exit For
                    End If
NextCfgCheck:
                Next r
            End If

            If isMatch Then
                Set st = New cTableStyler
                If Not Report Is Nothing Then
                    On Error Resume Next
                    st.AttachListObject lo
                    st.ApplyStyleFromTable cfgDf, TargetScope:=lo.Name, Params:=Params, BatchUpdate:=True
                    If Err.Number <> 0 Then
                        Report.AddError ws.Name & "!" & lo.Name, Err.Number, Err.Description
                        Err.Clear
                    Else
                        Report.RecordSuccess ws.Name & "!" & lo.Name, "Styled table"
                        styledCount = styledCount + 1
                    End If
                    On Error GoTo 0
                Else
                    st.AttachListObject lo
                    st.ApplyStyleFromTable cfgDf, TargetScope:=lo.Name, Params:=Params, BatchUpdate:=True
                    styledCount = styledCount + 1
                End If
            End If
NextBatchLo:
        Next lo
NextBatchWs:
    Next ws

    ApplyBatchStylesFromTable = styledCount
End Function

Private Function FindListObjectByName(ByVal TableName As String, _
                                      Optional ByVal SheetOrWorkbook As Object = Nothing) As Object
    Dim strName As String
    strName = Trim$(TableName)
    If Len(strName) = 0 Then
        Err.Raise 5, "cTableStyler.FindListObjectByName", "TableName cannot be blank."
    End If

    Dim targetObj As Object
    If Not SheetOrWorkbook Is Nothing Then
        Set targetObj = SheetOrWorkbook
    ElseIf Not mWorksheet Is Nothing Then
        Set targetObj = mWorksheet.Parent
    Else
        Set targetObj = Application.ActiveWorkbook
    End If

    Dim bangPos As Long
    bangPos = InStr(1, strName, "!", vbBinaryCompare)
    Dim foundLo As Object
    Set foundLo = Nothing

    If bangPos > 1 Then
        Dim sheetToken As String, tblToken As String
        sheetToken = Trim$(Left$(strName, bangPos - 1))
        If Left$(sheetToken, 1) = "'" And Right$(sheetToken, 1) = "'" And Len(sheetToken) >= 2 Then
            sheetToken = Mid$(sheetToken, 2, Len(sheetToken) - 2)
        End If
        tblToken = Trim$(Mid$(strName, bangPos + 1))
        On Error Resume Next
        Set foundLo = targetObj.Worksheets(sheetToken).ListObjects(tblToken)
        On Error GoTo 0
    Else
        On Error Resume Next
        Set foundLo = targetObj.ListObjects(strName)
        If foundLo Is Nothing Then
            Err.Clear
            Dim ws As Object
            For Each ws In targetObj.Worksheets
                Set foundLo = ws.ListObjects(strName)
                If Not foundLo Is Nothing Then Exit For
            Next ws
        End If
        On Error GoTo 0
    End If

    If foundLo Is Nothing Then
        Err.Raise 9, "cTableStyler.FindListObjectByName", "Excel Table '" & strName & "' not found."
    End If
    Set FindListObjectByName = foundLo
End Function

Private Function ParseInlineOptionBool(ByVal SpecText As String, ByVal KeyName As String) As Variant
    If Len(Trim$(SpecText)) = 0 Then
        ParseInlineOptionBool = Empty
        Exit Function
    End If
    Dim parts As Variant, p As Variant, eqPos As Long, k As String, v As String
    parts = Split(SpecText, ";")
    For Each p In parts
        eqPos = InStr(1, CStr(p), "=", vbBinaryCompare)
        If eqPos > 1 Then
            k = LCase$(Trim$(Left$(CStr(p), eqPos - 1)))
            If k = LCase$(KeyName) Then
                v = Trim$(Mid$(CStr(p), eqPos + 1))
                ParseInlineOptionBool = ParseStyleBool(v, True)
                Exit Function
            End If
        End If
    Next p
    ParseInlineOptionBool = Empty
End Function

Private Sub CheckAttached(ByVal MethodName As String)
    If mWorksheet Is Nothing Or mTopLeftCell Is Nothing Then
        Err.Raise 91, "cTableStyler." & MethodName, _
            "Styler is not attached to a Range or DataFrame. Call Attach() or AttachRange() first."
    End If
End Sub
