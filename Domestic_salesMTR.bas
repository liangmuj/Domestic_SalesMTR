Attribute VB_Name = "模块1"
Option Explicit

' ============================================================
' 内销材质报告（MTR）按订单批量生成并导出   —— 模块1（V2 增强版）
' 主入口：生成并导出MTR
' 模板区域：MTR!A1:S49（49 行 = 一份报告块），明细区 A24:S43（20 行）
' 输出目录：ThisWorkbook.Path & "\MTR导出\"
' 输出规则：每个订单ID一个 .xlsx，且仅一张工作表；
'           bc/stem/ball 按 49 行一块纵向堆叠在同一张表内，
'           不同部件类别不混写同一块，单类别超过 20 条自动续块。
' 标准值行：依据每块 A24 的部件名称对应第 12 行材质，匹配 MaterialStd。
' 导出方式：启动时选择「仅按订单导出」或「另加合并版 xlsx + PDF」
' 合并版：所有订单的 49 行报告块纵向排列在同一张工作表，每块一页
' 增强校验：表头缺失/重复一次性汇总、订单双向核对、输出占用预检、
'           出错上下文定位、跳过字段汇总提示、表头列号缓存
' ============================================================

Private Const BLOCK_ROWS As Long = 49
Private Const DATA_TOP As Long = 24
Private Const DATA_CAP As Long = 20
Private Const DATA_HDR_ROW As Long = 20
Private Const SH_MTR As String = "MTR"
Private Const SH_ORDER As String = "订单信息"
Private Const SH_HEAT As String = "炉号信息"
Private Const SH_STD As String = "MaterialStd"
Private Const DIR_OUT As String = "MTR导出"
Private Const ROW_HEIGHT As Double = 17.6
Private Const COL_WIDTH As Double = 4.22
Private Const COL_WIDTH_A As Double = 7
Private Const MERGE_XLSX As String = "所有订单合并_MTR.xlsx"
Private Const MERGE_PDF As String = "所有订单合并_MTR.pdf"
Private Const ERR_NO_HEADER As Long = 1010
Private Const ERR_DUP_HEADER As Long = 1011

' 模块级状态：每次运行开头重置
Private mSkipAllStdMissing As Boolean
Private mCtx As String
Private mWarnList As String
Private mHeaderCache As Object

Public Sub 生成并导出MTR()
    GenerateMTRReports
End Sub

Public Sub GenerateMTRReports()
    Dim wb As Workbook, wbOut As Workbook
    Dim wsMtr As Worksheet, wsOrd As Worksheet, wsHeat As Worksheet, wsStd As Worksheet
    Dim wsOut As Worksheet, wsTmp As Worksheet
    Dim outDir As String, outPath As String
    Dim ordLastRow As Long, heatLastRow As Long, stdLastRow As Long
    Dim colOrdId As Long, colHeatId As Long, colHeatCat As Long, colHeatMat As Long
    Dim dictOrders As Object, dictHeatOrders As Object, dictGroups As Object
    Dim dictSheetNames As Object
    Dim colRows As Collection, colDefault As Collection, colEmpty As Collection
    Dim ordKey As Variant, catKey As Variant, v As Variant
    Dim r As Long, c As Long, ordRow As Long, nBlocks As Long, b As Long
    Dim baseRow As Long, blockIdx As Long, totalBlocks As Long, orderCount As Long
    Dim sId As String, sCat As String, sMatFallback As String, sPoNo As String
    Dim oldScreen As Boolean, oldEvents As Boolean, oldAlerts As Boolean
    Dim wbAll As Workbook, wsAll As Worksheet
    Dim allRow As Long, i As Long, mergeBlocks As Long, mergePages As Long
    Dim ansMode As VbMsgBoxResult, wantMerge As Boolean
    Dim mergeXlsx As String, mergePdf As String
    Dim sMiss As String, sDup As String, sOrphan As String, sNoHeat As String
    Dim sCheckMsg As String, sBusy As String, errNum As Long, errDesc As String

    On Error GoTo ErrHandler
    oldScreen = Application.ScreenUpdating
    oldEvents = Application.EnableEvents
    oldAlerts = Application.DisplayAlerts
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    mSkipAllStdMissing = False
    mWarnList = vbNullString
    mCtx = "初始化"
    Set mHeaderCache = CreateObject("Scripting.Dictionary")
    Set dictSheetNames = CreateObject("Scripting.Dictionary")

    Set wb = ThisWorkbook
    Set wsMtr = wb.Worksheets(SH_MTR)
    Set wsOrd = wb.Worksheets(SH_ORDER)
    Set wsHeat = wb.Worksheets(SH_HEAT)
    Set wsStd = wb.Worksheets(SH_STD)

    ' 0. 启动前一次性校验所有必需表头（缺失与重复全部列出）
    mCtx = "表头校验"
    PreCheckHeaders wsOrd, wsHeat, wsStd, wsMtr, sMiss, sDup
    If Len(sMiss) > 0 Or Len(sDup) > 0 Then
        Application.ScreenUpdating = True
        sCheckMsg = "启动前表头校验未通过，请先修正以下问题：" & vbCrLf
        If Len(sMiss) > 0 Then sCheckMsg = sCheckMsg & vbCrLf & "【缺失表头】" & vbCrLf & sMiss
        If Len(sDup) > 0 Then sCheckMsg = sCheckMsg & vbCrLf & "【重复表头】" & vbCrLf & sDup
        MsgBox sCheckMsg, vbExclamation, "内销材质报告 · 表头校验"
        GoTo CleanExit
    End If

    colOrdId = FindCol(wsOrd, "订单ID")
    colHeatId = FindCol(wsHeat, "订单ID")
    colHeatCat = FindCol(wsHeat, "部件类别")
    colHeatMat = FindCol(wsHeat, "材质")
    ordLastRow = LastRowInCol(wsOrd, colOrdId)
    heatLastRow = LastRowInCol(wsHeat, colHeatId)
    stdLastRow = LastRowInCol(wsStd, 1)

    If ordLastRow < 2 Then Err.Raise vbObjectError + 1001, , "订单信息表无订单数据。"
    If heatLastRow < 2 Then Err.Raise vbObjectError + 1002, , "炉号信息表无炉号记录。"

    outDir = wb.Path & Application.PathSeparator & DIR_OUT
    If Len(Dir(outDir, vbDirectory)) = 0 Then MkDir outDir

    ' 1. 收集订单ID（规范化、去重、保持出现顺序），并做双向核对
    mCtx = "收集与核对订单ID"
    Set dictOrders = CreateObject("Scripting.Dictionary")
    For r = 2 To ordLastRow
        sId = NormOrderKey(wsOrd.Cells(r, colOrdId).Value)
        If Len(sId) > 0 And Not dictOrders.Exists(sId) Then dictOrders.Add sId, r
    Next r
    If dictOrders.Count = 0 Then Err.Raise vbObjectError + 1003, , "订单信息表中未找到有效订单ID。"

    Set dictHeatOrders = CreateObject("Scripting.Dictionary")
    For r = 2 To heatLastRow
        sId = NormOrderKey(wsHeat.Cells(r, colHeatId).Value)
        If Len(sId) > 0 And Not dictHeatOrders.Exists(sId) Then dictHeatOrders.Add sId, r
    Next r

    For Each v In dictHeatOrders.Keys
        If Not dictOrders.Exists(CStr(v)) Then
            sOrphan = sOrphan & CStr(v) & "、"
        End If
    Next v
    For Each v In dictOrders.Keys
        If Not dictHeatOrders.Exists(CStr(v)) Then
            sNoHeat = sNoHeat & CStr(v) & "、"
        End If
    Next v

    ' 2. 选择导出方式（启动时只弹一次，合并显示订单核对结果）
    sCheckMsg = vbNullString
    If Len(sOrphan) > 0 Then
        sCheckMsg = sCheckMsg & vbCrLf & "【炉号信息有、订单信息无】" & ListPreview(sOrphan, 10) & "（不会生成报告）"
    End If
    If Len(sNoHeat) > 0 Then
        sCheckMsg = sCheckMsg & vbCrLf & "【订单信息有、炉号信息无】" & ListPreview(sNoHeat, 10) & "（将生成空表头报告）"
    End If
    If Len(sCheckMsg) > 0 Then sCheckMsg = vbCrLf & "订单核对提示：" & sCheckMsg

    Application.ScreenUpdating = True
    ansMode = MsgBox("即将导出 " & dictOrders.Count & " 个订单的 MTR 报告。" & sCheckMsg & vbCrLf & vbCrLf & _
           "【是(Y)】仅按原方式导出（每个订单 1 个 xlsx）" & vbCrLf & _
           "【否(N)】另加一份所有订单合并的 xlsx，并导出 PDF" & vbCrLf & _
           "【取消】不运行", vbYesNoCancel + vbQuestion + vbDefaultButton1, "内销材质报告 · 导出方式")
    Application.ScreenUpdating = False
    If ansMode = vbCancel Then GoTo CleanExit
    wantMerge = (ansMode = vbNo)

    ' 3. 预检目标文件是否被占用（含合并版）
    mCtx = "输出文件占用预检"
    sBusy = CheckOutputFiles(outDir, wsOrd, dictOrders, wantMerge)
    If Len(sBusy) > 0 Then
        Application.ScreenUpdating = True
        MsgBox "以下输出文件正被占用或只读，请先关闭后再运行：" & vbCrLf & vbCrLf & sBusy, _
               vbExclamation, "内销材质报告 · 文件占用"
        GoTo CleanExit
    End If

    If wantMerge Then
        mCtx = "初始化合并工作簿"
        Set wbAll = Workbooks.Add
        wsMtr.Copy Before:=wbAll.Worksheets(1)
        Set wsAll = wbAll.Worksheets(1)
        wsAll.Name = "所有订单_MTR"
        For i = wbAll.Worksheets.Count To 1 Step -1
            If wbAll.Worksheets(i).Name <> wsAll.Name Then wbAll.Worksheets(i).Delete
        Next i
        allRow = 1
        For c = 1 To 19
            wsAll.Columns(c).ColumnWidth = COL_WIDTH
        Next c
        wsAll.Columns(1).ColumnWidth = COL_WIDTH_A
    End If

    ' 4. 逐个订单生成一个 xlsx（仅一张工作表）
    For Each ordKey In dictOrders.Keys
        mCtx = "订单ID=" & CStr(ordKey)
        ordRow = CLng(dictOrders(ordKey))
        Set dictGroups = CreateObject("Scripting.Dictionary")
        For r = 2 To heatLastRow
            If NormOrderKey(wsHeat.Cells(r, colHeatId).Value) = CStr(ordKey) Then
                sCat = Trim$(CStr(wsHeat.Cells(r, colHeatCat).Value))
                If Len(sCat) > 0 Then
                    If Not dictGroups.Exists(sCat) Then
                        Set colRows = New Collection
                        dictGroups.Add sCat, colRows
                    End If
                    Set colRows = dictGroups(sCat)
                    colRows.Add r
                End If
            End If
        Next r

        If dictGroups.Count = 0 Then
            Set dictGroups = CreateObject("Scripting.Dictionary")
            Set colEmpty = New Collection
            dictGroups.Add "未分类", colEmpty
        End If

        Set wbOut = Workbooks.Add
        Set colDefault = New Collection
        For Each wsTmp In wbOut.Worksheets
            colDefault.Add wsTmp.Name
        Next wsTmp

        ' 以 MTR 为唯一工作表，删除默认空白表
        wsMtr.Copy Before:=wbOut.Worksheets(1)
        Set wsOut = wbOut.Worksheets(1)
        wsOut.Name = UniqueSheetName(CStr(ordKey) & "_MTR", dictSheetNames)
        On Error Resume Next
        For Each v In colDefault
            wbOut.Worksheets(CStr(v)).Delete
        Next v
        On Error GoTo ErrHandler
        For c = 1 To 19
            wsOut.Columns(c).ColumnWidth = COL_WIDTH
        Next c
        wsOut.Columns(1).ColumnWidth = COL_WIDTH_A

        blockIdx = 0
        For Each catKey In dictGroups.Keys
            Set colRows = dictGroups(catKey)
            nBlocks = 1
            If colRows.Count > 0 Then nBlocks = (colRows.Count + DATA_CAP - 1) \ DATA_CAP

            For b = 0 To nBlocks - 1
                baseRow = 1 + blockIdx * BLOCK_ROWS
                mCtx = "订单ID=" & CStr(ordKey) & " | 部件类别=" & CStr(catKey) & _
                       " | 第 " & (b + 1) & "/" & nBlocks & " 块"
                If baseRow > 1 Then CopyBlockTemplate wsMtr, wsOut, baseRow

                sMatFallback = CategoryMaterial(wsOrd, ordRow, CStr(catKey), wsHeat, colHeatMat, colRows)
                FillOrderHeader wsOut, baseRow, wsOrd, ordRow, CStr(catKey), (b > 0)
                If colRows.Count > 0 Then
                    FillDataBlock wsOut, baseRow, wsHeat, colRows, b, wsMtr
                Else
                    ClearDataArea wsOut, baseRow
                End If
                ' 依据本块 A24 部件名称 + 第 12 行对应材质，从 MaterialStd 取标准值
                If Not FillStdRowByPart(wsOut, baseRow, wsStd, stdLastRow, CStr(catKey), _
                                        sMatFallback, CStr(ordKey), wsMtr, wsHeat) Then GoTo AbortExit
                blockIdx = blockIdx + 1
                totalBlocks = totalBlocks + 1
            Next b
        Next catKey

        mCtx = "订单ID=" & CStr(ordKey) & " | 打印设置与保存"
        SetupPrint wsOut, wsMtr, blockIdx * BLOCK_ROWS, blockIdx

        sPoNo = CellByHeader(wsOrd, ordRow, "P/O No.: ")
        If Len(sPoNo) = 0 Then sPoNo = "PO"
        outPath = outDir & Application.PathSeparator & _
                  SafeFileName(sPoNo) & "_" & SafeFileName(CStr(ordKey)) & ".xlsx"
        If Len(Dir(outPath)) > 0 Then Kill outPath
        wbOut.SaveAs Filename:=outPath, FileFormat:=xlOpenXMLWorkbook
        If wantMerge Then AppendToMerged wsAll, wsOut, blockIdx * BLOCK_ROWS, allRow
        wbOut.Close SaveChanges:=False
        Set wbOut = Nothing
        orderCount = orderCount + 1
    Next ordKey

    If wantMerge Then
        mCtx = "生成合并版 xlsx 与 PDF"
        mergeBlocks = (allRow - 1) \ BLOCK_ROWS
        SetupPrint wsAll, wsMtr, allRow - 1, mergeBlocks
        mergePages = wsAll.HPageBreaks.Count + 1
        mergeXlsx = outDir & Application.PathSeparator & MERGE_XLSX
        mergePdf = outDir & Application.PathSeparator & MERGE_PDF
        If Len(Dir(mergeXlsx)) > 0 Then Kill mergeXlsx
        If Len(Dir(mergePdf)) > 0 Then Kill mergePdf
        wbAll.SaveAs Filename:=mergeXlsx, FileFormat:=xlOpenXMLWorkbook
        wbAll.ExportAsFixedFormat Type:=xlTypePDF, Filename:=mergePdf, _
            Quality:=xlQualityStandard, IncludeDocProperties:=True, _
            IgnorePrintAreas:=False, OpenAfterPublish:=False
        wbAll.Close SaveChanges:=False
        Set wbAll = Nothing
    End If

    Application.ScreenUpdating = True
    sCheckMsg = "完成：共导出 " & orderCount & " 个订单文件，" & totalBlocks & " 份 MTR 报告块。" & _
           IIf(wantMerge, vbCrLf & "另已生成合并版 xlsx 与 PDF（按分页共 " & mergePages & " 页）。", vbNullString) & _
           vbCrLf & "目录：" & outDir
    If Len(mWarnList) > 0 Then sCheckMsg = sCheckMsg & vbCrLf & vbCrLf & "【需注意的跳过项】" & vbCrLf & WarnSummary
    MsgBox sCheckMsg, vbInformation, "内销材质报告"
    GoTo CleanExit

AbortExit:
    On Error Resume Next
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    If Not wbAll Is Nothing Then wbAll.Close SaveChanges:=False
    On Error GoTo 0
    MsgBox "已按选择中断运行。" & vbCrLf & _
           "已完成 " & orderCount & " 个订单文件，保留在：" & vbCrLf & outDir & _
           IIf(wantMerge, vbCrLf & "合并版 xlsx 与 PDF 未生成。", vbNullString), _
           vbInformation, "内销材质报告"
    GoTo CleanExit

CleanExit:
    Application.ScreenUpdating = oldScreen
    Application.EnableEvents = oldEvents
    Application.DisplayAlerts = oldAlerts
    Exit Sub

ErrHandler:
    errNum = Err.Number
    errDesc = Err.Description
    On Error Resume Next
    If Not wbOut Is Nothing Then wbOut.Close SaveChanges:=False
    If Not wbAll Is Nothing Then wbAll.Close SaveChanges:=False
    On Error GoTo 0
    MsgBox "生成失败（错误号 " & CStr(errNum) & "）：" & errDesc & vbCrLf & vbCrLf & _
           "发生位置：" & mCtx & vbCrLf & "已完成 " & orderCount & " 个订单文件。", _
           vbExclamation, "内销材质报告"
    Resume CleanExit
End Sub

' 定位某块（baseRow 为该块首行）内的单元格
Private Function BlockCell(ByVal wsOut As Worksheet, ByVal baseRow As Long, ByVal addr As String) As Range
    Set BlockCell = wsOut.Range(addr).Offset(baseRow - 1, 0)
End Function

' 复制一份 49 行报告块（含合并、格式与行高）
Private Sub CopyBlockTemplate(ByVal wsMtr As Worksheet, ByVal wsOut As Worksheet, ByVal baseRow As Long)
    Dim r As Long
    wsMtr.Range("A1:S49").Copy Destination:=wsOut.Cells(baseRow, 1)
    Application.CutCopyMode = False
    For r = 1 To BLOCK_ROWS
        wsOut.Rows(baseRow + r - 1).RowHeight = ROW_HEIGHT
    Next r
End Sub

' 将单个订单的全部报告块纵向追加到合并工作表（保留合并、边框、行高列宽）
Private Sub AppendToMerged(ByVal wsAll As Worksheet, ByVal wsSrc As Worksheet, _
                           ByVal nRows As Long, ByRef allRow As Long)
    If nRows <= 0 Then Exit Sub
    If allRow + nRows - 1 > wsAll.Rows.Count Then
        Err.Raise vbObjectError + 1020, , "合并工作表超出 Excel 最大行数，无法继续追加。"
    End If
    wsSrc.Range("A1:S" & CStr(nRows)).Copy Destination:=wsAll.Cells(allRow, 1)
    Application.CutCopyMode = False
    wsAll.Range(wsAll.Cells(allRow, 1), wsAll.Cells(allRow + nRows - 1, 19)).RowHeight = ROW_HEIGHT
    allRow = allRow + nRows
End Sub

Private Sub ClearDataArea(ByVal wsOut As Worksheet, ByVal baseRow As Long)
    wsOut.Range(wsOut.Cells(baseRow + DATA_TOP - 1, 1), _
                wsOut.Cells(baseRow + DATA_TOP + DATA_CAP - 2, 19)).ClearContents
End Sub

' 表头文本归一化：去除所有空白（含换行、制表符、不间断空格、全角空格）并忽略大小写
Private Function NormHeader(ByVal s As String) As String
    Dim t As String, ch As Variant
    t = s
    For Each ch In Array(" ", Chr$(9), Chr$(10), Chr$(13), ChrW$(160), ChrW$(12288))
        t = Replace$(t, CStr(ch), vbNullString)
    Next ch
    NormHeader = LCase$(t)
End Function

' 订单ID 归一化：去空白，纯数字去前导零，消除文本/数值差异
Private Function NormOrderKey(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Then Exit Function
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    s = Replace$(s, " ", vbNullString)
    s = Replace$(s, Chr$(160), vbNullString)
    If IsNumeric(s) Then
        If Len(s) <= 15 And InStr(s, "E") = 0 And InStr(s, "e") = 0 Then
            NormOrderKey = CStr(CDbl(s))
            Exit Function
        End If
    End If
    NormOrderKey = s
End Function

' 列号转字母（1 -> A）
Private Function ColLetter(ByVal col As Long) As String
    Dim n As Long, s As String
    n = col
    Do While n > 0
        s = Chr$(65 + ((n - 1) Mod 26)) & s
        n = (n - 1) \ 26
    Loop
    ColLetter = s
End Function

Private Function ColumnsDesc(ByVal cols As String) As String
    Dim arr As Variant, k As Long, s As String
    arr = Split(cols, ",")
    For k = LBound(arr) To UBound(arr)
        s = s & IIf(Len(s) > 0, "、", vbNullString) & ColLetter(CLng(arr(k))) & "列"
    Next k
    ColumnsDesc = s
End Function

' 查找指定行全部匹配列（逗号分隔），带缓存；找不到返回 vbNullString
Private Function FindColumns(ByVal ws As Worksheet, ByVal headerRow As Long, _
                             ByVal header As String) As String
    Dim key As String, c As Long, lastCol As Long, res As String
    key = ws.Name & "|" & CStr(headerRow) & "|" & NormHeader(header)
    If Not mHeaderCache Is Nothing Then
        If mHeaderCache.Exists(key) Then
            FindColumns = CStr(mHeaderCache(key))
            Exit Function
        End If
    End If
    lastCol = ws.Cells(headerRow, ws.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        If NormHeader(CStr(ws.Cells(headerRow, c).Value)) = NormHeader(header) Then
            res = res & IIf(Len(res) > 0, ",", vbNullString) & CStr(c)
        End If
    Next c
    If Not mHeaderCache Is Nothing Then mHeaderCache.Add key, res
    FindColumns = res
End Function

' 核心列查找：找不到按 required 决定抛错或返回 0；重复一律抛错并列出列址
Private Function FindColChecked(ByVal ws As Worksheet, ByVal headerRow As Long, _
                                ByVal header As String, ByVal required As Boolean) As Long
    Dim cols As String, arr As Variant
    cols = FindColumns(ws, headerRow, header)
    If Len(cols) = 0 Then
        If required Then
            Err.Raise vbObjectError + ERR_NO_HEADER, , _
                "工作表【" & ws.Name & "】第 " & headerRow & " 行未找到表头：" & header
        End If
        Exit Function
    End If
    arr = Split(cols, ",")
    If UBound(arr) > LBound(arr) Then
        Err.Raise vbObjectError + ERR_DUP_HEADER, , _
            "工作表【" & ws.Name & "】第 " & headerRow & " 行表头【" & header & _
            "】重复（" & ColumnsDesc(cols) & "），请先清除重复列。"
    End If
    FindColChecked = CLng(arr(0))
End Function

' 必需表头查找：缺失或重复均抛错
Private Function FindCol(ByVal ws As Worksheet, ByVal header As String) As Long
    FindCol = FindColChecked(ws, 1, header, True)
End Function

' 可选表头查找：找不到返回 0；重复抛错
Private Function FindColSafe(ByVal ws As Worksheet, ByVal header As String) As Long
    FindColSafe = FindColChecked(ws, 1, header, False)
End Function

' 按指定行查找表头：找不到返回 0；重复抛错
Private Function FindColInRow(ByVal ws As Worksheet, ByVal headerRow As Long, _
                              ByVal header As String) As Long
    FindColInRow = FindColChecked(ws, headerRow, header, False)
End Function

' 启动前一次性校验四张表的必需表头：分别汇总缺失与重复
Private Sub PreCheckHeaders(ByVal wsOrd As Worksheet, ByVal wsHeat As Worksheet, _
                            ByVal wsStd As Worksheet, ByVal wsMtr As Worksheet, _
                            ByRef sMiss As String, ByRef sDup As String)
    Dim ordHdr As Variant, heatHdr As Variant, stdHdr As Variant, mtrHdr As Variant
    Dim k As Long
    ordHdr = Array("订单ID", "P/O No.: ")
    heatHdr = Array("订单ID", "部件类别", "材质", "部件名称", "炉号", _
                    "C", "Si", "Mn", "P", "S", "Cr", "Ni", "Mo", "Cu", "V", _
                    "屈服强度", "抗拉强度", "伸长率", "收缩率", "硬度")
    stdHdr = Array("材料", "C", "Si", "Mn", "P", "S", "Cr", "Ni", "Mo", "Cu", "V", _
                   "屈服强度", "抗拉强度", "伸长率", "收缩率", "硬度", "热处理")
    mtrHdr = Array("部件名称", "炉号", "C", "Si", "Mn", "P", "S", "Cr", "Ni", _
                   "Mo", "Cu", "V", "屈服强度", "抗拉强度", "伸长率", "收缩率", "硬度")
    For k = LBound(ordHdr) To UBound(ordHdr)
        CheckOneHeader wsOrd, 1, CStr(ordHdr(k)), sMiss, sDup
    Next k
    For k = LBound(heatHdr) To UBound(heatHdr)
        CheckOneHeader wsHeat, 1, CStr(heatHdr(k)), sMiss, sDup
    Next k
    For k = LBound(stdHdr) To UBound(stdHdr)
        CheckOneHeader wsStd, 1, CStr(stdHdr(k)), sMiss, sDup
    Next k
    For k = LBound(mtrHdr) To UBound(mtrHdr)
        CheckOneHeader wsMtr, DATA_HDR_ROW, CStr(mtrHdr(k)), sMiss, sDup
    Next k
End Sub

Private Sub CheckOneHeader(ByVal ws As Worksheet, ByVal headerRow As Long, _
                           ByVal header As String, ByRef sMiss As String, ByRef sDup As String)
    Dim cols As String, arr As Variant
    cols = FindColumns(ws, headerRow, header)
    If Len(cols) = 0 Then
        sMiss = sMiss & "  - " & ws.Name & " 第" & headerRow & "行：" & header & vbCrLf
    Else
        arr = Split(cols, ",")
        If UBound(arr) > LBound(arr) Then
            sDup = sDup & "  - " & ws.Name & " 第" & headerRow & "行【" & header & _
                   "】：" & ColumnsDesc(cols) & vbCrLf
        End If
    End If
End Sub

' 预检输出文件是否被占用或只读
Private Function CheckOutputFiles(ByVal outDir As String, ByVal wsOrd As Worksheet, _
                                  ByVal dictOrders As Object, ByVal wantMerge As Boolean) As String
    Dim v As Variant, r As Long, sPo As String, p As String, ff As Integer, busy As String
    For Each v In dictOrders.Keys
        r = CLng(dictOrders(v))
        sPo = CellByHeader(wsOrd, r, "P/O No.: ")
        If Len(sPo) = 0 Then sPo = "PO"
        p = outDir & Application.PathSeparator & SafeFileName(sPo) & "_" & _
            SafeFileName(CStr(v)) & ".xlsx"
        If Len(Dir(p)) > 0 Then TestFileWritable p, busy
    Next v
    If wantMerge Then
        TestFileWritable outDir & Application.PathSeparator & MERGE_XLSX, busy
        TestFileWritable outDir & Application.PathSeparator & MERGE_PDF, busy
    End If
    CheckOutputFiles = busy
End Function

Private Sub TestFileWritable(ByVal p As String, ByRef busy As String)
    Dim ff As Integer
    If Len(Dir(p)) = 0 Then Exit Sub
    On Error Resume Next
    ff = FreeFile
    Open p For Binary Access Read Write As #ff
    If Err.Number <> 0 Then
        busy = busy & "  - " & p & vbCrLf
    Else
        Close #ff
    End If
    Err.Clear
    On Error GoTo 0
End Sub

Private Function LastRowInCol(ByVal ws As Worksheet, ByVal col As Long) As Long
    LastRowInCol = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Private Function CellKey(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    CellKey = Trim$(CStr(v))
End Function

Private Function SafeSheetName(ByVal s As String) As String
    Dim bad As Variant, ch As Variant
    bad = Array("\", "/", "?", "*", "[", "]", ":")
    For Each ch In bad
        s = Replace$(s, CStr(ch), "_")
    Next ch
    Do While Len(s) > 0 And Left$(s, 1) = "'"
        s = Mid$(s, 2)
    Loop
    Do While Len(s) > 0 And Right$(s, 1) = "'"
        s = Left$(s, Len(s) - 1)
    Loop
    SafeSheetName = Left$(s, 31)
End Function

Private Function UniqueSheetName(ByVal base As String, ByVal dictUsed As Object) As String
    Dim s As String, n As Long, candidate As String
    s = SafeSheetName(base)
    If Len(s) = 0 Then s = "MTR"
    candidate = s
    n = 2
    Do While dictUsed.Exists(LCase$(candidate))
        candidate = Left$(s, 31 - Len("_" & CStr(n))) & "_" & CStr(n)
        n = n + 1
    Loop
    dictUsed.Add LCase$(candidate), True
    UniqueSheetName = candidate
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, ch As Variant
    s = Trim$(s)
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In bad
        s = Replace$(s, CStr(ch), "_")
    Next ch
    Do While Len(s) > 0 And (Right$(s, 1) = "." Or Right$(s, 1) = " ")
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) > 100 Then s = Left$(s, 100)
    Select Case UCase$(s)
    Case "CON", "PRN", "AUX", "NUL", _
         "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", _
         "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        s = s & "_"
    End Select
    If Len(s) = 0 Then s = "MTR"
    SafeFileName = s
End Function

Private Function ListPreview(ByVal s As String, ByVal maxItems As Long) As String
    Dim arr As Variant, n As Long, k As Long, res As String
    If Len(s) = 0 Then Exit Function
    If Right$(s, 1) = "、" Then s = Left$(s, Len(s) - 1)
    arr = Split(s, "、")
    n = UBound(arr) - LBound(arr) + 1
    For k = 0 To MinLong(maxItems, n) - 1
        res = res & CStr(arr(LBound(arr) + k)) & "、"
    Next k
    If n > maxItems Then res = res & "等共 " & n & " 个"
    ListPreview = res
End Function

Private Sub AddWarn(ByVal s As String)
    If InStr(1, mWarnList, s, vbTextCompare) > 0 Then Exit Sub
    If Len(mWarnList) > 0 Then mWarnList = mWarnList & vbCrLf
    mWarnList = mWarnList & "  - " & s
End Sub

Private Function WarnSummary() As String
    If Len(mWarnList) <= 2000 Then
        WarnSummary = mWarnList
    Else
        WarnSummary = Left$(mWarnList, 2000) & vbCrLf & "  - ……（其余略）"
    End If
End Function

Private Function CategoryTitle(ByVal sCat As String) As String
    Select Case LCase$(Trim$(sCat))
    Case "bc": CategoryTitle = "阀体、阀盖"
    Case "stem": CategoryTitle = "阀杆"
    Case "ball": CategoryTitle = "钢球"
    Case Else: CategoryTitle = Trim$(sCat)
    End Select
End Function

' 按部件类别取对应的订单材质（仅作为第12行材质为空时的兜底）
Private Function CategoryMaterial(ByVal wsOrd As Worksheet, ByVal ordRow As Long, _
                                  ByVal sCat As String, ByVal wsHeat As Worksheet, _
                                  ByVal colHeatMat As Long, ByVal colRows As Collection) As String
    Dim s As String
    Select Case LCase$(Trim$(sCat))
    Case "bc"
        s = CellByHeader(wsOrd, ordRow, "Body")
        If Len(s) = 0 Then s = CellByHeader(wsOrd, ordRow, "Material:")
    Case "stem"
        s = CellByHeader(wsOrd, ordRow, "Stem")
    Case "ball"
        s = CellByHeader(wsOrd, ordRow, "Ball")
    End Select
    If Len(s) = 0 And colRows.Count > 0 Then
        s = Trim$(CStr(wsHeat.Cells(CLng(colRows(1)), colHeatMat).Value))
    End If
    CategoryMaterial = s
End Function

' 填充本块订单表头（订单信息 -> MTR 对应单元格）
Private Sub FillOrderHeader(ByVal wsOut As Worksheet, ByVal baseRow As Long, _
                            ByVal wsOrd As Worksheet, ByVal ordRow As Long, _
                            ByVal sCat As String, ByVal isCont As Boolean)
    Dim sTitle As String

    FillByHeader BlockCell(wsOut, baseRow, "C6"), wsOrd, ordRow, "Customer"
    FillByHeader BlockCell(wsOut, baseRow, "Q6"), wsOrd, ordRow, "Certificate No.: "
    FillByHeader BlockCell(wsOut, baseRow, "C7"), wsOrd, ordRow, "P/O No.: "
    FillByHeader BlockCell(wsOut, baseRow, "Q7"), wsOrd, ordRow, "Date of Delivery: "
    FillByHeader BlockCell(wsOut, baseRow, "C8"), wsOrd, ordRow, "Product Name: "
    FillByHeader BlockCell(wsOut, baseRow, "C9"), wsOrd, ordRow, "Quantity: "
    FillByHeader BlockCell(wsOut, baseRow, "Q9"), wsOrd, ordRow, "Material: "
    FillByHeader BlockCell(wsOut, baseRow, "C12"), wsOrd, ordRow, "Body"
    FillByHeader BlockCell(wsOut, baseRow, "E12"), wsOrd, ordRow, "Cap"
    FillByHeader BlockCell(wsOut, baseRow, "G12"), wsOrd, ordRow, "Ball"
    FillByHeader BlockCell(wsOut, baseRow, "I12"), wsOrd, ordRow, "Stem"
    FillByHeader BlockCell(wsOut, baseRow, "K12"), wsOrd, ordRow, "Seat"
    FillByHeader BlockCell(wsOut, baseRow, "M12"), wsOrd, ordRow, "Seal"
    FillByHeader BlockCell(wsOut, baseRow, "G14"), wsOrd, ordRow, "shell"
    FillByHeader BlockCell(wsOut, baseRow, "G15"), wsOrd, ordRow, "closure"
    FillByHeader BlockCell(wsOut, baseRow, "Q14"), wsOrd, ordRow, "Special Requirements_1"
    FillByHeader BlockCell(wsOut, baseRow, "Q15"), wsOrd, ordRow, "Special Requirements_2"
    FillByHeader BlockCell(wsOut, baseRow, "Q16"), wsOrd, ordRow, "Special Requirements_3"

    sTitle = CategoryTitle(sCat)
    BlockCell(wsOut, baseRow, "A17").Value = sTitle & "热处理 :"
    ' 按已确认口径：续块不追加（续）标识
    BlockCell(wsOut, baseRow, "A18").Value = sTitle & "化学成份和机械性能"
End Sub

Private Sub FillByHeader(ByVal dst As Range, ByVal wsSrc As Worksheet, _
                         ByVal srcRow As Long, ByVal header As String)
    Dim c As Long, v As Variant
    c = FindColSafe(wsSrc, header)
    If c = 0 Then
        AddWarn wsSrc.Name & "缺少表头【" & header & "】，MTR " & dst.Address(False, False) & " 留空"
        Exit Sub
    End If
    On Error Resume Next
    v = wsSrc.Cells(srcRow, c).Value
    If Err.Number <> 0 Then Err.Clear: Exit Sub
    dst.Value = v
    If IsDate(v) Then dst.NumberFormat = wsSrc.Cells(srcRow, c).NumberFormat
    On Error GoTo 0
End Sub

Private Function CellByHeader(ByVal wsSrc As Worksheet, ByVal srcRow As Long, _
                              ByVal header As String) As String
    Dim c As Long
    c = FindColSafe(wsSrc, header)
    If c = 0 Then
        AddWarn wsSrc.Name & "缺少表头【" & header & "】"
        Exit Function
    End If
    On Error Resume Next
    CellByHeader = Trim$(CStr(wsSrc.Cells(srcRow, c).Value))
    On Error GoTo 0
End Function

' 依据本块 A24 部件名称，定位第 12 行对应的材质列
Private Function PartMaterialCol(ByVal sPart As String) As Long
    Dim s As String
    s = LCase$(Trim$(sPart))
    If InStr(1, s, "body") > 0 Then
        PartMaterialCol = 3
    ElseIf InStr(1, s, "cap") > 0 Then
        PartMaterialCol = 5
    ElseIf InStr(1, s, "ball") > 0 Then
        PartMaterialCol = 7
    ElseIf InStr(1, s, "stem") > 0 Then
        PartMaterialCol = 9
    ElseIf InStr(1, s, "seat") > 0 Then
        PartMaterialCol = 11
    ElseIf InStr(1, s, "seal") > 0 Then
        PartMaterialCol = 13
    End If
End Function

Private Function CategoryMaterialCol(ByVal sCat As String) As Long
    Select Case LCase$(Trim$(sCat))
    Case "bc": CategoryMaterialCol = 3
    Case "ball": CategoryMaterialCol = 7
    Case "stem": CategoryMaterialCol = 9
    End Select
End Function

Private Function FindStdRow(ByVal wsStd As Worksheet, ByVal lastRow As Long, _
                            ByVal sMat As String) As Long
    Dim r As Long
    If Len(Trim$(sMat)) = 0 Then Exit Function
    For r = 2 To lastRow
        If Trim$(CStr(wsStd.Cells(r, 1).Value)) = Trim$(sMat) Then
            FindStdRow = r
            Exit Function
        End If
    Next r
End Function

' 依据本块 A24 部件名称 + 第 12 行对应材质，从 MaterialStd 取标准值
' 返回 True=继续运行；False=用户选择中断运行
Private Function FillStdRowByPart(ByVal wsOut As Worksheet, ByVal baseRow As Long, _
                                  ByVal wsStd As Worksheet, ByVal stdLastRow As Long, _
                                  ByVal sCat As String, ByVal sFallbackMat As String, _
                                  ByVal sOrdId As String, ByVal wsMtr As Worksheet, _
                                  ByVal wsHeat As Worksheet) As Boolean
    Dim sPart As String, sMat As String, sMsg As String, sSrcAddr As String
    Dim colMat As Long, stdRow As Long
    Dim ans As VbMsgBoxResult

    FillStdRowByPart = True

    sPart = Trim$(CStr(wsOut.Cells(baseRow + DATA_TOP - 1, 1).Value))
    colMat = PartMaterialCol(sPart)
    If colMat = 0 Then colMat = CategoryMaterialCol(sCat)
    sSrcAddr = IIf(colMat > 0, ColLetter(colMat) & "12", "（未定位）")
    If colMat > 0 Then sMat = Trim$(CStr(wsOut.Cells(baseRow + 11, colMat).Value))
    If Len(sMat) = 0 Then sMat = sFallbackMat

    stdRow = FindStdRow(wsStd, stdLastRow, sMat)
    If stdRow > 0 Then
        FillStdRow wsOut, wsStd, stdRow, baseRow, wsMtr, wsHeat
        Exit Function
    End If

    If mSkipAllStdMissing Then Exit Function

    sMsg = "未在 MaterialStd 中找到材料标准值，无法填充本块标准值行。" & vbCrLf & vbCrLf & _
           "订单ID：" & sOrdId & vbCrLf & _
           "部件类别：" & sCat & vbCrLf & _
           "A24 部件名称：" & sPart & vbCrLf & _
           "材质来源：第12行 " & sSrcAddr & _
           IIf(Len(sMat) > 0, " = " & sMat, "（空，已尝试兜底材质仍为空）") & vbCrLf & vbCrLf & _
           "【是(Y)】跳过本块，继续运行" & vbCrLf & _
           "【否(N)】立即中断运行（当前订单文件不保存）" & vbCrLf & _
           "【取消】跳过本块，且本次运行后续不再提示"
    ans = MsgBox(sMsg, vbYesNoCancel + vbExclamation + vbDefaultButton2, "材料标准值未找到")
    Select Case ans
    Case vbNo
        FillStdRowByPart = False
    Case vbCancel
        mSkipAllStdMissing = True
    End Select
End Function

' 收集 MTR 第20行与炉号信息第1行共有的化学/机械字段（含新增元素自动适配）
Private Function BuildFieldHeaders(ByVal wsMtr As Worksheet, ByVal wsHeat As Worksheet) As Variant
    Dim base As Variant, res() As String, n As Long, k As Long
    Dim c As Long, h As String, lastCol As Long, dup As Boolean
    base = Array("C", "Si", "Mn", "P", "S", "Cr", "Ni", "Mo", "Cu", "V", _
                 "屈服强度", "抗拉强度", "伸长率", "收缩率", "硬度")
    ReDim res(0 To UBound(base))
    For k = LBound(base) To UBound(base)
        res(k) = CStr(base(k))
    Next k
    n = UBound(res) + 1
    lastCol = wsHeat.Cells(1, wsHeat.Columns.Count).End(xlToLeft).Column
    For c = 1 To lastCol
        h = Trim$(CStr(wsHeat.Cells(1, c).Value))
        If Len(h) > 0 And h <> "订单ID" And h <> "部件类别" And h <> "材质" And _
           h <> "部件名称" And h <> "炉号" Then
            dup = False
            For k = 0 To n - 1
                If NormHeader(res(k)) = NormHeader(h) Then dup = True: Exit For
            Next k
            If Not dup Then
                If FindColInRow(wsMtr, DATA_HDR_ROW, h) > 0 Then
                    ReDim Preserve res(0 To n)
                    res(n) = h
                    n = n + 1
                End If
            End If
        End If
    Next c
    BuildFieldHeaders = res
End Function

' 将 MaterialStd 中一行标准值按 MTR 列序写入本块标准值行与热处理
' 目标列按 MTR 第20行表头动态定位；跳过字段汇总提示
Private Sub FillStdRow(ByVal wsOut As Worksheet, ByVal wsStd As Worksheet, _
                       ByVal stdRow As Long, ByVal baseRow As Long, _
                       ByVal wsMtr As Worksheet, ByVal wsHeat As Worksheet)
    Dim headers As Variant, k As Long
    Dim tgtCol As Long, srcCol As Long, h As String

    headers = BuildFieldHeaders(wsMtr, wsHeat)
    For k = LBound(headers) To UBound(headers)
        h = CStr(headers(k))
        tgtCol = FindColInRow(wsMtr, DATA_HDR_ROW, h)
        srcCol = FindColSafe(wsStd, h)
        If tgtCol > 0 And srcCol > 0 Then
            wsOut.Cells(baseRow + 21, tgtCol).Value = wsStd.Cells(stdRow, srcCol).Value
        Else
            If tgtCol = 0 Then
                AddWarn "标准值行跳过【" & h & "】：MTR 第20行无该表头"
            Else
                AddWarn "标准值行跳过【" & h & "】：MaterialStd 无该表头"
            End If
        End If
    Next k
    ' 热处理：MTR 第20行有“热处理”表头时按列写入第22行；否则回退原 H17
    tgtCol = FindColInRow(wsMtr, DATA_HDR_ROW, "热处理")
    srcCol = FindColSafe(wsStd, "热处理")
    If srcCol = 0 Then
        AddWarn "标准值行跳过【热处理】：MaterialStd 无该表头"
    ElseIf tgtCol > 0 Then
        wsOut.Cells(baseRow + 21, tgtCol).Value = wsStd.Cells(stdRow, srcCol).Value
    Else
        BlockCell(wsOut, baseRow, "H17").Value = wsStd.Cells(stdRow, srcCol).Value
    End If
End Sub

' 将同一部件类别的一组炉号记录按每块最多20行写入本块 A24:S43
' 目标列按 MTR 第20行表头动态定位，源表新增元素自动适配
Private Sub FillDataBlock(ByVal wsOut As Worksheet, ByVal baseRow As Long, _
                          ByVal wsHeat As Worksheet, ByVal colRows As Collection, _
                          ByVal blockIdx As Long, ByVal wsMtr As Worksheet)
    Dim fields As Variant, headers() As String, k As Long
    Dim tgtCols() As Long, srcCols() As Long
    Dim i As Long, srcRow As Long, dstRow As Long
    Dim startIdx As Long, endIdx As Long, h As String

    ClearDataArea wsOut, baseRow

    fields = BuildFieldHeaders(wsMtr, wsHeat)
    ReDim headers(0 To 2 + UBound(fields))
    headers(0) = "部件名称"
    headers(1) = "炉号"
    For k = LBound(fields) To UBound(fields)
        headers(2 + k) = CStr(fields(k))
    Next k

    ReDim tgtCols(LBound(headers) To UBound(headers))
    ReDim srcCols(LBound(headers) To UBound(headers))
    For k = LBound(headers) To UBound(headers)
        h = headers(k)
        tgtCols(k) = FindColInRow(wsMtr, DATA_HDR_ROW, h)
        srcCols(k) = FindCol(wsHeat, h)
        If tgtCols(k) = 0 Then Err.Raise vbObjectError + 1030, , _
            "MTR 第 " & DATA_HDR_ROW & " 行未找到表头：" & h
    Next k

    startIdx = blockIdx * DATA_CAP + 1
    endIdx = startIdx + DATA_CAP - 1
    If endIdx > colRows.Count Then endIdx = colRows.Count

    For i = startIdx To endIdx
        srcRow = CLng(colRows(i))
        dstRow = baseRow + DATA_TOP - 1 + (i - startIdx)
        For k = LBound(headers) To UBound(headers)
            wsOut.Cells(dstRow, tgtCols(k)).Value = wsHeat.Cells(srcRow, srcCols(k)).Value
        Next k
    Next i
End Sub

' 按指定排版输出：行高 17.6、A 列 7 / B:S 4.22、页边距与 MTR 一致，每个 49 行块恰好落在一页内
Private Sub SetupPrint(ByVal wsOut As Worksheet, ByVal wsMtr As Worksheet, _
                       ByVal totalRows As Long, ByVal blockCount As Long)
    Dim k As Long, c As Long
    Dim pSrc As PageSetup, pDst As PageSetup
    Dim blockH As Double, blockW As Double, printableH As Double, printableW As Double
    Dim pageH As Double, pageW As Double
    Dim zoomPct As Long
    Dim isA4 As Boolean

    Set pSrc = wsMtr.PageSetup
    Set pDst = wsOut.PageSetup

    wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(totalRows, 19)).RowHeight = ROW_HEIGHT
    For c = 1 To 19
        wsOut.Columns(c).ColumnWidth = COL_WIDTH
    Next c
    wsOut.Columns(1).ColumnWidth = COL_WIDTH_A

    isA4 = (pSrc.PaperSize = xlPaperA4)

    With pDst
        .PrintArea = "$A$1:$S$" & CStr(totalRows)
        .PrintTitleRows = vbNullString
        .PrintTitleColumns = vbNullString
        .Orientation = pSrc.Orientation
        .PaperSize = pSrc.PaperSize
        .LeftMargin = Application.CentimetersToPoints(0.4)
        .RightMargin = Application.CentimetersToPoints(0.4)
        .TopMargin = Application.CentimetersToPoints(1#)
        .BottomMargin = Application.CentimetersToPoints(1#)
        .HeaderMargin = Application.CentimetersToPoints(0.8)
        .FooterMargin = Application.CentimetersToPoints(0.3)
        .CenterHorizontally = True
        .CenterVertically = False
        .Order = pSrc.Order
        .LeftHeader = pSrc.LeftHeader
        .CenterHeader = pSrc.CenterHeader
        .RightHeader = pSrc.RightHeader
        .LeftFooter = pSrc.LeftFooter
        .CenterFooter = pSrc.CenterFooter
        .RightFooter = pSrc.RightFooter
    End With

    blockH = ROW_HEIGHT * BLOCK_ROWS
    blockW = wsOut.Range(wsOut.Cells(1, 1), wsOut.Cells(1, 19)).Width

    If isA4 Then
        If pDst.Orientation = xlLandscape Then
            pageH = 21#: pageW = 29.7
        Else
            pageH = 29.7: pageW = 21#
        End If
        printableH = Application.CentimetersToPoints(pageH) - pDst.TopMargin - pDst.BottomMargin
        printableW = Application.CentimetersToPoints(pageW) - pDst.LeftMargin - pDst.RightMargin
    Else
        If pDst.Orientation = xlLandscape Then
            pageH = 8.5: pageW = 11#
        Else
            pageH = 11#: pageW = 8.5
        End If
        printableH = Application.InchesToPoints(pageH) - pDst.TopMargin - pDst.BottomMargin
        printableW = Application.InchesToPoints(pageW) - pDst.LeftMargin - pDst.RightMargin
    End If

    zoomPct = 100
    If blockH > 0 Then zoomPct = MinLong(zoomPct, Int(printableH / blockH * 100))
    If blockW > 0 Then zoomPct = MinLong(zoomPct, Int(printableW / blockW * 100))
    If zoomPct < 10 Then zoomPct = 10
    pDst.Zoom = zoomPct

    wsOut.ResetAllPageBreaks
    For k = 1 To blockCount - 1
        wsOut.HPageBreaks.Add Before:=wsOut.Cells(1 + k * BLOCK_ROWS, 1)
    Next k
End Sub

Private Function MinLong(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinLong = a Else MinLong = b
End Function
