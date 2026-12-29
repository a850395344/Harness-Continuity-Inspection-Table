Attribute VB_Name = "Module1"
' Harness Continuity Inspection Table - VBA Macro Module (V4.7)
' Secondary-Development Project based on V3.0 single-config continuity baseline
' Copyright (C) 2026 a850395344 / yangchenzhao1
' Licensed under the GNU General Public License v3.0 (GPL-3.0)
' See LICENSE file in the project root for full license text.
Option Explicit

' ==============================================================================
' 导通表批量排序重写工具 V4.7（二开项目 · 通用多模板 + 多配置一键生成 + 中文打印 + WPS兼容 + 在线更新）
' 项目性质：二开项目（基于原 V3.0 现场单配置导通表宏进行架构重构与多配置扩展，GNU GPL-3.0 开源）
' 功能：
'   1. 兼容 Microsoft Excel 与 WPS 表格（32/64位）：
'      - 采用 Windows 原生 Unicode 文件选择框 (GetOpenFileNameW)，彻底修复 WPS 下
'        点击 FileDialog【浏览】窗口直接消失的问题，失败时自动降级 GetOpenFilename
'   2. 通用多模板自适应识别与表名智能纠偏：
'      - 支持单行表头、双行合并表头（自动定位叶子行，修复父表头误判）
'      - 智能提取配置表头名称（保留单元格原始显示格式，自动处理通用子行与上行配对）
'      - 自动清洗换行符/首尾单引号/非法字符，过滤数量/状态/屏蔽等非配置属性列
'      - 兼容自定义【模板列映射】兜底（L4:L15，含可选【配置表头行号】）
'   3. 支持多配置一次批量生成（同工作簿分Sheet / 独立导出多个xlsx / 两者兼顾）
'   4. 支持内置【颜色表】自动把单色/双色线色转为中文，内置【更新日志】追溯版本
'   5. 纯内存数组 + 标准并查集（Union-Find）+ 快速排序，无行数上限
' ==============================================================================

#If VBA7 Then
    Private Type OPENFILENAMEW
        lStructSize       As Long
        hwndOwner         As LongPtr
        hInstance         As LongPtr
        lpstrFilter       As LongPtr
        lpstrCustomFilter As LongPtr
        nMaxCustFilter    As Long
        nFilterIndex      As Long
        lpstrFile         As LongPtr
        nMaxFile          As Long
        lpstrFileTitle    As LongPtr
        nMaxFileTitle     As Long
        lpstrInitialDir   As LongPtr
        lpstrTitle        As LongPtr
        Flags             As Long
        nFileOffset       As Integer
        nFileExtension    As Integer
        lpstrDefExt       As LongPtr
        lCustData         As LongPtr
        lpfnHook          As LongPtr
        lpTemplateName    As LongPtr
        pvReserved        As LongPtr
        dwReserved        As Long
        FlagsEx           As Long
    End Type
    Private Declare PtrSafe Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef pOpenfilename As OPENFILENAMEW) As Long
    Private Declare PtrSafe Function CommDlgExtendedError Lib "comdlg32.dll" () As Long
    Private Declare PtrSafe Function GetActiveWindow Lib "user32.dll" () As LongPtr
#Else
    Private Type OPENFILENAMEW
        lStructSize       As Long
        hwndOwner         As Long
        hInstance         As Long
        lpstrFilter       As Long
        lpstrCustomFilter As Long
        nMaxCustFilter    As Long
        nFilterIndex      As Long
        lpstrFile         As Long
        nMaxFile          As Long
        lpstrFileTitle    As Long
        nMaxFileTitle     As Long
        lpstrInitialDir   As Long
        lpstrTitle        As Long
        Flags             As Long
        nFileOffset       As Integer
        nFileExtension    As Integer
        lpstrDefExt       As Long
        lCustData         As Long
        lpfnHook          As Long
        lpTemplateName    As Long
        pvReserved        As Long
        dwReserved        As Long
        FlagsEx           As Long
    End Type
    Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (ByRef pOpenfilename As OPENFILENAMEW) As Long
    Private Declare Function CommDlgExtendedError Lib "comdlg32.dll" () As Long
    Private Declare Function GetActiveWindow Lib "user32.dll" () As Long
#End If

Private Type WireRec
    Circuit As String
    Color As String
    Gage As Variant
    Pos1 As String
    Cav1 As String
    Pos2 As String
    Cav2 As String
    IsSonic As Boolean
    IsChained As Boolean
    SortK1 As Long       ' 0=普通回路, 1=焊点回路
    SortK2 As String     ' 普通: Pos2(大端); 焊点: 组排序键(连超编号或单焊点名)
    SortK3 As String     ' 普通: Pos1(小端); 焊点: 占位
    SortK4 As String     ' Cav1
    SortK5 As String     ' 稳定次级键(Pos1/Circuit)
    GroupKey As String   ' 焊点填色分组标识
    OrigIdx As Long
End Type

Private Type TemplateMap
    HeaderRow As Long
    CfgHeaderRow As Long
    ColCir As Long
    ColColor As Long
    ColGage As Long
    ColPos1 As Long
    ColCav1 As Long
    ColPos2 As Long
    ColCav2 As Long
    ColWp1 As Long
    ColWp2 As Long
    ColCfgText As Long
    ColDrawNo As Long
    CfgStartCol As Long
    CfgEndCol As Long
    ForceSingle As Boolean
    MatchScore As Long
End Type

Private Const SH_DASH As String = "操作台"
Private Const SH_INPUT As String = "input"
Private Const SH_SEAL As String = "seal"
Private Const SH_COLOR As String = "颜色表"
Private Const SH_LOG As String = "更新日志"

' ------------------------------------------------------------------------------
' 按钮入口（无参数，确保按钮与 Alt+F8 宏列表直接可见可调用）
' ------------------------------------------------------------------------------
Public Sub 一键导入原始回路表并生成()
    ImportAndGenerateAll
End Sub

Public Sub 按input表一键批量生成()
    BatchGenerateFromInput True
End Sub

Public Sub 清空已生成的结果Sheet()
    ClearGeneratedSheets True
End Sub

' ------------------------------------------------------------------------------
' 入口 1：一键导入原始回路表并批量生成
' ------------------------------------------------------------------------------
Public Sub ImportAndGenerateAll()
    Dim filePath As String
    filePath = PickSourceFile()
    If Trim$(filePath) = "" Then Exit Sub
    
    ImportFromFileAndGenerate filePath, True
End Sub

' 原生 Windows Unicode 文件选择框（绕开 WPS 的 FileDialog 云盘壳导致点“浏览”窗口消失的 Bug）
Private Function PickSourceFile() As String
    Dim filePath As String
    Dim useFallback As Boolean
    useFallback = False
    
    On Error GoTo FallbackDialog
    Dim ofn As OPENFILENAMEW
    Dim strFilter As String
    Dim strFile As String
    Dim strTitle As String
    Dim strInitDir As String
    
    strFilter = "Excel / CSV 文件 (*.xls;*.xlsx;*.xlsm;*.xlsb;*.csv)" & vbNullChar & _
                "*.xls;*.xlsx;*.xlsm;*.xlsb;*.csv" & vbNullChar & _
                "所有文件 (*.*)" & vbNullChar & _
                "*.*" & vbNullChar & vbNullChar
    strFile = String$(2048, vbNullChar)
    strTitle = "请选择原始回路表（.xls / .xlsx / .xlsm / .xlsb / .csv）" & vbNullChar
    
    ofn.lStructSize = LenB(ofn)
    On Error Resume Next
    ofn.hwndOwner = Application.hWnd
    If ofn.hwndOwner = 0 Then ofn.hwndOwner = GetActiveWindow()
    On Error GoTo FallbackDialog
    
    ofn.lpstrFilter = StrPtr(strFilter)
    ofn.nFilterIndex = 1
    ofn.lpstrFile = StrPtr(strFile)
    ofn.nMaxFile = Len(strFile)
    ofn.lpstrTitle = StrPtr(strTitle)
    If Trim$(ThisWorkbook.Path) <> "" And Left$(LCase$(Trim$(ThisWorkbook.Path)), 4) <> "http" Then
        strInitDir = ThisWorkbook.Path & vbNullChar
        ofn.lpstrInitialDir = StrPtr(strInitDir)
    End If
    ' OFN_EXPLORER(&H80000) Or OFN_FILEMUSTEXIST(&H1000) Or OFN_PATHMUSTEXIST(&H800) Or OFN_NOCHANGEDIR(&H8) Or OFN_HIDEREADONLY(&H4)
    ofn.Flags = &H8180C
    
    Dim ret As Long
    ret = GetOpenFileNameW(ofn)
    If ret <> 0 Then
        Dim nulPos As Long
        nulPos = InStr(1, strFile, vbNullChar)
        If nulPos > 1 Then
            filePath = Left$(strFile, nulPos - 1)
        Else
            filePath = Trim$(strFile)
        End If
        PickSourceFile = filePath
        Exit Function
    Else
        ' CommDlgExtendedError = 0 表示用户主动点击了取消；非 0 表示 API 调用异常，自动降级
        If CommDlgExtendedError() = 0 Then
            PickSourceFile = ""
            Exit Function
        Else
            useFallback = True
        End If
    End If
    
FallbackDialog:
    If (Err.Number <> 0) Or useFallback Then
        Err.Clear
        On Error Resume Next
        Dim picked As Variant
        Dim ff As String
        ff = "Excel / CSV 文件 (*.xls;*.xlsx;*.xlsm;*.xlsb;*.csv),*.xls;*.xlsx;*.xlsm;*.xlsb;*.csv,所有文件 (*.*),*.*"
        picked = Application.GetOpenFilename(FileFilter:=ff, Title:="请选择原始回路表（.xls / .xlsx / .xlsm / .xlsb / .csv）", MultiSelect:=False)
        On Error GoTo 0
        If VarType(picked) <> vbBoolean Then
            PickSourceFile = Trim$(CStr(picked))
        Else
            PickSourceFile = ""
        End If
    End If
End Function

' 供自动化调用或按钮调用的通用导入+生成过程
Public Sub ImportFromFileAndGenerate(ByVal filePath As String, Optional ByVal interactive As Boolean = True, Optional ByVal sheetIndexOverride As Long = 0)
    Dim wbSrc As Workbook
    Dim wsSrc As Worksheet
    Dim wsDash As Worksheet
    Dim wsIn As Worksheet
    Dim wsSeal As Worksheet
    Dim wasAlreadyOpen As Boolean
    Dim prevScreen As Boolean, prevCalc As XlCalculation, prevEvents As Boolean, prevAlerts As Boolean
    
    On Error GoTo ErrHandler
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    Set wsDash = ThisWorkbook.Worksheets(SH_DASH)
    Set wsIn = ThisWorkbook.Worksheets(SH_INPUT)
    Set wsSeal = ThisWorkbook.Worksheets(SH_SEAL)
    
    ' 读取操作台上的自定义模板列映射（若全部留空则全自动识别）
    Dim userMap As TemplateMap
    Dim hasUserMap As Boolean
    userMap = ReadUserTemplateMap(wsDash, hasUserMap)
    
    ' 检查源文件是否已在 Excel 中打开（若原本已打开，导入结束后不要关掉用户的窗口）
    wasAlreadyOpen = False
    Dim wbIter As Workbook
    For Each wbIter In Application.Workbooks
        If StrComp(wbIter.FullName, filePath, vbTextCompare) = 0 Then
            Set wbSrc = wbIter
            wasAlreadyOpen = True
            Exit For
        End If
    Next wbIter
    If wbSrc Is Nothing Then
        Set wbSrc = Workbooks.Open(Filename:=filePath, UpdateLinks:=0, ReadOnly:=True)
    End If
    
    ' 扫描源工作簿各 Sheet
    Dim candIdx() As Long
    Dim candMap() As TemplateMap
    Dim candCount As Long
    Dim shIdx As Long
    Dim curMap As TemplateMap
    candCount = 0
    
    For shIdx = 1 To wbSrc.Worksheets.Count
        curMap = ResolveSheetTemplateMap(wbSrc.Worksheets(shIdx), userMap, hasUserMap)
        If curMap.HeaderRow > 0 And curMap.ColCir > 0 And curMap.ColPos1 > 0 And curMap.ColPos2 > 0 Then
            candCount = candCount + 1
            ReDim Preserve candIdx(1 To candCount)
            ReDim Preserve candMap(1 To candCount)
            candIdx(candCount) = shIdx
            candMap(candCount) = curMap
        End If
    Next shIdx
    
    If candCount = 0 Then
        Dim previewInfo As String
        previewInfo = BuildHeaderDiagnostic(wbSrc.Worksheets(1))
        If Not wasAlreadyOpen Then wbSrc.Close SaveChanges:=False
        RestoreApp prevScreen, prevCalc, prevEvents, prevAlerts
        If interactive Then
            MsgBox "未能自动识别该模板的表头列（需要至少识别出：回路号、左标号、右标号）。" & vbCrLf & vbCrLf & _
                   "【源表第 1 页前几行预览】" & vbCrLf & previewInfo & vbCrLf & _
                   "解决方法：请在【操作台】右侧【自定义模板列映射】区（L4:L15）填入对应列字母" & _
                   "（例如 回路号=C、左标号=J、右标号=N、配置列=T:AE），再点一次导入即可兼容任意模板！", _
                   vbExclamation, "需要配置模板列映射"
        End If
        Exit Sub
    End If
    
    Dim chosenPos As Long
    chosenPos = 1
    If sheetIndexOverride > 0 Then
        Dim k As Long
        For k = 1 To candCount
            If candIdx(k) = sheetIndexOverride Then
                chosenPos = k
                Exit For
            End If
        Next k
    ElseIf candCount > 1 And interactive Then
        Dim promptMsg As String
        promptMsg = "检测到多个包含回路表结构的工作表，请输入要导入的序号：" & vbCrLf
        For k = 1 To candCount
            promptMsg = promptMsg & k & ". " & wbSrc.Worksheets(candIdx(k)).Name & _
                        "（表头第 " & candMap(k).HeaderRow & " 行）" & vbCrLf
        Next k
        Application.ScreenUpdating = True
        Dim ans As String
        ans = InputBox(promptMsg, "选择源工作表", "1")
        Application.ScreenUpdating = False
        If Trim$(ans) = "" Then
            If Not wasAlreadyOpen Then wbSrc.Close SaveChanges:=False
            GoTo CleanupOnly
        End If
        If IsNumeric(ans) Then
            chosenPos = CLng(ans)
            If chosenPos < 1 Or chosenPos > candCount Then chosenPos = 1
        End If
    End If
    
    Set wsSrc = wbSrc.Worksheets(candIdx(chosenPos))
    curMap = candMap(chosenPos)
    
    ' 计算真实数据边界（兼顾筛选隐藏行与 UsedRange）
    Dim hdrRow As Long, lastRow As Long, lastCol As Long
    hdrRow = curMap.HeaderRow
    lastRow = GetTrueLastRow(wsSrc, curMap.ColCir, curMap.ColPos1, curMap.ColPos2)
    lastCol = GetTrueLastCol(wsSrc, hdrRow, curMap)
    
    If lastRow <= hdrRow Then
        If Not wasAlreadyOpen Then wbSrc.Close SaveChanges:=False
        GoTo CleanupNoData
    End If
    
    ' 一次性读入源数据数组
    Dim srcArr As Variant
    srcArr = wsSrc.Range(wsSrc.Cells(hdrRow, 1), wsSrc.Cells(lastRow, lastCol)).Value2
    
    Dim rowCount As Long
    rowCount = UBound(srcArr, 1)
    
    ' 统计有效回路行
    Dim validRows() As Long
    Dim validCnt As Long
    Dim r As Long
    ReDim validRows(1 To rowCount)
    validCnt = 0
    For r = 2 To rowCount
        If Trim$(SafeVal(srcArr(r, curMap.ColCir))) <> "" Or _
           (Trim$(SafeVal(srcArr(r, curMap.ColPos1))) <> "" And Trim$(SafeVal(srcArr(r, curMap.ColPos2))) <> "") Then
            validCnt = validCnt + 1
            validRows(validCnt) = r
        End If
    Next r
    
    If validCnt = 0 Then
        If Not wasAlreadyOpen Then wbSrc.Close SaveChanges:=False
        GoTo CleanupNoData
    End If
    
    ' 识别有效配置列（V4.2：使用单元格显示文本 .Text，修复双行父/子表头及通用子标题误判）
    Dim cfgCols() As Long
    Dim cfgNames() As String
    Dim cfgCnt As Long
    cfgCnt = 0
    
    If Not curMap.ForceSingle Then
        Dim cStart As Long, cEnd As Long, c As Long
        If curMap.CfgStartCol > 0 Then
            cStart = curMap.CfgStartCol
        ElseIf curMap.ColCfgText > 0 Then
            cStart = curMap.ColCfgText + 1
        Else
            cStart = MaxColOf(curMap) + 1
        End If
        
        If curMap.CfgEndCol > 0 And curMap.CfgEndCol <= lastCol Then
            cEnd = curMap.CfgEndCol
        Else
            cEnd = lastCol
        End If
        
        Dim isExplicitCfgRange As Boolean
        isExplicitCfgRange = (userMap.CfgStartCol > 0)
        
        Dim cfgHdrRow As Long
        cfgHdrRow = curMap.CfgHeaderRow
        If cfgHdrRow <= 0 Then cfgHdrRow = hdrRow
        
        For c = cStart To cEnd
            If c > UBound(srcArr, 2) Then Exit For
            ' 跳过已映射为基础数据列的列
            If IsCoreCol(c, curMap) Then GoTo NextCfgCol
            
            Dim rawHdr As String
            If curMap.CfgHeaderRow > 0 Then
                rawHdr = GetCellDisplayText(wsSrc, cfgHdrRow, c)
            Else
                rawHdr = ResolveConfigColHeader(wsSrc, hdrRow, c)
            End If
            If rawHdr = "" Or Left$(rawHdr, 1) = "#" Then GoTo NextCfgCol
            
            ' 自动模式下跳过隐藏列、明显非配置列（备注/长度/数量/屏蔽/状态/变更等）及汇总公式列（如 =COUNTIF(...)）
            If Not isExplicitCfgRange Then
                If wsSrc.Columns(c).Hidden Then GoTo NextCfgCol
                If wsSrc.Cells(cfgHdrRow, c).HasFormula And IsNumeric(wsSrc.Cells(cfgHdrRow, c).Value2) Then GoTo NextCfgCol
                If IsNonConfigHeader(NormalizeHeader(rawHdr)) Then GoTo NextCfgCol
            End If
            
            ' 检查该列是否为有效的配置标记列
            Dim activeCnt As Long, nonEmptyCnt As Long, stdMarkerCnt As Long
            Dim idxChk As Long, vCell As Variant
            activeCnt = 0: nonEmptyCnt = 0: stdMarkerCnt = 0
            For idxChk = 1 To validCnt
                vCell = srcArr(validRows(idxChk), c)
                If Not IsError(vCell) And Not IsEmpty(vCell) Then
                    Dim sv As String
                    sv = Trim$(CStr(vCell))
                    If sv <> "" Then
                        nonEmptyCnt = nonEmptyCnt + 1
                        If IsConfigActive(vCell) Then activeCnt = activeCnt + 1
                        If IsStandardConfigToken(sv) Then stdMarkerCnt = stdMarkerCnt + 1
                    End If
                End If
            Next idxChk
            
            If activeCnt > 0 Then
                ' 自动模式下：若非空单元格大部分不是常见标记(如长文本备注)，跳过
                If isExplicitCfgRange Or (stdMarkerCnt * 2 >= nonEmptyCnt) Then
                    cfgCnt = cfgCnt + 1
                    ReDim Preserve cfgCols(1 To cfgCnt)
                    ReDim Preserve cfgNames(1 To cfgCnt)
                    cfgCols(cfgCnt) = c
                    cfgNames(cfgCnt) = rawHdr
                End If
            End If
NextCfgCol:
        Next c
        
        ' 二次智能纠偏：若未手动指定配置表头行，且所有配置列在 hdrRow 上同名重复（如全叫“版本1”/“配置”），
        ' 而上一行（hdrRow - 1）存在互不相同的单列表头，则自动采用上一行作为真实配置名
        If curMap.CfgHeaderRow = 0 And cfgCnt >= 2 And hdrRow > 1 Then
            PromoteUpperConfigNamesIfRepeated wsSrc, hdrRow, cfgCols, cfgNames, cfgCnt
        End If
    End If
    
    ' 若未检测到配置矩阵且未强制单配置，尝试按唯一图纸号或源 Sheet 名自动命名单配置结果
    Dim autoSingleName As String
    autoSingleName = ""
    If cfgCnt = 0 And (Not curMap.ForceSingle) Then
        autoSingleName = ResolveSingleConfigName(wsSrc, srcArr, validRows, validCnt, curMap)
    End If
    
    ' 准备写入 input 表数组
    Dim totalOutCols As Long
    If cfgCnt > 0 Then
        totalOutCols = 7 + cfgCnt
    ElseIf autoSingleName <> "" Then
        totalOutCols = 8
    Else
        totalOutCols = 7
    End If
    Dim inArr() As Variant
    ReDim inArr(1 To validCnt + 1, 1 To totalOutCols)
    
    inArr(1, 1) = "circuit"
    inArr(1, 2) = "color"
    inArr(1, 3) = "gage"
    inArr(1, 4) = "pos1"
    inArr(1, 5) = "cav1"
    inArr(1, 6) = "pos2"
    inArr(1, 7) = "cav2"
    Dim ci As Long
    If cfgCnt > 0 Then
        For ci = 1 To cfgCnt
            inArr(1, 7 + ci) = cfgNames(ci)
        Next ci
    ElseIf autoSingleName <> "" Then
        inArr(1, 8) = autoSingleName
    End If
    
    ' 密封件提取策略：是(清空重建) / 是(追加合并) / 否(仅用现有seal表)
    Dim sealOpt As String
    Dim extractSeal As Boolean
    Dim appendSeal As Boolean
    sealOpt = Trim$(SafeVal(wsDash.Range("C6").Value2))
    extractSeal = (Left$(sealOpt, 1) = "是")
    appendSeal = (InStr(1, sealOpt, "追加", vbTextCompare) > 0)
    
    Dim sealDict As Object
    Set sealDict = CreateObject("Scripting.Dictionary")
    sealDict.CompareMode = vbTextCompare
    If extractSeal And appendSeal Then
        LoadSealDict wsSeal, sealDict
    End If
    
    Dim idx As Long, srcR As Long
    Dim sPos1 As String, sPos2 As String, sWp1 As String, sWp2 As String
    For idx = 1 To validCnt
        srcR = validRows(idx)
        inArr(idx + 1, 1) = Trim$(SafeVal(srcArr(srcR, curMap.ColCir)))
        If curMap.ColColor > 0 Then inArr(idx + 1, 2) = Trim$(SafeVal(srcArr(srcR, curMap.ColColor)))
        If curMap.ColGage > 0 Then
            If Not IsError(srcArr(srcR, curMap.ColGage)) Then
                inArr(idx + 1, 3) = srcArr(srcR, curMap.ColGage)
            End If
        End If
        sPos1 = Trim$(SafeVal(srcArr(srcR, curMap.ColPos1)))
        sPos2 = Trim$(SafeVal(srcArr(srcR, curMap.ColPos2)))
        inArr(idx + 1, 4) = sPos1
        If curMap.ColCav1 > 0 Then inArr(idx + 1, 5) = Trim$(SafeVal(srcArr(srcR, curMap.ColCav1)))
        inArr(idx + 1, 6) = sPos2
        If curMap.ColCav2 > 0 Then inArr(idx + 1, 7) = Trim$(SafeVal(srcArr(srcR, curMap.ColCav2)))
        
        If cfgCnt > 0 Then
            For ci = 1 To cfgCnt
                If IsConfigActive(srcArr(srcR, cfgCols(ci))) Then
                    inArr(idx + 1, 7 + ci) = "X"
                End If
            Next ci
        ElseIf autoSingleName <> "" Then
            inArr(idx + 1, 8) = "X"
        End If
        
        If extractSeal Then
            If curMap.ColWp1 > 0 Then
                sWp1 = Trim$(SafeVal(srcArr(srcR, curMap.ColWp1)))
                If IsValidWaterproof(sWp1) And sPos1 <> "" Then sealDict(sPos1) = 1
            End If
            If curMap.ColWp2 > 0 Then
                sWp2 = Trim$(SafeVal(srcArr(srcR, curMap.ColWp2)))
                If IsValidWaterproof(sWp2) And sPos2 <> "" Then sealDict(sPos2) = 1
            End If
        End If
    Next idx
    
    If Not wasAlreadyOpen Then wbSrc.Close SaveChanges:=False
    
    ' 可选：导入新表前自动清空旧的生成结果 Sheet，避免不同车型页签混杂
    Dim clearOldOpt As String
    clearOldOpt = Trim$(SafeVal(wsDash.Range("C9").Value2))
    If Left$(clearOldOpt, 1) <> "否" Then
        DeleteNonSystemSheets
    End If
    
    ' 刷新 input 表
    wsIn.Cells.Clear
    wsIn.Range(wsIn.Cells(1, 1), wsIn.Cells(validCnt + 1, totalOutCols)).NumberFormat = "@"
    wsIn.Range(wsIn.Cells(1, 3), wsIn.Cells(validCnt + 1, 3)).NumberFormat = "General"
    wsIn.Range(wsIn.Cells(1, 1), wsIn.Cells(validCnt + 1, totalOutCols)).Value = inArr
    With wsIn.Range(wsIn.Cells(1, 1), wsIn.Cells(1, totalOutCols))
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
    End With
    wsIn.Columns("A:G").AutoFit
    
    ' 更新 seal 表
    If extractSeal Then
        If sealDict.Count > 0 Then
            WriteSealDict wsSeal, sealDict
        ElseIf Not appendSeal Then
            wsSeal.Rows("2:" & wsSeal.Rows.Count).Clear
        End If
    End If
    
    ' 恢复设置后直接调用批量生成
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
    
    BatchGenerateFromInput interactive
    Exit Sub
    
CleanupNoData:
    RestoreApp prevScreen, prevCalc, prevEvents, prevAlerts
    If interactive Then MsgBox "所选工作表中没有有效的回路数据行。", vbExclamation, "导入失败"
    Exit Sub
    
CleanupOnly:
    RestoreApp prevScreen, prevCalc, prevEvents, prevAlerts
    Exit Sub
    
ErrHandler:
    On Error Resume Next
    If (Not wbSrc Is Nothing) And (Not wasAlreadyOpen) Then wbSrc.Close SaveChanges:=False
    RestoreApp prevScreen, prevCalc, prevEvents, prevAlerts
    If interactive Then MsgBox "导入过程中发生错误 (" & Err.Number & "): " & Err.Description, vbCritical, "错误"
End Sub

' ------------------------------------------------------------------------------
' 入口 2：按 input 表一键批量生成所有配置的导通表
' ------------------------------------------------------------------------------
Public Sub BatchGenerateFromInput(Optional ByVal interactive As Boolean = True)
    Dim t0 As Double
    t0 = Timer
    
    Dim wsDash As Worksheet
    Dim wsIn As Worksheet
    Dim wsSeal As Worksheet
    Dim prevScreen As Boolean, prevCalc As XlCalculation, prevEvents As Boolean, prevAlerts As Boolean
    
    On Error GoTo ErrHandler
    prevScreen = Application.ScreenUpdating
    prevCalc = Application.Calculation
    prevEvents = Application.EnableEvents
    prevAlerts = Application.DisplayAlerts
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    
    Set wsDash = ThisWorkbook.Worksheets(SH_DASH)
    Set wsIn = ThisWorkbook.Worksheets(SH_INPUT)
    Set wsSeal = ThisWorkbook.Worksheets(SH_SEAL)
    
    ' 读取参数
    Dim outputMode As String
    Dim freqMode As String
    Dim translateColor As Boolean
    Dim exportBaseDir As String
    Dim projName As String
    Dim carFamily As String
    outputMode = Trim$(SafeVal(wsDash.Range("C4").Value2))
    If outputMode = "" Then outputMode = "同工作簿分Sheet"
    freqMode = Trim$(SafeVal(wsDash.Range("C5").Value2))
    Dim compatV3 As Boolean
    compatV3 = (InStr(1, freqMode, "V3", vbTextCompare) > 0)
    translateColor = (Left$(Trim$(SafeVal(wsDash.Range("C7").Value2)), 1) <> "否")
    exportBaseDir = Trim$(SafeVal(wsDash.Range("C8").Value2))
    projName = Trim$(SafeVal(wsDash.Range("C10").Value2))
    carFamily = Trim$(SafeVal(wsDash.Range("C11").Value2))
    
    Dim needSheets As Boolean, needFiles As Boolean
    needSheets = (InStr(1, outputMode, "Sheet", vbTextCompare) > 0) Or (InStr(1, outputMode, "两种", vbTextCompare) > 0)
    needFiles = (InStr(1, outputMode, "xlsx", vbTextCompare) > 0) Or (InStr(1, outputMode, "两种", vbTextCompare) > 0)
    If (Not needSheets) And (Not needFiles) Then needSheets = True
    
    ' 读取 input 数据范围（支持任意行数与任意配置列数）
    Dim lastRow As Long, lastCol As Long
    lastRow = GetLastUsedRow(wsIn, 7)
    lastCol = wsIn.Cells(1, wsIn.Columns.Count).End(xlToLeft).Column
    If lastCol < 7 Then lastCol = 7
    
    If lastRow < 2 Then
        RestoreApp prevScreen, prevCalc, prevEvents, prevAlerts
        If interactive Then MsgBox "input 表中没有数据（至少需要第 2 行起有回路数据）。", vbExclamation, "无数据"
        Exit Sub
    End If
    
    Dim dataArr As Variant
    dataArr = wsIn.Range(wsIn.Cells(1, 1), wsIn.Cells(lastRow, lastCol)).Value2
    
    ' 读取密封塑件字典
    Dim sealDict As Object
    Set sealDict = CreateObject("Scripting.Dictionary")
    sealDict.CompareMode = vbTextCompare
    LoadSealDict wsSeal, sealDict
    
    ' 读取颜色映射字典
    Dim colorDict As Object
    Set colorDict = CreateObject("Scripting.Dictionary")
    colorDict.CompareMode = vbTextCompare
    If translateColor Then
        LoadColorDict ThisWorkbook, colorDict
    End If
    
    ' 识别配置列（第 8 列 H 往右，列头非空）
    Dim cfgCols() As Long
    Dim cfgNames() As String
    Dim cfgCnt As Long
    Dim c As Long
    Dim hdr As String
    cfgCnt = 0
    For c = 8 To lastCol
        hdr = Trim$(SafeVal(dataArr(1, c)))
        If hdr <> "" Then
            If (lastCol = 8) Or (LCase$(hdr) <> "num1" And LCase$(hdr) <> "num2" And LCase$(hdr) <> "type") Then
                cfgCnt = cfgCnt + 1
                ReDim Preserve cfgCols(1 To cfgCnt)
                ReDim Preserve cfgNames(1 To cfgCnt)
                cfgCols(cfgCnt) = c
                cfgNames(cfgCnt) = hdr
            End If
        End If
    Next c
    
    ' 如果没有配置列，则退化为单配置模式，输出到 output
    Dim singleMode As Boolean
    singleMode = (cfgCnt = 0)
    If singleMode Then
        cfgCnt = 1
        ReDim cfgCols(1 To 1)
        ReDim cfgNames(1 To 1)
        cfgCols(1) = 0
        cfgNames(1) = "output"
    End If
    
    ' 若需要独立导出 xlsx，准备导出目录（兼容 WPS 云盘/OneDrive 网页路径及多级目录）
    Dim exportFolder As String
    If needFiles Then
        If exportBaseDir = "" Then
            exportBaseDir = Trim$(ThisWorkbook.Path)
        End If
        If exportBaseDir = "" Or Left$(LCase$(exportBaseDir), 4) = "http" Then
            If Trim$(Environ$("USERPROFILE")) <> "" Then
                exportBaseDir = Environ$("USERPROFILE") & "\Desktop"
            Else
                exportBaseDir = CurDir$
            End If
        End If
        If Right$(exportBaseDir, 1) <> "\" Then exportBaseDir = exportBaseDir & "\"
        exportFolder = exportBaseDir & "导通表输出_" & Format$(Now, "yyyyMMdd_HHmmss") & "\"
        EnsureFolder exportFolder
    End If
    
    ' 清空操作台运行摘要区（动态末行，防止配置超过 482 个残留旧记录）
    Dim logStartRow As Long
    logStartRow = 19
    ClearDashboardSummary wsDash, logStartRow
    
    ' 记录本次已使用的 Sheet 名，防止多个同名/超长配置互相覆盖
    Dim usedNames As Object
    Set usedNames = CreateObject("Scripting.Dictionary")
    usedNames.CompareMode = vbTextCompare
    
    ' 逐个配置独立计算并输出
    Dim cfgIdx As Long
    Dim logRow As Long
    logRow = logStartRow
    Dim totalGenerated As Long
    totalGenerated = 0
    
    For cfgIdx = 1 To cfgCnt
        Dim cfgName As String
        Dim cfgCol As Long
        cfgName = cfgNames(cfgIdx)
        cfgCol = cfgCols(cfgIdx)
        
        Dim wires() As WireRec
        Dim wCount As Long
        wCount = ExtractConfigWires(dataArr, lastRow, cfgCol, singleMode, wires)
        
        If wCount > 0 Then
            Dim cntNonSonic As Long, cntSonic As Long, cntChains As Long, cntSeal As Long
            ProcessSingleConfig wires, wCount, sealDict, compatV3, cntNonSonic, cntSonic, cntChains, cntSeal
            
            Dim outTargetDesc As String
            outTargetDesc = ""
            
            Dim shName As String
            shName = MakeUniqueSheetName(SanitizeSheetName(cfgName), usedNames)
            
            Dim printTitle As String
            printTitle = BuildPrintTitle(projName, carFamily, cfgName)
            
            Dim wsOut As Worksheet
            If needSheets Then
                Set wsOut = RecreateSheet(ThisWorkbook, shName)
                WriteOutputSheet wsOut, wires, wCount, sealDict, colorDict, translateColor, printTitle
                outTargetDesc = "Sheet: " & shName
            End If
            
            If needFiles Then
                Dim wbExp As Workbook
                Dim wsExp As Worksheet
                Set wbExp = Workbooks.Add(xlWBATWorksheet)
                Set wsExp = wbExp.Worksheets(1)
                wsExp.Name = shName
                WriteOutputSheet wsExp, wires, wCount, sealDict, colorDict, translateColor, printTitle
                Dim expFile As String
                expFile = exportFolder & SanitizeFileName(shName) & "_导通表.xlsx"
                wbExp.SaveAs Filename:=expFile, FileFormat:=xlOpenXMLWorkbook
                wbExp.Close SaveChanges:=False
                If outTargetDesc <> "" Then outTargetDesc = outTargetDesc & " + "
                outTargetDesc = outTargetDesc & "xlsx"
            End If
            
            ' 写入操作台摘要
            wsDash.Cells(logRow, 1).Value = cfgIdx
            If needSheets Then
                wsDash.Hyperlinks.Add Anchor:=wsDash.Cells(logRow, 2), Address:="", _
                    SubAddress:="'" & Replace$(shName, "'", "''") & "'!A1", TextToDisplay:=cfgName
            Else
                wsDash.Cells(logRow, 2).Value = cfgName
            End If
            wsDash.Cells(logRow, 3).Value = wCount
            wsDash.Cells(logRow, 4).Value = cntNonSonic
            wsDash.Cells(logRow, 5).Value = cntSonic
            wsDash.Cells(logRow, 6).Value = cntChains
            wsDash.Cells(logRow, 7).Value = cntSeal
            wsDash.Cells(logRow, 8).Value = outTargetDesc
            logRow = logRow + 1
            totalGenerated = totalGenerated + 1
        Else
            wsDash.Cells(logRow, 1).Value = cfgIdx
            wsDash.Cells(logRow, 2).Value = cfgName
            wsDash.Cells(logRow, 3).Value = 0
            wsDash.Cells(logRow, 8).Value = "（无匹配回路，跳过）"
            logRow = logRow + 1
        End If
    Next cfgIdx
    
    If logRow > logStartRow Then
        With wsDash.Range("A" & logStartRow & ":H" & (logRow - 1))
            .Borders.LineStyle = xlContinuous
            .HorizontalAlignment = xlCenter
        End With
        wsDash.Range("B" & logStartRow & ":B" & (logRow - 1)).HorizontalAlignment = xlLeft
        wsDash.Range("H" & logStartRow & ":H" & (logRow - 1)).HorizontalAlignment = xlLeft
    End If
    
    Dim elapsed As Double
    elapsed = Timer - t0
    If elapsed < 0 Then elapsed = elapsed + 86400#
    wsDash.Range("C13").Value = Format$(Now, "yyyy-mm-dd hh:nn:ss") & "（共生成 " & totalGenerated & " 个配置，耗时 " & Format$(elapsed, "0.00") & " 秒）"
    If needFiles Then
        wsDash.Range("C14").Value = exportFolder
    Else
        wsDash.Range("C14").Value = "当前工作簿"
    End If
    
    wsDash.Activate
    RestoreApp prevScreen, prevCalc, prevEvents, prevAlerts
    
    If interactive Then
        Dim doneMsg As String
        doneMsg = "批量生成完成！" & vbCrLf & _
                  "共生成配置数：" & totalGenerated & vbCrLf & _
                  "总耗时：" & Format$(elapsed, "0.00") & " 秒"
        If needFiles Then doneMsg = doneMsg & vbCrLf & "独立文件目录：" & exportFolder
        MsgBox doneMsg, vbInformation, "导通表V" & CFG_MACRO_VERSION
    End If
    Exit Sub
    
ErrHandler:
    RestoreApp prevScreen, prevCalc, prevEvents, prevAlerts
    If interactive Then MsgBox "生成过程中发生错误 (" & Err.Number & "): " & Err.Description, vbCritical, "错误"
End Sub

' ------------------------------------------------------------------------------
' 入口 3：清空已生成的结果 Sheet（保留 操作台 / input / seal / 颜色表）
' ------------------------------------------------------------------------------
Public Sub ClearGeneratedSheets(Optional ByVal interactive As Boolean = True)
    Dim prevAlerts As Boolean, prevScreen As Boolean
    If interactive Then
        If MsgBox("将删除除【操作台】【input】【seal】【颜色表】【更新日志】之外的所有生成结果 Sheet，确认继续？", vbQuestion + vbYesNo, "确认清空") <> vbYes Then
            Exit Sub
        End If
    End If
    
    On Error GoTo ErrHandler
    prevAlerts = Application.DisplayAlerts
    prevScreen = Application.ScreenUpdating
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False
    
    Dim delCnt As Long
    delCnt = DeleteNonSystemSheets()
    
    Dim wsDash As Worksheet
    Set wsDash = ThisWorkbook.Worksheets(SH_DASH)
    ClearDashboardSummary wsDash, 19
    wsDash.Range("C13").Value = "尚未运行"
    wsDash.Range("C14").Value = ""
    wsDash.Activate
    
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    If interactive Then MsgBox "已清理 " & delCnt & " 个结果工作表。", vbInformation, "清理完成"
    Exit Sub
    
ErrHandler:
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    If interactive Then MsgBox "清理过程中发生错误 (" & Err.Number & "): " & Err.Description, vbCritical, "错误"
End Sub

Private Function DeleteNonSystemSheets() As Long
    Dim i As Long, delCnt As Long
    delCnt = 0
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Dim shName As String
        shName = ThisWorkbook.Worksheets(i).Name
        If shName <> SH_DASH And shName <> SH_INPUT And shName <> SH_SEAL And shName <> SH_COLOR And shName <> SH_LOG Then
            ThisWorkbook.Worksheets(i).Delete
            delCnt = delCnt + 1
        End If
    Next i
    DeleteNonSystemSheets = delCnt
End Function

Private Sub ClearDashboardSummary(ByVal wsDash As Worksheet, ByVal logStartRow As Long)
    Dim lastSumR As Long
    lastSumR = GetLastUsedRow(wsDash, 8)
    If lastSumR < 500 Then lastSumR = 500
    If lastSumR < logStartRow Then lastSumR = logStartRow
    With wsDash.Range("A" & logStartRow & ":H" & lastSumR)
        .Hyperlinks.Delete
        .ClearContents
        .Borders.LineStyle = xlNone
        .Interior.Pattern = xlNone
    End With
End Sub

Private Function ParsePositiveRow(ByVal vStr As String) As Long
    Dim s As String
    s = Trim$(vStr)
    If Not IsPureNumber(s) Then
        ParsePositiveRow = 0
        Exit Function
    End If
    Dim dv As Double
    dv = Val(s)
    If dv >= 1# And dv <= 1048576# Then
        ParsePositiveRow = CLng(dv)
    Else
        ParsePositiveRow = 0
    End If
End Function

' ==============================================================================
' 通用多模板智能识别与自定义列映射解析
' ==============================================================================
Private Function ReadUserTemplateMap(ByVal wsDash As Worksheet, ByRef hasAny As Boolean) As TemplateMap
    Dim m As TemplateMap
    hasAny = False
    
    Dim vRow As String
    vRow = Trim$(SafeVal(wsDash.Range("L4").Value2))
    m.HeaderRow = ParsePositiveRow(vRow)
    If m.HeaderRow > 0 Then hasAny = True
    
    m.ColCir = ParseColSpec(SafeVal(wsDash.Range("L5").Value2))
    m.ColColor = ParseColSpec(SafeVal(wsDash.Range("L6").Value2))
    m.ColGage = ParseColSpec(SafeVal(wsDash.Range("L7").Value2))
    m.ColPos1 = ParseColSpec(SafeVal(wsDash.Range("L8").Value2))
    m.ColCav1 = ParseColSpec(SafeVal(wsDash.Range("L9").Value2))
    m.ColPos2 = ParseColSpec(SafeVal(wsDash.Range("L10").Value2))
    m.ColCav2 = ParseColSpec(SafeVal(wsDash.Range("L11").Value2))
    m.ColWp1 = ParseColSpec(SafeVal(wsDash.Range("L12").Value2))
    m.ColWp2 = ParseColSpec(SafeVal(wsDash.Range("L13").Value2))
    
    Dim cfgSpec As String
    cfgSpec = Trim$(SafeVal(wsDash.Range("L14").Value2))
    If cfgSpec <> "" Then
        hasAny = True
        If cfgSpec = "无" Or LCase$(cfgSpec) = "none" Or cfgSpec = "单配置" Then
            m.ForceSingle = True
        ElseIf InStr(1, cfgSpec, ":", vbBinaryCompare) > 0 Then
            Dim ps() As String
            ps = Split(cfgSpec, ":")
            m.CfgStartCol = ParseColSpec(ps(0))
            m.CfgEndCol = ParseColSpec(ps(1))
        ElseIf InStr(1, cfgSpec, "-", vbBinaryCompare) > 0 Then
            Dim ps2() As String
            ps2 = Split(cfgSpec, "-")
            m.CfgStartCol = ParseColSpec(ps2(0))
            m.CfgEndCol = ParseColSpec(ps2(1))
        Else
            m.CfgStartCol = ParseColSpec(cfgSpec)
        End If
    End If
    
    Dim vCfgRow As String
    vCfgRow = Trim$(SafeVal(wsDash.Range("L15").Value2))
    m.CfgHeaderRow = ParsePositiveRow(vCfgRow)
    If m.CfgHeaderRow > 0 Then hasAny = True
    
    If m.ColCir > 0 Or m.ColColor > 0 Or m.ColGage > 0 Or m.ColPos1 > 0 Or _
       m.ColCav1 > 0 Or m.ColPos2 > 0 Or m.ColCav2 > 0 Or m.ColWp1 > 0 Or m.ColWp2 > 0 Then
        hasAny = True
    End If
    
    ReadUserTemplateMap = m
End Function

Private Function ParseColSpec(ByVal spec As String) As Long
    Dim s As String
    s = UCase$(Trim$(spec))
    If s = "" Then ParseColSpec = 0: Exit Function
    If IsPureNumber(s) Then
        ParseColSpec = CLng(s)
        Exit Function
    End If
    ' 列字母转列号 (如 A->1, J->10, AE->31)
    Dim i As Long, ch As String, res As Long
    res = 0
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "A" And ch <= "Z" Then
            res = res * 26 + (Asc(ch) - Asc("A") + 1)
        Else
            ParseColSpec = 0
            Exit Function
        End If
    Next i
    ParseColSpec = res
End Function

' 结合自动识别 + 用户自定义映射（用户填写的字段优先覆盖自动识别结果）
Private Function ResolveSheetTemplateMap(ByVal ws As Worksheet, ByRef userMap As TemplateMap, ByVal hasUserMap As Boolean) As TemplateMap
    Dim autoMap As TemplateMap
    If userMap.HeaderRow > 0 Then
        autoMap = AnalyzeHeaderRow(ws, userMap.HeaderRow)
        autoMap.HeaderRow = userMap.HeaderRow
    Else
        autoMap = AutoDetectTemplateMap(ws)
    End If
    
    ' 用户显式指定的列优先覆盖
    If hasUserMap Then
        If userMap.HeaderRow > 0 Then autoMap.HeaderRow = userMap.HeaderRow
        If userMap.CfgHeaderRow > 0 Then autoMap.CfgHeaderRow = userMap.CfgHeaderRow
        If userMap.ColCir > 0 Then autoMap.ColCir = userMap.ColCir
        If userMap.ColColor > 0 Then autoMap.ColColor = userMap.ColColor
        If userMap.ColGage > 0 Then autoMap.ColGage = userMap.ColGage
        If userMap.ColPos1 > 0 Then autoMap.ColPos1 = userMap.ColPos1
        If userMap.ColCav1 > 0 Then autoMap.ColCav1 = userMap.ColCav1
        If userMap.ColPos2 > 0 Then autoMap.ColPos2 = userMap.ColPos2
        If userMap.ColCav2 > 0 Then autoMap.ColCav2 = userMap.ColCav2
        If userMap.ColWp1 > 0 Then autoMap.ColWp1 = userMap.ColWp1
        If userMap.ColWp2 > 0 Then autoMap.ColWp2 = userMap.ColWp2
        If userMap.ForceSingle Then autoMap.ForceSingle = True
        If userMap.CfgStartCol > 0 Then autoMap.CfgStartCol = userMap.CfgStartCol
        If userMap.CfgEndCol > 0 Then autoMap.CfgEndCol = userMap.CfgEndCol
    End If
    
    ResolveSheetTemplateMap = autoMap
End Function

' 扫描前 30 行，找出匹配度最高的表头行（自动兼容单行表头、双行合并表头、中英文别名）
Private Function AutoDetectTemplateMap(ByVal ws As Worksheet) As TemplateMap
    Dim bestMap As TemplateMap
    Dim curMap As TemplateMap
    Dim maxScanR As Long, r As Long
    
    maxScanR = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If maxScanR > 30 Then maxScanR = 30
    
    For r = 1 To maxScanR
        curMap = AnalyzeHeaderRow(ws, r)
        If curMap.ColCir > 0 And curMap.ColPos1 > 0 And curMap.ColPos2 > 0 Then
            ' 分数相等时优先取更靠下的叶子表头行（防止双行合并表头误选上行父分组）
            If curMap.MatchScore >= bestMap.MatchScore Then
                bestMap = curMap
            End If
        End If
    Next r
    
    ' 若选中的核心表头单元格向下竖向合并至下一行（双行合并表头），则推进至表头区域最底行
    If bestMap.HeaderRow > 0 And bestMap.ColCir > 0 Then
        Dim bottomR As Long, tmpBottom As Long
        bottomR = bestMap.HeaderRow
        tmpBottom = GetMergedBottomRow(ws, bestMap.HeaderRow, bestMap.ColCir)
        If tmpBottom > bottomR Then bottomR = tmpBottom
        tmpBottom = GetMergedBottomRow(ws, bestMap.HeaderRow, bestMap.ColPos1)
        If tmpBottom > bottomR Then bottomR = tmpBottom
        tmpBottom = GetMergedBottomRow(ws, bestMap.HeaderRow, bestMap.ColPos2)
        If tmpBottom > bottomR Then bottomR = tmpBottom
        If bottomR > bestMap.HeaderRow Then
            curMap = AnalyzeHeaderRow(ws, bottomR)
            If curMap.ColCir > 0 And curMap.ColPos1 > 0 And curMap.ColPos2 > 0 Then
                bestMap = curMap
            End If
        End If
    End If
    
    AutoDetectTemplateMap = bestMap
End Function

Private Function AnalyzeHeaderRow(ByVal ws As Worksheet, ByVal r As Long) As TemplateMap
    Dim m As TemplateMap
    m.HeaderRow = r
    
    Dim maxC As Long
    maxC = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
    Dim urLastC As Long
    urLastC = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1
    If urLastC > maxC Then maxC = urLastC
    If maxC > 120 Then maxC = 120
    
    ' 暂存通用成对列名（如左右两端都叫“接插件/孔位/防水栓”且没有显式左右词）
    Dim genPos1 As Long, genPos2 As Long
    Dim genCav1 As Long, genCav2 As Long
    Dim genWp1 As Long, genWp2 As Long
    
    Dim c As Long
    Dim rawCur As String, rawUp As String
    Dim hCur As String, hUp As String
    Dim sideHint As Long ' 0=无, 1=左/起点/From/A端, 2=右/终点/To/B端
    
    For c = 1 To maxC
        rawCur = GetMergedCellText(ws, r, c)
        hCur = NormalizeHeader(rawCur)
        If hCur = "" Then GoTo NextCol
        
        rawUp = ""
        hUp = ""
        If r > 1 Then
            rawUp = GetMergedCellText(ws, r - 1, c)
            ' 只有当上行内容与当前行不同（即真正存在双行父表头，而不是竖向合并自身）时才作为父分组提示
            If NormalizeHeader(rawUp) <> hCur Then
                hUp = NormalizeHeader(rawUp)
            End If
        End If
        
        sideHint = DetectSideHint(hUp)
        If sideHint = 0 Then sideHint = DetectSideHint(hCur)
        
        ' 0. 图纸号（用于单配置源表自动命名）
        If m.ColDrawNo = 0 And (hCur = "图纸号" Or hCur = "图号" Or hCur = "总成图号" Or hCur = "零件图号" Or hCur = "drawingno" Or hCur = "partno") Then
            m.ColDrawNo = c
        End If
        
        ' 1. 回路号
        If m.ColCir = 0 And IsCircuitHeader(hCur) Then
            m.ColCir = c
            m.MatchScore = m.MatchScore + 20
            GoTo NextCol
        End If
        
        ' 2. 颜色
        If m.ColColor = 0 And IsColorHeader(hCur) Then
            m.ColColor = c
            m.MatchScore = m.MatchScore + 10
            GoTo NextCol
        End If
        
        ' 3. 线径
        If m.ColGage = 0 And IsGageHeader(hCur) Then
            m.ColGage = c
            m.MatchScore = m.MatchScore + 10
            GoTo NextCol
        End If
        
        ' 4. 配置表达式列（仅匹配单列单元格，排除横向跨列合并的父分组标题“配置”）
        If m.ColCfgText = 0 And IsConfigTextHeader(hCur) Then
            If ws.Cells(r, c).MergeArea.Columns.Count = 1 Then
                m.ColCfgText = c
                m.MatchScore = m.MatchScore + 5
            End If
            GoTo NextCol
        End If
        
        ' 5. 孔位（显式左/右 或 通用孔位）
        If IsCavHeader(hCur) Then
            If sideHint = 1 And m.ColCav1 = 0 Then
                m.ColCav1 = c: m.MatchScore = m.MatchScore + 12
            ElseIf sideHint = 2 And m.ColCav2 = 0 Then
                m.ColCav2 = c: m.MatchScore = m.MatchScore + 12
            Else
                If genCav1 = 0 Then genCav1 = c Else If genCav2 = 0 Then genCav2 = c
            End If
            GoTo NextCol
        End If
        
        ' 6. 防水栓 / 密封栓
        If IsWaterproofHeader(hCur) Then
            If sideHint = 1 And m.ColWp1 = 0 Then
                m.ColWp1 = c: m.MatchScore = m.MatchScore + 5
            ElseIf sideHint = 2 And m.ColWp2 = 0 Then
                m.ColWp2 = c: m.MatchScore = m.MatchScore + 5
            Else
                If genWp1 = 0 Then genWp1 = c Else If genWp2 = 0 Then genWp2 = c
            End If
            GoTo NextCol
        End If
        
        ' 7. 接插件 / 标号 / 位置号（排除端子、护套号/零件号等干扰）
        If IsPosHeader(hCur) Then
            If sideHint = 1 And m.ColPos1 = 0 Then
                m.ColPos1 = c: m.MatchScore = m.MatchScore + 20
            ElseIf sideHint = 2 And m.ColPos2 = 0 Then
                m.ColPos2 = c: m.MatchScore = m.MatchScore + 20
            Else
                If genPos1 = 0 Then genPos1 = c Else If genPos2 = 0 Then genPos2 = c
            End If
            GoTo NextCol
        End If
NextCol:
    Next c
    
    ' 若未匹配到带左/右前缀的列，用按顺序出现的通用列兜底
    If m.ColPos1 = 0 And genPos1 > 0 Then m.ColPos1 = genPos1: m.MatchScore = m.MatchScore + 15
    If m.ColPos2 = 0 And genPos2 > 0 Then m.ColPos2 = genPos2: m.MatchScore = m.MatchScore + 15
    If m.ColCav1 = 0 And genCav1 > 0 Then m.ColCav1 = genCav1: m.MatchScore = m.MatchScore + 8
    If m.ColCav2 = 0 And genCav2 > 0 Then m.ColCav2 = genCav2: m.MatchScore = m.MatchScore + 8
    If m.ColWp1 = 0 And genWp1 > 0 Then m.ColWp1 = genWp1: m.MatchScore = m.MatchScore + 3
    If m.ColWp2 = 0 And genWp2 > 0 Then m.ColWp2 = genWp2: m.MatchScore = m.MatchScore + 3
    
    ' 如果只配到一个显式 pos1，把第一个通用 pos 当 pos2（反之亦然）
    If m.ColPos1 > 0 And m.ColPos2 = 0 And genPos1 > 0 And genPos1 <> m.ColPos1 Then
        m.ColPos2 = genPos1: m.MatchScore = m.MatchScore + 10
    End If
    If m.ColCav1 > 0 And m.ColCav2 = 0 And genCav1 > 0 And genCav1 <> m.ColCav1 Then
        m.ColCav2 = genCav1: m.MatchScore = m.MatchScore + 5
    End If
    
    AnalyzeHeaderRow = m
End Function

Private Function GetMergedCellText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim rng As Range
    Set rng = ws.Cells(r, c)
    If rng.MergeCells Then
        GetMergedCellText = SafeVal(rng.MergeArea.Cells(1, 1).Value2)
    Else
        GetMergedCellText = SafeVal(rng.Value2)
    End If
End Function

Private Function DetectSideHint(ByVal h As String) As Long
    If h = "" Then DetectSideHint = 0: Exit Function
    If Left$(h, 1) = "左" Or InStr(1, h, "起点") > 0 Or InStr(1, h, "始端") > 0 Or InStr(1, h, "起始") > 0 Or _
       InStr(1, h, "from") > 0 Or Left$(h, 2) = "a端" Or InStr(1, h, "端a") > 0 Or Left$(h, 2) = "1端" Or _
       InStr(1, h, "一端") > 0 Or InStr(1, h, "端1") > 0 Or Right$(h, 1) = "1" Or InStr(1, h, "左端") > 0 Then
        DetectSideHint = 1
    ElseIf Left$(h, 1) = "右" Or InStr(1, h, "终点") > 0 Or InStr(1, h, "末端") > 0 Or InStr(1, h, "终了") > 0 Or _
           InStr(1, h, "to") > 0 Or Left$(h, 2) = "b端" Or InStr(1, h, "端b") > 0 Or Left$(h, 2) = "2端" Or _
           InStr(1, h, "二端") > 0 Or InStr(1, h, "端2") > 0 Or Right$(h, 1) = "2" Or InStr(1, h, "右端") > 0 Then
        DetectSideHint = 2
    Else
        DetectSideHint = 0
    End If
End Function

Private Function IsCircuitHeader(ByVal h As String) As Boolean
    Select Case h
        Case "回路号", "circuit", "线号", "导线号", "回路编号", "导线编号", "线束回路号", _
             "回路名", "回路名称", "wireid", "wireno", "wirename", "wire", "circuitid", "circuitno"
            IsCircuitHeader = True
        Case Else
            IsCircuitHeader = (InStr(1, h, "回路号") > 0) Or (InStr(1, h, "导线号") > 0)
    End Select
End Function

Private Function IsColorHeader(ByVal h As String) As Boolean
    Select Case h
        Case "颜色", "线色", "导线颜色", "导线线色", "色标", "color", "colour", "wirecolor"
            IsColorHeader = True
        Case Else
            IsColorHeader = False
    End Select
End Function

Private Function IsGageHeader(ByVal h As String) As Boolean
    Select Case h
        Case "线径", "截面积", "截面", "线截面积", "线规", "导线线径", "导线规格", "线径规格", _
             "gage", "gauge", "csa", "size", "wiresize", "crosssection", "spec"
            IsGageHeader = True
        Case Else
            IsGageHeader = (InStr(1, h, "线径") > 0) Or (InStr(1, h, "截面积") > 0)
    End Select
End Function

Private Function IsConfigTextHeader(ByVal h As String) As Boolean
    Select Case h
        Case "配置", "配置代码", "选配", "选项", "适用配置", "配置信息", "option", "options", "config"
            IsConfigTextHeader = True
        Case Else
            IsConfigTextHeader = False
    End Select
End Function

Private Function IsCavHeader(ByVal h As String) As Boolean
    If InStr(1, h, "端子") > 0 Or InStr(1, h, "防水") > 0 Or InStr(1, h, "密封") > 0 Or InStr(1, h, "零件") > 0 Then
        IsCavHeader = False
        Exit Function
    End If
    IsCavHeader = (InStr(1, h, "孔位") > 0) Or (InStr(1, h, "腔位") > 0) Or _
                  (InStr(1, h, "针脚") > 0) Or (InStr(1, h, "脚位") > 0) Or _
                  (InStr(1, h, "引脚") > 0) Or (InStr(1, h, "孔号") > 0) Or _
                  (InStr(1, h, "cav") > 0) Or (InStr(1, h, "pin") > 0)
End Function

Private Function IsWaterproofHeader(ByVal h As String) As Boolean
    IsWaterproofHeader = (InStr(1, h, "防水") > 0) Or (InStr(1, h, "密封栓") > 0) Or _
                         (InStr(1, h, "密封塞") > 0) Or (InStr(1, h, "盲栓") > 0) Or _
                         (InStr(1, h, "wireseal") > 0) Or (h = "seal") Or (h = "seal1") Or (h = "seal2") Or _
                         (InStr(1, h, "fromseal") > 0) Or (InStr(1, h, "toseal") > 0)
End Function

Private Function IsPosHeader(ByVal h As String) As Boolean
    ' 排除端子、防水、孔位、零件号、型号、供应商、图号等非接插件位置号列
    If InStr(1, h, "孔") > 0 Or InStr(1, h, "腔") > 0 Or InStr(1, h, "pin") > 0 Or InStr(1, h, "cav") > 0 Or _
       InStr(1, h, "端子") > 0 Or InStr(1, h, "防水") > 0 Or InStr(1, h, "密封") > 0 Or _
       InStr(1, h, "零件号") > 0 Or InStr(1, h, "物料号") > 0 Or InStr(1, h, "型号") > 0 Or _
       InStr(1, h, "供应商") > 0 Or InStr(1, h, "长度") > 0 Or InStr(1, h, "备注") > 0 Then
        IsPosHeader = False
        Exit Function
    End If
    Select Case h
        Case "左标号", "右标号", "起点", "终点", "始端", "末端", "左端", "右端", _
             "pos1", "pos2", "pos", "from", "to", "a端", "b端", "端1", "端2", "1端", "2端", _
             "标号", "位置号", "接插件", "连接器", "插接件", "护套", "插件", "插件号", "connector", "conn1", "conn2"
            IsPosHeader = True
        Case Else
            IsPosHeader = (InStr(1, h, "标号") > 0) Or (InStr(1, h, "接插件") > 0) Or _
                          (InStr(1, h, "连接器") > 0) Or (InStr(1, h, "插接件") > 0) Or _
                          (InStr(1, h, "位置号") > 0) Or (InStr(1, h, "护套") > 0) Or _
                          (InStr(1, h, "connector") > 0) Or (InStr(1, h, "frompos") > 0) Or _
                          (InStr(1, h, "topos") > 0) Or (InStr(1, h, "fromcode") > 0) Or (InStr(1, h, "tocode") > 0)
    End Select
End Function

Private Function IsNonConfigHeader(ByVal h As String) As Boolean
    If h = "" Then IsNonConfigHeader = True: Exit Function
    Select Case h
        Case "备注", "说明", "变更", "变更内容", "变更备注", "长度", "净长度", "下线长度", "线长", _
             "版本", "版本号", "修订", "序号", "图纸号", "图号", "基线号", "绞合线", "线种", "供应商零件号", "零件号", _
             "数量", "用量", "个数", "根数", "条数", "单价", "重量", "质量", "成本", _
             "屏蔽", "是否屏蔽", "双绞", "是否双绞", "绞合", "是否绞合", "状态", "检验", "抽检", "导通", _
             "有效", "启用", "删除", "新增", "修改", "热缩管", "波纹管", "套管", "胶带", "扎带", _
             "num1", "num2", "type", "remark", "remarks", "note", "notes", "length", "comment", _
             "qty", "quantity", "count", "shield", "shielded", "twisted", "status", "active", _
             "delete", "check", "test", "price", "weight", "rev", "revision", "version"
            IsNonConfigHeader = True
        Case Else
            IsNonConfigHeader = (InStr(1, h, "备注") > 0) Or (InStr(1, h, "说明") > 0) Or _
                                (InStr(1, h, "长度") > 0) Or (InStr(1, h, "变更") > 0) Or _
                                (InStr(1, h, "端子") > 0) Or (InStr(1, h, "防水") > 0) Or _
                                (InStr(1, h, "孔位") > 0) Or (InStr(1, h, "零件") > 0) Or _
                                (InStr(1, h, "数量") > 0) Or (InStr(1, h, "屏蔽") > 0) Or _
                                (InStr(1, h, "双绞") > 0) Or (InStr(1, h, "绞合") > 0) Or _
                                (InStr(1, h, "单价") > 0) Or (InStr(1, h, "重量") > 0)
    End Select
End Function

Private Function IsGenericSubConfigHeader(ByVal h As String) As Boolean
    Select Case h
        Case "适用", "是否适用", "状态", "标记", "选配", "配置", "装车", "是否装车", _
             "勾选", "选用", "有效", "使用", "适用性", "x", "√", "status", "apply", "use", "flag", "mark"
            IsGenericSubConfigHeader = True
        Case Else
            IsGenericSubConfigHeader = False
    End Select
End Function

Private Function GetMergedBottomRow(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As Long
    Dim rng As Range
    Set rng = ws.Cells(r, c)
    If rng.MergeCells Then
        GetMergedBottomRow = rng.MergeArea.Row + rng.MergeArea.Rows.Count - 1
    Else
        GetMergedBottomRow = r
    End If
End Function

Private Function GetCellDisplayText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim rng As Range, target As Range
    Set rng = ws.Cells(r, c)
    If rng.MergeCells Then
        Set target = rng.MergeArea.Cells(1, 1)
    Else
        Set target = rng
    End If
    If IsError(target.Value2) Or IsEmpty(target.Value2) Then
        GetCellDisplayText = ""
        Exit Function
    End If
    Dim txt As String
    txt = Trim$(target.Text)
    If txt <> "" And Left$(txt, 1) <> "#" And InStr(1, txt, "###", vbBinaryCompare) = 0 Then
        GetCellDisplayText = txt
    Else
        GetCellDisplayText = Trim$(SafeVal(target.Value2))
    End If
End Function

' 仅在单元格未横向跨多列合并时返回文本（防止“车型配置矩阵”等父分组标题泄漏到单列配置名）
Private Function GetSingleColHeaderText(ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long) As String
    Dim rng As Range
    Set rng = ws.Cells(r, c)
    If rng.MergeCells Then
        If rng.MergeArea.Columns.Count > 1 Then
            GetSingleColHeaderText = ""
            Exit Function
        End If
    End If
    GetSingleColHeaderText = GetCellDisplayText(ws, r, c)
End Function

' 智能解析单个配置列的表头名称（自动兼容竖向合并、通用子行回溯上行、拒绝跨列分组标题泄漏）
Private Function ResolveConfigColHeader(ByVal ws As Worksheet, ByVal hdrRow As Long, ByVal c As Long) As String
    Dim curTxt As String, upTxt As String
    curTxt = GetSingleColHeaderText(ws, hdrRow, c)
    upTxt = ""
    If hdrRow > 1 Then
        upTxt = GetSingleColHeaderText(ws, hdrRow - 1, c)
    End If
    
    If curTxt = "" Then
        ' 当前行空白时，仅当上一行是单列表头（或与当前行竖向合并）才回溯上一行
        If upTxt <> "" And Not IsGenericSubConfigHeader(NormalizeHeader(upTxt)) Then
            ResolveConfigColHeader = upTxt
        Else
            ResolveConfigColHeader = ""
        End If
    ElseIf IsGenericSubConfigHeader(NormalizeHeader(curTxt)) And upTxt <> "" And Not IsGenericSubConfigHeader(NormalizeHeader(upTxt)) Then
        ' 当前行是“适用/状态/标记”等通用子标题且上一行有单列真实配置名时，取上一行
        ResolveConfigColHeader = upTxt
    Else
        ResolveConfigColHeader = curTxt
    End If
End Function

Private Sub PromoteUpperConfigNamesIfRepeated(ByVal ws As Worksheet, ByVal hdrRow As Long, ByRef cfgCols() As Long, ByRef cfgNames() As String, ByVal cfgCnt As Long)
    Dim dCur As Object, dUp As Object
    Set dCur = CreateObject("Scripting.Dictionary"): dCur.CompareMode = vbTextCompare
    Set dUp = CreateObject("Scripting.Dictionary"): dUp.CompareMode = vbTextCompare
    Dim i As Long, uTxt As String
    Dim upNames() As String
    ReDim upNames(1 To cfgCnt)
    
    For i = 1 To cfgCnt
        dCur(cfgNames(i)) = 1
        uTxt = GetSingleColHeaderText(ws, hdrRow - 1, cfgCols(i))
        If uTxt = "" Or Left$(uTxt, 1) = "#" Then Exit Sub
        upNames(i) = uTxt
        dUp(uTxt) = 1
    Next i
    
    ' 若当前行全部配置名高度重复（唯一值仅为1个）而上一行每个配置名互不相同，则用上一行替代
    If dCur.Count = 1 And dUp.Count > dCur.Count Then
        For i = 1 To cfgCnt
            cfgNames(i) = upNames(i)
        Next i
    End If
End Sub

Private Function ResolveSingleConfigName(ByVal wsSrc As Worksheet, ByRef srcArr As Variant, ByRef validRows() As Long, ByVal validCnt As Long, ByRef m As TemplateMap) As String
    ' 1. 若源表有“图纸号”列且所有有效行同属一个图纸号，优先采用该图纸号
    If m.ColDrawNo > 0 And m.ColDrawNo <= UBound(srcArr, 2) Then
        Dim firstDraw As String, curDraw As String, i As Long
        firstDraw = ""
        For i = 1 To validCnt
            curDraw = Trim$(SafeVal(srcArr(validRows(i), m.ColDrawNo)))
            If curDraw <> "" Then
                If firstDraw = "" Then
                    firstDraw = curDraw
                ElseIf StrComp(firstDraw, curDraw, vbTextCompare) <> 0 Then
                    firstDraw = ""
                    Exit For
                End If
            End If
        Next i
        If firstDraw <> "" Then
            ResolveSingleConfigName = firstDraw
            Exit Function
        End If
    End If
    
    ' 2. 否则若源 Sheet 名不是泛用名（Sheet1/回路表/导通表等），采用源 Sheet 名
    Dim sn As String, nsn As String
    sn = Trim$(wsSrc.Name)
    nsn = NormalizeHeader(sn)
    If sn <> "" And Left$(nsn, 5) <> "sheet" And nsn <> "回路表" And nsn <> "线束回路表" And _
       nsn <> "线束回路明细" And nsn <> "导通表" And nsn <> "wirelist" And nsn <> "input" And nsn <> "output" Then
        ResolveSingleConfigName = sn
    Else
        ResolveSingleConfigName = ""
    End If
End Function

Private Function IsStandardConfigToken(ByVal s As String) As Boolean
    Dim u As String
    u = UCase$(Trim$(s))
    Select Case u
        Case "X", "1", "Y", "YES", "TRUE", "是", "有", "√", ChrW$(&H2714), "●", "○", "★", "■", "▲", "◆", "*", "+", _
             "0", "-", "N", "NO", "FALSE", "无", "×"
            IsStandardConfigToken = True
        Case Else
            IsStandardConfigToken = False
    End Select
End Function

Private Function IsCoreCol(ByVal c As Long, ByRef m As TemplateMap) As Boolean
    IsCoreCol = (c = m.ColCir Or c = m.ColColor Or c = m.ColGage Or _
                 c = m.ColPos1 Or c = m.ColCav1 Or c = m.ColPos2 Or c = m.ColCav2 Or _
                 c = m.ColWp1 Or c = m.ColWp2 Or c = m.ColCfgText)
End Function

Private Function MaxColOf(ByRef m As TemplateMap) As Long
    MaxColOf = Application.WorksheetFunction.Max(m.ColCir, m.ColColor, m.ColGage, m.ColPos1, m.ColCav1, m.ColPos2, m.ColCav2, m.ColWp1, m.ColWp2, m.ColCfgText)
End Function

Private Function GetTrueLastRow(ByVal ws As Worksheet, ByVal c1 As Long, ByVal c2 As Long, ByVal c3 As Long) As Long
    Dim rMax As Long, rTmp As Long
    rMax = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    rTmp = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row: If rTmp > rMax Then rMax = rTmp
    If c1 > 0 Then rTmp = ws.Cells(ws.Rows.Count, c1).End(xlUp).Row: If rTmp > rMax Then rMax = rTmp
    If c2 > 0 Then rTmp = ws.Cells(ws.Rows.Count, c2).End(xlUp).Row: If rTmp > rMax Then rMax = rTmp
    If c3 > 0 Then rTmp = ws.Cells(ws.Rows.Count, c3).End(xlUp).Row: If rTmp > rMax Then rMax = rTmp
    GetTrueLastRow = rMax
End Function

Private Function GetTrueLastCol(ByVal ws As Worksheet, ByVal hdrRow As Long, ByRef m As TemplateMap) As Long
    Dim cMax As Long, cTmp As Long
    cMax = ws.Cells(hdrRow, ws.Columns.Count).End(xlToLeft).Column
    If hdrRow > 1 Then
        cTmp = ws.Cells(hdrRow - 1, ws.Columns.Count).End(xlToLeft).Column
        If cTmp > cMax Then cMax = cTmp
    End If
    If m.CfgHeaderRow > 0 Then
        cTmp = ws.Cells(m.CfgHeaderRow, ws.Columns.Count).End(xlToLeft).Column
        If cTmp > cMax Then cMax = cTmp
    End If
    cTmp = MaxColOf(m)
    If cTmp > cMax Then cMax = cTmp
    If m.CfgEndCol > cMax Then cMax = m.CfgEndCol
    If m.CfgStartCol > cMax Then cMax = m.CfgStartCol
    GetTrueLastCol = cMax
End Function

Private Function BuildHeaderDiagnostic(ByVal ws As Worksheet) As String
    Dim r As Long, c As Long, maxC As Long
    Dim res As String, lineTxt As String, v As String
    res = ""
    For r = 1 To 6
        maxC = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If maxC > 20 Then maxC = 20
        lineTxt = ""
        For c = 1 To maxC
            v = Trim$(SafeVal(ws.Cells(r, c).Value2))
            If v <> "" Then
                v = Replace$(Replace$(v, vbCr, ""), vbLf, " ")
                If Len(v) > 12 Then v = Left$(v, 12) & ".."
                lineTxt = lineTxt & ColIdxToLetter(c) & ":" & v & " | "
            End If
        Next c
        If lineTxt <> "" Then
            res = res & "第" & r & "行: " & Left$(lineTxt, Len(lineTxt) - 3) & vbCrLf
        End If
    Next r
    BuildHeaderDiagnostic = res
End Function

Private Function ColIdxToLetter(ByVal colNum As Long) As String
    Dim s As String
    s = ""
    Do While colNum > 0
        colNum = colNum - 1
        s = Chr$((colNum Mod 26) + 65) & s
        colNum = colNum \ 26
    Loop
    ColIdxToLetter = s
End Function

' ==============================================================================
' 核心单配置处理算法（纯内存，零工作表排序开销）
' ==============================================================================
Private Function ExtractConfigWires(ByRef dataArr As Variant, ByVal lastRow As Long, ByVal cfgCol As Long, ByVal singleMode As Boolean, ByRef wires() As WireRec) As Long
    Dim r As Long, cnt As Long
    Dim includeRow As Boolean
    ReDim wires(1 To lastRow)
    cnt = 0
    
    For r = 2 To lastRow
        If singleMode Then
            includeRow = (Trim$(SafeVal(dataArr(r, 1))) <> "" Or _
                          (Trim$(SafeVal(dataArr(r, 4))) <> "" And Trim$(SafeVal(dataArr(r, 6))) <> ""))
        Else
            includeRow = IsConfigActive(dataArr(r, cfgCol))
        End If
        
        If includeRow Then
            cnt = cnt + 1
            With wires(cnt)
                .Circuit = Trim$(SafeVal(dataArr(r, 1)))
                .Color = Trim$(SafeVal(dataArr(r, 2)))
                .Gage = dataArr(r, 3)
                .Pos1 = Trim$(SafeVal(dataArr(r, 4)))
                .Cav1 = Trim$(SafeVal(dataArr(r, 5)))
                .Pos2 = Trim$(SafeVal(dataArr(r, 6)))
                .Cav2 = Trim$(SafeVal(dataArr(r, 7)))
                .OrigIdx = cnt
            End With
        End If
    Next r
    
    If cnt > 0 Then
        ReDim Preserve wires(1 To cnt)
    End If
    ExtractConfigWires = cnt
End Function

Private Sub ProcessSingleConfig(ByRef wires() As WireRec, ByVal n As Long, ByVal sealDict As Object, ByVal compatV3 As Boolean, _
                                ByRef cntNonSonic As Long, ByRef cntSonic As Long, ByRef cntChains As Long, ByRef cntSeal As Long)
    Dim i As Long
    Dim isL As Boolean, isR As Boolean
    Dim dicFreq As Object
    Set dicFreq = CreateObject("Scripting.Dictionary")
    dicFreq.CompareMode = vbTextCompare
    
    ' 并查集父节点字典（仅用于连超焊点）
    Dim ufParent As Object
    Set ufParent = CreateObject("Scripting.Dictionary")
    ufParent.CompareMode = vbTextCompare
    
    cntNonSonic = 0
    cntSonic = 0
    cntSeal = 0
    
    ' 第 1 遍：分类 + 统计频次 + 构建连超并查集
    For i = 1 To n
        isL = IsSonicCav(wires(i).Cav1)
        isR = IsSonicCav(wires(i).Cav2)
        wires(i).IsSonic = (isL Or isR)
        wires(i).IsChained = (isL And isR)
        
        If wires(i).IsSonic Then
            cntSonic = cntSonic + 1
        Else
            cntNonSonic = cntNonSonic + 1
        End If
        
        IncDict dicFreq, wires(i).Pos1, 1
        IncDict dicFreq, wires(i).Pos2, 1
        If compatV3 And (Not wires(i).IsSonic) Then
            IncDict dicFreq, wires(i).Pos1, 1
            IncDict dicFreq, wires(i).Pos2, 1
        End If
        
        If wires(i).IsChained Then
            UFUnion ufParent, wires(i).Pos1, wires(i).Pos2
        End If
    Next i
    
    ' 给并查集各连通分量分配稳定的排序编号（按根节点字典序）
    Dim rootList() As String
    Dim rootDict As Object
    Set rootDict = CreateObject("Scripting.Dictionary")
    rootDict.CompareMode = vbTextCompare
    
    Dim key As Variant, rt As String
    For Each key In ufParent.Keys
        rt = UFFind(ufParent, CStr(key))
        If Not rootDict.Exists(rt) Then
            rootDict(rt) = 1
        End If
    Next key
    
    cntChains = rootDict.Count
    Dim rootRank As Object
    Set rootRank = CreateObject("Scripting.Dictionary")
    rootRank.CompareMode = vbTextCompare
    
    If cntChains > 0 Then
        ReDim rootList(1 To cntChains)
        i = 0
        For Each key In rootDict.Keys
            i = i + 1
            rootList(i) = CStr(key)
        Next key
        QuickSortStrings rootList, 1, cntChains
        For i = 1 To cntChains
            rootRank(rootList(i)) = Format$(i, "00000")
        Next i
    End If
    
    ' 第 2 遍：方向归一化 + 填充排序键与分组键
    Dim f1 As Long, f2 As Long
    Dim doSwap As Boolean
    Dim tmpS As String
    
    For i = 1 To n
        With wires(i)
            If Not .IsSonic Then
                f1 = dicFreq(.Pos1)
                f2 = dicFreq(.Pos2)
                If compatV3 Then
                    doSwap = (f1 >= f2)
                Else
                    If f1 > f2 Then
                        doSwap = True
                    ElseIf f1 = f2 Then
                        doSwap = (StrComp(.Pos1, .Pos2, vbTextCompare) > 0)
                    Else
                        doSwap = False
                    End If
                End If
                
                If doSwap Then
                    tmpS = .Pos1: .Pos1 = .Pos2: .Pos2 = tmpS
                    tmpS = .Cav1: .Cav1 = .Cav2: .Cav2 = tmpS
                End If
                
                .SortK1 = 0
                .SortK2 = .Pos2
                .SortK3 = .Pos1
                .SortK4 = .Cav1
                .SortK5 = .Circuit
                .GroupKey = .Pos2 & "|" & .Pos1
            Else
                isL = IsSonicCav(.Cav1)
                isR = IsSonicCav(.Cav2)
                If isL And (Not isR) Then
                    tmpS = .Pos1: .Pos1 = .Pos2: .Pos2 = tmpS
                    tmpS = .Cav1: .Cav1 = .Cav2: .Cav2 = tmpS
                ElseIf isL And isR Then
                    If StrComp(.Pos1, .Pos2, vbTextCompare) > 0 Then
                        tmpS = .Pos1: .Pos1 = .Pos2: .Pos2 = tmpS
                        tmpS = .Cav1: .Cav1 = .Cav2: .Cav2 = tmpS
                    End If
                End If
                
                .SortK1 = 1
                If ufParent.Exists(.Pos2) Then
                    rt = UFFind(ufParent, .Pos2)
                    .SortK2 = "0_" & CStr(rootRank(rt))
                    .GroupKey = "CHAIN_" & rt
                Else
                    .SortK2 = "1_" & .Pos2
                    .GroupKey = "SINGLE_" & .Pos2
                End If
                .SortK3 = ""
                .SortK4 = .Cav1
                .SortK5 = .Pos1 & "|" & .Circuit
            End If
            
            If sealDict.Exists(.Pos1) Or sealDict.Exists(.Pos2) Then
                cntSeal = cntSeal + 1
            End If
        End With
    Next i
    
    ' 第 3 遍：内存快速排序
    If n > 1 Then
        QuickSortWires wires, 1, n
    End If
End Sub

Private Function BuildPrintTitle(ByVal projName As String, ByVal carFamily As String, ByVal cfgName As String) As String
    Dim parts As String
    Dim p As String, f As String, c As String
    p = Trim$(Replace$(Replace$(projName, vbCr, ""), vbLf, " "))
    f = Trim$(Replace$(Replace$(carFamily, vbCr, ""), vbLf, " "))
    c = Trim$(Replace$(Replace$(cfgName, vbCr, ""), vbLf, " "))
    parts = ""
    If p <> "" Then parts = p
    If f <> "" Then
        If parts <> "" Then parts = parts & "-" & f Else parts = f
    End If
    If c <> "" Then
        If parts <> "" Then parts = parts & "-" & c Else parts = c
    End If
    If parts <> "" Then
        BuildPrintTitle = parts & "-导通检验表"
    Else
        BuildPrintTitle = "导通检验表"
    End If
End Function

' ------------------------------------------------------------------------------
' 写入单个配置的结果 Sheet（含隔行/隔组灰白填色、边框、密封件标记、中文线色、打印标题）
' ------------------------------------------------------------------------------
Private Sub WriteOutputSheet(ByVal ws As Worksheet, ByRef wires() As WireRec, ByVal n As Long, ByVal sealDict As Object, ByVal colorDict As Object, ByVal translateColor As Boolean, ByVal printTitle As String)
    ws.Cells.Clear
    
    Dim outArr() As Variant
    ReDim outArr(1 To n + 1, 1 To 8)
    
    outArr(1, 1) = "回路号"
    outArr(1, 2) = "线色"
    outArr(1, 3) = "线径"
    outArr(1, 4) = "防水接插件"
    outArr(1, 5) = "左标号"
    outArr(1, 6) = "左孔位"
    outArr(1, 7) = "右标号"
    outArr(1, 8) = "右孔位"
    
    Dim i As Long
    For i = 1 To n
        With wires(i)
            outArr(i + 1, 1) = .Circuit
            If translateColor And colorDict.Count > 0 Then
                outArr(i + 1, 2) = TranslateWireColor(.Color, colorDict)
            Else
                outArr(i + 1, 2) = .Color
            End If
            outArr(i + 1, 3) = .Gage
            If sealDict.Exists(.Pos1) Or sealDict.Exists(.Pos2) Then
                outArr(i + 1, 4) = "Y"
            Else
                outArr(i + 1, 4) = ""
            End If
            outArr(i + 1, 5) = .Pos1
            outArr(i + 1, 6) = .Cav1
            outArr(i + 1, 7) = .Pos2
            outArr(i + 1, 8) = .Cav2
        End With
    Next i
    
    ws.Range(ws.Cells(1, 1), ws.Cells(n + 1, 2)).NumberFormat = "@"
    ws.Range(ws.Cells(1, 4), ws.Cells(n + 1, 8)).NumberFormat = "@"
    ws.Range(ws.Cells(1, 1), ws.Cells(n + 1, 8)).Value = outArr
    
    ' 视觉灰白填色：普通回路隔行灰白，焊点回路按组灰白（首组与末条普通回路反色）
    Dim shadedRng As Range
    Dim batchRng As Range
    Dim batchCnt As Long
    Dim rowIdx As Long
    Dim lastShaded As Boolean
    Dim sonicShaded As Boolean
    Dim curShaded As Boolean
    Dim prevGrp As String
    Dim inSonic As Boolean
    
    lastShaded = False
    sonicShaded = False
    inSonic = False
    prevGrp = ""
    batchCnt = 0
    
    For i = 1 To n
        rowIdx = i + 1
        If Not wires(i).IsSonic Then
            curShaded = ((rowIdx Mod 2) = 1)
            lastShaded = curShaded
        Else
            If Not inSonic Then
                inSonic = True
                prevGrp = wires(i).GroupKey
                sonicShaded = Not lastShaded
            ElseIf wires(i).GroupKey <> prevGrp Then
                prevGrp = wires(i).GroupKey
                sonicShaded = Not sonicShaded
            End If
            curShaded = sonicShaded
        End If
        If curShaded Then
            AddRowToBatch ws, rowIdx, batchRng, batchCnt, shadedRng
        End If
    Next i
    
    If Not batchRng Is Nothing Then
        If shadedRng Is Nothing Then
            Set shadedRng = batchRng
        Else
            Set shadedRng = Application.Union(shadedRng, batchRng)
        End If
    End If
    If Not shadedRng Is Nothing Then
        shadedRng.Interior.ColorIndex = 15
    End If
    
    With ws.Range(ws.Cells(1, 1), ws.Cells(1, 8))
        .Font.Bold = True
        .Interior.Color = RGB(217, 225, 242)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
    ws.Rows(1).RowHeight = 23
    
    With ws.Range(ws.Cells(1, 1), ws.Cells(n + 1, 8))
        .Borders.LineStyle = xlContinuous
        .Font.Name = "微软雅黑"
        .Font.Size = 10
        .VerticalAlignment = xlCenter
    End With
    If n > 0 Then
        ws.Range("B2:D" & (n + 1)).HorizontalAlignment = xlCenter
        ws.Range("F2:F" & (n + 1)).HorizontalAlignment = xlCenter
        ws.Range("H2:H" & (n + 1)).HorizontalAlignment = xlCenter
        ws.Rows("2:" & (n + 1)).RowHeight = 19
    End If
    ws.Range("A1:H" & (n + 1)).AutoFilter
    ws.Columns("A:H").AutoFit
    
    ' 预留筛选箭头余量，避免表头文字被下拉按钮遮挡（适合打印与现场核对）
    Dim colIdx As Long, minW As Double
    Dim minWidths As Variant
    minWidths = Array(13, 11, 10, 15, 15, 10, 15, 10)
    For colIdx = 1 To 8
        minW = CDbl(minWidths(colIdx - 1))
        If ws.Columns(colIdx).ColumnWidth + 2.5 > minW Then
            ws.Columns(colIdx).ColumnWidth = ws.Columns(colIdx).ColumnWidth + 2.5
        Else
            ws.Columns(colIdx).ColumnWidth = minW
        End If
    Next colIdx
    
    ' 打印版式预设：横向自动缩至1页宽、每页自动重复首行中文表头、页眉页脚
    On Error Resume Next
    With ws.PageSetup
        .PrintTitleRows = "$1:$1"
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
        ' 注意：&12 后必须加空格，否则当表名/项目名以数字开头（如 1001001A）会被解析成超大字号黑字遮挡表格！
        .CenterHeader = "&""微软雅黑,Bold""&12 " & Replace$(printTitle, "&", "&&")
        .LeftFooter = "&""微软雅黑""&9打印日期：&D"
        .RightFooter = "&""微软雅黑""&9第 &P 页 / 共 &N 页"
        .HeaderMargin = Application.InchesToPoints(0.28)
        .FooterMargin = Application.InchesToPoints(0.25)
        .LeftMargin = Application.InchesToPoints(0.35)
        .RightMargin = Application.InchesToPoints(0.35)
        .TopMargin = Application.InchesToPoints(0.75)
        .BottomMargin = Application.InchesToPoints(0.55)
    End With
    On Error GoTo 0
End Sub

Private Sub AddRowToBatch(ByVal ws As Worksheet, ByVal rowIdx As Long, ByRef batchRng As Range, ByRef batchCnt As Long, ByRef totalRng As Range)
    Dim r As Range
    Set r = ws.Range(ws.Cells(rowIdx, 1), ws.Cells(rowIdx, 8))
    If batchRng Is Nothing Then
        Set batchRng = r
    Else
        Set batchRng = Application.Union(batchRng, r)
    End If
    batchCnt = batchCnt + 1
    If batchCnt >= 40 Then
        If totalRng Is Nothing Then
            Set totalRng = batchRng
        Else
            Set totalRng = Application.Union(totalRng, batchRng)
        End If
        Set batchRng = Nothing
        batchCnt = 0
    End If
End Sub

' ==============================================================================
' 并查集（Union-Find）与排序算法
' ==============================================================================
Private Function UFFind(ByVal parentDict As Object, ByVal x As String) As String
    If Not parentDict.Exists(x) Then
        parentDict(x) = x
        UFFind = x
        Exit Function
    End If
    Dim root As String
    root = x
    Do While CStr(parentDict(root)) <> root
        root = CStr(parentDict(root))
    Loop
    Dim curr As String, nxt As String
    curr = x
    Do While CStr(parentDict(curr)) <> root
        nxt = CStr(parentDict(curr))
        parentDict(curr) = root
        curr = nxt
    Loop
    UFFind = root
End Function

Private Sub UFUnion(ByVal parentDict As Object, ByVal a As String, ByVal b As String)
    If a = "" Or b = "" Then Exit Sub
    Dim ra As String, rb As String
    ra = UFFind(parentDict, a)
    rb = UFFind(parentDict, b)
    If ra = rb Then Exit Sub
    If StrComp(ra, rb, vbTextCompare) <= 0 Then
        parentDict(rb) = ra
    Else
        parentDict(ra) = rb
    End If
End Sub

Private Function CompareWire(ByRef a As WireRec, ByRef b As WireRec) As Long
    If a.SortK1 <> b.SortK1 Then
        CompareWire = IIf(a.SortK1 < b.SortK1, -1, 1)
        Exit Function
    End If
    Dim cmp As Long
    cmp = StrComp(a.SortK2, b.SortK2, vbTextCompare)
    If cmp <> 0 Then CompareWire = cmp: Exit Function
    
    cmp = StrComp(a.SortK3, b.SortK3, vbTextCompare)
    If cmp <> 0 Then CompareWire = cmp: Exit Function
    
    cmp = CompareCav(a.SortK4, b.SortK4)
    If cmp <> 0 Then CompareWire = cmp: Exit Function
    
    cmp = StrComp(a.SortK5, b.SortK5, vbTextCompare)
    If cmp <> 0 Then CompareWire = cmp: Exit Function
    
    CompareWire = IIf(a.OrigIdx < b.OrigIdx, -1, IIf(a.OrigIdx > b.OrigIdx, 1, 0))
End Function

Private Function CompareCav(ByVal a As String, ByVal b As String) As Long
    Dim na As Boolean, nb As Boolean
    na = IsPureNumber(a)
    nb = IsPureNumber(b)
    If na And nb Then
        Dim va As Double, vb As Double
        va = CDbl(a): vb = CDbl(b)
        If va < vb Then
            CompareCav = -1
        ElseIf va > vb Then
            CompareCav = 1
        Else
            CompareCav = StrComp(a, b, vbTextCompare)
        End If
    ElseIf na And (Not nb) Then
        CompareCav = -1
    ElseIf (Not na) And nb Then
        CompareCav = 1
    Else
        CompareCav = StrComp(a, b, vbTextCompare)
    End If
End Function

Private Function IsPureNumber(ByVal s As String) As Boolean
    If s = "" Then IsPureNumber = False: Exit Function
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then
            IsPureNumber = False
            Exit Function
        End If
    Next i
    IsPureNumber = True
End Function

Private Sub QuickSortWires(ByRef arr() As WireRec, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long
    Dim pivot As WireRec, tmp As WireRec
    i = lo: j = hi
    pivot = arr((lo + hi) \ 2)
    Do While i <= j
        Do While CompareWire(arr(i), pivot) < 0: i = i + 1: Loop
        Do While CompareWire(arr(j), pivot) > 0: j = j - 1: Loop
        If i <= j Then
            tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSortWires arr, lo, j
    If i < hi Then QuickSortWires arr, i, hi
End Sub

Private Sub QuickSortStrings(ByRef arr() As String, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long
    Dim pivot As String, tmp As String
    i = lo: j = hi
    pivot = arr((lo + hi) \ 2)
    Do While i <= j
        Do While StrComp(arr(i), pivot, vbTextCompare) < 0: i = i + 1: Loop
        Do While StrComp(arr(j), pivot, vbTextCompare) > 0: j = j - 1: Loop
        If i <= j Then
            tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QuickSortStrings arr, lo, j
    If i < hi Then QuickSortStrings arr, i, hi
End Sub

' ==============================================================================
' 辅助工具函数
' ==============================================================================
Private Function IsSonicCav(ByVal cav As String) As Boolean
    Dim u As String
    u = UCase$(Trim$(cav))
    IsSonicCav = (u = "L" Or u = "R")
End Function

Private Function IsConfigActive(ByVal v As Variant) As Boolean
    If IsError(v) Or IsEmpty(v) Then IsConfigActive = False: Exit Function
    Dim s As String
    s = UCase$(Trim$(CStr(v)))
    If s = "" Or s = "0" Or s = "-" Or s = "N" Or s = "NO" Or s = "FALSE" Or s = "无" Or s = "×" Then
        IsConfigActive = False
    Else
        IsConfigActive = True
    End If
End Function

Private Function IsValidWaterproof(ByVal s As String) As Boolean
    Dim u As String
    u = UCase$(Trim$(s))
    IsValidWaterproof = (u <> "" And u <> "-" And u <> "/" And u <> "无" And u <> "N/A" And u <> "NONE")
End Function

Private Function SafeVal(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then
        SafeVal = ""
    Else
        SafeVal = CStr(v)
    End If
End Function

Private Function NormalizeHeader(ByVal s As String) As String
    s = Replace$(s, " ", "")
    s = Replace$(s, Chr$(160), "")
    s = Replace$(s, ChrW$(&H3000), "")
    s = Replace$(s, vbCr, "")
    s = Replace$(s, vbLf, "")
    s = Replace$(s, vbTab, "")
    s = Replace$(s, "_", "")
    s = Replace$(s, "-", "")
    s = Replace$(s, ":", "")
    s = Replace$(s, "：", "")
    s = Replace$(s, "(", "")
    s = Replace$(s, ")", "")
    s = Replace$(s, "（", "")
    s = Replace$(s, "）", "")
    NormalizeHeader = LCase$(Trim$(s))
End Function

Private Sub IncDict(ByVal d As Object, ByVal key As String, ByVal delta As Long)
    If d.Exists(key) Then
        d(key) = CLng(d(key)) + delta
    Else
        d(key) = delta
    End If
End Sub

Private Sub LoadSealDict(ByVal wsSeal As Worksheet, ByVal sealDict As Object)
    Dim lastR As Long, r As Long
    Dim s As String
    lastR = wsSeal.Cells(wsSeal.Rows.Count, 1).End(xlUp).Row
    For r = 1 To lastR
        s = Trim$(SafeVal(wsSeal.Cells(r, 1).Value2))
        If s <> "" And LCase$(s) <> "seal_connector" And s <> "密封塑件" Then
            sealDict(s) = 1
        End If
    Next r
End Sub

Private Sub LoadColorDict(ByVal wb As Workbook, ByVal colorDict As Object)
    Dim wsColor As Worksheet
    On Error Resume Next
    Set wsColor = wb.Worksheets(SH_COLOR)
    On Error GoTo 0
    If wsColor Is Nothing Then Exit Sub
    
    Dim lastR As Long, r As Long
    Dim k As String, v As String
    lastR = wsColor.Cells(wsColor.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastR
        k = Trim$(SafeVal(wsColor.Cells(r, 1).Value2))
        v = Trim$(SafeVal(wsColor.Cells(r, 2).Value2))
        If k <> "" And v <> "" Then
            colorDict(k) = v
        End If
    Next r
End Sub

Private Function TranslateWireColor(ByVal rawColor As String, ByVal colorDict As Object) As String
    Dim s As String
    s = Trim$(rawColor)
    If s = "" Then
        TranslateWireColor = ""
        Exit Function
    End If
    If colorDict.Exists(s) Then
        TranslateWireColor = CStr(colorDict(s))
        Exit Function
    End If
    If InStr(1, s, "/", vbBinaryCompare) > 0 Then
        Dim parts() As String
        Dim i As Long
        Dim seg As String
        parts = Split(s, "/")
        For i = LBound(parts) To UBound(parts)
            seg = Trim$(parts(i))
            If colorDict.Exists(seg) Then
                parts(i) = CStr(colorDict(seg))
            End If
        Next i
        TranslateWireColor = Join(parts, "/")
        Exit Function
    End If
    ' 兼容其他主机厂用 "-" 或 "+" 分隔的双色线（仅当所有分段均命中颜色表时才翻译，避免误改线种名）
    Dim sep As String
    If InStr(1, s, "-", vbBinaryCompare) > 0 Then
        sep = "-"
    ElseIf InStr(1, s, "+", vbBinaryCompare) > 0 Then
        sep = "+"
    Else
        sep = ""
    End If
    If sep <> "" Then
        Dim p2() As String
        Dim j As Long, allHit As Boolean, sg As String
        p2 = Split(s, sep)
        allHit = (UBound(p2) >= 1)
        For j = LBound(p2) To UBound(p2)
            sg = Trim$(p2(j))
            If sg = "" Or (Not colorDict.Exists(sg)) Then
                allHit = False
                Exit For
            End If
            p2(j) = CStr(colorDict(sg))
        Next j
        If allHit Then
            TranslateWireColor = Join(p2, "/")
            Exit Function
        End If
    End If
    TranslateWireColor = s
End Function

Private Sub WriteSealDict(ByVal wsSeal As Worksheet, ByVal sealDict As Object)
    Dim cnt As Long, i As Long
    cnt = sealDict.Count
    If cnt = 0 Then Exit Sub
    Dim arr() As String
    ReDim arr(1 To cnt)
    Dim k As Variant
    i = 0
    For Each k In sealDict.Keys
        i = i + 1
        arr(i) = CStr(k)
    Next k
    QuickSortStrings arr, 1, cnt
    
    Dim outA() As Variant
    ReDim outA(1 To cnt + 1, 1 To 1)
    outA(1, 1) = "Seal_Connector"
    For i = 1 To cnt
        outA(i + 1, 1) = arr(i)
    Next i
    wsSeal.Cells.Clear
    wsSeal.Range("A1:A" & (cnt + 1)).NumberFormat = "@"
    wsSeal.Range("A1:A" & (cnt + 1)).Value = outA
    wsSeal.Range("A1").Font.Bold = True
    wsSeal.Range("A1").Interior.Color = RGB(217, 225, 242)
    wsSeal.Columns("A").AutoFit
End Sub

Private Function GetLastUsedRow(ByVal ws As Worksheet, ByVal checkCols As Long) As Long
    Dim c As Long, r As Long, maxR As Long
    maxR = 1
    For c = 1 To checkCols
        r = ws.Cells(ws.Rows.Count, c).End(xlUp).Row
        If r > maxR Then maxR = r
    Next c
    GetLastUsedRow = maxR
End Function

Private Function SanitizeSheetName(ByVal rawName As String) As String
    Dim s As String
    s = rawName
    s = Replace$(s, vbCrLf, "_")
    s = Replace$(s, vbCr, "_")
    s = Replace$(s, vbLf, "_")
    s = Replace$(s, vbTab, "_")
    s = Trim$(s)
    s = Replace$(s, "\", "_")
    s = Replace$(s, "/", "_")
    s = Replace$(s, "?", "_")
    s = Replace$(s, "*", "_")
    s = Replace$(s, "[", "(")
    s = Replace$(s, "]", ")")
    s = Replace$(s, ":", "_")
    Do While InStr(1, s, "__", vbBinaryCompare) > 0
        s = Replace$(s, "__", "_")
    Loop
    Do While Len(s) > 0 And (Left$(s, 1) = "'" Or Left$(s, 1) = "_")
        s = Mid$(s, 2)
    Loop
    Do While Len(s) > 0 And (Right$(s, 1) = "'" Or Right$(s, 1) = "_")
        s = Left$(s, Len(s) - 1)
    Loop
    s = Trim$(s)
    If s = "" Then s = "Config"
    If Len(s) > 31 Then s = Left$(s, 31)
    Do While Len(s) > 0 And Right$(s, 1) = "'"
        s = Left$(s, Len(s) - 1)
    Loop
    If s = "" Then s = "Config"
    If s = SH_DASH Or s = SH_INPUT Or s = SH_SEAL Or s = SH_COLOR Or s = SH_LOG Then
        s = Left$("OUT_" & s, 31)
    End If
    SanitizeSheetName = s
End Function

Private Function MakeUniqueSheetName(ByVal baseName As String, ByVal usedNames As Object) As String
    Dim s As String, idx As Long, suf As String
    s = baseName
    idx = 2
    Do While usedNames.Exists(s)
        suf = "_" & CStr(idx)
        s = Left$(baseName, 31 - Len(suf)) & suf
        idx = idx + 1
    Loop
    usedNames(s) = 1
    MakeUniqueSheetName = s
End Function

Private Function SanitizeFileName(ByVal rawName As String) As String
    Dim s As String
    s = SanitizeSheetName(rawName)
    s = Replace$(s, "<", "_")
    s = Replace$(s, ">", "_")
    s = Replace$(s, "|", "_")
    s = Replace$(s, """", "_")
    SanitizeFileName = s
End Function

Private Function RecreateSheet(ByVal wb As Workbook, ByVal shName As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(shName)
    On Error GoTo 0
    If Not ws Is Nothing Then
        ws.Delete
    End If
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = shName
    Set RecreateSheet = ws
End Function

Private Sub EnsureFolder(ByVal folderPath As String)
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Dim cleanPath As String
    cleanPath = Trim$(folderPath)
    Do While Len(cleanPath) > 3 And Right$(cleanPath, 1) = "\"
        cleanPath = Left$(cleanPath, Len(cleanPath) - 1)
    Loop
    If cleanPath = "" Then Exit Sub
    If fso.FolderExists(cleanPath) Then Exit Sub
    Dim parentPath As String
    parentPath = fso.GetParentFolderName(cleanPath)
    If parentPath <> "" And (Not fso.FolderExists(parentPath)) Then
        EnsureFolder parentPath
    End If
    fso.CreateFolder cleanPath
End Sub

Private Sub RestoreApp(ByVal prevScreen As Boolean, ByVal prevCalc As XlCalculation, ByVal prevEvents As Boolean, ByVal prevAlerts As Boolean)
    Application.DisplayAlerts = prevAlerts
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc
    Application.ScreenUpdating = prevScreen
End Sub
