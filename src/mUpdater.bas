Attribute VB_Name = "mUpdater"
' Harness Continuity Inspection Table - Pure-VBA Online Updater Module (V4.7)
' Secondary-Development Project based on V3.0 single-config continuity baseline
' Copyright (C) 2026 a850395344 / yangchenzhao1
' Licensed under the GNU General Public License v3.0 (GPL-3.0)
' See LICENSE file in the project root for full license text.
Option Explicit

' ==============================================================================
' 在线更新模块（纯 VBA、零外部依赖、Excel / WPS 双兼容）
' 设计原则：
'   1. 仅手动触发：只在用户点击【检查更新】时联网，打开工作簿绝不静默联网
'   2. 双代码托管源：Gitee 优先、GitHub 兜底（附时间戳防 CDN 缓存）
'   3. 旁路下载：不覆盖当前已打开的 .xlsm，校验通过后提示打开新版
'   4. 零高危接口：不访问 VBProject、不调用 WScript.Shell
'   5. 失败可兜底：异常时清理临时文件并可跳转 Release 页面手动下载
' ==============================================================================

Private Const UPD_MANIFEST_GITEE As String = "https://gitee.com/yangchenzhao1/Harness-Continuity-Inspection-Table/raw/main/latest.json"
Private Const UPD_MANIFEST_GITHUB As String = "https://raw.githubusercontent.com/a850395344/Harness-Continuity-Inspection-Table/main/latest.json"
Private Const UPD_RELEASE_GITEE As String = "https://gitee.com/yangchenzhao1/Harness-Continuity-Inspection-Table/releases"
Private Const UPD_RELEASE_GITHUB As String = "https://github.com/a850395344/Harness-Continuity-Inspection-Table/releases"
Private Const UPD_DEFAULT_MIN_BYTES As Long = 80000

' 按钮入口（无参数，供操作台表单按钮与 Alt+F8 调用）
Public Sub 检查更新()
    UPD_CheckForUpdates False
End Sub

Public Sub HC_CheckUpdate()
    UPD_CheckForUpdates False
End Sub

' 主更新入口（支持 silent 静默参数与 override URL 供自动化/COM 闭环测试）
Public Function UPD_CheckForUpdates(Optional ByVal silent As Boolean = False, _
                                    Optional ByVal manifestOverrideUrl As String = "", _
                                    Optional ByVal targetFolderOverride As String = "", _
                                    Optional ByVal autoOpen As Boolean = False, _
                                    Optional ByVal allowBrowser As Boolean = True) As String
    Dim tempPath As String
    tempPath = ""
    On Error GoTo ErrHandler

    Dim curVer As String
    curVer = CFG_MACRO_VERSION

    ' 1. 拉取版本清单 latest.json（Gitee 优先，GitHub 兜底）
    Dim jsonText As String
    Dim httpErr As String
    Dim err1 As String, err2 As String
    Dim got404 As Boolean, got404_2 As Boolean
    jsonText = ""
    httpErr = ""
    err1 = "": err2 = ""
    got404 = False: got404_2 = False

    Dim ts As String
    ts = CStr(CLng(Timer * 100)) & "_" & Format$(Now, "yyyymmddhhnnss")

    If Trim$(manifestOverrideUrl) <> "" Then
        jsonText = UPD_FetchManifest(manifestOverrideUrl, ts, err1, got404)
        If err1 <> "" Then UPD_AppendErr httpErr, "清单源", err1
    Else
        jsonText = UPD_FetchManifest(UPD_MANIFEST_GITEE, ts, err1, got404)
        If jsonText = "" Then
            If err1 <> "" Then UPD_AppendErr httpErr, "Gitee", err1
            jsonText = UPD_FetchManifest(UPD_MANIFEST_GITHUB, ts, err2, got404_2)
            If jsonText = "" Then
                If err2 <> "" Then UPD_AppendErr httpErr, "GitHub", err2
                If got404_2 Then got404 = True
            End If
        End If
    End If

    If Trim$(jsonText) = "" Then
        Dim failMsg As String
        failMsg = "检查更新失败，无法获取版本清单 latest.json。"
        If got404 Then
            failMsg = failMsg & vbCrLf & "提示：检测到 HTTP 404，远端可能尚未提交 latest.json。"
        End If
        If httpErr <> "" Then
            failMsg = failMsg & vbCrLf & "详细信息：" & httpErr
        End If
        If Not silent Then
            If allowBrowser Then
                If MsgBox(failMsg & vbCrLf & vbCrLf & "是否打开 Release 发布页手动检查最新版本？", vbQuestion + vbYesNo, "检查更新") = vbYes Then
                    UPD_OpenReleasePage UPD_RELEASE_GITEE, UPD_RELEASE_GITHUB
                End If
            Else
                MsgBox failMsg, vbExclamation, "检查更新"
            End If
        End If
        UPD_CheckForUpdates = "ERROR:" & httpErr
        Exit Function
    End If

    ' 2. 解析顶层 JSON 清单字段（不会误匹配 summary 正文内出现的同名字符串）
    Dim latestVer As String
    Dim relDate As String
    Dim summary As String
    Dim dlGitee As String
    Dim dlGithub As String
    Dim relPageGitee As String
    Dim relPageGithub As String
    Dim minBytes As Long

    latestVer = Trim$(UPD_JsonStr(jsonText, "macro_version"))
    If latestVer = "" Then latestVer = Trim$(UPD_JsonStr(jsonText, "version"))
    relDate = Trim$(UPD_JsonStr(jsonText, "release_date"))
    summary = Trim$(UPD_JsonStr(jsonText, "summary"))
    dlGitee = Trim$(UPD_JsonStr(jsonText, "download_gitee"))
    dlGithub = Trim$(UPD_JsonStr(jsonText, "download_github"))
    relPageGitee = Trim$(UPD_JsonStr(jsonText, "release_page_gitee"))
    relPageGithub = Trim$(UPD_JsonStr(jsonText, "release_page_github"))
    minBytes = UPD_JsonLong(jsonText, "min_bytes")
    If minBytes <= 0 Then minBytes = UPD_DEFAULT_MIN_BYTES
    If relPageGitee = "" Then relPageGitee = UPD_RELEASE_GITEE
    If relPageGithub = "" Then relPageGithub = UPD_RELEASE_GITHUB

    If latestVer = "" Then
        If Not silent Then MsgBox "版本清单格式异常：缺少 macro_version 字段。", vbExclamation, "检查更新"
        UPD_CheckForUpdates = "ERROR:INVALID_MANIFEST"
        Exit Function
    End If

    ' 3. 比较版本号
    If UPD_CompareVersions(latestVer, curVer) <= 0 Then
        If Not silent Then
            MsgBox "当前已是最新版本！" & vbCrLf & vbCrLf & _
                   "当前版本：V" & curVer & vbCrLf & _
                   "远端版本：V" & latestVer, vbInformation, "检查更新"
        End If
        UPD_CheckForUpdates = "UP_TO_DATE"
        Exit Function
    End If

    ' 4. 发现新版：询问用户旁路下载 / 仅打开 Release 页 / 取消
    If Not silent Then
        Dim promptTxt As String
        promptTxt = "发现新版本！" & vbCrLf & vbCrLf & _
                    "当前版本：V" & curVer & vbCrLf & _
                    "最新版本：V" & latestVer
        If relDate <> "" Then promptTxt = promptTxt & "（" & relDate & "）"
        If summary <> "" Then promptTxt = promptTxt & vbCrLf & "更新说明：" & summary
        promptTxt = promptTxt & vbCrLf & vbCrLf & _
                    "点击【是】：自动下载新版到当前目录（不覆盖正在使用的旧版）" & vbCrLf & _
                    "点击【否】：仅打开网页版 Release 发布页手动下载" & vbCrLf & _
                    "点击【取消】：暂不更新"

        Dim choice As VbMsgBoxResult
        choice = MsgBox(promptTxt, vbQuestion + vbYesNoCancel, "发现新版本 V" & latestVer)
        If choice = vbCancel Then
            UPD_CheckForUpdates = "CANCELLED"
            Exit Function
        ElseIf choice = vbNo Then
            If allowBrowser Then UPD_OpenReleasePage relPageGitee, relPageGithub
            UPD_CheckForUpdates = "OPENED_RELEASE"
            Exit Function
        End If
    End If

    ' 5. 确定可写目标目录（支持 FSO Unicode 探针与 WPS 兼容目录选择）
    Dim usedFallbackDesk As Boolean
    usedFallbackDesk = False
    Dim targetDir As String
    targetDir = UPD_ResolveTargetFolder(targetFolderOverride, silent, usedFallbackDesk)
    If targetDir = "" Then
        UPD_CheckForUpdates = "CANCELLED"
        Exit Function
    End If
    If Right$(targetDir, 1) <> "\" Then targetDir = targetDir & "\"

    Dim cleanVer As String
    cleanVer = UPD_SanitizeFileToken(latestVer)
    If cleanVer = "" Then
        If Not silent Then MsgBox "版本清单中的版本号包含非法字符，无法生成文件名。", vbExclamation, "检查更新"
        UPD_CheckForUpdates = "ERROR:INVALID_VERSION_TOKEN"
        Exit Function
    End If

    Dim targetName As String
    Dim targetPath As String
    targetName = CFG_FILE_PREFIX & cleanVer & ".xlsm"
    targetPath = targetDir & targetName
    tempPath = targetPath & ".downloading"

    UPD_DeleteFileIfExists tempPath

    ' 6. 旁路下载到 .downloading 临时文件（Gitee Release -> GitHub Release）
    Dim dlOk As Boolean
    Dim dlErr As String
    Dim dlErr1 As String, dlErr2 As String
    dlOk = False
    dlErr = ""
    dlErr1 = "": dlErr2 = ""

    If dlGitee <> "" Then
        dlOk = UPD_DownloadAndVerify(dlGitee, tempPath, minBytes, dlErr1)
        If (Not dlOk) And dlErr1 <> "" Then UPD_AppendErr dlErr, "Gitee", dlErr1
    End If
    If (Not dlOk) And dlGithub <> "" Then
        dlOk = UPD_DownloadAndVerify(dlGithub, tempPath, minBytes, dlErr2)
        If (Not dlOk) And dlErr2 <> "" Then UPD_AppendErr dlErr, "GitHub", dlErr2
    End If
    If (Not dlOk) And dlErr = "" Then
        dlErr = "清单中未提供有效的下载地址"
    End If

    If Not dlOk Then
        UPD_DeleteFileIfExists tempPath
        If Not silent Then
            If allowBrowser Then
                If MsgBox("自动下载新版失败或校验未通过。" & vbCrLf & "原因：" & dlErr & vbCrLf & vbCrLf & _
                          "是否打开 Release 页面手动下载？", vbExclamation + vbYesNo, "下载失败") = vbYes Then
                    UPD_OpenReleasePage relPageGitee, relPageGithub
                End If
            Else
                MsgBox "自动下载新版失败：" & dlErr, vbExclamation, "下载失败"
            End If
        End If
        UPD_CheckForUpdates = "ERROR:" & dlErr
        Exit Function
    End If

    ' 7. 校验通过，安全落盘（绝不在新文件就绪前直接删除既有文件）
    targetPath = UPD_CommitDownloadedFile(tempPath, targetDir, CFG_FILE_PREFIX & cleanVer, ".xlsm")
    tempPath = ""

    ' 8. 提示用户打开新版
    If autoOpen Then
        Workbooks.Open Filename:=targetPath
    ElseIf Not silent Then
        Dim okMsg As String
        okMsg = "新版本下载并校验完成！" & vbCrLf & vbCrLf & "保存路径：" & targetPath
        If usedFallbackDesk Then
            okMsg = okMsg & vbCrLf & "（原目录不可写且未选择新目录，已自动保存至桌面）"
        End If
        okMsg = okMsg & vbCrLf & vbCrLf & "是否立即打开新版工作簿？（旧版会保持打开状态，可直接关闭旧版）"
        If MsgBox(okMsg, vbInformation + vbYesNo, "更新就绪") = vbYes Then
            Workbooks.Open Filename:=targetPath
        End If
    End If

    UPD_CheckForUpdates = "UPDATED:" & targetPath
    Exit Function

ErrHandler:
    Dim savedErrNum As Long
    Dim savedErrDesc As String
    savedErrNum = Err.Number
    savedErrDesc = Err.Description
    On Error Resume Next
    If tempPath <> "" Then UPD_DeleteFileIfExists tempPath
    If Not silent Then MsgBox "检查更新时发生异常 (" & savedErrNum & "): " & savedErrDesc, vbCritical, "更新异常"
    UPD_CheckForUpdates = "ERROR:(" & savedErrNum & ") " & savedErrDesc
End Function

' 安全落盘：若目标文件已存在，先尝试备份改名再移动；若目标被占用或回滚，则自动生成不冲突文件名，确保旧文件不丢失
Private Function UPD_CommitDownloadedFile(ByVal tempPath As String, ByVal targetDir As String, ByVal baseStem As String, ByVal ext As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    Dim candidate As String
    candidate = targetDir & baseStem & ext

    If Not fso.FileExists(candidate) Then
        fso.MoveFile tempPath, candidate
        UPD_CommitDownloadedFile = candidate
        Exit Function
    End If

    ' 已存在同名文件：先尝试将既有文件移到临时备份
    Dim backupPath As String
    backupPath = candidate & ".bak_upd_" & Format$(Now, "hhnnss")
    If fso.FileExists(backupPath) Then backupPath = candidate & ".bak_upd_" & CStr(CLng(Timer * 100))

    On Error Resume Next
    fso.MoveFile candidate, backupPath
    Dim backupOk As Boolean
    backupOk = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

    If backupOk Then
        On Error Resume Next
        fso.MoveFile tempPath, candidate
        If Err.Number = 0 Then
            ' 新文件已就绪，再清理备份
            fso.DeleteFile backupPath, True
            Err.Clear
            On Error GoTo 0
            UPD_CommitDownloadedFile = candidate
            Exit Function
        End If
        ' MoveFile 意外失败，立即回滚恢复旧文件
        Err.Clear
        fso.MoveFile backupPath, candidate
        Err.Clear
        On Error GoTo 0
    End If

    ' 既有文件正在被占用或备份失败：使用带时间戳/序号的旁路文件名落盘
    Dim altPath As String
    Dim suffix As String
    Dim seq As Long
    suffix = Format$(Now, "hhnnss")
    altPath = targetDir & baseStem & "_" & suffix & ext
    seq = 2
    Do While fso.FileExists(altPath)
        altPath = targetDir & baseStem & "_" & suffix & "_" & CStr(seq) & ext
        seq = seq + 1
    Loop
    fso.MoveFile tempPath, altPath
    UPD_CommitDownloadedFile = altPath
End Function

' ------------------------------------------------------------------------------
' HTTP 拉取清单 & 二进制下载校验（WinHttp -> ServerXMLHTTP -> XMLHTTP 三级兜底）
' ------------------------------------------------------------------------------
Private Function UPD_FetchManifest(ByVal baseUrl As String, ByVal ts As String, ByRef errOut As String, ByRef got404 As Boolean) As String
    Dim url As String
    If InStr(1, baseUrl, "?", vbBinaryCompare) > 0 Then
        url = baseUrl & "&t=" & ts
    Else
        url = baseUrl & "?t=" & ts
    End If

    Dim statusCode As Long
    Dim body() As Byte
    If UPD_HttpRequestBytes(url, 8000, statusCode, body, errOut) Then
        If statusCode >= 200 And statusCode < 300 Then
            UPD_FetchManifest = UPD_BytesToUtf8(body)
            If Trim$(UPD_FetchManifest) = "" Then errOut = "HTTP " & statusCode & " 返回空内容"
            Exit Function
        Else
            If statusCode = 404 Then got404 = True
            errOut = "HTTP " & statusCode
        End If
    End If
    UPD_FetchManifest = ""
End Function

Private Function UPD_DownloadAndVerify(ByVal dlUrl As String, ByVal destPath As String, ByVal minBytes As Long, ByRef errOut As String) As Boolean
    Dim stm As Object
    On Error GoTo ErrDl

    Dim statusCode As Long
    Dim body() As Byte
    If Not UPD_HttpRequestBytes(dlUrl, 60000, statusCode, body, errOut) Then
        UPD_DownloadAndVerify = False
        Exit Function
    End If
    If statusCode < 200 Or statusCode >= 300 Then
        errOut = "HTTP " & statusCode
        UPD_DownloadAndVerify = False
        Exit Function
    End If

    Dim lb As Long, ub As Long, byteLen As Long
    lb = LBound(body)
    ub = UBound(body)
    If ub < lb Then
        errOut = "下载内容为空"
        UPD_DownloadAndVerify = False
        Exit Function
    End If
    byteLen = ub - lb + 1
    If byteLen < 2 Or byteLen < minBytes Then
        errOut = "文件体积过小(" & byteLen & " < " & minBytes & ")"
        UPD_DownloadAndVerify = False
        Exit Function
    End If

    ' 魔数校验：.xlsm 本质为 ZIP 包，首 2 字节必须为 "PK" (&H50, &H4B)
    If body(lb) <> &H50 Or body(lb + 1) <> &H4B Then
        errOut = "文件头不是有效的 .xlsm/ZIP 格式(可能被网页拦截)"
        UPD_DownloadAndVerify = False
        Exit Function
    End If

    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write body
    stm.SaveToFile destPath, 2
    stm.Close
    Set stm = Nothing

    UPD_DownloadAndVerify = True
    Exit Function
ErrDl:
    errOut = Err.Description
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    On Error GoTo 0
    UPD_DownloadAndVerify = False
End Function

Private Function UPD_HttpRequestBytes(ByVal url As String, ByVal recvTimeoutMs As Long, ByRef statusCode As Long, ByRef body() As Byte, ByRef errOut As String) As Boolean
    Dim req As Object
    Dim vResp As Variant
    statusCode = 0
    errOut = ""

    ' 1. 优先 WinHttp.WinHttpRequest.5.1（可精细控制超时）
    On Error Resume Next
    Err.Clear
    Set req = CreateObject("WinHttp.WinHttpRequest.5.1")
    If Err.Number = 0 And (Not req Is Nothing) Then
        req.SetTimeouts 5000, 8000, 8000, recvTimeoutMs
        req.Open "GET", url, False
        req.SetRequestHeader "Cache-Control", "no-cache"
        req.SetRequestHeader "Pragma", "no-cache"
        req.SetRequestHeader "User-Agent", "HarnessContinuityUpdater/1.0"
        req.Send
        If Err.Number = 0 Then
            statusCode = CLng(req.Status)
            vResp = req.ResponseBody
            If Err.Number = 0 And statusCode > 0 And VarType(vResp) = (vbArray + vbByte) Then
                body = vResp
                UPD_HttpRequestBytes = True
                On Error GoTo 0
                Exit Function
            End If
        End If
        If Err.Description <> "" Then UPD_AppendErr errOut, "WinHttp", Err.Description
    ElseIf Err.Description <> "" Then
        UPD_AppendErr errOut, "WinHttp", Err.Description
    End If
    Err.Clear

    ' 2. 回退 MSXML2.ServerXMLHTTP.6.0
    Set req = Nothing
    Set req = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If Err.Number = 0 And (Not req Is Nothing) Then
        req.setTimeouts 5000, 8000, 8000, recvTimeoutMs
        req.Open "GET", url, False
        req.setRequestHeader "Cache-Control", "no-cache"
        req.setRequestHeader "User-Agent", "HarnessContinuityUpdater/1.0"
        req.send
        If Err.Number = 0 Then
            statusCode = CLng(req.Status)
            vResp = req.responseBody
            If Err.Number = 0 And statusCode > 0 And VarType(vResp) = (vbArray + vbByte) Then
                body = vResp
                UPD_HttpRequestBytes = True
                On Error GoTo 0
                Exit Function
            End If
        End If
        If Err.Description <> "" Then UPD_AppendErr errOut, "ServerXMLHTTP", Err.Description
    ElseIf Err.Description <> "" Then
        UPD_AppendErr errOut, "ServerXMLHTTP", Err.Description
    End If
    Err.Clear

    ' 3. 兜底 MSXML2.XMLHTTP.6.0（走 WinINet，自动继承系统代理，兼容需代理访问 GitHub 的环境）
    Set req = Nothing
    Set req = CreateObject("MSXML2.XMLHTTP.6.0")
    If Err.Number = 0 And (Not req Is Nothing) Then
        req.Open "GET", url, False
        req.setRequestHeader "Cache-Control", "no-cache"
        req.setRequestHeader "User-Agent", "HarnessContinuityUpdater/1.0"
        req.send
        If Err.Number = 0 Then
            statusCode = CLng(req.Status)
            vResp = req.responseBody
            If Err.Number = 0 And statusCode > 0 And VarType(vResp) = (vbArray + vbByte) Then
                body = vResp
                UPD_HttpRequestBytes = True
                On Error GoTo 0
                Exit Function
            End If
        End If
        If Err.Description <> "" Then UPD_AppendErr errOut, "XMLHTTP", Err.Description
    ElseIf Err.Description <> "" Then
        UPD_AppendErr errOut, "XMLHTTP", Err.Description
    End If
    Err.Clear

    On Error GoTo 0
    UPD_HttpRequestBytes = False
End Function

Private Sub UPD_AppendErr(ByRef errBuf As String, ByVal label As String, ByVal msg As String)
    Dim m As String
    m = Trim$(Replace$(Replace$(msg, vbCr, " "), vbLf, " "))
    If m = "" Then Exit Sub
    If errBuf <> "" Then errBuf = errBuf & " | "
    errBuf = errBuf & label & ": " & m
End Sub

Private Function UPD_BytesToUtf8(ByRef body() As Byte) As String
    Dim stm As Object
    On Error GoTo ErrUtf
    If UBound(body) < LBound(body) Then
        UPD_BytesToUtf8 = ""
        Exit Function
    End If
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1
    stm.Open
    stm.Write body
    stm.Position = 0
    stm.Type = 2
    stm.Charset = "utf-8"
    UPD_BytesToUtf8 = stm.ReadText
    stm.Close
    Set stm = Nothing
    Exit Function
ErrUtf:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    On Error GoTo 0
    UPD_BytesToUtf8 = ""
End Function

' ------------------------------------------------------------------------------
' 目录可写性探针（FSO Unicode 兼容）与 WPS 友好目录选择（Shell.Application）
' ------------------------------------------------------------------------------
Private Function UPD_ResolveTargetFolder(ByVal folderOverride As String, ByVal silent As Boolean, ByRef usedFallbackDesk As Boolean) As String
    usedFallbackDesk = False
    Dim cand As String
    cand = Trim$(folderOverride)
    If cand = "" Then cand = Trim$(ThisWorkbook.Path)

    If cand <> "" And Left$(LCase$(cand), 4) <> "http" Then
        If UPD_IsFolderWritable(cand) Then
            UPD_ResolveTargetFolder = cand
            Exit Function
        End If
    End If

    If silent Then
        Dim desk As String
        desk = Trim$(Environ$("USERPROFILE"))
        If desk <> "" Then
            desk = desk & "\Desktop"
            If UPD_IsFolderWritable(desk) Then
                usedFallbackDesk = True
                UPD_ResolveTargetFolder = desk
                Exit Function
            End If
        End If
        UPD_ResolveTargetFolder = ""
        Exit Function
    End If

    MsgBox "当前工作簿所在目录不可写（或位于云盘/压缩包临时目录），请在接下来的窗口中选择新版本保存文件夹。", vbInformation, "选择保存目录"

    ' 使用 Windows 原生 Shell.Application.BrowseForFolder，避免 WPS 下 FileDialog 云盘壳异常
    Dim pickerFailed As Boolean
    pickerFailed = False
    On Error Resume Next
    Dim shApp As Object, fld As Object
    Set shApp = CreateObject("Shell.Application")
    If Err.Number = 0 And (Not shApp Is Nothing) Then
        ' BIF_RETURNONLYFSDIRS(&H1) Or BIF_NEWDIALOGSTYLE(&H40) = &H41
        Set fld = shApp.BrowseForFolder(0, "选择新版本保存目录", &H41, 0)
        If Err.Number = 0 Then
            On Error GoTo 0
            If fld Is Nothing Then
                ' 用户主动点击取消
                UPD_ResolveTargetFolder = ""
                Exit Function
            End If
            Dim chosen As String
            On Error Resume Next
            chosen = Trim$(CStr(fld.Self.Path))
            On Error GoTo 0
            If chosen <> "" And UPD_IsFolderWritable(chosen) Then
                UPD_ResolveTargetFolder = chosen
                Exit Function
            Else
                MsgBox "所选目录不可写，将尝试自动保存至桌面。", vbExclamation, "目录不可写"
                pickerFailed = True
            End If
        Else
            pickerFailed = True
            Err.Clear
        End If
    Else
        pickerFailed = True
        Err.Clear
    End If
    On Error GoTo 0

    If pickerFailed Then
        Dim desk2 As String
        desk2 = Trim$(Environ$("USERPROFILE"))
        If desk2 <> "" Then
            desk2 = desk2 & "\Desktop"
            If UPD_IsFolderWritable(desk2) Then
                usedFallbackDesk = True
                UPD_ResolveTargetFolder = desk2
                Exit Function
            End If
        End If
    End If
    UPD_ResolveTargetFolder = ""
End Function

Private Function UPD_IsFolderWritable(ByVal folderPath As String) As Boolean
    Dim fso As Object
    Dim tsObj As Object
    Dim probe As String
    On Error GoTo NotWritable

    Dim p As String
    p = Trim$(folderPath)
    If p = "" Then GoTo NotWritable
    If Right$(p, 1) <> "\" Then p = p & "\"

    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(p) Then GoTo NotWritable

    probe = p & ".hc_write_probe_" & CStr(CLng(Timer * 100))
    Set tsObj = fso.CreateTextFile(probe, True, True)
    tsObj.WriteLine "ok"
    tsObj.Close
    Set tsObj = Nothing

    ' 删除探针文件（若杀软短暂锁定，不影响“目录可写”判断）
    On Error Resume Next
    If fso.FileExists(probe) Then fso.DeleteFile probe, True
    Err.Clear
    On Error GoTo 0

    UPD_IsFolderWritable = True
    Exit Function
NotWritable:
    On Error Resume Next
    If Not tsObj Is Nothing Then tsObj.Close
    If probe <> "" And (Not fso Is Nothing) Then
        If fso.FileExists(probe) Then fso.DeleteFile probe, True
    End If
    On Error GoTo 0
    UPD_IsFolderWritable = False
End Function

Private Sub UPD_DeleteFileIfExists(ByVal filePath As String)
    On Error Resume Next
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(filePath) Then fso.DeleteFile filePath, True
    On Error GoTo 0
End Sub

Private Sub UPD_OpenReleasePage(ByVal primaryUrl As String, ByVal fallbackUrl As String)
    On Error Resume Next
    ThisWorkbook.FollowHyperlink Address:=primaryUrl
    If Err.Number <> 0 Then
        Err.Clear
        If fallbackUrl <> "" Then ThisWorkbook.FollowHyperlink Address:=fallbackUrl
    End If
    On Error GoTo 0
End Sub

' ------------------------------------------------------------------------------
' 零依赖顶层 JSON 解析（追踪大括号深度与字符串转义，杜绝正文误匹配与 \u 崩溃）
' ------------------------------------------------------------------------------
Private Function UPD_FindTopLevelKeyValuePos(ByVal jsonText As String, ByVal targetKey As String) As Long
    Dim n As Long, i As Long
    Dim depth As Long
    Dim inQuotes As Boolean
    Dim expectKey As Boolean
    Dim c As String, keyBuf As String

    n = Len(jsonText)
    depth = 0
    inQuotes = False
    expectKey = False
    i = 1

    Do While i <= n
        c = Mid$(jsonText, i, 1)
        If inQuotes Then
            If c = "\" Then
                i = i + 1 ' 跳过转义字符
            ElseIf c = """" Then
                inQuotes = False
            End If
        Else
            Select Case c
                Case "{"
                    depth = depth + 1
                    If depth = 1 Then expectKey = True
                Case "}"
                    depth = depth - 1
                    If depth <= 0 Then expectKey = False
                Case ","
                    If depth = 1 Then expectKey = True
                Case """"
                    If depth = 1 And expectKey Then
                        keyBuf = UPD_ReadRawJsonString(jsonText, i)
                        expectKey = False
                        ' 跳过空白找到冒号
                        Dim p As Long
                        p = i + 1
                        Do While p <= n
                            Dim ws As String
                            ws = Mid$(jsonText, p, 1)
                            If ws <> " " And ws <> vbTab And ws <> vbCr And ws <> vbLf Then Exit Do
                            p = p + 1
                        Loop
                        If p <= n And Mid$(jsonText, p, 1) = ":" Then
                            p = p + 1
                            Do While p <= n
                                ws = Mid$(jsonText, p, 1)
                                If ws <> " " And ws <> vbTab And ws <> vbCr And ws <> vbLf Then Exit Do
                                p = p + 1
                            Loop
                            If StrComp(keyBuf, targetKey, vbBinaryCompare) = 0 Then
                                UPD_FindTopLevelKeyValuePos = p
                                Exit Function
                            End If
                            i = p - 1
                        End If
                    Else
                        inQuotes = True
                    End If
            End Select
        End If
        i = i + 1
    Loop
    UPD_FindTopLevelKeyValuePos = 0
End Function

' 从起始双引号位置 i 读取已解码的 JSON 字符串，返回时 i 停在闭合双引号位置
Private Function UPD_ReadRawJsonString(ByVal jsonText As String, ByRef idx As Long) As String
    Dim n As Long, outStr As String, c As String, esc As String
    n = Len(jsonText)
    outStr = ""
    idx = idx + 1 ' 跳过起始引号
    Do While idx <= n
        c = Mid$(jsonText, idx, 1)
        If c = """" Then
            UPD_ReadRawJsonString = outStr
            Exit Function
        ElseIf c = "\" Then
            idx = idx + 1
            If idx > n Then Exit Do
            esc = Mid$(jsonText, idx, 1)
            Select Case esc
                Case """", "\", "/"
                    outStr = outStr & esc
                Case "b"
                    outStr = outStr & vbBack
                Case "f"
                    outStr = outStr & vbFormFeed
                Case "n"
                    outStr = outStr & vbLf
                Case "r"
                    outStr = outStr & vbCr
                Case "t"
                    outStr = outStr & vbTab
                Case "u"
                    If idx + 4 <= n Then
                        Dim hex4 As String
                        hex4 = Mid$(jsonText, idx + 1, 4)
                        If UPD_IsHex4(hex4) Then
                            Dim codeVal As Long
                            codeVal = UPD_Hex4ToLong(hex4)
                            ' UTF-16 代理对安全处理（如 emoji），避免异常字符中断更新
                            If codeVal >= &HD800& And codeVal <= &HDBFF& Then
                                If idx + 10 <= n And Mid$(jsonText, idx + 5, 2) = "\u" And UPD_IsHex4(Mid$(jsonText, idx + 7, 4)) Then
                                    Dim loVal As Long
                                    loVal = UPD_Hex4ToLong(Mid$(jsonText, idx + 7, 4))
                                    If loVal >= &HDC00& And loVal <= &HDFFF& Then
                                        outStr = outStr & ChrW$(codeVal) & ChrW$(loVal)
                                        idx = idx + 10
                                    Else
                                        idx = idx + 4
                                    End If
                                Else
                                    idx = idx + 4
                                End If
                            ElseIf codeVal >= &HDC00& And codeVal <= &HDFFF& Then
                                idx = idx + 4
                            Else
                                outStr = outStr & ChrW$(codeVal)
                                idx = idx + 4
                            End If
                        End If
                    End If
                Case Else
                    outStr = outStr & esc
            End Select
        Else
            outStr = outStr & c
        End If
        idx = idx + 1
    Loop
    UPD_ReadRawJsonString = outStr
End Function

Private Function UPD_Hex4ToLong(ByVal hex4 As String) As Long
    Dim v As Long
    v = CLng("&H" & hex4)
    If v < 0 Then v = v + 65536&
    UPD_Hex4ToLong = v
End Function

Private Function UPD_IsHex4(ByVal s As String) As Boolean
    If Len(s) <> 4 Then UPD_IsHex4 = False: Exit Function
    Dim k As Long, ch As String
    For k = 1 To 4
        ch = UCase$(Mid$(s, k, 1))
        If Not ((ch >= "0" And ch <= "9") Or (ch >= "A" And ch <= "F")) Then
            UPD_IsHex4 = False
            Exit Function
        End If
    Next k
    UPD_IsHex4 = True
End Function

Private Function UPD_JsonStr(ByVal jsonText As String, ByVal key As String) As String
    Dim pos As Long
    pos = UPD_FindTopLevelKeyValuePos(jsonText, key)
    If pos = 0 Or pos > Len(jsonText) Then Exit Function
    If Mid$(jsonText, pos, 1) <> """" Then Exit Function
    UPD_JsonStr = UPD_ReadRawJsonString(jsonText, pos)
End Function

Private Function UPD_JsonLong(ByVal jsonText As String, ByVal key As String) As Long
    Dim pos As Long, n As Long
    pos = UPD_FindTopLevelKeyValuePos(jsonText, key)
    n = Len(jsonText)
    If pos = 0 Or pos > n Then Exit Function

    Dim numStr As String
    numStr = ""
    Do While pos <= n
        Dim d As String
        d = Mid$(jsonText, pos, 1)
        If d >= "0" And d <= "9" Then
            numStr = numStr & d
        Else
            Exit Do
        End If
        pos = pos + 1
    Loop
    If numStr <> "" Then
        Dim dv As Double
        dv = Val(numStr)
        If dv > 2147483647# Then dv = 2147483647#
        UPD_JsonLong = CLng(dv)
    End If
End Function

Private Function UPD_SanitizeFileToken(ByVal rawVer As String) As String
    Dim s As String
    s = Trim$(rawVer)
    If Left$(LCase$(s), 1) = "v" Then s = Mid$(s, 2)
    s = Replace$(s, "\", "")
    s = Replace$(s, "/", "")
    s = Replace$(s, ":", "")
    s = Replace$(s, "*", "")
    s = Replace$(s, "?", "")
    s = Replace$(s, """", "")
    s = Replace$(s, "<", "")
    s = Replace$(s, ">", "")
    s = Replace$(s, "|", "")
    Do While InStr(1, s, "..", vbBinaryCompare) > 0
        s = Replace$(s, "..", ".")
    Loop
    Do While Len(s) > 0 And (Left$(s, 1) = "." Or Right$(s, 1) = ".")
        If Left$(s, 1) = "." Then s = Mid$(s, 2)
        If Len(s) > 0 And Right$(s, 1) = "." Then s = Left$(s, Len(s) - 1)
    Loop
    UPD_SanitizeFileToken = Trim$(s)
End Function

Private Function UPD_CompareVersions(ByVal v1 As String, ByVal v2 As String) As Long
    Dim s1 As String, s2 As String
    s1 = Trim$(v1): s2 = Trim$(v2)
    If Left$(LCase$(s1), 1) = "v" Then s1 = Mid$(s1, 2)
    If Left$(LCase$(s2), 1) = "v" Then s2 = Mid$(s2, 2)

    Dim p1() As String, p2() As String
    p1 = Split(s1, ".")
    p2 = Split(s2, ".")

    Dim maxIdx As Long, i As Long
    maxIdx = UBound(p1)
    If UBound(p2) > maxIdx Then maxIdx = UBound(p2)

    Dim n1 As Long, n2 As Long
    For i = 0 To maxIdx
        If i <= UBound(p1) Then n1 = UPD_LeadInt(p1(i)) Else n1 = 0
        If i <= UBound(p2) Then n2 = UPD_LeadInt(p2(i)) Else n2 = 0
        If n1 > n2 Then
            UPD_CompareVersions = 1
            Exit Function
        ElseIf n1 < n2 Then
            UPD_CompareVersions = -1
            Exit Function
        End If
    Next i
    UPD_CompareVersions = 0
End Function

Private Function UPD_LeadInt(ByVal seg As String) As Long
    Dim s As String, i As Long, ch As String, digits As String
    s = Trim$(seg)
    digits = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits & ch
        Else
            Exit For
        End If
    Next i
    If digits = "" Then
        UPD_LeadInt = 0
    Else
        Dim dv As Double
        dv = Val(digits)
        If dv > 2147483647# Then dv = 2147483647#
        UPD_LeadInt = CLng(dv)
    End If
End Function
