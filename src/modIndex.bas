Attribute VB_Name = "modIndex"
Option Explicit
' 图片索引：从工作簿包中解析「单元格 -> 原始图片文件」的映射
' 链路：单元格 @vm -> metadata valueMetadata -> futureMetadata rvb@i -> rdrichvalue <v>
'      -> richValueRel <rel r:id> -> richValueRel.xml.rels Target -> xl/media/*

Private Const SEP As String = vbTab

Private mBookKey As String
Private mDict As Object
Private mDir As String
Private mZip As String
Private mDirty As Boolean
Private mLastBuild As Double
Private mNoImage As Boolean

' ---------------- 对外 ----------------
Public Sub IndexMarkDirty()
    On Error Resume Next
    mDirty = True
End Sub

Public Sub IndexForget()
    On Error Resume Next
    mDict = Nothing
    mBookKey = ""
    mDirty = True
    mDir = ""
    mZip = ""
    mNoImage = False
End Sub

Public Function IndexHas(ByVal sheetName As String, ByVal addr As String) As Boolean
    Dim k As String
    On Error Resume Next
    k = sheetName & SEP & addr
    If mDict Is Nothing Then
        If Not EnsureIndex() Then Exit Function
    End If
    If mDict Is Nothing Then Exit Function
    If mDict.Exists(k) Then
        IndexHas = True
        Exit Function
    End If
    ' 未命中且索引已置脏：重建一次再判断（避免编辑后新插入的图片不生效）
    If mDirty Then
        If EnsureIndex() Then IndexHas = mDict.Exists(k)
    End If
End Function

Public Function IndexCount() As Long
    On Error Resume Next
    If mDict Is Nothing Then Exit Function
    IndexCount = mDict.Count
End Function

' 返回已解包到本地的原图路径；无法解析返回空串
Public Function IndexMedia(ByVal sheetName As String, ByVal addr As String, _
                           ByRef imgW As Long, ByRef imgH As Long) As String
    Dim rel As String, dest As String, ok As Boolean
    On Error Resume Next
    If Not EnsureIndex() Then Exit Function
    If Not mDict.Exists(sheetName & SEP & addr) Then Exit Function
    rel = mDict(sheetName & SEP & addr)
    dest = mDir & "\" & Replace(rel, "/", "\")
    If Not FileExists(dest) Then
        ok = TarExtract(mZip, mDir, Array(rel))
        If Not ok Then ok = TarExtractAll(mZip, mDir)
    End If
    If Not FileExists(dest) Then Exit Function
    ImageSize dest, imgW, imgH
    IndexMedia = dest
End Function

' ---------------- 构建 ----------------
Private Function EnsureIndex() As Boolean
    Dim wb As Workbook, key As String
    On Error Resume Next
    Set wb = Application.ActiveWorkbook
    If wb Is Nothing Then Exit Function
    key = BookKeyOf(wb)
    If Len(key) = 0 Then Exit Function
    If (Not mDirty) And (Not (mDict Is Nothing)) And (mBookKey = key) Then
        EnsureIndex = (mDict.Count > 0)
        Exit Function
    End If
    If mNoImage And (Not mDirty) And (mBookKey = key) Then Exit Function
    ' 节流：避免频繁重建
    If (GetTickCount() - mLastBuild) < 700 And mLastBuild <> 0 Then
        If mDict Is Nothing Then
            EnsureIndex = False
        Else
            EnsureIndex = (mDict.Count > 0)
        End If
        Exit Function
    End If
    EnsureIndex = BuildIndex(wb, key)
End Function

Private Function BookKeyOf(ByVal wb As Workbook) As String
    On Error Resume Next
    If Len(wb.Path) > 0 Then
        BookKeyOf = wb.FullName
    Else
        BookKeyOf = "unsaved:" & wb.Name
    End If
End Function

Private Function BuildIndex(ByVal wb As Workbook, ByVal key As String) As Boolean
    Dim zip As String, dir As String, d As Object, n As Long
    On Error Resume Next
    mLastBuild = GetTickCount()
    mDirty = True
    mNoImage = False

    zip = WorkbookZipPath(wb)
    If Len(zip) = 0 Then
        LogLine "BuildIndex: 无法获取工作簿包"
        Exit Function
    End If
    If ExtOf(zip) = ".xlsb" Or ExtOf(zip) = ".xls" Then
        LogLine "BuildIndex: 暂不支持该格式 " & ExtOf(zip)
        mNoImage = True
        mBookKey = key
        Exit Function
    End If

    n = CfgLong("PkgSeq", 1) + 1
    CfgPutStr "PkgSeq", CStr(n)
    dir = TempDir() & "\pkg" & Format$(n, "000")
    DeleteFolder dir
    EnsureFolder dir

    If Not TarExtractAll(zip, dir) Then
        LogLine "BuildIndex: 解包失败 " & zip
        Exit Function
    End If

    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    MapCells dir, d

    ' 若用的是磁盘原文件且解析不到内容，可能是未保存状态，改用副本重试
    If d.Count = 0 And Len(wb.Path) > 0 And Not wb.Saved Then
        Dim z2 As String
        z2 = SaveCopyZip(wb)
        If Len(z2) > 0 Then
            dir = TempDir() & "\pkg" & Format$(n + 1, "000")
            DeleteFolder dir
            EnsureFolder dir
            If TarExtractAll(z2, dir) Then
                Set d = CreateObject("Scripting.Dictionary")
                d.CompareMode = 1
                MapCells dir, d
                zip = z2
            End If
        End If
    End If

    Set mDict = d
    mDir = dir
    mZip = zip
    mBookKey = key
    mDirty = False
    mNoImage = (d.Count = 0)
    LogLine "BuildIndex: " & key & " 图片单元格 " & d.Count & " 个"
    BuildIndex = (d.Count > 0)
End Function

' 取可用于解包的文件：已保存且无改动时直接用原文件，否则生成临时副本
Private Function WorkbookZipPath(ByVal wb As Workbook) As String
    Dim p As String, dst As String, ext As String
    On Error Resume Next
    p = wb.FullName
    If Len(wb.Path) > 0 And FileExists(p) And wb.Saved Then
        WorkbookZipPath = p
        Exit Function
    End If
    dst = SaveCopyZip(wb)
    WorkbookZipPath = dst
End Function

Private Function SaveCopyZip(ByVal wb As Workbook) As String
    Dim ext As String, dst As String
    On Error Resume Next
    ext = ExtOf(wb.Name)
    If ext <> ".xlsx" And ext <> ".xlsm" And ext <> ".xlsb" Then ext = ".xlsx"
    dst = TempDir() & "\book" & ext
    If FileExists(dst) Then Kill dst
    wb.SaveCopyAs dst
    If Err.Number <> 0 Then
        LogErr "SaveCopyAs", wb.Name
        Err.Clear
        Exit Function
    End If
    If FileExists(dst) Then SaveCopyZip = dst
End Function

' ---------------- 解包 ----------------
Private Function TarPath() As String
    Dim p As String
    p = Environ$("WINDIR") & "\System32\tar.exe"
    If FileExists(p) Then TarPath = p
End Function

Private Function TarExtract(ByVal zip As String, ByVal dest As String, ByVal members As Variant) As Boolean
    Dim cmd As String, i As Long
    On Error Resume Next
    If Len(zip) = 0 Or Len(TarPath()) = 0 Then Exit Function
    cmd = """" & TarPath() & """ -xf """ & zip & """ -C """ & dest & """"
    For i = LBound(members) To UBound(members)
        cmd = cmd & " """ & members(i) & """"
    Next i
    ShellRunWait cmd
    TarExtract = True
End Function

Private Function TarExtractAll(ByVal zip As String, ByVal dest As String) As Boolean
    Dim cmd As String
    On Error Resume Next
    If Len(zip) = 0 Or Len(TarPath()) = 0 Then Exit Function
    cmd = """" & TarPath() & """ -xf """ & zip & """ -C """ & dest & """"
    ShellRunWait cmd
    If Not FileExists(dest & "\xl\workbook.xml") Then
        ' 某些环境下 tar 不认扩展名，改用复制为 zip 再试
        Dim z2 As String
        z2 = TempDir() & "\book_copy.zip"
        If FileExists(z2) Then Kill z2
        FileCopy zip, z2
        cmd = """" & TarPath() & """ -xf """ & z2 & """ -C """ & dest & """"
        ShellRunWait cmd
    End If
    TarExtractAll = FileExists(dest & "\xl\workbook.xml")
End Function

' ---------------- 解析 ----------------
Private Function LoadXml(ByVal path As String) As Object
    Dim doc As Object
    On Error Resume Next
    If Not FileExists(path) Then Exit Function
    Set doc = CreateObject("MSXML2.DOMDocument.6.0")
    If doc Is Nothing Then Set doc = CreateObject("MSXML2.DOMDocument")
    doc.async = False
    doc.validateOnParse = False
    doc.setProperty "SelectionLanguage", "XPath"
    doc.setProperty "SelectionNamespaces", _
        "xmlns:m='http://schemas.openxmlformats.org/spreadsheetml/2006/main' " & _
        "xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' " & _
        "xmlns:pr='http://schemas.openxmlformats.org/package/2006/relationships' " & _
        "xmlns:rd='http://schemas.microsoft.com/office/spreadsheetml/2017/richdata' " & _
        "xmlns:rvr='http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel'"
    doc.Load path
    If Err.Number <> 0 Then Err.Clear
    If doc.parseError.errorCode <> 0 Then Exit Function
    Set LoadXml = doc
End Function

Private Sub MapCells(ByVal dir As String, ByVal dict As Object)
    Dim metaRv As Object, rvRel As Object, relMedia As Object
    Dim sheetMap As Object
    On Error Resume Next

    Set metaRv = CreateObject("Scripting.Dictionary")   ' vm -> rv
    Set rvRel = CreateObject("Scripting.Dictionary")    ' rv -> richValueRel 序号
    Set relMedia = CreateObject("Scripting.Dictionary") ' 序号 -> media 路径
    Set sheetMap = CreateObject("Scripting.Dictionary") ' sheet 名 -> xml 路径

    ParseMetadata dir & "\xl\metadata.xml", metaRv
    ParseRichValues dir, rvRel
    ParseRichValueRels dir, relMedia
    ParseWorkbookSheets dir, sheetMap
    LogLine "Map: sheets=" & sheetMap.Count & " vm=" & metaRv.Count & " rv=" & rvRel.Count & " rel=" & relMedia.Count

    Dim sheetName As Variant, path As String, doc As Object, cs As Object, c As Object
    Dim addr As String, vmKey As String, rvKey As String, media As String
    For Each sheetName In sheetMap.Keys
        path = sheetMap(sheetName)
        If FileExists(path) Then
            Set doc = LoadXml(path)
            If Not doc Is Nothing Then
                Set cs = doc.selectNodes("//m:sheetData/m:row/m:c[@vm]")
                For Each c In cs
                    addr = CStr(c.getAttribute("r"))
                    vmKey = CStr(CLng(c.getAttribute("vm")))
                    If Len(addr) > 0 And metaRv.Exists(vmKey) Then
                        rvKey = CStr(metaRv(vmKey))
                        If rvRel.Exists(rvKey) Then
                            media = ""
                            If relMedia.Exists(CStr(rvRel(rvKey))) Then media = relMedia(CStr(rvRel(rvKey)))
                            If Len(media) > 0 Then dict(CStr(sheetName) & SEP & addr) = media
                        End If
                    End If
                Next c
            End If
        End If
    Next sheetName
End Sub

Private Sub ParseMetadata(ByVal path As String, ByVal metaRv As Object)
    Dim doc As Object, bks As Object, futs As Object, i As Long, rc As Object, rvb As Object
    Dim v As Long, rv As Long
    On Error Resume Next
    Set doc = LoadXml(path)
    If doc Is Nothing Then Exit Sub
    Set bks = doc.selectNodes("//m:valueMetadata/m:bk")
    Set futs = doc.selectNodes("//m:futureMetadata/m:bk")
    For i = 0 To bks.Length - 1
        rv = -1
        Set rc = bks(i).selectSingleNode("m:rc")
        If Not rc Is Nothing Then
            v = CLng(rc.getAttribute("v"))
            If v >= 0 And v < futs.Length Then
                Set rvb = futs(v).selectSingleNode(".//rd:rvb")
                If Not rvb Is Nothing Then rv = CLng(rvb.getAttribute("i"))
            End If
        End If
        If rv >= 0 Then metaRv(CStr(i + 1)) = rv
    Next i
End Sub

Private Sub ParseRichValues(ByVal dir As String, ByVal rvRel As Object)
    Dim doc As Object, sdoc As Object, rvs As Object, ss As Object
    Dim i As Long, k As Long, sIdx As Long, target As Long, vs As Object, keys As Object
    On Error Resume Next
    Set doc = LoadXml(dir & "\xl\richData\rdrichvalue.xml")
    Set sdoc = LoadXml(dir & "\xl\richData\rdrichvaluestructure.xml")
    If doc Is Nothing Then Exit Sub
    Set rvs = doc.selectNodes("//rd:rvData/rd:rv")
    Set ss = Nothing
    If Not sdoc Is Nothing Then Set ss = sdoc.selectNodes("//rd:rvStructures/rd:s")
    For i = 0 To rvs.Length - 1
        target = -1
        sIdx = -1
        sIdx = CLng(rvs(i).getAttribute("s"))
        If Not ss Is Nothing Then
            If sIdx >= 0 And sIdx < ss.Length Then
                Set keys = ss(sIdx).selectNodes("rd:k")
                For k = 0 To keys.Length - 1
                    If InStr(1, CStr(keys(k).getAttribute("n")), "LocalImageIdentifier", vbTextCompare) > 0 Then
                        target = k
                        Exit For
                    End If
                Next k
            End If
        End If
        If target >= 0 Then
            Set vs = rvs(i).selectNodes("rd:v")
            If target < vs.Length Then
                rvRel(CStr(i)) = CLng(vs(target).Text)
            End If
        End If
    Next i
End Sub

Private Sub ParseRichValueRels(ByVal dir As String, ByVal relMedia As Object)
    Dim doc As Object, rdoc As Object, rels As Object, i As Long, rid As String, tgt As String
    Dim rmap As Object
    On Error Resume Next
    Set doc = LoadXml(dir & "\xl\richData\richValueRel.xml")
    Set rdoc = LoadXml(dir & "\xl\richData\_rels\richValueRel.xml.rels")
    If doc Is Nothing Or rdoc Is Nothing Then Exit Sub
    Set rmap = CreateObject("Scripting.Dictionary")
    Dim node As Object
    For Each node In rdoc.selectNodes("//pr:Relationships/pr:Relationship")
        rmap(CStr(node.getAttribute("Id"))) = CStr(node.getAttribute("Target"))
    Next node
    Set rels = doc.selectNodes("//rvr:richValueRels/rvr:rel")
    For i = 0 To rels.Length - 1
        rid = ""
        Dim a As Object
        Set a = rels(i).selectSingleNode("@r:id")
        If Not a Is Nothing Then rid = CStr(a.Text)
        If Len(rid) > 0 And rmap.Exists(rid) Then
            tgt = ResolveTarget("xl/richData", CStr(rmap(rid)))
            If Len(tgt) > 0 Then relMedia(CStr(i)) = tgt
        End If
    Next i
End Sub

Private Sub ParseWorkbookSheets(ByVal dir As String, ByVal sheetMap As Object)
    Dim doc As Object, rdoc As Object, rmap As Object, sheets As Object
    Dim node As Object, rid As String, tgt As String, nm As String, a As Object
    On Error Resume Next
    Set doc = LoadXml(dir & "\xl\workbook.xml")
    Set rdoc = LoadXml(dir & "\xl\_rels\workbook.xml.rels")
    If doc Is Nothing Then Exit Sub
    Set rmap = CreateObject("Scripting.Dictionary")
    If Not rdoc Is Nothing Then
        For Each node In rdoc.selectNodes("//pr:Relationships/pr:Relationship")
            rmap(CStr(node.getAttribute("Id"))) = CStr(node.getAttribute("Target"))
        Next node
    End If
    Set sheets = doc.selectNodes("//m:sheets/m:sheet")
    Dim asheet As Object
    For Each asheet In sheets
        nm = CStr(asheet.getAttribute("name"))
        rid = ""
        Set a = asheet.selectSingleNode("@r:id")
        If Not a Is Nothing Then rid = CStr(a.Text)
        If Len(rid) > 0 And rmap.Exists(rid) Then
            tgt = ResolveTarget("xl", CStr(rmap(rid)))
            If Len(tgt) > 0 Then sheetMap(nm) = dir & "\" & Replace(tgt, "/", "\")
        End If
    Next asheet
End Sub

' 解析包内相对路径（处理 ../）
Private Function ResolveTarget(ByVal baseDir As String, ByVal target As String) As String
    Dim s As String, i As Long, prefix As String, j As Long
    On Error Resume Next
    target = Replace(target, "\", "/")
    If Left$(target, 1) = "/" Then
        ResolveTarget = Mid$(target, 2)
        Exit Function
    End If
    If InStr(1, target, "://") > 0 Then Exit Function
    s = baseDir & "/" & target
    Do While InStr(s, "../") > 0
        i = InStr(s, "../")
        prefix = Left$(s, i - 1)
        If Right$(prefix, 1) = "/" Then prefix = Left$(prefix, Len(prefix) - 1)
        j = InStrRev(prefix, "/")
        If j > 0 Then prefix = Left$(prefix, j - 1) Else prefix = ""
        s = prefix & "/" & Mid$(s, i + 3)
    Loop
    Do While InStr(s, "./") > 0
        s = Replace(s, "./", "")
    Loop
    If Left$(s, 1) = "/" Then s = Mid$(s, 2)
    ResolveTarget = s
End Function
