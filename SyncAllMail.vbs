' ============================================================================
' SyncAllMail.vbs   —   Camron Mail MCP / local mail sync
'
' Unattended, standalone sync of all Outlook mail to a local folder, one
' self-contained .html per message (print-to-PDF ready). Run hourly by Windows
' Task Scheduler; attaches to the running Outlook via COM.
'
' Each <date>_<HHMM>_<entryid12>.html contains, at the top:
'   - a machine-readable <!--WMETA ... --> block (used to rebuild _index.tsv)
'   - a visible header card: Superhuman link, EntryID, From/Sent/To/Cc/Subject,
'     attachment list
'   - then the message's rich HTML body with embedded (cid:) images inlined as
'     base64 data: URIs — or, for plain-text-only mail, the body in <pre>.
'
' Attachments (non-inline) are saved under  _attachments\<entryid12>\ .
' Dedup: a message whose .html already exists is skipped.
'
' Modes:
'   (no args)              normal hourly sync
'   <dir> [days]           test mode: sync to <dir>, optional DAYS_BACK window
'   /migrate               one-time: convert legacy <base>.txt -> <base>.html
'                          (lossless from the .txt), delete the .txt, reindex.
'                          No Outlook needed.
' ============================================================================

' --- Config -----------------------------------------------------------------
Dim SYNC_DIR
SYNC_DIR = "C:\Users\camron\code\Camron Mail MCP\Mail"

Dim ATT_SUBDIR           : ATT_SUBDIR = "_attachments"
Dim DAYS_BACK            : DAYS_BACK = 60
Dim SKIP_PROCESSED_CATEGORY : SKIP_PROCESSED_CATEGORY = False
Dim PROCESSED_CATEGORY   : PROCESSED_CATEGORY = "WLG-Processed"

Dim MAILBOX_GUID         : MAILBOX_GUID = "1e6b963a-edc7-4b63-aa8c-b0b7d8362b77"
Dim SUPERHUMAN_ACCOUNT   : SUPERHUMAN_ACCOUNT = "camron@westlandconstruction.com"

Const olFolderInbox = 6
Const olFolderSentMail = 5
Const olMail = 43

Dim LOG_PATH : LOG_PATH = "C:\Users\camron\code\Camron Mail MCP\sync.log"

' --- Arg handling -----------------------------------------------------------
Dim g_Mode : g_Mode = ""
If WScript.Arguments.Count >= 1 Then
    If Left(WScript.Arguments(0), 1) = "/" Then
        g_Mode = LCase(Mid(WScript.Arguments(0), 2))
        ' optional dir override for the mode (e.g. testing /migrate on a copy)
        If WScript.Arguments.Count >= 2 Then
            SYNC_DIR = WScript.Arguments(1)
            LOG_PATH = SYNC_DIR & "\sync.log"
        End If
    Else
        SYNC_DIR = WScript.Arguments(0)
        If WScript.Arguments.Count >= 2 Then DAYS_BACK = CLng(WScript.Arguments(1))
        LOG_PATH = SYNC_DIR & "\sync.log"
    End If
End If

' --- Globals ----------------------------------------------------------------
Dim g_MyName, g_CountNew, g_CountSkipExisting, g_CountSkipSelfReminder
Dim g_AttCount, g_StartDate, g_FSO, g_ns

g_StartDate = DateAdd("d", -DAYS_BACK, Date)
g_CountNew = 0 : g_CountSkipExisting = 0 : g_CountSkipSelfReminder = 0 : g_AttCount = 0
Set g_FSO = CreateObject("Scripting.FileSystemObject")
EnsureFolder SYNC_DIR

' ---- /migrate : convert legacy .txt -> .html, no Outlook needed -------------
If g_Mode = "migrate" Then
    MigrateTxtToHtml
    RebuildIndex
    WScript.Quit 0
End If

' --- Attach to (or start) Outlook -------------------------------------------
Dim outApp
On Error Resume Next
Set outApp = GetObject(, "Outlook.Application")
If outApp Is Nothing Then Err.Clear : Set outApp = CreateObject("Outlook.Application")
On Error GoTo 0
If outApp Is Nothing Then LogLine "ERROR  could not attach to or start Outlook" : WScript.Quit 1

Set g_ns = outApp.GetNamespace("MAPI")
On Error Resume Next
g_ns.Logon
g_MyName = g_ns.CurrentUser.Name
On Error GoTo 0

' --- Scan: Inbox + Sent + every store's Archive subtree ---------------------
On Error Resume Next
ScanFolder g_ns.GetDefaultFolder(olFolderInbox)
ScanFolder g_ns.GetDefaultFolder(olFolderSentMail)
On Error GoTo 0

Dim st, rootFolder, sub1
For Each st In g_ns.Stores
    Set rootFolder = Nothing
    On Error Resume Next
    Set rootFolder = st.GetRootFolder
    On Error GoTo 0
    If Not (rootFolder Is Nothing) Then
        On Error Resume Next
        For Each sub1 In rootFolder.Folders
            If LCase(sub1.Name) = "archive" Then ScanFolder sub1
        Next
        On Error GoTo 0
    End If
Next

RebuildIndex

WriteUtf8NoBom SYNC_DIR & "\_last-sync.txt", _
    FmtStamp(Now) & vbCrLf & "New: " & g_CountNew & vbCrLf & _
    "Already on disk: " & g_CountSkipExisting & vbCrLf & _
    "Skipped self-reminders: " & g_CountSkipSelfReminder & vbCrLf & _
    "New attachments: " & g_AttCount & vbCrLf

LogLine "OK     new=" & g_CountNew & " ondisk=" & g_CountSkipExisting & _
        " selfrem=" & g_CountSkipSelfReminder & " att=" & g_AttCount & " -> " & SYNC_DIR

' Completion summary: a popup when double-clicked (wscript) or a console line
' (cscript). Suppressed for the scheduled task, which runs with wscript //B.
WScript.Echo "Mail sync complete." & vbCrLf & vbCrLf & _
    "New messages:   " & g_CountNew & vbCrLf & _
    "Already on disk: " & g_CountSkipExisting & vbCrLf & _
    "New attachments: " & g_AttCount & vbCrLf & vbCrLf & _
    "Folder: " & SYNC_DIR

' ============================================================================
'  Scan / process
' ============================================================================
Sub ScanFolder(folder)
    If folder Is Nothing Then Exit Sub
    On Error Resume Next
    Dim items, filtered, itm, cls, sub2
    Set items = folder.Items
    items.Sort "[ReceivedTime]", True
    Set filtered = items.Restrict("[ReceivedTime] >= '" & FmtRestrict(g_StartDate) & "'")
    For Each itm In filtered
        cls = 0 : cls = itm.Class
        If cls = olMail Then ProcessMessage itm, folder.FolderPath
    Next
    For Each sub2 In folder.Folders
        ScanFolder sub2
    Next
    On Error GoTo 0
End Sub

Sub ProcessMessage(mi, folderPath)
    If IsSelfReminder(mi) Then g_CountSkipSelfReminder = g_CountSkipSelfReminder + 1 : Exit Sub
    If SKIP_PROCESSED_CATEGORY Then
        If HasCategory(mi, PROCESSED_CATEGORY) Then Exit Sub
    End If

    Dim eid : eid = NzS(mi.EntryID)
    If Len(eid) = 0 Then Exit Sub
    Dim id12 : id12 = Right(eid, 12)
    Dim stamp : stamp = FmtFileStamp(mi.ReceivedTime)
    ' short stem (no subject) keys the attachments folder, keeping paths short;
    ' the .html filename carries the subject for human browsing.
    Dim shortStem : shortStem = stamp & "_" & id12
    Dim htmlBase : htmlBase = stamp & "_" & SubjectSlug(NzS(mi.Subject)) & "_" & id12
    Dim htmlPath : htmlPath = SYNC_DIR & "\" & htmlBase & ".html"

    If g_FSO.FileExists(htmlPath) Then g_CountSkipExisting = g_CountSkipExisting + 1 : Exit Sub

    ' save real (non-inline) attachments under _attachments\<shortStem>\, keep original names
    Dim attNames : attNames = ""
    Dim attDir : attDir = SYNC_DIR & "\" & ATT_SUBDIR & "\" & shortStem
    g_AttCount = g_AttCount + SaveAttachments(mi, attDir, attNames)

    Dim toS, ccS
    ResolveRecipients mi, toS, ccS

    ' build fields
    Dim fld
    Set fld = NewMeta()
    fld("base")       = shortStem
    fld("entryid")    = eid
    fld("superhuman") = SuperhumanURL(mi)
    fld("outlook")    = OwaUrl(mi)
    fld("from")       = NzS(mi.SenderName) & " <" & SenderSmtp(mi) & ">"
    fld("sent")       = FmtStamp(mi.ReceivedTime)
    fld("to")         = toS
    fld("cc")         = ccS
    fld("subject")    = NzS(mi.Subject)
    fld("folder")     = folderPath
    fld("categories") = NzS(mi.Categories)
    SetAttFieldsFromNames fld, attNames

    Dim htmlBody : htmlBody = ""
    On Error Resume Next
    htmlBody = mi.HTMLBody
    On Error GoTo 0

    Dim html
    If Len(htmlBody) > 0 Then
        html = BuildRichHtml(mi, fld, htmlBody)
    Else
        html = BuildSynthHtml(fld, NzS(mi.Body))
    End If

    WriteUtf8 htmlPath, html
    g_CountNew = g_CountNew + 1
End Sub

' ============================================================================
'  HTML builders
' ============================================================================

' Rich: inline cid: images, then inject the WMETA comment + visible header card.
' Caller must have populated fld("att_html")/fld("has_att") beforehand.
Function BuildRichHtml(mi, fld, htmlBody)
    Dim h : h = InlineCidImages(mi, htmlBody)
    h = InsertAfterTag(h, "html", vbCrLf & WMetaComment(fld))
    h = InsertAfterTag(h, "body", vbCrLf & HeaderCard(fld))
    If InStr(LCase(h), "<body") = 0 Then h = WMetaComment(fld) & HeaderCard(fld) & h
    BuildRichHtml = h
End Function

' Synth: full minimal document wrapping a plain-text body in <pre>.
' Caller must have populated fld("att_html")/fld("has_att") beforehand.
Function BuildSynthHtml(fld, bodyText)
    Dim h
    h = "<!DOCTYPE html>" & vbCrLf & "<html><head><meta charset=""utf-8"">" & vbCrLf
    h = h & WMetaComment(fld) & vbCrLf
    h = h & "<style>body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#222;}" & _
            "pre.wmsg-body{white-space:pre-wrap;word-wrap:break-word;font-family:Consolas,monospace;font-size:13px;line-height:1.4;}</style>"
    h = h & "</head><body>" & vbCrLf
    h = h & HeaderCard(fld) & vbCrLf
    h = h & "<pre class=""wmsg-body"">" & HtmlEscape(bodyText) & "</pre>" & vbCrLf
    h = h & "</body></html>"
    BuildSynthHtml = h
End Function

' The visible header card placed at the top of <body>.
Function HeaderCard(fld)
    Dim links : links = ""
    If Len(fld("superhuman")) > 0 Then
        links = "<a href=""" & fld("superhuman") & """ style=""color:#2563eb;text-decoration:none;font-weight:600;"">&#8599; Open in Superhuman</a>"
    End If
    If Len(fld("outlook")) > 0 Then
        If Len(links) > 0 Then links = links & " <span style=""color:#cfcfcf;"">&nbsp;|&nbsp;</span> "
        links = links & "<a href=""" & fld("outlook") & """ style=""color:#2563eb;text-decoration:none;font-weight:600;"">&#8599; Open in Outlook</a>"
    End If
    If Len(links) = 0 Then links = "<span style=""color:#888;"">no links available</span>"
    Dim linkLine : linkLine = links

    Dim t
    t = "<div class=""wmsg-header"" style=""font-family:Segoe UI,Arial,sans-serif;font-size:13px;border:1px solid #c9c9c9;border-radius:8px;padding:12px 14px;margin:0 0 14px 0;background:#f6f7f9;color:#1a1a1a;"">"
    t = t & "<div style=""margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid #e2e2e2;"">" & linkLine & "</div>"
    t = t & "<table style=""border-collapse:collapse;"">"
    t = t & HeaderRow("From", fld("from"))
    t = t & HeaderRow("Sent", fld("sent"))
    t = t & HeaderRow("To", fld("to"))
    If Len(fld("cc")) > 0 Then t = t & HeaderRow("Cc", fld("cc"))
    t = t & HeaderRow("Subject", fld("subject"))
    t = t & "</table>"
    If Len(fld("att_html")) > 0 Then
        t = t & "<div style=""margin-top:10px;color:#444;"">"
        t = t & "<span style=""font-weight:700;color:#333;"">&#128206; Attachments</span> <span style=""font-weight:400;color:#999;font-size:11px;"">(in " & ATT_SUBDIR & "\" & fld("base") & "\)</span>"
        t = t & fld("att_html") & "</div>"
    End If
    t = t & "</div>"
    HeaderCard = t
End Function

' Build the attachment <ul> from a vbLf-joined list of original filenames (the
' faithful record of what was attached). Used for freshly-synced messages.
Sub SetAttFieldsFromNames(fld, names)
    fld("att_html") = "" : fld("has_att") = ""
    If Len(names) = 0 Then Exit Sub
    Dim arr : arr = Split(names, vbLf)
    Dim items, i, n
    items = "" : n = 0
    For i = 0 To UBound(arr)
        If Len(arr(i)) > 0 Then
            items = items & "<li>" & HtmlEscape(arr(i)) & "</li>"
            n = n + 1
        End If
    Next
    If n > 0 Then
        fld("att_html") = AttUl(items)
        fld("has_att") = "Y"
    End If
End Sub

' Fallback for legacy/migrated messages (no Outlook item): list the on-disk
' filenames in _attachments\<id12>\.
Sub SetAttFieldsFromDisk(fld)
    fld("att_html") = "" : fld("has_att") = ""
    Dim b : b = NzS(fld("base"))
    If Len(b) = 0 Then Exit Sub
    Dim dir : dir = SYNC_DIR & "\" & ATT_SUBDIR & "\" & b
    If Not g_FSO.FolderExists(dir) Then Exit Sub
    Dim items, f, n
    items = "" : n = 0
    For Each f In g_FSO.GetFolder(dir).Files
        items = items & "<li>" & HtmlEscape(f.Name) & "</li>"
        n = n + 1
    Next
    If n > 0 Then
        fld("att_html") = AttUl(items)
        fld("has_att") = "Y"
    End If
End Sub

Function AttUl(items)
    AttUl = "<ul style=""margin:4px 0 0 18px;padding-left:24px;color:#3a3a3a;line-height:1.6;"">" & items & "</ul>"
End Function

Function HeaderRow(label, val)
    HeaderRow = "<tr><td style=""font-weight:600;color:#555;padding:1px 10px 1px 0;vertical-align:top;white-space:nowrap;"">" & _
                label & ":</td><td style=""padding:1px 0;"">" & HtmlEscape(val) & "</td></tr>"
End Function

' Machine-readable metadata block parsed by RebuildIndex.
Function WMetaComment(fld)
    Dim t
    t = "<!--WMETA" & vbCrLf
    t = t & "received: " & MetaClean(fld("sent")) & vbCrLf
    t = t & "from_name: " & MetaClean(fld("from")) & vbCrLf
    t = t & "subject: " & MetaClean(fld("subject")) & vbCrLf
    t = t & "folder: " & MetaClean(fld("folder")) & vbCrLf
    t = t & "categories: " & MetaClean(fld("categories")) & vbCrLf
    t = t & "has_attachments: " & fld("has_att") & vbCrLf
    t = t & "entryid: " & MetaClean(fld("entryid")) & vbCrLf
    t = t & "superhuman: " & MetaClean(fld("superhuman")) & vbCrLf
    t = t & "-->"
    WMetaComment = t
End Function

' Insert text right after the first "<tag ...>" open tag.
Function InsertAfterTag(html, tagName, insertText)
    Dim lc : lc = LCase(html)
    Dim p : p = InStr(lc, "<" & LCase(tagName))
    If p = 0 Then InsertAfterTag = insertText & html : Exit Function
    Dim gt : gt = InStr(p, html, ">")
    If gt = 0 Then InsertAfterTag = insertText & html : Exit Function
    InsertAfterTag = Left(html, gt) & insertText & Mid(html, gt + 1)
End Function

' ============================================================================
'  Attachments  (saved under _attachments\<id12>\ ; inline/sig images skipped)
' ============================================================================
' Saves real (non-inline) attachments and returns, via namesOut, the ORIGINAL
' filenames exactly as attached (vbLf-joined) — a faithful record independent of
' the sanitized/deduped names written to disk.
Function SaveAttachments(mi, attDir, ByRef namesOut)
    namesOut = ""
    Dim n : n = 0
    If mi.Attachments.Count = 0 Then SaveAttachments = 0 : Exit Function

    Dim att, hidden, cid, fn, isInline, safe, outPath, k, names
    names = ""
    For Each att In mi.Attachments
        hidden = False : cid = ""
        On Error Resume Next
        hidden = att.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x7FFE000B")
        cid = att.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F")
        If Len(NzS(cid)) = 0 Then cid = att.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001E")
        On Error GoTo 0
        Err.Clear
        fn = NzS(att.FileName)
        ' Inline (embedded in the HTML body) = has a Content-ID, or is hidden.
        ' Those are NOT document attachments, so don't save or list them.
        isInline = (Len(NzS(cid)) > 0) Or hidden
        If (Not isInline) And Len(fn) > 0 Then
            If n = 0 Then EnsureFolder attDir
            safe = SafeFileName(fn)
            outPath = attDir & "\" & safe
            k = 1
            Do While g_FSO.FileExists(outPath)
                outPath = attDir & "\" & P2(k) & "_" & safe : k = k + 1
            Loop
            On Error Resume Next
            att.SaveAsFile outPath
            If Err.Number = 0 Then
                n = n + 1
                If Len(names) > 0 Then names = names & vbLf
                names = names & fn        ' original name, exactly as attached
            End If
            Err.Clear
            On Error GoTo 0
        End If
    Next
    namesOut = names
    SaveAttachments = n
End Function

' Replace cid: refs with base64 data: URIs from embedded image attachments.
Function InlineCidImages(mi, html)
    InlineCidImages = html
    On Error Resume Next
    If mi.Attachments.Count = 0 Then On Error GoTo 0 : Exit Function
    Dim tmpDir : tmpDir = g_FSO.GetSpecialFolder(2).Path
    Dim att, cid, tmpPath, b64, ext, mime
    For Each att In mi.Attachments
        cid = ""
        cid = att.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F")
        If Len(cid) = 0 Then cid = att.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001E")
        Err.Clear
        cid = Replace(Replace(NzS(cid), "<", ""), ">", "")
        If Len(cid) > 0 And InStr(html, "cid:" & cid) > 0 Then
            tmpPath = tmpDir & "\msync_att_" & att.Index & "_" & SafeFileName(NzS(att.FileName))
            att.SaveAsFile tmpPath
            If Err.Number = 0 Then
                b64 = B64File(tmpPath)
                g_FSO.DeleteFile tmpPath, True
                ext = LCase(g_FSO.GetExtensionName(NzS(att.FileName)))
                mime = MimeFor(ext)
                If Len(b64) > 0 Then html = Replace(html, "cid:" & cid, "data:" & mime & ";base64," & b64)
            End If
            Err.Clear
        End If
    Next
    On Error GoTo 0
    InlineCidImages = html
End Function

' ============================================================================
'  Index  (rebuilt from the WMETA blocks of every .html)
' ============================================================================
Sub RebuildIndex()
    Dim indexPath : indexPath = SYNC_DIR & "\_index.tsv"
    Dim out
    out = "filename" & vbTab & "received" & vbTab & "from_name" & vbTab & "subject" & vbTab & _
          "folder" & vbTab & "categories" & vbTab & "has_attachments" & vbTab & "superhuman" & vbCrLf

    Dim folder : Set folder = g_FSO.GetFolder(SYNC_DIR)
    Dim f, meta
    For Each f In folder.Files
        If LCase(g_FSO.GetExtensionName(f.Name)) = "html" And Left(f.Name, 1) <> "_" Then
            Set meta = ReadWMeta(f.Path)
            out = out & f.Name & vbTab & meta("received") & vbTab & Clean(meta("from_name")) & vbTab & _
                  Clean(meta("subject")) & vbTab & Clean(meta("folder")) & vbTab & Clean(meta("categories")) & vbTab & _
                  meta("has_attachments") & vbTab & meta("superhuman") & vbCrLf
        End If
    Next
    WriteUtf8NoBom indexPath, out
End Sub

' Parse the <!--WMETA ... --> block from the top of an .html (reads only the head).
Function ReadWMeta(path)
    Dim m : Set m = CreateObject("Scripting.Dictionary")
    m("received")="" : m("from_name")="" : m("subject")="" : m("folder")=""
    m("categories")="" : m("has_attachments")="" : m("entryid")="" : m("superhuman")=""
    On Error Resume Next
    Dim a : Set a = CreateObject("ADODB.Stream")
    a.Type = 2 : a.Open : a.Charset = "utf-8" : a.LoadFromFile path
    Dim head : head = a.ReadText(8192)
    a.Close
    On Error GoTo 0
    Dim s : s = InStr(head, "<!--WMETA")
    If s = 0 Then Set ReadWMeta = m : Exit Function
    Dim e : e = InStr(s, head, "-->")
    If e = 0 Then e = Len(head)
    Dim block : block = Mid(head, s, e - s)
    Dim lines : lines = Split(block, vbLf)
    Dim i, ln, k, v, c
    For i = 0 To UBound(lines)
        ln = Replace(lines(i), vbCr, "")
        c = InStr(ln, ":")
        If c > 0 Then
            k = Trim(Left(ln, c - 1)) : v = Trim(Mid(ln, c + 1))
            If m.Exists(k) Then m(k) = v
        End If
    Next
    Set ReadWMeta = m
End Function

' ============================================================================
'  /migrate : legacy <base>.txt -> <base>.html, lossless, then delete the .txt
' ============================================================================
Sub MigrateTxtToHtml()
    Dim folder : Set folder = g_FSO.GetFolder(SYNC_DIR)
    Dim files : Set files = folder.Files
    Dim f, base, txtPath, htmlPath
    Dim nSynth, nDelTxt
    nSynth = 0 : nDelTxt = 0

    ' snapshot names first (we mutate the folder while iterating)
    Dim list() : ReDim list(1000) : Dim cnt : cnt = 0
    For Each f In files
        If LCase(g_FSO.GetExtensionName(f.Name)) = "txt" And Left(f.Name, 1) <> "_" Then
            If cnt > UBound(list) Then ReDim Preserve list(cnt + 1000)
            list(cnt) = f.Name : cnt = cnt + 1
        End If
    Next

    Dim i, needWrite
    For i = 0 To cnt - 1
        base = Left(list(i), Len(list(i)) - 4)
        txtPath = SYNC_DIR & "\" & list(i)
        htmlPath = SYNC_DIR & "\" & base & ".html"
        needWrite = True
        If g_FSO.FileExists(htmlPath) Then needWrite = Not HtmlHasWMeta(htmlPath)
        If needWrite Then
            Dim fld, body
            Set fld = NewMeta()
            fld("base") = base
            body = ParseTxt(txtPath, fld)
            SetAttFieldsFromDisk fld
            WriteUtf8 htmlPath, BuildSynthHtml(fld, body)
            nSynth = nSynth + 1
        End If
        g_FSO.DeleteFile txtPath, True
        nDelTxt = nDelTxt + 1
    Next

    LogLine "MIGRATE  synth_html=" & nSynth & " deleted_txt=" & nDelTxt
    WScript.Echo "Migrate done.  html written=" & nSynth & "  txt deleted=" & nDelTxt
End Sub

Function HtmlHasWMeta(path)
    HtmlHasWMeta = False
    On Error Resume Next
    Dim a : Set a = CreateObject("ADODB.Stream")
    a.Type = 2 : a.Open : a.Charset = "utf-8" : a.LoadFromFile path
    Dim head : head = a.ReadText(8192)
    a.Close
    On Error GoTo 0
    HtmlHasWMeta = (InStr(head, "<!--WMETA") > 0)
End Function

' Parse a legacy .txt into fld(...) + return the body text.
Function ParseTxt(path, fld)
    Dim body : body = ""
    On Error Resume Next
    Dim a : Set a = CreateObject("ADODB.Stream")
    a.Type = 2 : a.Open : a.Charset = "Windows-1252" : a.LoadFromFile path
    Dim all : all = a.ReadText
    a.Close
    On Error GoTo 0

    Dim lines : lines = Split(all, vbLf)
    Dim i, ln, inBody, bodyArr, bn
    inBody = False : bn = 0
    ReDim bodyArr(UBound(lines))
    For i = 0 To UBound(lines)
        ln = lines(i)
        If Right(ln, 1) = vbCr Then ln = Left(ln, Len(ln) - 1)
        If inBody Then
            bodyArr(bn) = ln
            bn = bn + 1
        ElseIf Left(ln, 10) = "----------" Then
            inBody = True
        ElseIf Left(ln, 8) = "EntryID:" Then
            fld("entryid") = Trim(Mid(ln, 9))
        ElseIf Left(ln, 11) = "Superhuman:" Then
            fld("superhuman") = Trim(Mid(ln, 12))
        ElseIf Left(ln, 5) = "From:" Then
            fld("from") = Trim(Mid(ln, 6))
        ElseIf Left(ln, 3) = "To:" Then
            fld("to") = Trim(Mid(ln, 4))
        ElseIf Left(ln, 3) = "Cc:" Then
            fld("cc") = Trim(Mid(ln, 4))
        ElseIf Left(ln, 5) = "Date:" Then
            fld("sent") = Trim(Mid(ln, 6))
        ElseIf Left(ln, 8) = "Subject:" Then
            fld("subject") = Trim(Mid(ln, 9))
        ElseIf Left(ln, 7) = "Folder:" Then
            fld("folder") = Trim(Mid(ln, 8))
        ElseIf Left(ln, 11) = "Categories:" Then
            fld("categories") = Trim(Mid(ln, 12))
        ElseIf Left(ln, 12) = "Attachments:" Then
            fld("attachments") = "(see " & ATT_SUBDIR & ")"
        End If
    Next
    If bn > 0 Then
        ReDim Preserve bodyArr(bn - 1)
        body = Join(bodyArr, vbCrLf)
    End If
    ParseTxt = body
End Function

' ============================================================================
'  Superhuman thread URL
' ============================================================================
Function SuperhumanURL(mi)
    Dim cid : cid = SuperhumanConvId(mi)
    If Len(cid) = 0 Then SuperhumanURL = "" : Exit Function
    ' superhuman:// protocol opens the desktop app directly (no browser "opening in
    ' Superhuman" hand-off tab). Verified working.
    SuperhumanURL = "superhuman://" & SUPERHUMAN_ACCOUNT & "/thread/" & cid
End Function

Function SuperhumanConvId(mi)
    SuperhumanConvId = ""
    On Error Resume Next
    Dim cb
    cb = mi.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x30130102")
    If Err.Number <> 0 Then Err.Clear : On Error GoTo 0 : Exit Function
    Dim n : n = UBound(cb) - LBound(cb) + 1
    If Err.Number <> 0 Then Err.Clear : On Error GoTo 0 : Exit Function
    If n <= 0 Then On Error GoTo 0 : Exit Function

    Dim g : g = MAILBOX_GUID
    Dim sHdr, i
    sHdr = ChrW(0) & ChrW(4) & ChrW(Len(g)) & ChrW(0)
    For i = 1 To Len(g) : sHdr = sHdr & ChrW(Asc(Mid(g, i, 1))) : Next
    sHdr = sHdr & ChrW(0) & ChrW(n And 255) & ChrW((n \ 256) And 255)

    Dim comb : Set comb = CreateObject("ADODB.Stream")
    comb.Type = 1 : comb.Open
    comb.Write StrToBytes(sHdr)
    comb.Write cb
    comb.Position = 0
    Dim allBytes : allBytes = comb.Read
    comb.Close

    Dim s : s = B64Bytes(allBytes)
    s = Replace(s, "+", "_") : s = Replace(s, "/", "-")
    If Err.Number <> 0 Then Err.Clear : s = ""
    On Error GoTo 0
    SuperhumanConvId = s
End Function

Function StrToBytes(s)
    Dim a : Set a = CreateObject("ADODB.Stream")
    a.Type = 2 : a.Open : a.Charset = "iso-8859-1"
    a.WriteText s
    a.Position = 0 : a.Type = 1
    StrToBytes = a.Read
    a.Close
End Function

Function B64Bytes(bytes)
    Dim xml : Set xml = CreateObject("Msxml2.DOMDocument.6.0")
    If xml Is Nothing Then Set xml = CreateObject("Msxml2.DOMDocument")
    Dim node : Set node = xml.createElement("b64")
    node.DataType = "bin.base64"
    node.nodeTypedValue = bytes
    Dim o : o = node.Text
    o = Replace(o, vbCr, "") : o = Replace(o, vbLf, "") : o = Replace(o, " ", "")
    B64Bytes = o
End Function

Function B64File(path)
    B64File = ""
    On Error Resume Next
    Dim a : Set a = CreateObject("ADODB.Stream")
    a.Type = 1 : a.Open : a.LoadFromFile path
    Dim bytes : bytes = a.Read
    a.Close
    B64File = B64Bytes(bytes)
    If Err.Number <> 0 Then Err.Clear : B64File = ""
    On Error GoTo 0
End Function

' ============================================================================
'  Small helpers
' ============================================================================
Function NewMeta()
    Dim m : Set m = CreateObject("Scripting.Dictionary")
    Dim keys, k
    keys = Array("base","entryid","superhuman","outlook","from","sent","to","cc","subject","folder","categories","att_html","has_att")
    For Each k In keys : m(k) = "" : Next
    Set NewMeta = m
End Function

Function HasCategory(mi, cat)
    HasCategory = (InStr(LCase(NzS(mi.Categories)), LCase(cat)) > 0)
End Function

Function IsSelfReminder(mi)
    IsSelfReminder = False
    If Len(g_MyName) = 0 Then Exit Function
    If NzS(mi.SenderName) <> g_MyName Then Exit Function
    If mi.Recipients.Count = 0 Then Exit Function
    Dim rcp
    For Each rcp In mi.Recipients
        If LCase(NzS(rcp.Name)) <> LCase(g_MyName) Then Exit Function
    Next
    IsSelfReminder = True
End Function

Function SafeSender(mi)
    SafeSender = ""
    On Error Resume Next
    SafeSender = mi.SenderEmailAddress
    On Error GoTo 0
End Function

' Build "Name <smtp>; Name <smtp>" lists for To and Cc by resolving each
' recipient's SMTP (PR_SMTP_ADDRESS), even for Exchange recipients. Falls back to
' mi.To / mi.CC display-name strings if recipient resolution yields nothing.
Sub ResolveRecipients(mi, ByRef toStr, ByRef ccStr)
    toStr = "" : ccStr = ""
    On Error Resume Next
    Dim rcp, nm, sm, a2, disp
    For Each rcp In mi.Recipients
        nm = NzS(rcp.Name)
        sm = NzS(rcp.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x39FE001F"))
        Err.Clear
        If Len(sm) = 0 Or InStr(sm, "@") = 0 Then
            a2 = NzS(rcp.Address)
            If InStr(a2, "@") > 0 Then sm = a2 Else sm = ""
        End If
        If Len(sm) > 0 Then disp = nm & " <" & sm & ">" Else disp = nm
        If rcp.Type = 2 Then            ' olCC
            If Len(ccStr) > 0 Then ccStr = ccStr & "; "
            ccStr = ccStr & disp
        Else                            ' olTo (and anything else)
            If Len(toStr) > 0 Then toStr = toStr & "; "
            toStr = toStr & disp
        End If
    Next
    On Error GoTo 0
    If Len(toStr) = 0 Then toStr = NzS(mi.To)
    If Len(ccStr) = 0 Then ccStr = NzS(mi.CC)
End Sub

' Filename-safe slug of the subject: strip invalid chars, collapse spaces, cap length.
Function SubjectSlug(s)
    Dim r : r = NzS(s)
    r = Replace(r, vbTab, " ") : r = Replace(r, vbCr, " ") : r = Replace(r, vbLf, " ")
    Dim bad, i
    bad = Array("<", ">", ":", """", "/", "\", "|", "?", "*")
    For i = LBound(bad) To UBound(bad) : r = Replace(r, CStr(bad(i)), "") : Next
    Do While InStr(r, "  ") > 0 : r = Replace(r, "  ", " ") : Loop
    r = Trim(r)
    If Len(r) > 60 Then r = Trim(Left(r, 60))
    If Len(r) = 0 Then r = "(no subject)"
    SubjectSlug = r
End Function

' Real SMTP address of the sender, even for Exchange (EX) senders where
' SenderEmailAddress returns an /O=EXCHANGELABS/... DN. Uses PR_SENDER_SMTP_ADDRESS,
' falls back to sent-representing SMTP, then to SenderEmailAddress.
Function SenderSmtp(mi)
    Dim a : a = ""
    On Error Resume Next
    a = mi.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x5D01001F")
    If Len(NzS(a)) = 0 Then a = mi.PropertyAccessor.GetProperty("http://schemas.microsoft.com/mapi/proptag/0x5D02001F")
    On Error GoTo 0
    Err.Clear
    a = NzS(a)
    If Len(a) = 0 Or InStr(a, "@") = 0 Then a = NzS(SafeSender(mi))   ' fallback (skip DN-only)
    SenderSmtp = a
End Function

' Outlook-on-the-web (OWA) deep link to open this message online.
' TODO: format pending one live OWA message URL to reverse-engineer the item id
' (same approach used for the Superhuman link). Returns "" until then.
Function OwaUrl(mi)
    OwaUrl = ""
End Function

Function HtmlEscape(s)
    Dim r : r = NzS(s)
    r = Replace(r, "&", "&amp;") : r = Replace(r, "<", "&lt;")
    r = Replace(r, ">", "&gt;")  : r = Replace(r, """", "&quot;")
    HtmlEscape = r
End Function

Function MetaClean(s)
    Dim r : r = NzS(s)
    r = Replace(r, vbCr, " ") : r = Replace(r, vbLf, " ") : r = Replace(r, vbTab, " ")
    r = Replace(r, "-->", "--&gt;")
    MetaClean = r
End Function

Function Clean(s)
    Dim r : r = Replace(NzS(s), vbTab, " ")
    r = Replace(r, vbCrLf, " | ") : r = Replace(r, vbCr, " | ") : r = Replace(r, vbLf, " | ")
    Clean = r
End Function

Function IIfStr(cond, a, b)
    If cond Then IIfStr = a Else IIfStr = b
End Function

Function MimeFor(ext)
    Select Case ext
        Case "png"          : MimeFor = "image/png"
        Case "jpg", "jpeg"  : MimeFor = "image/jpeg"
        Case "gif"          : MimeFor = "image/gif"
        Case "bmp"          : MimeFor = "image/bmp"
        Case "tif", "tiff"  : MimeFor = "image/tiff"
        Case "svg"          : MimeFor = "image/svg+xml"
        Case "webp"         : MimeFor = "image/webp"
        Case "ico"          : MimeFor = "image/x-icon"
        Case Else           : MimeFor = "application/octet-stream"
    End Select
End Function

Function SafeFileName(s)
    Dim r, i, bad
    r = NzS(s)
    bad = Array("<", ">", ":", """", "/", "\", "|", "?", "*", vbCr, vbLf, vbTab)
    For i = LBound(bad) To UBound(bad) : r = Replace(r, CStr(bad(i)), "_") : Next
    If Len(r) > 180 Then r = Left(r, 180)
    SafeFileName = r
End Function

Function NzS(v)
    If IsNull(v) Then NzS = "" Else NzS = CStr(v)
End Function

Sub EnsureFolder(p)
    If Not g_FSO.FolderExists(p) Then
        Dim parent : parent = g_FSO.GetParentFolderName(p)
        If Not g_FSO.FolderExists(parent) Then EnsureFolder parent
        g_FSO.CreateFolder p
    End If
End Sub

Sub WriteUtf8(path, content)
    Dim a : Set a = CreateObject("ADODB.Stream")
    a.Type = 2 : a.Open : a.Charset = "utf-8"
    a.WriteText content
    a.SaveToFile path, 2
    a.Close
End Sub

Sub WriteUtf8NoBom(path, content)
    Dim a : Set a = CreateObject("ADODB.Stream")
    a.Type = 2 : a.Open : a.Charset = "utf-8"
    a.WriteText content
    a.Position = 0 : a.Type = 1 : a.Position = 3      ' skip UTF-8 BOM
    Dim b : b = a.Read
    a.Close
    Dim o : Set o = CreateObject("ADODB.Stream")
    o.Type = 1 : o.Open : o.Write b : o.SaveToFile path, 2 : o.Close
End Sub

Sub LogLine(msg)
    On Error Resume Next
    Dim ts : Set ts = g_FSO.OpenTextFile(LOG_PATH, 8, True, False)
    ts.WriteLine FmtStamp(Now) & "  " & msg
    ts.Close
    On Error GoTo 0
End Sub

Function P2(x)
    P2 = Right("0" & x, 2)
End Function

Function FmtDate(d)
    FmtDate = Year(d) & "-" & P2(Month(d)) & "-" & P2(Day(d))
End Function

Function FmtStamp(d)
    FmtStamp = FmtDate(d) & " " & P2(Hour(d)) & ":" & P2(Minute(d))
End Function

Function FmtFileStamp(d)
    FmtFileStamp = FmtDate(d) & "_" & P2(Hour(d)) & P2(Minute(d))
End Function

Function FmtRestrict(d)
    Dim h, ap
    h = Hour(d) : ap = "AM"
    If h = 0 Then
        h = 12
    ElseIf h = 12 Then
        ap = "PM"
    ElseIf h > 12 Then
        h = h - 12 : ap = "PM"
    End If
    FmtRestrict = Month(d) & "/" & Day(d) & "/" & Year(d) & " " & h & ":" & P2(Minute(d)) & " " & ap
End Function
