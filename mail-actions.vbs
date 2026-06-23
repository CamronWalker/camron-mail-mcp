' ============================================================================
' mail-actions.vbs   —   Camron Mail MCP / Outlook COM action runner
'
' Usage:  cscript //nologo mail-actions.vbs <mode> <entryId>
'
'   mode archive  — move the message to the Archive folder in its own store
'   mode display  — open the message in the Outlook reading pane
'
' Attaches to the *running* Outlook instance (GetObject) — requires Outlook
' to already be open.  Echoes "OK" on success, "ERR <description>" + Quit 1
' on any failure.
'
' Mirror of SyncAllMail.vbs COM-attach pattern.
' ============================================================================

On Error Resume Next

' --- Args -------------------------------------------------------------------
Dim mode, id
mode = ""
id   = ""

If WScript.Arguments.Count >= 1 Then mode = LCase(Trim(WScript.Arguments(0)))
If WScript.Arguments.Count >= 2 Then id   = Trim(WScript.Arguments(1))

If Len(mode) = 0 Or Len(id) = 0 Then
    WScript.Echo "ERR usage: mail-actions.vbs <mode> <entryId>"
    WScript.Quit 1
End If

' --- Attach to running Outlook ----------------------------------------------
Dim ol
Set ol = GetObject(, "Outlook.Application")
If Err.Number <> 0 Then
    WScript.Echo "ERR could not attach to Outlook: " & Err.Description
    WScript.Quit 1
End If
If ol Is Nothing Then
    WScript.Echo "ERR Outlook is not running"
    WScript.Quit 1
End If
Err.Clear

Dim ns
Set ns = ol.GetNamespace("MAPI")
If Err.Number <> 0 Then
    WScript.Echo "ERR GetNamespace failed: " & Err.Description
    WScript.Quit 1
End If
Err.Clear

' --- Resolve the message item -----------------------------------------------
Dim mi
Set mi = ns.GetItemFromID(id)
If Err.Number <> 0 Then
    WScript.Echo "ERR GetItemFromID failed: " & Err.Description
    WScript.Quit 1
End If
If mi Is Nothing Then
    WScript.Echo "ERR item not found for id: " & id
    WScript.Quit 1
End If
Err.Clear

' ============================================================================
'  Dispatch on mode
' ============================================================================
If mode = "archive" Then

    ' Locate the Archive folder in the *message's own store* ------------------
    ' (Outlook may have multiple accounts; use mi.Parent.Store, not the
    '  default store, so we move it within the right account.)
    Dim storeRoot
    Set storeRoot = mi.Parent.Store.GetRootFolder
    If Err.Number <> 0 Or storeRoot Is Nothing Then
        Err.Clear
        WScript.Echo "ERR could not get root folder of message store: " & Err.Description
        WScript.Quit 1
    End If
    Err.Clear

    Dim archiveFolder
    Set archiveFolder = Nothing

    Dim sub1
    For Each sub1 In storeRoot.Folders
        If LCase(sub1.Name) = "archive" Then
            Set archiveFolder = sub1
            Exit For
        End If
    Next
    If Err.Number <> 0 Then Err.Clear

    If archiveFolder Is Nothing Then
        WScript.Echo "ERR no Archive folder found in message store"
        WScript.Quit 1
    End If

    mi.Move archiveFolder
    If Err.Number <> 0 Then
        WScript.Echo "ERR Move failed: " & Err.Description
        WScript.Quit 1
    End If
    Err.Clear

    WScript.Echo "OK"

ElseIf mode = "display" Then

    mi.Display
    If Err.Number <> 0 Then
        WScript.Echo "ERR Display failed: " & Err.Description
        WScript.Quit 1
    End If
    Err.Clear

    WScript.Echo "OK"

Else
    WScript.Echo "ERR unknown mode: " & mode
    WScript.Quit 1
End If
