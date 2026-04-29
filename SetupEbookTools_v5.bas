Option Explicit

' =============================================================================
' Locatia unde se salveaza dictionarul custom (cuvinte adaugate la runtime).
' Default: folderul in care se afla SetupEbookTools_v5.bas.
' Daca muti fisierele in alt folder, schimba aceasta cale si re-ruleaza Install_2.
' Aceasta cale este HARDCODATA in EbookTools_v7.dotm la momentul Install_2.
' =============================================================================
Private Const CUSTOM_DICT_FOLDER As String = "G:\De pus pe FTP 2\Template ebook ro ri dot\V 2026 verson 2"

Private g_InstallStep As String

Public Sub Install_2()
    On Error GoTo ErrHandler

    Dim tplDir As String
    tplDir = Environ("APPDATA") & "\Microsoft\Templates\"

    Dim srcPath As String
    Dim dstPath As String
    Dim startupPath As String
    srcPath = tplDir & "EbookTools_v4.dotm"
    dstPath = tplDir & "EbookTools_v7.dotm"
    startupPath = Application.StartupPath & "\EbookTools_v7.dotm"

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    StopRunningEbookToolsRuntime

    Dim ai As AddIn
    For Each ai In AddIns
        If StrComp(ai.Name, "EbookTools_v7.dotm", vbTextCompare) = 0 Then
            On Error Resume Next
            ai.Installed = False
            On Error GoTo ErrHandler
            Exit For
        End If
    Next ai

    If fso.FileExists(startupPath) Then
        On Error Resume Next
        fso.DeleteFile startupPath, True
        On Error GoTo ErrHandler
    End If

    If Not fso.FileExists(srcPath) Then
        MsgBox "Nu exista sursa: " & srcPath & vbCrLf & _
               "Instaleaza intai v4, apoi ruleaza Install_2.", vbExclamation, "EbookTools v7"
        Exit Sub
    End If

    ' Daca v7.dotm e deschis in Word, inchide-l intai (altfel DeleteFile esueaza)
    Dim openDoc As Document, dstName As String
    dstName = "EbookTools_v7.dotm"
    For Each openDoc In Documents
        If StrComp(openDoc.Name, dstName, vbTextCompare) = 0 Then
            On Error Resume Next
            openDoc.Close SaveChanges:=wdDoNotSaveChanges
            On Error GoTo ErrHandler
            Exit For
        End If
    Next openDoc

    If fso.FileExists(dstPath) Then
        If MsgBox("EbookTools_v7 exista deja. Suprascriu?", vbYesNo + vbQuestion, "EbookTools v7") = vbNo Then Exit Sub
        On Error Resume Next
        fso.DeleteFile dstPath, True
        If Err.Number <> 0 Then
            MsgBox "Nu pot sterge " & dstPath & vbCrLf & vbCrLf & _
                   "Cauza probabila: fisierul e inca deschis intr-o instanta de Word." & vbCrLf & _
                   "Inchide MANUAL toate ferestrele cu EbookTools_v7.dotm si reincearca.", _
                   vbCritical Or vbMsgBoxSetForeground, "EbookTools v7 - locked"
            Exit Sub
        End If
        On Error GoTo ErrHandler
    End If

    Application.ScreenUpdating = False

    Dim doc As Document
    Set doc = Documents.Open(FileName:=srcPath, AddToRecentFiles:=False, Visible:=True)
    doc.SaveAs2 FileName:=dstPath, FileFormat:=15

    Dim vbProj As Object
    Set vbProj = doc.VBProject
    On Error Resume Next
    vbProj.Name = "EbookToolsV7"
    On Error GoTo ErrHandler

    g_InstallStep = "UpsertAIModule": UpsertAIModule vbProj
    g_InstallStep = "UpsertChecklistModule": UpsertChecklistModule vbProj
    g_InstallStep = "UpsertChecklistForm": UpsertChecklistForm vbProj
    g_InstallStep = "UpsertAddWordForm": UpsertAddWordForm vbProj
    g_InstallStep = "AddAIButtonToForm": AddAIButtonToForm vbProj
    g_InstallStep = "AddDictButtonToForm": AddDictButtonToForm vbProj
    g_InstallStep = "PatchFormTargetDocument": PatchFormTargetDocument vbProj
    g_InstallStep = "NormalizeFormLayout": NormalizeFormLayout vbProj
    g_InstallStep = "UpdateThisDocumentAutoOpen": UpdateThisDocumentAutoOpen vbProj
    g_InstallStep = "PatchMainModuleSyntax": PatchMainModuleSyntax vbProj
    g_InstallStep = "UpsertNormalHotkeyBridge": UpsertNormalHotkeyBridge
    g_InstallStep = ""

    doc.Save
    doc.Close SaveChanges:=False

    g_InstallStep = "CopyAddInToStartup"
    On Error Resume Next
    fso.CopyFile dstPath, startupPath, True
    On Error GoTo ErrHandler

    g_InstallStep = "InstallGlobalAddIn"
    On Error Resume Next
    For Each ai In AddIns
        If StrComp(ai.Name, "EbookTools_v7.dotm", vbTextCompare) = 0 Then
            ai.Installed = False
            Exit For
        End If
    Next ai
    On Error GoTo ErrHandler

    On Error Resume Next
    If fso.FileExists(startupPath) Then
        AddIns.Add FileName:=startupPath, Install:=True
    Else
        AddIns.Add FileName:=dstPath, Install:=True
    End If
    On Error GoTo ErrHandler
    g_InstallStep = ""

    Application.ScreenUpdating = True

    MsgBox "EbookTools v7.0.0 a fost creat cu succes." & vbCrLf & vbCrLf & _
           "Locatie: " & dstPath & vbCrLf & _
           "Startup: " & startupPath & vbCrLf & vbCrLf & _
           "Instalat ca Word add-in global in Startup; nu mai trebuie deschis ca document." & vbCrLf & _
           "Pentru buton in Quick Access Toolbar: File -> Options -> Quick Access Toolbar -> Macros." & vbCrLf & _
           "Alege Normal.NewMacros.DeschideEbookTools si apasa Add." & vbCrLf & _
           "Alternativ: Alt+F8 -> NewMacros.DeschideEbookTools." & vbCrLf & vbCrLf & _
           "NOU in v7: Adauga cuvinte in dictionar la runtime!" & vbCrLf & _
           "  - Buton ""Adauga cuvant in DEX"" pe formular" & vbCrLf & _
           "  - Sau: selecteaza un cuvant in document, apasa Ctrl+Alt+Q" & vbCrLf & _
           "  - Ctrl+Shift+F10 arata/ascunde meniul principal EbookTools" & vbCrLf & _
           "  - Cuvintele se salveaza in:" & vbCrLf & _
           "    " & CUSTOM_DICT_FOLDER & "\custom_dictionary.txt" & vbCrLf & _
           "    (acelasi folder cu SetupEbookTools_v5.bas)" & vbCrLf & vbCrLf & _
           "Diacritice offline (132 cuvinte hardcodate + custom user) in butonul Diacritice RO." & vbCrLf & _
           "Loader vizual peste FINALIZEAZA TOT in timp real." & vbCrLf & _
           "AI: Qwen LLM local (qwen2.5:3b-instruct rapid sau 7b-instruct mai bun), rulat via Ollama." & vbCrLf & _
           "Fallback automat: LanguageTool cloud (daca Qwen nu ruleaza)." & vbCrLf & vbCrLf & _
           "Test rapid AI: Alt+F8 -> TestAI_Diagnostic -> Run", vbInformation Or vbMsgBoxSetForeground, "Install_2 gata"
    Exit Sub

ErrHandler:
    Dim errNum As Long
    Dim errDesc As String
    Dim errSrc As String
    Dim errWhere As String
    errNum = Err.Number
    errDesc = Err.Description
    errSrc = Err.Source
    errWhere = g_InstallStep
    On Error Resume Next
    Application.ScreenUpdating = True
    If Not doc Is Nothing Then doc.Close SaveChanges:=False
    MsgBox "Eroare Install_2 [" & errNum & "]: " & errDesc & vbCrLf & _
           "Sursa: " & errSrc & vbCrLf & _
           "Pas: " & errWhere & vbCrLf & vbCrLf & _
           "Verifica Trust access to VBA project.", vbCritical, "EbookTools v7"
End Sub

Private Sub StopRunningEbookToolsRuntime()
    On Error Resume Next
    Application.Run "EbookToolsV7.EbookTools_Checklist.StopAddWordHotkeyWatcher"
    Application.Run "EbookToolsV7.EbookTools_Checklist.HideMainEbookForm"
    Dim uf As Object
    For Each uf In VBA.UserForms
        If LCase$(uf.Name) = "frmebooktools" Then Unload uf
    Next uf
    DoEvents
    On Error GoTo 0
End Sub

Private Sub PatchFormTargetDocument(vbProj As Object)
    On Error GoTo SafeExit

    Dim cm As Object
    Dim code As String
    Dim patched As String

    Set cm = vbProj.VBComponents("frmEbookTools").CodeModule
    If cm.CountOfLines = 0 Then Exit Sub

    code = cm.Lines(1, cm.CountOfLines)
    patched = code

    patched = Replace(patched, "Private m_TargetDoc As String" & vbCrLf & vbCrLf, "", , , vbTextCompare)
    patched = Replace(patched, "m_TargetDoc = newDoc.Name", "Me.Tag = newDoc.Name", , , vbTextCompare)
    patched = Replace(patched, "If Len(m_TargetDoc) = 0 Then Exit Sub", "If Len(Me.Tag) = 0 Then Exit Sub", , , vbTextCompare)
    patched = Replace(patched, "Documents(m_TargetDoc).Activate", "Documents(CStr(Me.Tag)).Activate", , , vbTextCompare)

    If InStr(1, patched, "Private Sub EnsureTargetDocActive()", vbTextCompare) = 0 Then
        Dim targetBlock As String
        targetBlock = "Private Sub EnsureTargetDocActive()" & vbCrLf
        targetBlock = targetBlock & "    On Error Resume Next" & vbCrLf
        targetBlock = targetBlock & "    If Len(Me.Tag) = 0 Then Exit Sub" & vbCrLf
        targetBlock = targetBlock & "    Documents(CStr(Me.Tag)).Activate" & vbCrLf
        targetBlock = targetBlock & "End Sub" & vbCrLf & vbCrLf
        If InStr(1, patched, "Option Explicit", vbTextCompare) > 0 Then
            patched = Replace(patched, "Option Explicit", "Option Explicit" & vbCrLf & targetBlock, 1, 1, vbTextCompare)
        Else
            patched = targetBlock & patched
        End If
    End If

    If InStr(1, patched, "Private Sub BringWordToFront(", vbTextCompare) = 0 Then
        Dim activateBlock As String
        activateBlock = "Private Sub BringWordToFront(ByVal targetDoc As Document)" & vbCrLf
        activateBlock = activateBlock & "    On Error Resume Next" & vbCrLf
        activateBlock = activateBlock & "    If Not targetDoc Is Nothing Then targetDoc.Activate" & vbCrLf
        activateBlock = activateBlock & "    If Not ActiveWindow Is Nothing Then ActiveWindow.Activate" & vbCrLf
        activateBlock = activateBlock & "    Application.Activate" & vbCrLf
        activateBlock = activateBlock & "    If Not ActiveWindow Is Nothing Then AppActivate ActiveWindow.Caption" & vbCrLf
        activateBlock = activateBlock & "    AppActivate Application.Caption" & vbCrLf
        activateBlock = activateBlock & "    DoEvents" & vbCrLf
        activateBlock = activateBlock & "End Sub" & vbCrLf & vbCrLf
        If InStr(1, patched, "Option Explicit", vbTextCompare) > 0 Then
            patched = Replace(patched, "Option Explicit", "Option Explicit" & vbCrLf & activateBlock, 1, 1, vbTextCompare)
        Else
            patched = activateBlock & patched
        End If
    End If

    If InStr(1, patched, "Private Sub HideTemplateWindowIfNeeded(", vbTextCompare) = 0 Then
        Dim hideBlock As String
        hideBlock = "Private Sub HideTemplateWindowIfNeeded(ByVal docToHide As Document, ByVal targetDoc As Document)" & vbCrLf
        hideBlock = hideBlock & "    On Error Resume Next" & vbCrLf
        hideBlock = hideBlock & "    If targetDoc Is Nothing Then Exit Sub" & vbCrLf
        hideBlock = hideBlock & "    targetDoc.Activate" & vbCrLf
        hideBlock = hideBlock & "    Dim d As Document, w As Window" & vbCrLf
        hideBlock = hideBlock & "    For Each d In Documents" & vbCrLf
        hideBlock = hideBlock & "        If d.Name <> targetDoc.Name Then" & vbCrLf
        hideBlock = hideBlock & "            If LCase$(Right$(d.Name, 5)) = "".dotm"" Then" & vbCrLf
        hideBlock = hideBlock & "                For Each w In d.Windows" & vbCrLf
        hideBlock = hideBlock & "                    w.Visible = False" & vbCrLf
        hideBlock = hideBlock & "                    If w.Visible Then w.WindowState = wdWindowStateMinimize" & vbCrLf
        hideBlock = hideBlock & "                Next w" & vbCrLf
        hideBlock = hideBlock & "            End If" & vbCrLf
        hideBlock = hideBlock & "        End If" & vbCrLf
        hideBlock = hideBlock & "    Next d" & vbCrLf
        hideBlock = hideBlock & "    targetDoc.Activate" & vbCrLf
        hideBlock = hideBlock & "End Sub" & vbCrLf & vbCrLf
        If InStr(1, patched, "Option Explicit", vbTextCompare) > 0 Then
            patched = Replace(patched, "Option Explicit", "Option Explicit" & vbCrLf & hideBlock, 1, 1, vbTextCompare)
        Else
            patched = hideBlock & patched
        End If
    End If

    If InStr(1, patched, "For Each d In Documents", vbTextCompare) = 0 Then
        patched = Replace(patched, _
            "    If docToHide Is Nothing Then Exit Sub" & vbCrLf & _
            "    If targetDoc Is Nothing Then Exit Sub" & vbCrLf & _
            "    If docToHide.Name = targetDoc.Name Then Exit Sub" & vbCrLf & _
            "    If LCase$(Right$(docToHide.Name, 5)) <> "".dotm"" Then Exit Sub" & vbCrLf & _
            "    targetDoc.Activate" & vbCrLf & _
            "    If docToHide.Windows.Count > 0 Then docToHide.Windows(1).Visible = False", _
            "    If targetDoc Is Nothing Then Exit Sub" & vbCrLf & _
            "    targetDoc.Activate" & vbCrLf & _
            "    Dim d As Document, w As Window" & vbCrLf & _
            "    For Each d In Documents" & vbCrLf & _
            "        If d.Name <> targetDoc.Name Then" & vbCrLf & _
            "            If LCase$(Right$(d.Name, 5)) = "".dotm"" Then" & vbCrLf & _
            "                For Each w In d.Windows" & vbCrLf & _
            "                    w.Visible = False" & vbCrLf & _
            "                    If w.Visible Then w.WindowState = wdWindowStateMinimize" & vbCrLf & _
            "                Next w" & vbCrLf & _
            "            End If" & vbCrLf & _
            "        End If" & vbCrLf & _
            "    Next d" & vbCrLf & _
            "    targetDoc.Activate")
    End If

    Dim importOldSimple As String
    Dim importOldCurrent As String, importNew As String

    importOldSimple = "Private Sub btnImport_Click()" & vbCrLf
    importOldSimple = importOldSimple & "    Application.Dialogs(wdDialogFileOpen).Show" & vbCrLf
    importOldSimple = importOldSimple & "    If Documents.Count > 0 Then Me.Tag = ActiveDocument.Name" & vbCrLf
    importOldSimple = importOldSimple & "End Sub"

    importOldCurrent = "Private Sub btnImport_Click()" & vbCrLf
    importOldCurrent = importOldCurrent & "    On Error Resume Next" & vbCrLf
    importOldCurrent = importOldCurrent & "    Dim oldDoc As Document, newDoc As Document" & vbCrLf
    importOldCurrent = importOldCurrent & "    If Not ActiveDocument Is Nothing Then Set oldDoc = ActiveDocument" & vbCrLf
    importOldCurrent = importOldCurrent & "    If Application.Dialogs(wdDialogFileOpen).Show = 0 Then Exit Sub" & vbCrLf
    importOldCurrent = importOldCurrent & "    If Documents.Count = 0 Then Exit Sub" & vbCrLf
    importOldCurrent = importOldCurrent & "    Set newDoc = ActiveDocument" & vbCrLf
    importOldCurrent = importOldCurrent & "    Me.Tag = newDoc.Name" & vbCrLf
    importOldCurrent = importOldCurrent & "    If Not oldDoc Is Nothing Then" & vbCrLf
    importOldCurrent = importOldCurrent & "        If oldDoc.Name <> newDoc.Name Then" & vbCrLf
    importOldCurrent = importOldCurrent & "            Dim oldTxt As String" & vbCrLf
    importOldCurrent = importOldCurrent & "            oldTxt = Trim$(Replace(oldDoc.Range.Text, vbCr, """"))" & vbCrLf
    importOldCurrent = importOldCurrent & "            If Len(oldDoc.Path) = 0 And Len(oldTxt) = 0 Then oldDoc.Close SaveChanges:=wdDoNotSaveChanges" & vbCrLf
    importOldCurrent = importOldCurrent & "        End If" & vbCrLf
    importOldCurrent = importOldCurrent & "    End If" & vbCrLf
    importOldCurrent = importOldCurrent & "End Sub"

    importNew = "Private Sub btnImport_Click()" & vbCrLf
    importNew = importNew & "    On Error Resume Next" & vbCrLf
    importNew = importNew & "    Dim oldDoc As Document, newDoc As Document" & vbCrLf
    importNew = importNew & "    If Not ActiveDocument Is Nothing Then Set oldDoc = ActiveDocument" & vbCrLf
    importNew = importNew & "    If Application.Dialogs(wdDialogFileOpen).Show = 0 Then Exit Sub" & vbCrLf
    importNew = importNew & "    If Documents.Count = 0 Then Exit Sub" & vbCrLf
    importNew = importNew & "    Set newDoc = ActiveDocument" & vbCrLf
    importNew = importNew & "    Me.Tag = newDoc.Name" & vbCrLf
    importNew = importNew & "    If Not oldDoc Is Nothing Then" & vbCrLf
    importNew = importNew & "        If oldDoc.Name <> newDoc.Name Then" & vbCrLf
    importNew = importNew & "            Dim oldTxt As String" & vbCrLf
    importNew = importNew & "            oldTxt = Trim$(Replace(oldDoc.Range.Text, vbCr, """"))" & vbCrLf
    importNew = importNew & "            If Len(oldDoc.Path) = 0 And Len(oldTxt) = 0 Then oldDoc.Close SaveChanges:=wdDoNotSaveChanges" & vbCrLf
    importNew = importNew & "        End If" & vbCrLf
    importNew = importNew & "    End If" & vbCrLf
    importNew = importNew & "    newDoc.Activate" & vbCrLf
    importNew = importNew & "    BringWordToFront newDoc" & vbCrLf
    importNew = importNew & "    m_MainFormWantedVisible = True" & vbCrLf
    importNew = importNew & "    Application.OnTime Now + TimeSerial(0, 0, 1), ""EbookToolsV7.EbookTools_Checklist.RecreateMainEbookForm""" & vbCrLf
    importNew = importNew & "    Unload Me" & vbCrLf
    importNew = importNew & "End Sub"

    patched = Replace(patched, importOldSimple, importNew)
    patched = Replace(patched, importOldCurrent, importNew)

    Dim importStart As Long, importEnd As Long
    importStart = InStr(1, patched, "Private Sub btnImport_Click()", vbTextCompare)
    If importStart > 0 Then
        importEnd = InStr(importStart, patched, "End Sub", vbTextCompare)
        If importEnd > 0 Then
            importEnd = importEnd + Len("End Sub") - 1
            patched = Left$(patched, importStart - 1) & importNew & Mid$(patched, importEnd + 1)
        End If
    End If

    patched = Replace(patched, _
        "Private Sub btnArtefacte_Click()" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value", _
        "Private Sub btnArtefacte_Click()" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value")
    patched = Replace(patched, "    If Not ShowFirstAvailableForm(""frmArtefacteOCR"", ""ArtefacteOCR_Form"", ""frmArtefacte"") Then ArtefacteOCR", "    ShowChecklist ""artefacte"", ""Artefacte OCR""")
    patched = Replace(patched, "    ArtefacteOCR", "    ShowChecklist ""artefacte"", ""Artefacte OCR""")

    patched = Replace(patched, _
        "Private Sub btnParagrafe_Click()" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value", _
        "Private Sub btnParagrafe_Click()" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value")
    patched = Replace(patched, "    If Not ShowFirstAvailableForm(""frmParagrafeFalse"", ""ParagrafeFalse_Form"", ""frmParagrafe"") Then ParagrafeFalse", "    ShowChecklist ""paragrafe"", ""Paragrafe false""")
    patched = Replace(patched, "    ParagrafeFalse", "    ShowChecklist ""paragrafe"", ""Paragrafe false""")

    patched = Replace(patched, _
        "Private Sub btnLigaturi_Click()" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value", _
        "Private Sub btnLigaturi_Click()" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value")
    patched = Replace(patched, "    If Not ShowFirstAvailableForm(""frmLigaturiOCR"", ""LigaturiOCR_Form"", ""frmLigaturi"") Then LigaturiOCR", "    ShowChecklist ""ligaturi"", ""Legaturi OCR""")
    patched = Replace(patched, "    LigaturiOCR", "    ShowChecklist ""ligaturi"", ""Legaturi OCR""")
    patched = Replace(patched, """ligaturi"", ""Ligaturi OCR""", """ligaturi"", ""Legaturi OCR""")
    patched = Replace(patched, "ShowQuickStats ""Ligaturi OCR""", "ShowQuickStats ""Legaturi OCR""")
    patched = Replace(patched, "Application.StatusBar = ""Ligaturi...""", "Application.StatusBar = ""Legaturi...""")

    patched = Replace(patched, _
        "Private Sub btnDiacritice_Click()" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value", _
        "Private Sub btnDiacritice_Click()" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value")
    patched = Replace(patched, "    If Not ShowFirstAvailableForm(""frmDiacriticeRO"", ""DiacriticeRO_Form"", ""frmDiacritice"") Then DiacriticeRO", "    ShowChecklist ""diacritice"", ""Diacritice RO""")
    patched = Replace(patched, "    DiacriticeRO", "    ShowChecklist ""diacritice"", ""Diacritice RO""")

    patched = Replace(patched, _
        "Private Sub btnRupte_Click()" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value", _
        "Private Sub btnRupte_Click()" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value")
    patched = Replace(patched, "    If Not ShowFirstAvailableForm(""frmCuvinteRupte"", ""CuvinteRupte_Form"", ""frmRupte"") Then CuvinteRupte", "    ShowChecklist ""rupte"", ""Cuvinte rupte""")
    patched = Replace(patched, "    CuvinteRupte", "    ShowChecklist ""rupte"", ""Cuvinte rupte""")

    patched = Replace(patched, _
        "Private Sub btnFinalize_Click()" & vbCrLf & "    g_PreserveFormat = Me.chkPreserve.Value", _
        "Private Sub btnFinalize_Click()" & vbCrLf & _
        "    On Error GoTo EH" & vbCrLf & _
        "    EnsureTargetDocActive" & vbCrLf & _
        "    g_PreserveFormat = Me.chkPreserve.Value" & vbCrLf & _
        "    SetUiBusy True, ""Finalizeaza TOT: pornire...""" & vbCrLf & _
        "    FinalizeazaTot" & vbCrLf & _
        "    SetUiBusy False, ""Finalizeaza TOT: gata""" & vbCrLf & _
        "    Exit Sub" & vbCrLf & _
        "EH:" & vbCrLf & _
        "    SetUiBusy False, ""Finalizeaza TOT: eroare""" & vbCrLf & _
        "End Sub")

    patched = Replace(patched, _
        "Private Sub btnLista_Click()" & vbCrLf & "    ListaCuvinte", _
        "Private Sub btnLista_Click()" & vbCrLf & "    On Error Resume Next" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    Application.StatusBar = ""AI: initializare...""" & vbCrLf & "    DoEvents" & vbCrLf & "    CorectareAI_ApplySafe False" & vbCrLf & "End Sub")
    patched = Replace(patched, _
        "Private Sub btnLista_Click()" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    ListaCuvinte", _
        "Private Sub btnLista_Click()" & vbCrLf & "    On Error Resume Next" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    Application.StatusBar = ""AI: initializare...""" & vbCrLf & "    DoEvents" & vbCrLf & "    CorectareAI_ApplySafe False" & vbCrLf & "End Sub")

    ' Migreaza btnAI_Click vechi (CorectareAI_Gratis = preview-only) la noua logica
    ' care aplica direct pe document via CorectareAI_ApplySafe.
    patched = Replace(patched, _
        "Private Sub btnAI_Click()" & vbCrLf & "    On Error Resume Next" & vbCrLf & "    CorectareAI_Gratis" & vbCrLf & "End Sub", _
        "Private Sub btnAI_Click()" & vbCrLf & "    On Error Resume Next" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    CorectareAI_ApplySafe False" & vbCrLf & "End Sub")
    patched = Replace(patched, _
        "Private Sub btnAI_Click()" & vbCrLf & "    On Error Resume Next" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    CorectareAI_Gratis" & vbCrLf & "End Sub", _
        "Private Sub btnAI_Click()" & vbCrLf & "    On Error Resume Next" & vbCrLf & "    EnsureTargetDocActive" & vbCrLf & "    CorectareAI_ApplySafe False" & vbCrLf & "End Sub")

    If InStr(1, patched, "Private Sub SetUiBusy(", vbTextCompare) = 0 Then
        patched = patched & vbCrLf & _
            "Private Sub SetUiBusy(ByVal busy As Boolean, ByVal msg As String)" & vbCrLf & _
            "    On Error Resume Next" & vbCrLf & _
            "    Application.StatusBar = msg" & vbCrLf & _
            "    Me.btnFinalize.Enabled = Not busy" & vbCrLf & _
            "    If busy Then" & vbCrLf & _
            "        Me.btnFinalize.Caption = ""... rulez FINALIZEAZA TOT ...""" & vbCrLf & _
            "    Else" & vbCrLf & _
            "        Me.btnFinalize.Caption = ""FINALIZEAZA TOT""" & vbCrLf & _
            "    End If" & vbCrLf & _
            "    Me.btnImport.Enabled = Not busy" & vbCrLf & _
            "    Me.btnArtefacte.Enabled = Not busy" & vbCrLf & _
            "    Me.btnParagrafe.Enabled = Not busy" & vbCrLf & _
            "    Me.btnLigaturi.Enabled = Not busy" & vbCrLf & _
            "    Me.btnDiacritice.Enabled = Not busy" & vbCrLf & _
            "    Me.btnRupte.Enabled = Not busy" & vbCrLf & _
            "    Me.btnLista.Enabled = Not busy" & vbCrLf & _
            "    Me.btnAI.Enabled = Not busy" & vbCrLf & _
            "    DoEvents" & vbCrLf & _
            "End Sub" & vbCrLf
    End If

    If patched <> code Then
        cm.DeleteLines 1, cm.CountOfLines
        cm.AddFromString patched
    End If

SafeExit:
End Sub

Private Sub PatchMainModuleSyntax(vbProj As Object)
    On Error GoTo SafeExit

    Dim comp As Object
    Dim cm As Object
    Dim code As String
    Dim patched As String

    For Each comp In vbProj.VBComponents
        If comp.Type = 1 Then ' standard module
            Set cm = comp.CodeModule
            If cm.CountOfLines > 0 Then
                code = cm.Lines(1, cm.CountOfLines)
                If InStr(1, code, "ShowQuickStats(cat As String)", vbTextCompare) > 0 Then
                    patched = code

                    patched = Replace(patched, _
                        "    If g_PreserveFormat Then note = vbCrLf & ""Formatare pastrata."" & vbCrLf    MsgBox cat & "":"" & vbCrLf & tot & "" modificari ("" & g_Stats.Count & "" reguli)"" & note, vbInformation", _
                        "    If g_PreserveFormat Then note = vbCrLf & ""Formatare pastrata."" & vbCrLf" & vbCrLf & "    MsgBox cat & "":"" & vbCrLf & tot & "" modificari ("" & g_Stats.Count & "" reguli)"" & note, vbInformation")

                    Dim pbrk As String, pmod As String
                    pbrk = "p" & ChrW(&H103) & "strat" & ChrW(&H103)
                    pmod = "modific" & ChrW(&H103) & "ri"
                    patched = Replace(patched, _
                        "    If g_PreserveFormat Then note = vbCrLf & ""Formatare " & pbrk & "."" & vbCrLf    MsgBox cat & "":"" & vbCrLf & tot & "" " & pmod & " ("" & g_Stats.Count & "" reguli)"" & note, vbInformation", _
                        "    If g_PreserveFormat Then note = vbCrLf & ""Formatare " & pbrk & "."" & vbCrLf" & vbCrLf & "    MsgBox cat & "":"" & vbCrLf & tot & "" " & pmod & " ("" & g_Stats.Count & "" reguli)"" & note, vbInformation")

                    patched = Replace(patched, "    InitStatsIfEmpty", "    InitStats")
                    patched = Replace(patched, "VBA.UserForms.Add(""frmEbookTools"").Show vbModeless", "VBA.UserForms.Add(""frmEbookTools"").Show")
                    patched = Replace(patched, "VBA.UserForms.Add(""frmEbookTools"").Show", "VBA.UserForms.Add(""frmEbookTools"").Show vbModeless")
                    patched = Replace(patched, "    ListaCuvinte", "    ' Rapoarte dezactivate")
                    patched = Replace(patched, "    If MsgBox(msg, vbInformation + vbYesNo) = vbYes Then ShowDetailedStats", "    Application.StatusBar = ""Finalizat: "" & tot & "" modificari, "" & g_Stats.Count & "" reguli, "" & Format(el, ""0.00"") & "" sec""")

                    ' Chain AI Apply Safe la finalul FinalizeazaTot (silent mode - fara MsgBox de eroare daca nu e internet)
                    If InStr(1, patched, "CorectareAI_ApplySafe True", vbTextCompare) = 0 Then
                        patched = Replace(patched, _
                            "    ShowFinalStats Timer - t" & vbCrLf & "End Sub", _
                            "    Application.StatusBar = ""AI Corectare (Qwen local)...""" & vbCrLf & _
                            "    On Error Resume Next" & vbCrLf & _
                            "    CorectareAI_ApplySafe True" & vbCrLf & _
                            "    On Error GoTo 0" & vbCrLf & _
                            "    Application.StatusBar = False" & vbCrLf & _
                            "    ShowFinalStats Timer - t" & vbCrLf & "End Sub")
                    End If

                    If InStr(1, patched, "Public Function ShowFirstAvailableForm(", vbTextCompare) = 0 Then
                        patched = Replace(patched, _
                            "Public g_PreserveFormat As Boolean" & vbCrLf & vbCrLf, _
                            "Public g_PreserveFormat As Boolean" & vbCrLf & vbCrLf & _
                            "Public Function ShowFirstAvailableForm(ParamArray names() As Variant) As Boolean" & vbCrLf & _
                            "    On Error Resume Next" & vbCrLf & _
                            "    Dim i As Long" & vbCrLf & _
                            "    For i = LBound(names) To UBound(names)" & vbCrLf & _
                            "        Err.Clear" & vbCrLf & _
                            "        VBA.UserForms.Add(CStr(names(i))).Show" & vbCrLf & _
                            "        If Err.Number = 0 Then" & vbCrLf & _
                            "            ShowFirstAvailableForm = True" & vbCrLf & _
                            "            Exit Function" & vbCrLf & _
                            "        End If" & vbCrLf & _
                            "    Next i" & vbCrLf & _
                            "    ShowFirstAvailableForm = False" & vbCrLf & _
                            "End Function" & vbCrLf & vbCrLf)
                    End If

                    If patched <> code Then
                        cm.DeleteLines 1, cm.CountOfLines
                        cm.AddFromString patched
                    End If

                    Exit For
                End If
            End If
        End If
    Next comp

SafeExit:
End Sub

Private Sub UpsertNormalHotkeyBridge()
    On Error Resume Next

    Dim vbProj As Object
    Dim comp As Object
    Dim cm As Object
    Dim pStart As Long
    Dim existing As Object
    Dim kc As Long
    Dim code As String

    Set vbProj = NormalTemplate.VBProject

    Set comp = vbProj.VBComponents("EbookTools_NormalHotkeys")
    If Not comp Is Nothing Then vbProj.VBComponents.Remove comp

    Set comp = Nothing
    Set comp = vbProj.VBComponents("NewMacros")
    If comp Is Nothing Then
        Set comp = vbProj.VBComponents.Add(1)
        comp.Name = "NewMacros"
    End If
    Set cm = comp.CodeModule

    pStart = cm.ProcStartLine("EbookTools_CtrlAltA_AddWord", 0)
    If pStart > 0 Then cm.DeleteLines pStart, cm.ProcCountLines("EbookTools_CtrlAltA_AddWord", 0)

    pStart = 0
    pStart = cm.ProcStartLine("LaunchEbookTools", 0)
    If pStart > 0 Then cm.DeleteLines pStart, cm.ProcCountLines("LaunchEbookTools", 0)

    pStart = 0
    pStart = cm.ProcStartLine("DeschideEbookTools", 0)
    If pStart > 0 Then cm.DeleteLines pStart, cm.ProcCountLines("DeschideEbookTools", 0)

    pStart = 0
    pStart = cm.ProcStartLine("EbookTools", 0)
    If pStart > 0 Then cm.DeleteLines pStart, cm.ProcCountLines("EbookTools", 0)

    pStart = 0
    pStart = cm.ProcStartLine("ToggleEbookTools", 0)
    If pStart > 0 Then cm.DeleteLines pStart, cm.ProcCountLines("ToggleEbookTools", 0)

    pStart = 0
    pStart = cm.ProcStartLine("StergeButoaneEbookToolsVechi", 0)
    If pStart > 0 Then cm.DeleteLines pStart, cm.ProcCountLines("StergeButoaneEbookToolsVechi", 0)

    code = vbCrLf
    code = code & "Public Sub LaunchEbookTools()" & vbCrLf
    code = code & "    On Error GoTo EH" & vbCrLf
    code = code & "    Dim p As String, p2 As String" & vbCrLf
    code = code & "    p = Application.StartupPath & ""\EbookTools_v7.dotm""" & vbCrLf
    code = code & "    p2 = Environ$(""APPDATA"") & ""\Microsoft\Templates\EbookTools_v7.dotm""" & vbCrLf
    code = code & "    Dim ai As AddIn, loaded As Boolean" & vbCrLf
    code = code & "    For Each ai In AddIns" & vbCrLf
    code = code & "        If StrComp(ai.Name, ""EbookTools_v7.dotm"", vbTextCompare) = 0 Then" & vbCrLf
    code = code & "            ai.Installed = True" & vbCrLf
    code = code & "            loaded = True" & vbCrLf
    code = code & "            Exit For" & vbCrLf
    code = code & "        End If" & vbCrLf
    code = code & "    Next ai" & vbCrLf
    code = code & "    If Not loaded Then" & vbCrLf
    code = code & "        If Dir$(p) <> """" Then" & vbCrLf
    code = code & "            AddIns.Add FileName:=p, Install:=True" & vbCrLf
    code = code & "        Else" & vbCrLf
    code = code & "            AddIns.Add FileName:=p2, Install:=True" & vbCrLf
    code = code & "        End If" & vbCrLf
    code = code & "    End If" & vbCrLf
    code = code & "    Application.Run ""EbookToolsV7.EbookTools_Checklist.LaunchEbookTools""" & vbCrLf
    code = code & "    Exit Sub" & vbCrLf
    code = code & "EH:" & vbCrLf
    code = code & "    MsgBox ""Nu pot porni EbookTools. Ruleaza Install_2 din nou si verifica daca exista: "" & p & vbCrLf & Err.Description, vbExclamation Or vbMsgBoxSetForeground, ""EbookTools""" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & vbCrLf
    code = code & "Public Sub DeschideEbookTools()" & vbCrLf
    code = code & "    LaunchEbookTools" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & vbCrLf
    code = code & "Public Sub EbookTools()" & vbCrLf
    code = code & "    LaunchEbookTools" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & vbCrLf
    code = code & "Public Sub ToggleEbookTools()" & vbCrLf
    code = code & "    On Error GoTo EH" & vbCrLf
    code = code & "    Dim p As String, p2 As String" & vbCrLf
    code = code & "    p = Application.StartupPath & ""\EbookTools_v7.dotm""" & vbCrLf
    code = code & "    p2 = Environ$(""APPDATA"") & ""\Microsoft\Templates\EbookTools_v7.dotm""" & vbCrLf
    code = code & "    Dim ai As AddIn, loaded As Boolean" & vbCrLf
    code = code & "    For Each ai In AddIns" & vbCrLf
    code = code & "        If StrComp(ai.Name, ""EbookTools_v7.dotm"", vbTextCompare) = 0 Then" & vbCrLf
    code = code & "            ai.Installed = True" & vbCrLf
    code = code & "            loaded = True" & vbCrLf
    code = code & "            Exit For" & vbCrLf
    code = code & "        End If" & vbCrLf
    code = code & "    Next ai" & vbCrLf
    code = code & "    If Not loaded Then" & vbCrLf
    code = code & "        If Dir$(p) <> """" Then" & vbCrLf
    code = code & "            AddIns.Add FileName:=p, Install:=True" & vbCrLf
    code = code & "        Else" & vbCrLf
    code = code & "            AddIns.Add FileName:=p2, Install:=True" & vbCrLf
    code = code & "        End If" & vbCrLf
    code = code & "    End If" & vbCrLf
    code = code & "    Application.Run ""EbookToolsV7.EbookTools_Checklist.ToggleMainEbookForm""" & vbCrLf
    code = code & "    Exit Sub" & vbCrLf
    code = code & "EH:" & vbCrLf
    code = code & "    MsgBox ""Nu pot comuta EbookTools. Ruleaza Install_2 din nou si verifica daca exista: "" & p & vbCrLf & Err.Description, vbExclamation Or vbMsgBoxSetForeground, ""EbookTools""" & vbCrLf
    code = code & "End Sub" & vbCrLf
    code = code & vbCrLf
    code = code & "Public Sub StergeButoaneEbookToolsVechi()" & vbCrLf
    code = code & "    On Error Resume Next" & vbCrLf
    code = code & "    Application.CommandBars(""EbookTools"").Delete" & vbCrLf
    code = code & "    Dim c As Object" & vbCrLf
    code = code & "    For Each c In Application.CommandBars(""Quick Access Toolbar"").Controls" & vbCrLf
    code = code & "        If c.Tag = ""EbookToolsQATLaunchButton"" Then c.Delete" & vbCrLf
    code = code & "    Next c" & vbCrLf
    code = code & "    NormalTemplate.Save" & vbCrLf
    code = code & "End Sub" & vbCrLf
    cm.AddFromString code

    Application.CustomizationContext = NormalTemplate
    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyA)
    Set existing = FindKey(kc)
    If Not existing Is Nothing Then existing.Disable
    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyQ)
    Set existing = FindKey(kc)
    If Not existing Is Nothing Then existing.Disable
    kc = BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyD)
    Set existing = FindKey(kc)
    If Not existing Is Nothing Then existing.Disable
    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyD)
    Set existing = FindKey(kc)
    If Not existing Is Nothing Then existing.Disable

    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyW)
    Set existing = FindKey(kc)
    If Not existing Is Nothing Then existing.Disable

    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyT)
    Set existing = FindKey(kc)
    If Not existing Is Nothing Then existing.Disable

    kc = BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyF10)
    Set existing = FindKey(kc)
    If Not existing Is Nothing Then existing.Disable
    KeyBindings.Add KeyCategory:=wdKeyCategoryMacro, Command:="NewMacros.ToggleEbookTools", KeyCode:=kc

    NormalTemplate.Saved = False
    NormalTemplate.Save
End Sub

Private Sub InstallEbookToolsCommandButton()
    On Error Resume Next

    Application.CustomizationContext = NormalTemplate

    Dim bar As Object
    Dim ctrl As Object

    Set bar = Application.CommandBars("EbookTools")
    If bar Is Nothing Then
        Set bar = Application.CommandBars.Add(Name:="EbookTools", Position:=1, Temporary:=False)
    End If
    bar.Visible = True

    For Each ctrl In bar.Controls
        If ctrl.Tag = "EbookToolsLaunchButton" Then ctrl.Delete
    Next ctrl

    Set ctrl = bar.Controls.Add(Type:=1, Temporary:=False)
    ctrl.Caption = "Deschide EbookTools"
    ctrl.TooltipText = "Deschide formularul EbookTools"
    ctrl.OnAction = "LaunchEbookTools"
    ctrl.Tag = "EbookToolsLaunchButton"
    ctrl.FaceId = 433
    ctrl.Style = 3

    NormalTemplate.Saved = False
    NormalTemplate.Save
End Sub

Private Sub InstallEbookToolsQuickAccessButton()
    On Error Resume Next

    Application.CustomizationContext = NormalTemplate

    Dim qat As Object
    Dim ctrl As Object

    Set qat = Application.CommandBars("Quick Access Toolbar")
    If qat Is Nothing Then Exit Sub

    For Each ctrl In qat.Controls
        If ctrl.Tag = "EbookToolsQATLaunchButton" Then ctrl.Delete
    Next ctrl

    Set ctrl = qat.Controls.Add(Type:=1, Temporary:=False)
    ctrl.Caption = "Deschide EbookTools"
    ctrl.TooltipText = "Deschide formularul EbookTools"
    ctrl.OnAction = "LaunchEbookTools"
    ctrl.Tag = "EbookToolsQATLaunchButton"
    ctrl.FaceId = 433
    ctrl.Style = 1
    ctrl.Visible = True

    NormalTemplate.Saved = False
    NormalTemplate.Save
End Sub

Private Sub InjectRibbonCustomUI(ByVal dotmPath As String)
    On Error GoTo EH

    Dim scriptPath As String
    scriptPath = CUSTOM_DICT_FOLDER & "\tools\inject_ebooktools_ribbon.ps1"

    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(scriptPath) Then Exit Sub

    Dim cmd As String
    cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File " & _
          Chr$(34) & scriptPath & Chr$(34) & " -Path " & Chr$(34) & dotmPath & Chr$(34)

    Dim sh As Object
    Set sh = CreateObject("WScript.Shell")

    Dim rc As Long
    rc = sh.Run(cmd, 0, True)
    If rc <> 0 Then Err.Raise vbObjectError + 701, "InjectRibbonCustomUI", "PowerShell a returnat codul " & rc
    Exit Sub

EH:
    MsgBox "Nu am putut adauga tab-ul Ribbon EbookTools." & vbCrLf & _
           "Instalarea continua, dar poti folosi Alt+F8 -> LaunchEbookTools." & vbCrLf & _
           Err.Description, vbExclamation Or vbMsgBoxSetForeground, "EbookTools Ribbon"
End Sub

Private Sub UpsertAIModule(vbProj As Object)
    On Error Resume Next
    vbProj.VBComponents.Remove vbProj.VBComponents("EbookTools_AI_v7")
    On Error GoTo 0

    Dim modStd As Object
    Set modStd = vbProj.VBComponents.Add(1)
    modStd.Name = "EbookTools_AI_v7"
    modStd.CodeModule.AddFromString GetAICode()
End Sub

Private Sub AddAIButtonToForm(vbProj As Object)
    On Error Resume Next
    Dim frmComp As Object
    Set frmComp = vbProj.VBComponents("frmEbookTools")
    If frmComp Is Nothing Then Exit Sub

    Dim d As Object
    Set d = frmComp.Designer

    ' Single AI button: "Corectare AI (Qwen local)"
    If Not d Is Nothing Then
        Dim btnAI As Object
        If Not ControlExists(d, "btnAI") Then
            Set btnAI = d.Controls.Add("Forms.CommandButton.1", "btnAI", True)
            btnAI.Left = 10
            btnAI.Width = 280
            btnAI.Height = 26
            btnAI.Font.Size = 9
            btnAI.Font.Bold = True
            btnAI.BackColor = RGB(180, 238, 180)
        Else
            Set btnAI = d.Controls("btnAI")
        End If
        If Not btnAI Is Nothing Then btnAI.Caption = "Corectare AI (Qwen local)"

        ' Remove obsolete second button if it exists from a previous install
        If ControlExists(d, "btnAISafe") Then
            d.Controls.Remove "btnAISafe"
        End If

        ' Loader label that overlays btnFinalize and grows from 0 to btnFinalize.Width
        ' to show real-time progress while "FINALIZEAZA TOT" runs.
        Dim lblP As Object
        If Not ControlExists(d, "lblFinalizeProgress") Then
            Set lblP = d.Controls.Add("Forms.Label.1", "lblFinalizeProgress", True)
        Else
            Set lblP = d.Controls("lblFinalizeProgress")
        End If
        If Not lblP Is Nothing Then
            lblP.Visible = False
            lblP.Caption = ""
            lblP.BackColor = RGB(60, 180, 75)
            lblP.ForeColor = RGB(255, 255, 255)
            lblP.Font.Bold = True
            lblP.Font.Size = 9
            lblP.TextAlign = 2 ' fmTextAlignCenter
            lblP.BorderStyle = 0
            lblP.Left = 10
            lblP.Top = 10
            lblP.Width = 0
            lblP.Height = 26
        End If
    End If
    On Error GoTo 0

    If frmComp Is Nothing Then Exit Sub
    Dim cm As Object
    Set cm = frmComp.CodeModule

    ' Force AI handlers (btnAI + btnLista) every install, so click can never be "dead".
    On Error Resume Next
    Dim pStart As Long, pCnt As Long
    pStart = cm.ProcStartLine("btnAI_Click", 0)
    If pStart > 0 Then
        pCnt = cm.ProcCountLines("btnAI_Click", 0)
        cm.DeleteLines pStart, pCnt
    End If
    pStart = cm.ProcStartLine("btnLista_Click", 0)
    If pStart > 0 Then
        pCnt = cm.ProcCountLines("btnLista_Click", 0)
        cm.DeleteLines pStart, pCnt
    End If
    On Error GoTo 0
    cm.AddFromString vbCrLf & _
        "Private Sub btnAI_Click()" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    EnsureTargetDocActive" & vbCrLf & _
        "    Application.StatusBar = ""AI: initializare...""" & vbCrLf & _
        "    DoEvents" & vbCrLf & _
        "    CorectareAI_ApplySafe False" & vbCrLf & _
        "End Sub" & vbCrLf & vbCrLf & _
        "Private Sub btnLista_Click()" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    EnsureTargetDocActive" & vbCrLf & _
        "    Application.StatusBar = ""AI: initializare...""" & vbCrLf & _
        "    DoEvents" & vbCrLf & _
        "    CorectareAI_ApplySafe False" & vbCrLf & _
        "End Sub"

    ' Finalize button with loader and disabled controls while running.
    ' Delete any older variants of btnFinalize_Click and the helper subs so we
    ' do not get duplicate-definition compile errors when re-installing.
    On Error Resume Next
    Dim procNames As Variant, pi As Long, pName As String
    procNames = Array("btnFinalize_Click", "SetUiBusy", "SetEnabledIfExists", _
                      "SetCaptionIfExists", "StartFinalizeProgress", _
                      "UpdateFinalizeProgress", "StopFinalizeProgress")
    For pi = LBound(procNames) To UBound(procNames)
        pName = CStr(procNames(pi))
        Do
            pStart = 0
            pStart = cm.ProcStartLine(pName, 0)
            If pStart > 0 Then
                pCnt = cm.ProcCountLines(pName, 0)
                cm.DeleteLines pStart, pCnt
            End If
        Loop While pStart > 0
    Next pi
    On Error GoTo 0
    cm.AddFromString GetFinalizeFormHooksCode()

    ' Remove obsolete btnAISafe_Click handler if present
    Dim startLine As Long, endLine As Long, totalLines As Long
    totalLines = cm.CountOfLines
    On Error Resume Next
    startLine = cm.ProcStartLine("btnAISafe_Click", 0)
    If startLine > 0 Then
        Dim cnt As Long
        cnt = cm.ProcCountLines("btnAISafe_Click", 0)
        cm.DeleteLines startLine, cnt
    End If
    On Error GoTo 0
End Sub

Private Function GetFinalizeFormHooksCode() As String
    Dim s As String
    s = vbCrLf
    s = s & "Private Sub btnFinalize_Click()" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    EnsureTargetDocActive" & vbCrLf
    s = s & "    g_PreserveFormat = Me.chkPreserve.Value" & vbCrLf
    s = s & "    SetUiBusy True, ""Finalizeaza TOT: pornire...""" & vbCrLf
    s = s & "    StartFinalizeProgress" & vbCrLf
    s = s & "    Dim cats As Variant, titles As Variant, i As Long, n As Long, totApplied As Long, cnt As Long" & vbCrLf
    s = s & "    cats = Array(""artefacte"", ""paragrafe"", ""ligaturi"", ""diacritice"", ""rupte"")" & vbCrLf
    s = s & "    titles = Array(""Artefacte OCR"", ""Paragrafe false"", ""Legaturi OCR"", ""Diacritice RO"", ""Cuvinte rupte"")" & vbCrLf
    s = s & "    n = UBound(cats) - LBound(cats) + 1" & vbCrLf
    s = s & "    For i = LBound(cats) To UBound(cats)" & vbCrLf
    s = s & "        UpdateFinalizeProgress i, n, ""Pas "" & (i + 1) & ""/"" & n & "": "" & CStr(titles(i))" & vbCrLf
    s = s & "        cnt = 0" & vbCrLf
    s = s & "        On Error Resume Next" & vbCrLf
    s = s & "        cnt = ApplyChecklistCategoryAuto(CStr(cats(i)))" & vbCrLf
    s = s & "        On Error GoTo EH" & vbCrLf
    s = s & "        totApplied = totApplied + cnt" & vbCrLf
    s = s & "        UpdateFinalizeProgress (i + 1), n, ""Gata "" & (i + 1) & ""/"" & n & "": "" & CStr(titles(i)) & "" ("" & cnt & "")""" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    UpdateFinalizeProgress n, n, ""Finalizat: "" & totApplied & "" modificari""" & vbCrLf
    s = s & "    StopFinalizeProgress" & vbCrLf
    s = s & "    SetUiBusy False, ""Finalizeaza TOT: gata (Total: "" & totApplied & "" modificari)""" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    StopFinalizeProgress" & vbCrLf
    s = s & "    SetUiBusy False, ""Finalizeaza TOT: eroare""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub StartFinalizeProgress()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Dim btn As Object, lbl As Object" & vbCrLf
    s = s & "    Set btn = Me.Controls(""btnFinalize"")" & vbCrLf
    s = s & "    Set lbl = Me.Controls(""lblFinalizeProgress"")" & vbCrLf
    s = s & "    If lbl Is Nothing Or btn Is Nothing Then Exit Sub" & vbCrLf
    s = s & "    lbl.Left = btn.Left" & vbCrLf
    s = s & "    lbl.Top = btn.Top" & vbCrLf
    s = s & "    lbl.Height = btn.Height" & vbCrLf
    s = s & "    lbl.Width = 0" & vbCrLf
    s = s & "    lbl.Caption = """"" & vbCrLf
    s = s & "    lbl.BackColor = RGB(60, 180, 75)" & vbCrLf
    s = s & "    lbl.ForeColor = RGB(255, 255, 255)" & vbCrLf
    s = s & "    lbl.Font.Bold = True" & vbCrLf
    s = s & "    lbl.Font.Size = 9" & vbCrLf
    s = s & "    lbl.TextAlign = 2" & vbCrLf
    s = s & "    lbl.Visible = True" & vbCrLf
    s = s & "    lbl.ZOrder 0" & vbCrLf
    s = s & "    Me.Repaint" & vbCrLf
    s = s & "    DoEvents" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub UpdateFinalizeProgress(ByVal stepDone As Long, ByVal totalSteps As Long, ByVal msg As String)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Dim btn As Object, lbl As Object, pct As Double" & vbCrLf
    s = s & "    Set btn = Me.Controls(""btnFinalize"")" & vbCrLf
    s = s & "    Set lbl = Me.Controls(""lblFinalizeProgress"")" & vbCrLf
    s = s & "    If totalSteps <= 0 Then totalSteps = 1" & vbCrLf
    s = s & "    pct = stepDone / totalSteps" & vbCrLf
    s = s & "    If pct < 0 Then pct = 0" & vbCrLf
    s = s & "    If pct > 1 Then pct = 1" & vbCrLf
    s = s & "    If Not (lbl Is Nothing Or btn Is Nothing) Then" & vbCrLf
    s = s & "        lbl.Width = CLng(btn.Width * pct)" & vbCrLf
    s = s & "        lbl.Caption = msg & ""  ("" & CLng(pct * 100) & ""%)""" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Application.StatusBar = msg & "" ("" & CLng(pct * 100) & ""%)""" & vbCrLf
    s = s & "    Me.Repaint" & vbCrLf
    s = s & "    DoEvents" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub StopFinalizeProgress()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Dim lbl As Object" & vbCrLf
    s = s & "    Set lbl = Me.Controls(""lblFinalizeProgress"")" & vbCrLf
    s = s & "    If lbl Is Nothing Then Exit Sub" & vbCrLf
    s = s & "    lbl.Visible = False" & vbCrLf
    s = s & "    lbl.Width = 0" & vbCrLf
    s = s & "    lbl.Caption = """"" & vbCrLf
    s = s & "    Me.Repaint" & vbCrLf
    s = s & "    DoEvents" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub SetUiBusy(ByVal busy As Boolean, ByVal msg As String)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Application.StatusBar = msg" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnFinalize"", Not busy" & vbCrLf
    s = s & "    If busy Then" & vbCrLf
    s = s & "        SetCaptionIfExists ""btnFinalize"", """"" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        SetCaptionIfExists ""btnFinalize"", ""FINALIZEAZA TOT""" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnImport"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnArtefacte"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnParagrafe"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnLigaturi"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnDiacritice"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnRupte"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnLista"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnAI"", Not busy" & vbCrLf
    s = s & "    SetEnabledIfExists ""btnAddDict"", Not busy" & vbCrLf
    s = s & "    DoEvents" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub SetEnabledIfExists(ByVal ctrlName As String, ByVal enabledVal As Boolean)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Me.Controls(ctrlName).Enabled = enabledVal" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub SetCaptionIfExists(ByVal ctrlName As String, ByVal captionVal As String)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Me.Controls(ctrlName).Caption = captionVal" & vbCrLf
    s = s & "End Sub"
    GetFinalizeFormHooksCode = s
End Function

Private Sub NormalizeFormLayout(vbProj As Object)
    On Error GoTo SafeExit

    Dim frmComp As Object
    Set frmComp = vbProj.VBComponents("frmEbookTools")
    Dim d As Object
    Set d = frmComp.Designer
    On Error Resume Next
    frmComp.Properties("StartUpPosition") = 0
    On Error GoTo SafeExit

    If Not ControlExists(d, "btnImport") Then Exit Sub

    Dim topPos As Long
    topPos = d.Controls("btnImport").Top

    PlaceButtonIfExists d, "btnImport", topPos: topPos = topPos + 30
    PlaceButtonIfExists d, "btnArtefacte", topPos: topPos = topPos + 30
    PlaceButtonIfExists d, "btnParagrafe", topPos: topPos = topPos + 30
    PlaceButtonIfExists d, "btnLigaturi", topPos: topPos = topPos + 30
    SetButtonCaptionIfExists d, "btnLigaturi", "Legaturi OCR (NOU)"
    PlaceButtonIfExists d, "btnDiacritice", topPos: topPos = topPos + 30
    SetButtonCaptionIfExists d, "btnDiacritice", "Diacritice RO (repara OCR + adauga)"
    PlaceButtonIfExists d, "btnRupte", topPos: topPos = topPos + 30
    PlaceButtonIfExists d, "btnFinalize", topPos: topPos = topPos + 30
    PlaceButtonIfExists d, "btnLista", topPos: topPos = topPos + 30
    SetButtonCaptionIfExists d, "btnLista", "Corectare AI (Qwen local)"
    SetButtonColorIfExists d, "btnLista", RGB(255, 180, 200)
    PlaceButtonIfExists d, "btnAI", topPos: topPos = topPos + 30
    SetButtonCaptionIfExists d, "btnAI", "Corectare AI (Qwen local)"
    SetButtonColorIfExists d, "btnAI", RGB(180, 238, 180)
    PlaceButtonIfExists d, "btnAddDict", topPos: topPos = topPos + 26
    SetButtonCaptionIfExists d, "btnAddDict", "Adauga cuvant in DEX (Ctrl+Alt+Q pe selectie)"
    SetButtonColorIfExists d, "btnAddDict", RGB(255, 235, 180)
    PlaceButtonIfExists d, "btnInchide", topPos

    On Error Resume Next
    frmComp.Properties("Caption") = "EbookTools v7.0.0 (Qwen integration)"
    SetButtonCaptionIfExists d, "lblTitlu", "EbookTools v7.0.0"

    ' chkPreserve este doar informational - Word pastreaza Bold/Italic NATIV
    ' la Find/Replace, indiferent de bifa. Pentru a nu mai induce in eroare:
    ' pre-bifam si dezactivam checkbox-ul, cu titlu clar.
    On Error Resume Next
    If ControlExists(d, "chkPreserve") Then
        d.Controls("chkPreserve").Value = True
        d.Controls("chkPreserve").Enabled = False
        d.Controls("chkPreserve").Caption = "Pastreaza Bold/Italic (mereu activ - Word default)"
    End If
    On Error GoTo SafeExit
    On Error GoTo SafeExit
    frmComp.Properties("Height") = topPos + 70

SafeExit:
End Sub

Private Sub PlaceButtonIfExists(designer As Object, ctrlName As String, newTop As Long)
    On Error Resume Next
    If ControlExists(designer, ctrlName) Then
        designer.Controls(ctrlName).Top = newTop
    End If
End Sub

Private Sub SetButtonCaptionIfExists(designer As Object, ctrlName As String, newCaption As String)
    On Error Resume Next
    If ControlExists(designer, ctrlName) Then
        designer.Controls(ctrlName).Caption = newCaption
    End If
End Sub

' Backward-compatible alias used by some intermediate patch versions
Private Sub SetControlCaptionIfExists(designer As Object, ctrlName As String, newCaption As String)
    SetButtonCaptionIfExists designer, ctrlName, newCaption
End Sub

Private Sub SetButtonColorIfExists(designer As Object, ctrlName As String, newColor As Long)
    On Error Resume Next
    If ControlExists(designer, ctrlName) Then
        designer.Controls(ctrlName).BackColor = newColor
    End If
End Sub

Private Sub UpdateThisDocumentAutoOpen(vbProj As Object)
    Dim cm As Object
    Set cm = vbProj.VBComponents("ThisDocument").CodeModule

    ' WIPE complet ThisDocument apoi rescriu de la zero. Asta evita End Sub orfani
    ' lasati de ProcCountLines/DeleteLines pe versiuni de Word unde delimitarea
    ' procedurilor difera (uneori End Sub e contat in proc, alteori nu).
    On Error Resume Next
    If cm.CountOfLines > 0 Then cm.DeleteLines 1, cm.CountOfLines
    On Error GoTo 0

    Dim code As String
    code = "Option Explicit" & vbCrLf & vbCrLf
    code = code & "' Cazul A: user deschide .dotm direct pentru editare" & vbCrLf
    code = code & "Private Sub Document_Open()" & vbCrLf
    code = code & "    EbookToolsAutoStart" & vbCrLf
    code = code & "End Sub" & vbCrLf & vbCrLf
    code = code & "' Cazul B: Word creeaza un document NOU pe baza acestui template (din ""New from template"")" & vbCrLf
    code = code & "Private Sub Document_New()" & vbCrLf
    code = code & "    EbookToolsAutoStart" & vbCrLf
    code = code & "End Sub" & vbCrLf & vbCrLf
    code = code & "' Centralizat: bind shortcut + bind context menu + arata formul (anti-dublu-show)" & vbCrLf
    code = code & "Private Sub EbookToolsAutoStart()" & vbCrLf
    code = code & "    On Error Resume Next" & vbCrLf
    code = code & "    BindAddDictShortcut" & vbCrLf
    code = code & "    BindContextMenuItem" & vbCrLf
    code = code & "    ShowMainEbookForm" & vbCrLf
    code = code & "End Sub" & vbCrLf & vbCrLf
    code = code & "' Porneste watcher-ul Ctrl+Alt+Q si sterge binding-urile vechi care pot da eroare." & vbCrLf
    code = code & "Private Sub BindAddDictShortcut()" & vbCrLf
    code = code & "    On Error Resume Next" & vbCrLf
    code = code & "    StartAddWordHotkeyWatcher False" & vbCrLf
    code = code & "End Sub" & vbCrLf & vbCrLf
    code = code & "' Adauga un item nou in meniul de click-dreapta pe text:" & vbCrLf
    code = code & "' ""Adauga in dictionar (DEX)"" -> deschide formul cu pre-fill din selectie" & vbCrLf
    code = code & "Private Sub BindContextMenuItem()" & vbCrLf
    code = code & "    On Error Resume Next" & vbCrLf
    code = code & "    ' Sterge instante vechi (la re-open) ca sa nu se duplice" & vbCrLf
    code = code & "    Dim ctrl As Object" & vbCrLf
    code = code & "    For Each ctrl In Application.CommandBars(""Text"").Controls" & vbCrLf
    code = code & "        If ctrl.Tag = ""EbookToolsAddWord"" Then ctrl.Delete" & vbCrLf
    code = code & "    Next ctrl" & vbCrLf
    code = code & "    Dim btn As Object" & vbCrLf
    code = code & "    Set btn = Application.CommandBars(""Text"").Controls.Add(Type:=1, Temporary:=True)" & vbCrLf
    code = code & "    btn.Caption = ""Adauga in dictionar (DEX)""" & vbCrLf
    code = code & "    btn.OnAction = ""EbookTools_Checklist.OpenAddWordFormWithSelection""" & vbCrLf
    code = code & "    btn.Tag = ""EbookToolsAddWord""" & vbCrLf
    code = code & "    btn.BeginGroup = True" & vbCrLf
    code = code & "    btn.FaceId = 235" & vbCrLf
    code = code & "End Sub"
    cm.AddFromString code
End Sub

Private Function ControlExists(designer As Object, ctrlName As String) As Boolean
    On Error Resume Next
    Dim c As Object
    Set c = designer.Controls(ctrlName)
    ControlExists = Not c Is Nothing
End Function

Private Function GetAICode() As String
    Dim s As String
    s = ""
    s = s & "Option Explicit" & vbCrLf & vbCrLf
    s = s & "Public Const OLLAMA_URL As String = ""http://localhost:11434""" & vbCrLf
    s = s & "Public Const OLLAMA_TIMEOUT_MS As Long = 30000" & vbCrLf
    s = s & "Public Const MAX_SECONDS_PER_PAGE As Double = 90#" & vbCrLf
    s = s & "Private m_OllamaModel As String" & vbCrLf
    s = s & "Public g_AICancelled As Boolean" & vbCrLf
    s = s & "#If VBA7 Then" & vbCrLf
    s = s & "    Private Declare PtrSafe Function GetAsyncKeyState Lib ""user32"" (ByVal vKey As Long) As Integer" & vbCrLf
    s = s & "    Private Declare PtrSafe Sub Sleep Lib ""kernel32"" (ByVal dwMilliseconds As Long)" & vbCrLf
    s = s & "#Else" & vbCrLf
    s = s & "    Private Declare Function GetAsyncKeyState Lib ""user32"" (ByVal vKey As Long) As Integer" & vbCrLf
    s = s & "    Private Declare Sub Sleep Lib ""kernel32"" (ByVal dwMilliseconds As Long)" & vbCrLf
    s = s & "#End If" & vbCrLf
    s = s & "Private Const VK_ESCAPE As Long = &H1B" & vbCrLf & vbCrLf
    s = s & "Public Function EscPressed() As Boolean" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    EscPressed = ((GetAsyncKeyState(VK_ESCAPE) And &H8000) <> 0)" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Public Function OLLAMA_MODEL() As String" & vbCrLf
    s = s & "    If Len(m_OllamaModel) > 0 Then" & vbCrLf
    s = s & "        OLLAMA_MODEL = m_OllamaModel" & vbCrLf
    s = s & "        Exit Function" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Dim tags As String, candidates As Variant, k As Long" & vbCrLf
    s = s & "    tags = GetOllamaTags()" & vbCrLf
    s = s & "    candidates = Array(""qwen2.5:3b-instruct"", ""qwen2.5:3b"", ""qwen2.5:7b-instruct"", ""qwen2.5:7b"", ""llama3.1:8b-instruct"", ""mistral:7b-instruct"")" & vbCrLf
    s = s & "    For k = LBound(candidates) To UBound(candidates)" & vbCrLf
    s = s & "        If InStr(1, tags, CStr(candidates(k)), vbTextCompare) > 0 Then" & vbCrLf
    s = s & "            m_OllamaModel = CStr(candidates(k))" & vbCrLf
    s = s & "            OLLAMA_MODEL = m_OllamaModel" & vbCrLf
    s = s & "            Exit Function" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Next k" & vbCrLf
    s = s & "    m_OllamaModel = ""qwen2.5:3b-instruct""" & vbCrLf
    s = s & "    OLLAMA_MODEL = m_OllamaModel" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Function GetOllamaTags() As String" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim http As Object" & vbCrLf
    s = s & "    Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")" & vbCrLf
    s = s & "    http.SetTimeouts 2000, 2000, 2000, 4000" & vbCrLf
    s = s & "    http.Open ""GET"", OLLAMA_URL & ""/api/tags"", False" & vbCrLf
    s = s & "    http.Send" & vbCrLf
    s = s & "    If http.Status = 200 Then GetOllamaTags = http.ResponseText" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    GetOllamaTags = """"" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Public Sub CorectareAI_Gratis()" & vbCrLf
    s = s & "    On Error GoTo ErrHandler" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then" & vbCrLf
    s = s & "        MsgBox ""Deschide un document mai intai."", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If IsOllamaAvailable() Then" & vbCrLf
    s = s & "        CorectareLLM_Local False" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Dim txt As String" & vbCrLf
    s = s & "    txt = ActiveDocument.Range.Text" & vbCrLf
    s = s & "    If Len(Trim(txt)) = 0 Then" & vbCrLf
    s = s & "        MsgBox ""Document gol."", vbInformation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If Len(txt) > 20000 Then txt = Left$(txt, 20000)" & vbCrLf
    s = s & "    Application.StatusBar = ""LanguageTool (fallback - Ollama nu ruleaza)...""" & vbCrLf
    s = s & "    Dim jsonResp As String" & vbCrLf
    s = s & "    jsonResp = LT_CheckText(txt, ""ro-RO"")" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    If Len(jsonResp) = 0 Then" & vbCrLf
    s = s & "        MsgBox ""Nu am primit raspuns de la LanguageTool."" & vbCrLf & vbCrLf & _" & vbCrLf
    s = s & "               ""RECOMANDARE: instaleaza Ollama pentru corectare offline mai buna:"" & vbCrLf & _" & vbCrLf
    s = s & "               ""1. https://ollama.com/download -> instalator Windows"" & vbCrLf & _" & vbCrLf
    s = s & "               ""2. In CMD (recomandat): ollama pull qwen2.5:7b-instruct"" & vbCrLf & _" & vbCrLf
    s = s & "               ""   sau (mai mic, mai slab): ollama pull qwen2.5:3b-instruct"" & vbCrLf & _" & vbCrLf
    s = s & "               ""3. Ollama porneste automat la boot, ruleaza permanent"", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Application.StatusBar = ""LanguageTool: verificare finalizata.""" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "ErrHandler:" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    MsgBox ""CorectareAI_Gratis eroare: "" & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub CorectareAI_ApplySafe(Optional ByVal silentMode As Boolean = False)" & vbCrLf
    s = s & "    On Error GoTo ErrHandler" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Sub" & vbCrLf
    s = s & "    If IsOllamaAvailable() Then" & vbCrLf
    s = s & "        CorectareLLM_Local silentMode" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Dim txt As String, jsonResp As String, applied As Long" & vbCrLf
    s = s & "    txt = ActiveDocument.Range.Text" & vbCrLf
    s = s & "    If Len(Trim$(txt)) = 0 Then Exit Sub" & vbCrLf
    s = s & "    If Len(txt) > 20000 Then txt = Left$(txt, 20000)" & vbCrLf
    s = s & "    If Not silentMode Then Application.StatusBar = ""LT safe apply (fallback)...""" & vbCrLf
    s = s & "    jsonResp = LT_CheckText(txt, ""ro-RO"")" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    If Len(jsonResp) = 0 Then" & vbCrLf
    s = s & "        If Not silentMode Then MsgBox ""Nici Ollama, nici LanguageTool nu raspund."" & vbCrLf & _" & vbCrLf
    s = s & "            ""Instaleaza Ollama: https://ollama.com/download si ruleaza:"" & vbCrLf & _" & vbCrLf
    s = s & "            ""ollama pull qwen2.5:7b-instruct  (recomandat)"" & vbCrLf & _" & vbCrLf
    s = s & "            ""sau: ollama pull qwen2.5:3b-instruct  (mai mic)"", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    applied = ApplySafeFromJson(jsonResp, txt)" & vbCrLf
    s = s & "    If silentMode Then" & vbCrLf
    s = s & "        Application.StatusBar = ""LT Apply Safe: "" & applied & "" corectii aplicate automat""" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        Application.StatusBar = ""LT Apply Safe: "" & applied & "" corectii aplicate automat""" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "ErrHandler:" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    If Not silentMode Then MsgBox ""CorectareAI_ApplySafe eroare: "" & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Function LT_CheckText(ByVal txt As String, ByVal lng As String) As String" & vbCrLf
    s = s & "    On Error GoTo ErrHandler" & vbCrLf
    s = s & "    Dim http As Object" & vbCrLf
    s = s & "    Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")" & vbCrLf
    s = s & "    Dim url As String" & vbCrLf
    s = s & "    url = ""https://api.languagetool.org/v2/check""" & vbCrLf
    s = s & "    Dim body As String" & vbCrLf
    s = s & "    body = ""language="" & URLEncodeUTF8(lng) & ""&text="" & URLEncodeUTF8(txt)" & vbCrLf
    s = s & "    http.Open ""POST"", url, False" & vbCrLf
    s = s & "    http.SetRequestHeader ""Content-Type"", ""application/x-www-form-urlencoded""" & vbCrLf
    s = s & "    http.Send body" & vbCrLf
    s = s & "    If http.Status = 200 Then LT_CheckText = BytesToUtf8(http.ResponseBody)" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "ErrHandler:" & vbCrLf
    s = s & "    LT_CheckText = """"" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Sub ShowLTReport(ByVal jsonResp As String, ByVal src As String)" & vbCrLf
    s = s & "    ' Rapoartele sunt dezactivate la cererea utilizatorului." & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Function JsonReadLeadingString(ByVal s As String) As String" & vbCrLf
    s = s & "    Dim i As Long, ch As String, out As String, esc As Boolean" & vbCrLf
    s = s & "    If Left$(s, 1) <> Chr$(34) Then Exit Function" & vbCrLf
    s = s & "    For i = 2 To Len(s)" & vbCrLf
    s = s & "        ch = Mid$(s, i, 1)" & vbCrLf
    s = s & "        If esc Then" & vbCrLf
    s = s & "            out = out & ""\"" & ch" & vbCrLf
    s = s & "            esc = False" & vbCrLf
    s = s & "        ElseIf ch = ""\"" Then" & vbCrLf
    s = s & "            esc = True" & vbCrLf
    s = s & "        ElseIf ch = Chr$(34) Then" & vbCrLf
    s = s & "            Exit For" & vbCrLf
    s = s & "        Else" & vbCrLf
    s = s & "            out = out & ch" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    JsonReadLeadingString = out" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function JsonReadNumber(ByVal s As String, ByVal key As String) As Long" & vbCrLf
    s = s & "    Dim p As Long, i As Long, ch As String, num As String" & vbCrLf
    s = s & "    p = InStr(1, s, Chr$(34) & key & Chr$(34) & "":"", vbBinaryCompare)" & vbCrLf
    s = s & "    If p = 0 Then JsonReadNumber = -1: Exit Function" & vbCrLf
    s = s & "    i = p + Len(key) + 3" & vbCrLf
    s = s & "    Do While i <= Len(s)" & vbCrLf
    s = s & "        ch = Mid$(s, i, 1)" & vbCrLf
    s = s & "        If ch >= ""0"" And ch <= ""9"" Then" & vbCrLf
    s = s & "            num = num & ch" & vbCrLf
    s = s & "        ElseIf Len(num) > 0 Then" & vbCrLf
    s = s & "            Exit Do" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        i = i + 1" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    If Len(num) = 0 Then JsonReadNumber = -1 Else JsonReadNumber = CLng(num)" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function JsonReadFirstReplacement(ByVal s As String) As String" & vbCrLf
    s = s & "    Dim p As Long" & vbCrLf
    s = s & "    p = InStr(1, s, Chr$(34) & ""replacements"" & Chr$(34), vbBinaryCompare)" & vbCrLf
    s = s & "    If p = 0 Then Exit Function" & vbCrLf
    s = s & "    JsonReadFirstReplacement = JsonReadStringAfter(s, p, ""value"")" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function JsonReadStringAfter(ByVal s As String, ByVal startPos As Long, ByVal key As String) As String" & vbCrLf
    s = s & "    Dim p As Long, i As Long, ch As String, out As String, esc As Boolean" & vbCrLf
    s = s & "    p = InStr(startPos, s, Chr$(34) & key & Chr$(34) & "":"", vbBinaryCompare)" & vbCrLf
    s = s & "    If p = 0 Then Exit Function" & vbCrLf
    s = s & "    i = p + Len(key) + 3" & vbCrLf
    s = s & "    If Mid$(s, i, 1) <> Chr$(34) Then Exit Function" & vbCrLf
    s = s & "    i = i + 1" & vbCrLf
    s = s & "    Do While i <= Len(s)" & vbCrLf
    s = s & "        ch = Mid$(s, i, 1)" & vbCrLf
    s = s & "        If esc Then" & vbCrLf
    s = s & "            out = out & ""\"" & ch" & vbCrLf
    s = s & "            esc = False" & vbCrLf
    s = s & "        ElseIf ch = ""\"" Then" & vbCrLf
    s = s & "            esc = True" & vbCrLf
    s = s & "        ElseIf ch = Chr$(34) Then" & vbCrLf
    s = s & "            Exit Do" & vbCrLf
    s = s & "        Else" & vbCrLf
    s = s & "            out = out & ch" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        i = i + 1" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    JsonReadStringAfter = out" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function JsonUnescape(ByVal s As String) As String" & vbCrLf
    s = s & "    Dim i As Long, ch As String, n As String, out As String" & vbCrLf
    s = s & "    i = 1" & vbCrLf
    s = s & "    Do While i <= Len(s)" & vbCrLf
    s = s & "        ch = Mid$(s, i, 1)" & vbCrLf
    s = s & "        If ch = ""\"" And i < Len(s) Then" & vbCrLf
    s = s & "            n = Mid$(s, i + 1, 1)" & vbCrLf
    s = s & "            Select Case n" & vbCrLf
    s = s & "                Case ""\"" : out = out & ""\"""" & vbCrLf
    s = s & "                Case Chr$(34): out = out & Chr$(34)" & vbCrLf
    s = s & "                Case ""/"" : out = out & ""/""" & vbCrLf
    s = s & "                Case ""b"" : out = out & vbBack" & vbCrLf
    s = s & "                Case ""f"" : out = out & vbFormFeed" & vbCrLf
    s = s & "                Case ""n"" : out = out & vbCrLf" & vbCrLf
    s = s & "                Case ""r"" : out = out & vbCr" & vbCrLf
    s = s & "                Case ""t"" : out = out & vbTab" & vbCrLf
    s = s & "                Case ""u""" & vbCrLf
    s = s & "                    If i + 5 <= Len(s) Then" & vbCrLf
    s = s & "                        out = out & ChrW$(CLng(""&H"" & Mid$(s, i + 2, 4)))" & vbCrLf
    s = s & "                        i = i + 4" & vbCrLf
    s = s & "                    End If" & vbCrLf
    s = s & "                Case Else" & vbCrLf
    s = s & "                    out = out & n" & vbCrLf
    s = s & "            End Select" & vbCrLf
    s = s & "            i = i + 2" & vbCrLf
    s = s & "        Else" & vbCrLf
    s = s & "            out = out & ch" & vbCrLf
    s = s & "            i = i + 1" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    JsonUnescape = out" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ApplySafeFromJson(ByVal jsonResp As String, ByVal src As String) As Long" & vbCrLf
    s = s & "    Dim parts() As String, i As Long, block As String" & vbCrLf
    s = s & "    Dim sug As String, off As Long, ln As Long, frag As String" & vbCrLf
    s = s & "    Dim applied As Long" & vbCrLf
    s = s & "    parts = Split(jsonResp, Chr(34) & ""message"" & Chr(34) & "":"")" & vbCrLf
    s = s & "    If UBound(parts) < 1 Then Exit Function" & vbCrLf
    s = s & "    For i = UBound(parts) To 1 Step -1" & vbCrLf
    s = s & "        block = parts(i)" & vbCrLf
    s = s & "        off = JsonReadNumber(block, ""offset"")" & vbCrLf
    s = s & "        ln = JsonReadNumber(block, ""length"")" & vbCrLf
    s = s & "        sug = JsonUnescape(JsonReadFirstReplacement(block))" & vbCrLf
    s = s & "        If off >= 0 And ln > 0 And off + ln <= Len(src) Then" & vbCrLf
    s = s & "            frag = Mid$(src, off + 1, ln)" & vbCrLf
    s = s & "            If IsSafeReplacement(frag, sug) Then" & vbCrLf
    s = s & "                Dim r As Range" & vbCrLf
    s = s & "                Set r = ActiveDocument.Range(Start:=off, End:=off + ln)" & vbCrLf
    s = s & "                r.Text = sug" & vbCrLf
    s = s & "                applied = applied + 1" & vbCrLf
    s = s & "            End If" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    ApplySafeFromJson = applied" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function IsSafeReplacement(ByVal oldTxt As String, ByVal newTxt As String) As Boolean" & vbCrLf
    s = s & "    oldTxt = Trim$(oldTxt)" & vbCrLf
    s = s & "    newTxt = Trim$(newTxt)" & vbCrLf
    s = s & "    If Len(oldTxt) = 0 Or Len(newTxt) = 0 Then Exit Function" & vbCrLf
    s = s & "    If InStr(oldTxt, "" "") > 0 Or InStr(newTxt, "" "") > 0 Then Exit Function" & vbCrLf
    s = s & "    If Len(newTxt) > Len(oldTxt) + 2 Then Exit Function" & vbCrLf
    s = s & "    If Len(newTxt) < Len(oldTxt) - 2 Then Exit Function" & vbCrLf
    s = s & "    If LCase$(oldTxt) = LCase$(newTxt) Then Exit Function" & vbCrLf
    s = s & "    IsSafeReplacement = True" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function GetReportBasePath() As String" & vbCrLf
    s = s & "    Dim p As String, n As String, pos As Long" & vbCrLf
    s = s & "    p = ActiveDocument.Path" & vbCrLf
    s = s & "    n = ActiveDocument.Name" & vbCrLf
    s = s & "    pos = InStrRev(n, ""."")" & vbCrLf
    s = s & "    If pos > 1 Then n = Left$(n, pos - 1)" & vbCrLf
    s = s & "    If Len(p) = 0 Then p = Environ$(""TEMP"")" & vbCrLf
    s = s & "    GetReportBasePath = p & ""\\"" & n" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Sub SaveUtf8Text(ByVal filePath As String, ByVal textContent As String)" & vbCrLf
    s = s & "    Dim stm As Object" & vbCrLf
    s = s & "    Set stm = CreateObject(""ADODB.Stream"")" & vbCrLf
    s = s & "    stm.Type = 2" & vbCrLf
    s = s & "    stm.Charset = ""utf-8""" & vbCrLf
    s = s & "    stm.Open" & vbCrLf
    s = s & "    stm.WriteText textContent" & vbCrLf
    s = s & "    stm.SaveToFile filePath, 2" & vbCrLf
    s = s & "    stm.Close" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Function BytesToUtf8(ByVal bytes As Variant) As String" & vbCrLf
    s = s & "    Dim stm As Object" & vbCrLf
    s = s & "    Set stm = CreateObject(""ADODB.Stream"")" & vbCrLf
    s = s & "    stm.Type = 1" & vbCrLf
    s = s & "    stm.Open" & vbCrLf
    s = s & "    stm.Write bytes" & vbCrLf
    s = s & "    stm.Position = 0" & vbCrLf
    s = s & "    stm.Type = 2" & vbCrLf
    s = s & "    stm.Charset = ""utf-8""" & vbCrLf
    s = s & "    BytesToUtf8 = stm.ReadText" & vbCrLf
    s = s & "    stm.Close" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function URLEncodeUTF8(ByVal sText As String) As String" & vbCrLf
    s = s & "    Dim bytes As Variant, i As Long, b As Long, out As String" & vbCrLf
    s = s & "    bytes = Utf8Bytes(sText)" & vbCrLf
    s = s & "    For i = LBound(bytes) To UBound(bytes)" & vbCrLf
    s = s & "        b = bytes(i)" & vbCrLf
    s = s & "        Select Case b" & vbCrLf
    s = s & "            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126" & vbCrLf
    s = s & "                out = out & Chr$(b)" & vbCrLf
    s = s & "            Case 32" & vbCrLf
    s = s & "                out = out & ""+""" & vbCrLf
    s = s & "            Case Else" & vbCrLf
    s = s & "                out = out & ""%"" & Right$(""0"" & Hex$(b), 2)" & vbCrLf
    s = s & "        End Select" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    URLEncodeUTF8 = out" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function Utf8Bytes(ByVal sText As String) As Variant" & vbCrLf
    s = s & "    Dim stm As Object, arr As Variant, i As Long, hasBom As Boolean, out() As Byte" & vbCrLf
    s = s & "    Set stm = CreateObject(""ADODB.Stream"")" & vbCrLf
    s = s & "    stm.Type = 2" & vbCrLf
    s = s & "    stm.Charset = ""utf-8""" & vbCrLf
    s = s & "    stm.Open" & vbCrLf
    s = s & "    stm.WriteText sText" & vbCrLf
    s = s & "    stm.Position = 0" & vbCrLf
    s = s & "    stm.Type = 1" & vbCrLf
    s = s & "    arr = stm.Read" & vbCrLf
    s = s & "    stm.Close" & vbCrLf
    s = s & "    hasBom = (UBound(arr) >= 2 And arr(0) = &HEF And arr(1) = &HBB And arr(2) = &HBF)" & vbCrLf
    s = s & "    If hasBom Then" & vbCrLf
    s = s & "        ReDim out(0 To UBound(arr) - 3) As Byte" & vbCrLf
    s = s & "        For i = 3 To UBound(arr)" & vbCrLf
    s = s & "            out(i - 3) = arr(i)" & vbCrLf
    s = s & "        Next i" & vbCrLf
    s = s & "        Utf8Bytes = out" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        Utf8Bytes = arr" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' ===== Qwen LLM integration (offline, rulat local via Ollama @ localhost:11434) =====
    ' Sanity check super simplu - daca asta nu apare, modulul AI nu s-a incarcat
    s = s & "Public Sub TestAI_Hello()" & vbCrLf
    s = s & "    MsgBox ""Modulul EbookTools_AI_v7 (Qwen integration) e incarcat si functioneaza."" & vbCrLf & _" & vbCrLf
    s = s & "           ""Acum poti rula TestAI_Diagnostic pentru testul complet Qwen."", _" & vbCrLf
    s = s & "           vbInformation Or vbMsgBoxSetForeground, ""EbookTools v7 - sanity check""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    ' Diagnostic LOW-LEVEL: cere SINCRON la Ollama si arata exact:
    ' HTTP status code + raw response body. Nu trece prin pipeline-ul async/parser.
    ' Daca asta arata raspuns valid si TestAI_Diagnostic spune raspuns gol -> problema e in async/parser.
    s = s & "Public Sub TestAI_Raw()" & vbCrLf
    s = s & "    On Error GoTo Crash" & vbCrLf
    s = s & "    Application.StatusBar = ""TestAI_Raw: trimit cerere sincrona la Ollama...""" & vbCrLf
    s = s & "    DoEvents" & vbCrLf
    s = s & "    Dim http As Object" & vbCrLf
    s = s & "    Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")" & vbCrLf
    s = s & "    http.SetTimeouts 5000, 10000, 10000, 60000" & vbCrLf
    s = s & "    http.Open ""POST"", OLLAMA_URL & ""/api/generate"", False" & vbCrLf
    s = s & "    http.SetRequestHeader ""Content-Type"", ""application/json; charset=utf-8""" & vbCrLf
    s = s & "    Dim model As String, body As String, t As Double" & vbCrLf
    s = s & "    model = OLLAMA_MODEL()" & vbCrLf
    s = s & "    body = ""{"" & Chr(34) & ""model"" & Chr(34) & "":"" & Chr(34) & model & Chr(34) & "","" & _" & vbCrLf
    s = s & "           Chr(34) & ""prompt"" & Chr(34) & "":"" & Chr(34) & ""Adauga diacritice in cuvantul: afisata. Returneaza doar cuvantul corectat."" & Chr(34) & "","" & _" & vbCrLf
    s = s & "           Chr(34) & ""stream"" & Chr(34) & "":false}""" & vbCrLf
    s = s & "    t = Timer" & vbCrLf
    s = s & "    http.Send Utf8Bytes(body)" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    Dim msg As String, raw As String, status As Long" & vbCrLf
    s = s & "    status = http.Status" & vbCrLf
    s = s & "    raw = BytesToUtf8(http.ResponseBody)" & vbCrLf
    s = s & "    msg = ""=== TEST RAW OLLAMA ===""" & vbCrLf
    s = s & "    msg = msg & vbCrLf & vbCrLf & ""URL: "" & OLLAMA_URL & ""/api/generate""" & vbCrLf
    s = s & "    msg = msg & vbCrLf & ""Model: "" & model" & vbCrLf
    s = s & "    msg = msg & vbCrLf & ""Body trimis: "" & body" & vbCrLf
    s = s & "    msg = msg & vbCrLf & vbCrLf & ""Timp: "" & Format(SecondsSince(t), ""0.00"") & "" sec""" & vbCrLf
    s = s & "    msg = msg & vbCrLf & ""HTTP Status: "" & status" & vbCrLf
    s = s & "    msg = msg & vbCrLf & ""Lungime raspuns: "" & Len(raw) & "" caractere""" & vbCrLf
    s = s & "    msg = msg & vbCrLf & vbCrLf & ""=== RAW RESPONSE (primii 1500 chars) ===""" & vbCrLf
    s = s & "    msg = msg & vbCrLf & Left$(raw, 1500)" & vbCrLf
    s = s & "    MsgBox msg, vbInformation Or vbMsgBoxSetForeground, ""TestAI_Raw""" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "Crash:" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    MsgBox ""TestAI_Raw a crapat:"" & vbCrLf & vbCrLf & _" & vbCrLf
    s = s & "           ""Eroare: "" & Err.Number & "" - "" & Err.Description, _" & vbCrLf
    s = s & "           vbCritical Or vbMsgBoxSetForeground, ""TestAI_Raw - eroare""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub TestAI_Diagnostic()" & vbCrLf
    s = s & "    On Error GoTo Crash" & vbCrLf
    s = s & "    ' Confirmare imediata ca macroul s-a lansat (in caz ca user-ul" & vbCrLf
    s = s & "    ' se uita pe alt geam si MsgBox final ar putea aparea in spate)" & vbCrLf
    s = s & "    Application.StatusBar = ""TestAI_Diagnostic: pornit. Asteapta MsgBox-ul...""" & vbCrLf
    s = s & "    Dim msg As String, ok As Boolean, model As String, sample As String" & vbCrLf
    s = s & "    Dim raw As String, cleaned As String, t As Double" & vbCrLf
    s = s & "    msg = ""=== DIAGNOSTIC AI EbookTools v7 ===""" & vbCrLf
    s = s & "    msg = msg & vbCrLf & vbCrLf & ""1) Verificare Ollama @ "" & OLLAMA_URL & ""...""" & vbCrLf
    s = s & "    ok = IsOllamaAvailable()" & vbCrLf
    s = s & "    msg = msg & vbCrLf & ""   Status: "" & IIf(ok, ""OK - Qwen runtime (Ollama) ruleaza"", ""FAIL - Ollama nu raspunde"")" & vbCrLf
    s = s & "    If Not ok Then" & vbCrLf
    s = s & "        msg = msg & vbCrLf & vbCrLf & ""Instaleaza Ollama: https://ollama.com/download""" & vbCrLf
    s = s & "        msg = msg & vbCrLf & ""Apoi: ollama pull qwen2.5:3b-instruct""" & vbCrLf
    s = s & "        MsgBox msg, vbExclamation Or vbMsgBoxSetForeground, ""Diagnostic AI (Qwen)""" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    model = OLLAMA_MODEL()" & vbCrLf
    s = s & "    msg = msg & vbCrLf & vbCrLf & ""2) Model selectat: "" & model" & vbCrLf
    s = s & "    msg = msg & vbCrLf & vbCrLf & ""3) Test corectare scurta (ESC = anuleaza)...""" & vbCrLf
    s = s & "    sample = ""Aceasta este o radiografie laterala a coloanei cervicals, afisata pe un monitor.""" & vbCrLf
    s = s & "    Application.StatusBar = ""Testez "" & model & ""... ESC anuleaza""" & vbCrLf
    s = s & "    DoEvents" & vbCrLf
    s = s & "    t = Timer" & vbCrLf
    s = s & "    raw = CallOllamaOnce(sample)" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    msg = msg & vbCrLf & ""   Timp: "" & Format(SecondsSince(t), ""0.00"") & "" sec""" & vbCrLf
    s = s & "    If Len(raw) = 0 Then" & vbCrLf
    s = s & "        msg = msg & vbCrLf & ""   FAIL - raspuns gol (timeout sau model neinstalat).""" & vbCrLf
    s = s & "        msg = msg & vbCrLf & ""   Verifica in CMD: ollama list""" & vbCrLf
    s = s & "        msg = msg & vbCrLf & ""   Daca nu apare, ruleaza: ollama pull "" & model" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        cleaned = CleanLLMOutput(raw)" & vbCrLf
    s = s & "        msg = msg & vbCrLf & vbCrLf & ""4) PIPELINE:""" & vbCrLf
    s = s & "        msg = msg & vbCrLf & ""   [INPUT  ] "" & sample" & vbCrLf
    s = s & "        msg = msg & vbCrLf & ""   [RAW LLM] "" & raw" & vbCrLf
    s = s & "        msg = msg & vbCrLf & ""   [CLEANED] "" & cleaned" & vbCrLf
    s = s & "        msg = msg & vbCrLf & vbCrLf & ""5) Sigur conform IsLLMResponseSafe? "" & IIf(IsLLMResponseSafe(sample, cleaned), ""DA - va fi aplicat"", ""NU - va fi sarit la rulare reala"")" & vbCrLf
    s = s & "        If StrComp(sample, cleaned, vbTextCompare) = 0 Then" & vbCrLf
    s = s & "            msg = msg & vbCrLf & vbCrLf & ""ATENTIE: raspunsul e IDENTIC cu input-ul. Modelul nu corecteaza nimic.""" & vbCrLf
    s = s & "            msg = msg & vbCrLf & ""Cauze posibile:""" & vbCrLf
    s = s & "            msg = msg & vbCrLf & ""- Model 3b prea slab pentru promptul curent""" & vbCrLf
    s = s & "            msg = msg & vbCrLf & ""- Incearca: ollama pull qwen2.5:7b-instruct""" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    MsgBox msg, vbInformation Or vbMsgBoxSetForeground, ""Diagnostic AI (Qwen)""" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "Crash:" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    MsgBox ""TestAI_Diagnostic a crapat:"" & vbCrLf & vbCrLf & _" & vbCrLf
    s = s & "           ""Eroare: "" & Err.Number & "" - "" & Err.Description, _" & vbCrLf
    s = s & "           vbCritical Or vbMsgBoxSetForeground, ""Diagnostic AI (Qwen) - eroare""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Public Function IsOllamaAvailable() As Boolean" & vbCrLf
    s = s & "    On Error GoTo NotAvail" & vbCrLf
    s = s & "    Dim http As Object" & vbCrLf
    s = s & "    Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")" & vbCrLf
    s = s & "    http.SetTimeouts 1500, 1500, 1500, 2500" & vbCrLf
    s = s & "    http.Open ""GET"", OLLAMA_URL & ""/api/tags"", False" & vbCrLf
    s = s & "    http.Send" & vbCrLf
    s = s & "    IsOllamaAvailable = (http.Status = 200)" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "NotAvail:" & vbCrLf
    s = s & "    IsOllamaAvailable = False" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Public Sub CorectareLLM_Local(Optional ByVal silentMode As Boolean = False)" & vbCrLf
    s = s & "    On Error GoTo ErrHandler" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Sub" & vbCrLf
    s = s & "    g_AICancelled = False" & vbCrLf
    s = s & "    Dim doc As Document: Set doc = ActiveDocument" & vbCrLf
    s = s & "    Dim total As Long, applied As Long, skipped As Long" & vbCrLf
    s = s & "    total = doc.Paragraphs.Count" & vbCrLf
    s = s & "    If total = 0 Then Exit Sub" & vbCrLf
    s = s & "    ' ScreenUpdating ramane ON ca user-ul sa vada ca Word e viu si lucreaza." & vbCrLf
    s = s & "    Application.ScreenUpdating = True" & vbCrLf
    s = s & "    If Not silentMode Then" & vbCrLf
    s = s & "        Application.StatusBar = ""AI Qwen: pornire pe "" & total & "" paragrafe... ESC = anulare""" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    ' Snapshot ALL paragraph texts up front so the LLM context (prev/next) reflects" & vbCrLf
    s = s & "    ' the ORIGINAL surroundings, not partially-corrected text." & vbCrLf
    s = s & "    Dim origTexts() As String" & vbCrLf
    s = s & "    ReDim origTexts(1 To total)" & vbCrLf
    s = s & "    Dim k As Long" & vbCrLf
    s = s & "    For k = 1 To total" & vbCrLf
    s = s & "        Dim ptxt As String" & vbCrLf
    s = s & "        ptxt = doc.Paragraphs(k).Range.Text" & vbCrLf
    s = s & "        If Len(ptxt) > 0 Then" & vbCrLf
    s = s & "            If Right$(ptxt, 1) = vbCr Then ptxt = Left$(ptxt, Len(ptxt) - 1)" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        origTexts(k) = ptxt" & vbCrLf
    s = s & "    Next k" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    Dim i As Long, para As Paragraph, txt As String, corrected As String" & vbCrLf
    s = s & "    Dim prevCtx As String, nextCtx As String" & vbCrLf
    s = s & "    Dim currentPage As Long, pageNo As Long, pageStart As Double, timedOut As Long" & vbCrLf
    s = s & "    currentPage = -1" & vbCrLf
    s = s & "    pageStart = Timer" & vbCrLf
    s = s & "    For i = 1 To total" & vbCrLf
    s = s & "        ' Permite Esc sa opreasca toata bucla, nu doar un paragraf." & vbCrLf
    s = s & "        DoEvents" & vbCrLf
    s = s & "        If g_AICancelled Or EscPressed() Then" & vbCrLf
    s = s & "            g_AICancelled = True" & vbCrLf
    s = s & "            Application.StatusBar = ""AI Qwen: anulat (ESC) la paragraf "" & i & ""/"" & total" & vbCrLf
    s = s & "            Exit For" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        Set para = doc.Paragraphs(i)" & vbCrLf
    s = s & "        pageNo = para.Range.Information(wdActiveEndPageNumber)" & vbCrLf
    s = s & "        If pageNo <> currentPage Then" & vbCrLf
    s = s & "            currentPage = pageNo" & vbCrLf
    s = s & "            pageStart = Timer" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        Application.StatusBar = ""AI Qwen pag."" & currentPage & "": paragraf "" & i & ""/"" & total & "" - "" & applied & "" corectate (ESC = anuleaza)""" & vbCrLf
    s = s & "        DoEvents" & vbCrLf
    s = s & "        txt = origTexts(i)" & vbCrLf
    s = s & "        If SecondsSince(pageStart) > MAX_SECONDS_PER_PAGE Then" & vbCrLf
    s = s & "            timedOut = timedOut + 1" & vbCrLf
    s = s & "            skipped = skipped + 1" & vbCrLf
    s = s & "            GoTo NextPara" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        If Len(Trim$(txt)) >= 4 And para.Range.InlineShapes.Count = 0 And para.Range.Tables.Count = 0 Then" & vbCrLf
    s = s & "            prevCtx = """"" & vbCrLf
    s = s & "            If i > 2 Then prevCtx = origTexts(i - 2) & "" "" & origTexts(i - 1)" & vbCrLf
    s = s & "            If i = 2 Then prevCtx = origTexts(1)" & vbCrLf
    s = s & "            nextCtx = """"" & vbCrLf
    s = s & "            If i < total - 1 Then nextCtx = origTexts(i + 1) & "" "" & origTexts(i + 2)" & vbCrLf
    s = s & "            If i = total - 1 Then nextCtx = origTexts(total)" & vbCrLf
    s = s & "            corrected = CallOllamaWithContext(prevCtx, txt, nextCtx)" & vbCrLf
    s = s & "            If Len(corrected) = 0 Then corrected = txt" & vbCrLf
    s = s & "            If Len(corrected) > 0 Then" & vbCrLf
    s = s & "                corrected = CleanLLMOutput(corrected)" & vbCrLf
    s = s & "                corrected = StripContextLeak(corrected, prevCtx, nextCtx)" & vbCrLf
    s = s & "                If NeedsDiacriticsPass(txt, corrected) Then" & vbCrLf
    s = s & "                    Dim onlyDia As String" & vbCrLf
    s = s & "                    onlyDia = CallOllamaDiacriticsOnly(prevCtx, corrected, nextCtx)" & vbCrLf
    s = s & "                    If Len(onlyDia) > 0 Then" & vbCrLf
    s = s & "                        onlyDia = CleanLLMOutput(onlyDia)" & vbCrLf
    s = s & "                        onlyDia = StripContextLeak(onlyDia, prevCtx, nextCtx)" & vbCrLf
    s = s & "                        If IsLLMResponseSafe(corrected, onlyDia) Then corrected = onlyDia" & vbCrLf
    s = s & "                    End If" & vbCrLf
    s = s & "                End If" & vbCrLf
    s = s & "                If corrected <> txt And IsLLMResponseSafe(txt, corrected) Then" & vbCrLf
    s = s & "                    para.Range.Text = corrected & vbCr" & vbCrLf
    s = s & "                    applied = applied + 1" & vbCrLf
    s = s & "                Else" & vbCrLf
    s = s & "                    skipped = skipped + 1" & vbCrLf
    s = s & "                End If" & vbCrLf
    s = s & "            Else" & vbCrLf
    s = s & "                skipped = skipped + 1" & vbCrLf
    s = s & "            End If" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "NextPara:" & vbCrLf
    s = s & "        DoEvents" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    Application.ScreenUpdating = True" & vbCrLf
    s = s & "    ' POST-AI: re-aplica dictionarul offline ca sa REPARE diacriticele" & vbCrLf
    s = s & "    ' pe care AI le-a sters din greseala (ex. si->si, afisata->afisata)." & vbCrLf
    s = s & "    Dim postFixed As Long: postFixed = 0" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    postFixed = ApplyDiacriticsDictionary()" & vbCrLf
    s = s & "    On Error GoTo ErrHandler" & vbCrLf
    s = s & "    Dim cancelTag As String" & vbCrLf
    s = s & "    If g_AICancelled Then cancelTag = "" [ANULAT de utilizator cu ESC]"" Else cancelTag = """"" & vbCrLf
    s = s & "    If silentMode Then" & vbCrLf
    s = s & "        Application.StatusBar = ""LLM: "" & applied & "" AI + "" & postFixed & "" reparate dict, "" & skipped & "" sarite"" & cancelTag" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        MsgBox ""Corectare AI Qwen + dictionar finalizata."" & cancelTag & vbCrLf & _" & vbCrLf
    s = s & "               ""Paragrafe modificate de AI: "" & applied & vbCrLf & _" & vbCrLf
    s = s & "               ""Reparatii post-AI din dictionar: "" & postFixed & vbCrLf & _" & vbCrLf
    s = s & "               ""Paragrafe sarite: "" & skipped & vbCrLf & _" & vbCrLf
    s = s & "               ""Timeout pagina ("" & MAX_SECONDS_PER_PAGE & ""s): "" & timedOut & vbCrLf & _" & vbCrLf
    s = s & "               ""Total paragrafe: "" & total & vbCrLf & vbCrLf & _" & vbCrLf
    s = s & "               ""Model: "" & OLLAMA_MODEL, vbInformation Or vbMsgBoxSetForeground, ""Qwen LLM (local)""" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "ErrHandler:" & vbCrLf
    s = s & "    Application.StatusBar = False" & vbCrLf
    s = s & "    Application.ScreenUpdating = True" & vbCrLf
    s = s & "    If Not silentMode Then MsgBox ""Corectare LLM eroare: "" & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Function SecondsSince(ByVal startT As Double) As Double" & vbCrLf
    s = s & "    If Timer >= startT Then" & vbCrLf
    s = s & "        SecondsSince = Timer - startT" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        SecondsSince = (86400# - startT) + Timer" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Public Function CallOllamaOnce(ByVal txt As String) As String" & vbCrLf
    s = s & "    CallOllamaOnce = CallOllamaWithContext("""", txt, """")" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Public Function CallOllamaWithContext(ByVal prevCtx As String, ByVal target As String, ByVal nextCtx As String) As String" & vbCrLf
    s = s & "    On Error GoTo ErrHandler" & vbCrLf
    s = s & "    Dim http As Object" & vbCrLf
    s = s & "    Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")" & vbCrLf
    s = s & "    http.SetTimeouts 5000, 10000, 10000, OLLAMA_TIMEOUT_MS" & vbCrLf
    s = s & "    http.Open ""POST"", OLLAMA_URL & ""/api/generate"", True" & vbCrLf
    s = s & "    http.SetRequestHeader ""Content-Type"", ""application/json; charset=utf-8""" & vbCrLf
    s = s & "    Dim NL As String, fullPrompt As String" & vbCrLf
    s = s & "    NL = Chr(10)" & vbCrLf
    ' Few-shot prompt strict: 3 exemple concrete + STOP tokens. Functioneaza si pe 3b.
    s = s & "    fullPrompt = ""Sarcina: pune diacritice romanesti corecte ("" & ChrW(259) & "", "" & ChrW(226) & "", "" & ChrW(238) & "", "" & ChrW(537) & "", "" & ChrW(539) & "") in textul dat. Returneaza DOAR textul corectat, EXACT acelasi continut. Pastreaza TOATE diacriticele deja prezente (NU le elimina niciodata). Nu reformula. Nu adauga explicatii. Nu adauga ghilimele. Nu schimba lungimea cuvintelor (nu taia litere).""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & NL & ""### Exemplu 1""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Text: afisata pe monitor coloana cervicala laterala""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Corectat: afi"" & ChrW(537) & ""at"" & ChrW(259) & "" pe monitor coloan"" & ChrW(259) & "" cervical"" & ChrW(259) & "" lateral"" & ChrW(259)" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & NL & ""### Exemplu 2""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Text: usor rectificata si diminuata, lordoza intelepciunea""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Corectat: u"" & ChrW(537) & ""or rectificat"" & ChrW(259) & "" "" & ChrW(537) & ""i diminuat"" & ChrW(259) & "", lordoz"" & ChrW(259) & "" "" & ChrW(206) & ""n"" & ChrW(539) & ""elepciunea""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & NL & ""### Exemplu 3""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Text: contractura musculara sau postura tensionata, aiba""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Corectat: contractur"" & ChrW(259) & "" muscular"" & ChrW(259) & "" sau postur"" & ChrW(259) & "" tensionat"" & ChrW(259) & "", aib"" & ChrW(259)" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & NL & ""### Acum corecteaza:""" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Text: "" & target" & vbCrLf
    s = s & "    fullPrompt = fullPrompt & NL & ""Corectat: """ & vbCrLf
    s = s & "    Dim body As String" & vbCrLf
    ' stop tokens previn rambling: dupa primul ""\nText:"" sau ""\n###"" oprim
    s = s & "    body = ""{"" & Chr(34) & ""model"" & Chr(34) & "":"" & Chr(34) & OLLAMA_MODEL & Chr(34) & "","" & _" & vbCrLf
    s = s & "           Chr(34) & ""prompt"" & Chr(34) & "":"" & Chr(34) & LLMJsonEscape(fullPrompt) & Chr(34) & "","" & _" & vbCrLf
    s = s & "           Chr(34) & ""stream"" & Chr(34) & "":false,"" & _" & vbCrLf
    s = s & "           Chr(34) & ""stop"" & Chr(34) & "":["" & Chr(34) & ""\nText:"" & Chr(34) & "","" & Chr(34) & ""\n###"" & Chr(34) & "","" & Chr(34) & ""\n\n"" & Chr(34) & ""],"" & _" & vbCrLf
    s = s & "           Chr(34) & ""options"" & Chr(34) & "":{"" & _" & vbCrLf
    s = s & "                Chr(34) & ""temperature"" & Chr(34) & "":0,"" & _" & vbCrLf
    s = s & "                Chr(34) & ""top_p"" & Chr(34) & "":0.9,"" & _" & vbCrLf
    s = s & "                Chr(34) & ""repeat_penalty"" & Chr(34) & "":1.1,"" & _" & vbCrLf
    s = s & "                Chr(34) & ""num_ctx"" & Chr(34) & "":4096,"" & _" & vbCrLf
    s = s & "                Chr(34) & ""num_predict"" & Chr(34) & "":768}}""" & vbCrLf
    s = s & "    Dim bytes As Variant" & vbCrLf
    s = s & "    bytes = Utf8Bytes(body)" & vbCrLf
    s = s & "    http.Send bytes" & vbCrLf
    s = s & "    ' Asincron + DoEvents ca Word sa NU se blocheze in timpul asteptarii." & vbCrLf
    s = s & "    If Not WaitOllamaAsync(http, OLLAMA_TIMEOUT_MS / 1000) Then" & vbCrLf
    s = s & "        CallOllamaWithContext = """"" & vbCrLf
    s = s & "        Exit Function" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If http.Status = 200 Then" & vbCrLf
    s = s & "        Dim respText As String" & vbCrLf
    s = s & "        respText = BytesToUtf8(http.ResponseBody)" & vbCrLf
    s = s & "        CallOllamaWithContext = ExtractOllamaResponse(respText)" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "ErrHandler:" & vbCrLf
    s = s & "    CallOllamaWithContext = """"" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Function CallOllamaDiacriticsOnly(ByVal prevCtx As String, ByVal target As String, ByVal nextCtx As String) As String" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim http As Object, NL As String, prompt As String, body As String" & vbCrLf
    s = s & "    Set http = CreateObject(""WinHttp.WinHttpRequest.5.1"")" & vbCrLf
    s = s & "    NL = Chr(10)" & vbCrLf
    s = s & "    http.SetTimeouts 5000, 10000, 10000, OLLAMA_TIMEOUT_MS" & vbCrLf
    s = s & "    http.Open ""POST"", OLLAMA_URL & ""/api/generate"", True" & vbCrLf
    s = s & "    http.SetRequestHeader ""Content-Type"", ""application/json; charset=utf-8""" & vbCrLf
    s = s & "    prompt = ""Task: pune DOAR diacritice corecte in textul TINTA. NU schimba cuvinte, NU reformula, NU adauga explicatii. Returneaza DOAR TINTA corectata."" & NL & ""ANTERIOR: "" & prevCtx & NL & ""TINTA: "" & target & NL & ""URMATOR: "" & nextCtx & NL & ""TINTA CORECTATA:""" & vbCrLf
    s = s & "    body = ""{"" & Chr(34) & ""model"" & Chr(34) & "":"" & Chr(34) & OLLAMA_MODEL & Chr(34) & "","" & _" & vbCrLf
    s = s & "           Chr(34) & ""prompt"" & Chr(34) & "":"" & Chr(34) & LLMJsonEscape(prompt) & Chr(34) & "","" & _" & vbCrLf
    s = s & "           Chr(34) & ""stream"" & Chr(34) & "":false}""" & vbCrLf
    s = s & "    http.Send Utf8Bytes(body)" & vbCrLf
    s = s & "    If Not WaitOllamaAsync(http, OLLAMA_TIMEOUT_MS / 1000) Then" & vbCrLf
    s = s & "        CallOllamaDiacriticsOnly = """"" & vbCrLf
    s = s & "        Exit Function" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If http.Status = 200 Then CallOllamaDiacriticsOnly = ExtractOllamaResponse(BytesToUtf8(http.ResponseBody))" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    CallOllamaDiacriticsOnly = """"" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Polling helper: pumping aggressively cu DoEvents (3x per loop) si verificare
    ' Esc, ca Word sa nu mai apara "Not Responding" si user-ul sa poata anula.
    s = s & "Private Function WaitOllamaAsync(ByVal http As Object, ByVal maxSec As Double) As Boolean" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim startT As Double, lastStatus As Double, n As Long" & vbCrLf
    s = s & "    startT = Timer: lastStatus = startT" & vbCrLf
    s = s & "    Do" & vbCrLf
    s = s & "        DoEvents" & vbCrLf
    s = s & "        If http.WaitForResponse(0.02) Then" & vbCrLf
    s = s & "            WaitOllamaAsync = True" & vbCrLf
    s = s & "            Exit Function" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        DoEvents: DoEvents" & vbCrLf
    s = s & "        n = n + 1" & vbCrLf
    s = s & "        If EscPressed() Then" & vbCrLf
    s = s & "            On Error Resume Next" & vbCrLf
    s = s & "            http.Abort" & vbCrLf
    s = s & "            On Error GoTo EH" & vbCrLf
    s = s & "            g_AICancelled = True" & vbCrLf
    s = s & "            Application.StatusBar = ""AI: anulat de utilizator (ESC).""" & vbCrLf
    s = s & "            WaitOllamaAsync = False" & vbCrLf
    s = s & "            Exit Function" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        If (Timer - lastStatus) > 0.5 Then" & vbCrLf
    s = s & "            Application.StatusBar = ""AI Qwen: astept raspuns ("" & Format(SecondsSince(startT), ""0.0"") & ""s din "" & Int(maxSec) & ""s)... ESC = anulare""" & vbCrLf
    s = s & "            lastStatus = Timer" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        If SecondsSince(startT) > maxSec Then" & vbCrLf
    s = s & "            On Error Resume Next" & vbCrLf
    s = s & "            http.Abort" & vbCrLf
    s = s & "            On Error GoTo EH" & vbCrLf
    s = s & "            WaitOllamaAsync = False" & vbCrLf
    s = s & "            Exit Function" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    http.Abort" & vbCrLf
    s = s & "    WaitOllamaAsync = False" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Function NeedsDiacriticsPass(ByVal orig As String, ByVal corrected As String) As Boolean" & vbCrLf
    s = s & "    Dim o As Long, c As Long" & vbCrLf
    s = s & "    o = CountRoDiacritics(orig)" & vbCrLf
    s = s & "    c = CountRoDiacritics(corrected)" & vbCrLf
    s = s & "    NeedsDiacriticsPass = (c <= o And Len(orig) > 12)" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Function CountRoDiacritics(ByVal s As String) As Long" & vbCrLf
    s = s & "    Dim i As Long, ch As Integer, n As Long" & vbCrLf
    s = s & "    For i = 1 To Len(s)" & vbCrLf
    s = s & "        ch = AscW(Mid$(s, i, 1))" & vbCrLf
    s = s & "        Select Case ch" & vbCrLf
    s = s & "            Case 258, 259, 194, 226, 206, 238, 536, 537, 538, 539: n = n + 1" & vbCrLf
    s = s & "        End Select" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    CountRoDiacritics = n" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf
    s = s & "Private Function StripContextLeak(ByVal corrected As String, ByVal prevCtx As String, ByVal nextCtx As String) As String" & vbCrLf
    s = s & "    ' Daca LLM a returnat din greseala si contextul ANTERIOR/URMATOR, eliminam." & vbCrLf
    s = s & "    Dim s As String, idx As Long" & vbCrLf
    s = s & "    s = corrected" & vbCrLf
    s = s & "    Dim leakMarkers As Variant, m As Variant" & vbCrLf
    s = s & "    leakMarkers = Array(""URMATOR:"", ""URM"" & ChrW(258) & ""TOR:"", ""ANTERIOR:"", ""TINTA CORECTATA:"", ""T"" & ChrW(206) & ""NTA:"")" & vbCrLf
    s = s & "    For Each m In leakMarkers" & vbCrLf
    s = s & "        idx = InStr(1, s, CStr(m), vbTextCompare)" & vbCrLf
    s = s & "        If idx > 0 Then s = Trim$(Left$(s, idx - 1))" & vbCrLf
    s = s & "    Next m" & vbCrLf
    s = s & "    StripContextLeak = s" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function LLMJsonEscape(ByVal s As String) As String" & vbCrLf
    s = s & "    s = Replace(s, ""\"", ""\\"")" & vbCrLf
    s = s & "    s = Replace(s, Chr(34), ""\"" & Chr(34))" & vbCrLf
    s = s & "    s = Replace(s, vbCrLf, ""\n"")" & vbCrLf
    s = s & "    s = Replace(s, vbCr, ""\n"")" & vbCrLf
    s = s & "    s = Replace(s, vbLf, ""\n"")" & vbCrLf
    s = s & "    s = Replace(s, vbTab, ""\t"")" & vbCrLf
    s = s & "    LLMJsonEscape = s" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ExtractOllamaResponse(ByVal json As String) As String" & vbCrLf
    s = s & "    Dim p As Long, startP As Long, endP As Long, i As Long, ch As String" & vbCrLf
    s = s & "    Dim marker As String" & vbCrLf
    s = s & "    marker = Chr(34) & ""response"" & Chr(34) & "":""" & vbCrLf
    s = s & "    p = InStr(1, json, marker, vbBinaryCompare)" & vbCrLf
    s = s & "    If p = 0 Then Exit Function" & vbCrLf
    s = s & "    p = p + Len(marker)" & vbCrLf
    s = s & "    Do While p <= Len(json)" & vbCrLf
    s = s & "        ch = Mid$(json, p, 1)" & vbCrLf
    s = s & "        If ch <> "" "" And ch <> vbTab And ch <> vbCr And ch <> vbLf Then Exit Do" & vbCrLf
    s = s & "        p = p + 1" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    If Mid$(json, p, 1) <> Chr(34) Then Exit Function" & vbCrLf
    s = s & "    startP = p + 1" & vbCrLf
    s = s & "    i = startP" & vbCrLf
    s = s & "    Do While i <= Len(json)" & vbCrLf
    s = s & "        ch = Mid$(json, i, 1)" & vbCrLf
    s = s & "        If ch = ""\"" Then" & vbCrLf
    s = s & "            i = i + 2" & vbCrLf
    s = s & "        ElseIf ch = Chr(34) Then" & vbCrLf
    s = s & "            endP = i" & vbCrLf
    s = s & "            Exit Do" & vbCrLf
    s = s & "        Else" & vbCrLf
    s = s & "            i = i + 1" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    If endP = 0 Then Exit Function" & vbCrLf
    s = s & "    Dim raw As String" & vbCrLf
    s = s & "    raw = Mid$(json, startP, endP - startP)" & vbCrLf
    s = s & "    ExtractOllamaResponse = JsonUnescape(raw)" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function CleanLLMOutput(ByVal s As String) As String" & vbCrLf
    s = s & "    s = Trim$(s)" & vbCrLf
    s = s & "    Dim repeatStrip As Boolean: repeatStrip = True" & vbCrLf
    s = s & "    Do While repeatStrip" & vbCrLf
    s = s & "        repeatStrip = False" & vbCrLf
    s = s & "        If Len(s) >= 2 Then" & vbCrLf
    s = s & "            If Left$(s, 1) = Chr(34) And Right$(s, 1) = Chr(34) Then" & vbCrLf
    s = s & "                s = Trim$(Mid$(s, 2, Len(s) - 2))" & vbCrLf
    s = s & "                repeatStrip = True" & vbCrLf
    s = s & "            ElseIf Left$(s, 1) = ChrW(8222) And (Right$(s, 1) = ChrW(8221) Or Right$(s, 1) = ChrW(8220)) Then" & vbCrLf
    s = s & "                s = Trim$(Mid$(s, 2, Len(s) - 2))" & vbCrLf
    s = s & "                repeatStrip = True" & vbCrLf
    s = s & "            ElseIf Left$(s, 1) = ""'"" And Right$(s, 1) = ""'"" Then" & vbCrLf
    s = s & "                s = Trim$(Mid$(s, 2, Len(s) - 2))" & vbCrLf
    s = s & "                repeatStrip = True" & vbCrLf
    s = s & "            End If" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        Dim prefixes As Variant, i As Long, pfx As String" & vbCrLf
    s = s & "        prefixes = Array(""TEXT CORECTAT:"", ""Text corectat:"", ""Corectat:"", ""Versiunea corectata:"", _" & vbCrLf
    s = s & "                         ""Iata textul corectat:"", ""Iata varianta corectata:"", ""Rezultat:"", _" & vbCrLf
    s = s & "                         ""Rezultatul:"", ""Corrected:"", ""Output:"", ""Result:"", ""Aici:"")" & vbCrLf
    s = s & "        For i = LBound(prefixes) To UBound(prefixes)" & vbCrLf
    s = s & "            pfx = CStr(prefixes(i))" & vbCrLf
    s = s & "            If Len(s) > Len(pfx) Then" & vbCrLf
    s = s & "                If StrComp(Left$(s, Len(pfx)), pfx, vbTextCompare) = 0 Then" & vbCrLf
    s = s & "                    s = Trim$(Mid$(s, Len(pfx) + 1))" & vbCrLf
    s = s & "                    repeatStrip = True" & vbCrLf
    s = s & "                End If" & vbCrLf
    s = s & "            End If" & vbCrLf
    s = s & "        Next i" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    CleanLLMOutput = s" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function IsLLMResponseSafe(ByVal orig As String, ByVal corrected As String) As Boolean" & vbCrLf
    s = s & "    IsLLMResponseSafe = False" & vbCrLf
    s = s & "    If Len(orig) = 0 Or Len(corrected) = 0 Then Exit Function" & vbCrLf
    s = s & "    If Len(corrected) < Len(orig) * 0.5 Then Exit Function" & vbCrLf
    s = s & "    If Len(corrected) > Len(orig) * 1.8 Then Exit Function" & vbCrLf
    s = s & "    Dim origNl As Long, corrNl As Long" & vbCrLf
    s = s & "    origNl = Len(orig) - Len(Replace(orig, vbLf, """"))" & vbCrLf
    s = s & "    corrNl = Len(corrected) - Len(Replace(corrected, vbLf, """"))" & vbCrLf
    s = s & "    If corrNl > origNl + 2 Then Exit Function" & vbCrLf
    s = s & "    If InStr(1, corrected, Chr(96) & Chr(96) & Chr(96), vbBinaryCompare) > 0 Then Exit Function" & vbCrLf
    s = s & "    Dim lc As String" & vbCrLf
    s = s & "    lc = LCase$(corrected)" & vbCrLf
    s = s & "    If InStr(1, lc, ""here is"") > 0 Then Exit Function" & vbCrLf
    s = s & "    If InStr(1, lc, ""please note"") > 0 Then Exit Function" & vbCrLf
    s = s & "    If InStr(1, lc, ""as an ai"") > 0 Then Exit Function" & vbCrLf
    s = s & "    If InStr(1, lc, ""text corectat"") > 0 And Len(corrected) < 200 Then Exit Function" & vbCrLf
    s = s & "    If InStr(1, lc, ""iata textul"") > 0 Then Exit Function" & vbCrLf
    s = s & "    If InStr(1, lc, ""iata varianta"") > 0 Then Exit Function" & vbCrLf
    s = s & "    If InStr(1, lc, ""rezultatul:"") > 0 Then Exit Function" & vbCrLf
    s = s & "    ' CRITIC: respinge daca AI a SCAZUT numarul de diacritice (a stricat text bun)" & vbCrLf
    s = s & "    Dim origDia As Long, corrDia As Long" & vbCrLf
    s = s & "    origDia = CountRoDiacritics(orig)" & vbCrLf
    s = s & "    corrDia = CountRoDiacritics(corrected)" & vbCrLf
    s = s & "    If corrDia < origDia Then Exit Function" & vbCrLf
    s = s & "    IsLLMResponseSafe = True" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Sub SaveLLMReport(ByVal applied As Long, ByVal skipped As Long, ByVal total As Long)" & vbCrLf
    s = s & "    ' Rapoartele sunt dezactivate la cererea utilizatorului." & vbCrLf
    s = s & "End Sub" & vbCrLf

    GetAICode = s
End Function

' ===================== CHECKLIST UI (v7) =====================

Private Sub UpsertChecklistModule(vbProj As Object)
    On Error Resume Next
    vbProj.VBComponents.Remove vbProj.VBComponents("EbookTools_Checklist")
    Err.Clear
    On Error GoTo 0

    Dim m As Object
    Set m = vbProj.VBComponents.Add(1)
    m.Name = "EbookTools_Checklist"
    m.CodeModule.AddFromString GetChecklistModuleCode()
End Sub

' frmChecklist exista deja in EbookTools_v4.dotm (creat de SetupEbookTools_v2.bas,
' care ruleaza pe un document NOU unde Designer-ul functioneaza fara probleme).
' In v3 doar actualizam CODUL frmChecklist-ului - NU atingem Designer-ul, pentru ca
' accesul la .Designer pe un UserForm dintr-un document deja deschis poate genera
' eroarea 75 "Could not find the specified object" din Forms.Form.1.
Private Sub UpsertChecklistForm(vbProj As Object)
    Dim frm As Object
    On Error Resume Next
    Set frm = vbProj.VBComponents("frmChecklist")
    On Error GoTo 0

    If frm Is Nothing Then
        MsgBox "frmChecklist lipseste din EbookTools_v4.dotm. " & vbCrLf & _
               "Ruleaza mai intai Install din SetupEbookTools_v2.bas " & vbCrLf & _
               "pentru a genera v4, apoi Install_2 pentru v7.", _
               vbExclamation, "EbookTools v7"
        Exit Sub
    End If

    On Error Resume Next
    If frm.CodeModule.CountOfLines > 0 Then
        frm.CodeModule.DeleteLines 1, frm.CodeModule.CountOfLines
    End If
    frm.CodeModule.AddFromString GetChecklistFormCode()
    On Error GoTo 0
End Sub

' Creeaza UserForm-ul frmAddWord (popup mic pentru adaugare cuvant in dictionarul user).
Private Sub UpsertAddWordForm(vbProj As Object)
    On Error Resume Next
    vbProj.VBComponents.Remove vbProj.VBComponents("frmAddWord")
    Err.Clear
    On Error GoTo 0

    Dim frm As Object
    Set frm = vbProj.VBComponents.Add(3) ' 3 = vbext_ct_MSForm
    frm.Name = "frmAddWord"

    On Error Resume Next
    frm.Properties("Caption") = "Adauga cuvant in dictionar"
    frm.Properties("Width") = 360
    frm.Properties("Height") = 200
    frm.Properties("StartUpPosition") = 1
    On Error GoTo 0

    Dim d As Object
    Set d = frm.Designer

    Dim lbl1 As Object, txtNo As Object, lbl2 As Object, txtWith As Object
    Dim btnAdd As Object, btnCancel As Object, lblHint As Object

    Set lbl1 = d.Controls.Add("Forms.Label.1", "lblNoDia", True)
    lbl1.Caption = "Cuvant FARA diacritice (ex: afisata):"
    lbl1.Left = 10: lbl1.Top = 8: lbl1.Width = 320: lbl1.Height = 14
    lbl1.Font.Size = 9

    Set txtNo = d.Controls.Add("Forms.TextBox.1", "txtNoDia", True)
    txtNo.Left = 10: txtNo.Top = 24: txtNo.Width = 330: txtNo.Height = 20
    txtNo.Font.Size = 11
    txtNo.TabIndex = 0

    Set lbl2 = d.Controls.Add("Forms.Label.1", "lblWithDia", True)
    lbl2.Caption = "Cuvant CU diacritice (ex: afisata):"
    lbl2.Left = 10: lbl2.Top = 52: lbl2.Width = 320: lbl2.Height = 14
    lbl2.Font.Size = 9

    Set txtWith = d.Controls.Add("Forms.TextBox.1", "txtWithDia", True)
    txtWith.Left = 10: txtWith.Top = 68: txtWith.Width = 330: txtWith.Height = 20
    txtWith.Font.Size = 11
    txtWith.TabIndex = 1

    Set lblHint = d.Controls.Add("Forms.Label.1", "lblHint", True)
    lblHint.Caption = "Tip: Foloseste tastatura RO ca sa scrii a-breve, s-virgula, etc."
    lblHint.Left = 10: lblHint.Top = 96: lblHint.Width = 330: lblHint.Height = 14
    lblHint.Font.Size = 8
    lblHint.ForeColor = RGB(120, 120, 120)

    Set btnAdd = d.Controls.Add("Forms.CommandButton.1", "btnAdd", True)
    btnAdd.Caption = "Adauga in dictionar"
    btnAdd.Left = 10: btnAdd.Top = 125: btnAdd.Width = 160: btnAdd.Height = 28
    btnAdd.Font.Bold = True
    btnAdd.BackColor = RGB(180, 238, 180)
    btnAdd.TabIndex = 2

    Set btnCancel = d.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    btnCancel.Caption = "Anuleaza"
    btnCancel.Left = 180: btnCancel.Top = 125: btnCancel.Width = 160: btnCancel.Height = 28
    btnCancel.TabIndex = 3

    ' Codul formularului
    frm.CodeModule.AddFromString GetAddWordFormCode()
End Sub

' Adauga butonul "Adauga cuvant in dictionar" pe formularul principal frmEbookTools.
Private Sub AddDictButtonToForm(vbProj As Object)
    On Error Resume Next
    Dim frmComp As Object
    Set frmComp = vbProj.VBComponents("frmEbookTools")
    If frmComp Is Nothing Then Exit Sub
    Dim d As Object
    Set d = frmComp.Designer
    If d Is Nothing Then Exit Sub

    Dim btnDict As Object
    If Not ControlExists(d, "btnAddDict") Then
        Set btnDict = d.Controls.Add("Forms.CommandButton.1", "btnAddDict", True)
        btnDict.Left = 10
        btnDict.Width = 280
        btnDict.Height = 22
        btnDict.Font.Size = 9
        btnDict.Font.Bold = True
        btnDict.BackColor = RGB(255, 235, 180)
    Else
        Set btnDict = d.Controls("btnAddDict")
    End If
    btnDict.Caption = "Adauga cuvant in DEX (Ctrl+Alt+Q pe selectie)"

    ' Adauga handler-ul de click in form code (daca nu exista deja)
    Dim cm As Object
    Set cm = frmComp.CodeModule
    Dim pStart As Long
    pStart = 0
    pStart = cm.ProcStartLine("btnAddDict_Click", 0)
    If pStart > 0 Then cm.DeleteLines pStart, cm.ProcCountLines("btnAddDict_Click", 0)
    cm.AddFromString vbCrLf & _
        "Private Sub btnAddDict_Click()" & vbCrLf & _
        "    On Error Resume Next" & vbCrLf & _
        "    EnsureTargetDocActive" & vbCrLf & _
        "    OpenAddWordFormWithSelection" & vbCrLf & _
        "End Sub"
    On Error GoTo 0
End Sub

Private Function GetAddWordFormCode() As String
    Dim s As String, q As String
    q = Chr(34)
    s = "Option Explicit" & vbCrLf & vbCrLf
    s = s & "Public Sub PreFill(ByVal noDia As String, ByVal withDia As String)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Me.txtNoDia.Text = noDia" & vbCrLf
    s = s & "    Me.txtWithDia.Text = withDia" & vbCrLf
    s = s & "    If Len(noDia) > 0 And Len(withDia) = 0 Then" & vbCrLf
    s = s & "        Me.txtWithDia.SetFocus" & vbCrLf
    s = s & "    ElseIf Len(noDia) = 0 Then" & vbCrLf
    s = s & "        Me.txtNoDia.SetFocus" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnAdd_Click()" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim noD As String, wD As String, ok As Boolean" & vbCrLf
    s = s & "    noD = Trim$(Me.txtNoDia.Text)" & vbCrLf
    s = s & "    wD = Trim$(Me.txtWithDia.Text)" & vbCrLf
    s = s & "    If Len(noD) = 0 Or Len(wD) = 0 Then" & vbCrLf
    s = s & "        MsgBox " & q & "Completeaza ambele campuri." & q & ", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If StrComp(noD, wD, vbBinaryCompare) = 0 Then" & vbCrLf
    s = s & "        MsgBox " & q & "Cele doua forme sunt identice. Adauga diacriticele in al doilea camp." & q & ", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If InStr(1, wD, " & q & "?" & q & ") > 0 Or InStr(1, noD, " & q & "?" & q & ") > 0 Then" & vbCrLf
    s = s & "        MsgBox " & q & "Textul contine semnul ?. Asta inseamna ca diacriticele s-au pierdut la copy/paste sau tastare. Re-introdu cuvantul direct cu tastatura RO si caracterele ă, â, î, ș, ț." & q & ", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    ok = AddWordToCustomDictionary(noD, wD)" & vbCrLf
    s = s & "    If ok Then" & vbCrLf
    ' Mesajul evita diacriticele in MsgBox (font Windows renderizeaza ?). Fisierul in sine e corect UTF-8.
    s = s & "        MsgBox " & q & "Adaugat in dictionar." & q & " & vbCrLf & vbCrLf & " & q & "Forma fara diacritice: " & q & " & noD & vbCrLf & " & q & "Forma cu diacritice: (vezi fisierul - MsgBox nu randeaza s/t-virgula corect)" & q & " & vbCrLf & vbCrLf & " & q & "Salvat UTF-8 in: " & q & " & GetCustomDictPath(), vbInformation Or vbMsgBoxSetForeground" & vbCrLf
    s = s & "        Unload Me" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        MsgBox " & q & "Eroare la scrierea fisierului. Verifica permisiuni in: " & q & " & GetCustomDictPath(), vbExclamation Or vbMsgBoxSetForeground" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    MsgBox " & q & "Eroare: " & q & " & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Private Sub btnCancel_Click()" & vbCrLf
    s = s & "    Unload Me" & vbCrLf
    s = s & "End Sub" & vbCrLf
    GetAddWordFormCode = s
End Function

Private Function GetChecklistModuleCode() As String
    Dim s As String
    Dim q As String
    q = Chr(34)

    s = "Option Explicit" & vbCrLf & vbCrLf
    s = s & "#If VBA7 Then" & vbCrLf
    s = s & "    Private Declare PtrSafe Function SetTimer Lib ""user32"" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr" & vbCrLf
    s = s & "    Private Declare PtrSafe Function KillTimer Lib ""user32"" (ByVal hwnd As LongPtr, ByVal nIDEvent As LongPtr) As Long" & vbCrLf
    s = s & "    Private Declare PtrSafe Function GetAsyncKeyState Lib ""user32"" (ByVal vKey As Long) As Integer" & vbCrLf
    s = s & "    Private Declare PtrSafe Function FindWindowA Lib ""user32"" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr" & vbCrLf
    s = s & "    Private Declare PtrSafe Function SetWindowPos Lib ""user32"" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long" & vbCrLf
    s = s & "    Private Declare PtrSafe Function SetWindowLongPtr Lib ""user32"" Alias ""SetWindowLongPtrA"" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr" & vbCrLf
    s = s & "    Private Declare PtrSafe Function GetForegroundWindow Lib ""user32"" () As LongPtr" & vbCrLf
    s = s & "    Private Declare PtrSafe Function GetClassNameA Lib ""user32"" (ByVal hwnd As LongPtr, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long" & vbCrLf
    s = s & "    Private m_AddWordTimerId As LongPtr" & vbCrLf
    s = s & "#Else" & vbCrLf
    s = s & "    Private Declare Function SetTimer Lib ""user32"" (ByVal hwnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long" & vbCrLf
    s = s & "    Private Declare Function KillTimer Lib ""user32"" (ByVal hwnd As Long, ByVal nIDEvent As Long) As Long" & vbCrLf
    s = s & "    Private Declare Function GetAsyncKeyState Lib ""user32"" (ByVal vKey As Long) As Integer" & vbCrLf
    s = s & "    Private Declare Function FindWindowA Lib ""user32"" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long" & vbCrLf
    s = s & "    Private Declare Function SetWindowPos Lib ""user32"" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long" & vbCrLf
    s = s & "    Private Declare Function SetWindowLong Lib ""user32"" Alias ""SetWindowLongA"" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long" & vbCrLf
    s = s & "    Private Declare Function GetForegroundWindow Lib ""user32"" () As Long" & vbCrLf
    s = s & "    Private Declare Function GetClassNameA Lib ""user32"" (ByVal hwnd As Long, ByVal lpClassName As String, ByVal nMaxCount As Long) As Long" & vbCrLf
    s = s & "    Private m_AddWordTimerId As Long" & vbCrLf
    s = s & "#End If" & vbCrLf
    s = s & "Private Const VK_CONTROL As Long = &H11" & vbCrLf
    s = s & "Private Const VK_SHIFT As Long = &H10" & vbCrLf
    s = s & "Private Const VK_MENU As Long = &H12" & vbCrLf
    s = s & "Private Const VK_Q As Long = &H51" & vbCrLf
    s = s & "Private Const GWLP_HWNDPARENT As Long = -8" & vbCrLf
    s = s & "Private Const HWND_TOP As Long = 0" & vbCrLf
    s = s & "Private Const SWP_NOSIZE As Long = &H1" & vbCrLf
    s = s & "Private Const SWP_NOMOVE As Long = &H2" & vbCrLf
    s = s & "Private Const SWP_SHOWWINDOW As Long = &H40" & vbCrLf
    s = s & "Private m_AddWordHotkeyDown As Boolean" & vbCrLf
    s = s & "Public m_MainFormWantedVisible As Boolean" & vbCrLf & vbCrLf

    s = s & "Public Sub ShowChecklist(ByVal cat As String, ByVal title As String)" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then" & vbCrLf
    s = s & "        MsgBox " & q & "Deschide un document intai." & q & ", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Dim frm As Object" & vbCrLf
    s = s & "    Set frm = VBA.UserForms.Add(" & q & "frmChecklist" & q & ")" & vbCrLf
    s = s & "    frm.InitCategory cat, title" & vbCrLf
    s = s & "    frm.Show" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    MsgBox " & q & "ShowChecklist eroare: " & q & " & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Function GetRulesForCategory(ByVal cat As String) As Variant" & vbCrLf
    s = s & "    Select Case LCase$(cat)" & vbCrLf
    s = s & "        Case " & q & "artefacte" & q & ":  GetRulesForCategory = ArtefacteRules()" & vbCrLf
    s = s & "        Case " & q & "paragrafe" & q & ":  GetRulesForCategory = ParagrafeRules()" & vbCrLf
    s = s & "        Case " & q & "ligaturi" & q & ":   GetRulesForCategory = LigaturiRules()" & vbCrLf
    s = s & "        Case " & q & "diacritice" & q & ": GetRulesForCategory = DiacriticeRules()" & vbCrLf
    s = s & "        Case " & q & "rupte" & q & ":      GetRulesForCategory = RupteRules()" & vbCrLf
    s = s & "        Case Else: GetRulesForCategory = Empty" & vbCrLf
    s = s & "    End Select" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ArtefacteRules() As Variant" & vbCrLf
    s = s & "    Dim a(23, 4) As Variant" & vbCrLf
    s = s & "    a(0, 0)  = " & q & "ocr_001a" & q & ": a(0, 1)  = " & q & "Sfarsit sectiune -> sfarsit paragraf" & q & ":    a(0, 2)  = " & q & "^b" & q & ":    a(0, 3)  = " & q & "^p" & q & ":    a(0, 4)  = False" & vbCrLf
    s = s & "    a(1, 0)  = " & q & "ocr_001b" & q & ": a(1, 1)  = " & q & "Sfarsit coloana -> sfarsit paragraf" & q & ":     a(1, 2)  = " & q & "^n" & q & ":    a(1, 3)  = " & q & "^p" & q & ":    a(1, 4)  = False" & vbCrLf
    s = s & "    a(2, 0)  = " & q & "ocr_001c" & q & ": a(2, 1)  = " & q & "Pagina manuala -> sfarsit paragraf" & q & ":      a(2, 2)  = " & q & "^m" & q & ":    a(2, 3)  = " & q & "^p" & q & ":    a(2, 4)  = False" & vbCrLf
    s = s & "    a(3, 0)  = " & q & "ocr_001d" & q & ": a(3, 1)  = " & q & "Linie manuala -> sfarsit paragraf" & q & ":       a(3, 2)  = " & q & "^l" & q & ":    a(3, 3)  = " & q & "^p" & q & ":    a(3, 4)  = False" & vbCrLf
    s = s & "    a(4, 0)  = " & q & "ocr_002" & q & ":  a(4, 1)  = " & q & "Tab -> spatiu" & q & ":                           a(4, 2)  = " & q & "^t" & q & ":    a(4, 3)  = " & q & " " & q & ":     a(4, 4)  = False" & vbCrLf
    s = s & "    a(5, 0)  = " & q & "ocr_003a" & q & ": a(5, 1)  = " & q & "En-dash -> cratima" & q & ":                      a(5, 2)  = ChrW(&H2013):     a(5, 3)  = " & q & "-" & q & ":     a(5, 4)  = False" & vbCrLf
    s = s & "    a(6, 0)  = " & q & "ocr_003b" & q & ": a(6, 1)  = " & q & "Em-dash -> cratima" & q & ":                      a(6, 2)  = ChrW(&H2014):     a(6, 3)  = " & q & "-" & q & ":     a(6, 4)  = False" & vbCrLf
    s = s & "    a(7, 0)  = " & q & "ocr_004" & q & ":  a(7, 1)  = " & q & "Linii duble dialog (--) -> cratima" & q & ":      a(7, 2)  = " & q & "--" & q & ":    a(7, 3)  = " & q & "-" & q & ":     a(7, 4)  = False" & vbCrLf
    s = s & "    a(8, 0)  = " & q & "ocr_005" & q & ":  a(8, 1)  = " & q & "Spatii multiple -> unul" & q & ":                 a(8, 2)  = " & q & "  {1,}" & q & ": a(8, 3)  = " & q & " " & q & ":     a(8, 4)  = True" & vbCrLf
    s = s & "    a(9, 0)  = " & q & "ocr_006a" & q & ": a(9, 1)  = " & q & "NBSP -> spatiu" & q & ":                          a(9, 2)  = ChrW(&HA0):       a(9, 3)  = " & q & " " & q & ":     a(9, 4)  = False" & vbCrLf
    s = s & "    a(10, 0) = " & q & "ocr_007" & q & ":  a(10, 1) = " & q & "Sterge spatii la sfarsit paragraf" & q & ":       a(10, 2) = " & q & " ^p" & q & ":   a(10, 3) = " & q & "^p" & q & ":    a(10, 4) = False" & vbCrLf
    s = s & "    a(11, 0) = " & q & "ocr_008" & q & ":  a(11, 1) = " & q & "Sterge spatii la inceput paragraf" & q & ":       a(11, 2) = " & q & "^p " & q & ":   a(11, 3) = " & q & "^p" & q & ":    a(11, 4) = False" & vbCrLf
    s = s & "    a(12, 0) = " & q & "ocr_009" & q & ":  a(12, 1) = " & q & "Sterge spatiu inaintea punctuatiei" & q & ":      a(12, 2) = " & q & " ([,\.;:\!\?])" & q & ": a(12, 3) = " & q & "\1" & q & ":    a(12, 4) = True" & vbCrLf
    s = s & "    a(13, 0) = " & q & "ocr_010" & q & ":  a(13, 1) = " & q & "Spatiu dupa cratima dialog" & q & ":              a(13, 2) = " & q & "^13-([a-zA-Z])" & q & ":  a(13, 3) = " & q & "^p- \1" & q & ": a(13, 4) = True" & vbCrLf
    s = s & "    a(14, 0) = " & q & "ocr_011a" & q & ": a(14, 1) = " & q & "1 -> l intre litere (OCR)" & q & ":               a(14, 2) = " & q & "([a-zA-Z])1([a-zA-Z])" & q & ":  a(14, 3) = " & q & "\1l\2" & q & ": a(14, 4) = True" & vbCrLf
    s = s & "    a(15, 0) = " & q & "ocr_011b" & q & ": a(15, 1) = " & q & "l -> 1 in numere" & q & ":                        a(15, 2) = " & q & "([0-9])l([0-9])" & q & ":       a(15, 3) = " & q & "\11\2" & q & ": a(15, 4) = True" & vbCrLf
    s = s & "    a(16, 0) = " & q & "ocr_011c" & q & ": a(16, 1) = " & q & "o/O -> 0 in numere" & q & ":                      a(16, 2) = " & q & "([0-9])[oO]([0-9])" & q & ":    a(16, 3) = " & q & "\10\2" & q & ": a(16, 4) = True" & vbCrLf
    s = s & "    a(17, 0) = " & q & "ocr_012" & q & ":  a(17, 1) = " & q & "0 -> O la inceputul cuvintelor" & q & ":          a(17, 2) = " & q & "([ \-\(\[\,\.\;\:])0([A-Za-z])" & q & ": a(17, 3) = " & q & "\1O\2" & q & ": a(17, 4) = True" & vbCrLf
    s = s & "    a(18, 0) = " & q & "ocr_013" & q & ":  a(18, 1) = " & q & "Caractere speciale invizibile -> spatiu" & q & ": a(18, 2) = " & q & "__ACTION_SPECIAL_CHARS__" & q & ": a(18, 3) = " & q & " " & q & ":     a(18, 4) = False" & vbCrLf
    s = s & "    a(19, 0) = " & q & "ocr_014" & q & ":  a(19, 1) = " & q & "Sterge desenele Word (imagini/shapes)" & q & ":   a(19, 2) = " & q & "__ACTION_DELETE_SHAPES__" & q & ":   a(19, 3) = " & q & "" & q & ":      a(19, 4) = False" & vbCrLf
    s = s & "    a(20, 0) = " & q & "ocr_018a" & q & ": a(20, 1) = " & q & "Ghilimea stanga simpla -> dreapta" & q & ":       a(20, 2) = ChrW(&H2018):     a(20, 3) = " & q & "'" & q & ":     a(20, 4) = False" & vbCrLf
    s = s & "    a(21, 0) = " & q & "ocr_018b" & q & ": a(21, 1) = " & q & "Ghilimea dreapta simpla -> dreapta" & q & ":      a(21, 2) = ChrW(&H2019):     a(21, 3) = " & q & "'" & q & ":     a(21, 4) = False" & vbCrLf
    s = s & "    a(22, 0) = " & q & "ocr_018c" & q & ": a(22, 1) = " & q & "Ghilimea duble stanga -> dreapta" & q & ":        a(22, 2) = ChrW(&H201C):     a(22, 3) = Chr(34):  a(22, 4) = False" & vbCrLf
    s = s & "    a(23, 0) = " & q & "ocr_018d" & q & ": a(23, 1) = " & q & "Ghilimea duble dreapta -> dreapta" & q & ":       a(23, 2) = ChrW(&H201D):     a(23, 3) = Chr(34):  a(23, 4) = False" & vbCrLf
    s = s & "    ArtefacteRules = a" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ParagrafeRules() As Variant" & vbCrLf
    s = s & "    Dim a(10, 4) As Variant" & vbCrLf
    s = s & "    a(0, 0)  = " & q & "par_001" & q & ":  a(0, 1)  = " & q & "Sterge numere pagina (rand numeric singur)" & q & ": a(0, 2)  = " & q & "^13[0-9]{1,}^13" & q & ": a(0, 3)  = " & q & "^p" & q & ":    a(0, 4)  = True" & vbCrLf
    s = s & "    a(1, 0)  = " & q & "par_002a" & q & ": a(1, 1)  = " & q & "3+ paragrafe -> 2" & q & ":                        a(1, 2)  = " & q & "^13{3,}" & q & ":      a(1, 3)  = " & q & "^p^p" & q & ":  a(1, 4)  = True" & vbCrLf
    s = s & "    a(2, 0)  = " & q & "par_002b" & q & ": a(2, 1)  = " & q & "4 paragrafe -> 3 (pass 1)" & q & ":                a(2, 2)  = " & q & "^p^p^p^p" & q & ":     a(2, 3)  = " & q & "^p^p^p" & q & ": a(2, 4)  = False" & vbCrLf
    s = s & "    a(3, 0)  = " & q & "par_002c" & q & ": a(3, 1)  = " & q & "4 paragrafe -> 3 (pass 2)" & q & ":                a(3, 2)  = " & q & "^p^p^p^p" & q & ":     a(3, 3)  = " & q & "^p^p^p" & q & ": a(3, 4)  = False" & vbCrLf
    s = s & "    a(4, 0)  = " & q & "par_003" & q & ":  a(4, 1)  = " & q & "Cratima optionala + paragraf -> cratima optionala" & q & ": a(4, 2)  = " & q & "^-^p" & q & ":   a(4, 3)  = " & q & "^-" & q & ":    a(4, 4)  = False" & vbCrLf
    s = s & "    a(5, 0)  = " & q & "par_004a" & q & ": a(5, 1)  = " & q & "litera-paragraf-litera_mica (uneste)" & q & ":      a(5, 2)  = " & q & "([a-zA-Z])-^13([a-z])" & q & ": a(5, 3)  = " & q & "\1-\2" & q & ": a(5, 4)  = True" & vbCrLf
    s = s & "    a(6, 0)  = " & q & "par_004b" & q & ": a(6, 1)  = " & q & "litera-paragraf-litera_mare (uneste)" & q & ":      a(6, 2)  = " & q & "([a-zA-Z])-^13([A-Z])" & q & ": a(6, 3)  = " & q & "\1-\2" & q & ": a(6, 4)  = True" & vbCrLf
    s = s & "    a(7, 0)  = " & q & "par_005" & q & ":  a(7, 1)  = " & q & "spatiu+cratima+paragraf -> spatiu-spatiu" & q & ":  a(7, 2)  = " & q & " -^p" & q & ":   a(7, 3)  = " & q & " - " & q & ":  a(7, 4)  = False" & vbCrLf
    s = s & "    a(8, 0)  = " & q & "par_006" & q & ":  a(8, 1)  = " & q & "virgula+paragraf+litera_mica -> virgula spatiu" & q & ": a(8, 2)  = " & q & ",^13([a-z])" & q & ":    a(8, 3)  = " & q & ", \1" & q & ":  a(8, 4)  = True" & vbCrLf
    s = s & "    a(9, 0)  = " & q & "par_007" & q & ":  a(9, 1)  = " & q & "litera_mica+paragraf+litera_mica (uneste)" & q & ": a(9, 2)  = " & q & "([a-z])^13([a-z])" & q & ":  a(9, 3)  = " & q & "\1 \2" & q & ": a(9, 4)  = True" & vbCrLf
    s = s & "    a(10, 0) = " & q & "par_008" & q & ":  a(10, 1) = " & q & "litera_mica-spatiu+litera_mica -> cratima opt" & q & ": a(10, 2) = " & q & "([a-z])- ([a-z])" & q & ":   a(10, 3) = " & q & "\1-\2" & q & ": a(10, 4) = True" & vbCrLf
    s = s & "    ParagrafeRules = a" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function LigaturiRules() As Variant" & vbCrLf
    s = s & "    Dim a(7, 4) As Variant" & vbCrLf
    s = s & "    a(0, 0) = " & q & "lig_001" & q & ": a(0, 1) = " & q & "ligatura ff" & q & ":       a(0, 2) = ChrW(&HFB00): a(0, 3) = " & q & "ff" & q & ":  a(0, 4) = False" & vbCrLf
    s = s & "    a(1, 0) = " & q & "lig_002" & q & ": a(1, 1) = " & q & "ligatura fi" & q & ":       a(1, 2) = ChrW(&HFB01): a(1, 3) = " & q & "fi" & q & ":  a(1, 4) = False" & vbCrLf
    s = s & "    a(2, 0) = " & q & "lig_003" & q & ": a(2, 1) = " & q & "ligatura fl" & q & ":       a(2, 2) = ChrW(&HFB02): a(2, 3) = " & q & "fl" & q & ":  a(2, 4) = False" & vbCrLf
    s = s & "    a(3, 0) = " & q & "lig_004" & q & ": a(3, 1) = " & q & "ligatura ffi" & q & ":      a(3, 2) = ChrW(&HFB03): a(3, 3) = " & q & "ffi" & q & ": a(3, 4) = False" & vbCrLf
    s = s & "    a(4, 0) = " & q & "lig_005" & q & ": a(4, 1) = " & q & "ligatura ffl" & q & ":      a(4, 2) = ChrW(&HFB04): a(4, 3) = " & q & "ffl" & q & ": a(4, 4) = False" & vbCrLf
    s = s & "    a(5, 0) = " & q & "lig_006" & q & ": a(5, 1) = " & q & "ligatura st" & q & ":       a(5, 2) = ChrW(&HFB06): a(5, 3) = " & q & "st" & q & ":  a(5, 4) = False" & vbCrLf
    s = s & "    a(6, 0) = " & q & "lig_007" & q & ": a(6, 1) = " & q & "ligatura long-s t" & q & ": a(6, 2) = ChrW(&HFB05): a(6, 3) = " & q & "st" & q & ":  a(6, 4) = False" & vbCrLf
    s = s & "    a(7, 0) = " & q & "lig_008" & q & ": a(7, 1) = " & q & "long-s -> s" & q & ":       a(7, 2) = ChrW(&H17F):  a(7, 3) = " & q & "s" & q & ":   a(7, 4) = False" & vbCrLf
    s = s & "    LigaturiRules = a" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function DiacriticeRules() As Variant" & vbCrLf
    s = s & "    Dim a(26, 4) As Variant" & vbCrLf
    s = s & "    a(0, 0)  = " & q & "dia_001" & q & ": a(0, 1)  = " & q & "t sedila -> t virgula" & q & ":          a(0, 2)  = ChrW(&H163): a(0, 3)  = ChrW(&H21B): a(0, 4)  = False" & vbCrLf
    s = s & "    a(1, 0)  = " & q & "dia_002" & q & ": a(1, 1)  = " & q & "T sedila -> T virgula" & q & ":          a(1, 2)  = ChrW(&H162): a(1, 3)  = ChrW(&H21A): a(1, 4)  = False" & vbCrLf
    s = s & "    a(2, 0)  = " & q & "dia_003" & q & ": a(2, 1)  = " & q & "s sedila -> s virgula" & q & ":          a(2, 2)  = ChrW(&H15F): a(2, 3)  = ChrW(&H219): a(2, 4)  = False" & vbCrLf
    s = s & "    a(3, 0)  = " & q & "dia_004" & q & ": a(3, 1)  = " & q & "S sedila -> S virgula" & q & ":          a(3, 2)  = ChrW(&H15E): a(3, 3)  = ChrW(&H218): a(3, 4)  = False" & vbCrLf
    s = s & "    a(4, 0)  = " & q & "dia_005" & q & ": a(4, 1)  = " & q & "a tilda -> a breve (OCR)" & q & ":       a(4, 2)  = ChrW(&HE3):  a(4, 3)  = ChrW(&H103): a(4, 4)  = False" & vbCrLf
    s = s & "    a(5, 0)  = " & q & "dia_006" & q & ": a(5, 1)  = " & q & "A tilda -> A breve (OCR)" & q & ":       a(5, 2)  = ChrW(&HC3):  a(5, 3)  = ChrW(&H102): a(5, 4)  = False" & vbCrLf
    s = s & "    a(6, 0)  = " & q & "dia_007" & q & ": a(6, 1)  = " & q & "a caron -> a breve (OCR)" & q & ":       a(6, 2)  = ChrW(&H1CE): a(6, 3)  = ChrW(&H103): a(6, 4)  = False" & vbCrLf
    s = s & "    a(7, 0)  = " & q & "dia_008" & q & ": a(7, 1)  = " & q & "A caron -> A breve (OCR)" & q & ":       a(7, 2)  = ChrW(&H1CD): a(7, 3)  = ChrW(&H102): a(7, 4)  = False" & vbCrLf
    s = s & "    a(8, 0)  = " & q & "dia_009" & q & ": a(8, 1)  = " & q & "a acute -> a circumflex (OCR)" & q & ":  a(8, 2)  = ChrW(&HE1):  a(8, 3)  = ChrW(&HE2):  a(8, 4)  = False" & vbCrLf
    s = s & "    a(9, 0)  = " & q & "dia_010" & q & ": a(9, 1)  = " & q & "A acute -> A circumflex (OCR)" & q & ":  a(9, 2)  = ChrW(&HC1):  a(9, 3)  = ChrW(&HC2):  a(9, 4)  = False" & vbCrLf
    s = s & "    a(10, 0) = " & q & "dia_011" & q & ": a(10, 1) = " & q & "a grave -> a circumflex (OCR)" & q & ":  a(10, 2) = ChrW(&HE0):  a(10, 3) = ChrW(&HE2):  a(10, 4) = False" & vbCrLf
    s = s & "    a(11, 0) = " & q & "dia_012" & q & ": a(11, 1) = " & q & "A grave -> A circumflex (OCR)" & q & ":  a(11, 2) = ChrW(&HC0):  a(11, 3) = ChrW(&HC2):  a(11, 4) = False" & vbCrLf
    s = s & "    a(12, 0) = " & q & "dia_013" & q & ": a(12, 1) = " & q & "a macron -> a circumflex (OCR)" & q & ": a(12, 2) = ChrW(&H101): a(12, 3) = ChrW(&HE2):  a(12, 4) = False" & vbCrLf
    s = s & "    a(13, 0) = " & q & "dia_014" & q & ": a(13, 1) = " & q & "A macron -> A circumflex (OCR)" & q & ": a(13, 2) = ChrW(&H100): a(13, 3) = ChrW(&HC2):  a(13, 4) = False" & vbCrLf
    s = s & "    a(14, 0) = " & q & "dia_015" & q & ": a(14, 1) = " & q & "a umlaut -> a circumflex (risky)" & q & ":a(14, 2) = ChrW(&HE4):  a(14, 3) = ChrW(&HE2):  a(14, 4) = False" & vbCrLf
    s = s & "    a(15, 0) = " & q & "dia_016" & q & ": a(15, 1) = " & q & "A umlaut -> A circumflex (risky)" & q & ":a(15, 2) = ChrW(&HC4):  a(15, 3) = ChrW(&HC2):  a(15, 4) = False" & vbCrLf
    s = s & "    a(16, 0) = " & q & "dia_017" & q & ": a(16, 1) = " & q & "i acute -> i circumflex (OCR)" & q & ":  a(16, 2) = ChrW(&HED):  a(16, 3) = ChrW(&HEE):  a(16, 4) = False" & vbCrLf
    s = s & "    a(17, 0) = " & q & "dia_018" & q & ": a(17, 1) = " & q & "I acute -> I circumflex (OCR)" & q & ":  a(17, 2) = ChrW(&HCD):  a(17, 3) = ChrW(&HCE):  a(17, 4) = False" & vbCrLf
    s = s & "    a(18, 0) = " & q & "dia_019" & q & ": a(18, 1) = " & q & "i grave -> i circumflex (OCR)" & q & ":  a(18, 2) = ChrW(&HEC):  a(18, 3) = ChrW(&HEE):  a(18, 4) = False" & vbCrLf
    s = s & "    a(19, 0) = " & q & "dia_020" & q & ": a(19, 1) = " & q & "I grave -> I circumflex (OCR)" & q & ":  a(19, 2) = ChrW(&HCC):  a(19, 3) = ChrW(&HCE):  a(19, 4) = False" & vbCrLf
    s = s & "    a(20, 0) = " & q & "dia_021" & q & ": a(20, 1) = " & q & "i macron -> i circumflex (OCR)" & q & ": a(20, 2) = ChrW(&H12B): a(20, 3) = ChrW(&HEE):  a(20, 4) = False" & vbCrLf
    s = s & "    a(21, 0) = " & q & "dia_022" & q & ": a(21, 1) = " & q & "I macron -> I circumflex (OCR)" & q & ": a(21, 2) = ChrW(&H12A): a(21, 3) = ChrW(&HCE):  a(21, 4) = False" & vbCrLf
    s = s & "    a(22, 0) = " & q & "dia_023" & q & ": a(22, 1) = " & q & "i tilda -> i circumflex (OCR)" & q & ":  a(22, 2) = ChrW(&H129): a(22, 3) = ChrW(&HEE):  a(22, 4) = False" & vbCrLf
    s = s & "    a(23, 0) = " & q & "dia_024" & q & ": a(23, 1) = " & q & "I tilda -> I circumflex (OCR)" & q & ":  a(23, 2) = ChrW(&H128): a(23, 3) = ChrW(&HCE):  a(23, 4) = False" & vbCrLf
    s = s & "    a(24, 0) = " & q & "dia_025" & q & ": a(24, 1) = " & q & "i umlaut -> i circumflex (risky)" & q & ":a(24, 2) = ChrW(&HEF):  a(24, 3) = ChrW(&HEE):  a(24, 4) = False" & vbCrLf
    s = s & "    a(25, 0) = " & q & "dia_026" & q & ": a(25, 1) = " & q & "I umlaut -> I circumflex (risky)" & q & ":a(25, 2) = ChrW(&HCF):  a(25, 3) = ChrW(&HCE):  a(25, 4) = False" & vbCrLf
    s = s & "    a(26, 0) = " & q & "dia_add_off" & q & ": a(26, 1) = " & q & "ADAUGA diacritice (dictionar offline ~110 cuvinte)" & q & ": a(26, 2) = " & q & "__ACTION_ADD_DIACRITICS__" & q & ": a(26, 3) = " & q & q & ":     a(26, 4) = False" & vbCrLf
    s = s & "    DiacriticeRules = a" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function RupteRules() As Variant" & vbCrLf
    s = s & "    Dim a(5, 4) As Variant" & vbCrLf
    s = s & "    a(0, 0) = " & q & "rup_001" & q & ": a(0, 1) = " & q & "Soft hyphen + paragraf (uneste fara urma)" & q & ": a(0, 2) = ChrW(&HAD) & " & q & "^p" & q & ": a(0, 3) = " & q & q & ":     a(0, 4) = False" & vbCrLf
    s = s & "    a(1, 0) = " & q & "rup_002" & q & ": a(1, 1) = " & q & "litera-paragraf-litera (uneste strict)" & q & ":   a(1, 2) = " & q & "([a-zA-Z])-^13([a-zA-Z])" & q & ": a(1, 3) = " & q & "\1\2" & q & ":  a(1, 4) = True" & vbCrLf
    s = s & "    a(2, 0) = " & q & "rup_003" & q & ": a(2, 1) = " & q & "litera-spatiu-cratima-spatiu-litera (uneste)" & q & ": a(2, 2) = " & q & "([a-zA-Z]) - ([a-zA-Z])" & q & ": a(2, 3) = " & q & "\1\2" & q & ":   a(2, 4) = True" & vbCrLf
    s = s & "    a(3, 0) = " & q & "rup_004" & q & ": a(3, 1) = " & q & "paragraf fals (uneste cu spatiu)" & q & ":         a(3, 2) = " & q & "([a-zA-Z,;])^13([a-zA-Z])" & q & ": a(3, 3) = " & q & "\1 \2" & q & ": a(3, 4) = True" & vbCrLf
    s = s & "    a(4, 0) = " & q & "rup_005" & q & ": a(4, 1) = " & q & "litera-cratima-spatiu-litera (uneste strict)" & q & ": a(4, 2) = " & q & "([a-zA-Z])- ([a-zA-Z])" & q & ":  a(4, 3) = " & q & "\1\2" & q & ":    a(4, 4) = True" & vbCrLf
    s = s & "    a(5, 0) = " & q & "rup_006" & q & ": a(5, 1) = " & q & "litera-spatiu-cratima-litera (normalizare)" & q & ": a(5, 2) = " & q & "([a-zA-Z]) -([a-zA-Z])" & q & ":  a(5, 3) = " & q & "\1-\2" & q & ":   a(5, 4) = True" & vbCrLf
    s = s & "    RupteRules = a" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Public Function ApplyRuleEx(ByVal rId As String, ByVal rName As String, ByVal findTxt As String, ByVal repTxt As String, ByVal isWild As Boolean) As Long" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    If Left$(findTxt, 9) = ""__ACTION_"" Then" & vbCrLf
    s = s & "        ApplyRuleEx = DoSpecialAction(findTxt)" & vbCrLf
    s = s & "        Exit Function" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Dim cnt As Long" & vbCrLf
    s = s & "    cnt = CountMatchesEx(findTxt, isWild)" & vbCrLf
    s = s & "    If cnt > 0 Then" & vbCrLf
    s = s & "        Dim rng As Range" & vbCrLf
    s = s & "        Set rng = ActiveDocument.Content" & vbCrLf
    s = s & "        With rng.Find" & vbCrLf
    s = s & "            .ClearFormatting" & vbCrLf
    s = s & "            .Replacement.ClearFormatting" & vbCrLf
    s = s & "            .Text = findTxt" & vbCrLf
    s = s & "            .Replacement.Text = repTxt" & vbCrLf
    s = s & "            .Forward = True" & vbCrLf
    s = s & "            .Wrap = wdFindStop" & vbCrLf
    s = s & "            .MatchCase = True" & vbCrLf
    s = s & "            .MatchWildcards = isWild" & vbCrLf
    s = s & "            .Execute Replace:=wdReplaceAll" & vbCrLf
    s = s & "        End With" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    ApplyRuleEx = cnt" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    ApplyRuleEx = 0" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function CountMatchesEx(ByVal ft As String, ByVal wild As Boolean) As Long" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim c As Long" & vbCrLf
    s = s & "    Dim rng As Range" & vbCrLf
    s = s & "    Set rng = ActiveDocument.Content" & vbCrLf
    s = s & "    With rng.Find" & vbCrLf
    s = s & "        .ClearFormatting" & vbCrLf
    s = s & "        .Text = ft" & vbCrLf
    s = s & "        .MatchCase = True" & vbCrLf
    s = s & "        .MatchWildcards = wild" & vbCrLf
    s = s & "        .Wrap = wdFindStop" & vbCrLf
    s = s & "        Do While .Execute" & vbCrLf
    s = s & "            c = c + 1" & vbCrLf
    s = s & "            If c > 100000 Then Exit Do" & vbCrLf
    s = s & "        Loop" & vbCrLf
    s = s & "    End With" & vbCrLf
    s = s & "    CountMatchesEx = c" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    CountMatchesEx = 0" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' ===== Special actions dispatch =====
    s = s & "Private Function DoSpecialAction(ByVal action As String) As Long" & vbCrLf
    s = s & "    Select Case action" & vbCrLf
    s = s & "        Case ""__ACTION_DELETE_SHAPES__""" & vbCrLf
    s = s & "            DoSpecialAction = DeleteAllWordShapes()" & vbCrLf
    s = s & "        Case ""__ACTION_SPECIAL_CHARS__""" & vbCrLf
    s = s & "            DoSpecialAction = ReplaceSpecialCharsWithSpace()" & vbCrLf
    s = s & "        Case ""__ACTION_ADD_DIACRITICS__""" & vbCrLf
    s = s & "            DoSpecialAction = ApplyDiacriticsDictionary()" & vbCrLf
    s = s & "        Case Else" & vbCrLf
    s = s & "            DoSpecialAction = 0" & vbCrLf
    s = s & "    End Select" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Sterge agresiv TOATE imaginile/desenele/SmartArt-urile/OLE-objects din document.
    ' Strategie: sterge direct via .Delete (NU Range.Delete care strica textul);
    ' iteram main body + toate StoryRanges (header/footer/footnotes/etc.).
    s = s & "Private Function DeleteAllWordShapes() As Long" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim doc As Document, total As Long, i As Long, attempts As Long" & vbCrLf
    s = s & "    Set doc = ActiveDocument" & vbCrLf
    s = s & "    If doc.ProtectionType <> wdNoProtection Then doc.Unprotect" & vbCrLf
    s = s & "    Application.ScreenUpdating = False" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    ' Pass 1: InlineShapes in main body (imagini in linia textului)" & vbCrLf
    s = s & "    For i = doc.InlineShapes.Count To 1 Step -1" & vbCrLf
    s = s & "        attempts = attempts + 1" & vbCrLf
    s = s & "        Err.Clear" & vbCrLf
    s = s & "        doc.InlineShapes(i).Delete" & vbCrLf
    s = s & "        If Err.Number = 0 Then total = total + 1" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    ' Pass 2: Floating Shapes in main body (poze cu wrap)" & vbCrLf
    s = s & "    For i = doc.Shapes.Count To 1 Step -1" & vbCrLf
    s = s & "        attempts = attempts + 1" & vbCrLf
    s = s & "        Err.Clear" & vbCrLf
    s = s & "        doc.Shapes(i).Delete" & vbCrLf
    s = s & "        If Err.Number = 0 Then total = total + 1" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    ' Pass 3: toate StoryRanges (header/footer/footnotes/endnotes/comments/textboxes)" & vbCrLf
    s = s & "    Dim story As Range, nextStory As Range, sCnt As Long" & vbCrLf
    s = s & "    Dim storyTypes As Variant, st As Variant" & vbCrLf
    s = s & "    storyTypes = Array(wdMainTextStory, wdFootnotesStory, wdEndnotesStory, _" & vbCrLf
    s = s & "                       wdCommentsStory, wdTextFrameStory, wdEvenPagesHeaderStory, _" & vbCrLf
    s = s & "                       wdPrimaryHeaderStory, wdEvenPagesFooterStory, wdPrimaryFooterStory, _" & vbCrLf
    s = s & "                       wdFirstPageHeaderStory, wdFirstPageFooterStory)" & vbCrLf
    s = s & "    For Each st In storyTypes" & vbCrLf
    s = s & "        Err.Clear" & vbCrLf
    s = s & "        Set story = doc.StoryRanges(CLng(st))" & vbCrLf
    s = s & "        If Err.Number <> 0 Then GoTo NextStoryType" & vbCrLf
    s = s & "        Do While Not story Is Nothing" & vbCrLf
    s = s & "            ' Inline shapes in this story" & vbCrLf
    s = s & "            sCnt = 0" & vbCrLf
    s = s & "            sCnt = story.InlineShapes.Count" & vbCrLf
    s = s & "            For i = sCnt To 1 Step -1" & vbCrLf
    s = s & "                attempts = attempts + 1" & vbCrLf
    s = s & "                Err.Clear" & vbCrLf
    s = s & "                story.InlineShapes(i).Delete" & vbCrLf
    s = s & "                If Err.Number = 0 Then total = total + 1" & vbCrLf
    s = s & "            Next i" & vbCrLf
    s = s & "            ' Floating shapes in this story" & vbCrLf
    s = s & "            sCnt = 0" & vbCrLf
    s = s & "            sCnt = story.ShapeRange.Count" & vbCrLf
    s = s & "            For i = sCnt To 1 Step -1" & vbCrLf
    s = s & "                attempts = attempts + 1" & vbCrLf
    s = s & "                Err.Clear" & vbCrLf
    s = s & "                story.ShapeRange(i).Delete" & vbCrLf
    s = s & "                If Err.Number = 0 Then total = total + 1" & vbCrLf
    s = s & "            Next i" & vbCrLf
    s = s & "            ' next linked story (rare, but covers chained header/footer ranges)" & vbCrLf
    s = s & "            Set nextStory = Nothing" & vbCrLf
    s = s & "            Set nextStory = story.NextStoryRange" & vbCrLf
    s = s & "            Set story = nextStory" & vbCrLf
    s = s & "        Loop" & vbCrLf
    s = s & "NextStoryType:" & vbCrLf
    s = s & "    Next st" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    Application.ScreenUpdating = True" & vbCrLf
    s = s & "    Application.StatusBar = ""Sterse: "" & total & ""/"" & attempts & "" desene""" & vbCrLf
    s = s & "    DeleteAllWordShapes = total" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ReplaceSpecialCharsWithSpace() As Long" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim codes As Variant, i As Long, total As Long" & vbCrLf
    s = s & "    codes = Array(&HFEFF, &HAD, &H200B, &H200C, &H200D, &H200E, &H200F, &H2028, &H2029, &H202A, &H202B, &H202C, &H202D, &H202E, &HFFFC, &H2060, &H180E)" & vbCrLf
    s = s & "    For i = LBound(codes) To UBound(codes)" & vbCrLf
    s = s & "        total = total + ReplaceLiteralAll(ChrW(CLng(codes(i))), "" "")" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    ReplaceSpecialCharsWithSpace = total" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ReplaceLiteralAll(ByVal findChar As String, ByVal replaceChar As String) As Long" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim cnt As Long" & vbCrLf
    s = s & "    cnt = CountMatchesEx(findChar, False)" & vbCrLf
    s = s & "    If cnt > 0 Then" & vbCrLf
    s = s & "        Dim rng As Range" & vbCrLf
    s = s & "        Set rng = ActiveDocument.Content" & vbCrLf
    s = s & "        With rng.Find" & vbCrLf
    s = s & "            .ClearFormatting" & vbCrLf
    s = s & "            .Replacement.ClearFormatting" & vbCrLf
    s = s & "            .Text = findChar" & vbCrLf
    s = s & "            .Replacement.Text = replaceChar" & vbCrLf
    s = s & "            .Forward = True" & vbCrLf
    s = s & "            .Wrap = wdFindStop" & vbCrLf
    s = s & "            .MatchCase = True" & vbCrLf
    s = s & "            .MatchWildcards = False" & vbCrLf
    s = s & "            .Execute Replace:=wdReplaceAll" & vbCrLf
    s = s & "        End With" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    ReplaceLiteralAll = cnt" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    ReplaceLiteralAll = 0" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Apply ALL rules in a category WITHOUT showing the modal frmChecklist.
    ' Used by btnFinalize_Click in frmEbookTools to run the pipeline step-by-step.
    s = s & "Public Function ApplyChecklistCategoryAuto(ByVal cat As String) As Long" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim rules As Variant" & vbCrLf
    s = s & "    rules = GetRulesForCategory(cat)" & vbCrLf
    s = s & "    If IsEmpty(rules) Then Exit Function" & vbCrLf
    s = s & "    Dim n As Long, i As Long, tot As Long, c As Long" & vbCrLf
    s = s & "    n = UBound(rules, 1) + 1" & vbCrLf
    s = s & "    For i = 0 To n - 1" & vbCrLf
    s = s & "        c = ApplyRuleEx(CStr(rules(i, 0)), CStr(rules(i, 1)), CStr(rules(i, 2)), CStr(rules(i, 3)), CBool(rules(i, 4)))" & vbCrLf
    s = s & "        tot = tot + c" & vbCrLf
    s = s & "        DoEvents" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    ApplyChecklistCategoryAuto = tot" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    ApplyChecklistCategoryAuto = 0" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' ============================================================
    ' OFFLINE DIACRITICS DICTIONARY
    ' Adauga diacritice pentru ~110 cuvinte romanesti frecvente.
    ' Pasul ruleaza ca "regula speciala" in checklist-ul Diacritice RO.
    ' Pastreaza majuscula initiala (afisata, Afisata).
    ' ============================================================
    s = s & "Public Function ApplyDiacriticsDictionary() As Long" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim dict As Variant, custom As Variant" & vbCrLf
    s = s & "    dict = GetOfflineDiacriticsDict()" & vbCrLf
    s = s & "    Dim n As Long, i As Long, total As Long" & vbCrLf
    s = s & "    If Not IsEmpty(dict) Then" & vbCrLf
    s = s & "        n = UBound(dict, 1) + 1" & vbCrLf
    s = s & "        For i = 0 To n - 1" & vbCrLf
    s = s & "            total = total + ReplaceWordPreserveCase(CStr(dict(i, 0)), CStr(dict(i, 1)))" & vbCrLf
    s = s & "            If (i Mod 8) = 0 Then DoEvents" & vbCrLf
    s = s & "        Next i" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    ' Aplica si dictionarul USER (din fisier custom_dictionary.txt - vezi GetCustomDictPath)" & vbCrLf
    s = s & "    custom = LoadCustomDictionary()" & vbCrLf
    s = s & "    If Not IsEmpty(custom) Then" & vbCrLf
    s = s & "        n = UBound(custom, 1) + 1" & vbCrLf
    s = s & "        For i = 0 To n - 1" & vbCrLf
    s = s & "            total = total + ReplaceWordPreserveCase(CStr(custom(i, 0)), CStr(custom(i, 1)))" & vbCrLf
    s = s & "            If (i Mod 8) = 0 Then DoEvents" & vbCrLf
    s = s & "        Next i" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    ApplyDiacriticsDictionary = total" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    ApplyDiacriticsDictionary = 0" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Helpers pentru dictionar custom user. Folder hardcodat la install time.
    ' Daca nu exista folder-ul nou (alt PC, alta cale), fallback la %APPDATA%\EbookTools\
    ' Migrare automata: daca exista fisierul vechi in %APPDATA% si NU exista cel nou, copiaza.
    s = s & "Public Function GetCustomDictPath() As String" & vbCrLf
    s = s & "    Dim primary As String, fallback As String, newPath As String, oldPath As String" & vbCrLf
    s = s & "    primary = """ & CUSTOM_DICT_FOLDER & """" & vbCrLf
    s = s & "    fallback = Environ$(""APPDATA"") & ""\EbookTools""" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    ' Verifica daca folder-ul primary exista (daca user-ul a mutat .bas pe alt PC, ar putea sa nu fie acolo)" & vbCrLf
    s = s & "    Dim folder As String" & vbCrLf
    s = s & "    If Len(Dir(primary, vbDirectory)) > 0 Then" & vbCrLf
    s = s & "        folder = primary" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        folder = fallback" & vbCrLf
    s = s & "        On Error Resume Next" & vbCrLf
    s = s & "        MkDir folder" & vbCrLf
    s = s & "        On Error GoTo 0" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    newPath = folder & ""\custom_dictionary.txt""" & vbCrLf
    s = s & "    " & vbCrLf
    s = s & "    ' Migrare automata din vechea locatie %APPDATA%\EbookTools daca user-ul are date vechi acolo" & vbCrLf
    s = s & "    oldPath = Environ$(""APPDATA"") & ""\EbookTools\custom_dictionary.txt""" & vbCrLf
    s = s & "    If StrComp(newPath, oldPath, vbTextCompare) <> 0 Then" & vbCrLf
    s = s & "        If Len(Dir(newPath)) = 0 And Len(Dir(oldPath)) > 0 Then" & vbCrLf
    s = s & "            On Error Resume Next" & vbCrLf
    s = s & "            FileCopy oldPath, newPath" & vbCrLf
    s = s & "            On Error GoTo 0" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    GetCustomDictPath = newPath" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Helpers fisier ADODB.Stream cu detectare encoding (UTF-8 + fallback CP1250)
    ' Vechile fisiere scrise cu Print sunt ANSI/CP1250; noile sunt UTF-8.
    s = s & "Private Function ReadFileWithCharset(ByVal path As String, ByVal cs As String) As String" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If Len(Dir(path)) = 0 Then Exit Function" & vbCrLf
    s = s & "    Dim st As Object" & vbCrLf
    s = s & "    Set st = CreateObject(""ADODB.Stream"")" & vbCrLf
    s = s & "    st.Type = 2" & vbCrLf
    s = s & "    st.Charset = cs" & vbCrLf
    s = s & "    st.Open" & vbCrLf
    s = s & "    st.LoadFromFile path" & vbCrLf
    s = s & "    ReadFileWithCharset = st.ReadText" & vbCrLf
    s = s & "    st.Close" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    If Not st Is Nothing Then st.Close" & vbCrLf
    s = s & "    ReadFileWithCharset = """"" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Smart reader: UTF-8 first; daca rezulta U+FFFD (invalid UTF-8), reincearca CP1250
    s = s & "Private Function ReadFileSmart(ByVal path As String) As String" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    If Len(Dir(path)) = 0 Then Exit Function" & vbCrLf
    s = s & "    Dim r As String" & vbCrLf
    s = s & "    r = ReadFileWithCharset(path, ""utf-8"")" & vbCrLf
    s = s & "    If InStr(1, r, ChrW(&HFFFD)) > 0 Then" & vbCrLf
    s = s & "        r = ReadFileWithCharset(path, ""windows-1250"")" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    ReadFileSmart = r" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Sub WriteFileUTF8(ByVal path As String, ByVal content As String)" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim st As Object" & vbCrLf
    s = s & "    Set st = CreateObject(""ADODB.Stream"")" & vbCrLf
    s = s & "    st.Type = 2" & vbCrLf
    s = s & "    st.Charset = ""utf-8""" & vbCrLf
    s = s & "    st.Open" & vbCrLf
    s = s & "    st.WriteText content" & vbCrLf
    s = s & "    st.SaveToFile path, 2" & vbCrLf
    s = s & "    st.Close" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Function LoadCustomDictionary() As Variant" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim raw As String, lines As Variant, i As Long" & vbCrLf
    s = s & "    Dim noDArr() As String, tplArr() As String, cnt As Long" & vbCrLf
    s = s & "    raw = ReadFileSmart(GetCustomDictPath())" & vbCrLf
    s = s & "    If Len(raw) = 0 Then Exit Function" & vbCrLf
    s = s & "    ' Normalizeaza line endings" & vbCrLf
    s = s & "    raw = Replace(raw, vbCrLf, vbLf)" & vbCrLf
    s = s & "    raw = Replace(raw, vbCr, vbLf)" & vbCrLf
    s = s & "    lines = Split(raw, vbLf)" & vbCrLf
    s = s & "    ReDim noDArr(0 To 999)" & vbCrLf
    s = s & "    ReDim tplArr(0 To 999)" & vbCrLf
    s = s & "    cnt = 0" & vbCrLf
    s = s & "    Dim line As String, eqPos As Long, val As String" & vbCrLf
    s = s & "    For i = 0 To UBound(lines)" & vbCrLf
    s = s & "        line = Trim$(CStr(lines(i)))" & vbCrLf
    s = s & "        If Len(line) = 0 Or Left$(line, 1) = ""#"" Then GoTo NextL" & vbCrLf
    s = s & "        eqPos = InStr(1, line, ""="")" & vbCrLf
    s = s & "        If eqPos < 2 Then GoTo NextL" & vbCrLf
    s = s & "        val = Trim$(Mid$(line, eqPos + 1))" & vbCrLf
    s = s & "        ' SKIP linii corupte (cu ? sau U+FFFD din decodare gresita)" & vbCrLf
    s = s & "        If InStr(1, val, ""?"") > 0 Then GoTo NextL" & vbCrLf
    s = s & "        If InStr(1, val, ChrW(&HFFFD)) > 0 Then GoTo NextL" & vbCrLf
    s = s & "        If cnt > 999 Then GoTo NextL" & vbCrLf
    s = s & "        noDArr(cnt) = LCase$(Trim$(Left$(line, eqPos - 1)))" & vbCrLf
    s = s & "        tplArr(cnt) = val" & vbCrLf
    s = s & "        cnt = cnt + 1" & vbCrLf
    s = s & "NextL:" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    If cnt = 0 Then Exit Function" & vbCrLf
    s = s & "    Dim a As Variant, k As Long" & vbCrLf
    s = s & "    ReDim a(0 To cnt - 1, 0 To 1)" & vbCrLf
    s = s & "    For k = 0 To cnt - 1" & vbCrLf
    s = s & "        a(k, 0) = noDArr(k)" & vbCrLf
    s = s & "        a(k, 1) = tplArr(k)" & vbCrLf
    s = s & "    Next k" & vbCrLf
    s = s & "    LoadCustomDictionary = a" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Public Function AddWordToCustomDictionary(ByVal noDia As String, ByVal withDia As String) As Boolean" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    noDia = Trim$(LCase$(noDia))" & vbCrLf
    s = s & "    withDia = Trim$(withDia)" & vbCrLf
    s = s & "    If Len(noDia) = 0 Or Len(withDia) = 0 Then Exit Function" & vbCrLf
    s = s & "    ' Reject input cu ? - inseamna ca user-ul a copiat din sursa corupta" & vbCrLf
    s = s & "    If InStr(1, withDia, ""?"") > 0 Or InStr(1, noDia, ""?"") > 0 Then Exit Function" & vbCrLf
    s = s & "    ' Citeste TOATE intrarile valide existente (skip corupte si skip same noDia -> overwrite)" & vbCrLf
    s = s & "    Dim raw As String, lines As Variant, i As Long" & vbCrLf
    s = s & "    Dim newContent As String, line As String, eqPos As Long, ed As String, ev As String" & vbCrLf
    s = s & "    raw = ReadFileSmart(GetCustomDictPath())" & vbCrLf
    s = s & "    raw = Replace(raw, vbCrLf, vbLf)" & vbCrLf
    s = s & "    raw = Replace(raw, vbCr, vbLf)" & vbCrLf
    s = s & "    lines = Split(raw, vbLf)" & vbCrLf
    s = s & "    For i = 0 To UBound(lines)" & vbCrLf
    s = s & "        line = Trim$(CStr(lines(i)))" & vbCrLf
    s = s & "        If Len(line) = 0 Then GoTo NextL2" & vbCrLf
    s = s & "        If Left$(line, 1) = ""#"" Then" & vbCrLf
    s = s & "            newContent = newContent & line & vbCrLf" & vbCrLf
    s = s & "            GoTo NextL2" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        eqPos = InStr(1, line, ""="")" & vbCrLf
    s = s & "        If eqPos < 2 Then GoTo NextL2" & vbCrLf
    s = s & "        ev = Trim$(Mid$(line, eqPos + 1))" & vbCrLf
    s = s & "        ' Skip corupte (cu ? sau U+FFFD)" & vbCrLf
    s = s & "        If InStr(1, ev, ""?"") > 0 Then GoTo NextL2" & vbCrLf
    s = s & "        If InStr(1, ev, ChrW(&HFFFD)) > 0 Then GoTo NextL2" & vbCrLf
    s = s & "        ed = LCase$(Trim$(Left$(line, eqPos - 1)))" & vbCrLf
    s = s & "        ' Skip same noDia -> noua versiune va fi adaugata jos" & vbCrLf
    s = s & "        If ed = noDia Then GoTo NextL2" & vbCrLf
    s = s & "        newContent = newContent & ed & ""="" & ev & vbCrLf" & vbCrLf
    s = s & "NextL2:" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    ' Adauga noua intrare" & vbCrLf
    s = s & "    newContent = newContent & noDia & ""="" & withDia & vbCrLf" & vbCrLf
    s = s & "    ' Scrie tot fisierul UTF-8 (overwrite)" & vbCrLf
    s = s & "    WriteFileUTF8 GetCustomDictPath(), newContent" & vbCrLf
    s = s & "    AddWordToCustomDictionary = True" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    AddWordToCustomDictionary = False" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Public Sub AttachUserFormToWord(ByVal frm As Object)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    ' No-op: formularul ramane modeless simplu, ca sa nu blocheze click-ul in document." & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub RefreshMainFormOwner()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Dim uf As Object" & vbCrLf
    s = s & "    For Each uf In UserForms" & vbCrLf
    s = s & "        If LCase$(uf.Name) = ""frmebooktools"" Then" & vbCrLf
    s = s & "            AttachUserFormToWord uf" & vbCrLf
    s = s & "            Exit Sub" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Next uf" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Function IsWordOrEbookToolsForeground() As Boolean" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "#If VBA7 Then" & vbCrLf
    s = s & "    Dim h As LongPtr" & vbCrLf
    s = s & "#Else" & vbCrLf
    s = s & "    Dim h As Long" & vbCrLf
    s = s & "#End If" & vbCrLf
    s = s & "    Dim cls As String, n As Long" & vbCrLf
    s = s & "    h = GetForegroundWindow()" & vbCrLf
    s = s & "    cls = String$(128, vbNullChar)" & vbCrLf
    s = s & "    n = GetClassNameA(h, cls, Len(cls))" & vbCrLf
    s = s & "    If n > 0 Then cls = Left$(cls, n)" & vbCrLf
    s = s & "    IsWordOrEbookToolsForeground = (cls = ""OpusApp"" Or cls = ""_WwF"" Or cls = ""ThunderDFrame"" Or cls = ""ThunderXFrame"")" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function FindMainEbookForm() As Object" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Dim uf As Object" & vbCrLf
    s = s & "    For Each uf In UserForms" & vbCrLf
    s = s & "        If LCase$(uf.Name) = ""frmebooktools"" Then" & vbCrLf
    s = s & "            Set FindMainEbookForm = uf" & vbCrLf
    s = s & "            Exit Function" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Next uf" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Sub MaintainMainFormVisibility()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    If Not m_MainFormWantedVisible Then Exit Sub" & vbCrLf
    s = s & "    Dim uf As Object" & vbCrLf
    s = s & "    Set uf = FindMainEbookForm()" & vbCrLf
    s = s & "    If uf Is Nothing Then Exit Sub" & vbCrLf
    s = s & "    If IsWordOrEbookToolsForeground() Then" & vbCrLf
    s = s & "        If Not uf.Visible Then uf.Show vbModeless" & vbCrLf
    s = s & "        AttachUserFormToWord uf" & vbCrLf
    s = s & "        uf.Repaint" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        If uf.Visible Then uf.Hide" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub HideMainEbookForm()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    m_MainFormWantedVisible = False" & vbCrLf
    s = s & "    Dim uf As Object" & vbCrLf
    s = s & "    Set uf = FindMainEbookForm()" & vbCrLf
    s = s & "    If Not uf Is Nothing Then uf.Hide" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub RecreateMainEbookForm()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    m_MainFormWantedVisible = True" & vbCrLf
    s = s & "    Dim uf As Object" & vbCrLf
    s = s & "    Set uf = FindMainEbookForm()" & vbCrLf
    s = s & "    If Not uf Is Nothing Then Unload uf" & vbCrLf
    s = s & "    DoEvents" & vbCrLf
    s = s & "    ShowMainEbookForm" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub ToggleMainEbookForm()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Dim uf As Object" & vbCrLf
    s = s & "    Set uf = FindMainEbookForm()" & vbCrLf
    s = s & "    If uf Is Nothing Then" & vbCrLf
    s = s & "        m_MainFormWantedVisible = True" & vbCrLf
    s = s & "        ShowMainEbookForm" & vbCrLf
    s = s & "    ElseIf uf.Visible Then" & vbCrLf
    s = s & "        m_MainFormWantedVisible = False" & vbCrLf
    s = s & "        uf.Hide" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        m_MainFormWantedVisible = True" & vbCrLf
    s = s & "        uf.Show vbModeless" & vbCrLf
    s = s & "        AttachUserFormToWord uf" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    ' Watcher Ctrl+Alt+Q: evita complet KeyBindings.Add, care poate ramane cu macro invalid in Normal.dotm.
    s = s & "Public Sub StartAddWordHotkeyWatcher(Optional ByVal showMsg As Boolean = False)" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    DisableAddWordKeyBindings" & vbCrLf
    s = s & "    If m_AddWordTimerId = 0 Then" & vbCrLf
    s = s & "#If VBA7 Then" & vbCrLf
    s = s & "        m_AddWordTimerId = SetTimer(0, 0, 80, AddressOf AddWordHotkeyTimerProc)" & vbCrLf
    s = s & "#Else" & vbCrLf
    s = s & "        m_AddWordTimerId = SetTimer(0, 0, 80, AddressOf AddWordHotkeyTimerProc)" & vbCrLf
    s = s & "#End If" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    If showMsg Then MsgBox ""Taste active: Ctrl+Alt+Q pentru DEX pe selectie; Ctrl+Shift+F10 pentru arata/ascunde meniul EbookTools."", vbInformation Or vbMsgBoxSetForeground, ""EbookTools shortcut""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub StopAddWordHotkeyWatcher()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    If m_AddWordTimerId <> 0 Then" & vbCrLf
    s = s & "        KillTimer 0, m_AddWordTimerId" & vbCrLf
    s = s & "        m_AddWordTimerId = 0" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Sub DisableAddWordKeyBindings()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Application.CustomizationContext = NormalTemplate" & vbCrLf
    s = s & "    Dim existing As Object, kc As Long, oldKc As Long" & vbCrLf
    s = s & "    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyA)" & vbCrLf
    s = s & "    Set existing = FindKey(kc)" & vbCrLf
    s = s & "    If Not existing Is Nothing Then existing.Disable" & vbCrLf
    s = s & "    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyQ)" & vbCrLf
    s = s & "    Set existing = FindKey(kc)" & vbCrLf
    s = s & "    If Not existing Is Nothing Then existing.Disable" & vbCrLf
    s = s & "    oldKc = BuildKeyCode(wdKeyControl, wdKeyShift, wdKeyD)" & vbCrLf
    s = s & "    Set existing = FindKey(oldKc)" & vbCrLf
    s = s & "    If Not existing Is Nothing Then existing.Disable" & vbCrLf
    s = s & "    oldKc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyD)" & vbCrLf
    s = s & "    Set existing = FindKey(oldKc)" & vbCrLf
    s = s & "    If Not existing Is Nothing Then existing.Disable" & vbCrLf
    s = s & "    NormalTemplate.Saved = False" & vbCrLf
    s = s & "    NormalTemplate.Save" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Function AddWordKeyIsDown() As Boolean" & vbCrLf
    s = s & "    AddWordKeyIsDown = (((GetAsyncKeyState(VK_CONTROL) And &H8000) <> 0) And ((GetAsyncKeyState(VK_MENU) And &H8000) <> 0) And ((GetAsyncKeyState(VK_Q) And &H8000) <> 0))" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "#If VBA7 Then" & vbCrLf
    s = s & "Public Sub AddWordHotkeyTimerProc(ByVal hwnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)" & vbCrLf
    s = s & "#Else" & vbCrLf
    s = s & "Public Sub AddWordHotkeyTimerProc(ByVal hwnd As Long, ByVal uMsg As Long, ByVal idEvent As Long, ByVal dwTime As Long)" & vbCrLf
    s = s & "#End If" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    If AddWordKeyIsDown() Then" & vbCrLf
    s = s & "        If Not m_AddWordHotkeyDown Then" & vbCrLf
    s = s & "            m_AddWordHotkeyDown = True" & vbCrLf
    s = s & "            OpenAddWordFormWithSelection" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        m_AddWordHotkeyDown = False" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    ' AutoOpen/AutoNew: rezerva pentru cazul cand Document_Open/New din ThisDocument" & vbCrLf
    ' nu fire-uieste (Word legacy: cand .dotm e atasat ca template la alt doc)." & vbCrLf
    s = s & "Public Sub AutoExec()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    StartAddWordHotkeyWatcher False" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Public Sub LaunchEbookTools()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    StartAddWordHotkeyWatcher False" & vbCrLf
    s = s & "    ShowMainEbookForm" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Public Sub RibbonLaunchEbookTools(control As IRibbonControl)" & vbCrLf
    s = s & "    LaunchEbookTools" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Public Sub AutoOpen()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    StartAddWordHotkeyWatcher False" & vbCrLf
    s = s & "    ShowMainEbookForm" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Public Sub AutoNew()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    StartAddWordHotkeyWatcher False" & vbCrLf
    s = s & "    ShowMainEbookForm" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf
    s = s & "Public Sub ShowMainEbookForm()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    ' Evita dublu-show daca Document_Open + AutoOpen ambele fire-uiesc" & vbCrLf
    s = s & "    m_MainFormWantedVisible = True" & vbCrLf
    s = s & "    If Documents.Count > 0 Then ActiveDocument.Activate" & vbCrLf
    s = s & "    If Not ActiveWindow Is Nothing Then ActiveWindow.Activate" & vbCrLf
    s = s & "    Application.Activate" & vbCrLf
    s = s & "    If Not ActiveWindow Is Nothing Then AppActivate ActiveWindow.Caption" & vbCrLf
    s = s & "    AppActivate Application.Caption" & vbCrLf
    s = s & "    Dim uf As Object" & vbCrLf
    s = s & "    For Each uf In UserForms" & vbCrLf
    s = s & "        If LCase$(uf.Name) = " & q & "frmebooktools" & q & " Then" & vbCrLf
    s = s & "            uf.Hide" & vbCrLf
    s = s & "            DoEvents" & vbCrLf
    s = s & "            uf.Show vbModeless" & vbCrLf
    s = s & "            uf.Repaint" & vbCrLf
    s = s & "            AttachUserFormToWord uf" & vbCrLf
    s = s & "            Exit Sub" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "    Next uf" & vbCrLf
    s = s & "    Dim frm As Object" & vbCrLf
    s = s & "    Set frm = VBA.UserForms.Add(" & q & "frmEbookTools" & q & ")" & vbCrLf
    s = s & "    If Not frm Is Nothing Then frm.Show vbModeless" & vbCrLf
    s = s & "    If Not frm Is Nothing Then frm.Repaint" & vbCrLf
    s = s & "    If Not frm Is Nothing Then AttachUserFormToWord frm" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    ' Public macros: deschidere formular adaugare cuvant (gol sau cu pre-fill din selectie)
    ' Diagnostic shortcut: ruleaza din Alt+F8 ca sa verifici daca Ctrl+Alt+Q e liber si watcher-ul e pornit
    s = s & "Public Sub TestKeybinding()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Dim kc As Long, kb As Object, msg As String" & vbCrLf
    s = s & "    kc = BuildKeyCode(wdKeyControl, wdKeyAlt, wdKeyQ)" & vbCrLf
    s = s & "    Application.CustomizationContext = NormalTemplate" & vbCrLf
    s = s & "    Set kb = FindKey(kc)" & vbCrLf
    s = s & "    If kb Is Nothing Then" & vbCrLf
    s = s & "        msg = ""Ctrl+Alt+Q nu foloseste KeyBindings Word. Este gestionat prin watcher.""" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        msg = ""ATENTIE: inca exista un KeyBinding Word pe Ctrl+Alt+Q: "" & kb.Command & vbCrLf & ""Il sterg acum si pornesc watcher-ul.""" & vbCrLf & "        DisableAddWordKeyBindings" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    MsgBox msg, vbInformation Or vbMsgBoxSetForeground, ""TestKeybinding""" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    ' Macro public BindAddDictShortcut callable manual prin Alt+F8 (ca user-ul sa poata re-bind dupa nevoie)
    s = s & "Public Sub BindAddDictShortcut()" & vbCrLf
    s = s & "    StartAddWordHotkeyWatcher True" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub BindAddDictShortcutManual()" & vbCrLf
    s = s & "    StartAddWordHotkeyWatcher True" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub EbookTools_CtrlAltA_AddWord()" & vbCrLf
    s = s & "    OpenAddWordFormWithSelection" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub BindAddDictShortcutCore(Optional ByVal showMsg As Boolean = False)" & vbCrLf
    s = s & "    StartAddWordHotkeyWatcher showMsg" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Public Sub OpenAddWordForm()" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim frm As Object" & vbCrLf
    s = s & "    Set frm = VBA.UserForms.Add(" & q & "frmAddWord" & q & ")" & vbCrLf
    s = s & "    frm.PreFill " & q & q & ", " & q & q & vbCrLf
    s = s & "    frm.Show" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    MsgBox " & q & "Eroare la deschidere frmAddWord: " & q & " & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    ' Apelat de Ctrl+Alt+Q: ia textul selectat din document si pre-fill primul camp
    s = s & "Public Sub OpenAddWordFormWithSelection()" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    Dim selText As String" & vbCrLf
    s = s & "    selText = """"" & vbCrLf
    s = s & "    If Not Selection Is Nothing Then" & vbCrLf
    s = s & "        selText = Trim$(Selection.Text)" & vbCrLf
    s = s & "        ' Sterge marcaje paragraf finale daca exista" & vbCrLf
    s = s & "        If Right$(selText, 1) = vbCr Then selText = Left$(selText, Len(selText) - 1)" & vbCrLf
    s = s & "        selText = Trim$(selText)" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Dim frm As Object" & vbCrLf
    s = s & "    Set frm = VBA.UserForms.Add(" & q & "frmAddWord" & q & ")" & vbCrLf
    s = s & "    ' Daca selectia are deja diacritice, o punem in al doilea camp si lasam primul gol" & vbCrLf
    s = s & "    ' (user-ul scrie versiunea fara diacritice). Altfel o punem in primul camp." & vbCrLf
    s = s & "    Dim hasDia As Boolean: hasDia = HasRoDiacritics(selText)" & vbCrLf
    s = s & "    If hasDia Then" & vbCrLf
    s = s & "        frm.PreFill StripRoDiacritics(selText), selText" & vbCrLf
    s = s & "    Else" & vbCrLf
    s = s & "        frm.PreFill selText, " & q & q & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    frm.Show" & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    MsgBox " & q & "Eroare la deschidere frmAddWord: " & q & " & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    ' Helpers pentru detectare/eliminare diacritice romanesti
    s = s & "Private Function HasRoDiacritics(ByVal txt As String) As Boolean" & vbCrLf
    s = s & "    Dim i As Long, ch As Long" & vbCrLf
    s = s & "    For i = 1 To Len(txt)" & vbCrLf
    s = s & "        ch = AscW(Mid$(txt, i, 1))" & vbCrLf
    s = s & "        Select Case ch" & vbCrLf
    s = s & "            Case 258, 259, 194, 226, 206, 238, 536, 537, 538, 539" & vbCrLf
    s = s & "                HasRoDiacritics = True" & vbCrLf
    s = s & "                Exit Function" & vbCrLf
    s = s & "        End Select" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function StripRoDiacritics(ByVal txt As String) As String" & vbCrLf
    s = s & "    Dim i As Long, ch As Long, out As String, c As String" & vbCrLf
    s = s & "    For i = 1 To Len(txt)" & vbCrLf
    s = s & "        c = Mid$(txt, i, 1): ch = AscW(c)" & vbCrLf
    s = s & "        Select Case ch" & vbCrLf
    s = s & "            Case 258, 226, 194: out = out & " & q & "A" & q & vbCrLf
    s = s & "            Case 259: out = out & " & q & "a" & q & vbCrLf
    s = s & "            Case 206: out = out & " & q & "I" & q & vbCrLf
    s = s & "            Case 238: out = out & " & q & "i" & q & vbCrLf
    s = s & "            Case 536: out = out & " & q & "S" & q & vbCrLf
    s = s & "            Case 537: out = out & " & q & "s" & q & vbCrLf
    s = s & "            Case 538: out = out & " & q & "T" & q & vbCrLf
    s = s & "            Case 539: out = out & " & q & "t" & q & vbCrLf
    s = s & "            Case Else: out = out & c" & vbCrLf
    s = s & "        End Select" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    StripRoDiacritics = out" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ReplaceWordPreserveCase(ByVal noDia As String, ByVal withDia As String) As Long" & vbCrLf
    s = s & "    Dim total As Long" & vbCrLf
    s = s & "    Dim lcN As String, lcD As String, icN As String, icD As String" & vbCrLf
    s = s & "    lcN = LCase$(noDia)" & vbCrLf
    s = s & "    lcD = LCase$(withDia)" & vbCrLf
    s = s & "    total = total + ReplaceWordCaseSensitive(lcN, lcD)" & vbCrLf
    s = s & "    icN = UCase$(Left$(lcN, 1)) & Mid$(lcN, 2)" & vbCrLf
    s = s & "    icD = UCaseRO(Left$(lcD, 1)) & Mid$(lcD, 2)" & vbCrLf
    s = s & "    If icN <> lcN Then total = total + ReplaceWordCaseSensitive(icN, icD)" & vbCrLf
    s = s & "    ReplaceWordPreserveCase = total" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function UCaseRO(ByVal ch As String) As String" & vbCrLf
    s = s & "    If Len(ch) = 0 Then Exit Function" & vbCrLf
    s = s & "    Select Case AscW(Left$(ch, 1))" & vbCrLf
    s = s & "        Case 259: UCaseRO = ChrW(258)" & vbCrLf
    s = s & "        Case 226: UCaseRO = ChrW(194)" & vbCrLf
    s = s & "        Case 238: UCaseRO = ChrW(206)" & vbCrLf
    s = s & "        Case 537: UCaseRO = ChrW(536)" & vbCrLf
    s = s & "        Case 539: UCaseRO = ChrW(538)" & vbCrLf
    s = s & "        Case Else: UCaseRO = UCase$(ch)" & vbCrLf
    s = s & "    End Select" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function ReplaceWordCaseSensitive(ByVal findTxt As String, ByVal replTxt As String) As Long" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim cnt As Long, rng As Range" & vbCrLf
    s = s & "    cnt = CountWholeWordMatches(findTxt)" & vbCrLf
    s = s & "    If cnt > 0 Then" & vbCrLf
    s = s & "        Set rng = ActiveDocument.Content" & vbCrLf
    s = s & "        With rng.Find" & vbCrLf
    s = s & "            .ClearFormatting" & vbCrLf
    s = s & "            .Replacement.ClearFormatting" & vbCrLf
    s = s & "            .Text = findTxt" & vbCrLf
    s = s & "            .Replacement.Text = replTxt" & vbCrLf
    s = s & "            .Forward = True" & vbCrLf
    s = s & "            .Wrap = wdFindStop" & vbCrLf
    s = s & "            .MatchCase = True" & vbCrLf
    s = s & "            .MatchWildcards = False" & vbCrLf
    s = s & "            .MatchWholeWord = True" & vbCrLf
    s = s & "            .Execute Replace:=wdReplaceAll" & vbCrLf
    s = s & "        End With" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    ReplaceWordCaseSensitive = cnt" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    ReplaceWordCaseSensitive = 0" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    s = s & "Private Function CountWholeWordMatches(ByVal ft As String) As Long" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then Exit Function" & vbCrLf
    s = s & "    Dim c As Long, rng As Range" & vbCrLf
    s = s & "    Set rng = ActiveDocument.Content" & vbCrLf
    s = s & "    With rng.Find" & vbCrLf
    s = s & "        .ClearFormatting" & vbCrLf
    s = s & "        .Text = ft" & vbCrLf
    s = s & "        .MatchCase = True" & vbCrLf
    s = s & "        .MatchWildcards = False" & vbCrLf
    s = s & "        .MatchWholeWord = True" & vbCrLf
    s = s & "        .Wrap = wdFindStop" & vbCrLf
    s = s & "        Do While .Execute" & vbCrLf
    s = s & "            c = c + 1" & vbCrLf
    s = s & "            If c > 100000 Then Exit Do" & vbCrLf
    s = s & "        Loop" & vbCrLf
    s = s & "    End With" & vbCrLf
    s = s & "    CountWholeWordMatches = c" & vbCrLf
    s = s & "    Exit Function" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    CountWholeWordMatches = 0" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Helper for the GENERATED code: expanda placeholdere [a][A][^a][^A][i][I][s][S][t][T]
    ' la caracterele Unicode romanesti corespunzatoare. Folosit la build-time sa nu fim
    ' nevoiti sa avem ChrW peste tot in dictionar.
    s = s & "Private Function ExpandRO(ByVal txt As String) As String" & vbCrLf
    s = s & "    txt = Replace(txt, ""[a]"", ChrW(259))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[A]"", ChrW(258))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[~a]"", ChrW(226))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[~A]"", ChrW(194))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[i]"", ChrW(238))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[I]"", ChrW(206))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[s]"", ChrW(537))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[S]"", ChrW(536))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[t]"", ChrW(539))" & vbCrLf
    s = s & "    txt = Replace(txt, ""[T]"", ChrW(538))" & vbCrLf
    s = s & "    ExpandRO = txt" & vbCrLf
    s = s & "End Function" & vbCrLf & vbCrLf

    ' Build the dictionary using template placeholders (ASCII-safe in .bas):
    '   [a]=a-breve  [A]=A-breve  [~a]=a-circumflex  [~A]=A-circumflex
    '   [i]=i-circumflex  [I]=I-circumflex  [s]=s-comma  [S]=S-comma
    '   [t]=t-comma  [T]=T-comma
    s = s & "Private Function GetOfflineDiacriticsDict() As Variant" & vbCrLf

    ' Build dictionary via per-entry statements (no Array literal — VBA limits
    ' line continuations to 25 per statement; 130+ entries would not compile).
    Dim noDArr() As String, tplArr() As String, cnt As Long
    ReDim noDArr(0 To 199): ReDim tplArr(0 To 199)
    cnt = 0
    AddDictPair noDArr, tplArr, cnt, "afisat",          "afi[s]at"
    AddDictPair noDArr, tplArr, cnt, "afisata",         "afi[s]at[a]"
    AddDictPair noDArr, tplArr, cnt, "afisate",         "afi[s]ate"
    AddDictPair noDArr, tplArr, cnt, "afisati",         "afi[s]a[t]i"
    AddDictPair noDArr, tplArr, cnt, "anatomica",       "anatomic[a]"
    AddDictPair noDArr, tplArr, cnt, "articulara",      "articular[a]"
    AddDictPair noDArr, tplArr, cnt, "articulatia",     "articula[t]ia"
    AddDictPair noDArr, tplArr, cnt, "articulatie",     "articula[t]ie"
    AddDictPair noDArr, tplArr, cnt, "articulatii",     "articula[t]ii"
    AddDictPair noDArr, tplArr, cnt, "ascutita",        "ascu[t]it[a]"
    AddDictPair noDArr, tplArr, cnt, "asteapta",        "a[s]teapt[a]"
    AddDictPair noDArr, tplArr, cnt, "asa",             "a[s]a"
    AddDictPair noDArr, tplArr, cnt, "atentie",         "aten[t]ie"
    AddDictPair noDArr, tplArr, cnt, "atentia",         "aten[t]ia"
    AddDictPair noDArr, tplArr, cnt, "biologica",       "biologic[a]"
    AddDictPair noDArr, tplArr, cnt, "bolnava",         "bolnav[a]"
    AddDictPair noDArr, tplArr, cnt, "cervicala",       "cervical[a]"
    AddDictPair noDArr, tplArr, cnt, "coborata",        "cobor[~a]t[a]"
    AddDictPair noDArr, tplArr, cnt, "coloana",         "coloan[a]"
    AddDictPair noDArr, tplArr, cnt, "contractura",     "contractur[a]"
    AddDictPair noDArr, tplArr, cnt, "dimineata",       "diminea[t][a]"
    AddDictPair noDArr, tplArr, cnt, "diminuata",       "diminuat[a]"
    AddDictPair noDArr, tplArr, cnt, "fara",            "f[a]r[a]"
    AddDictPair noDArr, tplArr, cnt, "fiziologica",     "fiziologic[a]"
    AddDictPair noDArr, tplArr, cnt, "frumoasa",        "frumoas[a]"
    AddDictPair noDArr, tplArr, cnt, "functia",         "func[t]ia"
    AddDictPair noDArr, tplArr, cnt, "functie",         "func[t]ie"
    AddDictPair noDArr, tplArr, cnt, "functii",         "func[t]ii"
    AddDictPair noDArr, tplArr, cnt, "functioneaza",    "func[t]ioneaz[a]"
    AddDictPair noDArr, tplArr, cnt, "gand",            "g[~a]nd"
    AddDictPair noDArr, tplArr, cnt, "gandit",          "g[~a]ndit"
    AddDictPair noDArr, tplArr, cnt, "ganduri",         "g[~a]nduri"
    AddDictPair noDArr, tplArr, cnt, "ingrijit",        "[i]ngrijit"
    AddDictPair noDArr, tplArr, cnt, "ingrijita",       "[i]ngrijit[a]"
    AddDictPair noDArr, tplArr, cnt, "impreuna",        "[i]mpreun[a]"
    AddDictPair noDArr, tplArr, cnt, "inca",            "[i]nc[a]"
    AddDictPair noDArr, tplArr, cnt, "inainte",         "[i]nainte"
    AddDictPair noDArr, tplArr, cnt, "inapoi",          "[i]napoi"
    AddDictPair noDArr, tplArr, cnt, "inalt",           "[i]nalt"
    AddDictPair noDArr, tplArr, cnt, "inalta",          "[i]nalt[a]"
    AddDictPair noDArr, tplArr, cnt, "inalti",          "[i]nal[t]i"
    AddDictPair noDArr, tplArr, cnt, "incepe",          "[i]ncepe"
    AddDictPair noDArr, tplArr, cnt, "inceput",         "[i]nceput"
    AddDictPair noDArr, tplArr, cnt, "incercat",        "[i]ncercat"
    AddDictPair noDArr, tplArr, cnt, "incercata",       "[i]ncercat[a]"
    AddDictPair noDArr, tplArr, cnt, "incepand",        "[i]ncep[~a]nd"
    AddDictPair noDArr, tplArr, cnt, "inchis",          "[i]nchis"
    AddDictPair noDArr, tplArr, cnt, "inchisa",         "[i]nchis[a]"
    AddDictPair noDArr, tplArr, cnt, "ingust",          "[i]ngust"
    AddDictPair noDArr, tplArr, cnt, "ingusta",         "[i]ngust[a]"
    AddDictPair noDArr, tplArr, cnt, "intai",           "[i]nt[~a]i"
    AddDictPair noDArr, tplArr, cnt, "inteleg",         "[i]n[t]eleg"
    AddDictPair noDArr, tplArr, cnt, "intelegere",      "[i]n[t]elegere"
    AddDictPair noDArr, tplArr, cnt, "intelegerea",     "[i]n[t]elegerea"
    AddDictPair noDArr, tplArr, cnt, "intelegi",        "[i]n[t]elegi"
    AddDictPair noDArr, tplArr, cnt, "intelept",        "[i]n[t]elept"
    AddDictPair noDArr, tplArr, cnt, "intelepciune",    "[i]n[t]elepciune"
    AddDictPair noDArr, tplArr, cnt, "intelepciunea",   "[i]n[t]elepciunea"
    AddDictPair noDArr, tplArr, cnt, "intoarce",        "[i]ntoarce"
    AddDictPair noDArr, tplArr, cnt, "intoarcere",      "[i]ntoarcere"
    AddDictPair noDArr, tplArr, cnt, "intoarsa",        "[i]ntoars[a]"
    AddDictPair noDArr, tplArr, cnt, "intors",          "[i]ntors"
    AddDictPair noDArr, tplArr, cnt, "intre",           "[i]ntre"
    AddDictPair noDArr, tplArr, cnt, "intrebare",       "[i]ntrebare"
    AddDictPair noDArr, tplArr, cnt, "intrebat",        "[i]ntrebat"
    AddDictPair noDArr, tplArr, cnt, "intrebata",       "[i]ntrebat[a]"
    AddDictPair noDArr, tplArr, cnt, "intristat",       "[i]ntristat"
    AddDictPair noDArr, tplArr, cnt, "intunecat",       "[i]ntunecat"
    AddDictPair noDArr, tplArr, cnt, "intunecata",      "[i]ntunecat[a]"
    AddDictPair noDArr, tplArr, cnt, "intuneric",       "[i]ntuneric"
    AddDictPair noDArr, tplArr, cnt, "imbatranit",      "[i]mb[a]tr[~a]nit"
    AddDictPair noDArr, tplArr, cnt, "ingrijorat",      "[i]ngrijorat"
    AddDictPair noDArr, tplArr, cnt, "ingrijorata",     "[i]ngrijorat[a]"
    AddDictPair noDArr, tplArr, cnt, "indragostit",     "[i]ndr[a]gostit"
    AddDictPair noDArr, tplArr, cnt, "indragostita",    "[i]ndr[a]gostit[a]"
    AddDictPair noDArr, tplArr, cnt, "indrazneala",     "[i]ndr[a]zneal[a]"
    AddDictPair noDArr, tplArr, cnt, "infatisare",      "[i]nf[a][t]i[s]are"
    AddDictPair noDArr, tplArr, cnt, "infatisat",       "[i]nf[a][t]i[s]at"
    AddDictPair noDArr, tplArr, cnt, "infrumusetat",    "[i]nfrumuse[t]at"
    AddDictPair noDArr, tplArr, cnt, "infurie",         "[i]nfurie"
    AddDictPair noDArr, tplArr, cnt, "infuriat",        "[i]nfuriat"
    AddDictPair noDArr, tplArr, cnt, "ingheta",         "[i]nghea[t]a"
    AddDictPair noDArr, tplArr, cnt, "inghetat",        "[i]nghe[t]at"
    AddDictPair noDArr, tplArr, cnt, "inghite",         "[i]nghite"
    AddDictPair noDArr, tplArr, cnt, "intamplare",      "[i]nt[~a]mplare"
    AddDictPair noDArr, tplArr, cnt, "intamplari",      "[i]nt[~a]mpl[a]ri"
    AddDictPair noDArr, tplArr, cnt, "intamplat",       "[i]nt[~a]mplat"
    AddDictPair noDArr, tplArr, cnt, "intamplata",      "[i]nt[~a]mplat[a]"
    AddDictPair noDArr, tplArr, cnt, "intamplator",     "[i]nt[~a]mpl[a]tor"
    AddDictPair noDArr, tplArr, cnt, "increzator",      "[i]ncrez[a]tor"
    AddDictPair noDArr, tplArr, cnt, "ingenuncheat",    "[i]ngenuncheat"
    AddDictPair noDArr, tplArr, cnt, "ingenuncheata",   "[i]ngenuncheat[a]"
    AddDictPair noDArr, tplArr, cnt, "intelepteste",    "[i]n[t]elep[t]e[s]te"
    AddDictPair noDArr, tplArr, cnt, "laterala",        "lateral[a]"
    AddDictPair noDArr, tplArr, cnt, "lordoza",         "lordoz[a]"
    AddDictPair noDArr, tplArr, cnt, "mancat",          "m[~a]ncat"
    AddDictPair noDArr, tplArr, cnt, "mancata",         "m[~a]ncat[a]"
    AddDictPair noDArr, tplArr, cnt, "mana",            "m[~a]n[a]"
    AddDictPair noDArr, tplArr, cnt, "medicala",        "medical[a]"
    AddDictPair noDArr, tplArr, cnt, "musculara",       "muscular[a]"
    AddDictPair noDArr, tplArr, cnt, "natiune",         "na[t]iune"
    AddDictPair noDArr, tplArr, cnt, "natiunea",        "na[t]iunea"
    AddDictPair noDArr, tplArr, cnt, "obosita",         "obosit[a]"
    AddDictPair noDArr, tplArr, cnt, "organizata",      "organizat[a]"
    AddDictPair noDArr, tplArr, cnt, "organizatie",     "organiza[t]ie"
    AddDictPair noDArr, tplArr, cnt, "organizatii",     "organiza[t]ii"
    AddDictPair noDArr, tplArr, cnt, "patologica",      "patologic[a]"
    AddDictPair noDArr, tplArr, cnt, "plange",          "pl[~a]nge"
    AddDictPair noDArr, tplArr, cnt, "postura",         "postur[a]"
    AddDictPair noDArr, tplArr, cnt, "radiologica",     "radiologic[a]"
    AddDictPair noDArr, tplArr, cnt, "ramas",           "r[a]mas"
    AddDictPair noDArr, tplArr, cnt, "ramasa",          "r[a]mas[a]"
    AddDictPair noDArr, tplArr, cnt, "rectificata",     "rectificat[a]"
    AddDictPair noDArr, tplArr, cnt, "salvata",         "salvat[a]"
    AddDictPair noDArr, tplArr, cnt, "saraca",          "s[a]rac[a]"
    AddDictPair noDArr, tplArr, cnt, "sanatoasa",       "s[a]n[a]toas[a]"
    AddDictPair noDArr, tplArr, cnt, "schimbata",       "schimbat[a]"
    AddDictPair noDArr, tplArr, cnt, "si",              "[s]i"
    AddDictPair noDArr, tplArr, cnt, "sugereaza",       "sugereaz[a]"
    AddDictPair noDArr, tplArr, cnt, "tanara",          "t[~a]n[a]r[a]"
    AddDictPair noDArr, tplArr, cnt, "tara",            "[t]ara"
    AddDictPair noDArr, tplArr, cnt, "tari",            "[t][a]ri"
    AddDictPair noDArr, tplArr, cnt, "tensionata",      "tensionat[a]"
    AddDictPair noDArr, tplArr, cnt, "urat",            "ur[~a]t"
    AddDictPair noDArr, tplArr, cnt, "urata",           "ur[~a]t[a]"
    AddDictPair noDArr, tplArr, cnt, "usor",            "u[s]or"
    AddDictPair noDArr, tplArr, cnt, "usoara",          "u[s]oar[a]"
    AddDictPair noDArr, tplArr, cnt, "vazut",           "v[a]zut"
    AddDictPair noDArr, tplArr, cnt, "vazuta",          "v[a]zut[a]"
    AddDictPair noDArr, tplArr, cnt, "zambeste",        "z[~a]mbe[s]te"
    AddDictPair noDArr, tplArr, cnt, "zambind",         "z[~a]mbind"
    AddDictPair noDArr, tplArr, cnt, "zambit",          "z[~a]mbit"

    s = s & "    Dim a As Variant" & vbCrLf
    s = s & "    ReDim a(0 To " & (cnt - 1) & ", 0 To 1)" & vbCrLf
    Dim m As Long
    For m = 0 To cnt - 1
        Dim noD As String, tplD As String
        noD = Replace(noDArr(m), """", """""")
        tplD = Replace(tplArr(m), """", """""")
        s = s & "    a(" & m & ", 0) = """ & noD & """: a(" & m & ", 1) = ExpandRO(""" & tplD & """)" & vbCrLf
    Next m
    s = s & "    GetOfflineDiacriticsDict = a" & vbCrLf
    s = s & "End Function" & vbCrLf

    GetChecklistModuleCode = s
End Function

Private Sub AddDictPair(ByRef noDArr() As String, ByRef tplArr() As String, ByRef cnt As Long, ByVal noD As String, ByVal tpl As String)
    noDArr(cnt) = noD
    tplArr(cnt) = tpl
    cnt = cnt + 1
End Sub

Private Function GetChecklistFormCode() As String
    Dim s As String
    Dim q As String
    q = Chr(34)

    s = "Option Explicit" & vbCrLf
    s = s & "Private m_Category As String" & vbCrLf
    s = s & "Private m_RuleCount As Long" & vbCrLf
    s = s & "Private m_RuleIds() As String" & vbCrLf
    s = s & "Private m_RuleNames() As String" & vbCrLf
    s = s & "Private m_RuleFinds() As String" & vbCrLf
    s = s & "Private m_RuleReplaces() As String" & vbCrLf
    s = s & "Private m_RuleWilds() As Boolean" & vbCrLf & vbCrLf

    s = s & "Public Sub InitCategory(ByVal cat As String, ByVal title As String)" & vbCrLf
    s = s & "    m_Category = cat" & vbCrLf
    s = s & "    Me.Caption = title" & vbCrLf
    s = s & "    LoadRules cat" & vbCrLf
    s = s & "    BuildUI" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Sub LoadRules(ByVal cat As String)" & vbCrLf
    s = s & "    Dim rules As Variant" & vbCrLf
    s = s & "    rules = GetRulesForCategory(cat)" & vbCrLf
    s = s & "    If IsEmpty(rules) Then" & vbCrLf
    s = s & "        m_RuleCount = 0" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    m_RuleCount = UBound(rules, 1) + 1" & vbCrLf
    s = s & "    ReDim m_RuleIds(0 To m_RuleCount - 1)" & vbCrLf
    s = s & "    ReDim m_RuleNames(0 To m_RuleCount - 1)" & vbCrLf
    s = s & "    ReDim m_RuleFinds(0 To m_RuleCount - 1)" & vbCrLf
    s = s & "    ReDim m_RuleReplaces(0 To m_RuleCount - 1)" & vbCrLf
    s = s & "    ReDim m_RuleWilds(0 To m_RuleCount - 1)" & vbCrLf
    s = s & "    Dim i As Long" & vbCrLf
    s = s & "    For i = 0 To m_RuleCount - 1" & vbCrLf
    s = s & "        m_RuleIds(i) = CStr(rules(i, 0))" & vbCrLf
    s = s & "        m_RuleNames(i) = CStr(rules(i, 1))" & vbCrLf
    s = s & "        m_RuleFinds(i) = CStr(rules(i, 2))" & vbCrLf
    s = s & "        m_RuleReplaces(i) = CStr(rules(i, 3))" & vbCrLf
    s = s & "        m_RuleWilds(i) = CBool(rules(i, 4))" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Sub BuildUI()" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    Do While fraRules.Controls.Count > 0" & vbCrLf
    s = s & "        fraRules.Controls.Remove 0" & vbCrLf
    s = s & "    Loop" & vbCrLf
    s = s & "    On Error GoTo 0" & vbCrLf
    s = s & "    Dim y As Long" & vbCrLf
    s = s & "    y = 6" & vbCrLf
    s = s & "    Dim i As Long" & vbCrLf
    s = s & "    For i = 0 To m_RuleCount - 1" & vbCrLf
    s = s & "        Dim chk As MSForms.CheckBox" & vbCrLf
    s = s & "        Set chk = fraRules.Controls.Add(" & q & "Forms.CheckBox.1" & q & ", " & q & "chk_" & q & " & i, True)" & vbCrLf
    s = s & "        chk.Caption = m_RuleIds(i) & " & q & "  -  " & q & " & m_RuleNames(i)" & vbCrLf
    s = s & "        chk.Value = True" & vbCrLf
    s = s & "        chk.Left = 6" & vbCrLf
    s = s & "        chk.Top = y" & vbCrLf
    s = s & "        chk.Width = 340" & vbCrLf
    s = s & "        chk.Height = 18" & vbCrLf
    s = s & "        chk.Font.Size = 9" & vbCrLf
    s = s & "        Dim lbl As MSForms.Label" & vbCrLf
    s = s & "        Set lbl = fraRules.Controls.Add(" & q & "Forms.Label.1" & q & ", " & q & "lbl_" & q & " & i, True)" & vbCrLf
    s = s & "        lbl.Caption = " & q & "in asteptare" & q & vbCrLf
    s = s & "        lbl.Left = 352" & vbCrLf
    s = s & "        lbl.Top = y" & vbCrLf
    s = s & "        lbl.Width = 155" & vbCrLf
    s = s & "        lbl.Height = 18" & vbCrLf
    s = s & "        lbl.Font.Size = 9" & vbCrLf
    s = s & "        lbl.Font.Bold = True" & vbCrLf
    s = s & "        lbl.BackColor = RGB(240, 240, 240)" & vbCrLf
    s = s & "        lbl.ForeColor = RGB(120, 120, 120)" & vbCrLf
    s = s & "        lbl.TextAlign = 2" & vbCrLf
    s = s & "        lbl.BorderStyle = 1" & vbCrLf
    s = s & "        y = y + 22" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    On Error Resume Next" & vbCrLf
    s = s & "    fraRules.ScrollHeight = y + 8" & vbCrLf
    s = s & "    On Error GoTo 0" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Sub btnReplace_Click()" & vbCrLf
    s = s & "    On Error GoTo EH" & vbCrLf
    s = s & "    If ActiveDocument Is Nothing Then" & vbCrLf
    s = s & "        MsgBox " & q & "Nu este niciun document activ." & q & ", vbExclamation" & vbCrLf
    s = s & "        Exit Sub" & vbCrLf
    s = s & "    End If" & vbCrLf
    s = s & "    Dim totalApplied As Long" & vbCrLf
    s = s & "    Dim i As Long" & vbCrLf
    s = s & "    For i = 0 To m_RuleCount - 1" & vbCrLf
    s = s & "        Dim chkCtl As Object" & vbCrLf
    s = s & "        Dim lblCtl As Object" & vbCrLf
    s = s & "        Set chkCtl = fraRules.Controls(" & q & "chk_" & q & " & i)" & vbCrLf
    s = s & "        Set lblCtl = fraRules.Controls(" & q & "lbl_" & q & " & i)" & vbCrLf
    s = s & "        If chkCtl.Value Then" & vbCrLf
    s = s & "            lblCtl.Caption = " & q & "...procesare" & q & vbCrLf
    s = s & "            lblCtl.BackColor = RGB(255, 240, 150)" & vbCrLf
    s = s & "            lblCtl.ForeColor = RGB(100, 80, 0)" & vbCrLf
    s = s & "            Me.Repaint" & vbCrLf
    s = s & "            DoEvents" & vbCrLf
    s = s & "            Dim cnt As Long" & vbCrLf
    s = s & "            cnt = ApplyRuleEx(m_RuleIds(i), m_RuleNames(i), m_RuleFinds(i), m_RuleReplaces(i), m_RuleWilds(i))" & vbCrLf
    s = s & "            totalApplied = totalApplied + cnt" & vbCrLf
    s = s & "            If cnt > 0 Then" & vbCrLf
    s = s & "                lblCtl.Caption = " & q & "MODIFICAT (" & q & " & cnt & " & q & ")" & q & vbCrLf
    s = s & "                lblCtl.BackColor = RGB(180, 238, 180)" & vbCrLf
    s = s & "                lblCtl.ForeColor = RGB(0, 100, 0)" & vbCrLf
    s = s & "            Else" & vbCrLf
    s = s & "                lblCtl.Caption = " & q & "0 (nimic de schimbat)" & q & vbCrLf
    s = s & "                lblCtl.BackColor = RGB(220, 220, 220)" & vbCrLf
    s = s & "                lblCtl.ForeColor = RGB(100, 100, 100)" & vbCrLf
    s = s & "            End If" & vbCrLf
    s = s & "        Else" & vbCrLf
    s = s & "            lblCtl.Caption = " & q & "sarit" & q & vbCrLf
    s = s & "            lblCtl.BackColor = RGB(230, 230, 230)" & vbCrLf
    s = s & "            lblCtl.ForeColor = RGB(120, 120, 120)" & vbCrLf
    s = s & "        End If" & vbCrLf
    s = s & "        Me.Repaint" & vbCrLf
    s = s & "        DoEvents" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "    Me.Caption = Me.Caption & " & q & "  [Total aplicate: " & q & " & totalApplied & " & q & "]" & q & vbCrLf
    s = s & "    Exit Sub" & vbCrLf
    s = s & "EH:" & vbCrLf
    s = s & "    MsgBox " & q & "Eroare la procesare: " & q & " & Err.Description, vbCritical" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Sub btnSelectAll_Click()" & vbCrLf
    s = s & "    Dim i As Long" & vbCrLf
    s = s & "    For i = 0 To m_RuleCount - 1" & vbCrLf
    s = s & "        On Error Resume Next" & vbCrLf
    s = s & "        fraRules.Controls(" & q & "chk_" & q & " & i).Value = True" & vbCrLf
    s = s & "        On Error GoTo 0" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Sub btnSelectNone_Click()" & vbCrLf
    s = s & "    Dim i As Long" & vbCrLf
    s = s & "    For i = 0 To m_RuleCount - 1" & vbCrLf
    s = s & "        On Error Resume Next" & vbCrLf
    s = s & "        fraRules.Controls(" & q & "chk_" & q & " & i).Value = False" & vbCrLf
    s = s & "        On Error GoTo 0" & vbCrLf
    s = s & "    Next i" & vbCrLf
    s = s & "End Sub" & vbCrLf & vbCrLf

    s = s & "Private Sub btnClose_Click()" & vbCrLf
    s = s & "    Unload Me" & vbCrLf
    s = s & "End Sub" & vbCrLf

    GetChecklistFormCode = s
End Function
