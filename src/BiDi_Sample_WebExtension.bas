Attribute VB_Name = "BiDi_Sample_WebExtension"
Option Explicit
' WebDriver BiDi for SeleniumVBA
' https://github.com/hanamichi77777/WebDriver-BiDi-for-SeleniumVBA
' Version 9.1 / MIT License / Copyright (c) hanamichi77777
'
' Optional sample, not part of SeleniumVBA_BiDi.xlsm. Import it into a project that
' already contains BiDi_Sample, which declares MESSAGEbox and its constants.

' Sample_InstallExtension - Install Google Translate through WebDriver BiDi
' Current Chrome installs this unpacked extension at runtime with
' webExtension.install; classic capabilities and --load-extension are not used.
' Google Translate must already be installed in your everyday Chrome profile
' (Default); the newest version folder containing manifest.json is used, so
' extension updates need no code change. Older Chrome/ChromeDriver builds may
' also need --remote-debugging-pipe and --enable-unsafe-extension-debugging.
' Managed browser policy may still block installation.
Public Sub Sample_InstallExtension()
  Const EXTENSION_ID As String = "aapbdbdomjkkjkaonfhkkikfgjllcleb"

  ' Resolve the extension folder before starting the browser.
  Dim extensionRoot As String
  extensionRoot = Environ("LOCALAPPDATA") & _
      "\Google\Chrome\User Data\Default\Extensions\" & EXTENSION_ID

  Dim extensionPath As String
  extensionPath = FindLatestExtensionVersionFolder(extensionRoot)
  If Len(extensionPath) = 0 Then
    MESSAGEbox 0, "No version folder with manifest.json was found under:" & vbCrLf & _
               extensionRoot & vbCrLf & vbCrLf & _
               "Install Google Translate in Chrome (Default profile) first.", _
               "Extension Not Found", MB_OK Or MB_ForeFront
    Exit Sub
  End If

  Dim driver As WebDriver: Set driver = New WebDriver
  With driver

    .StartChrome

    Dim caps As WebCapabilities: Set caps = .CreateCapabilities

    caps.AddArguments "--start-maximized"
    caps.AddArguments "--propagate-iph-for-testing"

    caps.EnableBiDiMode

    .OpenBrowser caps

    Dim bidi As New BiDiCommandWrapper
    bidi.ConnectTo .GetWebSocketUrl
    'bidi.DebugMode = False  'Mute developer trace in the Immediate window (default: On)

    Debug.Print "Extension folder: " & extensionPath

    Dim installResponse As String
    installResponse = bidi.ExecuteWebExtensionInstall(extensionPath)

    Debug.Print installResponse

    Dim msgText As String, msgCaption As String
    msgText = "Google Translate was installed through WebDriver BiDi." & vbCrLf & _
              "The raw command response was written to the Immediate window."
    msgCaption = "Extension Installation Complete"
    MESSAGEbox 0, msgText, msgCaption, MB_OK Or MB_ForeFront

    bidi.Shutdown: Set bidi = Nothing
    .CloseBrowser: .Shutdown

  End With
End Sub

' Returns the newest version subfolder (for example 2.0.17_0) that directly
' contains manifest.json, or "" when none exists.
Private Function FindLatestExtensionVersionFolder(ByVal extensionRoot As String) As String
  Dim fso As New FileSystemObject
  If Not fso.FolderExists(extensionRoot) Then Exit Function

  Dim versionFolder As Scripting.folder
  Dim sortKey As String
  Dim bestKey As String
  For Each versionFolder In fso.GetFolder(extensionRoot).SubFolders
    If fso.FileExists(fso.BuildPath(versionFolder.Path, "manifest.json")) Then
      sortKey = ExtensionVersionSortKey(versionFolder.Name)
      If sortKey > bestKey Then
        bestKey = sortKey
        FindLatestExtensionVersionFolder = versionFolder.Path
      End If
    End If
  Next versionFolder
End Function

' "2.0.17_0" -> "0000000002.0000000000.0000000017.0000000000.0000000000"
' Numeric parts are zero-padded so a plain string comparison orders versions.
Private Function ExtensionVersionSortKey(ByVal folderName As String) As String
  Const PART_COUNT As Long = 5
  Dim parts() As String
  parts = Split(Replace(folderName, "_", "."), ".")

  Dim i As Long
  Dim part As String
  For i = 0 To PART_COUNT - 1
    part = "0"
    If i <= UBound(parts) Then
      If parts(i) Like "#*" And Not parts(i) Like "*[!0-9]*" Then part = parts(i)
    End If
    If i > 0 Then ExtensionVersionSortKey = ExtensionVersionSortKey & "."
    ExtensionVersionSortKey = ExtensionVersionSortKey & Right$(String$(10, "0") & part, 10)
  Next i
End Function
