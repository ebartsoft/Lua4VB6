VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "Lua Demo"
   ClientHeight    =   5670
   ClientLeft      =   45
   ClientTop       =   630
   ClientWidth     =   7665
   BeginProperty Font 
      Name            =   "Verdana"
      Size            =   7.5
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmMain.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   ScaleHeight     =   378
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   511
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtOutput 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00666666&
      Height          =   1455
      Left            =   240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   2040
      Width           =   4095
   End
   Begin VB.TextBox txtLua 
      Appearance      =   0  'Flat
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1455
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      TabStop         =   0   'False
      Text            =   "frmMain.frx":1CFA
      Top             =   240
      Width           =   4095
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuNew 
         Caption         =   "New"
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuOpen 
         Caption         =   "Open..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuSave 
         Caption         =   "Save"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuSaveAs 
         Caption         =   "Save As..."
      End
      Begin VB.Menu mnuSep1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "Exit"
      End
   End
   Begin VB.Menu mnuDebug 
      Caption         =   "Debug"
      Begin VB.Menu mnuRun 
         Caption         =   "Run"
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuByteCode 
         Caption         =   "Export ByteCode..."
         Shortcut        =   ^{F5}
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "Help"
      Begin VB.Menu mnuLuaManual 
         Caption         =   "Lua Manual"
      End
      Begin VB.Menu mnuAbout 
         Caption         =   "About"
      End
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents LuaObject As Lua
Attribute LuaObject.VB_VarHelpID = -1
Private mFileName            As String

'================================================
' Form_Load
'================================================
Private Sub Form_Load()
    Dim w As Long
    Dim h As Long
    'Optional stuff
    h = 512 * (4 / 5)
    w = h * GOLDEN_RATIO
    SetWindowDarkTheme Me.hWnd, True, False
    ResizeWindow Me, w, h
End Sub

'================================================
' Form_Resize
'================================================
Private Sub Form_Resize()
    On Error Resume Next
    txtLua.Move 0, 0, ScaleWidth, ScaleHeight * (2 / 3)
    txtOutput.Move 0, txtLua.Height, ScaleWidth, ScaleHeight - txtLua.Height
End Sub

'================================================
' LuaObject_OnHostFunction
'================================================
Private Sub LuaObject_OnHostFunction(ByVal pFunction As String, pRetVal As Long)
    If StrComp("print", pFunction, vbBinaryCompare) = 0 Then
        LogMessage LuaObject.ToString(1)
        pRetVal = 1
    End If
End Sub

'================================================
' LuaObject_OnError
'================================================
Private Sub LuaObject_OnError(ByVal pDescription As String)
    LogMessage pDescription
End Sub

'================================================
' LogMessage
'================================================
Private Sub LogMessage(ByRef v As String)
    txtOutput.Text = txtOutput.Text & v
    txtOutput.SelStart = &HFFFF&
    txtOutput.SelText = vbCrLf
End Sub

'================================================
' txtLua_KeyDown
'================================================
Private Sub txtLua_KeyDown(KeyCode As Integer, Shift As Integer)
    If (KeyCode = vbKeyA) And (Shift = vbCtrlMask) Then
        txtLua.SelStart = 0
        txtLua.SelLength = Len(txtLua.Text)
    End If
End Sub

'================================================
' txtOutput_KeyDown
'================================================
Private Sub txtOutput_KeyDown(KeyCode As Integer, Shift As Integer)
    If (KeyCode = vbKeyA) And (Shift = vbCtrlMask) Then
        txtOutput.SelStart = 0
        txtOutput.SelLength = Len(txtOutput.Text)
    End If
End Sub

'================================================
' mnuLuaManual_Click
'================================================
Private Sub mnuLuaManual_Click()
    ShellExecute 0, "open", "https://www.lua.org/manual/5.4/", vbNullString, vbNullString, vbNormalFocus
End Sub

'================================================
' mnuAbout_Click
'================================================
Private Sub mnuAbout_Click()
    MsgBox "Lua Library for Visual Basic 6" & vbCrLf & "By EBArtSoft@", vbInformation
End Sub

'================================================
' mnuExit_Click
'================================================
Private Sub mnuExit_Click()
    Unload Me
End Sub

'================================================
' mnuNew_Click
'================================================
Private Sub mnuNew_Click()
    txtLua.Text = vbNullString
End Sub

'================================================
' mnuSave_Click
'================================================
Private Sub mnuSave_Click()
    On Error GoTo Xe
    If Len(mFileName) Then
        WriteFileString mFileName, txtLua.Text
    Else
        mnuSaveAs_Click
    End If
Xi: Exit Sub
Xe: MsgBox Err.Description, vbCritical
End Sub

'================================================
' mnuOpen_Click
'================================================
Private Sub mnuOpen_Click()
    On Error GoTo Xe
    Dim c As CommonDialog
    Set c = New_CommonDialog
    c.Flags = OFN_HIDEREADONLY Or OFN_FILEMUSTEXIST
    c.Filter = "Lua Files *.lua|*.lua|All Files|*"
    c.DefaultExt = "lua"
    c.Parent = hWnd
    If c.ShowOpen() Then
        mFileName = c.FileName
        Caption = "Lua Demo ~ " & GetFileTitleShort(mFileName)
        txtLua.Text = ReadFileString(c.FileName)
    End If
Xi: Exit Sub
Xe: MsgBox Err.Description, vbCritical
End Sub

'================================================
' mnuSaveAs_Click
'================================================
Private Sub mnuSaveAs_Click()
    On Error GoTo Xe
    Dim c As CommonDialog
    Set c = New_CommonDialog
    c.Flags = OFN_HIDEREADONLY Or OFN_OVERWRITEPROMPT
    c.Filter = "Lua Files *.lua|*.lua|All Files|*"
    c.DefaultExt = "lua"
    c.Parent = hWnd
    If c.ShowSave() Then
        mFileName = c.FileName
        Caption = "Lua Demo ~ " & GetFileTitleShort(mFileName)
        WriteFileString c.FileName, txtLua.Text
    End If
Xi: Exit Sub
Xe: MsgBox Err.Description, vbCritical
End Sub

'================================================
' mnuByteCode_Click
'================================================
Private Sub mnuByteCode_Click()
    On Error GoTo Xe
    Dim sb   As StringBuilder2
    Dim c    As CommonDialog
    Set c = New_CommonDialog
    c.Flags = OFN_HIDEREADONLY Or OFN_OVERWRITEPROMPT
    c.Filter = "Lua Compiled Files *.luac|*.luac"
    c.DefaultExt = "luac"
    c.Parent = hWnd
    If c.ShowSave() Then
        WriteFileString App.Path & "\luadump.tmp", txtLua.Text
        Set sb = New_StringBuilder2
        sb.Add "c,err=loadfile('luadump.tmp')"
        sb.Add "if c ~= nil then"
        sb.Add "  f=io.open(""" & Replace$(c.FileName, "\", "\\") & """,'wb')"
        sb.Add "  f:write(string.dump(c))"
        sb.Add "  f:close()"
        sb.Add "else"
        sb.Add "  print(err)"
        sb.Add "end"
        ExecuteLua sb.ToString
    End If
Xi: Exit Sub
Xe: MsgBox Err.Description, vbCritical
End Sub

'================================================
' mnuRun_Click
'================================================
Private Sub mnuRun_Click()
    On Error GoTo Xe
    ExecuteLua txtLua.Text
Xi: Exit Sub
Xe: MsgBox Err.Description, vbCritical
End Sub

'================================================
' ExecuteLua
'================================================
Private Sub ExecuteLua(ByRef pLuaCode As String)
    Dim vLua As Lua
    txtOutput.Text = vbNullString
    Set vLua = New Lua
    Set LuaObject = vLua
    vLua.OpenLibs
    vLua.RegisterFunction "print"
    If vLua.LoadString(pLuaCode) Then
        LuaObject_OnError "[" & Format(Now, "hh:mm:ss") & "] - Done !"
    End If
    Set vLua = Nothing
End Sub

