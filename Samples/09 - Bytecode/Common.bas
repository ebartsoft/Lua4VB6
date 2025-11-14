Attribute VB_Name = "Common"
Option Explicit

'================================================
' LUA_DATA
'================================================
Private Type LUA_DATA
    Count  As Long
    Data() As Byte
End Type

'================================================
' WIN API
'================================================
Private Declare Function lstrlen Lib "kernel32" Alias "lstrlenA" (ByVal lpString As Long) As Long
Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, Source As Any, ByVal Length As Long)

'================================================
' Vars
'================================================
Private mState As Long

'================================================
' LuaScript
'================================================
Public Property Get LuaScript() As String
    LuaScript = "Sample.lua"
End Property

'================================================
' Main
'================================================
Public Sub Main()
    Dim s   As LUA_DATA
    Dim f   As String
    Dim r   As Long
    Dim a() As Byte
    mState = luaL_newstate()
    r = luaL_loadfilex(mState, LuaScript, vbNullString)
    If r Then
        Debug.Print ">> Loading Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
    Else
        '--------------------------------------------------------------------
        Stdcall2cdecl AddressOf LuaWriter, 4, a '<== Convert STDCALL to CDECL
        '--------------------------------------------------------------------
        r = lua_dump(mState, VarPtr(a(0)), s, False)
        If r = 0 Then
            '--------------------------------- <== Writing Lua ByteCode
            f = App.Path & "\output.luac"
            Open f For Output As #1: Close #1
            Open f For Binary As #1
            Put #1, , s.Data
            Close #1
            '---------------------------------------------------------------------
            ' You can check the output file here => https://luadec.metaworm.site/
            '---------------------------------------------------------------------
            Debug.Print ">> " & s.Count & " bytes written in 'output.luac' !"
        Else
            Debug.Print ">> Running Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
        End If
    End If
    lua_close mState
End Sub

'================================================
' Ptr2Str
'================================================
Public Function Ptr2Str(ByVal pPointer As Long) As String
    Dim n As Long
    n = lstrlen(ByVal pPointer)
    If n <= 0 Then Exit Function
    Ptr2Str = String(n, 0)
    CopyMemory ByVal Ptr2Str, ByVal pPointer, n
End Function

'================================================
' LuaWriter
'================================================
Public Function LuaWriter(ByVal pState As Long, ByVal p As Long, ByVal size As Long, ByRef u As LUA_DATA) As Long
    ReDim Preserve u.Data(u.Count + size - 1)
    CopyMemory u.Data(u.Count), ByVal p, size
    u.Count = u.Count + size
End Function

'================================================
' Stdcall2cdecl
'================================================
Private Sub Stdcall2cdecl(ByVal pAddressOf As Long, ByVal pParams As Long, ByRef pThunk() As Byte)
    Dim Ofs As Long
    Dim i   As Long
    ReDim pThunk(63)
    Ofs = VarPtr(pThunk(0))
    PokeB Ofs, &H89, &HE0                    ' mov eax, esp
    For i = pParams To 1 Step -1
        PokeB Ofs, &HFF, &H70, i * 4         ' push [eax+XX]
    Next
    PokeB Ofs, &HE8                          ' call Function
    PokeW Ofs, pAddressOf - Ofs - 4
    PokeB Ofs, &HC2, &H0                     ' retn 0
End Sub

'================================================
' PokeW
'================================================
Private Sub PokeW(ByRef o As Long, ByVal v As Long)
    CopyMemory ByVal o, v, 4
    o = o + 4
End Sub

'================================================
' PokeB
'================================================
Private Sub PokeB(ByRef o As Long, ParamArray v() As Variant)
    Dim i As Long
    For i = 0 To UBound(v)
        CopyMemory ByVal o, CByte(v(i)), 1
        o = o + 1
    Next
End Sub
