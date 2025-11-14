Attribute VB_Name = "Common"
Option Explicit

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
    '--------------------------------------------
    '                LUA SCRIPT
    '     ..:: WRITE YOUR OWN CODE HERE ::..
    '--------------------------------------------
    LuaScript = LuaScript & "function HelloWorld(msgToTheWorld1, msgToTheWorld2)"
    LuaScript = LuaScript & "  return msgToTheWorld1..msgToTheWorld2;"
    LuaScript = LuaScript & "end"
    '--------------------------------------------
End Property

'================================================
' Main
'================================================
Public Sub Main()
    Dim r As Long
    mState = luaL_newstate()
    r = luaL_loadstring(mState, LuaScript)
    If r Then
        Debug.Print ">> Loading Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
    Else
        r = lua_pcallk(mState, 0, 1, 0, 0, 0)
        If r Then
            Debug.Print ">> Running Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
        Else
            r = lua_getglobal(mState, "HelloWorld") '<= Function name
            If r = 0 Then
                Debug.Print ">> Can't find function"
            Else
                lua_pushstring mState, "Hello"    '<= Function parameter 1
                lua_pushstring mState, " Friends" '<= Function parameter 2
                r = lua_pcallk(mState, 2, 1, 0, 0, 0)
                If r Then
                    Debug.Print ">> Function Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
                Else
                    Debug.Print ">> Return Value = " & Ptr2Str(lua_tolstring(mState, -1, 0))
                End If
            End If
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
