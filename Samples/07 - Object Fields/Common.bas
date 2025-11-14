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
    LuaScript = "Sample.lua"
End Property

'================================================
' Main
'================================================
Public Sub Main()
    Dim r  As Long
    Dim id As Long
    mState = luaL_newstate()
    luaL_openlibs mState
    r = luaL_loadfilex(mState, LuaScript, vbNullString)
    If r Then
        Debug.Print ">> Loading Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
    Else
        r = lua_pcallk(mState, 0, 1, 0, 0, 0)
        If r Then
            Debug.Print ">> Running Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
        Else
            id = lua_getglobal(mState, "GlobalObject") '<= The global lua object's name
            If id = LUA_TTABLE Then
                
                lua_getfield mState, -1, "Field1" '<= Field 1 name
                If lua_type(mState, -1) = LUA_TNIL Then
                    Debug.Print ">> Field1 = " & Ptr2Str(lua_typename(mState, LUA_TNIL)) '<= Field 1 value
                End If
                
                lua_settop mState, 2
                lua_getfield mState, -1, "Field2"
                If lua_type(mState, -1) = LUA_TBOOLEAN Then
                    Debug.Print ">> Field2 = " & lua_toboolean(mState, -1)
                End If
                
                lua_settop mState, 2
                lua_getfield mState, -1, "Field3"
                If lua_type(mState, -1) = LUA_TNUMBER Then
                    Debug.Print ">> Field3 = " & lua_tonumberx(mState, -1, 0)
                End If
                
                lua_settop mState, 2
                lua_getfield mState, -1, "Field4"
                If lua_type(mState, -1) = LUA_TSTRING Then
                    Debug.Print ">> Field4 = " & Ptr2Str(lua_tolstring(mState, -1, 0))
                End If
                
                lua_settop mState, 2
                lua_getfield mState, -1, "Field5"
                If lua_type(mState, -1) = LUA_TFUNCTION Then
                    Debug.Print ">> Field5 = 0x" & Hex(lua_topointer(mState, -1))
                End If
                
                lua_settop mState, 2
                lua_getfield mState, -1, "Field6"
                If lua_type(mState, -1) = LUA_TTABLE Then
                    Debug.Print ">> Field6 = 0x" & Hex(lua_topointer(mState, -1))
                End If
                
                lua_settop mState, 1 '<= Back to object stack pointer
                Debug.Print ">> Return Value = " & Ptr2Str(lua_tolstring(mState, -1, 0)) '<= script return value
                
            Else
                Debug.Print ">> GlobalObject is not a table or undefined"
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
