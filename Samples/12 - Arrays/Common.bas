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
            id = lua_getglobal(mState, "o") '<= The global lua object's name
            If id = LUA_TTABLE Then
            
                Debug.Print ">>> Enum Table Fields (may trigger a metamethod for the 'Index' event)"
                ListFields mState
                
                Debug.Print ">>> Enum Table Fields Raw"
                ListFieldsRaw mState
                
                Debug.Print ">>> Changing some table data"
                ModifyTable mState
                
                Debug.Print ">>> Enum Table Key/Value Pairs"
                ListFieldsEnum mState

                lua_settop mState, 1 '<= Back to object stack pointer
                Debug.Print ">> Return Value = " & Ptr2Str(lua_tolstring(mState, -1, 0)) '<= script return value
                
            Else
                Debug.Print ">> o is not a table or undefined"
            End If
        End If
    End If
    lua_close mState
End Sub

'================================================
' ModifyTable
'================================================
Public Sub ModifyTable(ByVal pState As Long)
    Dim id As Long
    id = lua_gettop(pState) '<= Must be a table
    If lua_type(mState, id) = LUA_TTABLE Then
        lua_pushstring mState, ">> New Value From VB <<"
        lua_rawseti mState, id, 15 / 10000 '<== Convert currency to interger (32bits only...)
    End If
End Sub

'================================================
' ListFields
'================================================
Public Sub ListFields(ByVal pState As Long)
    Dim id As Long
    Dim n  As Long
    Dim i  As Long
    id = lua_gettop(pState) '<= Must be a table
    If lua_type(mState, id) = LUA_TTABLE Then
        n = lua_rawlen(mState, id) '<== Get the table size like lua #table
        For i = 1 To n
            lua_pushnumber mState, i
            lua_gettable mState, id
            Debug.Print "[" & i & "] = " & Ptr2Str(lua_tolstring(mState, id + 1, 0))
            lua_pop mState, 1
        Next
    End If
End Sub

'================================================
' ListFieldsRaw
'================================================
Public Sub ListFieldsRaw(ByVal pState As Long)
    Dim id As Long
    Dim n  As Long
    Dim i  As Long
    id = lua_gettop(pState) '<= Must be a table
    If lua_type(mState, id) = LUA_TTABLE Then
        n = lua_rawlen(mState, id) '<== Get the table size like lua #table
        For i = 1 To n
            lua_rawgeti mState, id, i / 10000 '<== Convert currency to interger (32bits only...)
            Debug.Print "[" & i & "] = " & Ptr2Str(lua_tolstring(mState, id + 1, 0))
            lua_pop mState, 1
        Next
    End If
End Sub

'================================================
' ListFieldsEnum
'================================================
Public Sub ListFieldsEnum(ByVal pState As Long)
    Dim k  As String
    Dim v  As String
    Dim id As Long
    id = lua_gettop(pState) '<= Must be a table
    If lua_type(mState, id) = LUA_TTABLE Then
        '/* table is in the stack at index 't' */
        lua_pushnil pState '/* first key */
        While (lua_next(pState, id) <> 0)
            '/* uses 'key' (at index -2) and 'value' (at index -1) */
        
            If lua_type(pState, -2) = LUA_TSTRING Then
                k = """" & Ptr2Str(lua_tolstring(mState, -2, 0)) & """"
            ElseIf lua_type(pState, -2) = LUA_TNUMBER Then
                k = lua_tonumberx(pState, -2, 0)
            Else
                k = Ptr2Str(lua_typename(pState, lua_type(pState, -2)))
            End If
        
            If lua_type(pState, -1) = LUA_TSTRING Then
                v = """" & Ptr2Str(lua_tolstring(mState, -1, 0)) & """"
            ElseIf lua_type(pState, -1) = LUA_TNUMBER Then
                v = lua_tonumberx(pState, -1, 0)
            Else
                v = Ptr2Str(lua_typename(pState, lua_type(pState, -1)))
            End If
        
            Debug.Print "[" & k & "] = " & v
        
            '/* removes 'value'; keeps 'key' for next iteration */
            lua_pop pState, 1
            '----------------
            DoEvents '<= Prevent hanging when fail
            '----------------
        Wend
    End If
End Sub

'================================================
' lua_pop
'================================================
Public Function lua_pop(ByVal l As Long, ByVal n As Long) As Long
    lua_pop = lua_settop(l, -(n) - 1)
End Function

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
