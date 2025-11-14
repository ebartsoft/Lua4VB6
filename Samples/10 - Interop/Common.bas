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
    Dim r As Long
    mState = luaL_newstate()
    luaL_openlibs mState
    '------------------------------------------------------------ <= Rerouting lua print to vb debug
    lua_pushvbclosure mState, AddressOf LuaPrint, 0
    lua_setglobal mState, "print"
    '------------------------------------------------------------ <= VB class constructor
    lua_pushvbclosure mState, AddressOf createVBObject, 0
    lua_setglobal mState, "createVBObject"
    '------------------------------------------------------------ <= VB class method wrapper
    lua_pushvbclosure mState, AddressOf callVBFunction, 0
    lua_setglobal mState, "callVBFunction"
    '------------------------------------------------------------
    r = luaL_loadfilex(mState, LuaScript, vbNullString)
    If r Then
        Debug.Print ">> Loading Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
    Else
        r = lua_pcallk(mState, 0, 1, 0, 0, 0)
        If r Then
            Debug.Print ">> Running Error = " & Ptr2Str(lua_tolstring(mState, -1, 0))
        Else
            Debug.Print ">> Return Value = " & Ptr2Str(lua_tolstring(mState, -1, 0))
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
' createVBObject
'================================================
Public Function createVBObject(ByVal pState As Long) As Long
    Dim vClass  As String
    Dim vObject As Class1
    vClass = Ptr2Str(lua_tolstring(pState, -1, 0))
    Select Case vClass
    Case "Class1"
        Set vObject = New Class1
        lua_pushnumber pState, ObjPtr(vObject)
        CopyMemory vObject, 0&, 4 '<= Must unref object to avoid IUnknown.Release()
    End Select
    createVBObject = 1
End Function

'================================================
' callVBFunction
'================================================
Public Function callVBFunction(ByVal pState As Long) As Long
    Dim vClass  As Class1
    Dim vObjPtr As Long
    If lua_type(pState, 1) = LUA_TTABLE Then
        If lua_getfield(pState, 1, "object") = LUA_TNUMBER Then
            vObjPtr = lua_tonumberx(pState, -1, 0)
            If vObjPtr Then
                CopyMemory vClass, vObjPtr, 4   '<= Cast pointer to Object
                lua_settop pState, 2            '<= Set lua stack pointer to method parameters / you can point to object instead
                vClass.Hello pState
                CopyMemory vClass, 0&, 4        '<= Cast pointer to Nothing
            End If
        End If
    End If
    callVBFunction = 1
End Function

'================================================
' LuaPrint
'================================================
Public Function LuaPrint(ByVal pState As Long) As Long
    Debug.Print Ptr2Str(lua_tolstring(pState, -1, 0))
    LuaPrint = 1
End Function
