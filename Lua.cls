VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Lua"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'================================================
' TYPES
'================================================
Private Type REG_FUNCTION
    Name    As String
    Thunk() As Byte
End Type

'================================================
' EVENTS
'================================================
Public Event OnHostFunction(ByVal pFunction As String, ByRef pRetVal As Long)
Public Event OnError(ByVal pDescription As String)

'================================================
' VARS
'================================================
Private mFunc()     As REG_FUNCTION
Private mRaiseError As Boolean
Private mLastError  As String
Private mState      As Long
Private mFuncNum    As Long

'==================================================
' LuaCallback /!\ DON'T MOVE THIS FUNCTION /!\
'==================================================
Public Sub LuaCallback(ByVal pState As Long, ByVal pIndex As Long, ByRef pRetVal As Long)
Attribute LuaCallback.VB_MemberFlags = "40"
    RaiseEvent OnHostFunction(mFunc(pIndex).Name, pRetVal)
End Sub

'================================================
' Class_Initialize
'================================================
Private Sub Class_Initialize()
    mState = luaL_newstate()
End Sub

'================================================
' Class_Terminate
'================================================
Private Sub Class_Terminate()
    lua_close mState
End Sub

'================================================
' RaiseError
'================================================
Public Property Get RaiseError() As Boolean
    RaiseError = mRaiseError
End Property

'================================================
' RaiseError
'================================================
Public Property Let RaiseError(ByVal v As Boolean)
    mRaiseError = v
End Property

'================================================
' State
'================================================
Public Property Get State() As Long
    State = mState
End Property

'================================================
' LastError
'================================================
Public Property Get LastError() As String
    LastError = mLastError
End Property

'================================================
' GetVersion
'================================================
Public Function GetVersion() As Double
    GetVersion = lua_version(mState)
End Function

'================================================
' LoadString
'================================================
Public Function LoadString(ByRef pLuaCode As String, Optional ByVal pExecute As Boolean = True) As Boolean
    If Len(pLuaCode) <= 0 Then Exit Function
    LoadString = Check(luaL_loadstring(mState, pLuaCode))
    If LoadString And pExecute Then LoadString = PCall(0, -1, 0)
End Function

'================================================
' LoadFile
'================================================
Public Function LoadFile(ByRef pfilename As String, Optional ByVal pExecute As Boolean = True) As Boolean
    LoadFile = Check(luaL_loadfilex(mState, pfilename, ByVal 0&))
    If LoadFile And pExecute Then LoadFile = PCall(0, -1, 0)
End Function

'================================================
' OpenLibs
'================================================
Public Sub OpenLibs()
    luaL_openlibs mState
End Sub

'================================================
' Check
'================================================
Public Function Check(ByVal pStatusCode As Long) As Boolean
Attribute Check.VB_MemberFlags = "40"
    If pStatusCode Then
        mLastError = ToString(-1)
        If mRaiseError Then
            Err.Raise vbObjectError, , mLastError
        Else
            RaiseEvent OnError(mLastError)
        End If
    Else
        Check = True
    End If
End Function

'================================================
' PCall
'================================================
Public Function PCall(ByVal nargs As Long, ByVal nresults As Long, ByVal errfunc As Long) As Boolean
    PCall = Check(lua_pcallk(mState, nargs, nresults, errfunc, 0, 0))
End Function

'================================================
' GetGlobal
'================================================
Public Function GetGlobal(ByRef pname As String) As Long
    GetGlobal = lua_getglobal(mState, pname)
End Function

'================================================
' GetType
'================================================
Public Function GetType(ByVal pidx As Long) As LuaTypeEnum
    GetType = lua_type(mState, pidx)
End Function

'================================================
' IsNil
'================================================
Public Function IsNil(ByVal pidx As Long) As Long
    IsNil = GetType(pidx) = LUA_TNIL
End Function

'================================================
' IsTable
'================================================
Public Function IsTable(ByVal pidx As Long) As Long
    IsTable = GetType(pidx) = LUA_TTABLE
End Function

'================================================
' IsFunction
'================================================
Public Function IsFunction(ByVal pidx As Long) As Long
    IsFunction = GetType(pidx) = LUA_TFUNCTION
End Function

'================================================
' IsBoolean
'================================================
Public Function IsBoolean(ByVal pidx As Long) As Long
    IsBoolean = GetType(pidx) = LUA_TBOOLEAN
End Function

'================================================
' IsNumber
'================================================
Public Function IsNumber(ByVal pidx As Long) As Long
    IsNumber = lua_isnumber(mState, pidx)
    'IsNumber = GetType(pIdx) = LUA_TNUMBER
End Function

'================================================
' IsString
'================================================
Public Function IsString(ByVal pidx As Long) As Long
    IsString = lua_isstring(mState, pidx)
    'IsString = GetType(pIdx) = LUA_TSTRING
End Function

'================================================
' IsInteger
'================================================
Public Function IsInteger(ByVal pidx As Long) As Long
    'IsInteger = lua_isinteger(mState, pIdx)
End Function

'================================================
' ToNumber
'================================================
Public Function ToNumber(ByVal pidx As Long) As Double
    ToNumber = lua_tonumberx(mState, pidx, 0)
End Function

'================================================
' ToString
'================================================
Public Function ToString(ByVal pidx As Long) As String
    ToString = Ptr2Str(lua_tolstring(mState, pidx, 0))
End Function

'================================================
' ToInteger
'================================================
Public Function ToInteger(ByVal pidx As Long) As Currency
    ToInteger = lua_tointegerx(mState, pidx, 0)
End Function

'================================================
' NewTable
'================================================
Public Function NewTable() As Long
    NewTable = lua_createtable(mState, 0, 0)
End Function

'================================================
' PushNil
'================================================
Public Sub PushNil()
    Call lua_pushnil(mState)
End Sub

'================================================
' PushNumber
'================================================
Public Sub PushNumber(ByVal v As Double)
    Call lua_pushnumber(mState, v)
End Sub

'================================================
' PushInteger
'================================================
Public Sub PushInteger(ByVal v As Long)
    Call lua_pushinteger(mState, v)
End Sub

'================================================
' PushBoolean
'================================================
Public Sub PushBoolean(ByVal v As Boolean)
    Call lua_pushboolean(mState, v)
End Sub

'================================================
' PushString
'================================================
Public Sub PushString(ByRef v As String)
    Call lua_pushstring(mState, v)
End Sub

'================================================
' PushValue
'================================================
Public Sub PushValue(ByVal pidx As Long)
    Call lua_pushvalue(mState, pidx)
End Sub

'/!//!//!//!//!//!//!//!//!//!//!//!//!//!//!//!/
'                   UTILS
'/!//!//!//!//!//!//!//!//!//!//!//!//!//!//!//!/

'================================================
' Ptr2Str
'================================================
Public Function Ptr2Str(ByVal pPointer As Long) As String
    Dim n As Long
    n = lstrlen(ByVal pPointer)
    If n <= 0 Then Exit Function
    Ptr2Str = String(n, 0)
    CopyStrAny Ptr2Str, ByVal pPointer, n
End Function

'================================================
' AdrsOfMethod
'================================================
Private Function AdrsOfMethod(ByVal pIndex As Long) As Long
    MemoryCopy AdrsOfMethod, ByVal (ObjPtr(Me)), 4
    MemoryCopy AdrsOfMethod, ByVal (AdrsOfMethod + (7 + pIndex) * 4), 4
End Function

'================================================
' RegisterFunction
'================================================
Public Function RegisterFunction(ByVal pFunction As String) As Boolean
    Dim vFuncId  As Long
    Dim vFuncPtr As Long
    vFuncId = AddHostFunction(pFunction)
    vFuncPtr = VarPtr(mFunc(vFuncId).Thunk(0))
    lua_pushvbclosure mState, vFuncPtr, 0
    lua_setglobal mState, pFunction
End Function

'================================================
' AddHostFunction
'================================================
Private Function AddHostFunction(ByRef pFunction As String) As Long
    Dim Ofs As Long
    
    AddHostFunction = mFuncNum
    ReDim Preserve mFunc(mFuncNum)
    With mFunc(mFuncNum)
    
        ReDim .Thunk(63)
        .Name = pFunction
        Ofs = VarPtr(.Thunk(0))
        
        PokeW Ofs, &H424448B                    '8B 44 24 04          mov         eax,dword ptr [esp+4]
        
        PokeB Ofs, &H68                         '68 XX XX XX XX       push        offset RetVal     // RETVAL
        PokeW Ofs, VarPtr(.Thunk(59))
        
        PokeB Ofs, &H68                         '68 XX XX XX XX       push        FuncNum           // FUNC INDEX
        PokeW Ofs, mFuncNum
        
        PokeB Ofs, &H50                         '50                   push        eax               // STATE
        
        PokeB Ofs, &H68                         '68 44 33 22 11       push        ObjPtr(Me)
        PokeW Ofs, ObjPtr(Me)
        
        PokeB Ofs, &HE8                         'E8 1E 04 00 00       call        Me.LuaPrint
        PokeW Ofs, AdrsOfMethod(0) - Ofs - 4
        
        PokeB Ofs, &HA1                         'A1 XX XX XX XX       mov         eax,[RetVal]
        PokeW Ofs, VarPtr(.Thunk(59))
        
        PokeW Ofs, &H4C2                        'C2 10 00             ret         4h
    
        mFuncNum = mFuncNum + 1
    End With

End Function

'================================================
' PokeB
'================================================
Private Sub PokeB(ByRef o As Long, ByVal v As Long)
    MemoryCopy ByVal o, v, 1
    o = o + 1
End Sub

'================================================
' PokeW
'================================================
Private Sub PokeW(ByRef o As Long, ByVal v As Long)
    MemoryCopy ByVal o, v, 4
    o = o + 4
End Sub
