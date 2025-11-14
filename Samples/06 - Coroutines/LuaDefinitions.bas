Attribute VB_Name = "LuaDefinitions"
'</></></></></></></></></></></></></></></></>
'
'   /!\ AUTO GENERATED CLASS DO NOT MODIFY /!\
'
'</></></></></></></></></></></></></></></></>
'
' O    O    O
'  \__/ \__/
'  /=||=||=\   oouuuunnnnnnnnmmmmmmmmmmmmmm\
' // ||_||               Lua for VB6        \
' \\ /\ #\     oouuuunnnnnnnnmmmmmmmmmmmmmmmm\
' /=(  \  )==>       Coded by EBArtSoft@      \
'//  \O_\/         Copyright © 2006 - 2025     \
'\\  || ||        https://www.ebartsoft.com     \
' \==||=||==/  oouuuunnnnnnnnmmmmmmmmmmmmmmmmmmmm\
' ===========
'==== E.B ====
'
' ALL RIGHTS RESERVED ::..
' Permission  to  use,  copy,  modify,  and  distribute this software for
' any  purpose and  without  fee  is  hereby  granted,  provided that the
' above copyright notice appear in all copies and that both the copyright
' notice  and  this permission notice appear in supporting documentation.
'
' THE  MATERIAL  EMBODIED  ON  THIS  SOFTWARE IS PROVIDED TO YOU "AS-IS"
' AND  WITHOUT  WARRANTY  OF  ANY  KIND,  EXPRESS, IMPLIED OR OTHERWISE,
' INCLUDING  WITHOUT  LIMITATION,  ANY  WARRANTY  OF  MERCHANTABILITY OR
' FITNESS  FOR  A  PARTICULAR  PURPOSE.  IN  NO EVENT SHALL WE BE LIABLE
' TO  YOU  OR  ANYONE ELSE FOR ANY DIRECT, SPECIAL, INCIDENTAL, INDIRECT
' OR  CONSEQUENTIAL  DAMAGES  OF  ANY  KIND,  OR ANY DAMAGES WHATSOEVER,
' INCLUDING  WITHOUT  LIMITATION,  LOSS  OF PROFIT, LOSS OF USE, SAVINGS
' OR REVENUE, OR THE CLAIMS OF THIRD PARTIES, WHETHER OR NOT WE HAS BEEN
' ADVISED  OF  THE  POSSIBILITY  OF  SUCH  LOSS,  HOWEVER  CAUSED AND ON
' ANY  THEORY  OF  LIABILITY,  ARISING  OUT OF OR IN CONNECTION WITH THE
' POSSESSION, USE OR PERFORMANCE OF THIS SOFTWARE.
'
Option Explicit

Public Enum LuaTypeEnum
    LUA_TNONE = -1
    LUA_TNIL = 0
    LUA_TBOOLEAN = 1
    LUA_TLIGHTUSERDATA = 2
    LUA_TNUMBER = 3
    LUA_TSTRING = 4
    LUA_TTABLE = 5
    LUA_TFUNCTION = 6
    LUA_TUSERDATA = 7
    LUA_TTHREAD = 8
    LUA_NUMTYPES = 9
End Enum

Public Declare Function luaL_addgsub Lib "LUA.DLL" (ByVal pb As Long, ByVal ps As String, ByVal pp As String, ByVal pr As String) As Long
Public Declare Function luaL_addlstring Lib "LUA.DLL" (ByVal pb As Long, ByVal ps As String, ByRef pL As Long) As Long
Public Declare Function luaL_addstring Lib "LUA.DLL" (ByVal pb As Long, ByVal ps As String) As Long
Public Declare Function luaL_addvalue Lib "LUA.DLL" (ByVal pb As Long) As Long
Public Declare Function luaL_argerror Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByVal pextramsg As String) As Long
Public Declare Function luaL_buffinit Lib "LUA.DLL" (ByVal pL As Long, ByVal pb As Long) As Long
Public Declare Function luaL_buffinitsize Lib "LUA.DLL" (ByVal pL As Long, ByVal pb As Long, ByRef psz As Long) As Long
Public Declare Function luaL_callmeta Lib "LUA.DLL" (ByVal pL As Long, ByVal pobj As Long, ByVal pevent As String) As Long
Public Declare Function luaL_checkany Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long) As Long
Public Declare Function luaL_checkinteger Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long) As Long
Public Declare Function luaL_checklstring Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByRef plen As Long) As Long
Public Declare Function luaL_checknumber Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long) As Long
Public Declare Function luaL_checkoption Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByVal pdef As String, ByRef plst As Any) As Long
Public Declare Function luaL_checkstack Lib "LUA.DLL" (ByVal pL As Long, ByVal pspace As Long, ByVal pmsg As String) As Long
Public Declare Function luaL_checktype Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByVal pt As Long) As Long
Public Declare Function luaL_checkudata Lib "LUA.DLL" (ByVal pL As Long, ByVal pud As Long, ByVal ptname As String) As Long
Public Declare Function luaL_checkversion_ Lib "LUA.DLL" (ByVal pL As Long, ByVal pver As Double, ByRef psz As Long) As Long
Public Declare Function luaL_error Lib "LUA.DLL" (ByVal pL As Long, ByVal pfmt As String, ByVal pNone As Long) As Long
Public Declare Function luaL_execresult Lib "LUA.DLL" (ByVal pL As Long, ByVal pstat As Long) As Long
Public Declare Function luaL_fileresult Lib "LUA.DLL" (ByVal pL As Long, ByVal pstat As Long, ByVal pfname As String) As Long
Public Declare Function luaL_getmetafield Lib "LUA.DLL" (ByVal pL As Long, ByVal pobj As Long, ByVal pevent As String) As Long
Public Declare Function luaL_getsubtable Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pfname As String) As Long
Public Declare Function luaL_gsub Lib "LUA.DLL" (ByVal pL As Long, ByVal ps As String, ByVal pp As String, ByVal pr As String) As Long
Public Declare Function luaL_len Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function luaL_loadbufferx Lib "LUA.DLL" (ByVal pL As Long, ByVal pbuff As String, ByRef psize As Long, ByVal pname As String, ByVal pmode As String) As Long
Public Declare Function luaL_loadfilex Lib "LUA.DLL" (ByVal pL As Long, ByVal pfilename As String, ByVal pmode As String) As Long
Public Declare Function luaL_loadstring Lib "LUA.DLL" (ByVal pL As Long, ByVal ps As String) As Long
Public Declare Function luaL_newmetatable Lib "LUA.DLL" (ByVal pL As Long, ByVal ptname As String) As Long
Public Declare Function luaL_newstate Lib "LUA.DLL" () As Long
Public Declare Function luaL_openlibs Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function luaL_optinteger Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByVal pdef As Currency) As Long
Public Declare Function luaL_optlstring Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByVal pdef As String, ByRef plen As Long) As Long
Public Declare Function luaL_optnumber Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByVal pdef As Double) As Long
Public Declare Function luaL_prepbuffsize Lib "LUA.DLL" (ByVal pb As Long, ByRef psz As Long) As Long
Public Declare Function luaL_pushresult Lib "LUA.DLL" (ByVal pb As Long) As Long
Public Declare Function luaL_pushresultsize Lib "LUA.DLL" (ByVal pb As Long, ByRef psz As Long) As Long
Public Declare Function luaL_ref Lib "LUA.DLL" (ByVal pL As Long, ByVal pt As Long) As Long
Public Declare Function luaL_requiref Lib "LUA.DLL" (ByVal pL As Long, ByVal pmodname As String, ByVal popenf As Long, ByVal pglb As Long) As Long
Public Declare Function luaL_setfuncs Lib "LUA.DLL" (ByVal pL As Long, ByRef pLf As Any, ByVal pnup As Long) As Long
Public Declare Function luaL_setmetatable Lib "LUA.DLL" (ByVal pL As Long, ByVal ptname As String) As Long
Public Declare Function luaL_testudata Lib "LUA.DLL" (ByVal pL As Long, ByVal pud As Long, ByVal ptname As String) As Long
Public Declare Function luaL_tolstring Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByRef plen As Long) As Long
Public Declare Function luaL_traceback Lib "LUA.DLL" (ByVal pL As Long, ByVal pL1 As Long, ByVal pmsg As String, ByVal plevel As Long) As Long
Public Declare Function luaL_typeerror Lib "LUA.DLL" (ByVal pL As Long, ByVal parg As Long, ByVal ptname As String) As Long
Public Declare Function luaL_unref Lib "LUA.DLL" (ByVal pL As Long, ByVal pt As Long, ByVal pref As Long) As Long
Public Declare Function luaL_where Lib "LUA.DLL" (ByVal pL As Long, ByVal plevel As Long) As Long
Public Declare Function lua_absindex Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_arith Lib "LUA.DLL" (ByVal pL As Long, ByVal pop As Long) As Long
Public Declare Function lua_atpanic Lib "LUA.DLL" (ByVal pL As Long, ByVal ppanicf As Long) As Long
Public Declare Function lua_callk Lib "LUA.DLL" (ByVal pL As Long, ByVal pnargs As Long, ByVal pnresults As Long, ByVal pctx As Long, ByVal pk As Long) As Long
Public Declare Function lua_checkstack Lib "LUA.DLL" (ByVal pL As Long, ByVal pn As Long) As Long
Public Declare Function lua_close Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_closeslot Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_closethread Lib "LUA.DLL" (ByVal pL As Long, ByVal pfrom As Long) As Long
Public Declare Function lua_compare Lib "LUA.DLL" (ByVal pL As Long, ByVal pindex1 As Long, ByVal pindex2 As Long, ByVal pop As Long) As Long
Public Declare Function lua_concat Lib "LUA.DLL" (ByVal pL As Long, ByVal pn As Long) As Long
Public Declare Function lua_copy Lib "LUA.DLL" (ByVal pL As Long, ByVal pfromidx As Long, ByVal ptoidx As Long) As Long
Public Declare Function lua_createtable Lib "LUA.DLL" (ByVal pL As Long, ByVal pnarray As Long, ByVal pnrec As Long) As Long
Public Declare Function lua_dump Lib "LUA.DLL" (ByVal pL As Long, ByVal pwriter As Long, ByRef pdata As Any, ByVal pstrip As Long) As Long
Public Declare Function lua_error Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_gc Lib "LUA.DLL" (ByVal pL As Long, ByVal pwhat As Long, ByVal pNone As Long) As Long
Public Declare Function lua_getallocf Lib "LUA.DLL" (ByVal pL As Long, ByRef pud As Any) As Long
Public Declare Function lua_getfield Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pk As String) As Long
Public Declare Function lua_getglobal Lib "LUA.DLL" (ByVal pL As Long, ByVal pname As String) As Long
Public Declare Function lua_gethook Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_gethookcount Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_gethookmask Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_geti Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pn As Currency) As Long
Public Declare Function lua_getinfo Lib "LUA.DLL" (ByVal pL As Long, ByVal pwhat As String, ByRef par As Any) As Long
Public Declare Function lua_getiuservalue Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pn As Long) As Long
Public Declare Function lua_getlocal Lib "LUA.DLL" (ByVal pL As Long, ByRef par As Any, ByVal pn As Long) As Long
Public Declare Function lua_getmetatable Lib "LUA.DLL" (ByVal pL As Long, ByVal pobjindex As Long) As Long
Public Declare Function lua_getstack Lib "LUA.DLL" (ByVal pL As Long, ByVal plevel As Long, ByRef par As Any) As Long
Public Declare Function lua_gettable Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_gettop Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_getupvalue Lib "LUA.DLL" (ByVal pL As Long, ByVal pfuncindex As Long, ByVal pn As Long) As Long
Public Declare Function lua_iscfunction Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_isinteger Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_isnumber Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_isstring Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_isuserdata Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_isyieldable Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_len Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_load Lib "LUA.DLL" (ByVal pL As Long, ByVal preader As Long, ByRef pdata As Any, ByVal pchunkname As String, ByVal pmode As String) As Long
Public Declare Function lua_newstate Lib "LUA.DLL" (ByVal pf As Long, ByRef pud As Any) As Long
Public Declare Function lua_newthread Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_newuserdatauv Lib "LUA.DLL" (ByVal pL As Long, ByRef psize As Long, ByVal pnuvalue As Long) As Long
Public Declare Function lua_next Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_pcallk Lib "LUA.DLL" (ByVal pL As Long, ByVal pnargs As Long, ByVal pnresults As Long, ByVal perrfunc As Long, ByVal pctx As Long, ByVal pk As Long) As Long
Public Declare Function lua_pushboolean Lib "LUA.DLL" (ByVal pL As Long, ByVal pb As Long) As Long
Public Declare Function lua_pushcclosure Lib "LUA.DLL" (ByVal pL As Long, ByVal pfn As Long, ByVal pn As Long) As Long
Public Declare Function lua_pushfstring Lib "LUA.DLL" (ByVal pL As Long, ByVal pfmt As String, ByVal pNone As Long) As Long
Public Declare Function lua_pushinteger Lib "LUA.DLL" (ByVal pL As Long, ByVal pn As Currency) As Long
Public Declare Function lua_pushlightuserdata Lib "LUA.DLL" (ByVal pL As Long, ByRef pp As Any) As Long
Public Declare Function lua_pushlstring Lib "LUA.DLL" (ByVal pL As Long, ByVal ps As String, ByRef plen As Long) As Long
Public Declare Function lua_pushnil Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_pushnumber Lib "LUA.DLL" (ByVal pL As Long, ByVal pn As Double) As Long
Public Declare Function lua_pushstring Lib "LUA.DLL" (ByVal pL As Long, ByVal ps As String) As Long
Public Declare Function lua_pushthread Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_pushvalue Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_pushvbclosure Lib "LUA.DLL" (ByVal pL As Long, ByVal pfn As Long, ByVal pn As Long) As Long
Public Declare Function lua_pushvfstring Lib "LUA.DLL" (ByVal pL As Long, ByVal pfmt As String, ByVal pargp As String) As Long
Public Declare Function lua_rawequal Lib "LUA.DLL" (ByVal pL As Long, ByVal pindex1 As Long, ByVal pindex2 As Long) As Long
Public Declare Function lua_rawget Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_rawgeti Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pn As Currency) As Long
Public Declare Function lua_rawgetp Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByRef pp As Any) As Long
Public Declare Function lua_rawlen Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_rawset Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_rawseti Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pn As Currency) As Long
Public Declare Function lua_rawsetp Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByRef pp As Any) As Long
Public Declare Function lua_resetthread Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_resume Lib "LUA.DLL" (ByVal pL As Long, ByVal pfrom As Long, ByVal pnargs As Long, ByRef pnresults As Long) As Long
Public Declare Function lua_rotate Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pn As Long) As Long
Public Declare Function lua_setallocf Lib "LUA.DLL" (ByVal pL As Long, ByVal pf As Long, ByRef pud As Any) As Long
Public Declare Function lua_setcstacklimit Lib "LUA.DLL" (ByVal pL As Long, ByVal plimit As Long) As Long
Public Declare Function lua_setfield Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pk As String) As Long
Public Declare Function lua_setglobal Lib "LUA.DLL" (ByVal pL As Long, ByVal pname As String) As Long
Public Declare Function lua_sethook Lib "LUA.DLL" (ByVal pL As Long, ByVal pfunc As Long, ByVal pmask As Long, ByVal pcount As Long) As Long
Public Declare Function lua_seti Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pn As Currency) As Long
Public Declare Function lua_setiuservalue Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByVal pn As Long) As Long
Public Declare Function lua_setlocal Lib "LUA.DLL" (ByVal pL As Long, ByRef par As Any, ByVal pn As Long) As Long
Public Declare Function lua_setmetatable Lib "LUA.DLL" (ByVal pL As Long, ByVal pobjindex As Long) As Long
Public Declare Function lua_settable Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_settop Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_setupvalue Lib "LUA.DLL" (ByVal pL As Long, ByVal pfuncindex As Long, ByVal pn As Long) As Long
Public Declare Function lua_setwarnf Lib "LUA.DLL" (ByVal pL As Long, ByVal pf As Long, ByRef pud As Any) As Long
Public Declare Function lua_status Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_stringtonumber Lib "LUA.DLL" (ByVal pL As Long, ByVal ps As String) As Long
Public Declare Function lua_toboolean Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Boolean
Public Declare Function lua_tocfunction Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_toclose Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_tointegerx Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByRef ppisnum As Long) As Currency
Public Declare Function lua_tolstring Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByRef plen As Long) As Long
Public Declare Function lua_tonumberx Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long, ByRef ppisnum As Long) As Double
Public Declare Function lua_topointer Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_tothread Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_touserdata Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_type Lib "LUA.DLL" (ByVal pL As Long, ByVal pidx As Long) As Long
Public Declare Function lua_typename Lib "LUA.DLL" (ByVal pL As Long, ByVal pt As Long) As Long
Public Declare Function lua_upvalueid Lib "LUA.DLL" (ByVal pL As Long, ByVal pfidx As Long, ByVal pn As Long) As Long
Public Declare Function lua_upvaluejoin Lib "LUA.DLL" (ByVal pL As Long, ByVal pfidx1 As Long, ByVal pn1 As Long, ByVal pfidx2 As Long, ByVal pn2 As Long) As Long
Public Declare Function lua_version Lib "LUA.DLL" (ByVal pL As Long) As Long
Public Declare Function lua_warning Lib "LUA.DLL" (ByVal pL As Long, ByVal pmsg As String, ByVal ptocont As Long) As Long
Public Declare Function lua_watermark Lib "LUA.DLL" () As Long
Public Declare Function lua_xmove Lib "LUA.DLL" (ByVal pfrom As Long, ByVal pto As Long, ByVal pn As Long) As Long
Public Declare Function lua_yieldk Lib "LUA.DLL" (ByVal pL As Long, ByVal pnresults As Long, ByVal pctx As Long, ByVal pk As Long) As Long
