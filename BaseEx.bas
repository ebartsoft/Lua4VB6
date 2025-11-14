Attribute VB_Name = "BaseEx"
'</></></></></></></></></></></></></></></></>
'
'   /!\ AUTO GENERATED CLASS DO NOT MODIFY /!\
'
'</></></></></></></></></></></></></></></></>
'
' O    O    O
'  \__/ \__/
'  /=||=||=\   oouuuunnnnnnnnmmmmmmmmmmmmmm\
' // ||_||             BaseEx VB6 Plugin    \
' \\ /\ #\     oouuuunnnnnnnnmmmmmmmmmmmmmmmm\
' /=(  \  )==>       Coded by EBArtSoft@      \
'//  \O_\/         Copyright © 2006 - 2023     \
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
Private ø         As IdeProxy
Private ©         As Default
Private mImagePos As Long
Private mImage()  As Byte

Private Sub ±()
    Dim b           As IClassFactory
    Dim c           As CLSID
    Dim g           As CLSID
    Dim k           As CLSID
    Dim h           As Long     ' Handle
    Dim P           As Long     ' Pointer
    Dim i           As Long     ' Indexer 1
    Dim j           As Long     ' Indexer 2
    Dim n           As Long     ' Counter 1
    Dim m           As Long     ' Counter 2
    Dim vVirOfs     As Long
    Dim vVirSize    As Long
    Dim vRawOfs     As Long
    Dim vRawSize    As Long
    Dim mImageBase  As Long
    Dim mImageSize  As Long

    If (Not ø Is Nothing) Then Exit Sub
    If (Not LoadResDataEx(mImage)) Then GoTo Xe

    '-- Image Base
    mImageSize = ReadInt()
    mImageBase = VirtualAlloc(ByVal &H22000000, mImageSize, MEM_RESERVE Or MEM_COMMIT, PAGE_READWRITE)
    If (mImageBase = 0) Then
        'If (VirtualFree(ByVal &H22000000, mImageSize, MEM_DECOMMIT) = 0) Then GoTo Xe
        'If (VirtualFree(ByVal &H22000000, 0, MEM_RELEASE) = 0) Then GoTo Xe
        'mImageBase = VirtualAlloc(ByVal &H22000000, mImageSize, MEM_RESERVE Or MEM_COMMIT, PAGE_READWRITE)
        'If (mImageBase = 0) Then GoTo Xe
        'mIMageBase = &H22000000
        mImageBase = VirtualAlloc(ByVal 0&, mImageSize, MEM_RESERVE Or MEM_COMMIT, PAGE_READWRITE)
        If (mImageBase = 0) Then GoTo Xe
    End If
    
    '-- Image Data
    n = ReadInt()
    MemoryCopy ByVal mImageBase, mImage(mImagePos), n
    mImagePos = mImagePos + n
    
    '-- Sections
    n = ReadInt()
    For i = 0 To n
        vVirOfs = ReadInt()
        vVirSize = ReadInt()
        vRawOfs = ReadInt()
        vRawSize = ReadInt()
        h = VirtualAlloc(ByVal mImageBase + vVirOfs, vVirSize, MEM_COMMIT, PAGE_READWRITE)
        If (h <> (mImageBase + vVirOfs)) Then GoTo Xe
        MemoryCopy ByVal mImageBase + vVirOfs, ByVal mImageBase + vRawOfs, vRawSize
    Next
    
    '-- Relocations
    m = mImageBase - ReadInt()
    n = ReadInt()
    For i = 0 To n
        h = mImageBase + ReadInt()
        MemoryCopy P, ByVal h, 4
        MemoryCopy ByVal h, P + m, 4
    Next

    '-- Imports
    n = ReadInt()
    For i = 0 To n
    
        h = LoadLibrary(ReadLString())
        If (h = 0) Then GoTo Xe
        
        m = ReadInt()
        For j = 0 To m
            P = GetProcAddress(h, ReadLString())
            If (P = 0) Then GoTo Xe
            MemoryCopy ByVal (mImageBase + ReadInt()), P, 4
        Next
        
        m = ReadInt()
        For j = 0 To m
            P = GetProcAddressLong(h, ReadInt())
            If (P = 0) Then GoTo Xe
            MemoryCopy ByVal (mImageBase + ReadInt()), P, 4
        Next
        
    Next

    '-- Section Protect
    n = ReadInt()
    For i = 0 To n
        vVirOfs = ReadInt()
        vVirSize = ReadInt()
        m = ReadInt()
        If (VirtualProtect(ByVal mImageBase + vVirOfs, vVirSize, m, P) = 0) Then Stop
    Next
    
    '-- Dll Main
    WriteProcAddress AddressOf DLLMain__, mImageBase + ReadInt()
    If (DLLMain__(mImageBase, 1, 0) = 0) Then GoTo Xe ' DLL_PROCESS_ATTACH
    If (DLLMain__(mImageBase, 2, 0) = 0) Then GoTo Xe ' DLL_THREAD_ATTACH
    
    '-- Class Factory
    c.Data1 = 1: c.Data4(0) = 192: c.Data4(7) = 70
    k.Data1 = -341356297: k.Data4(4) = 44: k.Data4(5) = 227: k.Data4(6) = 57: k.Data4(7) = 67
    WriteProcAddress AddressOf DllGetClassObject__, mImageBase + ReadInt()
    If (DllGetClassObject__(k, c, b) <> 0) Then GoTo Xe

    '-- Default Class
    g.Data1 = 132096: g.Data4(0) = 192: g.Data4(7) = 70
    If (b.CreateInstance(Nothing, g, ©) <> 0) Then GoTo Xe
    If (StrComp(©.version, "1.0.1875") <> 0) Then GoTo Xe

    ReDim v(551) As Long
    If (App.LogMode <> vbLogAuto) Then
        v(0) = AdrsOf(AddressOf ACos)
        v(1) = AdrsOf(AddressOf ASin)
        v(2) = AdrsOf(AddressOf Adler32)
        v(3) = AdrsOf(AddressOf Align2)
        v(4) = AdrsOf(AddressOf Align32)
        v(5) = AdrsOf(AddressOf Align4)
        v(6) = AdrsOf(AddressOf Aligned_Pow2)
        v(7) = AdrsOf(AddressOf Angle3Points)
        v(8) = AdrsOf(AddressOf ArraySize)
        v(9) = AdrsOf(AddressOf Atan2)
        v(10) = AdrsOf(AddressOf BGRA)
        v(11) = AdrsOf(AddressOf BGRA2ABGR)
        v(12) = AdrsOf(AddressOf BGRA2Int)
        v(13) = AdrsOf(AddressOf BGRA2Int24)
        v(14) = AdrsOf(AddressOf BGRA_)
        v(15) = AdrsOf(AddressOf BGRA_Equal)
        v(16) = AdrsOf(AddressOf Base64Decode)
        v(17) = AdrsOf(AddressOf Base64DecodeString)
        v(18) = AdrsOf(AddressOf Base64Encode)
        v(19) = AdrsOf(AddressOf Base64EncodeString)
        v(20) = AdrsOf(AddressOf BitOff)
        v(21) = AdrsOf(AddressOf BitOn)
        v(22) = AdrsOf(AddressOf BitsPerValue)
        v(23) = AdrsOf(AddressOf BitsPerValue2)
        v(24) = AdrsOf(AddressOf BlendColor)
        v(25) = AdrsOf(AddressOf Bracket)
        v(26) = AdrsOf(AddressOf BrowseFile)
        v(27) = AdrsOf(AddressOf ByteToSByte)
        v(28) = AdrsOf(AddressOf CLSIDFromCrc32)
        v(29) = AdrsOf(AddressOf COM_AddressOf)
        v(30) = AdrsOf(AddressOf COM_Cast)
        v(31) = AdrsOf(AddressOf COM_GetObjectDispinterfaceID)
        v(32) = AdrsOf(AddressOf COM_GetObjectInterfaceID)
        v(33) = AdrsOf(AddressOf COM_GetObjectVTable)
        v(34) = AdrsOf(AddressOf COM_IsEqualIID)
        v(35) = AdrsOf(AddressOf COM_MemAlloc)
        v(36) = AdrsOf(AddressOf COM_MemFree)
        v(37) = AdrsOf(AddressOf COM_ObjPtr)
        v(38) = AdrsOf(AddressOf COM_RefCount)
        v(39) = AdrsOf(AddressOf COM_RefCount2)
        v(40) = AdrsOf(AddressOf COM_StringFromCLSID)
        v(41) = AdrsOf(AddressOf CallPtr)
        v(42) = AdrsOf(AddressOf CallPtrA)
        v(43) = AdrsOf(AddressOf CallPtrAB)
        v(44) = AdrsOf(AddressOf CallPtrABC)
        v(45) = AdrsOf(AddressOf CallPtrABCD)
        v(46) = AdrsOf(AddressOf ChangeHue)
        v(47) = AdrsOf(AddressOf ChangeHue2)
        v(48) = AdrsOf(AddressOf CircularDist)
        v(49) = AdrsOf(AddressOf Clamp)
        v(50) = AdrsOf(AddressOf ClampD)
        v(51) = AdrsOf(AddressOf ClampI)
        v(52) = AdrsOf(AddressOf ClearMemoryBGRA)
        v(53) = AdrsOf(AddressOf ClearMemoryFloat)
        v(54) = AdrsOf(AddressOf ClearMemoryInt)
        v(55) = AdrsOf(AddressOf ClipAngle180)
        v(56) = AdrsOf(AddressOf ClipAngle360)
        v(57) = AdrsOf(AddressOf Clr4)
        v(58) = AdrsOf(AddressOf Clr4Add)
        v(59) = AdrsOf(AddressOf Clr4ClampB)
        v(60) = AdrsOf(AddressOf Clr4ClampF)
        v(61) = AdrsOf(AddressOf Clr4Div)
        v(62) = AdrsOf(AddressOf Clr4Divide)
        v(63) = AdrsOf(AddressOf Clr4FromIntB)
        v(64) = AdrsOf(AddressOf Clr4FromIntF)
        v(65) = AdrsOf(AddressOf Clr4Mul)
        v(66) = AdrsOf(AddressOf Clr4Negate)
        v(67) = AdrsOf(AddressOf Clr4Scale)
        v(68) = AdrsOf(AddressOf Clr4Subtract)
        v(69) = AdrsOf(AddressOf Clr4ToInt)
        v(70) = AdrsOf(AddressOf Clr4_)
        v(71) = AdrsOf(AddressOf ColorBlend)
        v(72) = AdrsOf(AddressOf ColorDistance)
        v(73) = AdrsOf(AddressOf ColorShift)
        v(74) = AdrsOf(AddressOf Crc32)
        v(75) = AdrsOf(AddressOf Crc32Bytes)
        v(76) = AdrsOf(AddressOf Crc32Str)
        v(77) = AdrsOf(AddressOf DateToDos)
        v(78) = AdrsOf(AddressOf DateToStamp)
        v(79) = AdrsOf(AddressOf Dbl2Int)
        v(80) = AdrsOf(AddressOf Deflate64)
        v(81) = AdrsOf(AddressOf DeflateVB)
        v(82) = AdrsOf(AddressOf DesignMode)
        v(83) = AdrsOf(AddressOf DigitCount)
        v(84) = AdrsOf(AddressOf DistanceToSegment)
        v(85) = AdrsOf(AddressOf DistanceToSegment2)
        v(86) = AdrsOf(AddressOf DoEventsEx)
        v(87) = AdrsOf(AddressOf EBObjectUUID)
        v(88) = AdrsOf(AddressOf EaseAccelerate)
        v(89) = AdrsOf(AddressOf EaseAccelerateDecelerate)
        v(90) = AdrsOf(AddressOf EaseAnticipate)
        v(91) = AdrsOf(AddressOf EaseAnticipateOvershoot)
        v(92) = AdrsOf(AddressOf EaseBackAndForth)
        v(93) = AdrsOf(AddressOf EaseBackAndForth2)
        v(94) = AdrsOf(AddressOf EaseBezier)
        v(95) = AdrsOf(AddressOf EaseBezier2)
        v(96) = AdrsOf(AddressOf EaseBounce)
        v(97) = AdrsOf(AddressOf EaseBounce2)
        v(98) = AdrsOf(AddressOf EaseCatmullRom)
        v(99) = AdrsOf(AddressOf EaseCycle)
        v(100) = AdrsOf(AddressOf EaseDecelerate)
        v(101) = AdrsOf(AddressOf EaseGraph)
        v(102) = AdrsOf(AddressOf EaseInBack)
        v(103) = AdrsOf(AddressOf EaseInBounce)
        v(104) = AdrsOf(AddressOf EaseInCirc)
        v(105) = AdrsOf(AddressOf EaseInCubic)
        v(106) = AdrsOf(AddressOf EaseInElastic)
        v(107) = AdrsOf(AddressOf EaseInExpo)
        v(108) = AdrsOf(AddressOf EaseInOutBack)
        v(109) = AdrsOf(AddressOf EaseInOutBounce)
        v(110) = AdrsOf(AddressOf EaseInOutCirc)
        v(111) = AdrsOf(AddressOf EaseInOutCubic)
        v(112) = AdrsOf(AddressOf EaseInOutElastic)
        v(113) = AdrsOf(AddressOf EaseInOutExpo)
        v(114) = AdrsOf(AddressOf EaseInOutQuad)
        v(115) = AdrsOf(AddressOf EaseInOutQuart)
        v(116) = AdrsOf(AddressOf EaseInOutQuint)
        v(117) = AdrsOf(AddressOf EaseInOutSine)
        v(118) = AdrsOf(AddressOf EaseInQuad)
        v(119) = AdrsOf(AddressOf EaseInQuart)
        v(120) = AdrsOf(AddressOf EaseInQuint)
        v(121) = AdrsOf(AddressOf EaseInSine)
        v(122) = AdrsOf(AddressOf EaseLinear)
        v(123) = AdrsOf(AddressOf EaseOutBack)
        v(124) = AdrsOf(AddressOf EaseOutBounce)
        v(125) = AdrsOf(AddressOf EaseOutCirc)
        v(126) = AdrsOf(AddressOf EaseOutCubic)
        v(127) = AdrsOf(AddressOf EaseOutElastic)
        v(128) = AdrsOf(AddressOf EaseOutExpo)
        v(129) = AdrsOf(AddressOf EaseOutQuad)
        v(130) = AdrsOf(AddressOf EaseOutQuart)
        v(131) = AdrsOf(AddressOf EaseOutQuint)
        v(132) = AdrsOf(AddressOf EaseOutSine)
        v(133) = AdrsOf(AddressOf EaseOvershoot)
        v(134) = AdrsOf(AddressOf EaseSelect)
        v(135) = AdrsOf(AddressOf EaseShake)
        v(136) = AdrsOf(AddressOf EaseWave)
        v(137) = AdrsOf(AddressOf EndFilePath)
        v(138) = AdrsOf(AddressOf EndWith)
        v(139) = AdrsOf(AddressOf Epsilon)
        v(140) = AdrsOf(AddressOf Execute)
        v(141) = AdrsOf(AddressOf FileTimeToDate)
        v(142) = AdrsOf(AddressOf FillMemoryBGRA)
        v(143) = AdrsOf(AddressOf FillMemoryFloat)
        v(144) = AdrsOf(AddressOf FillMemoryInt)
        v(145) = AdrsOf(AddressOf FindNearestColor)
        v(146) = AdrsOf(AddressOf FlagOff)
        v(147) = AdrsOf(AddressOf FlagOn)
        v(148) = AdrsOf(AddressOf Float2Int)
        v(149) = AdrsOf(AddressOf Floor)
        v(150) = AdrsOf(AddressOf FormatByteSize)
        v(151) = AdrsOf(AddressOf FromSigned12)
        v(152) = AdrsOf(AddressOf FromSigned26)
        v(153) = AdrsOf(AddressOf GetActivePrivateWorkingSetMemory)
        v(154) = AdrsOf(AddressOf GetBetween)
        v(155) = AdrsOf(AddressOf GetBetweenCol)
        v(156) = AdrsOf(AddressOf GetCommitSizeMemory)
        v(157) = AdrsOf(AddressOf GetConfigFileName)
        v(158) = AdrsOf(AddressOf GetControlCLSID)
        v(159) = AdrsOf(AddressOf GetFileExtension)
        v(160) = AdrsOf(AddressOf GetFilePath)
        v(161) = AdrsOf(AddressOf GetFileTitle)
        v(162) = AdrsOf(AddressOf GetFileTitleLong)
        v(163) = AdrsOf(AddressOf GetFileTitleShort)
        v(164) = AdrsOf(AddressOf GetFileTypeName)
        v(165) = AdrsOf(AddressOf GetMonitors)
        v(166) = AdrsOf(AddressOf GetParentDir)
        v(167) = AdrsOf(AddressOf GetProcAddressEx)
        v(168) = AdrsOf(AddressOf GetSettingEx)
        v(169) = AdrsOf(AddressOf GetTrafficLightColor)
        v(170) = AdrsOf(AddressOf GoldenRatio)
        v(171) = AdrsOf(AddressOf GrayShadeBGRA)
        v(172) = AdrsOf(AddressOf HSB2Int)
        v(173) = AdrsOf(AddressOf HSB2RGB)
        v(174) = AdrsOf(AddressOf HSL2Int)
        v(175) = AdrsOf(AddressOf HSL2Int2)
        v(176) = AdrsOf(AddressOf HSL2RGB)
        v(177) = AdrsOf(AddressOf HSL2RGB2)
        v(178) = AdrsOf(AddressOf Hex16)
        v(179) = AdrsOf(AddressOf Hex24)
        v(180) = AdrsOf(AddressOf Hex32)
        v(181) = AdrsOf(AddressOf Hex64)
        v(182) = AdrsOf(AddressOf Hex8)
        v(183) = AdrsOf(AddressOf Inflate64)
        v(184) = AdrsOf(AddressOf Int2BGRA)
        v(185) = AdrsOf(AddressOf Int2Dbl)
        v(186) = AdrsOf(AddressOf Int2Float)
        v(187) = AdrsOf(AddressOf Int2HSB)
        v(188) = AdrsOf(AddressOf Int2HSL)
        v(189) = AdrsOf(AddressOf Int64)
        v(190) = AdrsOf(AddressOf IntToUInt)
        v(191) = AdrsOf(AddressOf IsArrayEmpty)
        v(192) = AdrsOf(AddressOf IsDirectory)
        v(193) = AdrsOf(AddressOf IsFileExist)
        v(194) = AdrsOf(AddressOf IsInIDE)
        v(195) = AdrsOf(AddressOf IsIndef)
        v(196) = AdrsOf(AddressOf IsLeapYear)
        v(197) = AdrsOf(AddressOf IsLeapYearDate)
        v(198) = AdrsOf(AddressOf IsPow2)
        v(199) = AdrsOf(AddressOf LAB2RGB)
        v(200) = AdrsOf(AddressOf LRotate)
        v(201) = AdrsOf(AddressOf LShift)
        v(202) = AdrsOf(AddressOf LerpD)
        v(203) = AdrsOf(AddressOf LerpImprecise)
        v(204) = AdrsOf(AddressOf Limit)
        v(205) = AdrsOf(AddressOf LoadPCXFromFile)
        v(206) = AdrsOf(AddressOf LoadPCXFromStream)
        v(207) = AdrsOf(AddressOf LoadPSDFromFile)
        v(208) = AdrsOf(AddressOf LoadPSDFromStream)
        v(209) = AdrsOf(AddressOf LoadTGAFromFile)
        v(210) = AdrsOf(AddressOf LoadTGAFromStream)
        v(211) = AdrsOf(AddressOf LogBase)
        v(212) = AdrsOf(AddressOf MD5_Hash)
        v(213) = AdrsOf(AddressOf MagicRatio)
        v(214) = AdrsOf(AddressOf Mat3_Compose)
        v(215) = AdrsOf(AddressOf Mat3_Identity)
        v(216) = AdrsOf(AddressOf Mat3_Inverse)
        v(217) = AdrsOf(AddressOf Mat3_Multiply)
        v(218) = AdrsOf(AddressOf Mat3_Rotation)
        v(219) = AdrsOf(AddressOf Mat3_Scaling)
        v(220) = AdrsOf(AddressOf Mat3_TransformPoint)
        v(221) = AdrsOf(AddressOf Mat3_Translation)
        v(222) = AdrsOf(AddressOf Mat3_XForm)
        v(223) = AdrsOf(AddressOf Mat4Compose)
        v(224) = AdrsOf(AddressOf Mat4Compose2)
        v(225) = AdrsOf(AddressOf Mat4DecomposeAxis)
        v(226) = AdrsOf(AddressOf Mat4FromEuler)
        v(227) = AdrsOf(AddressOf Mat4FromFPS)
        v(228) = AdrsOf(AddressOf Mat4FromFPS2)
        v(229) = AdrsOf(AddressOf Mat4Identity)
        v(230) = AdrsOf(AddressOf Mat4Inverse)
        v(231) = AdrsOf(AddressOf Mat4IsIdentity)
        v(232) = AdrsOf(AddressOf Mat4IsometricLH)
        v(233) = AdrsOf(AddressOf Mat4IsometricRH)
        v(234) = AdrsOf(AddressOf Mat4LookAtLH)
        v(235) = AdrsOf(AddressOf Mat4LookAtRH)
        v(236) = AdrsOf(AddressOf Mat4Multiply)
        v(237) = AdrsOf(AddressOf Mat4OrthoLH)
        v(238) = AdrsOf(AddressOf Mat4OrthoOffCenterLH)
        v(239) = AdrsOf(AddressOf Mat4OrthoOffCenterRH)
        v(240) = AdrsOf(AddressOf Mat4OrthoRH)
        v(241) = AdrsOf(AddressOf Mat4OrthoRotmgLH)
        v(242) = AdrsOf(AddressOf Mat4OrthoRotmgRH)
        v(243) = AdrsOf(AddressOf Mat4PerspectiveFovLH)
        v(244) = AdrsOf(AddressOf Mat4PerspectiveFovRH)
        v(245) = AdrsOf(AddressOf Mat4PerspectiveOffCenterLH)
        v(246) = AdrsOf(AddressOf Mat4PerspectiveOffCenterRH)
        v(247) = AdrsOf(AddressOf Mat4Reflect)
        v(248) = AdrsOf(AddressOf Mat4RotationAxis)
        v(249) = AdrsOf(AddressOf Mat4RotationQuaternion)
        v(250) = AdrsOf(AddressOf Mat4RotationX)
        v(251) = AdrsOf(AddressOf Mat4RotationX2)
        v(252) = AdrsOf(AddressOf Mat4RotationY)
        v(253) = AdrsOf(AddressOf Mat4RotationY2)
        v(254) = AdrsOf(AddressOf Mat4RotationZ)
        v(255) = AdrsOf(AddressOf Mat4RotationZ2)
        v(256) = AdrsOf(AddressOf Mat4Scale)
        v(257) = AdrsOf(AddressOf Mat4Scaling)
        v(258) = AdrsOf(AddressOf Mat4Shadow)
        v(259) = AdrsOf(AddressOf Mat4TBN)
        v(260) = AdrsOf(AddressOf Mat4ToEuler)
        v(261) = AdrsOf(AddressOf Mat4ToEuler3)
        v(262) = AdrsOf(AddressOf Mat4ToMat3x3)
        v(263) = AdrsOf(AddressOf Mat4Translation)
        v(264) = AdrsOf(AddressOf Mat4Transpose)
        v(265) = AdrsOf(AddressOf Mat4Viewport)
        v(266) = AdrsOf(AddressOf Max)
        v(267) = AdrsOf(AddressOf Max3)
        v(268) = AdrsOf(AddressOf Max3I)
        v(269) = AdrsOf(AddressOf MaxI)
        v(270) = AdrsOf(AddressOf Min)
        v(271) = AdrsOf(AddressOf Min3)
        v(272) = AdrsOf(AddressOf Min3I)
        v(273) = AdrsOf(AddressOf MinI)
        v(274) = AdrsOf(AddressOf MinMax)
        v(275) = AdrsOf(AddressOf Modf)
        v(276) = AdrsOf(AddressOf Modulo)
        v(277) = AdrsOf(AddressOf Modulo2)
        v(278) = AdrsOf(AddressOf MulDiv)
        v(279) = AdrsOf(AddressOf New_ASMBler)
        v(280) = AdrsOf(AddressOf New_ASMToken)
        v(281) = AdrsOf(AddressOf New_C3DDevice)
        v(282) = AdrsOf(AddressOf New_C3DDevice9)
        v(283) = AdrsOf(AddressOf New_C3DDeviceX)
        v(284) = AdrsOf(AddressOf New_C3DTexture)
        v(285) = AdrsOf(AddressOf New_CApiHook)
        v(286) = AdrsOf(AddressOf New_CBitStream)
        v(287) = AdrsOf(AddressOf New_CCntrlEvents)
        v(288) = AdrsOf(AddressOf New_CCntrlSubClass)
        v(289) = AdrsOf(AddressOf New_CComparator)
        v(290) = AdrsOf(AddressOf New_CDisplayMonitor)
        v(291) = AdrsOf(AddressOf New_CFileInfo)
        v(292) = AdrsOf(AddressOf New_CFont)
        v(293) = AdrsOf(AddressOf New_CFontDialog)
        v(294) = AdrsOf(AddressOf New_CHexEditor)
        v(295) = AdrsOf(AddressOf New_CList)
        v(296) = AdrsOf(AddressOf New_CPainter)
        v(297) = AdrsOf(AddressOf New_CPdf)
        v(298) = AdrsOf(AddressOf New_CPerlinNoise)
        v(299) = AdrsOf(AddressOf New_CProcDelegate)
        v(300) = AdrsOf(AddressOf New_CRandom)
        v(301) = AdrsOf(AddressOf New_CStream)
        v(302) = AdrsOf(AddressOf New_CStreamFromBytes)
        v(303) = AdrsOf(AddressOf New_CStreamFromBytes2)
        v(304) = AdrsOf(AddressOf New_CStreamFromFile)
        v(305) = AdrsOf(AddressOf New_CStreamFromSize)
        v(306) = AdrsOf(AddressOf New_CStreamFromString)
        v(307) = AdrsOf(AddressOf New_CStringList)
        v(308) = AdrsOf(AddressOf New_CSubClass)
        v(309) = AdrsOf(AddressOf New_CSubClassEvent)
        v(310) = AdrsOf(AddressOf New_CSubClassEx)
        v(311) = AdrsOf(AddressOf New_CSurface)
        v(312) = AdrsOf(AddressOf New_CSurfaceFromBytes)
        v(313) = AdrsOf(AddressOf New_CSurfaceFromColor)
        v(314) = AdrsOf(AddressOf New_CSurfaceFromFile)
        v(315) = AdrsOf(AddressOf New_CSurfaceFromSize)
        v(316) = AdrsOf(AddressOf New_CSurfaceFromStream)
        v(317) = AdrsOf(AddressOf New_CSurfaceFromSurface)
        v(318) = AdrsOf(AddressOf New_CThemeUI)
        v(319) = AdrsOf(AddressOf New_CTimer)
        v(320) = AdrsOf(AddressOf New_CTinyConfig)
        v(321) = AdrsOf(AddressOf New_CTinyEcho)
        v(322) = AdrsOf(AddressOf New_CTinyWebBoundary)
        v(323) = AdrsOf(AddressOf New_CTinyWebBuffer)
        v(324) = AdrsOf(AddressOf New_CTinyWebClient)
        v(325) = AdrsOf(AddressOf New_CTinyWebContext)
        v(326) = AdrsOf(AddressOf New_CTinyWebFileComparator)
        v(327) = AdrsOf(AddressOf New_CTinyWebKeyValue)
        v(328) = AdrsOf(AddressOf New_CTinyWebKeyValueList)
        v(329) = AdrsOf(AddressOf New_CTinyWebRequest)
        v(330) = AdrsOf(AddressOf New_CTinyWebResponse)
        v(331) = AdrsOf(AddressOf New_CTinyWebServer)
        v(332) = AdrsOf(AddressOf New_CWeakRef)
        v(333) = AdrsOf(AddressOf New_CWndEvents)
        v(334) = AdrsOf(AddressOf New_CWndFullScrn)
        v(335) = AdrsOf(AddressOf New_CWndHook)
        v(336) = AdrsOf(AddressOf New_CommonDialog)
        v(337) = AdrsOf(AddressOf New_GdiBrush)
        v(338) = AdrsOf(AddressOf New_GdiColorMatrix)
        v(339) = AdrsOf(AddressOf New_GdiFont)
        v(340) = AdrsOf(AddressOf New_GdiFontFamilly)
        v(341) = AdrsOf(AddressOf New_GdiGraphics)
        v(342) = AdrsOf(AddressOf New_GdiImage)
        v(343) = AdrsOf(AddressOf New_GdiImageAttributes)
        v(344) = AdrsOf(AddressOf New_GdiMatrix)
        v(345) = AdrsOf(AddressOf New_GdiPen)
        v(346) = AdrsOf(AddressOf New_JsonObject)
        v(347) = AdrsOf(AddressOf New_PSDFile)
        v(348) = AdrsOf(AddressOf New_QRCode)
        v(349) = AdrsOf(AddressOf New_StringBuilder)
        v(350) = AdrsOf(AddressOf New_StringBuilder2)
        v(351) = AdrsOf(AddressOf New_UCBase)
        v(352) = AdrsOf(AddressOf New_UCButton)
        v(353) = AdrsOf(AddressOf New_UCEmbed)
        v(354) = AdrsOf(AddressOf New_UCImgViewer)
        v(355) = AdrsOf(AddressOf New_UCLabel)
        v(356) = AdrsOf(AddressOf New_UCListBox)
        v(357) = AdrsOf(AddressOf New_UCProgressBar)
        v(358) = AdrsOf(AddressOf New_UCPropertyBox)
        v(359) = AdrsOf(AddressOf New_UCPropertyBoxItem)
        v(360) = AdrsOf(AddressOf New_UCScrollbar)
        v(361) = AdrsOf(AddressOf New_UCTemplate)
        v(362) = AdrsOf(AddressOf New_UCTerminal)
        v(363) = AdrsOf(AddressOf New_UCTheme)
        v(364) = AdrsOf(AddressOf New_UCTinyGraph)
        v(365) = AdrsOf(AddressOf New_UCTreeView)
        v(366) = AdrsOf(AddressOf New_UCTreeView_Item)
        v(367) = AdrsOf(AddressOf New_UCTreeView_ItemList)
        v(368) = AdrsOf(AddressOf New_Winsock)
        v(369) = AdrsOf(AddressOf New_frmColorPicker)
        v(370) = AdrsOf(AddressOf New_frmTooltip)
        v(371) = AdrsOf(AddressOf NormalizeAngle180)
        v(372) = AdrsOf(AddressOf NormalizeAngle360)
        v(373) = AdrsOf(AddressOf NoteFrequence)
        v(374) = AdrsOf(AddressOf NumDigits)
        v(375) = AdrsOf(AddressOf OleColorToInt)
        v(376) = AdrsOf(AddressOf OneLineDecode)
        v(377) = AdrsOf(AddressOf OneLineEncode)
        v(378) = AdrsOf(AddressOf PCase)
        v(379) = AdrsOf(AddressOf Pad2)
        v(380) = AdrsOf(AddressOf Pad4)
        v(381) = AdrsOf(AddressOf PadLeft)
        v(382) = AdrsOf(AddressOf PadRight)
        v(383) = AdrsOf(AddressOf PaddedWidth)
        v(384) = AdrsOf(AddressOf PlaneDot)
        v(385) = AdrsOf(AddressOf PlaneDotCoord)
        v(386) = AdrsOf(AddressOf PlaneDotNormal)
        v(387) = AdrsOf(AddressOf PlaneFrom2Points)
        v(388) = AdrsOf(AddressOf PlaneFromPointNormal)
        v(389) = AdrsOf(AddressOf PlaneFromPoints)
        v(390) = AdrsOf(AddressOf PlaneIntersectLine)
        v(391) = AdrsOf(AddressOf PlaneNormalize)
        v(392) = AdrsOf(AddressOf PlaneTransform)
        v(393) = AdrsOf(AddressOf PointInRect)
        v(394) = AdrsOf(AddressOf Pow)
        v(395) = AdrsOf(AddressOf Pow2)
        v(396) = AdrsOf(AddressOf PowD)
        v(397) = AdrsOf(AddressOf PowF)
        v(398) = AdrsOf(AddressOf QuatCompose)
        v(399) = AdrsOf(AddressOf QuatFromBetweenVectors)
        v(400) = AdrsOf(AddressOf QuatFromEuler)
        v(401) = AdrsOf(AddressOf QuatFromMatrix)
        v(402) = AdrsOf(AddressOf QuatFromMatrix2)
        v(403) = AdrsOf(AddressOf QuatFromYawPitchRoll)
        v(404) = AdrsOf(AddressOf QuatIdentity)
        v(405) = AdrsOf(AddressOf QuatInverse)
        v(406) = AdrsOf(AddressOf QuatLookAt)
        v(407) = AdrsOf(AddressOf QuatMultiply)
        v(408) = AdrsOf(AddressOf QuatNormalize)
        v(409) = AdrsOf(AddressOf QuatOne)
        v(410) = AdrsOf(AddressOf QuatRotationAxis)
        v(411) = AdrsOf(AddressOf QuatRotationAxis2)
        v(412) = AdrsOf(AddressOf QuatToAxisAngle)
        v(413) = AdrsOf(AddressOf QuatToEuler)
        v(414) = AdrsOf(AddressOf QuatToEuler2)
        v(415) = AdrsOf(AddressOf QuatToMatrix)
        v(416) = AdrsOf(AddressOf QuatToMatrix2)
        v(417) = AdrsOf(AddressOf QuatTransform)
        v(418) = AdrsOf(AddressOf Quote)
        v(419) = AdrsOf(AddressOf RC4Cypher)
        v(420) = AdrsOf(AddressOf RGB2HSL)
        v(421) = AdrsOf(AddressOf RGB2LAB)
        v(422) = AdrsOf(AddressOf RGBA)
        v(423) = AdrsOf(AddressOf RGBA2BGRA)
        v(424) = AdrsOf(AddressOf RRotate)
        v(425) = AdrsOf(AddressOf RShift)
        v(426) = AdrsOf(AddressOf RandomString)
        v(427) = AdrsOf(AddressOf Ratio)
        v(428) = AdrsOf(AddressOf RayIntersectPlane)
        v(429) = AdrsOf(AddressOf RayIntersectSquare)
        v(430) = AdrsOf(AddressOf RayTriangleIntersect)
        v(431) = AdrsOf(AddressOf ReadConfigValue)
        v(432) = AdrsOf(AddressOf ReadFileBytes)
        v(433) = AdrsOf(AddressOf ReadFileString)
        v(434) = AdrsOf(AddressOf ReadFileStringUTF8)
        v(435) = AdrsOf(AddressOf ReadFileStringW)
        v(436) = AdrsOf(AddressOf ReadMemByte)
        v(437) = AdrsOf(AddressOf ReadMemInt)
        v(438) = AdrsOf(AddressOf ReadMemIntArray)
        v(439) = AdrsOf(AddressOf ReadMemShort)
        v(440) = AdrsOf(AddressOf ReadMemShortArray)
        v(441) = AdrsOf(AddressOf ReadMemStringZ)
        v(442) = AdrsOf(AddressOf ReadMemVoid)
        v(443) = AdrsOf(AddressOf ResizeWindow)
        v(444) = AdrsOf(AddressOf ReverseFloat)
        v(445) = AdrsOf(AddressOf ReverseInt32)
        v(446) = AdrsOf(AddressOf ReverseInt64)
        v(447) = AdrsOf(AddressOf ReverseShort)
        v(448) = AdrsOf(AddressOf SByteToByte)
        v(449) = AdrsOf(AddressOf SHA1_Hash)
        v(450) = AdrsOf(AddressOf SHA256_Hash)
        v(451) = AdrsOf(AddressOf SaveSettingEx)
        v(452) = AdrsOf(AddressOf SendDbgWndMsg)
        v(453) = AdrsOf(AddressOf SetConfigFileName)
        v(454) = AdrsOf(AddressOf SetProcAddress)
        v(455) = AdrsOf(AddressOf SetWindowDarkTheme)
        v(456) = AdrsOf(AddressOf SetWindowProgressTab)
        v(457) = AdrsOf(AddressOf ShortToUShort)
        v(458) = AdrsOf(AddressOf Signed12)
        v(459) = AdrsOf(AddressOf Signed26)
        v(460) = AdrsOf(AddressOf Snap)
        v(461) = AdrsOf(AddressOf SoundGenerate)
        v(462) = AdrsOf(AddressOf StampToDate)
        v(463) = AdrsOf(AddressOf StartWith)
        v(464) = AdrsOf(AddressOf Stride)
        v(465) = AdrsOf(AddressOf StringFromArray)
        v(466) = AdrsOf(AddressOf StringFromCLSID)
        v(467) = AdrsOf(AddressOf StringFromCLSID2)
        v(468) = AdrsOf(AddressOf StringFromCLSID3)
        v(469) = AdrsOf(AddressOf StringFromPtr)
        v(470) = AdrsOf(AddressOf StringFromPtrW)
        v(471) = AdrsOf(AddressOf SwapI)
        v(472) = AdrsOf(AddressOf TimeToDos)
        v(473) = AdrsOf(AddressOf UIntAdd)
        v(474) = AdrsOf(AddressOf UIntSub)
        v(475) = AdrsOf(AddressOf UIntToInt)
        v(476) = AdrsOf(AddressOf URLDecode)
        v(477) = AdrsOf(AddressOf URLEncode)
        v(478) = AdrsOf(AddressOf URLEncodeDir)
        v(479) = AdrsOf(AddressOf UShortToShort)
        v(480) = AdrsOf(AddressOf UTF8ToVB)
        v(481) = AdrsOf(AddressOf UnBracket)
        v(482) = AdrsOf(AddressOf UnQuote)
        v(483) = AdrsOf(AddressOf UnsignedLongToSigned)
        v(484) = AdrsOf(AddressOf UnwrapStr)
        v(485) = AdrsOf(AddressOf VBToUTF8)
        v(486) = AdrsOf(AddressOf VbeBridge)
        v(487) = AdrsOf(AddressOf VbeObjFromPtr)
        v(488) = AdrsOf(AddressOf VbeSendMessage)
        v(489) = AdrsOf(AddressOf Vec2)
        v(490) = AdrsOf(AddressOf Vec2Add)
        v(491) = AdrsOf(AddressOf Vec2Direction)
        v(492) = AdrsOf(AddressOf Vec2Divide)
        v(493) = AdrsOf(AddressOf Vec2Length)
        v(494) = AdrsOf(AddressOf Vec2Negate)
        v(495) = AdrsOf(AddressOf Vec2Scale)
        v(496) = AdrsOf(AddressOf Vec2Subtract)
        v(497) = AdrsOf(AddressOf Vec2_)
        v(498) = AdrsOf(AddressOf Vec3)
        v(499) = AdrsOf(AddressOf Vec3Add)
        v(500) = AdrsOf(AddressOf Vec3Cross)
        v(501) = AdrsOf(AddressOf Vec3Divide)
        v(502) = AdrsOf(AddressOf Vec3Dot)
        v(503) = AdrsOf(AddressOf Vec3DotXYZ)
        v(504) = AdrsOf(AddressOf Vec3Length)
        v(505) = AdrsOf(AddressOf Vec3Negate)
        v(506) = AdrsOf(AddressOf Vec3Normalize)
        v(507) = AdrsOf(AddressOf Vec3Normalize2)
        v(508) = AdrsOf(AddressOf Vec3NormalizeAngle180)
        v(509) = AdrsOf(AddressOf Vec3NormalizeAngle360)
        v(510) = AdrsOf(AddressOf Vec3Reflect)
        v(511) = AdrsOf(AddressOf Vec3Scale)
        v(512) = AdrsOf(AddressOf Vec3Subtract)
        v(513) = AdrsOf(AddressOf Vec3Trackball)
        v(514) = AdrsOf(AddressOf Vec3Transform)
        v(515) = AdrsOf(AddressOf Vec3Transform3)
        v(516) = AdrsOf(AddressOf Vec3Transform3x3)
        v(517) = AdrsOf(AddressOf Vec3Unproject2)
        v(518) = AdrsOf(AddressOf Vec3_)
        v(519) = AdrsOf(AddressOf Vec4)
        v(520) = AdrsOf(AddressOf Vec4Add)
        v(521) = AdrsOf(AddressOf Vec4Divide)
        v(522) = AdrsOf(AddressOf Vec4Negate)
        v(523) = AdrsOf(AddressOf Vec4Scale)
        v(524) = AdrsOf(AddressOf Vec4Subtract)
        v(525) = AdrsOf(AddressOf Vec4Transform)
        v(526) = AdrsOf(AddressOf Vec4TransformCoord)
        v(527) = AdrsOf(AddressOf Vec4_)
        v(528) = AdrsOf(AddressOf Vrtx)
        v(529) = AdrsOf(AddressOf Vrtx_)
        v(530) = AdrsOf(AddressOf WeekNum)
        v(531) = AdrsOf(AddressOf WriteConfigValue)
        v(532) = AdrsOf(AddressOf WriteFileBytes)
        v(533) = AdrsOf(AddressOf WriteFileString)
        v(534) = AdrsOf(AddressOf WriteFileStringUTF8)
        v(535) = AdrsOf(AddressOf WriteFileStringW)
        v(536) = AdrsOf(AddressOf Z_Compress)
        v(537) = AdrsOf(AddressOf Z_Deflate)
        v(538) = AdrsOf(AddressOf Z_DeflateEnd)
        v(539) = AdrsOf(AddressOf Z_DeflateInit)
        v(540) = AdrsOf(AddressOf Z_Inflate)
        v(541) = AdrsOf(AddressOf Z_InflateEnd)
        v(542) = AdrsOf(AddressOf Z_InflateInit)
        v(543) = AdrsOf(AddressOf Z_Uncompress)
        v(544) = AdrsOf(AddressOf Zlib_Compress)
        v(545) = AdrsOf(AddressOf Zlib_Uncompress)
        v(546) = AdrsOf(AddressOf ZoomAt)
        v(547) = AdrsOf(AddressOf fmod)
        v(548) = AdrsOf(AddressOf fmod2)
        v(549) = AdrsOf(AddressOf lerp)
        v(550) = AdrsOf(AddressOf zlib_calloc)
        v(551) = AdrsOf(AddressOf zlib_free)
    End If

    ©.Run vB.Global, v, ø

    Exit Sub
Xe: Err.Raise vbObjectError, vbNullString, "BaseEx Initialization Failed"
End Sub

Private Function ReadInt() As Long
    MemoryCopy ReadInt, mImage(mImagePos), 4
    mImagePos = mImagePos + 4
End Function

Private Function ReadLString() As String
    Dim n As Long
    MemoryCopy n, mImage(mImagePos), 2
    ReadLString = String$(n, 0)
    CopyStrAny ReadLString, mImage(mImagePos + 2), n
    mImagePos = mImagePos + 2 + n
End Function

Private Sub WriteProcAddress(ByVal w As Long, ByVal z As Long)
    Dim P As Long
    If (App.LogMode = vbLogAuto) Then
        MemoryCopy w, ByVal w + 22, 4
        MemoryCopy ByVal w + 6, z, 4
    Else
        VirtualProtect ByVal w, 5, 64, P
        MemoryCopy ByVal w, 233&, 1
        MemoryCopy ByVal w + 1, z - w - 5, 4
        VirtualProtect ByVal w, 5, P, 0
    End If
End Sub

Private Function LoadResDataEx(ByRef pData() As Byte) As Boolean
    On Error GoTo Xe
    pData = LoadResData(101, "BASEEX")
    LoadResDataEx = True
Xi: Exit Function
Xe: Resume Xi
End Function

'\\!\\!\\!\\!\\!\\!\\!\\!\\!\\!\\!\\!\\!\\!\\!\\!\\
'                   Procedures
'//!//!//!//!//!//!//!//!//!//!//!//!//!//!//!//!//

Private Function DLLMain__(ByVal hinstDLL As Long, ByVal fdwReason As Long, ByVal lpvReserved As Long) As Long: Rnd: End Function
Private Function DllGetClassObject__(ByRef a As CLSID, ByRef b As CLSID, ByRef c As Object) As Long: Rnd: End Function
Public Function AdrsOf(ByVal pAddressOf As Long) As Long: AdrsOf = pAddressOf: End Function
Public Function ACos(ByVal v As Single) As Single: ±: ACos = ø.ACos(v): End Function
Public Function ASin(ByVal v As Single) As Single: ±: ASin = ø.ASin(v): End Function
Public Function Adler32(ByRef pData() As Byte, ByVal pOffset As Long, ByVal pDataSize As Long) As Long: ±: Adler32 = ø.Adler32(pData, pOffset, pDataSize): End Function
Public Function Align2(ByVal pValue As Long) As Long: ±: Align2 = ø.Align2(pValue): End Function
Public Function Align32(ByVal pValue As Long) As Long: ±: Align32 = ø.Align32(pValue): End Function
Public Function Align4(ByVal pValue As Long) As Long: ±: Align4 = ø.Align4(pValue): End Function
Public Function Aligned_Pow2(ByVal pValue As Long, ByVal pPow2 As Long) As Long: ±: Aligned_Pow2 = ø.Aligned_Pow2(pValue, pPow2): End Function
Public Function Angle3Points(ByVal pX1 As Single, ByVal pY1 As Single, ByVal pX2 As Single, ByVal pY2 As Single, ByVal pX3 As Single, ByVal pY3 As Single) As Single: ±: Angle3Points = ø.Angle3Points(pX1, pY1, pX2, pY2, pX3, pY3): End Function
Public Function ArraySize(ByRef v() As Byte) As Long: ±: ArraySize = ø.ArraySize(v): End Function
Public Function Atan2(ByVal Y As Single, ByVal X As Single) As Single: ±: Atan2 = ø.Atan2(Y, X): End Function
Public Function BGRA(ByVal vR As Byte, ByVal vG As Byte, ByVal vB As Byte, ByVal vA As Byte) As Long: ±: BGRA = ø.BGRA(vR, vG, vB, vA): End Function
Public Function BGRA2ABGR(ByVal v As Long) As Long: ±: BGRA2ABGR = ø.BGRA2ABGR(v): End Function
Public Function BGRA2Int(ByRef v As BGRA) As Long: ±: BGRA2Int = ø.BGRA2Int(v): End Function
Public Function BGRA2Int24(ByRef v As BGRA) As Long: ±: BGRA2Int24 = ø.BGRA2Int24(v): End Function
Public Sub BGRA_(ByRef pOut As BGRA, ByVal pB As Byte, ByVal pG As Byte, ByVal pR As Byte, ByVal pA As Byte): ±: ø.BGRA_ pOut, pB, pG, pR, pA: End Sub
Public Function BGRA_Equal(ByRef pA As BGRA, ByRef pB As BGRA) As Boolean: ±: BGRA_Equal = ø.BGRA_Equal(pA, pB): End Function
Public Function Base64Decode(ByVal pData As String) As Byte(): ±: Base64Decode = ø.Base64Decode(pData): End Function
Public Function Base64DecodeString(ByRef pData As String) As String: ±: Base64DecodeString = ø.Base64DecodeString(pData): End Function
Public Function Base64Encode(ByRef pData() As Byte) As String: ±: Base64Encode = ø.Base64Encode(pData): End Function
Public Function Base64EncodeString(ByRef pData As String) As String: ±: Base64EncodeString = ø.Base64EncodeString(pData): End Function
Public Function BitOff(ByVal pValue As Long, ByVal pBitNum As Long) As Boolean: ±: BitOff = ø.BitOff(pValue, pBitNum): End Function
Public Function BitOn(ByVal pValue As Long, ByVal pBitNum As Long) As Boolean: ±: BitOn = ø.BitOn(pValue, pBitNum): End Function
Public Function BitsPerValue(ByVal v As Long) As Long: ±: BitsPerValue = ø.BitsPerValue(v): End Function
Public Function BitsPerValue2(ByVal v As Long) As Long: ±: BitsPerValue2 = ø.BitsPerValue2(v): End Function
Public Sub BlendColor(ByRef pOut As BGRA, ByRef pA As BGRA, ByRef pB As BGRA, ByVal f As Single): ±: ø.BlendColor pOut, pA, pB, f: End Sub
Public Function Bracket(ByRef v As String) As String: ±: Bracket = ø.Bracket(v): End Function
Public Function BrowseFile(ByRef pFolder As String, Optional ByRef pPattern As String = "*", Optional ByVal pDepth As Long = -1, Optional ByVal pDir As Boolean = False) As CList: ±: Set BrowseFile = ø.BrowseFile(pFolder, pPattern, pDepth, pDir): End Function
Public Function ByteToSByte(ByVal v As Byte) As Long: ±: ByteToSByte = ø.ByteToSByte(v): End Function
Public Function CLSIDFromCrc32(ByRef pname As String, ByRef pOut As CLSID) As String: ±: CLSIDFromCrc32 = ø.CLSIDFromCrc32(pname, pOut): End Function
Public Function COM_AddressOf(ByVal v As Long) As Long: ±: COM_AddressOf = ø.COM_AddressOf(v): End Function
Public Function COM_Cast(ByVal v As Long) As IUnknown: ±: Set COM_Cast = ø.COM_Cast(v): End Function
Public Function COM_GetObjectDispinterfaceID(ByRef e As Object, ByRef g As CLSID) As Boolean: ±: COM_GetObjectDispinterfaceID = ø.COM_GetObjectDispinterfaceID(e, g): End Function
Public Function COM_GetObjectInterfaceID(ByRef e As Object, ByRef g As CLSID) As Boolean: ±: COM_GetObjectInterfaceID = ø.COM_GetObjectInterfaceID(e, g): End Function
Public Function COM_GetObjectVTable(ByRef e As IUnknown) As Long: ±: COM_GetObjectVTable = ø.COM_GetObjectVTable(e): End Function
Public Function COM_IsEqualIID(ByRef a As CLSID, ByRef b As CLSID) As Boolean: ±: COM_IsEqualIID = ø.COM_IsEqualIID(a, b): End Function
Public Function COM_MemAlloc(ByVal v As Long) As Long: ±: COM_MemAlloc = ø.COM_MemAlloc(v): End Function
Public Sub COM_MemFree(ByVal v As Long): ±: ø.COM_MemFree v: End Sub
Public Function COM_ObjPtr(ByRef v As IUnknown) As Long: ±: COM_ObjPtr = ø.COM_ObjPtr(v): End Function
Public Function COM_RefCount(ByRef v As IUnknown) As Long: ±: COM_RefCount = ø.COM_RefCount(v): End Function
Public Function COM_RefCount2(ByRef v As Object) As Long: ±: COM_RefCount2 = ø.COM_RefCount2(v): End Function
Public Function COM_StringFromCLSID(ByRef v As CLSID) As String: ±: COM_StringFromCLSID = ø.COM_StringFromCLSID(v): End Function
Public Function CallPtr(ByVal pAdrs As Long) As Long: ±: CallPtr = ø.CallPtr(pAdrs): End Function
Public Function CallPtrA(ByVal pAdrs As Long, ByVal pParam1 As Long) As Long: ±: CallPtrA = ø.CallPtrA(pAdrs, pParam1): End Function
Public Function CallPtrAB(ByVal pAdrs As Long, ByVal pParam1 As Long, ByVal pParam2 As Long) As Long: ±: CallPtrAB = ø.CallPtrAB(pAdrs, pParam1, pParam2): End Function
Public Function CallPtrABC(ByVal pAdrs As Long, ByVal pParam1 As Long, ByVal pParam2 As Long, ByVal pParam3 As Long) As Long: ±: CallPtrABC = ø.CallPtrABC(pAdrs, pParam1, pParam2, pParam3): End Function
Public Function CallPtrABCD(ByVal pAdrs As Long, ByVal pParam1 As Long, ByVal pParam2 As Long, ByVal pParam3 As Long, ByVal pParam4 As Long) As Long: ±: CallPtrABCD = ø.CallPtrABCD(pAdrs, pParam1, pParam2, pParam3, pParam4): End Function
Public Function ChangeHue(ByVal pColor32 As Long, ByVal pHue As Single, Optional ByVal pSat As Single = 0, Optional ByVal pLight As Single = 0) As Long: ±: ChangeHue = ø.ChangeHue(pColor32, pHue, pSat, pLight): End Function
Public Function ChangeHue2(ByVal pColor32 As Long, ByVal pHue As Single, Optional ByVal pSat As Single = 0, Optional ByVal pLight As Single = 0) As Long: ±: ChangeHue2 = ø.ChangeHue2(pColor32, pHue, pSat, pLight): End Function
Public Function CircularDist(ByVal PStart As Single, ByVal pTarget As Single, ByVal pLength As Single, Optional ByVal pWindow As Single = 0) As Single: ±: CircularDist = ø.CircularDist(PStart, pTarget, pLength, pWindow): End Function
Public Function Clamp(ByVal pIn As Single, ByVal pMin As Single, ByVal pMax As Single) As Single: ±: Clamp = ø.Clamp(pIn, pMin, pMax): End Function
Public Function ClampD(ByVal pIn As Double, ByVal pMin As Double, ByVal pMax As Double) As Double: ±: ClampD = ø.ClampD(pIn, pMin, pMax): End Function
Public Function ClampI(ByVal pIn As Long, ByVal pMin As Long, ByVal pMax As Long) As Long: ±: ClampI = ø.ClampI(pIn, pMin, pMax): End Function
Public Sub ClearMemoryBGRA(ByRef pData As BGRA, ByVal pSize As Long, ByVal pValue As Long): ±: ø.ClearMemoryBGRA pData, pSize, pValue: End Sub
Public Sub ClearMemoryFloat(ByRef pData As Single, ByVal pSize As Long, ByVal pValue As Single): ±: ø.ClearMemoryFloat pData, pSize, pValue: End Sub
Public Sub ClearMemoryInt(ByVal pData As Long, ByVal pSize As Long, ByVal pValue As Long): ±: ø.ClearMemoryInt pData, pSize, pValue: End Sub
Public Function ClipAngle180(ByVal pValue As Single) As Single: ±: ClipAngle180 = ø.ClipAngle180(pValue): End Function
Public Function ClipAngle360(ByVal pValue As Single) As Single: ±: ClipAngle360 = ø.ClipAngle360(pValue): End Function
Public Sub Clr4(ByRef pOut As D3DCOLORVALUE, ByVal pR As Single, ByVal pG As Single, ByVal pB As Single, ByVal pA As Single): ±: ø.Clr4 pOut, pR, pG, pB, pA: End Sub
Public Sub Clr4Add(ByRef pOut As D3DCOLORVALUE, ByRef pA As D3DCOLORVALUE, ByRef pB As D3DCOLORVALUE): ±: ø.Clr4Add pOut, pA, pB: End Sub
Public Sub Clr4ClampB(ByRef pOut As D3DCOLORVALUE): ±: ø.Clr4ClampB pOut: End Sub
Public Sub Clr4ClampF(ByRef pOut As D3DCOLORVALUE): ±: ø.Clr4ClampF pOut: End Sub
Public Sub Clr4Div(ByRef pOut As D3DCOLORVALUE, ByRef pA As D3DCOLORVALUE, ByRef pB As D3DCOLORVALUE): ±: ø.Clr4Div pOut, pA, pB: End Sub
Public Sub Clr4Divide(ByRef pOut As D3DCOLORVALUE, ByRef pIn As D3DCOLORVALUE, ByVal pScale As Single): ±: ø.Clr4Divide pOut, pIn, pScale: End Sub
Public Sub Clr4FromIntB(ByRef pOut As D3DCOLORVALUE, ByVal pValue As Long): ±: ø.Clr4FromIntB pOut, pValue: End Sub
Public Sub Clr4FromIntF(ByRef pOut As D3DCOLORVALUE, ByVal pValue As Long): ±: ø.Clr4FromIntF pOut, pValue: End Sub
Public Sub Clr4Mul(ByRef pOut As D3DCOLORVALUE, ByRef pA As D3DCOLORVALUE, ByRef pB As D3DCOLORVALUE): ±: ø.Clr4Mul pOut, pA, pB: End Sub
Public Sub Clr4Negate(ByRef pOut As D3DCOLORVALUE, ByRef pIn As D3DCOLORVALUE): ±: ø.Clr4Negate pOut, pIn: End Sub
Public Sub Clr4Scale(ByRef pOut As D3DCOLORVALUE, ByRef pIn As D3DCOLORVALUE, ByVal pScale As Single): ±: ø.Clr4Scale pOut, pIn, pScale: End Sub
Public Sub Clr4Subtract(ByRef pOut As D3DCOLORVALUE, ByRef pA As D3DCOLORVALUE, ByRef pB As D3DCOLORVALUE): ±: ø.Clr4Subtract pOut, pA, pB: End Sub
Public Function Clr4ToInt(ByRef pIn As D3DCOLORVALUE) As Long: ±: Clr4ToInt = ø.Clr4ToInt(pIn): End Function
Public Function Clr4_(ByVal pR As Single, ByVal pG As Single, ByVal pB As Single, ByVal pA As Single) As D3DCOLORVALUE: ±: Clr4_ = ø.Clr4_(pR, pG, pB, pA): End Function
Public Function ColorBlend(ByVal pA As Long, ByVal pB As Long, ByVal pFactor As Single, Optional ByVal pClamp As Boolean = True) As Long: ±: ColorBlend = ø.ColorBlend(pA, pB, pFactor, pClamp): End Function
Public Function ColorDistance(ByRef pA As BGRA, ByRef pB As BGRA) As Single: ±: ColorDistance = ø.ColorDistance(pA, pB): End Function
Public Function ColorShift(ByVal pColor As Long, ByVal pDelta As Long, Optional ByVal pClamp As Boolean = True) As Long: ±: ColorShift = ø.ColorShift(pColor, pDelta, pClamp): End Function
Public Function Crc32(ByRef pData() As Byte, ByVal pOffset As Long, ByVal pSize As Long) As Long: ±: Crc32 = ø.Crc32(pData, pOffset, pSize): End Function
Public Function Crc32Bytes(ByRef pData() As Byte) As Long: ±: Crc32Bytes = ø.Crc32Bytes(pData): End Function
Public Function Crc32Str(ByRef pData As String) As Long: ±: Crc32Str = ø.Crc32Str(pData): End Function
Public Function DateToDos(ByVal pValue As Date) As Integer: ±: DateToDos = ø.DateToDos(pValue): End Function
Public Function DateToStamp(ByVal pValue As Date) As Long: ±: DateToStamp = ø.DateToStamp(pValue): End Function
Public Function Dbl2Int(ByVal v As Double) As Long: ±: Dbl2Int = ø.Dbl2Int(v): End Function
Public Sub Deflate64(ByRef pInputData() As Byte, ByVal pCompLevel As Integer, ByRef pOutputData() As Byte, Optional pDeflate64 As Boolean = False): ±: ø.Deflate64 pInputData, pCompLevel, pOutputData, pDeflate64: End Sub
Public Function DeflateVB(ByRef pIn() As Byte, ByVal pInSize As Long, ByRef pOut() As Byte, ByRef pOutSize As Long, ByVal pLevel As Long, ByVal pZlib As Boolean) As Boolean: ±: DeflateVB = ø.DeflateVB(pIn, pInSize, pOut, pOutSize, pLevel, pZlib): End Function
Public Property Get DesignMode() As Boolean: ±: DesignMode = ø.DesignMode(): End Property
Public Function DigitCount(ByVal pValue As Long) As Long: ±: DigitCount = ø.DigitCount(pValue): End Function
Public Function DistanceToSegment(ByRef pOut As D3DVECTOR3, ByRef pA As D3DVECTOR3, ByRef pB As D3DVECTOR3, ByRef pp As D3DVECTOR3, ByRef pFactor As Single) As Single: ±: DistanceToSegment = ø.DistanceToSegment(pOut, pA, pB, pp, pFactor): End Function
Public Function DistanceToSegment2(ByVal pAx As Single, ByVal pAy As Single, ByVal pBx As Single, ByVal pBy As Single, ByVal pX As Single, ByVal pY As Single) As Single: ±: DistanceToSegment2 = ø.DistanceToSegment2(pAx, pAy, pBx, pBy, pX, pY): End Function
Public Function DoEventsEx() As Integer: ±: DoEventsEx = ø.DoEventsEx(): End Function
Public Function EBObjectUUID(ByRef pname As String) As String: ±: EBObjectUUID = ø.EBObjectUUID(pname): End Function
Public Function EaseAccelerate(ByVal X As Single, Optional ByVal pFactor As Single = 1) As Single: ±: EaseAccelerate = ø.EaseAccelerate(X, pFactor): End Function
Public Function EaseAccelerateDecelerate(ByVal X As Single) As Single: ±: EaseAccelerateDecelerate = ø.EaseAccelerateDecelerate(X): End Function
Public Function EaseAnticipate(ByVal X As Single, Optional ByVal pTension As Single = 2) As Single: ±: EaseAnticipate = ø.EaseAnticipate(X, pTension): End Function
Public Function EaseAnticipateOvershoot(ByVal X As Single, Optional ByVal pTension As Single = 2) As Single: ±: EaseAnticipateOvershoot = ø.EaseAnticipateOvershoot(X, pTension): End Function
Public Function EaseBackAndForth(ByVal X As Single) As Single: ±: EaseBackAndForth = ø.EaseBackAndForth(X): End Function
Public Function EaseBackAndForth2(ByVal X As Single) As Single: ±: EaseBackAndForth2 = ø.EaseBackAndForth2(X): End Function
Public Function EaseBezier(ByVal X As Single, Optional ByVal pX0 As Single = 0, Optional ByVal pY0 As Single = 0, Optional ByVal pX1 As Single = 1, Optional ByVal pY1 As Single = 1) As Single: ±: EaseBezier = ø.EaseBezier(X, pX0, pY0, pX1, pY1): End Function
Public Function EaseBezier2(ByVal X As Single, Optional ByVal pX0 As Single = 0, Optional ByVal pY0 As Single = 0, Optional ByVal pX1 As Single = 1, Optional ByVal pY1 As Single = 1) As Single: ±: EaseBezier2 = ø.EaseBezier2(X, pX0, pY0, pX1, pY1): End Function
Public Function EaseBounce(ByVal X As Single, Optional ByVal pFrequency As Single = 10, Optional ByVal pAmplitude As Single = 1) As Single: ±: EaseBounce = ø.EaseBounce(X, pFrequency, pAmplitude): End Function
Public Function EaseBounce2(ByVal X As Single, Optional ByVal pAmplitude As Single = 1, Optional ByVal pMass As Single = 0.058, Optional ByVal pStiffness As Single = 12, Optional ByVal pPhase As Single = 0, Optional ByVal pBounce As Boolean = False) As Single: ±: EaseBounce2 = ø.EaseBounce2(X, pAmplitude, pMass, pStiffness, pPhase, pBounce): End Function
Public Function EaseCatmullRom(ByVal X As Single) As Single: ±: EaseCatmullRom = ø.EaseCatmullRom(X): End Function
Public Function EaseCycle(ByVal X As Single, Optional ByVal pCycles As Single = 4) As Single: ±: EaseCycle = ø.EaseCycle(X, pCycles): End Function
Public Function EaseDecelerate(ByVal X As Single, Optional ByVal pFactor As Single = 1) As Single: ±: EaseDecelerate = ø.EaseDecelerate(X, pFactor): End Function
Public Function EaseGraph(ByVal pWidth As Long, ByVal pHeight As Long, ByVal pIndex As Long) As CSurface: ±: Set EaseGraph = ø.EaseGraph(pWidth, pHeight, pIndex): End Function
Public Function EaseInBack(ByVal X As Single) As Single: ±: EaseInBack = ø.EaseInBack(X): End Function
Public Function EaseInBounce(ByVal X As Single) As Single: ±: EaseInBounce = ø.EaseInBounce(X): End Function
Public Function EaseInCirc(ByVal X As Single) As Single: ±: EaseInCirc = ø.EaseInCirc(X): End Function
Public Function EaseInCubic(ByVal X As Single) As Single: ±: EaseInCubic = ø.EaseInCubic(X): End Function
Public Function EaseInElastic(ByVal X As Single) As Single: ±: EaseInElastic = ø.EaseInElastic(X): End Function
Public Function EaseInExpo(ByVal X As Single) As Single: ±: EaseInExpo = ø.EaseInExpo(X): End Function
Public Function EaseInOutBack(ByVal X As Single) As Single: ±: EaseInOutBack = ø.EaseInOutBack(X): End Function
Public Function EaseInOutBounce(ByVal X As Single) As Single: ±: EaseInOutBounce = ø.EaseInOutBounce(X): End Function
Public Function EaseInOutCirc(ByVal X As Single) As Single: ±: EaseInOutCirc = ø.EaseInOutCirc(X): End Function
Public Function EaseInOutCubic(ByVal X As Single) As Single: ±: EaseInOutCubic = ø.EaseInOutCubic(X): End Function
Public Function EaseInOutElastic(ByVal X As Single) As Single: ±: EaseInOutElastic = ø.EaseInOutElastic(X): End Function
Public Function EaseInOutExpo(ByVal X As Single) As Single: ±: EaseInOutExpo = ø.EaseInOutExpo(X): End Function
Public Function EaseInOutQuad(ByVal X As Single) As Single: ±: EaseInOutQuad = ø.EaseInOutQuad(X): End Function
Public Function EaseInOutQuart(ByVal X As Single) As Single: ±: EaseInOutQuart = ø.EaseInOutQuart(X): End Function
Public Function EaseInOutQuint(ByVal X As Single) As Single: ±: EaseInOutQuint = ø.EaseInOutQuint(X): End Function
Public Function EaseInOutSine(ByVal X As Single) As Single: ±: EaseInOutSine = ø.EaseInOutSine(X): End Function
Public Function EaseInQuad(ByVal X As Single) As Single: ±: EaseInQuad = ø.EaseInQuad(X): End Function
Public Function EaseInQuart(ByVal X As Single) As Single: ±: EaseInQuart = ø.EaseInQuart(X): End Function
Public Function EaseInQuint(ByVal X As Single) As Single: ±: EaseInQuint = ø.EaseInQuint(X): End Function
Public Function EaseInSine(ByVal X As Single) As Single: ±: EaseInSine = ø.EaseInSine(X): End Function
Public Function EaseLinear(ByVal X As Single) As Single: ±: EaseLinear = ø.EaseLinear(X): End Function
Public Function EaseOutBack(ByVal X As Single) As Single: ±: EaseOutBack = ø.EaseOutBack(X): End Function
Public Function EaseOutBounce(ByVal X As Single) As Single: ±: EaseOutBounce = ø.EaseOutBounce(X): End Function
Public Function EaseOutCirc(ByVal X As Single) As Single: ±: EaseOutCirc = ø.EaseOutCirc(X): End Function
Public Function EaseOutCubic(ByVal X As Single) As Single: ±: EaseOutCubic = ø.EaseOutCubic(X): End Function
Public Function EaseOutElastic(ByVal X As Single) As Single: ±: EaseOutElastic = ø.EaseOutElastic(X): End Function
Public Function EaseOutExpo(ByVal X As Single) As Single: ±: EaseOutExpo = ø.EaseOutExpo(X): End Function
Public Function EaseOutQuad(ByVal X As Single) As Single: ±: EaseOutQuad = ø.EaseOutQuad(X): End Function
Public Function EaseOutQuart(ByVal X As Single) As Single: ±: EaseOutQuart = ø.EaseOutQuart(X): End Function
Public Function EaseOutQuint(ByVal X As Single) As Single: ±: EaseOutQuint = ø.EaseOutQuint(X): End Function
Public Function EaseOutSine(ByVal X As Single) As Single: ±: EaseOutSine = ø.EaseOutSine(X): End Function
Public Function EaseOvershoot(ByVal X As Single, Optional ByVal pTension As Single = 2) As Single: ±: EaseOvershoot = ø.EaseOvershoot(X, pTension): End Function
Public Function EaseSelect(ByVal pX As Single, Optional ByVal pIndex As Long = 0) As Single: ±: EaseSelect = ø.EaseSelect(pX, pIndex): End Function
Public Function EaseShake(ByVal X As Single, Optional ByVal pWait As Single = 0.5, Optional ByVal pStep As Single = 0.025, Optional ByVal pScale As Single = 0.2) As Single: ±: EaseShake = ø.EaseShake(X, pWait, pStep, pScale): End Function
Public Function EaseWave(ByVal X As Single, Optional ByVal pPhase As Single = 0, Optional ByVal pLength As Single = 2) As Single: ±: EaseWave = ø.EaseWave(X, pPhase, pLength): End Function
Public Function EndFilePath(ByRef pPath As String) As String: ±: EndFilePath = ø.EndFilePath(pPath): End Function
Public Function EndWith(ByRef pValue As String, ByRef pPattern As String, Optional ByVal pCompare As VbCompareMethod = vbBinaryCompare) As Boolean: ±: EndWith = ø.EndWith(pValue, pPattern, pCompare): End Function
Public Function Epsilon(ByVal a As Single, ByVal b As Single) As Boolean: ±: Epsilon = ø.Epsilon(a, b): End Function
Public Function Execute(ByVal pExeFile As String, ByVal pRunPath As String, ByRef pExitCode As Long) As String: ±: Execute = ø.Execute(pExeFile, pRunPath, pExitCode): End Function
Public Function FileTimeToDate(ByRef pFileTime As FileTime) As Date: ±: FileTimeToDate = ø.FileTimeToDate(pFileTime): End Function
Public Sub FillMemoryBGRA(ByVal pData As Long, ByVal pSize As Long, ByVal pValue As Long): ±: ø.FillMemoryBGRA pData, pSize, pValue: End Sub
Public Sub FillMemoryFloat(ByVal pData As Long, ByVal pSize As Long, ByVal pValue As Single): ±: ø.FillMemoryFloat pData, pSize, pValue: End Sub
Public Sub FillMemoryInt(ByVal pData As Long, ByVal pSize As Long, ByVal pValue As Long): ±: ø.FillMemoryInt pData, pSize, pValue: End Sub
Public Function FindNearestColor(ByRef pPal() As BGRA, ByRef pC As BGRA, Optional ByVal pAlphaLimit As Long = 128) As Long: ±: FindNearestColor = ø.FindNearestColor(pPal, pC, pAlphaLimit): End Function
Public Function FlagOff(ByVal pValue As Long, ByVal pFlag As Long) As Boolean: ±: FlagOff = ø.FlagOff(pValue, pFlag): End Function
Public Function FlagOn(ByVal pValue As Long, ByVal pFlag As Long) As Boolean: ±: FlagOn = ø.FlagOn(pValue, pFlag): End Function
Public Function Float2Int(ByVal v As Single) As Long: ±: Float2Int = ø.Float2Int(v): End Function
Public Function Floor(ByVal X As Single, Optional ByVal f As Single = 1) As Single: ±: Floor = ø.Floor(X, f): End Function
Public Function FormatByteSize(ByRef v As Currency) As String: ±: FormatByteSize = ø.FormatByteSize(v): End Function
Public Function FromSigned12(ByVal v As Long) As Long: ±: FromSigned12 = ø.FromSigned12(v): End Function
Public Function FromSigned26(ByVal v As Long) As Long: ±: FromSigned26 = ø.FromSigned26(v): End Function
Public Function GetActivePrivateWorkingSetMemory() As Long: ±: GetActivePrivateWorkingSetMemory = ø.GetActivePrivateWorkingSetMemory(): End Function
Public Function GetBetween(ByVal pText As String, Optional ByVal pStartTag As String, Optional ByVal pEndTag As String, Optional ByVal PStart As Long, Optional ByRef pEnd As Long, Optional ByVal pCompare As VbCompareMethod) As String: ±: GetBetween = ø.GetBetween(pText, pStartTag, pEndTag, PStart, pEnd, pCompare): End Function
Public Function GetBetweenCol(ByRef pData As String, ByRef pStartTag As String, ByRef pEndTag As String) As Collection: ±: Set GetBetweenCol = ø.GetBetweenCol(pData, pStartTag, pEndTag): End Function
Public Function GetCommitSizeMemory() As Long: ±: GetCommitSizeMemory = ø.GetCommitSizeMemory(): End Function
Public Function GetConfigFileName() As String: ±: GetConfigFileName = ø.GetConfigFileName(): End Function
Public Function GetControlCLSID(ByRef pProgID As String, ByRef piid As CLSID) As Boolean: ±: GetControlCLSID = ø.GetControlCLSID(pProgID, piid): End Function
Public Function GetFileExtension(ByRef pfilename As String) As String: ±: GetFileExtension = ø.GetFileExtension(pfilename): End Function
Public Function GetFilePath(ByRef pfilename As String) As String: ±: GetFilePath = ø.GetFilePath(pfilename): End Function
Public Function GetFileTitle(ByRef pfilename As String) As String: ±: GetFileTitle = ø.GetFileTitle(pfilename): End Function
Public Function GetFileTitleLong(ByRef pfilename As String) As String: ±: GetFileTitleLong = ø.GetFileTitleLong(pfilename): End Function
Public Function GetFileTitleShort(ByRef pfilename As String) As String: ±: GetFileTitleShort = ø.GetFileTitleShort(pfilename): End Function
Public Function GetFileTypeName(ByRef pfilename As String) As String: ±: GetFileTypeName = ø.GetFileTypeName(pfilename): End Function
Public Function GetMonitors() As CList: ±: Set GetMonitors = ø.GetMonitors(): End Function
Public Function GetParentDir(ByRef pPath As String, Optional ByRef pSeparator As String = "\") As String: ±: GetParentDir = ø.GetParentDir(pPath, pSeparator): End Function
Public Function GetProcAddressEx(ByVal pModule As Long, ByVal pProcName As String): ±: GetProcAddressEx = ø.GetProcAddressEx(pModule, pProcName): End Function
Public Function GetSettingEx(ByVal AppName As String, ByVal Section As String, ByVal Key As String, Optional ByVal Default As String = vbNullString) As String: ±: GetSettingEx = ø.GetSettingEx(AppName, Section, Key, Default): End Function
Public Function GetTrafficLightColor(ByVal pCurrentValue As Single, ByVal pMaxValue As Single, Optional ByVal pScale As Single = 2, Optional ByVal pReverse As Boolean = False) As Long: ±: GetTrafficLightColor = ø.GetTrafficLightColor(pCurrentValue, pMaxValue, pScale, pReverse): End Function
Public Function GoldenRatio(ByVal v As Double) As Double: ±: GoldenRatio = ø.GoldenRatio(v): End Function
Public Sub GrayShadeBGRA(ByVal pAddress As Long, ByVal pTotalBytes As Long): ±: ø.GrayShadeBGRA pAddress, pTotalBytes: End Sub
Public Function HSB2Int(ByVal pH As Single, ByVal pS As Single, ByVal pB As Single) As Long: ±: HSB2Int = ø.HSB2Int(pH, pS, pB): End Function
Public Sub HSB2RGB(ByVal pH As Single, ByVal pS As Single, ByVal pB As Single, ByRef pOut As RGBA): ±: ø.HSB2RGB pH, pS, pB, pOut: End Sub
Public Function HSL2Int(ByVal pH As Single, ByVal pS As Single, ByVal pL As Single) As Long: ±: HSL2Int = ø.HSL2Int(pH, pS, pL): End Function
Public Function HSL2Int2(ByVal pH As Single, ByVal pS As Single, ByVal pL As Single) As Long: ±: HSL2Int2 = ø.HSL2Int2(pH, pS, pL): End Function
Public Sub HSL2RGB(ByVal pH As Single, ByVal pS As Single, ByVal pL As Single, ByRef pOut As RGBA): ±: ø.HSL2RGB pH, pS, pL, pOut: End Sub
Public Sub HSL2RGB2(ByVal pH As Single, ByVal pS As Single, ByVal pL As Single, ByRef pOut As RGBA): ±: ø.HSL2RGB2 pH, pS, pL, pOut: End Sub
Public Function Hex16(ByVal pValue As Long) As String: ±: Hex16 = ø.Hex16(pValue): End Function
Public Function Hex24(ByVal pValue As Long) As String: ±: Hex24 = ø.Hex24(pValue): End Function
Public Function Hex32(ByVal pValue As Long) As String: ±: Hex32 = ø.Hex32(pValue): End Function
Public Function Hex64(ByVal pValue As Currency) As String: ±: Hex64 = ø.Hex64(pValue): End Function
Public Function Hex8(ByVal pValue As Long) As String: ±: Hex8 = ø.Hex8(pValue): End Function
Public Function Inflate64(ByteArray() As Byte, Optional ByVal UncompressedSize As Long = 1000, Optional ByVal ZIP64 As Boolean = False) As Long: ±: Inflate64 = ø.Inflate64(ByteArray, UncompressedSize, ZIP64): End Function
Public Function Int2BGRA(ByVal v As Long) As BGRA: ±: Int2BGRA = ø.Int2BGRA(v): End Function
Public Function Int2Dbl(ByVal v As Long) As Double: ±: Int2Dbl = ø.Int2Dbl(v): End Function
Public Function Int2Float(ByVal v As Long) As Single: ±: Int2Float = ø.Int2Float(v): End Function
Public Sub Int2HSB(ByVal pInt As Long, ByRef pH As Single, ByRef pS As Single, ByRef pB As Single): ±: ø.Int2HSB pInt, pH, pS, pB: End Sub
Public Sub Int2HSL(ByVal pValue As Long, ByRef pH As Single, ByRef pS As Single, ByRef pL As Single): ±: ø.Int2HSL pValue, pH, pS, pL: End Sub
Public Function Int64(ByVal pLow As Long, ByVal pHigh As Long) As Variant: ±: Int64 = ø.Int64(pLow, pHigh): End Function
Public Function IntToUInt(ByVal v As Long) As Currency: ±: IntToUInt = ø.IntToUInt(v): End Function
Public Function IsArrayEmpty(ByRef v() As Byte) As Boolean: ±: IsArrayEmpty = ø.IsArrayEmpty(v): End Function
Public Function IsDirectory(ByRef pfilename As String) As Boolean: ±: IsDirectory = ø.IsDirectory(pfilename): End Function
Public Function IsFileExist(ByRef pfilename As String) As Boolean: ±: IsFileExist = ø.IsFileExist(pfilename): End Function
Public Function IsInIDE() As Boolean: ±: IsInIDE = ø.IsInIDE(): End Function
Public Function IsIndef(ByVal v As Single) As Boolean: ±: IsIndef = ø.IsIndef(v): End Function
Public Function IsLeapYear(ByVal pYear As Long) As Boolean: ±: IsLeapYear = ø.IsLeapYear(pYear): End Function
Public Function IsLeapYearDate(ByVal pDate As Date) As Long: ±: IsLeapYearDate = ø.IsLeapYearDate(pDate): End Function
Public Function IsPow2(ByVal v As Long) As Boolean: ±: IsPow2 = ø.IsPow2(v): End Function
Public Sub LAB2RGB(ByRef pIn As COLOR_LAB, ByRef pOut As COLOR_RGB, Optional ByVal pRound As Boolean = False): ±: ø.LAB2RGB pIn, pOut, pRound: End Sub
Public Function LRotate(ByVal pValue As Long, ByVal pBits As Long) As Long: ±: LRotate = ø.LRotate(pValue, pBits): End Function
Public Function LShift(ByVal pValue As Long, ByVal pBits As Long) As Long: ±: LShift = ø.LShift(pValue, pBits): End Function
Public Function LerpD(ByVal a As Double, ByVal b As Double, ByVal c As Double) As Double: ±: LerpD = ø.LerpD(a, b, c): End Function
Public Function LerpImprecise(ByVal a As Single, ByVal b As Single, ByVal c As Single) As Single: ±: LerpImprecise = ø.LerpImprecise(a, b, c): End Function
Public Function Limit(ByRef pValue As String, ByVal pSize As Long, Optional ByRef pEllipsis As String = "") As String: ±: Limit = ø.Limit(pValue, pSize, pEllipsis): End Function
Public Function LoadPCXFromFile(ByRef pfilename As String) As CSurface: ±: Set LoadPCXFromFile = ø.LoadPCXFromFile(pfilename): End Function
Public Function LoadPCXFromStream(ByVal s As CStream) As CSurface: ±: Set LoadPCXFromStream = ø.LoadPCXFromStream(s): End Function
Public Function LoadPSDFromFile(ByRef pfilename As String) As CSurface: ±: Set LoadPSDFromFile = ø.LoadPSDFromFile(pfilename): End Function
Public Function LoadPSDFromStream(ByVal s As CStream) As CSurface: ±: Set LoadPSDFromStream = ø.LoadPSDFromStream(s): End Function
Public Function LoadTGAFromFile(ByRef pfilename As String) As CSurface: ±: Set LoadTGAFromFile = ø.LoadTGAFromFile(pfilename): End Function
Public Function LoadTGAFromStream(ByVal s As CStream) As CSurface: ±: Set LoadTGAFromStream = ø.LoadTGAFromStream(s): End Function
Public Function LogBase(ByVal vValue As Double, ByVal pBase As Double) As Double: ±: LogBase = ø.LogBase(vValue, pBase): End Function
Public Function MD5_Hash(ByRef szMessage As String) As String: ±: MD5_Hash = ø.MD5_Hash(szMessage): End Function
Public Function MagicRatio(ByVal pSrcW As Single, ByVal pSrcH As Single, ByVal pDstW As Single, ByVal pDstH As Single) As Single: ±: MagicRatio = ø.MagicRatio(pSrcW, pSrcH, pDstW, pDstH): End Function
Public Sub Mat3_Compose(ByRef pOut As D3DMATRIX2D, ByVal pTrsX As Single, ByVal pTrsY As Single, ByVal pSclX As Single, ByVal pSclY As Single, ByVal pAngle As Single): ±: ø.Mat3_Compose pOut, pTrsX, pTrsY, pSclX, pSclY, pAngle: End Sub
Public Sub Mat3_Identity(ByRef pOut As D3DMATRIX2D): ±: ø.Mat3_Identity pOut: End Sub
Public Sub Mat3_Inverse(ByRef pOut As D3DMATRIX2D, ByRef pM As D3DMATRIX2D): ±: ø.Mat3_Inverse pOut, pM: End Sub
Public Sub Mat3_Multiply(ByRef pOut As D3DMATRIX2D, ByRef pM1 As D3DMATRIX2D, ByRef pM2 As D3DMATRIX2D): ±: ø.Mat3_Multiply pOut, pM1, pM2: End Sub
Public Sub Mat3_Rotation(ByRef pOut As D3DMATRIX2D, ByVal pAngle As Single, Optional ByVal pActive As Boolean = True): ±: ø.Mat3_Rotation pOut, pAngle, pActive: End Sub
Public Sub Mat3_Scaling(ByRef pOut As D3DMATRIX2D, ByVal pX As Single, ByVal pY As Single): ±: ø.Mat3_Scaling pOut, pX, pY: End Sub
Public Sub Mat3_TransformPoint(ByRef pOut As D3DVECTOR2, ByRef pMat As D3DMATRIX2D, ByVal pX As Single, ByVal pY As Single): ±: ø.Mat3_TransformPoint pOut, pMat, pX, pY: End Sub
Public Sub Mat3_Translation(ByRef pOut As D3DMATRIX2D, ByVal pX As Single, ByVal pY As Single): ±: ø.Mat3_Translation pOut, pX, pY: End Sub
Public Sub Mat3_XForm(ByRef pOut As XFORM, ByRef pMat As D3DMATRIX2D): ±: ø.Mat3_XForm pOut, pMat: End Sub
Public Sub Mat4Compose(ByRef pOut As D3DMATRIX, ByRef pSclX As Single, ByVal pSclY As Single, ByVal pSclZ As Single, ByRef pRotX As Single, ByVal pRotY As Single, ByVal pRotZ As Single, ByRef pPosX As Single, ByVal pPosY As Single, ByVal pPosZ As Single, Optional ByVal pAxesOrder As Math4ComposeAxesOrderEnum = Math4ComposeAxesOrderEnum.AxesOrder_XYZ): ±: ø.Mat4Compose pOut, pSclX, pSclY, pSclZ, pRotX, pRotY, pRotZ, pPosX, pPosY, pPosZ, pAxesOrder: End Sub
Public Sub Mat4Compose2(ByRef pOut As D3DMATRIX, ByRef pSclX As Single, ByVal pSclY As Single, ByVal pSclZ As Single, ByRef pRot As D3DVECTOR4, ByRef pPosX As Single, ByVal pPosY As Single, ByVal pPosZ As Single): ±: ø.Mat4Compose2 pOut, pSclX, pSclY, pSclZ, pRot, pPosX, pPosY, pPosZ: End Sub
Public Sub Mat4DecomposeAxis(ByRef pXAxis As D3DVECTOR3, ByRef pYAxis As D3DVECTOR3, ByRef pZAxis As D3DVECTOR3, ByRef pIn As D3DMATRIX): ±: ø.Mat4DecomposeAxis pXAxis, pYAxis, pZAxis, pIn: End Sub
Public Sub Mat4FromEuler(ByRef pOut As D3DMATRIX, ByRef pEuler As D3DVECTOR3, ByVal pOrder As Long, ByVal pHand As Long): ±: ø.Mat4FromEuler pOut, pEuler, pOrder, pHand: End Sub
Public Sub Mat4FromFPS(ByRef pOut As D3DMATRIX, ByVal pX As Single, ByVal pY As Single, ByVal pZ As Single, ByVal pYaw As Single, ByVal pPitch As Single): ±: ø.Mat4FromFPS pOut, pX, pY, pZ, pYaw, pPitch: End Sub
Public Sub Mat4FromFPS2(ByRef pOut As D3DMATRIX, ByVal pTx As Single, ByVal pTy As Single, ByVal pTz As Single, ByVal pYaw As Single, ByVal pPitch As Single, ByVal pFPSViewEnabled As Boolean): ±: ø.Mat4FromFPS2 pOut, pTx, pTy, pTz, pYaw, pPitch, pFPSViewEnabled: End Sub
Public Sub Mat4Identity(ByRef pOut As D3DMATRIX): ±: ø.Mat4Identity pOut: End Sub
Public Sub Mat4Inverse(ByRef pOut As D3DMATRIX, ByRef Determinant As Single, m As D3DMATRIX): ±: ø.Mat4Inverse pOut, Determinant, m: End Sub
Public Function Mat4IsIdentity(ByRef pIn As D3DMATRIX) As Long: ±: Mat4IsIdentity = ø.Mat4IsIdentity(pIn): End Function
Public Sub Mat4IsometricLH(ByRef pOut As D3DMATRIX, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pZNear As Single, ByVal pZFar As Single, ByVal pScale As Single): ±: ø.Mat4IsometricLH pOut, pWidth, pHeight, pZNear, pZFar, pScale: End Sub
Public Sub Mat4IsometricRH(ByRef pOut As D3DMATRIX, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pZNear As Single, ByVal pZFar As Single, ByVal pScale As Single): ±: ø.Mat4IsometricRH pOut, pWidth, pHeight, pZNear, pZFar, pScale: End Sub
Public Sub Mat4LookAtLH(ByRef pOut As D3DMATRIX, ByRef pEye As D3DVECTOR3, ByRef pAt As D3DVECTOR3, ByRef pUp As D3DVECTOR3): ±: ø.Mat4LookAtLH pOut, pEye, pAt, pUp: End Sub
Public Sub Mat4LookAtRH(ByRef pOut As D3DMATRIX, ByRef pEye As D3DVECTOR3, ByRef pAt As D3DVECTOR3, ByRef pUp As D3DVECTOR3): ±: ø.Mat4LookAtRH pOut, pEye, pAt, pUp: End Sub
Public Sub Mat4Multiply(ByRef pOut As D3DMATRIX, ByRef pA As D3DMATRIX, ByRef pB As D3DMATRIX): ±: ø.Mat4Multiply pOut, pA, pB: End Sub
Public Sub Mat4OrthoLH(ByRef pOut As D3DMATRIX, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4OrthoLH pOut, pWidth, pHeight, pZNear, pZFar: End Sub
Public Sub Mat4OrthoOffCenterLH(ByRef pOut As D3DMATRIX, ByVal pLeft As Single, ByVal pTop As Single, ByVal pRight As Single, ByVal pBottom As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4OrthoOffCenterLH pOut, pLeft, pTop, pRight, pBottom, pZNear, pZFar: End Sub
Public Sub Mat4OrthoOffCenterRH(ByRef pOut As D3DMATRIX, ByVal pLeft As Single, ByVal pTop As Single, ByVal pRight As Single, ByVal pBottom As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4OrthoOffCenterRH pOut, pLeft, pTop, pRight, pBottom, pZNear, pZFar: End Sub
Public Sub Mat4OrthoRH(ByRef pOut As D3DMATRIX, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4OrthoRH pOut, pWidth, pHeight, pZNear, pZFar: End Sub
Public Sub Mat4OrthoRotmgLH(ByRef pOut As D3DMATRIX, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pZNear As Single, ByVal pZFar As Single, ByVal pScale As Single): ±: ø.Mat4OrthoRotmgLH pOut, pWidth, pHeight, pZNear, pZFar, pScale: End Sub
Public Sub Mat4OrthoRotmgRH(ByRef pOut As D3DMATRIX, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pZNear As Single, ByVal pZFar As Single, ByVal pScale As Single): ±: ø.Mat4OrthoRotmgRH pOut, pWidth, pHeight, pZNear, pZFar, pScale: End Sub
Public Sub Mat4PerspectiveFovLH(ByRef pOut As D3DMATRIX, ByVal pFovY As Single, ByVal pAspect As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4PerspectiveFovLH pOut, pFovY, pAspect, pZNear, pZFar: End Sub
Public Sub Mat4PerspectiveFovRH(ByRef pOut As D3DMATRIX, ByVal pFovY As Single, ByVal pAspect As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4PerspectiveFovRH pOut, pFovY, pAspect, pZNear, pZFar: End Sub
Public Sub Mat4PerspectiveOffCenterLH(ByRef pOut As D3DMATRIX, ByVal pLeft As Single, ByVal pRight As Single, ByVal pTop As Single, ByVal pBottom As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4PerspectiveOffCenterLH pOut, pLeft, pRight, pTop, pBottom, pZNear, pZFar: End Sub
Public Sub Mat4PerspectiveOffCenterRH(ByRef pOut As D3DMATRIX, ByVal pLeft As Single, ByVal pRight As Single, ByVal pTop As Single, ByVal pBottom As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4PerspectiveOffCenterRH pOut, pLeft, pRight, pTop, pBottom, pZNear, pZFar: End Sub
Public Sub Mat4Reflect(ByRef pOut As D3DMATRIX, ByRef pPlane As D3DVECTOR4): ±: ø.Mat4Reflect pOut, pPlane: End Sub
Public Sub Mat4RotationAxis(ByRef pOut As D3DMATRIX, ByRef pAxis As D3DVECTOR3, ByVal pAngle As Single): ±: ø.Mat4RotationAxis pOut, pAxis, pAngle: End Sub
Public Sub Mat4RotationQuaternion(ByRef pOut As D3DMATRIX, ByRef pQ As D3DVECTOR4): ±: ø.Mat4RotationQuaternion pOut, pQ: End Sub
Public Sub Mat4RotationX(ByRef pOut As D3DMATRIX, ByRef pAngle As Single): ±: ø.Mat4RotationX pOut, pAngle: End Sub
Public Sub Mat4RotationX2(ByRef pOut As D3DMATRIX, ByRef pAngle As Single): ±: ø.Mat4RotationX2 pOut, pAngle: End Sub
Public Sub Mat4RotationY(ByRef pOut As D3DMATRIX, ByRef pAngle As Single): ±: ø.Mat4RotationY pOut, pAngle: End Sub
Public Sub Mat4RotationY2(ByRef pOut As D3DMATRIX, ByRef pAngle As Single): ±: ø.Mat4RotationY2 pOut, pAngle: End Sub
Public Sub Mat4RotationZ(ByRef pOut As D3DMATRIX, ByRef pAngle As Single): ±: ø.Mat4RotationZ pOut, pAngle: End Sub
Public Sub Mat4RotationZ2(ByRef pOut As D3DMATRIX, ByVal pAngle As Single): ±: ø.Mat4RotationZ2 pOut, pAngle: End Sub
Public Sub Mat4Scale(ByRef pOut As D3DMATRIX, ByRef pIn As D3DMATRIX, ByVal pScale As Single): ±: ø.Mat4Scale pOut, pIn, pScale: End Sub
Public Sub Mat4Scaling(ByRef pOut As D3DMATRIX, ByRef pX As Single, ByRef pY As Single, ByRef pZ As Single): ±: ø.Mat4Scaling pOut, pX, pY, pZ: End Sub
Public Sub Mat4Shadow(ByRef pOut As D3DMATRIX, ByRef pLight As D3DVECTOR4, ByRef pPlane As D3DVECTOR4): ±: ø.Mat4Shadow pOut, pLight, pPlane: End Sub
Public Sub Mat4TBN(ByRef pOut As D3DMATRIX, ByRef pX As D3DVECTOR3, ByRef pY As D3DVECTOR3, ByRef pZ As D3DVECTOR3): ±: ø.Mat4TBN pOut, pX, pY, pZ: End Sub
Public Sub Mat4ToEuler(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DMATRIX, ByVal pOrder As Long, ByVal pHand As Long): ±: ø.Mat4ToEuler pOut, pIn, pOrder, pHand: End Sub
Public Sub Mat4ToEuler3(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DMATRIX): ±: ø.Mat4ToEuler3 pOut, pIn: End Sub
Public Sub Mat4ToMat3x3(ByRef pOut As D3DMATRIX, ByRef pIn As D3DMATRIX): ±: ø.Mat4ToMat3x3 pOut, pIn: End Sub
Public Sub Mat4Translation(ByRef pOut As D3DMATRIX, ByRef pX As Single, ByRef pY As Single, ByRef pZ As Single): ±: ø.Mat4Translation pOut, pX, pY, pZ: End Sub
Public Sub Mat4Transpose(ByRef pOut As D3DMATRIX, ByRef pIn As D3DMATRIX): ±: ø.Mat4Transpose pOut, pIn: End Sub
Public Sub Mat4Viewport(ByRef pOut As D3DMATRIX, ByVal pX As Single, ByVal pY As Single, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pZNear As Single, ByVal pZFar As Single): ±: ø.Mat4Viewport pOut, pX, pY, pWidth, pHeight, pZNear, pZFar: End Sub
Public Function Max(ByVal a As Single, ByVal b As Single) As Single: ±: Max = ø.Max(a, b): End Function
Public Function Max3(ByVal a As Single, ByVal b As Single, ByVal c As Single) As Single: ±: Max3 = ø.Max3(a, b, c): End Function
Public Function Max3I(ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long: ±: Max3I = ø.Max3I(a, b, c): End Function
Public Function MaxI(ByVal a As Long, ByVal b As Long) As Long: ±: MaxI = ø.MaxI(a, b): End Function
Public Function Min(ByVal a As Single, ByVal b As Single) As Single: ±: Min = ø.Min(a, b): End Function
Public Function Min3(ByVal a As Single, ByVal b As Single, ByVal c As Single) As Single: ±: Min3 = ø.Min3(a, b, c): End Function
Public Function Min3I(ByVal a As Long, ByVal b As Long, ByVal c As Long) As Long: ±: Min3I = ø.Min3I(a, b, c): End Function
Public Function MinI(ByVal a As Long, ByVal b As Long) As Long: ±: MinI = ø.MinI(a, b): End Function
Public Function MinMax(ByVal pIn As Single, ByVal pMin As Single, ByVal pMax As Single) As Single: ±: MinMax = ø.MinMax(pIn, pMin, pMax): End Function
Public Function Modf(ByVal v As Single, ByVal q As Single) As Single: ±: Modf = ø.Modf(v, q): End Function
Public Function Modulo(ByVal v As Long, ByVal q As Long) As Long: ±: Modulo = ø.Modulo(v, q): End Function
Public Function Modulo2(ByVal v As Long, ByVal q As Long) As Long: ±: Modulo2 = ø.Modulo2(v, q): End Function
Public Function MulDiv(ByVal pA As Single, ByVal pB As Single, ByVal pC As Single) As Single: ±: MulDiv = ø.MulDiv(pA, pB, pC): End Function
Public Function New_ASMBler() As ASMBler: ±: Set New_ASMBler = ø.New_ASMBler(): End Function
Public Function New_ASMToken() As ASMToken: ±: Set New_ASMToken = ø.New_ASMToken(): End Function
Public Function New_C3DDevice() As C3DDevice: ±: Set New_C3DDevice = ø.New_C3DDevice(): End Function
Public Function New_C3DDevice9() As C3DDevice9: ±: Set New_C3DDevice9 = ø.New_C3DDevice9(): End Function
Public Function New_C3DDeviceX() As C3DDeviceX: ±: Set New_C3DDeviceX = ø.New_C3DDeviceX(): End Function
Public Function New_C3DTexture() As C3DTexture: ±: Set New_C3DTexture = ø.New_C3DTexture(): End Function
Public Function New_CApiHook() As CApiHook: ±: Set New_CApiHook = ø.New_CApiHook(): End Function
Public Function New_CBitStream() As CBitStream: ±: Set New_CBitStream = ø.New_CBitStream(): End Function
Public Function New_CCntrlEvents() As CCntrlEvents: ±: Set New_CCntrlEvents = ø.New_CCntrlEvents(): End Function
Public Function New_CCntrlSubClass() As CCntrlSubClass: ±: Set New_CCntrlSubClass = ø.New_CCntrlSubClass(): End Function
Public Function New_CComparator() As CComparator: ±: Set New_CComparator = ø.New_CComparator(): End Function
Public Function New_CDisplayMonitor() As CDisplayMonitor: ±: Set New_CDisplayMonitor = ø.New_CDisplayMonitor(): End Function
Public Function New_CFileInfo() As CFileInfo: ±: Set New_CFileInfo = ø.New_CFileInfo(): End Function
Public Function New_CFont() As CFont: ±: Set New_CFont = ø.New_CFont(): End Function
Public Function New_CFontDialog() As CFontDialog: ±: Set New_CFontDialog = ø.New_CFontDialog(): End Function
Public Function New_CHexEditor() As CHexEditor: ±: Set New_CHexEditor = ø.New_CHexEditor(): End Function
Public Function New_CList() As CList: ±: Set New_CList = ø.New_CList(): End Function
Public Function New_CPainter() As CPainter: ±: Set New_CPainter = ø.New_CPainter(): End Function
Public Function New_CPdf() As CPdf: ±: Set New_CPdf = ø.New_CPdf(): End Function
Public Function New_CPerlinNoise() As CPerlinNoise: ±: Set New_CPerlinNoise = ø.New_CPerlinNoise(): End Function
Public Function New_CProcDelegate() As CProcDelegate: ±: Set New_CProcDelegate = ø.New_CProcDelegate(): End Function
Public Function New_CRandom() As CRandom: ±: Set New_CRandom = ø.New_CRandom(): End Function
Public Function New_CStream() As CStream: ±: Set New_CStream = ø.New_CStream(): End Function
Public Function New_CStreamFromBytes(ByRef pData() As Byte) As CStream: ±: Set New_CStreamFromBytes = ø.New_CStreamFromBytes(pData): End Function
Public Function New_CStreamFromBytes2(ByRef pData() As Byte, ByVal pOffset As Long, ByVal pLength As Long) As CStream: ±: Set New_CStreamFromBytes2 = ø.New_CStreamFromBytes2(pData, pOffset, pLength): End Function
Public Function New_CStreamFromFile(ByRef pfilename As String) As CStream: ±: Set New_CStreamFromFile = ø.New_CStreamFromFile(pfilename): End Function
Public Function New_CStreamFromSize(Optional ByVal pSize As Long = 0) As CStream: ±: Set New_CStreamFromSize = ø.New_CStreamFromSize(pSize): End Function
Public Function New_CStreamFromString(ByRef pData As String) As CStream: ±: Set New_CStreamFromString = ø.New_CStreamFromString(pData): End Function
Public Function New_CStringList() As CStringList: ±: Set New_CStringList = ø.New_CStringList(): End Function
Public Function New_CSubClass() As CSubClass: ±: Set New_CSubClass = ø.New_CSubClass(): End Function
Public Function New_CSubClassEvent() As CSubClassEvent: ±: Set New_CSubClassEvent = ø.New_CSubClassEvent(): End Function
Public Function New_CSubClassEx() As CSubClassEx: ±: Set New_CSubClassEx = ø.New_CSubClassEx(): End Function
Public Function New_CSurface() As CSurface: ±: Set New_CSurface = ø.New_CSurface(): End Function
Public Function New_CSurfaceFromBytes(ByRef pBytes() As Byte) As CSurface: ±: Set New_CSurfaceFromBytes = ø.New_CSurfaceFromBytes(pBytes): End Function
Public Function New_CSurfaceFromColor(ByVal pWidth As Long, ByVal pHeight As Long, ByVal pColor As Long) As CSurface: ±: Set New_CSurfaceFromColor = ø.New_CSurfaceFromColor(pWidth, pHeight, pColor): End Function
Public Function New_CSurfaceFromFile(ByRef pfilename As String) As CSurface: ±: Set New_CSurfaceFromFile = ø.New_CSurfaceFromFile(pfilename): End Function
Public Function New_CSurfaceFromSize(ByVal pWidth As Long, ByVal pHeight As Long) As CSurface: ±: Set New_CSurfaceFromSize = ø.New_CSurfaceFromSize(pWidth, pHeight): End Function
Public Function New_CSurfaceFromStream(ByVal pSream As CStream) As CSurface: ±: Set New_CSurfaceFromStream = ø.New_CSurfaceFromStream(pSream): End Function
Public Function New_CSurfaceFromSurface(ByVal pSurface As CSurface) As CSurface: ±: Set New_CSurfaceFromSurface = ø.New_CSurfaceFromSurface(pSurface): End Function
Public Function New_CThemeUI() As CThemeUI: ±: Set New_CThemeUI = ø.New_CThemeUI(): End Function
Public Function New_CTimer() As CTimer: ±: Set New_CTimer = ø.New_CTimer(): End Function
Public Function New_CTinyConfig() As CTinyConfig: ±: Set New_CTinyConfig = ø.New_CTinyConfig(): End Function
Public Function New_CTinyEcho() As CTinyEcho: ±: Set New_CTinyEcho = ø.New_CTinyEcho(): End Function
Public Function New_CTinyWebBoundary() As CTinyWebBoundary: ±: Set New_CTinyWebBoundary = ø.New_CTinyWebBoundary(): End Function
Public Function New_CTinyWebBuffer() As CTinyWebBuffer: ±: Set New_CTinyWebBuffer = ø.New_CTinyWebBuffer(): End Function
Public Function New_CTinyWebClient() As CTinyWebClient: ±: Set New_CTinyWebClient = ø.New_CTinyWebClient(): End Function
Public Function New_CTinyWebContext() As CTinyWebContext: ±: Set New_CTinyWebContext = ø.New_CTinyWebContext(): End Function
Public Function New_CTinyWebFileComparator() As CTinyWebFileComparator: ±: Set New_CTinyWebFileComparator = ø.New_CTinyWebFileComparator(): End Function
Public Function New_CTinyWebKeyValue() As CTinyWebKeyValue: ±: Set New_CTinyWebKeyValue = ø.New_CTinyWebKeyValue(): End Function
Public Function New_CTinyWebKeyValueList() As CTinyWebKeyValueList: ±: Set New_CTinyWebKeyValueList = ø.New_CTinyWebKeyValueList(): End Function
Public Function New_CTinyWebRequest() As CTinyWebRequest: ±: Set New_CTinyWebRequest = ø.New_CTinyWebRequest(): End Function
Public Function New_CTinyWebResponse() As CTinyWebResponse: ±: Set New_CTinyWebResponse = ø.New_CTinyWebResponse(): End Function
Public Function New_CTinyWebServer() As CTinyWebServer: ±: Set New_CTinyWebServer = ø.New_CTinyWebServer(): End Function
Public Function New_CWeakRef() As CWeakRef: ±: Set New_CWeakRef = ø.New_CWeakRef(): End Function
Public Function New_CWndEvents() As CWndEvents: ±: Set New_CWndEvents = ø.New_CWndEvents(): End Function
Public Function New_CWndFullScrn() As CWndFullScrn: ±: Set New_CWndFullScrn = ø.New_CWndFullScrn(): End Function
Public Function New_CWndHook() As CWndHook: ±: Set New_CWndHook = ø.New_CWndHook(): End Function
Public Function New_CommonDialog() As CommonDialog: ±: Set New_CommonDialog = ø.New_CommonDialog(): End Function
Public Function New_GdiBrush() As GdiBrush: ±: Set New_GdiBrush = ø.New_GdiBrush(): End Function
Public Function New_GdiColorMatrix() As GdiColorMatrix: ±: Set New_GdiColorMatrix = ø.New_GdiColorMatrix(): End Function
Public Function New_GdiFont() As GdiFont: ±: Set New_GdiFont = ø.New_GdiFont(): End Function
Public Function New_GdiFontFamilly() As GdiFontFamilly: ±: Set New_GdiFontFamilly = ø.New_GdiFontFamilly(): End Function
Public Function New_GdiGraphics() As GdiGraphics: ±: Set New_GdiGraphics = ø.New_GdiGraphics(): End Function
Public Function New_GdiImage() As GdiImage: ±: Set New_GdiImage = ø.New_GdiImage(): End Function
Public Function New_GdiImageAttributes() As GdiImageAttributes: ±: Set New_GdiImageAttributes = ø.New_GdiImageAttributes(): End Function
Public Function New_GdiMatrix() As GdiMatrix: ±: Set New_GdiMatrix = ø.New_GdiMatrix(): End Function
Public Function New_GdiPen() As GdiPen: ±: Set New_GdiPen = ø.New_GdiPen(): End Function
Public Function New_JsonObject() As JsonObject: ±: Set New_JsonObject = ø.New_JsonObject(): End Function
Public Function New_PSDFile() As PSDFile: ±: Set New_PSDFile = ø.New_PSDFile(): End Function
Public Function New_QRCode() As QRCode: ±: Set New_QRCode = ø.New_QRCode(): End Function
Public Function New_StringBuilder() As StringBuilder: ±: Set New_StringBuilder = ø.New_StringBuilder(): End Function
Public Function New_StringBuilder2() As StringBuilder2: ±: Set New_StringBuilder2 = ø.New_StringBuilder2(): End Function
Public Function New_UCBase() As UCBase: ±: Set New_UCBase = ø.New_UCBase(): End Function
Public Function New_UCButton() As UCButton: ±: Set New_UCButton = ø.New_UCButton(): End Function
Public Function New_UCEmbed() As UCEmbed: ±: Set New_UCEmbed = ø.New_UCEmbed(): End Function
Public Function New_UCImgViewer() As UCImgViewer: ±: Set New_UCImgViewer = ø.New_UCImgViewer(): End Function
Public Function New_UCLabel() As UCLabel: ±: Set New_UCLabel = ø.New_UCLabel(): End Function
Public Function New_UCListBox() As UCListBox: ±: Set New_UCListBox = ø.New_UCListBox(): End Function
Public Function New_UCProgressBar() As UCProgressBar: ±: Set New_UCProgressBar = ø.New_UCProgressBar(): End Function
Public Function New_UCPropertyBox() As UCPropertyBox: ±: Set New_UCPropertyBox = ø.New_UCPropertyBox(): End Function
Public Function New_UCPropertyBoxItem() As UCPropertyBoxItem: ±: Set New_UCPropertyBoxItem = ø.New_UCPropertyBoxItem(): End Function
Public Function New_UCScrollbar() As UCScrollbar: ±: Set New_UCScrollbar = ø.New_UCScrollbar(): End Function
Public Function New_UCTemplate() As UCTemplate: ±: Set New_UCTemplate = ø.New_UCTemplate(): End Function
Public Function New_UCTerminal() As UCTerminal: ±: Set New_UCTerminal = ø.New_UCTerminal(): End Function
Public Function New_UCTheme() As UCTheme: ±: Set New_UCTheme = ø.New_UCTheme(): End Function
Public Function New_UCTinyGraph() As UCTinyGraph: ±: Set New_UCTinyGraph = ø.New_UCTinyGraph(): End Function
Public Function New_UCTreeView() As UCTreeView: ±: Set New_UCTreeView = ø.New_UCTreeView(): End Function
Public Function New_UCTreeView_Item() As UCTreeView_Item: ±: Set New_UCTreeView_Item = ø.New_UCTreeView_Item(): End Function
Public Function New_UCTreeView_ItemList() As UCTreeView_ItemList: ±: Set New_UCTreeView_ItemList = ø.New_UCTreeView_ItemList(): End Function
Public Function New_Winsock() As Winsock: ±: Set New_Winsock = ø.New_Winsock(): End Function
Public Function New_frmColorPicker() As Object: ±: Set New_frmColorPicker = ø.New_frmColorPicker(): End Function
Public Function New_frmTooltip() As Object: ±: Set New_frmTooltip = ø.New_frmTooltip(): End Function
Public Function NormalizeAngle180(ByVal pAngle As Single) As Single: ±: NormalizeAngle180 = ø.NormalizeAngle180(pAngle): End Function
Public Function NormalizeAngle360(ByVal pAngle As Single) As Single: ±: NormalizeAngle360 = ø.NormalizeAngle360(pAngle): End Function
Public Function NoteFrequence(ByVal pNote As Long, ByVal pOctave As Long) As Long: ±: NoteFrequence = ø.NoteFrequence(pNote, pOctave): End Function
Public Function NumDigits(ByVal pValue As Long, Optional ByVal pBaseN As Long = 10) As Long: ±: NumDigits = ø.NumDigits(pValue, pBaseN): End Function
Public Function OleColorToInt(ByVal v As Long) As Long: ±: OleColorToInt = ø.OleColorToInt(v): End Function
Public Function OneLineDecode(ByRef v As String) As String: ±: OneLineDecode = ø.OneLineDecode(v): End Function
Public Function OneLineEncode(ByRef v As String) As String: ±: OneLineEncode = ø.OneLineEncode(v): End Function
Public Function PCase(ByVal pValue As String) As String: ±: PCase = ø.PCase(pValue): End Function
Public Function Pad2(ByVal pValue As Long) As Long: ±: Pad2 = ø.Pad2(pValue): End Function
Public Function Pad4(ByVal pValue As Long) As Long: ±: Pad4 = ø.Pad4(pValue): End Function
Public Function PadLeft(ByRef pValue As String, ByVal pSize As Long, Optional ByRef pChar As String = " ") As String: ±: PadLeft = ø.PadLeft(pValue, pSize, pChar): End Function
Public Function PadRight(ByRef pValue As String, ByVal pSize As Long, Optional ByRef pChar As String = " ") As String: ±: PadRight = ø.PadRight(pValue, pSize, pChar): End Function
Public Function PaddedWidth(ByVal pBitCount As Long, ByVal pWidth As Long) As Long: ±: PaddedWidth = ø.PaddedWidth(pBitCount, pWidth): End Function
Public Function PlaneDot(ByRef pA As D3DVECTOR4, ByRef pB As D3DVECTOR4) As Single: ±: PlaneDot = ø.PlaneDot(pA, pB): End Function
Public Function PlaneDotCoord(ByRef pPlane As D3DVECTOR4, ByRef pVec As D3DVECTOR3) As Single: ±: PlaneDotCoord = ø.PlaneDotCoord(pPlane, pVec): End Function
Public Function PlaneDotNormal(ByRef pPlane As D3DVECTOR4, ByRef pVec As D3DVECTOR3) As Single: ±: PlaneDotNormal = ø.PlaneDotNormal(pPlane, pVec): End Function
Public Sub PlaneFrom2Points(ByRef pOut As D3DVECTOR4, ByRef pP1 As D3DVECTOR3, ByRef pP2 As D3DVECTOR3): ±: ø.PlaneFrom2Points pOut, pP1, pP2: End Sub
Public Sub PlaneFromPointNormal(ByRef pOut As D3DVECTOR4, ByRef pPoint As D3DVECTOR3, ByRef pDir As D3DVECTOR3): ±: ø.PlaneFromPointNormal pOut, pPoint, pDir: End Sub
Public Sub PlaneFromPoints(ByRef pOut As D3DVECTOR4, ByRef pP1 As D3DVECTOR3, ByRef pP2 As D3DVECTOR3, ByRef pP3 As D3DVECTOR3): ±: ø.PlaneFromPoints pOut, pP1, pP2, pP3: End Sub
Public Function PlaneIntersectLine(VOut As D3DVECTOR3, P As D3DVECTOR4, V1 As D3DVECTOR3, V2 As D3DVECTOR3) As Long: ±: PlaneIntersectLine = ø.PlaneIntersectLine(VOut, P, V1, V2): End Function
Public Sub PlaneNormalize(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4): ±: ø.PlaneNormalize pOut, pIn: End Sub
Public Sub PlaneTransform(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4, ByRef pMat As D3DMATRIX): ±: ø.PlaneTransform pOut, pIn, pMat: End Sub
Public Function PointInRect(ByVal pX As Single, ByVal pY As Single, ByRef pRect As RECT) As Boolean: ±: PointInRect = ø.PointInRect(pX, pY, pRect): End Function
Public Function Pow(ByVal a As Long, ByVal b As Long) As Long: ±: Pow = ø.Pow(a, b): End Function
Public Function Pow2(ByVal v As Long) As Long: ±: Pow2 = ø.Pow2(v): End Function
Public Function PowD(ByVal a As Double, ByVal b As Double) As Double: ±: PowD = ø.PowD(a, b): End Function
Public Function PowF(ByVal a As Single, ByVal b As Single) As Single: ±: PowF = ø.PowF(a, b): End Function
Public Sub QuatCompose(ByRef pOut As D3DVECTOR4, ByVal pRotX As Single, ByVal pRotY As Single, ByVal pRotZ As Single, Optional ByVal pAxesOrder As Math4ComposeAxesOrderEnum): ±: ø.QuatCompose pOut, pRotX, pRotY, pRotZ, pAxesOrder: End Sub
Public Sub QuatFromBetweenVectors(ByRef pOut As D3DVECTOR4, ByRef pA As D3DVECTOR3, ByRef pB As D3DVECTOR3): ±: ø.QuatFromBetweenVectors pOut, pA, pB: End Sub
Public Sub QuatFromEuler(ByRef pOut As D3DVECTOR4, ByRef pEuler As D3DVECTOR3, ByVal pOrder As Long, ByVal pHand As Long): ±: ø.QuatFromEuler pOut, pEuler, pOrder, pHand: End Sub
Public Sub QuatFromMatrix(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DMATRIX): ±: ø.QuatFromMatrix pOut, pIn: End Sub
Public Sub QuatFromMatrix2(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DMATRIX): ±: ø.QuatFromMatrix2 pOut, pIn: End Sub
Public Sub QuatFromYawPitchRoll(ByRef pOut As D3DVECTOR4, ByRef pEuler As D3DVECTOR3): ±: ø.QuatFromYawPitchRoll pOut, pEuler: End Sub
Public Sub QuatIdentity(ByRef pOut As D3DVECTOR4): ±: ø.QuatIdentity pOut: End Sub
Public Sub QuatInverse(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4): ±: ø.QuatInverse pOut, pIn: End Sub
Public Sub QuatLookAt(ByRef pOut As D3DVECTOR4, pEye As D3DVECTOR3, ByRef pAt As D3DVECTOR3): ±: ø.QuatLookAt pOut, pEye, pAt: End Sub
Public Sub QuatMultiply(ByRef pOut As D3DVECTOR4, ByRef pA As D3DVECTOR4, ByRef pB As D3DVECTOR4): ±: ø.QuatMultiply pOut, pA, pB: End Sub
Public Sub QuatNormalize(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4): ±: ø.QuatNormalize pOut, pIn: End Sub
Public Sub QuatOne(ByRef pOut As D3DVECTOR4): ±: ø.QuatOne pOut: End Sub
Public Sub QuatRotationAxis(ByRef pOut As D3DVECTOR4, ByRef pAxis As D3DVECTOR3, ByVal pAngle As Single): ±: ø.QuatRotationAxis pOut, pAxis, pAngle: End Sub
Public Sub QuatRotationAxis2(ByRef pOut As D3DVECTOR4, ByRef pX As Single, ByVal pY As Single, ByVal pZ As Single, ByVal pAngle As Single): ±: ø.QuatRotationAxis2 pOut, pX, pY, pZ, pAngle: End Sub
Public Sub QuatToAxisAngle(q As D3DVECTOR4, vAxis As D3DVECTOR3, ByRef pAngle As Single): ±: ø.QuatToAxisAngle q, vAxis, pAngle: End Sub
Public Sub QuatToEuler(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR4, ByVal pOrder As Long, ByVal pHand As Long): ±: ø.QuatToEuler pOut, pIn, pOrder, pHand: End Sub
Public Sub QuatToEuler2(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR4): ±: ø.QuatToEuler2 pOut, pIn: End Sub
Public Sub QuatToMatrix(ByRef pOut As D3DMATRIX, ByRef pIn As D3DVECTOR4): ±: ø.QuatToMatrix pOut, pIn: End Sub
Public Sub QuatToMatrix2(ByRef pOut As D3DMATRIX, ByRef pIn As D3DVECTOR4): ±: ø.QuatToMatrix2 pOut, pIn: End Sub
Public Sub QuatTransform(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4, ByRef pMat As D3DMATRIX): ±: ø.QuatTransform pOut, pIn, pMat: End Sub
Public Function Quote(ByRef v As String) As String: ±: Quote = ø.Quote(v): End Function
Public Function RC4Cypher(ByRef pData As String, ByRef pKey As String) As String: ±: RC4Cypher = ø.RC4Cypher(pData, pKey): End Function
Public Sub RGB2HSL(ByRef pIn As RGBA, ByRef pH As Single, ByRef pS As Single, ByRef pL As Single): ±: ø.RGB2HSL pIn, pH, pS, pL: End Sub
Public Sub RGB2LAB(ByRef pIn As BGRA, ByRef pOut As COLOR_LAB, Optional ByVal pRound As Boolean = False): ±: ø.RGB2LAB pIn, pOut, pRound: End Sub
Public Function RGBA(ByVal vR As Byte, ByVal vG As Byte, ByVal vB As Byte, ByVal vA As Byte) As Long: ±: RGBA = ø.RGBA(vR, vG, vB, vA): End Function
Public Function RGBA2BGRA(ByVal v As Long) As Long: ±: RGBA2BGRA = ø.RGBA2BGRA(v): End Function
Public Function RRotate(ByVal pValue As Long, ByVal pBits As Long) As Long: ±: RRotate = ø.RRotate(pValue, pBits): End Function
Public Function RShift(ByVal pValue As Long, ByVal pBits As Long) As Long: ±: RShift = ø.RShift(pValue, pBits): End Function
Public Function RandomString(ByVal pLength As Long, Optional ByVal pSeed As Long = -1) As String: ±: RandomString = ø.RandomString(pLength, pSeed): End Function
Public Function Ratio(ByVal a As Single, ByVal b As Single) As Single: ±: Ratio = ø.Ratio(a, b): End Function
Public Function RayIntersectPlane(ByRef pOut As D3DVECTOR3, ByRef Plane As D3DVECTOR4, ByRef PStart As D3DVECTOR3, ByRef vDir As D3DVECTOR3) As Boolean: ±: RayIntersectPlane = ø.RayIntersectPlane(pOut, Plane, PStart, vDir): End Function
Public Function RayIntersectSquare(ByRef pOut As D3DVECTOR3, ByRef pR1 As D3DVECTOR3, ByRef pR2 As D3DVECTOR3, ByRef pS1 As D3DVECTOR3, ByRef pS2 As D3DVECTOR3, ByRef pS3 As D3DVECTOR3) As Boolean: ±: RayIntersectSquare = ø.RayIntersectSquare(pOut, pR1, pR2, pS1, pS2, pS3): End Function
Public Function RayTriangleIntersect(ByVal pCulling As Boolean, ByRef pOrig As D3DVECTOR3, ByRef pDir As D3DVECTOR3, ByRef pA As D3DVECTOR3, ByRef pB As D3DVECTOR3, ByRef pC As D3DVECTOR3, ByRef pHit As D3DVECTOR3) As Boolean: ±: RayTriangleIntersect = ø.RayTriangleIntersect(pCulling, pOrig, pDir, pA, pB, pC, pHit): End Function
Public Function ReadConfigValue(ByVal Section As String, ByVal Key As String, Optional ByVal Default As String = vbNullString) As String: ±: ReadConfigValue = ø.ReadConfigValue(Section, Key, Default): End Function
Public Function ReadFileBytes(ByRef pfilename As String, Optional ByVal pFileNum As Long = 1) As Byte(): ±: ReadFileBytes = ø.ReadFileBytes(pfilename, pFileNum): End Function
Public Function ReadFileString(ByRef pfilename As String, Optional ByVal pFileNum As Long = 1) As String: ±: ReadFileString = ø.ReadFileString(pfilename, pFileNum): End Function
Public Function ReadFileStringUTF8(ByRef pfilename As String, Optional ByVal pFileNum As Long = 1) As String: ±: ReadFileStringUTF8 = ø.ReadFileStringUTF8(pfilename, pFileNum): End Function
Public Function ReadFileStringW(ByRef pfilename As String, Optional ByVal pFileNum As Long = 1) As String: ±: ReadFileStringW = ø.ReadFileStringW(pfilename, pFileNum): End Function
Public Function ReadMemByte(ByRef pOfs As Long) As Byte: ±: ReadMemByte = ø.ReadMemByte(pOfs): End Function
Public Function ReadMemInt(ByRef pOfs As Long) As Long: ±: ReadMemInt = ø.ReadMemInt(pOfs): End Function
Public Function ReadMemIntArray(ByRef pOfs As Long, ByVal pLength As Long) As Long(): ±: ReadMemIntArray = ø.ReadMemIntArray(pOfs, pLength): End Function
Public Function ReadMemShort(ByRef pOfs As Long) As Integer: ±: ReadMemShort = ø.ReadMemShort(pOfs): End Function
Public Function ReadMemShortArray(ByRef pOfs As Long, ByVal pLength As Long) As Integer(): ±: ReadMemShortArray = ø.ReadMemShortArray(pOfs, pLength): End Function
Public Function ReadMemStringZ(ByRef pOfs As Long) As String: ±: ReadMemStringZ = ø.ReadMemStringZ(pOfs): End Function
Public Sub ReadMemVoid(ByVal pDest As Long, ByRef pOfs As Long, ByVal pLength As Long): ±: ø.ReadMemVoid pDest, pOfs, pLength: End Sub
Public Sub ResizeWindow(ByVal pForm As IUnknown, ByVal pWidth As Long, ByVal pHeight As Long): ±: ø.ResizeWindow pForm, pWidth, pHeight: End Sub
Public Function ReverseFloat(ByVal v As Single) As Single: ±: ReverseFloat = ø.ReverseFloat(v): End Function
Public Function ReverseInt32(ByVal v As Long) As Long: ±: ReverseInt32 = ø.ReverseInt32(v): End Function
Public Function ReverseInt64(ByVal v As Currency) As Currency: ±: ReverseInt64 = ø.ReverseInt64(v): End Function
Public Function ReverseShort(ByVal v As Integer) As Integer: ±: ReverseShort = ø.ReverseShort(v): End Function
Public Function SByteToByte(ByVal v As Long) As Byte: ±: SByteToByte = ø.SByteToByte(v): End Function
Public Function SHA1_Hash(ByVal message As String, Optional ByRef keydata As String) As String: ±: SHA1_Hash = ø.SHA1_Hash(message, keydata): End Function
Public Function SHA256_Hash(ByRef sMessage As String) As String: ±: SHA256_Hash = ø.SHA256_Hash(sMessage): End Function
Public Sub SaveSettingEx(ByVal AppName As String, ByVal Section As String, ByVal Key As String, ByVal Setting As String): ±: ø.SaveSettingEx AppName, Section, Key, Setting: End Sub
Public Function SendDbgWndMsg(ByVal e As Default, ByVal pParam As Long) As Long: ±: SendDbgWndMsg = ø.SendDbgWndMsg(e, pParam): End Function
Public Sub SetConfigFileName(ByRef v As String): ±: ø.SetConfigFileName v: End Sub
Public Sub SetProcAddress(ByVal pSrc As Long, ByVal pNew As Long): ±: ø.SetProcAddress pSrc, pNew: End Sub
Public Function SetWindowDarkTheme(ByVal phWnd As Long, Optional ByVal pEnabled As Boolean = True, Optional ByVal pRedraw As Boolean = True) As Boolean: ±: SetWindowDarkTheme = ø.SetWindowDarkTheme(phWnd, pEnabled, pRedraw): End Function
Public Sub SetWindowProgressTab(ByVal phWnd As Long, ByVal pValue As Long, ByVal pTotal As Long): ±: ø.SetWindowProgressTab phWnd, pValue, pTotal: End Sub
Public Function ShortToUShort(ByVal v As Integer) As Long: ±: ShortToUShort = ø.ShortToUShort(v): End Function
Public Function Signed12(ByVal v As Long) As Long: ±: Signed12 = ø.Signed12(v): End Function
Public Function Signed26(ByVal v As Long) As Long: ±: Signed26 = ø.Signed26(v): End Function
Public Function Snap(ByVal pOriginal As Single, ByVal numerator As Single, ByVal denominator As Single) As Single: ±: Snap = ø.Snap(pOriginal, numerator, denominator): End Function
Public Function SoundGenerate(Optional ByVal pNote As Long = 0, Optional ByVal pOctave As Long = 3, Optional ByVal pDuration As Single = 0.5, Optional ByVal pVolume As Single = 0.8, Optional ByVal pFrequency As Long = 11000, Optional ByVal pPlay As Boolean = False) As CStream: ±: Set SoundGenerate = ø.SoundGenerate(pNote, pOctave, pDuration, pVolume, pFrequency, pPlay): End Function
Public Function StampToDate(ByVal pValue As Long) As Date: ±: StampToDate = ø.StampToDate(pValue): End Function
Public Function StartWith(ByRef pValue As String, ByRef pPattern As String, Optional ByVal pCompare As VbCompareMethod = vbBinaryCompare) As Boolean: ±: StartWith = ø.StartWith(pValue, pPattern, pCompare): End Function
Public Function Stride(ByVal pBitCount As Long, ByVal pWidth As Long) As Long: ±: Stride = ø.Stride(pBitCount, pWidth): End Function
Public Function StringFromArray(ByRef v() As Byte) As String: ±: StringFromArray = ø.StringFromArray(v): End Function
Public Function StringFromCLSID(ByRef v As CLSID) As String: ±: StringFromCLSID = ø.StringFromCLSID(v): End Function
Public Function StringFromCLSID2(ByRef v As String) As String: ±: StringFromCLSID2 = ø.StringFromCLSID2(v): End Function
Public Function StringFromCLSID3(ByRef v() As Byte) As String: ±: StringFromCLSID3 = ø.StringFromCLSID3(v): End Function
Public Function StringFromPtr(ByVal pPtr As Long) As String: ±: StringFromPtr = ø.StringFromPtr(pPtr): End Function
Public Function StringFromPtrW(ByVal pPtr As Long) As String: ±: StringFromPtrW = ø.StringFromPtrW(pPtr): End Function
Public Sub SwapI(ByRef pA As Long, ByRef pB As Long): ±: ø.SwapI pA, pB: End Sub
Public Function TimeToDos(ByVal pValue As Date) As Integer: ±: TimeToDos = ø.TimeToDos(pValue): End Function
Public Function UIntAdd(ByVal pA As Long, ByVal pB As Long) As Long: ±: UIntAdd = ø.UIntAdd(pA, pB): End Function
Public Function UIntSub(ByVal pA As Long, ByVal pB As Long) As Long: ±: UIntSub = ø.UIntSub(pA, pB): End Function
Public Function UIntToInt(ByVal v As Currency) As Long: ±: UIntToInt = ø.UIntToInt(v): End Function
Public Function URLDecode(ByRef Text As String) As String: ±: URLDecode = ø.URLDecode(Text): End Function
Public Function URLEncode(ByRef Text As String) As String: ±: URLEncode = ø.URLEncode(Text): End Function
Public Function URLEncodeDir(ByRef v As String) As String: ±: URLEncodeDir = ø.URLEncodeDir(v): End Function
Public Function UShortToShort(ByVal v As Long) As Integer: ±: UShortToShort = ø.UShortToShort(v): End Function
Public Function UTF8ToVB(ByRef b() As Byte) As String: ±: UTF8ToVB = ø.UTF8ToVB(b): End Function
Public Function UnBracket(ByRef v As String) As String: ±: UnBracket = ø.UnBracket(v): End Function
Public Function UnQuote(ByRef v As String) As String: ±: UnQuote = ø.UnQuote(v): End Function
Public Function UnsignedLongToSigned(ByVal pValue As Double) As Long: ±: UnsignedLongToSigned = ø.UnsignedLongToSigned(pValue): End Function
Public Function UnwrapStr(ByRef pValue As String, Optional ByRef pBegin As String = "[", Optional ByVal pEnd As String = "]") As String: ±: UnwrapStr = ø.UnwrapStr(pValue, pBegin, pEnd): End Function
Public Function VBToUTF8(ByRef v As String) As Byte(): ±: VBToUTF8 = ø.VBToUTF8(v): End Function
Public Function VbeBridge() As Object: ±: Set VbeBridge = ø.VbeBridge(): End Function
Public Function VbeObjFromPtr(ByVal v As Long) As Object: ±: Set VbeObjFromPtr = ø.VbeObjFromPtr(v): End Function
Public Function VbeSendMessage(ByVal a As Long, ByVal b As Long) As Long: ±: VbeSendMessage = ø.VbeSendMessage(a, b): End Function
Public Sub Vec2(ByRef pOut As D3DVECTOR2, ByVal pX As Single, ByVal pY As Single): ±: ø.Vec2 pOut, pX, pY: End Sub
Public Sub Vec2Add(ByRef pOut As D3DVECTOR2, ByRef pA As D3DVECTOR2, ByRef pB As D3DVECTOR2): ±: ø.Vec2Add pOut, pA, pB: End Sub
Public Sub Vec2Direction(ByRef pOut As D3DVECTOR2, ByRef pA As D3DVECTOR2, ByRef pB As D3DVECTOR2): ±: ø.Vec2Direction pOut, pA, pB: End Sub
Public Sub Vec2Divide(ByRef pOut As D3DVECTOR2, ByRef pIn As D3DVECTOR2, ByVal pScale As Single): ±: ø.Vec2Divide pOut, pIn, pScale: End Sub
Public Function Vec2Length(ByRef pIn As D3DVECTOR2) As Single: ±: Vec2Length = ø.Vec2Length(pIn): End Function
Public Sub Vec2Negate(ByRef pOut As D3DVECTOR2, ByRef pIn As D3DVECTOR2): ±: ø.Vec2Negate pOut, pIn: End Sub
Public Sub Vec2Scale(ByRef pOut As D3DVECTOR2, ByRef pIn As D3DVECTOR2, ByVal pScale As Single): ±: ø.Vec2Scale pOut, pIn, pScale: End Sub
Public Sub Vec2Subtract(ByRef pOut As D3DVECTOR2, ByRef pA As D3DVECTOR2, ByRef pB As D3DVECTOR2): ±: ø.Vec2Subtract pOut, pA, pB: End Sub
Public Function Vec2_(ByVal pX As Single, ByVal pY As Single) As D3DVECTOR2: ±: Vec2_ = ø.Vec2_(pX, pY): End Function
Public Sub Vec3(ByRef pOut As D3DVECTOR3, ByVal pX As Single, ByVal pY As Single, ByVal pZ As Single): ±: ø.Vec3 pOut, pX, pY, pZ: End Sub
Public Sub Vec3Add(ByRef pOut As D3DVECTOR3, ByRef pA As D3DVECTOR3, ByRef pB As D3DVECTOR3): ±: ø.Vec3Add pOut, pA, pB: End Sub
Public Sub Vec3Cross(ByRef pOut As D3DVECTOR3, ByRef pA As D3DVECTOR3, ByRef pB As D3DVECTOR3): ±: ø.Vec3Cross pOut, pA, pB: End Sub
Public Sub Vec3Divide(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3, ByVal pScale As Single): ±: ø.Vec3Divide pOut, pIn, pScale: End Sub
Public Function Vec3Dot(ByRef pA As D3DVECTOR3, ByRef pB As D3DVECTOR3) As Single: ±: Vec3Dot = ø.Vec3Dot(pA, pB): End Function
Public Function Vec3DotXYZ(ByRef pIn As D3DVECTOR3, ByVal pX As Single, ByVal pY As Single, ByVal pZ As Single) As Single: ±: Vec3DotXYZ = ø.Vec3DotXYZ(pIn, pX, pY, pZ): End Function
Public Function Vec3Length(ByRef pIn As D3DVECTOR3) As Single: ±: Vec3Length = ø.Vec3Length(pIn): End Function
Public Sub Vec3Negate(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3): ±: ø.Vec3Negate pOut, pIn: End Sub
Public Sub Vec3Normalize(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3): ±: ø.Vec3Normalize pOut, pIn: End Sub
Public Sub Vec3Normalize2(ByRef pInOut As D3DVECTOR3): ±: ø.Vec3Normalize2 pInOut: End Sub
Public Sub Vec3NormalizeAngle180(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3): ±: ø.Vec3NormalizeAngle180 pOut, pIn: End Sub
Public Sub Vec3NormalizeAngle360(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3): ±: ø.Vec3NormalizeAngle360 pOut, pIn: End Sub
Public Sub Vec3Reflect(ByRef pOut As D3DVECTOR3, ByRef pIncident As D3DVECTOR3, ByRef pNormal As D3DVECTOR3): ±: ø.Vec3Reflect pOut, pIncident, pNormal: End Sub
Public Sub Vec3Scale(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3, ByVal pScale As Single): ±: ø.Vec3Scale pOut, pIn, pScale: End Sub
Public Sub Vec3Subtract(ByRef pOut As D3DVECTOR3, ByRef pA As D3DVECTOR3, ByRef pB As D3DVECTOR3): ±: ø.Vec3Subtract pOut, pA, pB: End Sub
Public Function Vec3Trackball(ByRef pOut As D3DVECTOR3, ByVal pX As Single, ByVal pY As Single, ByVal pWidth As Single, ByVal pHeight As Single, ByVal pRadius As Single) As D3DVECTOR3: ±: Vec3Trackball = ø.Vec3Trackball(pOut, pX, pY, pWidth, pHeight, pRadius): End Function
Public Sub Vec3Transform(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR3, ByRef pMat As D3DMATRIX): ±: ø.Vec3Transform pOut, pIn, pMat: End Sub
Public Sub Vec3Transform3(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3, ByRef pMat As D3DMATRIX): ±: ø.Vec3Transform3 pOut, pIn, pMat: End Sub
Public Sub Vec3Transform3x3(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3, ByRef pMat As D3DMATRIX): ±: ø.Vec3Transform3x3 pOut, pIn, pMat: End Sub
Public Sub Vec3Unproject2(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR3, ByRef pProjection As D3DMATRIX, ByRef pView As D3DMATRIX, ByRef pViewport As D3DMATRIX): ±: ø.Vec3Unproject2 pOut, pIn, pProjection, pView, pViewport: End Sub
Public Function Vec3_(ByVal pX As Single, ByVal pY As Single, ByVal pZ As Single) As D3DVECTOR3: ±: Vec3_ = ø.Vec3_(pX, pY, pZ): End Function
Public Sub Vec4(ByRef pOut As D3DVECTOR4, ByVal pX As Single, ByVal pY As Single, ByVal pZ As Single, ByVal pW As Single): ±: ø.Vec4 pOut, pX, pY, pZ, pW: End Sub
Public Sub Vec4Add(ByRef pOut As D3DVECTOR4, ByRef pA As D3DVECTOR4, ByRef pB As D3DVECTOR4): ±: ø.Vec4Add pOut, pA, pB: End Sub
Public Sub Vec4Divide(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4, ByVal pScale As Single): ±: ø.Vec4Divide pOut, pIn, pScale: End Sub
Public Sub Vec4Negate(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4): ±: ø.Vec4Negate pOut, pIn: End Sub
Public Sub Vec4Scale(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4, ByVal pScale As Single): ±: ø.Vec4Scale pOut, pIn, pScale: End Sub
Public Sub Vec4Subtract(ByRef pOut As D3DVECTOR4, ByRef pA As D3DVECTOR4, ByRef pB As D3DVECTOR4): ±: ø.Vec4Subtract pOut, pA, pB: End Sub
Public Sub Vec4Transform(ByRef pOut As D3DVECTOR4, ByRef pIn As D3DVECTOR4, ByRef pMat As D3DMATRIX): ±: ø.Vec4Transform pOut, pIn, pMat: End Sub
Public Sub Vec4TransformCoord(ByRef pOut As D3DVECTOR3, ByRef pIn As D3DVECTOR4, ByRef pMat As D3DMATRIX): ±: ø.Vec4TransformCoord pOut, pIn, pMat: End Sub
Public Function Vec4_(ByVal pX As Single, ByVal pY As Single, ByVal pZ As Single, ByVal pW As Single) As D3DVECTOR4: ±: Vec4_ = ø.Vec4_(pX, pY, pZ, pW): End Function
Public Sub Vrtx(ByRef pOut As D3DVERTEX, ByVal pPx As Single, ByVal pPy As Single, ByVal pPz As Single, ByVal pNx As Single, ByVal pNy As Single, ByVal pNz As Single, ByVal pTu As Single, ByVal pTv As Single, ByVal pCr As Long): ±: ø.Vrtx pOut, pPx, pPy, pPz, pNx, pNy, pNz, pTu, pTv, pCr: End Sub
Public Function Vrtx_(ByVal pPx As Single, ByVal pPy As Single, ByVal pPz As Single, ByVal pNx As Single, ByVal pNy As Single, ByVal pNz As Single, ByVal pTu As Single, ByVal pTv As Single, ByVal pCr As Long) As D3DVERTEX: ±: Vrtx_ = ø.Vrtx_(pPx, pPy, pPz, pNx, pNy, pNz, pTu, pTv, pCr): End Function
Public Function WeekNum(ByVal pDate As Date) As Long: ±: WeekNum = ø.WeekNum(pDate): End Function
Public Sub WriteConfigValue(ByVal Section As String, ByVal Key As String, ByVal Setting As String): ±: ø.WriteConfigValue Section, Key, Setting: End Sub
Public Sub WriteFileBytes(ByRef pfilename As String, ByRef pData() As Byte, Optional ByVal pFileNum As Long = 1): ±: ø.WriteFileBytes pfilename, pData, pFileNum: End Sub
Public Sub WriteFileString(ByRef pfilename As String, ByRef pData As String, Optional ByVal pFileNum As Long = 1): ±: ø.WriteFileString pfilename, pData, pFileNum: End Sub
Public Sub WriteFileStringUTF8(ByRef pfilename As String, ByRef pData As String, Optional ByVal pFileNum As Long = 1): ±: ø.WriteFileStringUTF8 pfilename, pData, pFileNum: End Sub
Public Sub WriteFileStringW(ByRef pfilename As String, ByRef pData As String, Optional ByVal pFileNum As Long = 1, Optional ByVal pSignature As Boolean = False): ±: ø.WriteFileStringW pfilename, pData, pFileNum, pSignature: End Sub
Public Function Z_Compress(ByRef pDest As Byte, ByRef pDestLen As Long, ByRef pSource As Byte, ByVal pSourceLen As Long, ByVal pLevel As Long) As Long: ±: Z_Compress = ø.Z_Compress(pDest, pDestLen, pSource, pSourceLen, pLevel): End Function
Public Function Z_Deflate(ByRef vStream As ZSTREAM, ByVal vflush As Long) As Long: ±: Z_Deflate = ø.Z_Deflate(vStream, vflush): End Function
Public Function Z_DeflateEnd(ByRef vStream As ZSTREAM) As Long: ±: Z_DeflateEnd = ø.Z_DeflateEnd(vStream): End Function
Public Function Z_DeflateInit(ByRef vStream As ZSTREAM, ByVal level As Long, ByVal Method As Long, ByVal windowBits As Long, ByVal memLevel As Long, ByVal strategy As Long, ByVal version As String, ByVal stream_size As Long) As Long: ±: Z_DeflateInit = ø.Z_DeflateInit(vStream, level, Method, windowBits, memLevel, strategy, version, stream_size): End Function
Public Function Z_Inflate(ByRef vStream As ZSTREAM, ByVal vflush As Long) As Long: ±: Z_Inflate = ø.Z_Inflate(vStream, vflush): End Function
Public Function Z_InflateEnd(ByRef vStream As ZSTREAM) As Long: ±: Z_InflateEnd = ø.Z_InflateEnd(vStream): End Function
Public Function Z_InflateInit(ByRef vStream As ZSTREAM, ByVal vWindowBits As Long, ByVal vVersion As String, ByVal vLen As Long) As Long: ±: Z_InflateInit = ø.Z_InflateInit(vStream, vWindowBits, vVersion, vLen): End Function
Public Function Z_Uncompress(ByRef pDest As Byte, ByRef pDestLen As Long, ByRef pSource As Byte, ByVal pSourceLen As Long) As Long: ±: Z_Uncompress = ø.Z_Uncompress(pDest, pDestLen, pSource, pSourceLen): End Function
Public Sub Zlib_Compress(ByRef pIn() As Byte, ByVal pInSize As Long, ByRef pOut() As Byte, ByVal pOutSize As Long, ByVal pLevel As Long, ByVal pZHeader As Boolean): ±: ø.Zlib_Compress pIn, pInSize, pOut, pOutSize, pLevel, pZHeader: End Sub
Public Sub Zlib_Uncompress(ByRef pIn() As Byte, ByVal pInSize As Long, ByRef pOut() As Byte, ByRef pOutSize As Long, ByVal pZHeader As Boolean): ±: ø.Zlib_Uncompress pIn, pInSize, pOut, pOutSize, pZHeader: End Sub
Public Sub ZoomAt(ByRef pOfsX As Long, ByRef pOfsY As Long, ByVal pAtX As Long, ByVal pAtY As Long, ByVal pZoomOld As Single, ByVal pZoomNew As Single): ±: ø.ZoomAt pOfsX, pOfsY, pAtX, pAtY, pZoomOld, pZoomNew: End Sub
Public Function fmod(ByVal a As Single, ByVal b As Single) As Single: ±: fmod = ø.fmod(a, b): End Function
Public Function fmod2(ByVal v As Single, ByVal q As Single) As Single: ±: fmod2 = ø.fmod2(v, q): End Function
Public Function lerp(ByVal a As Single, ByVal b As Single, ByVal c As Single) As Single: ±: lerp = ø.lerp(a, b, c): End Function
Public Function zlib_calloc(ByVal pNum As Long, ByVal pSize As Long) As Long: ±: zlib_calloc = ø.zlib_calloc(pNum, pSize): End Function
Public Sub zlib_free(ByVal pPtr As Long): ±: ø.zlib_free pPtr: End Sub
