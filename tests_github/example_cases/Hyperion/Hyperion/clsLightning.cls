VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "clsLightning"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'*************************************************************************
''               人人为我，我为人人
''      枕善居VB及.NET源码博客汉化收藏整理
''网    站：http://www.Mndsoft.com/
''e-mail  ：mndsoft@126.com
''发布日期：2009-08-13 16:39:22
''QQ      ：88382850
''   如果您有新的、好的代码可以提供给枕善居上发布，让大家学习哦!
''----------------------------------------------------------------------
'**系统名称：开源桌面搜索引擎 Ver 1.0
'**模块描述：
'**模 块 名：clsLightning
'**创 建 人：
'**汉 化 者：枕善居(mndsoft)
'**日    期：2009-08-13 16:39:22
'**修 改 人：
'**日    期：
'**描    述：
'**版    本：V1.0.0
'*************************************************************************
Option Explicit

'***************************************************************************************
'*  Lighning!    1.4 Standalone Registry Control Class                                 *
'*                                                                                     *
'*  Created:     November 13, 2005                                                     *
'*  Updated:     December 17, 2005                                                     *
'*  Purpose:     Comprehensive Registry Control Class                                  *
'*  Functions:   (listed)                                                              *
'*  Revision:    1.4                                                                   *
'*  Compile:     Native                                                                *
'*  Referenced:  Throughout Project                                                    *
'*  Author:      John Underhill (Steppenwolfe)                                         *
'*                                                                                     *
'***************************************************************************************

'*~  my poor little lightning.. didn't win a prize :o(  ~*

'*~ List of exposed functions ~*

'*~ Value Types ~*
'/*  Access_Check - Test user access rights
'/*  Read_BEndian - read a big endian value
'/*  Write_BEndian - write a big_endian value
'/*  Read_Binary - read a binary value
'/*  Write_Binary - write a binary value
'/*  Read_Dword - read a dword value
'/*  Write_Dword - write a dword value
'/*  Read_Link - read a binary link value
'/*  Write_Link - write a binary link value
'/*  List_Values - puts all of a keys values into a collection
'/*  Read_LEndian - read a little endian value
'/*  Write_LEndian - write a little_endian value
'/*  Read_Multi - read a multi_sz value
'/*  Write_Multi - write a multi_sz value
'/*  Read_MultiCN - reads a multi value and splits into a collection
'/*  Write_MultiCN - converts a collection into a multi_sz value
'/*  Write_Qword - write a 64bit dword number
'/*  Read_Qword - read a 64bit dword number
'/*  Read_ResDesc - read hardware resource description (hex)binary
'/*  Write_ResDesc = write hardware resource description (hex)binary
'/*  Read_ResList - read a hardware resource list (hex)binary
'/*  Write_ResList - write to a hardware resource list (hex)binary
'/*  Read_ResRequired - read a hardware resource requirements list (hex)binary
'/*  Write_ResRequired - write to a hardware resource requirements list (hex)binary
'/*  Read_String - read a string(sz) or expanded string(expand_sz)
'/*  Write_String - write a string value
'/*  Write_StringEX - write an expanded string value

'*~ Key Related Functions ~*
'/*  List_Keys - puts all subkeys under specified branch into a collection
'/*  Key_Exists - test if key exists
'/*  Create_Key - create a new key
'/*  Delete_Key - delete a key

'*~ Value Related Functions ~*
'/*  Write_Value - write value types: 1)sz 2)expand_sz 3)multi_sz 4)binary 5)dword 6)little_endian 7)big_endian
'/*  Delete_Value - delete a value
'/*  Search_Value - search for a value under the key

'*~ Conversion Routines ~*
'/*  Make_LEndian16 - convert integer to 16bit little_endian
'/*  Make_LEndian32 - convert long to 32bit little_endian
'/*  Make_BEndian32 - convert long to big endian format

'*~ Error Logging ~*
'/*  Get_Error - interprets errors passed from dll
'/*  Log_Error - sends errors to a log file


'/* time structure
Private Type FILETIME
    dwLowDateTime                              As Long
    dwHighDateTime                             As Long
End Type

'/* security structure
Private Type SECURITY_ATTRIBUTES
    nLength                                    As Long
    lpSecurityDescriptor                       As Long
    bInheritHandle                             As Boolean
End Type

'key constants
Public Enum HKEY_Type
    HKEY_CLASSES_ROOT = &H80000000
    HKEY_CURRENT_USER = &H80000001
    HKEY_LOCAL_MACHINE = &H80000002
    HKEY_USERS = &H80000003
    HKEY_PERFORMANCE_DATA = &H80000004
    HKEY_CURRENT_CONFIG = &H80000005
    HKEY_DYN_DATA = &H80000006
End Enum

'/* value types
Public Enum Reg_Type
    REG_NONE = 0                            '/* No value type
    REG_SZ = 1                              '/* Unicode NULL terminated string
    REG_EXPAND_SZ = 2                       '/* Unicode NULL terminated string
    REG_BINARY = 3                          '/* Binary data
    REG_DWORD = 4                           '/* 32-bit number
    REG_DWORD_LITTLE_ENDIAN = 4             '/* 32-bit number
    REG_DWORD_BIG_ENDIAN = 5                '/* 32-bit number, high byte first
    REG_LINK = 6                            '/* Unicode symbolic link
    REG_MULTI_SZ = 7                        '/* Array of Unicode strings
    REG_RESOURCE_LIST = 8                   '/* Hardware resource description
    REG_FULL_RESOURCE_DESCRIPTOR = 9        '/* Hardware resource description
    REG_RESOURCE_REQUIREMENTS_LIST = 10     '/* Resource requirements
    REG_QWORD_LITTLE_ENDIAN = 11            '/* 64bit dword value
End Enum

'/* access paramaters
Private Const KEY_ALL_ACCESS               As Long = &HF003F
Private Const KEY_CREATE_LINK              As Long = &H20
Private Const KEY_CREATE_SUB_KEY           As Long = &H4
Private Const KEY_ENUMERATE_SUB_KEYS       As Long = &H8
Private Const KEY_EXECUTE                  As Long = &H20019
Private Const KEY_NOTIFY                   As Long = &H10
Private Const KEY_QUERY_VALUE              As Long = &H1
Private Const KEY_READ                     As Long = &H20019
Private Const KEY_SET_VALUE                As Long = &H2
Private Const KEY_WRITE                    As Long = &H20006
Private Const REG_OPTION_NON_VOLATILE      As Long = &H0
Private Const REG_ERR_OK                   As Long = &H0
Private Const REG_ERR_NOT_EXIST            As Long = &H1
Private Const REG_ERR_NOT_STRING           As Long = &H2
Private Const REG_ERR_NOT_DWORD            As Long = &H4

'/* error handling
Private Const ERROR_NONE                   As Long = &H0
Private Const ERROR_BADDB                  As Long = &H1
Private Const ERROR_BADKEY                 As Long = &H2
Private Const ERROR_CANTOPEN               As Long = &H3
Private Const ERROR_CANTREAD               As Long = &H4
Private Const ERROR_CANTWRITE              As Long = &H5
Private Const ERROR_OUTOFMEMORY            As Long = &H6
Private Const ERROR_ARENA_TRASHED          As Long = &H7
Private Const ERROR_ACCESS_DENIED          As Long = &H8
Private Const ERROR_INVALID_PARAMETERS     As Long = &H57
Private Const ERROR_MORE_DATA              As Long = &HEA
Private Const ERROR_NO_MORE_ITEMS          As Long = &H103

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (Destination As Any, _
                                                                     Source As Any, _
                                                                     ByVal Length As Long)
                                                                     
Private Declare Function RegOpenKeyEx Lib "advapi32.dll" Alias "RegOpenKeyExA" (ByVal hKey As Long, _
                                                                                ByVal lpSubKey As String, _
                                                                                ByVal ulOptions As Long, _
                                                                                ByVal samDesired As Long, _
                                                                                phkResult As Long) As Long
                                                                                
Private Declare Function RegCloseKey Lib "advapi32.dll" (ByVal hKey As Long) As Long

Private Declare Function RegQueryValueEx Lib "advapi32.dll" Alias "RegQueryValueExA" (ByVal hKey As Long, _
                                                                                      ByVal lpValueName As String, _
                                                                                      ByVal lpReserved As Long, _
                                                                                      lpType As Long, _
                                                                                      lpData As Any, _
                                                                                      lpcbData As Long) As Long
                                                                                      
Private Declare Function RegDeleteKey Lib "advapi32.dll" Alias "RegDeleteKeyA" (ByVal hKey As Long, _
                                                                                ByVal lpSubKey As String) As Long

Private Declare Function RegDeleteValue Lib "advapi32.dll" Alias "RegDeleteValueA" (ByVal hKey As Long, _
                                                                                    ByVal lpValueName As String) As Long

Private Declare Function RegCreatekey Lib "advapi32.dll" Alias "RegCreateKeyA" (ByVal hKey As Long, _
                                                                                ByVal lpSubKey As String, _
                                                                                phkResult As Long) As Long

Private Declare Function RegCreateKeyEx Lib "advapi32.dll" Alias "RegCreateKeyExA" (ByVal hKey As Long, _
                                                                                    ByVal lpSubKey As String, _
                                                                                    ByVal Reserved As Long, _
                                                                                    ByVal lpClass As String, _
                                                                                    ByVal dwOptions As Long, _
                                                                                    ByVal samDesired As Long, _
                                                                                    lpSecurityAttributes As SECURITY_ATTRIBUTES, _
                                                                                    phkResult As Long, _
                                                                                    lpdwDisposition As Long) As Long

Private Declare Function RegSetValueEx Lib "advapi32.dll" Alias "RegSetValueExA" (ByVal hKey As Long, _
                                                                                  ByVal lpValueName As String, _
                                                                                  ByVal Reserved As Long, _
                                                                                  ByVal dwType As Long, _
                                                                                  lpData As Any, _
                                                                                  ByVal cbData As Long) As Long

Private Declare Function RegEnumKeyEx Lib "advapi32.dll" Alias "RegEnumKeyExA" (ByVal hKey As Long, _
                                                                                ByVal dwIndex As Long, _
                                                                                ByVal lpName As String, _
                                                                                lpcbName As Long, _
                                                                                lpReserved As Long, _
                                                                                ByVal lpClass As String, _
                                                                                lpcbClass As Long, _
                                                                                lpftLastWriteTime As FILETIME) As Long

Private Declare Function RegEnumValue Lib "advapi32.dll" Alias "RegEnumValueA" (ByVal hKey As Long, _
                                                                                ByVal dwIndex As Long, _
                                                                                ByVal lpValueName As String, _
                                                                                lpcbValueName As Long, _
                                                                                ByVal lpReserved As Long, _
                                                                                lpType As Long, _
                                                                                lpData As Byte, _
                                                                                lpcbData As Long) As Long


'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
'                                              PROCESSING CORE
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<


Public Function Access_Test(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            Optional ByVal lErrNum As Long) As Boolean

'/* test user access

Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES


On Error GoTo Handler

    '/* security attributes
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* open key
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If RetVal = ERROR_NONE Then
        Access_Test = True
    End If

Handler:
    lErrNum = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_BEndian(ByVal RootKey As HKEY_Type, _
                             ByVal SubKey As String, _
                             ByVal Value As Variant, _
                             Optional ByVal lErrdesc As Long) As String

'/* read an big_endian value
Dim hKey    As Long
Dim RetVal  As Long
Dim sBuffer As String
Dim slength As Long

On Error GoTo Handler

    '/* open root key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
    Else
        '/* create a buffer
        sBuffer = Space$(255)
        slength = 255
        '/* query key for string value
        RetVal = RegQueryValueEx(hKey, Value, 0, REG_DWORD_BIG_ENDIAN, ByVal sBuffer, slength)
        '/* remove null terminator and add value
        If RetVal = ERROR_NONE Then
            sBuffer = left$(sBuffer, slength - 1)
            Read_BEndian = sBuffer
        End If
    End If

Handler:
    '/* close key and set result
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_BEndian(ByVal RootKey As HKEY_Type, _
                              ByVal SubKey As String, _
                              ByVal Value As String, _
                              ByVal vData As Variant) As Long

'/* write a big endian value (32b number)
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* required security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* open key and test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_BEndian = RetVal
        Exit Function
    End If
    '/* write value, set error, and close key
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_DWORD_BIG_ENDIAN, vData, 4)

Handler:
    Write_BEndian = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_Binary(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            ByVal Value As Variant, _
                            Optional ByVal lErrdesc As Long) As Variant

'/* read a binary value
Dim hKey        As Long
Dim RetVal      As Long
Dim byBuffer()  As Byte
Dim lbuffersize As Long
Dim sTemp       As String
Dim i           As Long

On Error GoTo Handler

    '/* open root key and test for value type
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
    Else
        '/* get buffer size
        RetVal = RegQueryValueEx(hKey, Value, 0&, REG_BINARY, ByVal 0&, lbuffersize)
        '/* read into buffer
        If RetVal = ERROR_NONE Then
            ReDim byBuffer(lbuffersize - 1) As Byte
            RetVal = RegQueryValueEx(hKey, Value, 0&, REG_BINARY, byBuffer(0), lbuffersize)
            '/* format value
            For i = 0 To UBound(byBuffer)
                sTemp = sTemp & Format$(Trim$(Hex$(byBuffer(i))), "0#")
            Next i
            '/* set value
            Read_Binary = LTrim$(sTemp)
        Else
            lErrdesc = RetVal
            Exit Function
        End If
    End If

Handler:
    '/* set error and close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_Binary(ByVal RootKey As HKEY_Type, _
                             ByVal SubKey As String, _
                             ByVal Value As Variant, _
                             ByRef bData() As Byte) As Long

'/* write a binary value
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_Binary = RetVal
        Exit Function
    End If
    '/* write binary, set error, and close
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_BINARY, bData(0), UBound(bData) + 1)

Handler:
    Write_Binary = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_DWord(ByVal RootKey As HKEY_Type, _
                           ByVal SubKey As String, _
                           ByVal Value As Variant, _
                           Optional ByVal lErrdesc As Long) As Long

'/* read a dword value
Dim hKey    As Long
Dim RetVal  As Long
Dim lBuffer As Long

On Error GoTo Handler

    '/* open root key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
    End If
    '/* query value
    RetVal = RegQueryValueEx(hKey, Value, 0, REG_DWORD, lBuffer, 4)
    '/* set value
    If RetVal = ERROR_NONE Then
        Read_DWord = lBuffer
    Else
        Read_DWord = 0
    End If

Handler:
    '/* close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_DWord(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            ByVal Value As String, _
                            ByVal lData As Long) As Long

'/* write a DWORD value
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* required security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* open key and test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_DWord = RetVal
        Exit Function
    End If
    '/* write value, set error, and close key
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_DWORD, lData, 4)

Handler:
    Write_DWord = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_Link(ByVal RootKey As HKEY_Type, _
                          ByVal SubKey As String, _
                          ByVal Value As Variant, _
                          Optional ByVal lErrdesc As Long) As Variant

'/* read a link value
Dim hKey        As Long
Dim RetVal      As Long
Dim byBuffer()  As Byte
Dim lbuffersize As Long

On Error GoTo Handler

    '/* open root key and test for value type
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
        Exit Function
    End If
    '/* get buffer size
    RetVal = RegQueryValueEx(hKey, Value, 0&, REG_LINK, ByVal 0&, lbuffersize)
    '/* read into buffer
    If RetVal = ERROR_NONE Then
        ReDim byBuffer(lbuffersize - 1) As Byte
        RetVal = RegQueryValueEx(hKey, Value, 0&, REG_LINK, byBuffer(0), lbuffersize)
        '/* set value
        Read_Link = byBuffer
    Else
        lErrdesc = RetVal
        Exit Function
    End If

Handler:
    '/* set error and close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_Link(ByVal RootKey As HKEY_Type, _
                           ByVal SubKey As String, _
                           ByVal Value As Variant, _
                           ByRef bData() As Byte) As Long

'/* write a link value
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_Link = RetVal
        Exit Function
    End If
    '/* write link, set error, and close
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_LINK, bData(0), UBound(bData) + 1)

Handler:
    Write_Link = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_LEndian(ByVal RootKey As HKEY_Type, _
                             ByVal SubKey As String, _
                             ByVal Value As Variant, _
                             Optional ByVal lErrdesc As Long) As Long

'/* read a dword value
Dim hKey    As Long
Dim RetVal  As Long
Dim lBuffer As Long

On Error GoTo Handler

    '/* open root key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
    End If
    '/* query value
    RetVal = RegQueryValueEx(hKey, Value, 0, REG_DWORD_LITTLE_ENDIAN, lBuffer, 4)
    '/* set value
    If RetVal = ERROR_NONE Then
        Read_LEndian = lBuffer
    Else
        Read_LEndian = 0
    End If

Handler:
    '/* close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_LEndian(ByVal RootKey As HKEY_Type, _
                              ByVal SubKey As String, _
                              ByVal Value As String, _
                              ByVal vData As Variant) As Long

'/* write a little endian value (same as dword)

Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* required security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* open key and test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_LEndian = RetVal
        Exit Function
    End If
    '/* write value, set error, and close key
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_DWORD_LITTLE_ENDIAN, vData, 4)

Handler:
    Write_LEndian = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_Multi(ByVal RootKey As HKEY_Type, _
                           ByVal SubKey As String, _
                           ByVal Value As String, _
                           Optional ByVal lErrdesc As Long) As String

'/* read a multi_sz value

Dim hKey        As Long
Dim RetVal      As Long
Dim sBuffer     As String
Dim Length      As Long
Dim resBinary() As Byte
Dim resString   As String

On Error GoTo Handler

    '/* open root key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
    Else
        '/* get buffer size
        Length = 1024
        ReDim resBinary(0 To Length - 1) As Byte
        RetVal = RegQueryValueEx(hKey, Value, 0, REG_MULTI_SZ, resBinary(0), Length)
        '/* if more data, resize our byte array
        If RetVal = ERROR_MORE_DATA Then
            ReDim resBinary(0 To Length - 1) As Byte
            RetVal = RegQueryValueEx(hKey, Value, 0, REG_MULTI_SZ, resBinary(0), Length)
        End If
        '/* read into buffer
        If RetVal = ERROR_NONE Then
            resString = Space$(Length - 2)
            CopyMemory ByVal resString, resBinary(0), Length - 2
            sBuffer = resString
            If Len(Trim_Null(sBuffer)) > 0 Then
                Read_Multi = resString
            End If
        Else
            lErrdesc = RetVal
        End If
    End If

Handler:
    '/* set error and close key
    lErrdesc = 0
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_Multi(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            ByVal Value As String, _
                            ByVal sData As String) As Long

'/* write a multi-sz value
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_Multi = RetVal
        Exit Function
    End If
    '/* write multi, set error, and close key
    RetVal = RegSetValueEx(hKey, Value, 0, REG_MULTI_SZ, ByVal sData, Len(sData))

Handler:
    Write_Multi = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_QWord(ByVal RootKey As HKEY_Type, _
                           ByVal SubKey As String, _
                           ByVal Value As Variant, _
                           Optional ByVal lErrdesc As Long) As Currency

'/* read a qword value
Dim hKey    As Long
Dim RetVal  As Long
Dim lBuffer As Long

On Error GoTo Handler

    '/* open root key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
    End If
    '/* query value
    RetVal = RegQueryValueEx(hKey, Value, 0, REG_QWORD_LITTLE_ENDIAN, lBuffer, 4)
    '/* set value
    If RetVal = ERROR_NONE Then
        Read_QWord = lBuffer
    Else
        Read_QWord = 0
    End If

Handler:
    '/* close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_QWord(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            ByVal Value As String, _
                            ByVal cData As Currency) As Long

'/* write a DWORD value
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* required security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* open key and test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_QWord = RetVal
        Exit Function
    End If
    '/* write value, set error, and close key
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_QWORD_LITTLE_ENDIAN, cData, 4)

Handler:
    Write_QWord = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_ResourceList(ByVal RootKey As HKEY_Type, _
                                  ByVal SubKey As String, _
                                  ByVal Value As Variant, _
                                  Optional ByVal lErrdesc As Long) As Variant

'/* read a resource list value(binary)
Dim hKey        As Long
Dim RetVal      As Long
Dim byBuffer()  As Byte
Dim lbuffersize As Long

On Error GoTo Handler

    '/* open root key and test for value type
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
        Exit Function
    End If
    '/* get buffer size
    RetVal = RegQueryValueEx(hKey, Value, 0&, REG_RESOURCE_LIST, ByVal 0&, lbuffersize)
    '/* read into buffer
    If RetVal = ERROR_NONE Then
        ReDim byBuffer(lbuffersize - 1) As Byte
        RetVal = RegQueryValueEx(hKey, Value, 0&, REG_RESOURCE_LIST, byBuffer(0), lbuffersize)
        '/* set value
        Read_ResourceList = byBuffer
    Else
        lErrdesc = RetVal
        Exit Function
    End If

Handler:
    '/* set error and close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_ResourceList(ByVal RootKey As HKEY_Type, _
                                   ByVal SubKey As String, _
                                   ByVal Value As Variant, _
                                   ByRef bData() As Byte) As Long

'/* write a resource list value(binary)
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_ResourceList = RetVal
        Exit Function
    End If
    '/* write resource, set error, and close
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_RESOURCE_LIST, bData(0), UBound(bData) + 1)

Handler:
    Write_ResourceList = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_ResDescriptor(ByVal RootKey As HKEY_Type, _
                                   ByVal SubKey As String, _
                                   ByVal Value As Variant, _
                                   Optional ByVal lErrdesc As Long) As Variant

'/* read a resource list value(binary)
Dim hKey        As Long
Dim RetVal      As Long
Dim byBuffer()  As Byte
Dim lbuffersize As Long

On Error GoTo Handler

    '/* open root key and test for value type
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
        Exit Function
    End If
    '/* get buffer size
    RetVal = RegQueryValueEx(hKey, Value, 0&, REG_FULL_RESOURCE_DESCRIPTOR, ByVal 0&, lbuffersize)
    '/* read into buffer
    If RetVal = ERROR_NONE Then
        ReDim byBuffer(lbuffersize - 1) As Byte
        RetVal = RegQueryValueEx(hKey, Value, 0&, REG_FULL_RESOURCE_DESCRIPTOR, byBuffer(0), lbuffersize)
        '/* set value
        Read_ResDescriptor = byBuffer
    Else
        lErrdesc = RetVal
        Exit Function
    End If

Handler:
    '/* set error and close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_ResDescriptor(ByVal RootKey As HKEY_Type, _
                                    ByVal SubKey As String, _
                                    ByVal Value As Variant, _
                                    ByRef bData() As Byte) As Long

'/* write a resource list value(binary)
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_ResDescriptor = RetVal
        Exit Function
    End If
    '/* write resource, set error, and close
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_FULL_RESOURCE_DESCRIPTOR, bData(0), UBound(bData) + 1)

Handler:
    Write_ResDescriptor = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_ResRequired(ByVal RootKey As HKEY_Type, _
                                 ByVal SubKey As String, _
                                 ByVal Value As Variant, _
                                 Optional ByVal lErrdesc As Long) As Variant

'/* read a resource requirements value(binary)
Dim hKey        As Long
Dim RetVal      As Long
Dim byBuffer()  As Byte
Dim lbuffersize As Long

On Error GoTo Handler

    '/* open root key and test for value type
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
        Exit Function
    End If
    '/* get buffer size
    RetVal = RegQueryValueEx(hKey, Value, 0&, REG_RESOURCE_REQUIREMENTS_LIST, ByVal 0&, lbuffersize)
    '/* read into buffer
    If RetVal = ERROR_NONE Then
        ReDim byBuffer(lbuffersize - 1) As Byte
        RetVal = RegQueryValueEx(hKey, Value, 0&, REG_RESOURCE_REQUIREMENTS_LIST, byBuffer(0), lbuffersize)
        '/* set value
        Read_ResRequired = byBuffer
    Else
        lErrdesc = RetVal
        Exit Function
    End If

Handler:
    '/* set error and close key
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_ResRequired(ByVal RootKey As HKEY_Type, _
                                  ByVal SubKey As String, _
                                  ByVal Value As Variant, _
                                  ByRef bData() As Byte) As Long

'/* write a resource requirements value(binary)
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security structure
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* test access
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_ResRequired = RetVal
        Exit Function
    End If
    '/* write resource, set error, and close
    RetVal = RegSetValueEx(hKey, Value, 0&, REG_RESOURCE_REQUIREMENTS_LIST, bData(0), UBound(bData) + 1)

Handler:
    Write_ResRequired = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Read_String(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            ByVal Value As String, _
                            Optional ByVal lErrdesc As Long) As String

'/* read an SZ value
Dim hKey    As Long
Dim RetVal  As Long
Dim sBuffer As String
Dim slength As Long

On Error GoTo Handler

    '/* open root key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
    Else
        '/* create a buffer
        sBuffer = Space$(255)
        slength = 255
        '/* query key for string value
        RetVal = RegQueryValueEx(hKey, Value, 0, REG_SZ, ByVal sBuffer, slength)
        '/* read string into buffer
        If RetVal = ERROR_NONE Then
            sBuffer = left$(sBuffer, slength - 1)
            Read_String = sBuffer
        End If
    End If

Handler:
    '/* close key and set result
    lErrdesc = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_String(ByVal RootKey As HKEY_Type, _
                             ByVal SubKey As String, _
                             ByVal Value As String, _
                             ByVal Data As String) As Long

'/* write an SZ value
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security attributes
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* open key
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_String = RetVal
        Exit Function
    End If
    '/* write string, set error, and close
    RetVal = RegSetValueEx(hKey, Value, 0, REG_SZ, ByVal Data, Len(Data))

Handler:
    Write_String = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Write_String_Expand(ByVal RootKey As HKEY_Type, _
                                    ByVal SubKey As String, _
                                    ByVal Value As String, _
                                    ByVal sData As String) As Long

'/* write an SZ value
Dim hKey    As Long
Dim RetVal  As Long
Dim deposit As Long
Dim secattr As SECURITY_ATTRIBUTES

On Error GoTo Handler

    '/* security attributes
    With secattr
        .nLength = Len(secattr)
        .lpSecurityDescriptor = 0
        .bInheritHandle = 1
    End With
    '/* open key
    RetVal = RegCreateKeyEx(RootKey, SubKey, 0, "", 0, KEY_WRITE, secattr, hKey, deposit)
    If Not RetVal = ERROR_NONE Then
        Write_String_Expand = RetVal
        Exit Function
    End If
    '/* write string, set error, and close
    RetVal = RegSetValueEx(hKey, Value, 0, REG_EXPAND_SZ, ByVal sData, Len(sData))

Handler:
    Write_String_Expand = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Key_Exist(ByVal RootKey As HKEY_Type, _
                          ByVal SubKey As String) As Boolean

'/* check for key
Dim hKey   As Long
Dim RetVal As Long

On Error GoTo Handler
    '/* if 0 returned, key is valid
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_QUERY_VALUE, hKey)
    If RetVal = ERROR_NONE Then
        Key_Exist = True
    End If

Handler:
    RegCloseKey hKey
    On Error GoTo 0

End Function

Public Function Value_Exist(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            ByVal Value As String) As Boolean

'/* read an SZ value
Dim hKey     As Long
Dim RetVal   As Long
Dim sBuffer  As String
Dim slength  As Long
Dim DataType As Long

On Error GoTo Handler

    '/* open root key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, hKey)
    If RetVal = ERROR_NONE Then
        '/* create a buffer
        sBuffer = Space$(255)
        slength = 255
        '/* query key for string value
        RetVal = RegQueryValueEx(hKey, Value, 0, DataType, ByVal sBuffer, slength)
        '/* read string into buffer
        If RetVal = ERROR_NONE Then
            Value_Exist = True
        End If
    End If

Handler:
    '/* close key and set result
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Create_Key(ByVal RootKey As HKEY_Type, _
                           ByVal SubKey As String) As Long

'/* create a new key
Dim hKey   As Long
Dim RetVal As Long

On Error GoTo Handler

    '/* create the key
    RetVal = RegCreatekey(RootKey, SubKey, hKey)

Handler:
    '/* set error and close
    Create_Key = RetVal
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function Delete_Key(ByVal RootKey As HKEY_Type, _
                           ByVal SubKey As String) As Long

'/* delete a key
Dim RetVal  As Long

On Error GoTo Handler

    '/* delete key
    RetVal = RegDeleteKey(RootKey, SubKey)
    '/* set error
    Delete_Key = RetVal

Handler:
    On Error GoTo 0

End Function

Public Function Delete_Value(ByVal RootKey As HKEY_Type, _
                             ByVal SubKey As String, _
                             ByVal Value As Variant) As Long

'/* delete a value
Dim RetVal As Long
Dim handle As Long

On Error GoTo Handler

    '/* open key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ALL_ACCESS, handle)
    '/* exit on error
    If Not RetVal = ERROR_NONE Then
        Delete_Value = RetVal
    Else
        '/* delete value
        RetVal = RegDeleteValue(handle, Value)
    End If

Handler:
    '/* set error and close key
    Delete_Value = RetVal
    RetVal = RegCloseKey(handle)
    On Error GoTo 0

End Function

Public Function List_Keys(ByVal RootKey As HKEY_Type, _
                          ByVal SubKey As String, _
                          Optional ByVal lErrdesc As Long) As Collection

'/* list all keys and add to collection
Dim KeyName   As String
Dim keylen    As Long
Dim classname As String
Dim classlen  As Long
Dim lastwrite As FILETIME
Dim hKey      As Long
Dim RetVal    As Long
Dim Index     As Long
Dim cTemp     As New Collection

On Error GoTo Handler

    Set cTemp = New Collection
    '/* open key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ENUMERATE_SUB_KEYS, hKey)
    If Not RetVal = ERROR_NONE Then
        Set List_Keys = Nothing
        lErrdesc = RetVal
        Exit Function
    End If
    Index = 0
    '/* loop through keys and add to collection
    Do
        KeyName = Space$(255)
        keylen = 255
        classname = Space$(255)
        classlen = 255
        RetVal = RegEnumKeyEx(hKey, Index, KeyName, keylen, ByVal 0, classname, classlen, lastwrite)
        If RetVal = ERROR_NONE Then
            KeyName = left$(KeyName, keylen)
            cTemp.Add KeyName
        End If
        Index = Index + 1
    Loop Until Not RetVal = 0
    lErrdesc = 0

Handler:
    '/* set collection and close
    Set List_Keys = cTemp
    Set cTemp = Nothing
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function ColList_Keys(ByVal RootKey As HKEY_Type, _
                             ByVal SubKey As String) As Collection

'/* list all keys and add to collection
Dim KeyName   As String
Dim keylen    As Long
Dim classname As String
Dim classlen  As Long
Dim lastwrite As FILETIME
Dim hKey      As Long
Dim RetVal    As Long
Dim Index     As Long
Dim cTemp     As New Collection

On Error GoTo Handler

    Set ColList_Keys = New Collection
    '/* open key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_ENUMERATE_SUB_KEYS, hKey)
    If Not RetVal = ERROR_NONE Then
        Set ColList_Keys = Nothing
        Exit Function
    End If
    Index = 0
    '/* loop through keys and add to collection
    Do
        KeyName = Space$(255)
        keylen = 255
        classname = Space$(255)
        classlen = 255
        RetVal = RegEnumKeyEx(hKey, Index, KeyName, keylen, ByVal 0, classname, classlen, lastwrite)
        If RetVal = ERROR_NONE Then
            KeyName = left$(KeyName, keylen)
            ColList_Keys.Add KeyName
        End If
        Index = Index + 1
    Loop Until RetVal <> 0

Handler:
    '/* set error, collection and close
    Set cTemp = Nothing
    RetVal = RegCloseKey(hKey)
    On Error GoTo 0

End Function

Public Function List_Values(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            Optional ByVal lErrdesc As Long) As Collection

'/* list all values and add to a collection
Dim Value          As String
Dim ValueLen       As Long
Dim DataType       As Long
Dim Data(0 To 254) As Byte
Dim DataLen        As Long
Dim hKey           As Long
Dim Index          As Long
Dim RetVal         As Long
Dim cTemp          As New Collection

On Error GoTo Handler

    Set cTemp = New Collection
    '/* open key
    RetVal = RegOpenKeyEx(RootKey, SubKey, 0, KEY_QUERY_VALUE, hKey)
    If Not RetVal = ERROR_NONE Then
        lErrdesc = RetVal
        Set List_Values = Nothing
        Exit Function
    End If
    Index = 0
    '/* loop through values and add to collection
    Do
        DataLen = 255
        Value = Space$(255)
        ValueLen = 255
        RetVal = RegEnumValue(hKey, Index, Value, ValueLen, 0, DataType, Data(0), DataLen)
        If RetVal = ERROR_NONE Then
            Value = left$(Value, ValueLen)
            Select Case DataType
            Case REG_SZ, REG_EXPAND_SZ
                cTemp.Add Read_String(RootKey, SubKey, Value), Value
            Case REG_MULTI_SZ
                cTemp.Add Read_Multi(RootKey, SubKey, Value), Value
            Case REG_DWORD, REG_DWORD_LITTLE_ENDIAN
                cTemp.Add Read_DWord(RootKey, SubKey, Value), Value
            Case REG_BINARY
                cTemp.Add Read_Binary(RootKey, SubKey, Value), Value
            End Select
        End If
        Index = Index + 1
    Loop Until Not RetVal = 0

    '/* set error, collection, and close key
    lErrdesc = 0
    Set List_Values = cTemp
    Set cTemp = Nothing
    RetVal = RegCloseKey(hKey)


Exit Function

Handler:
    lErrdesc = RetVal
    On Error GoTo 0

End Function


'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
'                                           PERIPHERAL ROUTINES
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<


Public Function Search_Value(ByVal RootKey As HKEY_Type, _
                             ByVal KeyVal As String, _
                             ByVal SearchVal As String) As Boolean

'/* search for a value
Dim Item        As Variant
Dim lReturn     As Long

On Error GoTo Handler
    
    '/* enumerate values and compare
    '/* to search item
    For Each Item In List_Values(RootKey, KeyVal, lReturn)
        If LCase$(Item) = SearchVal Then
            Search_Value = True
            Exit For
        End If
    Next Item
    
    '/* log errors
    If Not lReturn = 0 Then Get_Error lReturn
        
Handler:
On Error GoTo 0
    
End Function

Public Function Value_Exists(ByVal RootKey As HKEY_Type, _
                             ByVal SubKey As String, _
                             ByVal KeyVal As String) As Boolean

'/* test for key
On Error GoTo Handler

    '/* if no error then key exists
    If Value_Exist(RootKey, SubKey, KeyVal) Then
        Value_Exists = True
    End If

Handler:
On Error GoTo 0

End Function

Public Function Write_Value(ByVal RootKey As HKEY_Type, _
                            ByVal SubKey As String, _
                            ByVal KeyVal As String, _
                            ByVal ValData As String, _
                            ByVal DataType As Integer) As Boolean

'/* create a new value with data
'/* supports sz, multi_sz, expand_sz
'/* binary, dword, little_endian
'/* big_endian and link
Dim j           As Integer
Dim lData       As Long
Dim MByte()     As Byte
Dim Btemp()     As String
Dim lReturn     As Long

On Error GoTo Handler

        Select Case DataType
            Case 1
                '/* sz
                lReturn = Write_String(RootKey, SubKey, KeyVal, ValData)
        
            Case 2
                '/* expand_sz
                lReturn = Write_String_Expand(RootKey, SubKey, KeyVal, ValData)
            
            Case 3
                '/* multi_sz
                lReturn = Write_Multi(RootKey, SubKey, KeyVal, ValData)
            
            Case 4
                '/* binary
                Btemp() = Split(ValData, " ")
                For j = 0 To UBound(Btemp) - 1
                    ReDim Preserve MByte(j)
                    MByte(j) = CByte(Btemp(j))
                Next j
                lReturn = Write_Binary(RootKey, SubKey, KeyVal, MByte)
        
            Case 5
                '/* dword
                lData = CLng(ValData)
                lReturn = Write_DWord(RootKey, SubKey, KeyVal, lData)
    
            Case 6
                '/* little_endian
                lReturn = Write_LEndian(RootKey, SubKey, KeyVal, lData)
            
            Case 7
                '/* big_endian
                lReturn = Write_BEndian(RootKey, SubKey, KeyVal, lData)
        End Select
    
    If lReturn = 0 Then
        Write_Value = True
    Else
        Get_Error lReturn
    End If
    
    Erase Btemp
    Erase MByte

Handler:
On Error GoTo 0

End Function

Public Function Trim_Null(Item As String) As String

'/* trim nulls

Dim pos As Integer

On Error GoTo Handler
    '/* trim nulls for sz_multi
    pos = InStr(Item, vbNullChar)
    If pos Then
        Item = left$(Item, pos - 1)
    End If
    Trim_Null = Item

Handler:
    On Error GoTo 0

End Function

'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
'                                           CONVERSION ROUTINES
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<

'/*  Thanks go out to actorics.de PSC submission

Private Function Low_Byte(ByVal iNum As Integer) As Byte

On Error GoTo Handler

    Low_Byte = iNum And &HFF

Handler:
On Error GoTo 0

End Function

Private Function High_Byte(ByVal iNum As Integer) As Byte

On Error GoTo Handler

    High_Byte = (iNum And &HFF00&) \ 256

Handler:
On Error GoTo 0

End Function

Private Function Make_Word(ByVal bLow As Byte, ByVal bHigh As Byte) As Integer

On Error GoTo Handler

    If bHigh And &H80 Then
        Make_Word = ((bHigh * 256&) + bLow) Or &HFFFF0000
    Else
        Make_Word = (bHigh * 256) + bLow
    End If

Handler:
On Error GoTo 0

End Function

Public Function Make_LEndian16(ByVal iVal As Integer) As Integer
'/* create a 16bit little_endian
On Error GoTo Handler

Dim b(1) As Byte

    b(0) = Low_Byte(iVal)
    b(1) = High_Byte(iVal)
    Make_LEndian16 = Make_Word(b(1), b(0))

Handler:
On Error GoTo 0

End Function

Public Function Make_LEndian32(lVal As Long) As String
'/* create 32bit little_endian
Dim b0 As Byte
Dim b1 As Byte
Dim b2 As Byte
Dim b3 As Byte

On Error GoTo Handler

    b0 = (lVal And &HFF&)
    b1 = (lVal And &HFF00&) \ &H100&
    b2 = (lVal And &HFF0000) \ &H10000
    b3 = (lVal And &H7F000000) \ &H1000000 - 128 * (lVal < 0)
    Make_LEndian32 = Chr(b0) & Chr(b1) & Chr(b2) & Chr(b3)

Handler:
On Error GoTo 0

End Function

Public Function Make_BEndian32(lVal As Long) As String
'/* create 32bit big_endian
Dim b0 As Byte
Dim b1 As Byte
Dim b2 As Byte
Dim b3 As Byte

On Error GoTo Handler

    b0 = (lVal And &HFF&)
    b1 = (lVal And &HFF00&) \ &H100&
    b2 = (lVal And &HFF0000) \ &H10000
    b3 = (lVal And &H7F000000) \ &H1000000 - 128 * (lVal < 0)
    Make_BEndian32 = Chr(b3) & Chr(b2) & Chr(b1) & Chr(b0)

Handler:
On Error GoTo 0

End Function

Public Function Convert_Unicode(ByVal sWord As String) As Variant
'/* convert ascii to unicode
On Error GoTo Handler

    Convert_Unicode = StrConv(sWord, vbUnicode)
    
Handler:
On Error GoTo 0

End Function

Public Function Convert_Byte(ByVal sVal As String) As Byte
'/* convert string to byte array
Dim bVal()  As Byte

Dim i As Long

On Error GoTo Handler

    ReDim bVal(0 To Len(sVal))
    For i = 0 To UBound(bVal())
        bVal(i) = Mid$(sVal, i, 1)
    Next i
    
Handler:
On Error GoTo 0

End Function

Public Function Convert_Curr(ByVal sValue As String) As Currency

Dim l           As Long
Dim Negative    As Boolean

    sValue = Trim$(sValue)
    If left$(sValue, 1) = "-" Then
        Negative = True
        sValue = Mid$(sValue, 2)
    End If
    
    l = Len(sValue)
    If l < 4 Then
        Convert_Curr = CCur(IIf(Negative, "-0.", "0.") & right$("0000" & sValue, 4))
    Else
        Convert_Curr = CCur(IIf(Negative, "-", "") & left$(sValue, l - 4) & "." & right$(sValue, 4))
    End If
    
End Function

Public Function Convert_Text(ByVal cValue As Currency) As String

Dim Temp As String, l As Long

    Temp = Format$(cValue, "#.0000")
    l = Len(Temp)
    Temp = left$(Temp, l - 5) & right$(Temp, 4)
    
    Do While Len(Temp) > 1 And left$(Temp, 1) = "0"
        Temp = Mid$(Temp, 2)
    Loop
    
    Do While Len(Temp) > 2 And left$(Temp, 2) = "-0"
        Temp = "-" & Mid$(Temp, 3)
    Loop
    
    Temp = Temp / 10000
    Convert_Text = Temp
        
End Function


'>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>
'                                           ERROR LOGGING
'<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<

Private Function Get_Error(ByVal lErrNum As Long) As String
'/* interpret registry errors

On Error GoTo Handler

    Select Case lErrNum
    Case 1
        Get_Error = "错误: " & lErrNum & " 错误数据库.数据库出错"
    Case 2
        Get_Error = "错误: " & lErrNum & " 错误的关键字名. 关键字错误或不存在"
    Case 3
        Get_Error = "错误: " & lErrNum & " 关键字锁定. 要求的关键字不存在"
    Case 4
        Get_Error = "错误: " & lErrNum & " 读取失败. 关键字的请求无法读访问"
    Case 5
        Get_Error = "错误: " & lErrNum & " 写失败. 关键的要求不能写访问"
    Case 6
        Get_Error = "错误: " & lErrNum & " 内存溢出. 这个过程已经超过了它的内存分配"
    Case 7
        Get_Error = "错误: " & lErrNum & " 工作区无效. 该过程工作区域似乎是错误的"
    Case 8
        Get_Error = "错误: " & lErrNum & " 访问被拒绝.访问当前关键字被拒绝"
    Case 87
        Get_Error = "错误: " & lErrNum & " 无效的参数. 传递的调用参数无效"
    Case 234
        Get_Error = "错误: " & lErrNum & " 数据过多. 内容包含数据过多"
    Case 259
        Get_Error = "错误: " & lErrNum & " 无可用内容. 当前需求无可用内容."
    Case Else
        Get_Error = "错误: 产生未知错误"
    End Select
    
    Log_Error Get_Error

Handler:
    On Error GoTo 0

End Function

Private Sub Log_Error(ByVal ErrDesc As String)
'/* log errors

On Error Resume Next

    '/* write to log
    Open App.Path & "\err.log" For Append As #1
        Print #1, CStr(Now) & vbTab & ErrDesc
    Close #1

On Error GoTo 0

End Sub

