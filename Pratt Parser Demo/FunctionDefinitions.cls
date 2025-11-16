VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FunctionDefinitions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This class is used by the parser
'to validate function calls in expressions. It uses an object
'of this class to test whether a specific function exists and that
'it is being called with the correct number of parameters.
'********************************************************************
'Written By Niya (Oct, 6, 2021)
'********************************************************************
Private g_funcs As New Dictionary

Public Sub AddFunc(ByVal FuncName As String, ByVal numParams As Long)
    Dim info As New FuncInfo
    
    info.FunctionName = FuncName
    info.NumberOfParameters = numParams
    
    g_funcs.Add FuncName, info
End Sub

Public Function TryGetInfo(ByVal FuncName As String, ByRef info As FuncInfo) As Boolean
    TryGetInfo = g_funcs.TryGetItem(FuncName, info)
End Function

Public Function IsFuncDefined(ByVal FuncName As String) As Boolean
    IsFuncDefined = g_funcs.HasKey(FuncName)
End Function
