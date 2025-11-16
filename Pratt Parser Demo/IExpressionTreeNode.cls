VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "IExpressionTreeNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This could be considered one of the central components of this project.
'This interface is implemented on all expression tree node classes.
'By having a common interface we can easily traverse and obtain specific
'information from an entire expression tree made up of nodes of many different types.
'******************************************************************************************
'Written By Niya(Oct 6, 2021)
'******************************************************************************************

Public Function GetDisplayText() As String
End Function

Public Function GetChildNodes() As Collection
End Function

Public Function GetExpressionText(Optional ByVal noBrackets As Boolean = False) As String
End Function

Public Function EvaluateTree(Optional ByVal vars As VariableStore = Nothing) As Double
End Function

Public Function GenerateStackInstructions() As ListOfString
End Function
