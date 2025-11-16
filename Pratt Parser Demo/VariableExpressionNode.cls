VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VariableExpressionNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents a reference to a variable in an expression tree.
'*****************************************
'Written By Niya(Oct,6 ,2021)
'*****************************************
Implements IExpressionTreeNode

Private g_c As New Collection

Public VariableName As String

Private Function IExpressionTreeNode_GetDisplayText() As String
    IExpressionTreeNode_GetDisplayText = "Variable: " & Me.VariableName
End Function

Private Function IExpressionTreeNode_GetChildNodes() As Collection
    Set IExpressionTreeNode_GetChildNodes = g_c
End Function

Public Function IExpressionTreeNode_GetExpressionText(Optional ByVal noBrackets As Boolean = False) As String
    IExpressionTreeNode_GetExpressionText = Me.VariableName
End Function

Public Function IExpressionTreeNode_EvaluateTree(Optional ByVal vars As VariableStore = Nothing) As Double
    If Not vars Is Nothing Then
        'If the variable is not found we don't throw an error.
        'We just act as if the variable exists but with a value of 0
        vars.GetVariableValue Me.VariableName, IExpressionTreeNode_EvaluateTree
    Else
        IExpressionTreeNode_EvaluateTree = 0
    End If
End Function

Public Function IExpressionTreeNode_GenerateStackInstructions() As ListOfString
    
    Dim l As New ListOfString
    
    l.Add "PushVariable " & CStr(Me.VariableName)
    
    Set IExpressionTreeNode_GenerateStackInstructions = l
End Function

