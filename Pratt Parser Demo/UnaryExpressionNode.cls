VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UnaryExpressionNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents a unary expression like -4 or -(9 * 2) in
'an expression tree.
'*****************************************
'Written By Niya(Oct,6 ,2021)
'*****************************************
Implements IExpressionTreeNode

Public operand As IExpressionTreeNode
Public Operator As String

Private Function IExpressionTreeNode_GetDisplayText() As String
    IExpressionTreeNode_GetDisplayText = "Unary Expression: " & Me.Operator
End Function

Private Function IExpressionTreeNode_GetChildNodes() As Collection
    Dim c As New Collection
    
    c.Add Me.operand
        
    Set IExpressionTreeNode_GetChildNodes = c
End Function

Public Function IExpressionTreeNode_GetExpressionText(Optional ByVal noBrackets As Boolean = False) As String
    IExpressionTreeNode_GetExpressionText = Me.Operator & Me.operand.GetExpressionText
End Function

Public Function IExpressionTreeNode_EvaluateTree(Optional ByVal vars As VariableStore = Nothing) As Double
    Dim value As Double
    Dim ret As Double
    
    value = Me.operand.EvaluateTree(vars)
        
    Select Case LCase(Me.Operator)
        Case "+"
            ret = value
        Case "-"
            'This is one way we can apply a unary minus operation
            ret = value * -1
        Case Else
            Err.Raise vbObjectError, , "Expression tree node doesn't recognize this operator: " & Me.Operator
    End Select
    
    IExpressionTreeNode_EvaluateTree = ret
End Function

Public Function IExpressionTreeNode_GenerateStackInstructions() As ListOfString
    
    Dim l As ListOfString
    
    Set l = Me.operand.GenerateStackInstructions
    
    Select Case LCase(Me.Operator)
        Case "+"
            'Do nothing
        Case "-"
            l.Add "UnaryNeg"
        Case Else
            Err.Raise vbObjectError, , "Expression tree node doesn't recognize this operator: " & Me.Operator
    End Select
    
    Set IExpressionTreeNode_GenerateStackInstructions = l
End Function


