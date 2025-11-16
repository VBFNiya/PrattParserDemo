VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "BinaryExpressionNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents a binary expression like 2+3 in
'an expression tree.
'*****************************************
'Written By Niya(Oct,6 ,2021)
'*****************************************

Implements IExpressionTreeNode

Public LeftOperand As IExpressionTreeNode
Public RightOperand As IExpressionTreeNode
Public Operator As String

Private Function IExpressionTreeNode_GetDisplayText() As String
    IExpressionTreeNode_GetDisplayText = "Binary Expression: " & Me.Operator
End Function

Private Function IExpressionTreeNode_GetChildNodes() As Collection
    Dim c As New Collection
    
    c.Add Me.LeftOperand
    c.Add Me.RightOperand
    
    Set IExpressionTreeNode_GetChildNodes = c
End Function

Public Function IExpressionTreeNode_GetExpressionText(Optional ByVal noBrackets As Boolean = False) As String
    IExpressionTreeNode_GetExpressionText = Me.LeftOperand.GetExpressionText & " " & Me.Operator & " " & Me.RightOperand.GetExpressionText
    
    If Not noBrackets Then
        IExpressionTreeNode_GetExpressionText = "(" & IExpressionTreeNode_GetExpressionText & ")"
    End If
End Function

Public Function IExpressionTreeNode_EvaluateTree(Optional ByVal vars As VariableStore = Nothing) As Double
    Dim l As Double
    Dim r As Double
    Dim ret As Double
    
    'Evaluate left and right operands
    l = Me.LeftOperand.EvaluateTree(vars)
    r = Me.RightOperand.EvaluateTree(vars)
    
    'Perform an operation on both operands
    'evaluated above based on the operator
    Select Case LCase(Me.Operator)
        Case "+"
            ret = l + r
        Case "-"
            ret = l - r
        Case "/"
            ret = l / r
        Case "*"
            ret = l * r
        Case "mod"
            ret = l Mod r
        Case "^"
            ret = l ^ r
        Case Else
            Err.Raise vbObjectError, , "Expression tree node doesn't recognize this operator: " & Me.Operator
    End Select
    
    IExpressionTreeNode_EvaluateTree = ret
End Function

Public Function IExpressionTreeNode_GenerateStackInstructions() As ListOfString

    Dim l As ListOfString
        
    'Generate the stack instructions that will evaluate
    'both operands and place their results on the stack
    Set l = Me.LeftOperand.GenerateStackInstructions().AppendList(Me.RightOperand.GenerateStackInstructions)
    
    'Generate the stack instruction
    'to add, div etc whatever remains on the stack
    'after the operands have been evaluated by the instructions
    'generated previously
    Select Case LCase(Me.Operator)
        Case "+"
            l.Add "Add"
        Case "-"
            l.Add "Sub"
        Case "/"
            l.Add "Div"
        Case "*"
            l.Add "Mul"
        Case "mod"
            l.Add "Mod"
        Case "^"
            l.Add "Exp"
        Case Else
            Err.Raise vbObjectError, , "Expression tree node doesn't recognize this operator: " & Me.Operator
    End Select

    Set IExpressionTreeNode_GenerateStackInstructions = l
End Function







