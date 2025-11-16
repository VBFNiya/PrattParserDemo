VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DecimalExpressionNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'Represents simple literal floating point value in
'an expression tree.
'*****************************************
'Written By Niya(Oct,6 ,2021)
'*****************************************

Implements IExpressionTreeNode

Private g_c As New Collection

Public DecimalValue As Double

Private Function IExpressionTreeNode_GetDisplayText() As String
    IExpressionTreeNode_GetDisplayText = "Decimal Value: " & CStr(Me.DecimalValue)
End Function

Private Function IExpressionTreeNode_GetChildNodes() As Collection
    Set IExpressionTreeNode_GetChildNodes = g_c
End Function

Public Function IExpressionTreeNode_GetExpressionText(Optional ByVal noBrackets As Boolean = False) As String
    IExpressionTreeNode_GetExpressionText = CStr(Me.DecimalValue)
End Function

Public Function IExpressionTreeNode_EvaluateTree(Optional ByVal vars As VariableStore = Nothing) As Double
    IExpressionTreeNode_EvaluateTree = Me.DecimalValue
End Function

Public Function IExpressionTreeNode_GenerateStackInstructions() As ListOfString
    
    Dim l As New ListOfString
    
    'Generate an instruction to simply push the value onto the stack
    'Eg. If the number is 23.2 the instruction generated would be
    'PushDouble 23.2
    l.Add "PushDouble " & CStr(Me.DecimalValue)
    
    Set IExpressionTreeNode_GenerateStackInstructions = l
End Function

