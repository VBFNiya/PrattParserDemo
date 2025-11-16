VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "FuncCallExpressionNode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Implements IExpressionTreeNode

Public FuncName As String

Public FuncArgs As New ListOfNode

Public Function IExpressionTreeNode_GetDisplayText() As String
    IExpressionTreeNode_GetDisplayText = "Function Call Expression: " & UCase(Me.FuncName)
End Function

Public Function IExpressionTreeNode_GetChildNodes() As Collection
    Dim c As Collection
    
    If Not Me.FuncArgs Is Nothing Then
        Set c = New Collection
        
        For i = 0 To Me.FuncArgs.Count - 1
            c.Add Me.FuncArgs.Item(i)
        Next
        
        Set IExpressionTreeNode_GetChildNodes = c
    Else
        Set IExpressionTreeNode_GetChildNodes = New Collection
    End If

End Function

Public Function IExpressionTreeNode_GetExpressionText(Optional ByVal noBrackets As Boolean = False) As String
    Dim s As String
    
    If Me.FuncArgs Is Nothing Then
        IExpressionTreeNode_GetExpressionText = Me.FuncName & "()"
    Else
        s = Me.FuncName & "("
        For i = 0 To FuncArgs.Count - 1
            s = s & Me.FuncArgs.Item(i).GetExpressionText
            
            If i < Me.FuncArgs.Count - 1 Then
                s = s & ", "
            End If
        Next
        s = s + ")"
    End If
    
    IExpressionTreeNode_GetExpressionText = s
End Function

Public Function IExpressionTreeNode_EvaluateTree(Optional ByVal vars As VariableStore = Nothing) As Double
    Select Case LCase(Me.FuncName)
        Case "sqr"
            IExpressionTreeNode_EvaluateTree = Sqr(Me.FuncArgs.Item(0).EvaluateTree(vars))
        Case "random"
            IExpressionTreeNode_EvaluateTree = Random(Me.FuncArgs.Item(0).EvaluateTree(vars), Me.FuncArgs.Item(1).EvaluateTree(vars))
        Case "round"
            IExpressionTreeNode_EvaluateTree = Round(Me.FuncArgs.Item(0).EvaluateTree(vars))
        Case "abs"
            IExpressionTreeNode_EvaluateTree = Abs(Me.FuncArgs.Item(0).EvaluateTree(vars))
        Case "sin"
            IExpressionTreeNode_EvaluateTree = Sin(Me.FuncArgs.Item(0).EvaluateTree(vars))
        Case "cos"
            IExpressionTreeNode_EvaluateTree = Cos(Me.FuncArgs.Item(0).EvaluateTree(vars))
        Case "tan"
            IExpressionTreeNode_EvaluateTree = Tan(Me.FuncArgs.Item(0).EvaluateTree(vars))
            
        Case "min", "max", "avg"
            Dim list As New ListOfDouble
            Dim result As Double
            
            For i = 0 To Me.FuncArgs.Count - 1
                list.Add Me.FuncArgs.Item(i).EvaluateTree(vars)
            Next
            
            If LCase(Me.FuncName) = "min" Then result = Min(list)
            If LCase(Me.FuncName) = "max" Then result = Max(list)
            If LCase(Me.FuncName) = "avg" Then result = Avg(list)
            
            IExpressionTreeNode_EvaluateTree = result
        
        Case Else
            Err.Raise vbObjectError + 2121, , Me.FuncName & " is currently not implemented for evaluation"
    End Select
End Function

Public Function IExpressionTreeNode_GenerateStackInstructions() As ListOfString
    
    Dim l As New ListOfString
    
    'Push parameters onto the stack in reverse order
    For i = Me.FuncArgs.Count - 1 To 0 Step -1
        l.AppendList Me.FuncArgs.Item(i).GenerateStackInstructions
    Next
    
    'Functions are all implemented as intrinsics. That is to say
    'the virtual machine doesn't actually make a function call.
    'Instead the functions themselves are implemented as VM instructions.
    'In real world scenarions, instrinsics are very fast but they are inflexible
    'because they need to be implemented in the compiler. A proper VM needs to be
    'able to make function calls.
    Select Case LCase(Me.FuncName)
        Case "sqr"
        
            l.Add "InSqr"
        
        Case "random"
            l.Add "InRnd"
        
        Case "round"
            l.Add "InRound"
        
        Case "abs"
            l.Add "InAbs"
                
        Case "sin"
            l.Add "InSin"
        Case "cos"
            l.Add "InCos"
        Case "tan"
            l.Add "InTan"
            
        Case "min", "max", "avg"
            
            'Push the number of arguments onto the stack
            l.Add "PushInt " & CStr(Me.FuncArgs.Count)
            
            If LCase(Me.FuncName) = "min" Then l.Add "InMin"
            If LCase(Me.FuncName) = "max" Then l.Add "InMax"
            If LCase(Me.FuncName) = "avg" Then l.Add "InAvg"
        
        Case Else
            Err.Raise vbObjectError + 2121, , Me.FuncName & " is currently not implemented as intrinsic VM function."
    End Select
    
    
    Set IExpressionTreeNode_GenerateStackInstructions = l
End Function



