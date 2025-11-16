VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "PrattParser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This could be considered the beating heart of this program.
'It is an implmentation of the Pratt Parsing algorithm. It was invented by
'Vaughan Pratt specifically for dealing with operator precidence in a easy way.
'It is also excellect at parsing complicated programming language grammers
'while also making it easy to report syntax errors.
'Like it's more famous cousin, recursive decent parsing, this is an excellent
'algorithm for hand-coding parsers for programming languages.
'*******************************************************************
'Written By Niya(Oct, 6, 2021)
'*******************************************************************

Private g_tokens() As String

Private g_funcDefs As FunctionDefinitions

Private g_curTokenIndex As Long

Public Function BuildTree(ByVal expression As String, Optional ByVal functionDefs As FunctionDefinitions = Nothing) As IExpressionTreeNode
    g_tokens = GetTokens(expression)
    
    Set g_funcDefs = functionDefs
    
    g_curTokenIndex = 0
    
    Set BuildTree = ParseExpression(0)
    
    'There should not be any tokens left. If any tokens remain then
    'it means that parser didn't know how to parse them which means that
    'there is a syntax error in the expression.
    If Not EndOfStream() Then
        ThrowParseError "Unexpected token: " & PeekToken()
    End If
End Function

Private Function ParseExpression(ByVal bindingPower As Long) As IExpressionTreeNode
    Dim token As String
    Dim left As IExpressionTreeNode
    Dim newLeft As IExpressionTreeNode
    
    token = ReadToken()
    
    If token = "" Then ThrowParseError "Unexpected end of expression."
    
    'This has the potential to become the left side of a binary expression
    'like 2 * 10
    Set left = ParsePrefix(token)
    
    Do Until EndOfStream()
        'Take a peek at the next token. We expect it to be
        'an infix token like a binary operator such as the addition(+)
        'operator. It could also be a non-operator like a closing parenthesis
        'which is also valid as long as it has a binding power of 0
        token = PeekToken()
        
        'If the current token is an operator then it should have a binding power, which
        'is how we control precidence. If the binding power of the current
        'operator is greater that the binding power of the operator of the previously
        'parsed sub-expression then we try to combine both the previous sub-expression
        'and the sub-expression following the current operator as a binary
        'expression with both sub-expressions as the left and right operands
        If GetInfixBP(token) > bindingPower Then
            
            'Try to parse the next sub-expression after the current
            'token which we hope is an operator that is recognized
            Set newLeft = ParseInfix(left, ReadToken())
            
            'There should never be any token with a non-zero binding power
            'that cannot be parsed into a sub expression. If that happens then
            'it means you made a mistake somewhere. Non-binary non-operator tokens
            'like a closing parenthesis should always have a binding power of 0
            'so we can never get here.
            If newLeft Is Nothing Then
                ThrowParseError "Unknown binary operator: " & token
            Else
                Set left = newLeft
            End If
        
        Else
            Exit Do
        End If
    Loop
    
    Set ParseExpression = left
End Function

Private Function ParsePrefix(ByVal token As String) As IExpressionTreeNode
    'The parsing of every expression begins in here. This parses things found
    'at the beginning of expressions like variables, constants and function calls.
    'It also parses unary operators like negation(-).
    '************************************************
    
    'All this would be uncessary if we had
    'block scoping in VB6. What a fucking pain in the
    'ass this is!
    Dim varNode As VariableExpressionNode
    Dim decNode As DecimalExpressionNode
    Dim unaryNode As UnaryExpressionNode
    Dim subExpr As IExpressionTreeNode
    Dim t As String
        
    '------------------------------------------------------------------
    'Every block within the following If statement
    'could be considered a parselet. You could model them
    'as parselet classes and just plug them into the parser if you wanted
    'to make it very easy to extend the expression grammer without ever having
    'to touch the code inside this class
    '------------------------------------------------------------------
    
    'Parse variable nodes
    If IsVariable(token) Then
        Set varNode = New VariableExpressionNode
        
        varNode.VariableName = token
        Set ParsePrefix = varNode
    
    'Parse floating point constant nodes
    ElseIf IsNumber(token) Then
        Dim nextToken As String
        Set decNode = New DecimalExpressionNode
        
        decNode.DecimalValue = CDbl(token)
        
        nextToken = PeekToken()
        
        'Allow implicit multiplication.
        'This allows us to parse expressions like "2a + 3(a+b)"
        If nextToken <> "" And (IsVariable(nextToken) Or nextToken = "(") Then
            Dim mulNode As New BinaryExpressionNode
            
            mulNode.Operator = "*"
            Set mulNode.LeftOperand = decNode
            Set mulNode.RightOperand = ParseExpression(GetInfixBP("*"))
            Set ParsePrefix = mulNode
        Else
            Set ParsePrefix = decNode
        End If
    
    'Parse function calls
    ElseIf IsFunctionName(token) Then
            
        Set ParsePrefix = ParseFuncCall(token)
    
    'Parse unary expressions
    ElseIf token = "-" Or token = "+" Then
        
        Set unaryNode = New UnaryExpressionNode
        unaryNode.Operator = token
        
        'Parse the subexpression, taking into account the
        'precidence of the unary operator
        Set unaryNode.operand = ParseExpression(GetPrefixBP(token))
    
        Set ParsePrefix = unaryNode
    ElseIf token = "(" Then
        
        'Parse whatever expression comes after the parenthesis.
        Set subExpr = ParseExpression(0)
        
        'Look for the closing parenthesis
        t = ReadToken
        
        'If there isn't a closing parenthesis after the expression
        'then this is a syntax error
        If t = "" Or t <> ")" Then ThrowParseError "Expected ')'"
        
        Set ParsePrefix = subExpr
    Else
        'If we end up here then that means there
        'is a syntax error somewhere in the expression
        ThrowParseError "Unexpected token: " & token
    End If

End Function

Private Function ParseInfix(ByVal left As IExpressionTreeNode, ByVal token As String) As IExpressionTreeNode
    
    Dim bp As Long
    Dim binNode As BinaryExpressionNode
    
    '--------------------------------------------------------------------------------
    'Just like inside ParsePrefix function, the following If block can also be modeled
    'as parselets classes, either a single one or one for each infix token.
    '--------------------------------------------------------------------------------

    Select Case LCase(token)
        'We deal with the binary operators here
        Case "+", "-", "/", "*", "mod", "^"
        
            'Get the binding power of the operator. This is how
            'precidence is controlled. The higher the binding power
            'the higher precidence the operator has.
            bp = GetInfixBP(token)
            
            Set binNode = New BinaryExpressionNode
                    
            binNode.Operator = token
            Set binNode.LeftOperand = left
            
            'We want the exponent operator to be right
            'associative so we subtract 1 from the binding power
            'before calling ParseExpression. Very simple.
            If token = "^" Then bp = bp - 1
            
            Set binNode.RightOperand = ParseExpression(bp)
        
            Set ParseInfix = binNode
    End Select
End Function

Private Function ParseFuncCall(ByVal token As String) As FuncCallExpressionNode
    Dim fnInfo As FuncInfo
    Dim funcNode As New FuncCallExpressionNode
    Dim argCnt As Long 'Number of args parsed
    
    'Get the name of the function being called
    funcNode.FuncName = LCase(token)
    
    'Get information about this function such
    'as the number of parameters it has.
    g_funcDefs.TryGetInfo token, fnInfo
        
    'Look for the open parenthesis after the function name
    ReadExpectSingleToken "(", "Invalid function call syntax."
    
    'If the function has no parameters then...
    If fnInfo.NumberOfParameters = 0 Then
        
        'Look for a closing bracket. A function with no parameters
        'should be called like this: MyFunc()
        ReadExpectSingleToken ")", token & " function has no parameters."
    
    ElseIf fnInfo.NumberOfParameters > 0 Then
        
        'If the function has parameters then we parse each one...
        For i = 1 To fnInfo.NumberOfParameters
            
            'Parse function argument
            funcNode.FuncArgs.Add ParseExpression(0)
            
            'If there are more parameters then we should expect a
            'comma before the next argument.
            If i < fnInfo.NumberOfParameters Then
                ReadExpectSingleToken ",", token & " function has more parameters."
            End If
        Next
        
        'Look for the closing parenthesis after all the arguments of the function call
        ReadExpectSingleToken ")", token & " function has less parameters."
        
    Else
        
        'We allow for functions that can take
        'anywhere from 0 to an unlimited number or arguments. If the first
        'token is a closing bracket then it means the function is being called
        'with no parameters.
        If Not ReadIfNextTokenIs(")") Then
            Do
                'Parse argument
                funcNode.FuncArgs.Add ParseExpression(0)
                
                'If the next token is a closing bracket then it
                'means we are not passing any more arguments. However, if
                'it's not a closing bracket then.....
                If ReadIfNextTokenIs(")") Then
                    Exit Do
                Else
                    'It MUST be the comma preceding the next argument
                    If Not ReadIfNextTokenIs(",") Then
                        ThrowParseError "Invalid token in function call. Expected ','"
                    End If
                End If
            Loop
        End If
    End If
    Set ParseFuncCall = funcNode
End Function


Private Function GetInfixBP(ByVal token As String) As Long
    'This function gets the binding power of an infix token
    'such as the binary operators.
    'Binding power is what controls operator precidence.
    'The higher the binding power, the higher the precidence
    'of the operator
    '********************************************************
        
    Select Case LCase(token)
        Case "^"
            GetInfixBP = 50
        Case "*", "/", "mod"
            GetInfixBP = 40
        Case "+", "-"
            GetInfixBP = 35
    End Select
End Function

Private Function GetPrefixBP(ByVal token As String)
    'This function gets the binding power of an prefix token
    'such as a unary operator.
    '********************************************************
    Select Case LCase(token)
        'Set the precidence of unary operators.
        Case "+", "-"
            
            'Notice that we set them to lower precidence than the
            'binary exponent operator which has a binding power
            'of 50. Arbitary control of unary precidence like this
            'is very tricky to achieve using other types of shift-reduce
            'parsers.
            GetPrefixBP = 45
    End Select
End Function

Private Function ReadIfNextTokenIs(ByVal expectedToken As String) As Boolean
    'This function is used when we expect more than one kind of token to
    'come next. For example, in a function call after an argument either
    'a comma can come next to pass another argument or a closed bracket can come
    'if no more arguments are being passed. We call this function to test for each
    'one and it would return True and consume the token when it finds the token
    'expected.
    '******************************************************************************
    Dim t As String
    
    t = PeekToken()
    
    If LCase(t) = LCase(expectedToken) Then
        ReadIfNextTokenIs = True
        ReadToken
    Else
        ReadIfNextTokenIs = False
    End If
    
End Function

Private Sub ReadExpectSingleToken(ByVal expectedToken As String, Optional ByVal extraErrorInfo As String = "")
    'If there is only one kind of token we expect, this function checks for that token and throws an
    'error if it's not found as this would be a syntax error. If the token is found, it consumes it.
    '************************************************************************************************
    Dim t As String
    Dim msg As String
    
    t = ReadToken()
    
    If LCase(t) <> LCase(expectedToken) Then
        msg = "Invalid token: '" & t & "' Expected '" & expectedToken & "'"
        
        If extraErrorInfo <> "" Then
            msg = extraErrorInfo & vbCrLf & msg
        End If
        
        ThrowParseError msg
    End If
End Sub

Private Function ReadToken() As String
    'Read the next token
    '**********************
    Dim t As String
    
    t = PeekToken()
    
    If t <> "" Then g_curTokenIndex = g_curTokenIndex + 1
    
    ReadToken = t
End Function

Private Function PeekToken() As String
    'Read the next token without consuming it
    '*****************************************
    
    If EndOfStream() Then Exit Function
    
    PeekToken = g_tokens(g_curTokenIndex)
End Function

Private Function EndOfStream() As Boolean
    EndOfStream = g_curTokenIndex > UBound(g_tokens)
End Function

Private Function GetTokens(ByVal expression As String) As String()
    Dim l As New Lexer
    
    GetTokens = l.BreakIntoTokens(expression)
End Function

Private Function IsFunctionName(ByVal text As String) As Boolean
        
    'Search the function definition object for
    'the function...
    If Not g_funcDefs Is Nothing Then
        IsFunctionName = g_funcDefs.IsFuncDefined(text)
    Else
        IsFunctionName = False
    End If

End Function

Private Function IsTextOperator(ByVal text As String) As Boolean
    Select Case LCase(text)
        Case "mod"
            IsTextOperator = True
        Case Else
            IsTextOperator = False
    End Select
End Function

Private Function IsNumber(ByVal s As String) As Boolean
    Dim c As String
    
    'We start with the assumption that the
    'String is a number.
    IsNumber = True
    
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        
        If Not IsDigit(c) Then
            If c <> "." Then
                IsNumber = False: Exit Function
            End If
        End If
        
    Next
End Function

Private Function IsVariable(ByVal s As String) As Boolean
    Dim c As String
    
    'To prevent accidentally parsing function calls and text operators like MOD
    'as variable references
    If IsFunctionName(s) Or IsTextOperator(s) Then IsVariable = False: Exit Function
    
    'We start with the assumption that the
    'String is a just text.
    IsVariable = True
    
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        
        If Not IsLetter(c) Then
            IsVariable = False: Exit Function
        End If
        
    Next


End Function

Private Function IsDigit(ByVal s As String) As Boolean
    IsDigit = AscW(s) >= 48 And AscW(s) <= 57
End Function

Private Function IsLetter(ByVal s As String) As Boolean
    IsLetter = (AscW(s) >= 65 And AscW(s) <= 90) Or (AscW(s) >= 97 And AscW(s) <= 122)
End Function

Private Sub ThrowParseError(ByVal message As String)
    Err.Raise vbObjectError + 31000, , message
End Sub

