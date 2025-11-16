VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Lexer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This class is responsible for breaking up an expression string into a
'series of tokens. For example take the following expression:-
'10 + 34 - x
'It would be broken up into the following tokens:-
'[10] [+] [34] [-] [x]
'This is the very first thing that must happen in the series of steps
'that leads to the construction of an expression tree. Note that
'almost no validation is performed at this stage though there is nothing wrong with
'doing so. Typically you'd want to reject tokens that don't belong to your language
'or expression. I chose to let the next stage take care of that but we could have done
'it at this stage too.

'The only validation I perform at this stage is to make sure
'decimal tokens don't contain multiple decimal points. Eg. 12.2.3 would be
'rejected at this stage.
'*******************************************************************************************
'Written By Niya(Oct 6, 2021)
'*******************************************************************************************

Private g_curIndex As Long

Private g_expr As String

Public Function BreakIntoTokens(ByVal expression As String) As String()
    Dim c As String
    Dim colStr As New Collection
    Dim s() As String
    
    'I'm using zero-based indexing because one-based
    'indexing is just retarded. Just one of the many
    'horrible things about VB6
    g_curIndex = 0
    
    g_expr = expression
    
    Do While Not IsEndOfString()
        c = PeekChar()
        
        If c = " " Then
            'Ignore whitespace
            Call ReadChar
        
        ElseIf IsLetter(c) Then
            'Parse sequences with only letters
            'as a token.
            colStr.Add ParseText()
        
        ElseIf IsDigit(c) Or c = "." Then
            
            'Parse numbers, even if they contain
            'decimal fractions or are decimal fractions eg. 2.56 or .790
            colStr.Add ParseDecimalNumber()
        Else
            'This is a single character symbol like the +  or * operators.
            colStr.Add ReadChar()
        End If
    Loop

    ReDim s(0 To colStr.Count - 1)
    
    For i = 1 To colStr.Count
        s(i - 1) = colStr.Item(i)
    Next
    BreakIntoTokens = s
End Function

Private Function ParseText() As String
    Do While Not IsEndOfString()
        Dim c As String: c = PeekChar()
        
        If Not IsLetter(c) Then Exit Do
        
        ParseText = ParseText & ReadChar()
    Loop
End Function

Private Function ParseDecimalNumber() As String

    Dim fraction As Boolean
    Dim sb As String
    Dim c As String
    
    fraction = False
    
    Do While Not IsEndOfString()
        c = PeekChar()
        
        If IsDigit(c) Or c = "." Then
            If c = "." Then
                If fraction Then
                    Err.Raise vbObjectError + 13000, , "Invalid number. Cannot have two decimal points in number."
                Else
                    fraction = True
                End If
            End If
            
        Else
            Exit Do
        End If
'
        sb = sb & ReadChar()
    Loop
    
    ParseDecimalNumber = sb
  '
End Function

Private Function IsEndOfString() As Boolean
    IsEndOfString = g_curIndex >= Len(g_expr)
End Function

Private Function ReadChar() As String
    If g_curIndex >= Len(g_expr) Then ReadChar = "": Exit Function
        
    ReadChar = GetChar(g_expr, g_curIndex)
    g_curIndex = g_curIndex + 1
End Function

Private Function PeekChar() As String
    If g_curIndex >= Len(g_expr) Then PeekChar = "": Exit Function
    PeekChar = GetChar(g_expr, g_curIndex)
End Function

Private Function IsDigit(ByVal s As String) As Boolean
    IsDigit = AscW(s) >= 48 And AscW(s) <= 57
End Function

Private Function IsLetter(ByVal s As String) As Boolean
    IsLetter = (AscW(s) >= 65 And AscW(s) <= 90) Or (AscW(s) >= 97 And AscW(s) <= 122)
End Function

Private Function GetChar(ByVal s As String, ByVal offset As Long)
    'We are using zero based indexing.
    GetChar = Mid(s, offset + 1, 1)
End Function

