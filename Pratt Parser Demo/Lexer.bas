Attribute VB_Name = "Lexer"

Public Function IsDigit(ByVal s As String) As Boolean
    IsDigit = AscW(s) >= 48 And AscW(s) <= 57
End Function

Public Function IsLetter(ByVal s As String) As Boolean
    IsLetter = (AscW(s) >= 65 And AscW(s) <= 90) Or (AscW(s) >= 97 And AscW(s) <= 122)
End Function

