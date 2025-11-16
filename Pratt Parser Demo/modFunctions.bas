Attribute VB_Name = "modFunctions"
'This intrinsic functions of the virtual machine are implemented here.
'************************************************************************
'Written By Niya(Oct 6, 2021)
'************************************************************************

Public Function GetFuncDefs() As FunctionDefinitions
    'Define the functions we have implemented.
    'This function is called when we need to tell the
    'parser what functions can be expected in an expression.
    'A FunctionDefinition object is returned which the PrattParser
    'class can take as a parameter in it's BuildTree method.
    '**************************************************************
    
    Dim fn As New FunctionDefinitions
    
    '-1 means unlimited parameters
    fn.AddFunc "sin", 1
    fn.AddFunc "cos", 1
    fn.AddFunc "tan", 1
    fn.AddFunc "sqr", 1
    fn.AddFunc "round", 1
    fn.AddFunc "abs", 1
    fn.AddFunc "min", -1
    fn.AddFunc "max", -1
    fn.AddFunc "avg", -1
    fn.AddFunc "random", 2
    
    Set GetFuncDefs = fn
End Function


Public Function Min(ByVal values As ListOfDouble) As Double
    Dim i As Long
        
    If values.Count = 0 Then Min = 0: Exit Function
        
    Min = values.Item(0)
    For i = 0 To values.Count - 1
        If values.Item(i) < Min Then Min = values.Item(i)
    Next

End Function

Public Function Max(ByVal values As ListOfDouble) As Double
    Dim i As Long
    
    If values.Count = 0 Then Max = 0: Exit Function
    
    Max = values.Item(0)
    For i = 0 To values.Count - 1
        If values.Item(i) > Max Then Max = values.Item(i)
    Next

End Function

Public Function Avg(ByVal values As ListOfDouble) As Double
    Dim i As Long
    Dim sum As Long
    
    If values.Count = 0 Then Avg = 0: Exit Function
    
    For i = 0 To values.Count - 1
        sum = sum + values.Item(i)
    Next
    
    Avg = sum / values.Count
End Function

Public Function Random(ByVal Min As Long, ByVal Max As Long) As Long
    Random = Int((Max - Min + 1) * Rnd + Min)
End Function
