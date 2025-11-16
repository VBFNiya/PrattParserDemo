VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VariableStore"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'This is used to help with the evaluation
'of expressions by storing the values of all variables.
'Both the expression tree classes and the virtual machine use
'this class to substitute variable values into an expression
'when evaluating them.
'*****************************************
'Written By Niya(Oct,6 ,2021)
'*****************************************

Private g_variables As New Dictionary

Public Property Get Count() As Long
    Count = g_variables.Count
End Property

Public Sub ParseAssignments(ByVal varAssigns As String)
    '*********************************************************************
    'This sub parses variable assignment strings like this:-
    'myVar=89,myVar2=200...
    'It adds each variable and it's value to this class's data store
    '*********************************************************************
    Dim vars() As String
    Dim s As String
    Dim op() As String
    Dim varName As String
    Dim varVal As String
    Dim i As Long
    
    Set g_variables = New Dictionary
    
    'Remove any spaces
    varAssigns = Replace(varAssigns, " ", "")
    
    vars = Split(varAssigns, ",")
    
    For i = 0 To UBound(vars)
        op = Split(vars(i), "=")
        
        If UBound(op) <> 1 Then Err.Raise vbObjectError + 3300, , "Invalid assignment string."
                
        AddVariable op(0), Val(op(1))
    Next
End Sub

Public Sub AddVariable(ByVal varName As String, ByVal value As Variant)
    Dim info As New VarInfo
    
    info.VariableName = varName
    info.VariableValue = value
    
    g_variables.Add varName, info
End Sub

Public Function GetVariables() As ListOfVarInfo
    Dim i As Long
    
    Set GetVariables = New ListOfVarInfo
    For i = 0 To g_variables.Count - 1
        GetVariables.Add g_variables.GetItemByIndex(i)
    Next
End Function

Public Function GetVariableValue(ByVal varName As String, Optional ByRef out_value As Variant) As Boolean
    Dim info As VarInfo
    
    GetVariableValue = g_variables.TryGetItem(varName, info)
    
    If GetVariableValue Then
        out_value = info.VariableValue
    Else
        out_value = CDbl(0)
    End If
End Function

Public Function Clone() As VariableStore
    Set Clone = New VariableStore
    Dim list As ListOfVarInfo
    Dim i As Long
    
    Set list = Me.GetVariables()
    
    For i = 0 To list.Count - 1
        Clone.AddVariable list.Item(i).VariableName, list.Item(i).VariableValue
    Next
End Function
