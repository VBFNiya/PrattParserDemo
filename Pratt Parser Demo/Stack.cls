VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Stack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This class wraps our ArrayList class to create
'a stack where we can push and pop values.
'******************************************
'Written By Niya(Oct 6, 2021)
'******************************************

Private g_values As New ArrayList

Public Sub Push(ByVal value As Variant)
    g_values.Add value
End Sub

Public Function Peek() As Variant
    Assign g_values.Item(g_values.Count - 1), Peek
End Function

Public Function Pop() As Variant
    Assign Me.Peek, Pop
    
    g_values.Remove g_values.Count - 1
End Function


Public Property Get Count() As Long
    Count = g_values.Count
End Property

Public Property Get Item(ByVal index As Long) As Variant
    Assign g_values.Item(index), Item
End Property

Private Sub Assign(ByVal value As Variant, ByRef var As Variant)
    
    If IsObject(value) Then
        Set var = value
    Else
        var = value
    End If
    
End Sub

