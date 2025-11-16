VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ArrayList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This exposes the Collection class
'as a simple array type class where you
'add, remove and retrieve items only by index
'Essentially it hides the Collection class's
'ability to reference items by key
'*************************************************
'Written by Niya(Oct, 6, 2021)
'*************************************************

Private g_items As New Collection

Public Sub Add(ByVal value As Variant)
    g_items.Add value
End Sub

Public Sub Remove(ByVal index As Long)
    'Use zero based indexing because 1 based indexing
    'is fuckin retarded
    g_items.Remove index + 1
End Sub

Public Property Get Item(ByVal index As Long) As Variant
    'Use zero based indexing because 1 based indexing
    'is fuckin retarded
    
    Assign g_items.Item(index + 1), Item
End Property

Public Property Get Count() As Long
    Count = g_items.Count
End Property

Private Sub Assign(ByVal value As Variant, ByRef var As Variant)
    'This is necessary to handle both objects and non-objects
    'because of the massive retardedness that is the Set statement.
    If IsObject(value) Then
        Set var = value
    Else
        var = value
    End If
    
End Sub


