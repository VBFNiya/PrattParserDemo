VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Dictionary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This class wraps the Collection class to provide a key based Dictionary
'The reason we don't use the Collection class directly is because
'of the tedious boiler On Error Resum Next boiler plate
'needed to check if a key exists. We provide a HasKey and
'a TryGetItem method so we can easily test for a key in the collection.

'VB6 is so fuckin retarded I swear to God!! They really expected us
'to want to write On Error Resume Next every fuckin time we check a Collection
'for a key? Whoever you are reading this, take my advice andleave this god-awful
'language! We don't have to deal with nonsense like this in VB.Net or C#.

'----------------------------------------------------------------
'Update(Oct, 11, 2021)
''----------------------------------------------------------------
'Changed the way TryGetItem works so it doesn't use an error trap.
'This way allows the program to run in the IDE with the Break in Class Module
'option selected in Tools->Options->General.
'Credit goes to wqweto@VBForums.com for this method.
'***********************************************************************************
'Written By Niya(Oct, 6, 2021)
'***********************************************************************************

Private g_items As New Collection

Public Sub Add(ByVal key As String, ByVal value As Variant)
    g_items.Add value, key
End Sub

Public Property Get Item(ByVal key As String) As Variant
    Assign g_items.Item(key), Item
End Property

Public Function GetItemByIndex(ByVal Index As Long) As Variant
    'We want zero based indexing.
    Assign g_items.Item(Index + 1), GetItemByIndex
End Function

Public Function TryGetItem(ByVal key As String, ByRef value As Variant) As Boolean
    'Another way of testing for the existence of a key
    '------------------------------------------------------------------------
    'On Error Resume Next
    '    Assign Me.Item(key), value
        
     '   If Err.Number Then TryGetItem = False Else TryGetItem = True
    'On Error GoTo 0
    '------------------------------------------------------------------------
    
    'This way of testing for the existence of a key doesn't require an
    'error trap.
    '**********************************************************************
    
    'We cant call TryGetValue on the ByRef value parameter directly. For some
    'strange reason beyond my understanding, this doesn't work. The value
    'doesn't propagate to the calling function. We must use a local variable
    'for the TryGetValue call and then assign it to the ByRef value
    'parameter.
    Dim v As Variant
    
    If modCollectionPatch.TryGetValue(g_items, key, v) Then
        TryGetItem = False
    Else
        Assign v, value
        
        TryGetItem = True
    End If
End Function

Public Function HasKey(ByVal key As String) As Boolean
    Dim v As Variant
    HasKey = TryGetItem(key, v)
End Function

Public Property Get Count() As Long
    Count = g_items.Count
End Property

Private Sub Assign(ByVal value As Variant, ByRef var As Variant)
    'Yet another reason VB6 is utter garbage....The Set statement!
    'This sub is needed for this Dictionary class to work with both
    'object types and non object types.
    '*****************************************************************
    If IsObject(value) Then
        Set var = value
    Else
        var = value
    End If
    
End Sub

