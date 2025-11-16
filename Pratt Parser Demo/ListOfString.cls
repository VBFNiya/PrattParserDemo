VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ListOfString"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'The poor man's generics
'This class wraps the ArrayList class to create
'a strongly typed collection class.
'This one is for the String type.
'***********************************
'Written By Niya(Oct 6, 2021)
'***********************************

Private g_nodes As New ArrayList

Public Sub Add(ByVal value As String)
    g_nodes.Add value
End Sub

Public Property Get Count() As Long
    Count = g_nodes.Count
End Property

Public Sub Remove(ByVal index As Long)
    g_nodes.Remove index
End Sub

Public Function AppendList(ByVal list As ListOfString) As ListOfString
    For i = 0 To list.Count - 1
        Me.Add list.Item(i)
    Next

    Set AppendList = Me
End Function

Public Property Get Item(ByVal index As Long) As String
    Item = g_nodes.Item(index)
End Property

