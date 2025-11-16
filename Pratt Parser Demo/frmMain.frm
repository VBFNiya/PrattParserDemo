VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form frmMain 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Pratt Parser Demo Version 3.0"
   ClientHeight    =   9765
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   13890
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   651
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   926
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdLdSample 
      Caption         =   "Load and evaluate next sample expression"
      Height          =   435
      Left            =   2280
      TabIndex        =   15
      Top             =   120
      Width           =   5175
   End
   Begin VB.CommandButton cmdShowStackEval 
      Caption         =   "Show stack evaluation"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   1920
      TabIndex        =   14
      Top             =   1920
      Width           =   2535
   End
   Begin VB.ListBox lboxStackInst 
      Height          =   9030
      Left            =   7680
      TabIndex        =   10
      Top             =   600
      Width           =   6015
   End
   Begin VB.TextBox tboxVars 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Text            =   "a=15,b=25,c=200"
      Top             =   1440
      Width           =   7335
   End
   Begin VB.CommandButton cmdGo 
      Caption         =   "Evaluate"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   435
      Left            =   120
      TabIndex        =   3
      Top             =   1920
      Width           =   1695
   End
   Begin VB.TextBox tboxExpr 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Text            =   "round(sqr(round((2a+3b+5c)/45)*3)*10)"
      Top             =   600
      Width           =   7335
   End
   Begin MSComctlLib.TreeView tvExpTree 
      Height          =   5415
      Left            =   120
      TabIndex        =   0
      Top             =   4200
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   9551
      _Version        =   393217
      LabelEdit       =   1
      LineStyle       =   1
      Style           =   7
      Appearance      =   1
   End
   Begin VB.Label Label7 
      Caption         =   "Stack eval result"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2760
      TabIndex        =   13
      Top             =   3360
      Width           =   2655
   End
   Begin VB.Label lblStackResult 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   2760
      TabIndex        =   12
      Top             =   3720
      Width           =   2535
   End
   Begin VB.Label Label4 
      Caption         =   "Stack instructions"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7800
      TabIndex        =   11
      Top             =   120
      Width           =   2295
   End
   Begin VB.Label Label5 
      Caption         =   "Variables"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label lblResult 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   3720
      Width           =   2535
   End
   Begin VB.Label Label3 
      Caption         =   "Result"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   3360
      Width           =   2295
   End
   Begin VB.Label lblExprFull 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   2880
      Width           =   7335
   End
   Begin VB.Label Label2 
      Caption         =   "Fully parenthesized"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   2520
      Width           =   2295
   End
   Begin VB.Label Label1 
      Caption         =   "Expression"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   1455
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private g_sampleIndex As Long
Private g_samples As New ListOfString

Private Sub cmdGo_Click()
    
    Dim pp As New PrattParser
    Dim tree As IExpressionTreeNode
    Dim vs As VariableStore
        
        
    On Error Resume Next
        'Err.Clear
        
        Set tree = pp.BuildTree(Me.tboxExpr.text, GetFuncDefs())
    
        If Err.Number = 0 Then
            Me.tvExpTree.Nodes.Clear
            
            Me.lblExprFull.Caption = tree.GetExpressionText(True)
            
            FillTreeView tree
            
        Else
            MsgBox Err.Description, vbCritical Or vbOKOnly
            Exit Sub
        
        End If

    On Error GoTo 0
    
    Set vs = GetVarStore()
    
    If Not vs Is Nothing Then
        On Error Resume Next
            Me.lblResult.Caption = tree.EvaluateTree(vs)
            Me.lblStackResult.Caption = VMEval(tree, vs)
            
            PrintInstructions tree.GenerateStackInstructions
            
            'Catch overflow error
            If Err.Number = 6 Then
                Me.lblResult.Caption = "Overflow"
                Me.lblStackResult.Caption = "Overflow"
            Else
                If Err.Number <> 0 Then MsgBox "Caught an error: " & Err.Description
            End If
            
        On Error GoTo 0
    Else
        MsgBox "Error parsing variable assignment statements.", vbOKOnly Or vbCritical
    End If
        
End Sub
Private Sub PrintInstructions(ByVal instList As ListOfString)
    
    Me.lboxStackInst.Clear
    For i = 0 To instList.Count - 1
        Me.lboxStackInst.AddItem instList.Item(i)
    Next

End Sub

Private Function VMEval(ByVal tree As IExpressionTreeNode, ByVal vars As VariableStore)
    
    Dim vm As New NiyaScriptVM
    
    vm.LoadVariables vars
    vm.LoadInstructions tree.GenerateStackInstructions
    vm.ExecuteAllInstructions
    VMEval = vm.PeekStack
    
End Function

Private Function GetVarStore() As VariableStore
    Dim vs As New VariableStore
    
    On Error Resume Next
        vs.ParseAssignments Me.tboxVars.text
    
        If Err.Number <> 0 Then
            Set GetVarStore = Nothing
        Else
            Set GetVarStore = vs
        End If
    On Error GoTo 0
    
End Function

Private Sub FillTreeView(ByVal expNode As IExpressionTreeNode, Optional ByVal parentNode As node = Nothing)
        
    Dim childExpNodes As Collection
    Dim curNode As node
        
    If Not (parentNode Is Nothing) Then
        Set curNode = Me.tvExpTree.Nodes.Add(parentNode, tvwChild, , expNode.GetDisplayText)
    Else
       Set curNode = Me.tvExpTree.Nodes.Add(, , , expNode.GetDisplayText)
    End If
            
    Set childExpNodes = expNode.GetChildNodes()
    
    For i = 1 To childExpNodes.Count
        FillTreeView childExpNodes.Item(i), curNode
    Next

End Sub

Private Sub cmdLdSample_Click()
    NextSample
    cmdGo_Click
End Sub

Private Sub cmdShowStackEval_Click()
    Dim pp As New PrattParser
    Dim tree As IExpressionTreeNode
    Dim f As New frmWatchStackEval
    
    On Error GoTo 10
        Set tree = pp.BuildTree(Me.tboxExpr.text, GetFuncDefs)
        f.PrepVM tree.GenerateStackInstructions, GetVarStore()
    On Error GoTo 0
        
    f.Show , Me
    
    Exit Sub
10
    MsgBox Err.Description, vbCritical Or vbOKOnly

End Sub
Private Sub CreateSamples()
    With g_samples
        .Add "-23"
        .Add "--23"
        .Add "---23"
        .Add "-----------23"
        .Add "-a--b+-c-3+-4+-5+-7+-2+-12+-22+-3+-32--90-22-67-+40"
        .Add "24+1"
        .Add "23+22+100"
        .Add "22/7"
        .Add "10 mod 7"
        .Add "15 mod 6 mod 2"
        .Add "a+b+c"
        .Add "2a"
        .Add "10b"
        .Add "10b/c"
        .Add "12(a+b+c)"
        .Add "12(2a+3b+4c)"
        .Add "12(2a+3b+4c)/9"
        .Add "round(12(2a+3b+4c)/9)"
        .Add "round(10b/c)"
        .Add "2a+2b"
        .Add "2a+2b+2c+200"
        .Add "(10^2)/3"
        .Add "min(23,100,4)"
        .Add "max(23,100,4)"
        .Add "avg(23,100,4)"
        .Add "round((10^2)/3)"
        .Add "Sqr(900)"
        .Add "(sqr(9007)*a*b)/c"
        .Add "max(round((sqr(9007)*a*b)/c)*20,344,4000,2377)"
        .Add "abs((round(avg(2a+3b+9c,90,22,56,2000,569,2231))*-12)/4)"
        .Add "avg(23,78,90,334,67,12,56,23,78,23,76,12,89,23,900,234,12,2,3.5,90.56,45.45)"
        .Add "avg(sqr(90),sqr(23),sqr(34),sqr(90),sqr(23),sqr(90^2),sqr(45))"
        .Add "round(12.4)"
        .Add "round(12.9)"
    End With
End Sub

Private Sub NextSample()
    
    If g_sampleIndex >= g_samples.Count Then g_sampleIndex = 0
    
    Me.tboxExpr.text = g_samples.Item(g_sampleIndex)
    
    g_sampleIndex = g_sampleIndex + 1
End Sub

Private Sub Form_Load()
    CreateSamples
End Sub
