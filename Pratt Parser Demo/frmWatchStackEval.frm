VERSION 5.00
Begin VB.Form frmWatchStackEval 
   Caption         =   "Form1"
   ClientHeight    =   8985
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   12150
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   12
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   599
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   810
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdExecNext 
      Caption         =   "Execute current instruction"
      Height          =   495
      Left            =   120
      TabIndex        =   9
      Top             =   1560
      Width           =   3615
   End
   Begin VB.CommandButton cmdExec 
      Caption         =   "Execute instructions"
      Height          =   495
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   3615
   End
   Begin VB.TextBox tboxDelay 
      Height          =   420
      Left            =   120
      TabIndex        =   6
      Text            =   "500"
      Top             =   480
      Width           =   3615
   End
   Begin VB.ListBox lboxVars 
      Height          =   3960
      Left            =   3840
      TabIndex        =   4
      Top             =   4800
      Width           =   2895
   End
   Begin VB.ListBox lboxStackContents 
      Height          =   3960
      Left            =   3840
      TabIndex        =   2
      Top             =   480
      Width           =   2895
   End
   Begin VB.ListBox lboxInstructions 
      Height          =   8460
      Left            =   6840
      TabIndex        =   0
      Top             =   480
      Width           =   5175
   End
   Begin VB.Timer tmrExec 
      Left            =   720
      Top             =   4320
   End
   Begin VB.Label Label4 
      Caption         =   "Delay"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   120
      Width           =   1455
   End
   Begin VB.Label Label3 
      Caption         =   "Variables"
      Height          =   255
      Left            =   3840
      TabIndex        =   5
      Top             =   4440
      Width           =   2175
   End
   Begin VB.Label Label2 
      Caption         =   "Stack contents"
      Height          =   375
      Left            =   3840
      TabIndex        =   3
      Top             =   0
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "Stack instructions"
      Height          =   375
      Left            =   6840
      TabIndex        =   1
      Top             =   0
      Width           =   1935
   End
End
Attribute VB_Name = "frmWatchStackEval"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private g_vm As New NiyaScriptVM
Private g_vars As VariableStore

Public Sub PrepVM(ByVal instructions As ListOfString, ByVal vars As VariableStore)
    g_vm.LoadInstructions instructions
    g_vm.LoadVariables vars.Clone
    
    Set g_vars = vars

    For i = 0 To instructions.Count - 1
        Me.lboxInstructions.AddItem instructions.Item(i)
    Next
    
    Me.lboxInstructions.AddItem "[End of Prog]"
    
    UpdateDisplays
End Sub

Private Sub cmdExec_Click()
    g_vm.ResetVMState
    
    g_vm.LoadVariables g_vars.Clone
    
    UpdateDisplays
    
    Me.tmrExec.Interval = Val(Me.tboxDelay.text)

End Sub

Private Sub cmdExecNext_Click()
    If g_vm.Completed Then
        g_vm.ResetVMState
        g_vm.LoadVariables g_vars.Clone
        UpdateDisplays
    Else
        Exec
    End If
    
End Sub


Private Sub lboxInstructions_Click()
    UpdateCurInstructionSelector
End Sub

Private Sub tmrExec_Timer()
    Exec
End Sub

Private Sub Exec()
    If Not g_vm.Completed Then
        g_vm.ExecuteNextInstruction
        UpdateDisplays
    Else
        Me.tmrExec.Interval = 0
    End If
End Sub

Private Sub UpdateDisplays()
    Dim stack As ArrayList
    Dim vars As ListOfVarInfo
    
    UpdateCurInstructionSelector
    
    Me.lboxStackContents.Clear
    Me.lboxVars.Clear
    
    Set stack = g_vm.GetStackContents
    Set vars = g_vm.GetVariables

    For i = 0 To stack.Count - 1
        Me.lboxStackContents.AddItem CStr(stack.Item(i))
    Next
    
    Me.lboxStackContents.ListIndex = Me.lboxStackContents.ListCount - 1
    
    For i = 0 To vars.Count - 1
        Me.lboxVars.AddItem vars.Item(i).VariableName & " = " & CStr(vars.Item(i).VariableValue)
    Next
    
    
End Sub

Private Sub UpdateCurInstructionSelector()
    Me.lboxInstructions.ListIndex = g_vm.ProgramCounter
    
    'If g_vm.ProgramCounter >= Me.lboxInstructions.ListCount Then
    '    Me.lboxInstructions.ListIndex = 0
    'Else
    '    Me.lboxInstructions.ListIndex = g_vm.ProgramCounter
    'End If
End Sub
