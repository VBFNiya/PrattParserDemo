VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "NiyaScriptVM"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'This is my own implementation of a stack based virtual machine for
'executing instructions. It's design is inspired by real world virtual machines
'like VB6's own P-code engine or Java's bytecode VM.

'Note that this VM is not optimized for speed nor is it fully featured.
'It's meant to be a demo of how such a stack machine can be implemented.
'Using binary opcodes for instructions instead of decoding strings
'would be the most immediate way to vastly improve the performance
'of this VM.
'**********************************************************************************
'Created by Niya(Oct, 4th, 2021)
'**********************************************************************************

'Stack memory for the VM
Private g_stackMem As New stack

'Variables that are not stored on the stack
Private g_variables As New VariableStore

'Instructions the VM will execute
Private g_instructions As New ListOfString

'This is the program counter
Private g_PC As Long

Public Sub LoadInstructions(ByVal instructions As ListOfString)
    If instructions Is Nothing Then Err.Raise vbObjectError + 1340, , "Invalid argument. Instruction list cannot be null"
    
    Set g_instructions = instructions
    g_PC = 0
End Sub

Public Sub LoadVariables(ByVal vars As VariableStore)
    If vars Is Nothing Then Err.Raise vbObjectError + 1340, , "Invalid argument. Variable store reference cannot be null"
    
    Set g_variables = vars
End Sub

Public Function PeekStack() As Variant
    'This function lets you peek at the value
    'currently on top of the stack. It can be used
    'to get the result of an evaluation
    'of a mathematical expression.
    '*********************************************
    If g_stackMem.Count > 0 Then
        PeekStack = g_stackMem.Peek
    Else
        PeekStack = CDbl(0)
    End If
End Function

Public Function GetStackContents() As ArrayList
    Set GetStackContents = New ArrayList
    
    For i = 0 To g_stackMem.Count - 1
        GetStackContents.Add g_stackMem.Item(i)
    Next
End Function

Public Function GetVariables() As ListOfVarInfo
    Set GetVariables = g_variables.GetVariables
End Function

Public Sub ExecuteAllInstructions()
    Do Until Me.Completed
        Me.ExecuteNextInstruction
    Loop
End Sub

Public Sub ExecuteNextInstruction()
    Dim inst As String
    Dim op As String
    
    If g_PC < g_instructions.Count Then
        DecodeInstruction g_instructions.Item(g_PC), inst, op
        InterpretInstruction inst, op
        
        g_PC = g_PC + 1
    End If
End Sub

Public Sub ResetVMState()
    g_PC = 0
    
    Set g_stackMem = New stack
    Set g_variables = New VariableStore
End Sub

Public Property Get ProgramCounter() As Long
   ProgramCounter = g_PC
End Property

Public Property Get Completed() As Boolean
    'If the program is counter greater that the number
    'of instructions then it means we have no more
    'instructions to execute.
    Completed = g_PC >= g_instructions.Count
End Property

Private Sub InterpretInstruction(ByVal inst As String, ByVal op As Variant)
    'The instruction set for this VM is implemented in here
    '*********************************************************
    Dim l As Double
    Dim r As Double
    Dim value As Variant
    Dim args As ArrayList
    
    '--------------------------------------------------------------------------------------
    'Note: The instrinsics InMin, InMax, and InAvg can take an unlimited
    'number of parameters. To facilitate this, these instructions expect
    'the number of arguments being passed to be on top of the
    'stack before the actual arguments:
    '=========================================================================
    'g_stackMem.Push Min(ToListOfDouble(PopArguments(g_stackMem.Pop)))
    '=========================================================================
    'The above is how the InMin instruction is implemented. It pops the top
    'of the stack and that value, which is expected to be the number of arguments,
    'is passed to PopArguments which will pop all the arguments into an ArrayList.
    'ToListOfDouble is then called to convert that ArrayList to a ListOfDouble object
    'which is then passed to the Min function in modFunctions. The result of that call
    'is then pushed onto the stack.
    '--------------------------------------------------------------------------------------
    
    
    Select Case LCase(inst)
        Case LCase("PushDouble")
            g_stackMem.Push CDbl(op)
        
        Case LCase("PushInt")
            g_stackMem.Push CInt(op)
        
        Case LCase("PushVariable")
            
            If g_variables.GetVariableValue(op, value) Then
                g_stackMem.Push value
            Else
                'If variable doesn't exist, we push a default
                'value onto the stack
                g_stackMem.Push CDbl(0)
            End If
        
        Case LCase("Add")
            g_stackMem.Push CDbl(g_stackMem.Pop) + CDbl(g_stackMem.Pop)
        
        Case LCase("Sub")
            r = g_stackMem.Pop
            l = g_stackMem.Pop
            
            g_stackMem.Push l - r
            
        Case LCase("Div")
            r = g_stackMem.Pop
            l = g_stackMem.Pop
            
            g_stackMem.Push l / r
        
        Case LCase("Mul")
            r = g_stackMem.Pop
            l = g_stackMem.Pop
            
            g_stackMem.Push l * r

            
        Case LCase("Mod")
            r = g_stackMem.Pop
            l = g_stackMem.Pop
            
            g_stackMem.Push l Mod r
        
        Case LCase("Exp")
            
            r = g_stackMem.Pop
            l = g_stackMem.Pop
            
            g_stackMem.Push l ^ r
        
        Case LCase("UnaryNeg")
            g_stackMem.Push g_stackMem.Pop * -1
            
        Case LCase("InMin")
            g_stackMem.Push Min(ToListOfDouble(PopArguments(g_stackMem.Pop)))
        
        Case LCase("InMax")
            g_stackMem.Push Max(ToListOfDouble(PopArguments(g_stackMem.Pop)))

        Case LCase("InAvg")
            g_stackMem.Push Avg(ToListOfDouble(PopArguments(g_stackMem.Pop)))
                
        Case LCase("InSqr")
            g_stackMem.Push Sqr(g_stackMem.Pop)
        
        Case LCase("InRnd")
            Set args = PopArguments(2)
            
            g_stackMem.Push Random(args.Item(0), args.Item(1))
        
        Case LCase("InRound")
            g_stackMem.Push Round(g_stackMem.Pop)
        
        Case LCase("InAbs")
            g_stackMem.Push Abs(g_stackMem.Pop)
        Case LCase("InSin")
            g_stackMem.Push Sin(g_stackMem.Pop)
        
        Case LCase("InCos")
            g_stackMem.Push Cos(g_stackMem.Pop)
        
        Case LCase("InTan")
            g_stackMem.Push Tan(g_stackMem.Pop)
        
        Case Else
            
            Err.Raise vbObjectError + 14500, , "Invalid virtual machine instruction: " & inst
    End Select
End Sub

Private Function PopArguments(ByVal numArgs As Long) As ArrayList
    Dim list As New ArrayList
    
    For i = 1 To numArgs
        list.Add g_stackMem.Pop
    Next
    Set PopArguments = list
End Function

Private Function ToListOfDouble(ByVal a As ArrayList) As ListOfDouble
    Dim list As New ListOfDouble
    
    For i = 0 To a.Count - 1
        list.Add CDbl(a.Item(i))
    Next
    
    Set ToListOfDouble = list
End Function

Private Sub DecodeInstruction(ByVal instruction As String, ByRef inst As String, ByRef op As Variant)

    Dim s() As String
    
    s = Split(instruction, " ")
    
    inst = s(0)
    
    If UBound(s) = 1 Then
        op = s(1)
    Else
        op = Empty
    End If
    
End Sub
