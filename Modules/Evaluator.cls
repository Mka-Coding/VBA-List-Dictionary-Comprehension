VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Evaluator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Enum Errors
    NotDefine = 10008
    AlreadyDefine = 10013
    Unpack = 10014
    Unexpected = 10015
    Index = 10016
End Enum
Private Variables_ As Dict

Public Function EvaluateExpression(ByRef Expression As String, Optional ByRef PrintAst As Boolean = False) As Object
    Set EvaluateExpression = VBA.CreateObject("Scripting.Dictionary")
    EvaluateExpression.Add "expression", VBA.Trim$(Expression)
    
    If VBA.Trim$(Expression) = "" Then
        EvaluateExpression.Add "evaluation", Null
    Else
        Dim Ast As Object, Parser As New Parser
        Set Ast = Parser.Parse(Expression)
        
        If PrintAst Then
            Dim Printer As New Printer
            Debug.Print Printer.Prettify(Ast, 2)
        End If
        
        EvaluateExpression.Add "evaluation", Eval(Ast)()
    End If
End Function

Private Function Eval(ByVal Ast As Object) As VariantType
    Set Eval = New VariantType
    Select Case Ast("type")
        Case "literal"
            Let Eval = Ast("value")
        Case "identifier"
            If Not Variables_.ContainsKey(Ast("name")) Or VBA.IsNull(Variables_(Ast("name"))) Then
                VBA.Err.Raise Errors.NotDefine, Description:="variable '" & Ast("name") & "' is not defined"
            End If

            Let Eval = Variables_(Ast("name"))
        Case "call expression"
            Let Eval = EvalCallExpression(Ast("callee"), Ast("arguments"))()
        Case "member expression"
            Let Eval = EvalMemberExpression(Ast("parent"), Ast("property"))()
        Case "paren expression"
            Let Eval = Eval(Ast("expression"))()
        Case "binary expression"
            Let Eval = EvalBinaryExpression(Eval(Ast("left"))(), Ast("operator"), Eval(Ast("right"))())
        Case "unary expression"
            Let Eval = EvalUnaryExpression(Ast("operator"), Eval(Ast("operand"))())
        Case "logical expression"
            Let Eval = EvalLogicalExpression(Ast)
        Case "list expression"
            Let Eval = EvalListExpression(Ast)()
        Case "dict expression"
            Let Eval = EvalDictExpression(Ast)()
        Case "listcomp expression"
            Let Eval = EvalListCompExpression(Ast)()
        Case "dictcomp expression"
            Let Eval = EvalDictCompExpression(Ast)()
    End Select
End Function
Private Function EvalCallExpression(Callee As Object, Arguments As Collection) As VariantType
    Set EvalCallExpression = New VariantType
    Select Case Callee("type")
        Case "identifier"
            If Callee("name") <> "range" Then VBA.Err.Raise Errors.NotDefine, Description:=Callee("name") & "() not define"
            Let EvalCallExpression = EvalRangeExpression(Arguments)
        Case "member expression"
            Let EvalCallExpression = EvalMemberCallExpression(Callee("parent"), Callee("property"), Arguments)()
        Case Else
            Set EvalCallExpression = Eval(Callee)()
    End Select
End Function
Private Function EvalMemberCallExpression(Parent As Object, Property As Object, Arguments As Collection) As VariantType
    Set EvalMemberCallExpression = New VariantType
    
    Dim Parent_ As New VariantType
    Let Parent_() = Eval(Parent)()
    
    Dim Property_ As New VariantType
    If Property("type") = "identifier" Then
        Let Property_() = Property("name")
    Else
        Let Property_() = Eval(Property)()
    End If
    
    If TypeOf Parent_() Is Coll Then
        Let EvalMemberCallExpression = EvalCollMemberCall(Parent_(), Property_(), Arguments)
    ElseIf TypeOf Parent_() Is Dict Then
        Let EvalMemberCallExpression = EvalDictMemberCall(Parent_(), Property_(), Arguments)
    ElseIf VBA.IsArray(Parent_()) Then
        Let EvalMemberCallExpression = EvalArryMemberCall(Parent_(), Property_(), Arguments)
    Else
        VBA.Err.Raise Errors.Unexpected, Description:="Unexpected error"
    End If
End Function
Private Function EvalCollMemberCall(Parent As Coll, Property As String, Arguments As Collection) As Variant
    Select Case Property
        Case "count", "to_array"
            If Arguments.Count() > 0 Then VBA.Err.Raise Errors.Unexpected, Description:=Property & "() expect 0 argument, but given " & Arguments.Count()
            Let EvalCollMemberCall = VBA.CallByName(Parent, VBA.Replace(Property, "_", ""), VBA.VbMethod)
        Case "contains", "count_of", "index_of", "last_index_of"
            If Arguments.Count() <> 1 Then VBA.Err.Raise Errors.Unexpected, Description:=Property & "() expect 1 argument, but given " & Arguments.Count()
            Let EvalCollMemberCall = VBA.CallByName(Parent, VBA.Replace(Property, "_", ""), VBA.VbMethod, Eval(Arguments(1))())
        Case Else
            VBA.Err.Raise Errors.NotDefine, Description:="List has no member: " & Property & "()"
    End Select
End Function
Private Function EvalDictMemberCall(Parent As Dict, Property As String, Arguments As Collection) As Variant
    Select Case Property
        Case "count", "items", "keys", "values"
            If Arguments.Count() > 0 Then VBA.Err.Raise Errors.Unexpected, Description:=Property & "() expect 0 argument, but given " & Arguments.Count()
            Let EvalDictMemberCall = VBA.CallByName(Parent, Property, VBA.VbMethod)
        Case "contains_key", "contains_value"
            If Arguments.Count() <> 1 Then VBA.Err.Raise Errors.Unexpected, Description:=Property & "() expect 1 argument, but given " & Arguments.Count()
            Let EvalDictMemberCall = VBA.CallByName(Parent, VBA.Replace(Property, "_", ""), VBA.VbMethod, Eval(Arguments(1))())
        Case Else
            VBA.Err.Raise Errors.NotDefine, Description:="Dict has no member: " & Property & "()"
    End Select
End Function
Private Function EvalArryMemberCall(Parent As Variant, Property As String, Arguments As Collection) As Variant
    Dim List As New Coll: List.AddRange Parent
    Select Case Property
        Case "count"
            If Arguments.Count() > 0 Then VBA.Err.Raise Errors.Unexpected, Description:="count() expect 0 argument, but given " & Arguments.Count()
            Let EvalArryMemberCall = VBA.CallByName(List, Property, VBA.VbMethod)
        Case "contains", "count_of", "index_of", "last_index_of"
            If Arguments.Count() <> 1 Then VBA.Err.Raise Errors.Unexpected, Description:=Property & "() expect 1 argument, but given " & Arguments.Count()
            Let EvalArryMemberCall = VBA.CallByName(List, VBA.Replace(Property, "_", ""), VBA.VbMethod, Eval(Arguments(1))())
        Case Else
            VBA.Err.Raise Errors.NotDefine, Description:="Array has no member: " & Property & "()"
    End Select
End Function
Private Function EvalMemberExpression(Parent As Object, Property As Object) As VariantType
    Set EvalMemberExpression = New VariantType
    If Property("type") = "slice expression" Then
        Let EvalMemberExpression = EvalSliceExpression(Eval(Parent)(), Property)
    Else
        Let EvalMemberExpression = EvalIndexExpression(Eval(Parent)(), Eval(Property)())()
    End If
End Function
Private Function EvalSliceIndices( _
    ByVal Lower As Variant, _
    ByVal Upper As Variant, _
    ByVal Steps As Variant, _
    ByVal Parent As Variant _
) As Variant
    
    ' calculate parent length '
    Dim Count_ As Long
    If VBA.IsObject(Parent) Then
        Let Count_ = Parent.Count()
    ElseIf VBA.IsArray(Parent) Then
        Let Count_ = UBound(Parent) - LBound(Parent) + 1
    ElseIf VarType(Parent) = vbString Then
        Let Count_ = VBA.Len(Parent)
    Else
        VBA.Err.Raise Errors.Unexpected, Description:=VBA.TypeName(Parent) & " does not support slicing"
    End If

    ' determine steps '
    Dim Steps_ As Long
    If VBA.IsNull(Steps) Then
        Let Steps_ = 1
    Else
        Let Steps_ = Steps
        If Steps = 0 Then VBA.Err.Raise Errors.Unexpected, Description:="slice step cannot be zero" ' validate steps '
    End If

    ' normalize lower bound '
    Dim Lower_ As Long
    If VBA.IsNull(Lower) Then
        Let Lower_ = IIf(Steps_ > 0, 0, Count_ - 1)
    Else
        Let Lower_ = Lower
        If Lower_ < 0 Then Let Lower_ = Lower_ + Count_
        If Steps_ > 0 Then
            If Lower_ < 0 Then Let Lower_ = 0
            If Lower_ > Count_ Then Let Lower_ = Count_
        Else
            If Lower_ < -1 Then Let Lower_ = -1
            If Lower_ >= Count_ Then Let Lower_ = Count_ - 1
        End If
    End If

    ' normalize upper bound (exclusive) '
    Dim Upper_ As Long
    If VBA.IsNull(Upper) Then
        Let Upper_ = IIf(Steps_ > 0, Count_, -1)
    Else
        Let Upper_ = Upper
        If Upper_ < 0 Then Let Upper_ = Upper_ + Count_
        If Steps_ > 0 Then
            If Upper_ < 0 Then Let Upper_ = 0
            If Upper_ > Count_ Then Let Upper_ = Count_
        Else
            If Upper_ < -1 Then Let Upper_ = -1
            If Upper_ >= Count_ Then Let Upper_ = Count_ - 1
        End If
    End If
    
    Let Upper_ = VBA.IIf(Steps_ > 0, Upper_ - 1, Upper_ + 1)
    
    EvalSliceIndices = Array(Lower_, Upper_, Steps_)
End Function
Private Function EvalSliceExpression(ByRef Parent As Variant, ByRef Property As Variant) As Variant
    Dim Lower As Variant, Upper As Variant, Steps As Variant
    If VBA.IsNull(Property("lower")) Then Let Lower = Property("lower") Else Let Lower = Eval(Property("lower"))()
    If VBA.IsNull(Property("upper")) Then Let Upper = Property("upper") Else Let Upper = Eval(Property("upper"))()
    If VBA.IsNull(Property("steps")) Then Let Steps = Property("steps") Else Let Steps = Eval(Property("steps"))()
    
    Dim Indices As Variant
    Let Indices = EvalSliceIndices(Lower, Upper, Steps, Parent)
    
    Dim Index As Long, List As New Coll
    If TypeOf Parent Is Coll Or VBA.IsArray(Parent) Then
        For Index = Indices(0) To Indices(1) Step Indices(2)
            List.Add Parent(Index)
        Next Index
        Set EvalSliceExpression = List
    Else
        For Index = Indices(0) To Indices(1) Step Indices(2)
            List.Add VBA.Mid$(Parent, Index + 1, 1)
        Next Index
        Let EvalSliceExpression = VBA.Join(List.ToArray(), "")
    End If
End Function
Private Function EvalIndexExpression(ByRef Parent As Variant, ByRef Property As Variant) As VariantType
    Set EvalIndexExpression = New VariantType
    If TypeOf Parent Is Dict Or TypeOf Parent Is Coll Then
        Let EvalIndexExpression = Parent(Property)
    ElseIf VBA.IsArray(Parent) Then
        If Property < 0 Then Let Property = (UBound(Parent) - LBound(Parent) + 1) + Property
        Let EvalIndexExpression = Parent(Property)
    ElseIf VBA.VarType(Parent) = VBA.vbString Then
        If Property < 0 Then Let Property = VBA.Len(Parent) + Property
        Let EvalIndexExpression = VBA.Mid$(Parent, Property + 1, 1)
    End If
End Function

Private Function EvalListExpression(ByVal Ast As Object) As VariantType
    Set EvalListExpression = New VariantType
    
    Dim Item As Variant, List As New Coll
    For Each Item In Ast("items")
        List.Add Eval(Item)()
    Next Item
    
    Let EvalListExpression = List
End Function
Private Function EvalListCompExpression(ByVal Ast As Object) As VariantType
    Set EvalListCompExpression = New VariantType
    
    Dim Var As Variant, Vars As Collection
    Set Vars = Ast("variables")
    For Each Var In Vars
        If Variables_.ContainsKey(Var) Then VBA.Err.Raise Errors.AlreadyDefine, Description:="variable '" & Var & "' is already defined"
        Variables_.Add Var, Null
    Next Var
                
    Dim Item As Variant, List As New Coll
    For Each Item In Eval(Ast("iterator"))()
        If Vars.Count() > 1 Then
            If Not TypeOf Item Is Coll Then VBA.Err.Raise Errors.Unpack, Description:="cannot unpack non-iterable object"
            If Vars.Count() < Item.Count() Then
                VBA.Err.Raise Errors.Unpack, Description:="ValueError: too many values to unpack (expected " & Vars.Count() & ", got " & Item.Count() & ")"
            ElseIf Vars.Count() > Item.Count() Then
                VBA.Err.Raise Errors.Unpack, Description:="ValueError: not enough values to unpack (expected " & Vars.Count() & ", got " & Item.Count() & ")"
            End If
            
            Dim VarIndex As Long
            For VarIndex = 1 To Vars.Count()
                Let Variables_(Ast("variables")(VarIndex)) = Item(VarIndex - 1)
            Next VarIndex
        Else
            Let Variables_(Ast("variables")(1)) = Item
        End If
                  
        If VBA.IsNull(Ast("condition")) Then
            List.Add Eval(Ast("expression"))()
        Else
            If Eval(Ast("condition"))() Then List.Add Eval(Ast("expression"))()
        End If
    Next Item
    
    For Each Var In Vars
        Variables_.Remove Var
    Next Var
    
    Let EvalListCompExpression = List
End Function

Private Function EvalDictExpression(ByVal Ast As Object) As VariantType
    Set EvalDictExpression = New VariantType
    
    Dim Index As Long, Dict As New Dict
    For Index = 1 To Ast("keys").Count()
        Dict.Add Eval(Ast("keys")(Index))(), Eval(Ast("values")(Index))()
    Next Index
    
    Let EvalDictExpression = Dict
End Function
Private Function EvalDictCompExpression(ByVal Ast As Object) As VariantType
    Set EvalDictCompExpression = New VariantType
    
    Dim Vars As Collection, Var As Variant
    Set Vars = Ast("variables")
    For Each Var In Vars
        If Variables_.ContainsKey(Var) Then VBA.Err.Raise Errors.AlreadyDefine, Description:="variable '" & Var & "' is already defined"
        Variables_.Add Var, Null
    Next Var
                
    Dim Item As Variant, Dict As New Dict
    For Each Item In Eval(Ast("iterator"))()
        If Vars.Count() > 1 Then
            If Not TypeOf Item Is Coll Then VBA.Err.Raise Errors.Unpack, Description:="cannot unpack non-iterable object"
            If Vars.Count() < Item.Count() Then
                VBA.Err.Raise Errors.Unpack, Description:="ValueError: too many values to unpack (expected " & Vars.Count() & ", got " & Item.Count() & ")"
            ElseIf Vars.Count() > Item.Count() Then
                VBA.Err.Raise Errors.Unpack, Description:="ValueError: not enough values to unpack (expected " & Vars.Count() & ", got " & Item.Count() & ")"
            End If
        
            Dim VarIndex As Long
            For VarIndex = 1 To Vars.Count()
                Let Variables_(Ast("variables")(VarIndex)) = Item(VarIndex - 1)
            Next VarIndex
        Else
            Let Variables_(Ast("variables")(1)) = Item
        End If
                  
        If VBA.IsNull(Ast("condition")) Then
            Dict.Add Eval(Ast("key expression"))(), Eval(Ast("value expression"))()
        Else
            If Eval(Ast("condition"))() Then Dict.Add Eval(Ast("key expression"))(), Eval(Ast("value expression"))()
        End If
    Next Item
    
    For Each Var In Vars
        Variables_.Remove Var
    Next Var
    
    Let EvalDictCompExpression = Dict
End Function


Private Function EvalBinaryExpression(Left, Operator, Right) As Variant
    Select Case Operator
        Case "+"
            If VBA.VarType(Left) = vbString Or VBA.VarType(Right) = vbString Then
                Let EvalBinaryExpression = VBA.CStr(Left & Right)
            Else
                Let EvalBinaryExpression = VBA.CSng(Left + Right)
            End If
        Case "-"
            Let EvalBinaryExpression = VBA.CSng(Left - Right)
        Case "*"
            If VBA.VarType(Left) = vbString And VBA.VarType(Right) = VBA.vbSingle Then
                Let EvalBinaryExpression = VBA.CStr(WorksheetFunction.Rept(Left, Right))
            ElseIf VBA.VarType(Right) = vbString And VBA.VarType(Left) = VBA.vbSingle Then
                Let EvalBinaryExpression = VBA.CStr(WorksheetFunction.Rept(Right, Left))
            Else
                Let EvalBinaryExpression = VBA.CSng(Left * Right)
            End If
        Case "/"
            Let EvalBinaryExpression = VBA.CSng(Left / Right)
        Case "\"
            Let EvalBinaryExpression = VBA.CSng(Left \ Right)
        Case "^"
            Let EvalBinaryExpression = VBA.CSng(Left ^ Right)
        Case "%"
            Let EvalBinaryExpression = VBA.CSng(Left Mod Right)
        Case "="
            Let EvalBinaryExpression = VBA.CBool(Left = Right)
        Case "<>"
            Let EvalBinaryExpression = VBA.CBool(Left <> Right)
        Case "<"
            Let EvalBinaryExpression = VBA.CBool(Left < Right)
        Case ">"
            Let EvalBinaryExpression = VBA.CBool(Left > Right)
        Case "<="
            Let EvalBinaryExpression = VBA.CBool(Left <= Right)
        Case ">="
            Let EvalBinaryExpression = VBA.CBool(Left >= Right)
        Case "in"
            Let EvalBinaryExpression = False
            
            Select Case VBA.TypeName(Right)
                Case "Coll"
                    Let EvalBinaryExpression = Right.Contains(Left)
                Case "Dict"
                    Let EvalBinaryExpression = Right.ContainsKey(Left)
                Case "String"
                    Dim Index As Long
                    For Index = 1 To VBA.Len(Right) - VBA.Len(Left) + 1
                        If Left = VBA.Mid$(Right, Index, VBA.Len(Left)) Then
                            Let EvalBinaryExpression = True
                            Exit For
                        End If
                    Next Index
                Case Else
                    VBA.Err.Raise Errors.Unexpected, Description:="expected iterable"
            End Select
    End Select
End Function
Private Function EvalUnaryExpression(Operator, Operand) As Variant
    Select Case Operator
        Case "+"
            Let EvalUnaryExpression = VBA.CSng(Operand)
        Case "-"
            Let EvalUnaryExpression = VBA.CSng(-Operand)
        Case "not"
            Let EvalUnaryExpression = VBA.CBool(Not Operand)
    End Select
End Function
Private Function EvalLogicalExpression(ByVal Ast As Object) As Boolean
    Let EvalLogicalExpression = False
    If Ast("operator") = "and" Then
        If Eval(Ast("left"))() Then
            If Eval(Ast("right"))() Then
                Let EvalLogicalExpression = True
            End If
        End If
    ElseIf Ast("operator") = "or" Then
        If Eval(Ast("left"))() Then
            Let EvalLogicalExpression = True
        ElseIf Eval(Ast("right"))() Then
            Let EvalLogicalExpression = True
        End If
    End If
End Function

' methods '
Private Function EvalRangeExpression(Arguments As Collection) As Coll
    Set EvalRangeExpression = New Coll

    ' determine argument configuration (1, 2, or 3 arguments) '
    Dim StartVal As Long, StopVal As Long, StepVal As Long
    Select Case Arguments.Count()
        Case 0
            VBA.Err.Raise Errors.Unexpected, Description:="range() expect atleast 1 argument, but given 0"
        Case 1
            Let StartVal = 0
            Let StopVal = Eval(Arguments(1))()
            Let StepVal = 1
        Case 2
            Let StartVal = Eval(Arguments(1))()
            Let StopVal = Eval(Arguments(2))()
            Let StepVal = 1
        Case 3
            Let StartVal = Eval(Arguments(1))()
            Let StopVal = Eval(Arguments(2))()
            Let StepVal = Eval(Arguments(3))()

            If StepVal = 0 Then VBA.Err.Raise Errors.Unexpected, Description:="StepValue cannot be zero"  ' validate steps '
        Case Else
            VBA.Err.Raise Errors.Unexpected, Description:="range() expect max 3 arguments, but given " & Arguments.Count()
    End Select
    
    ' calculate the exact number of element '
    Let StopVal = VBA.IIf(StepVal > 0, StopVal - 1, StopVal + 1)

    Dim Item As Long
    For Item = StartVal To StopVal Step StepVal
        EvalRangeExpression.Add Item
    Next Item
End Function
' end methods '




' we can use excel workbook functions inside Application.Evalute() -> App.Evaluate("And(True, False)") = False '
Public Function EvalExpression(ByVal Expression As String) As Variant
    If VBA.Trim$(Expression) = "" Then Exit Function
    
    Dim Ast As Object, Parser As New Parser
    Set Ast = Parser.Parse(Expression)

    Let EvalExpression = Application.Evaluate(GenerateExpression(Ast))
End Function
Private Function GenerateExpression(ByRef Ast As Object) As String
    Dim Left$, Operator$, Operand$, Right$
    Select Case Ast("type")
        Case "paren expression"
            Let GenerateExpression = "(" & GenerateExpression(Ast("expression")) & ")"
        Case "binary expression", "logical expression"
            Let Left = GenerateExpression(Ast("left"))
            Let Operator = Ast("operator")
            Let Right = GenerateExpression(Ast("right"))
        Case "unary expression"
            Let Operator = Ast("operator")
            Let Operand = GenerateExpression(Ast("operand"))
        Case "literal", "var"
            Let GenerateExpression = Ast("value")
    End Select
    
    If Operator = "" Then Exit Function
    Select Case Operator
        Case "and", "or"
            Let GenerateExpression = VBA.StrConv(Operator, VBA.vbProperCase) & "(" & Left & ", " & Right & ")"
        Case "%"
            Let GenerateExpression = "Mod(" & Left & ", " & Right & ")"
        Case "not"
            Let GenerateExpression = "Not(" & Operand & ")"
        Case Else
            If Operand = "" Then ' binary '
                Let GenerateExpression = Left & " " & Operator & " " & Right
            Else ' unary '
                Let GenerateExpression = Operator & Operand
            End If
    End Select
End Function


Private Sub Class_Initialize()
    Set Variables_ = New Dict
End Sub

Private Sub Class_Terminate()
    Set Variables_ = Nothing
End Sub
