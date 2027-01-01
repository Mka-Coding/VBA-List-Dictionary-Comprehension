VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Parser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Enum Errors
    Syntax = 10000
    UnaryExpression = 10001
    BinaryExpression = 10002
    ExpectedExpression = 10003
    UnExpectedLex = 10004
    ExpectedKeyword = 10005
    ExpectedIterator = 10006
    ExpectedKeyValue = 10007
    NotDefine = 10008
    ArgsTooFew = 10010
    ArgsTooMany = 10011
    Statement = 10012
End Enum
Private Lexes_ As Collection, Index_ As Long, Diagnostics_ As New Diagnostics, Expression_ As String

Public Function Parse(ByRef Expression As String) As Object
    Dim Lexer As New Lexer
    Set Lexes_ = Lexer.Lexes(Expression)
    Let Index_ = 1
    Let Expression_ = Expression
    
    MatchLex BoFLex
    Set Parse = ParseExpression()
    MatchLex EoFLex
End Function
Private Function ParseExpression(Optional ByVal ParentPrecedence As Long = 0) As Object
    Dim Left As Object, Right As Object
    
    Dim UnaryPrecedence As Long
    Let UnaryPrecedence = GetUnaryOperatorPrecedence(Lexes_(Index_).Value)
    
    Dim Operator As String
    If UnaryPrecedence <> 0 Then ' And UnaryPrecedence >= ParentPrecedence Then
        Let Operator = ConsumeLex().Value
        
        Dim Operand As Object
        Set Operand = ParseExpression(UnaryPrecedence)
        If Operand Is Nothing Then
            Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "unexpected unary expression")
            VBA.Err.Raise Errors.UnaryExpression, Description:="ParseError: unexpected unary expression"
        End If
        
        Set Left = NewUnaryExpression(Operator, Operand)
    Else
        Set Left = ParseSecondaryExpression()
    End If
    
    Do
        Dim BinaryPrecedence As Long
        Let BinaryPrecedence = GetBinaryOperatorPrecedence(Lexes_(Index_).Value)
        
        If BinaryPrecedence = 0 Or BinaryPrecedence <= ParentPrecedence Then Exit Do
        Let Operator = ConsumeLex().Value
        
        Set Right = ParseExpression(BinaryPrecedence)
        If Right Is Nothing Then
            Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "unexpected binary expression")
            VBA.Err.Raise Errors.BinaryExpression, Description:="ParseError: unexpected binary expression"
        End If
        
        Set Left = NewBinaryExpression(Left, Operator, Right)
    Loop
    
    Set ParseExpression = Left
End Function
Private Function ParseSecondaryExpression() As Object
    Dim SecondaryExpression As Object, Property As Object
    Set SecondaryExpression = ParsePrimaryExpression()

    Do
        Select Case Lexes_(Index_).Type_
            Case DotLex
                ConsumeLex
                If Lexes_(Index_).Type_ <> IdentifierLex Then
                    Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_ - 1), "ParseError: ", "expected identifier after '.'")
                    VBA.Err.Raise Errors.Syntax, Description:="ParseError: expected identifier after '.'"
                End If
                Set Property = NewIdentifierExpression(ConsumeLex().Value)
                Set SecondaryExpression = NewMemberExpression(SecondaryExpression, Property, False)
            Case OpenBracketLex
                MatchLex OpenBracketLex
                Set Property = ParseSliceExpression()
                Set SecondaryExpression = NewMemberExpression(SecondaryExpression, Property, True)
                MatchLex CloseBracketLex
            Case OpenParenLex
                MatchLex OpenParenLex
                Set SecondaryExpression = NewCallExpression(SecondaryExpression, ParseArguments())
                MatchLex CloseParenLex
            Case Else
                Exit Do
        End Select
    Loop

    Set ParseSecondaryExpression = SecondaryExpression
End Function
Private Function ParsePrimaryExpression() As Object
    Select Case Lexes_(Index_).Type_
        Case OpenParenLex
            MatchLex OpenParenLex
            Set ParsePrimaryExpression = NewParenExpression(ParseExpression())
            MatchLex CloseParenLex
        Case TrueKeywordLex, FalseKeywordLex
            Set ParsePrimaryExpression = NewLitralExpression(VBA.CBool(ConsumeLex().Value))
        Case NumberLex, StringLex
            Set ParsePrimaryExpression = NewLitralExpression(ConsumeLex().Value)
        Case IdentifierLex
            Set ParsePrimaryExpression = NewIdentifierExpression(ConsumeLex().Value)
        Case OpenBracketLex
            MatchLex OpenBracketLex
            Set ParsePrimaryExpression = ParseListExpression()
            MatchLex CloseBracketLex
        Case OpenBraceLex
            MatchLex OpenBraceLex
            Set ParsePrimaryExpression = ParseDictExpression()
            MatchLex CloseBraceLex
    End Select
End Function

Private Function ParseSliceExpression() As Object
    Dim ArgStart As Long
    Let ArgStart = Lexes_(Index_).Position
    
    Dim IndicesExpression As New Collection
    IndicesExpression.Add ParseExpression()
    
    Dim IsSlicing As Boolean: Let IsSlicing = False
    While ConsumeLexIf(ColonLex)
        Let IsSlicing = True
        IndicesExpression.Add ParseExpression()
    Wend
    
    Dim Lower As New VariantType, Upper As New VariantType, Steps As New VariantType
    If IsSlicing Then
        Select Case IndicesExpression.Count()
            Case 1
                Let Lower() = VBA.IIf(IndicesExpression(1) Is Nothing, Null, IndicesExpression(1))
                Let Upper() = Null
                Let Steps() = Null
            Case 2
                Let Lower() = VBA.IIf(IndicesExpression(1) Is Nothing, Null, IndicesExpression(1))
                Let Upper() = VBA.IIf(IndicesExpression(2) Is Nothing, Null, IndicesExpression(2))
                Let Steps() = Null
            Case 3
                Let Lower() = VBA.IIf(IndicesExpression(1) Is Nothing, Null, IndicesExpression(1))
                Let Upper() = VBA.IIf(IndicesExpression(2) Is Nothing, Null, IndicesExpression(2))
                Let Steps() = VBA.IIf(IndicesExpression(3) Is Nothing, Null, IndicesExpression(3))
            Case Else
                Dim ArgEnd As Long
                Let ArgEnd = Lexes_(Index_ - 1).Position
                
                Dim Prefix As String
                Let Prefix = VBA.Space$(ArgStart - 1)
    
                Debug.Print Expression_ & VBA.vbLf & _
                Prefix & VBA.String(ArgEnd - ArgStart + 1, "^") & VBA.vbLf & _
                "ParseError: too many indices, (expected 1-3, given " & IndicesExpression.Count() & ")"
                VBA.Err.Raise Errors.ArgsTooMany, Description:="ParseError: too many indices, (expected 1-3, given " & IndicesExpression.Count() & ")"
        End Select
        
        Set ParseSliceExpression = VBA.CreateObject("Scripting.Dictionary")
        With ParseSliceExpression
            .Add "type", "slice expression"
            .Add "lower", Lower()
            .Add "upper", Upper()
            .Add "steps", Steps()
        End With
    Else
        If IndicesExpression(1) Is Nothing Then
            Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected expression")
            VBA.Err.Raise Errors.BinaryExpression, Description:="ParseError: expected expression"
        End If
        
        Set ParseSliceExpression = IndicesExpression(1)
    End If
End Function

Private Function ParseListExpression() As Object
    Set ParseListExpression = VBA.CreateObject("Scripting.Dictionary")
        
    Dim ListExpression As Object
    Set ListExpression = ParseExpression()
    
    If ConsumeLexIf(ForKeywordLex) Then ' list comprehension '
        If ListExpression Is Nothing Then
            Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_ - 1), "ParseError: ", "expected expression")
            VBA.Err.Raise Errors.ExpectedKeyword, Description:="ParseError: expected expression"
        End If
    
        Dim Variables As New Collection
        Variables.Add MatchLex(IdentifierLex).Value
        
        While ConsumeLexIf(CommaLex)
            Variables.Add MatchLex(IdentifierLex).Value
        Wend
        
        If ConsumeLex().Value <> "in" Then
            Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_ - 1), "ParseError: ", "expected 'in' keyword")
            VBA.Err.Raise Errors.ExpectedKeyword, Description:="ParseError: expected 'in' keyword"
        End If

        Set ListExpression = ParseListIterator(ListExpression, Variables)
        
        ListExpression("condition") = Null
        If ConsumeLexIf(IfKeywordLex) Then Set ListExpression("condition") = ParseExpression()
        
        Set ParseListExpression = ListExpression
    Else ' constant list '
        ParseListExpression.Add "type", "list expression"
        ParseListExpression.Add "items", New Collection
        
        If Not ListExpression Is Nothing Then ParseListExpression.Item("items").Add ListExpression
        
        ' [ : expr? : comma? : ] '
        While ConsumeLexIf(CommaLex)
            Set ListExpression = ParseExpression()
            If ListExpression Is Nothing Then
                Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected expression")
                VBA.Err.Raise Errors.ExpectedExpression, Description:="ParseError: expected expression"
            End If
            ParseListExpression.Item("items").Add ListExpression
        Wend
    End If
End Function
Private Function ParseListIterator(ByRef Expression As Object, ByRef Variables As Collection) As Object
    Set ParseListIterator = VBA.CreateObject("Scripting.Dictionary")
    ParseListIterator.Add "type", "listcomp expression"
    ParseListIterator.Add "expression", Expression
    ParseListIterator.Add "variables", Variables
    
    Dim ListIterator As Object: Set ListIterator = ParseSecondaryExpression()
    If ListIterator Is Nothing Then
        Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected iterator")
        VBA.Err.Raise Errors.ExpectedIterator, Description:="ParseError: expected iterator"
    End If
    ParseListIterator.Add "iterator", ListIterator
End Function


Private Function ParseDictExpression() As Object
    Set ParseDictExpression = VBA.CreateObject("Scripting.Dictionary")
    
    If Lexes_(Index_).Type_ = CloseBraceLex Then
        ParseDictExpression.Add "type", "dict expression"
        ParseDictExpression.Add "keys", New Collection
        ParseDictExpression.Add "values", New Collection
        Exit Function
    End If
    
    Dim KeyExpression As Object
    Set KeyExpression = ParseExpression()
    If KeyExpression Is Nothing Then
        Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected key")
        VBA.Err.Raise Errors.ExpectedKeyValue, Description:="ParseError: expected key"
    End If
                    
    MatchLex ColonLex
    
    Dim ValExpression As Object
    Set ValExpression = ParseExpression()
    If ValExpression Is Nothing Then
        Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected value")
        VBA.Err.Raise Errors.ExpectedKeyValue, Description:="ParseError: expected value"
    End If

    
    If ConsumeLexIf(ForKeywordLex) Then ' dict comprehension '
        Dim Variables As New Collection
        Variables.Add MatchLex(IdentifierLex).Value
        
        While ConsumeLexIf(CommaLex)
            Variables.Add MatchLex(IdentifierLex).Value
        Wend
        
        If ConsumeLex().Value <> "in" Then
            Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_ - 1), "ParseError: ", "expected 'in' keyword")
            VBA.Err.Raise Errors.ExpectedKeyword, Description:="ParseError: expected 'in' keyword"
        End If
        
        Dim DictExpression As Object
        Set DictExpression = ParseDictIterator(KeyExpression, ValExpression, Variables)
        
        DictExpression("condition") = Null
        If ConsumeLexIf(IfKeywordLex) Then Set DictExpression("condition") = ParseExpression()
        
        Set ParseDictExpression = DictExpression
    Else ' constant dict '
        ParseDictExpression.Add "type", "dict expression"
        ParseDictExpression.Add "keys", New Collection
        ParseDictExpression.Add "values", New Collection
        
        ParseDictExpression.Item("keys").Add KeyExpression
        ParseDictExpression.Item("values").Add ValExpression
        
        ' { : expr : colon : expr : comma? : } '
        While ConsumeLexIf(CommaLex)
            Set KeyExpression = ParseExpression()
            If KeyExpression Is Nothing Then
                Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected key")
                VBA.Err.Raise Errors.ExpectedKeyValue, Description:="ParseError: expected key"
            End If
            ParseDictExpression.Item("keys").Add KeyExpression
            
            MatchLex ColonLex
            
            Set ValExpression = ParseExpression()
            If ValExpression Is Nothing Then
                Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected value")
                VBA.Err.Raise Errors.ExpectedKeyValue, Description:="ParseError: expected value"
            End If
            ParseDictExpression.Item("values").Add ValExpression
        Wend
    End If
End Function
Private Function ParseDictIterator( _
    ByRef KeyExpression As Object, _
    ByRef ValExpression As Object, _
    ByRef Variables As Collection _
) As Object
    Set ParseDictIterator = VBA.CreateObject("Scripting.Dictionary")
    
    With ParseDictIterator
        .Add "type", "dictcomp expression"
        .Add "key expression", KeyExpression
        .Add "value expression", ValExpression
        .Add "variables", Variables
    End With
    
    Dim DictIterator As Object: Set DictIterator = ParseSecondaryExpression()
    If DictIterator Is Nothing Then
        Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected iterator")
        VBA.Err.Raise Errors.ExpectedIterator, Description:="ParseError: expected iterator"
    End If
    ParseDictIterator.Add "iterator", DictIterator
End Function

Private Function ParseArguments() As Collection
    Set ParseArguments = New Collection
    
    Dim Expression As Object
    Set Expression = ParseExpression()
    If Expression Is Nothing Then Exit Function
    ParseArguments.Add Expression
    
    ' ( : expr* : comma? : ) '
    While ConsumeLexIf(CommaLex)
        Set Expression = ParseExpression()
        If Expression Is Nothing Then
            Debug.Print Diagnostics_.Report(Expression_, Lexes_(Index_), "ParseError: ", "expected expression")
            VBA.Err.Raise Errors.ExpectedExpression, Description:="ParseError: expected expression"
        End If
        ParseArguments.Add Expression
    Wend
End Function

Private Function NewParenExpression(ByRef Expression As Object) As Object
    Set NewParenExpression = VBA.CreateObject("Scripting.Dictionary")
    With NewParenExpression
        .Add "type", "paren expression"
        .Add "expression", Expression
    End With
End Function
Private Function NewBinaryExpression(ByRef Left As Object, ByRef Operator As String, ByRef Right As Object) As Object
    Set NewBinaryExpression = VBA.CreateObject("Scripting.Dictionary")
    With NewBinaryExpression
        .Add "type", ExpressionType(Operator, "binary expression")
        .Add "left", Left
        .Add "operator", Operator
        .Add "right", Right
    End With
End Function
Private Function NewUnaryExpression(ByRef Operator As String, ByRef Operand As Object) As Object
    Set NewUnaryExpression = VBA.CreateObject("Scripting.Dictionary")
    With NewUnaryExpression
        .Add "type", "unary expression"
        .Add "operator", Operator
        .Add "operand", Operand
    End With
End Function
Private Function NewCallExpression(Callee As Object, Arguments As Object) As Object
    Set NewCallExpression = VBA.CreateObject("Scripting.Dictionary")
    With NewCallExpression
        .Add "type", "call expression"
        .Add "callee", Callee
        .Add "arguments", Arguments
    End With
End Function
Private Function NewMemberExpression(Parent As Object, Property As Object, Computed As Boolean) As Object
    Set NewMemberExpression = VBA.CreateObject("Scripting.Dictionary")
    With NewMemberExpression
        .Add "type", "member expression"
        .Add "parent", Parent
        .Add "property", Property
        .Add "computed", Computed
    End With
End Function
Private Function NewLitralExpression(ByRef Value As Variant) As Object
    Set NewLitralExpression = VBA.CreateObject("Scripting.Dictionary")
    With NewLitralExpression
        .Add "type", "literal"
        .Add "value", Value
    End With
End Function
Private Function NewIdentifierExpression(ByRef Name As String) As Object
    Set NewIdentifierExpression = VBA.CreateObject("Scripting.Dictionary")
    With NewIdentifierExpression
        .Add "type", "identifier"
        .Add "name", Name
    End With
End Function


Private Function ExpressionType(ByRef Operator As String, ByRef DefaultExpression As String) As String
    Select Case Operator
        Case "and", "or": Let ExpressionType = "logical expression"
        Case Else:        Let ExpressionType = DefaultExpression
    End Select
End Function
Private Function GetUnaryOperatorPrecedence(ByRef Operator As String) As Byte
    Select Case Operator
        Case "+", "-": Let GetUnaryOperatorPrecedence = 7
        Case "not":    Let GetUnaryOperatorPrecedence = 3
        Case Else:     Let GetUnaryOperatorPrecedence = 0
    End Select
End Function
Private Function GetBinaryOperatorPrecedence(ByRef Operator As String) As Byte
    Select Case Operator
        Case "^":                                   Let GetBinaryOperatorPrecedence = 8
        Case "*", "/", "\", "%":                    Let GetBinaryOperatorPrecedence = 6
        Case "+", "-":                              Let GetBinaryOperatorPrecedence = 5
        Case "=", "<>", "<", ">", "<=", ">=", "in": Let GetBinaryOperatorPrecedence = 4
        Case "and":                                 Let GetBinaryOperatorPrecedence = 2
        Case "or":                                  Let GetBinaryOperatorPrecedence = 1
        Case Else:                                  Let GetBinaryOperatorPrecedence = 0
    End Select
End Function



Private Function ConsumeLex() As Lex
    Set ConsumeLex = Lexes_(Index_)
    Let Index_ = Index_ + 1
End Function
Private Function ConsumeLexIf(ByRef LexType As LexTypes) As Boolean
    Let ConsumeLexIf = False
    If Lexes_(Index_).Type_ = LexType Then
        Let Index_ = Index_ + 1
        Let ConsumeLexIf = True
    End If
End Function
Private Function MatchLex(ByRef LexType As LexTypes) As Lex
    Set MatchLex = Lexes_(Index_)
    If MatchLex.Type_ = LexType Then
        Let Index_ = Index_ + 1
    Else
        Debug.Print Diagnostics_.Report(Expression_, MatchLex, "ParseError: ", "expected '" & GetType(LexType) & "'")
        VBA.Err.Raise Errors.UnExpectedLex, Description:="ParseError: unexpected: '" & GetType(MatchLex.Type_) & "' expected: '" & GetType(LexType) & "'"
    End If
End Function
Private Function GetType(ByRef LxType As LexTypes) As String
    Select Case LxType
        Case LexTypes.OpenParenLex:       Let GetType = "("
        Case LexTypes.CloseParenLex:      Let GetType = ")"
        Case LexTypes.OperatorLex:        Let GetType = "operator"
        Case LexTypes.OpenBraceLex:       Let GetType = "{"
        Case LexTypes.CloseBraceLex:      Let GetType = "}"
        Case LexTypes.CommaLex:           Let GetType = "comma"
        Case LexTypes.ColonLex:           Let GetType = "colon"
        Case LexTypes.OpenBracketLex:     Let GetType = "["
        Case LexTypes.CloseBracketLex:    Let GetType = "]"
        Case LexTypes.BoFLex:             Let GetType = "begin of file"
        Case LexTypes.EoFLex:             Let GetType = "end of file"
        Case LexTypes.DotLex:             Let GetType = "dot"
        Case LexTypes.ForKeywordLex:      Let GetType = "'for' keyword"
        Case LexTypes.InKeywordLex:       Let GetType = "'in' keyword"
        Case LexTypes.IfKeywordLex:       Let GetType = "'if' keyword"
        Case LexTypes.NumberLex:          Let GetType = "number"
        Case LexTypes.StringLex:          Let GetType = "string"
        Case LexTypes.IdentifierLex:      Let GetType = "identifier"
    End Select
End Function
