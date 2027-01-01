VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Lexer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Public Enum LexTypes
    BoFLex
    
    OpenParenLex
    CloseParenLex
    OpenBraceLex
    CloseBraceLex
    OpenBracketLex
    CloseBracketLex
    
    CommaLex
    ColonLex
    DotLex
    IdentifierLex
    StringLex
    OperatorLex
    NumberLex
    SpaceLex
    
    ForKeywordLex
    InKeywordLex
    IfKeywordLex
    TrueKeywordLex
    FalseKeywordLex
    
    EoFLex
End Enum

Private Code_ As String, Index_ As Long, Length_ As Long

Public Function Lexes(ByRef Expression As String) As Collection
    Set Lexes = New Collection
    
    ' vbCrLf | vbCr -> vbLf '
    Let Code_ = VBA.LCase(VBA.Trim$(VBA.Replace(VBA.Replace(Expression, VBA.vbCr, ""), VBA.vbLf, "")))
    Let Length_ = VBA.Len(Code_)
    Let Index_ = 1
    
    Dim Lex As Lex: Set Lex = New Lex
    Lex.Type_ = BoFLex
    Lex.Value = "BoF"
    Lexes.Add Lex
    
    Do
        If Index_ > Length_ Then Exit Do
        Dim Char$: Char = VBA.Mid$(Code_, Index_, 1)
        
        Set Lex = New Lex
        Lex.Position = Index_
        Select Case Char
            Case "a" To "z", "A" To "Z", "_"
                Lex.Value = ParseWord()
                Lex.Type_ = ParseType(Lex.Value)
            Case ","
                Lex.Type_ = CommaLex
                Lex.Value = ","
                MoveNext
            Case "."
                Lex.Type_ = DotLex
                Lex.Value = "."
                MoveNext
            Case ":"
                Lex.Type_ = ColonLex
                Lex.Value = ":"
                MoveNext
            Case "-", "+", "*", "/", "\", "%", "^", "<", ">", "="
                Lex.Type_ = OperatorLex
                Lex.Value = ParseOperator(Char)
                MoveNext
            Case "0" To "9"
                Lex.Type_ = NumberLex
                Lex.Value = ParseNumber()
            Case "("
                Lex.Type_ = OpenParenLex
                Lex.Value = "("
                MoveNext
            Case ")"
                Lex.Type_ = CloseParenLex
                Lex.Value = ")"
                MoveNext
            Case "{"
                Lex.Type_ = OpenBraceLex
                Lex.Value = "{"
                MoveNext
            Case "}"
                Lex.Type_ = CloseBraceLex
                Lex.Value = "}"
                MoveNext
            Case "["
                Lex.Type_ = OpenBracketLex
                Lex.Value = "["
                MoveNext
            Case "]"
                Lex.Type_ = CloseBracketLex
                Lex.Value = "]"
                MoveNext
            Case """", "'"
                Lex.Type_ = StringLex
                Lex.Value = ParseString()
            Case " "
                Lex.Type_ = SpaceLex
                Lex.Value = ParseSpace()
            Case Else
                VBA.Err.Raise 99, Description:="Unexpected Character: '" & Char & "'"
        End Select
        If Lex.Type_ <> SpaceLex Then Lexes.Add Lex
    Loop
    
    Set Lex = New Lex
    Lex.Type_ = EoFLex
    Lex.Value = "EoF"
    Lexes.Add Lex
End Function


'+-------------------------+'
'|   <- Helper Methods -   |'
'+-------------------------+'
Private Function NextChar$()
    If Index_ + 1 > Length_ Then
        NextChar = ""
    Else
        NextChar = VBA.Mid$(Code_, Index_ + 1, 1)
    End If
End Function
Private Function PrevChar$()
    If Index_ - 1 < 1 Then
        PrevChar = ""
    Else
        PrevChar = VBA.Mid$(Code_, Index_ - 1, 1)
    End If
End Function
Private Function ParseString() As String
    Dim StrLen As Long: Let StrLen = 8
    Dim StrPos As Long: Let StrPos = 1
    Dim StrTxt As String: Let StrTxt = VBA.Space$(StrLen)
    Dim Quote As String: Let Quote = VBA.Mid$(Code_, Index_, 1)
    MoveNext ' skip opening quote '

    Do
        If Index_ > Length_ Then VBA.Err.Raise 10001, "Parse Error", "expected closing quote"
        Dim Char$: Char = VBA.Mid$(Code_, Index_, 1)
        
        If Char = "\" Then ' check for escaped quotes '
            MoveNext ' skip '
            Char = VBA.Mid$(Code_, Index_, 1)
            Select Case Char
                Case """", "'", "\", "/"
                Case "r": Char = VBA.vbCr
                Case "n": Char = VBA.vbLf
                Case "t": Char = VBA.vbTab
                Case "f": Char = VBA.vbFormFeed
                Case "b": Char = VBA.vbBack
                Case Else: VBA.Err.Raise 10016, Description:="escaped char: \" & Char & " is not supported"
            End Select
        ElseIf Char = Quote Then ' closing quote found '
            MoveNext
            Exit Do
        End If
        StringAppend StrTxt, StrPos, StrLen, Char
        MoveNext
    Loop

    ParseString = AppendedString(StrTxt, StrPos)
End Function
Private Sub StringAppend(StrTxt As String, StrPos As Long, StrLen As Long, StrNew As String)
    Static NewLen As Integer: Let NewLen = VBA.Len(StrNew)
    If StrPos + NewLen - 1 > StrLen Then
        While StrLen < StrPos + NewLen - 1
            ' keep increasing size by double '
            Let StrLen = StrLen * 2
        Wend
        Let StrTxt = StrTxt & VBA.Space$(StrLen - VBA.Len(StrTxt))
    End If
    Mid$(StrTxt, StrPos, NewLen) = StrNew
    Let StrPos = StrPos + NewLen
End Sub
Private Function AppendedString(StrTxt As String, StrPos As Long) As String
    Let AppendedString = VBA.Left$(StrTxt, StrPos - 1)
End Function

Private Function ParseWord() As String
    Dim Start As Long: Start = Index_
    MoveNext ' skip current letter '
    
    Do
        If Index_ > Length_ Then Exit Do

        Select Case VBA.Mid$(Code_, Index_, 1)
            Case "a" To "z", "A" To "Z", "0" To "9", "_": MoveNext
            Case Else: Exit Do
        End Select
    Loop

    ParseWord = VBA.Mid$(Code_, Start, Index_ - Start)
End Function
Private Function ParseNumber() As Single
    Dim Start As Long: Start = Index_
    Dim IsFloat As Boolean
    MoveNext ' skip current number '
    
    Do
        If Index_ > Length_ Then Exit Do

        Select Case VBA.Mid$(Code_, Index_, 1)
            Case "0" To "9": MoveNext
            Case "."
                If IsFloat Then VBA.Err.Raise 10017, Description:="invalid number"
                IsFloat = True
                MoveNext
            Case Else: Exit Do
        End Select
    Loop

    ParseNumber = VBA.Mid(Code_, Start, Index_ - Start)
End Function
Private Function ParseSpace() As String
    MoveNext
    
    Do
        If Index_ > Length_ Then Exit Do
        If VBA.Mid$(Code_, Index_, 1) <> " " Then Exit Do
        MoveNext
    Loop

    ParseSpace = " "
End Function
Private Function ParseOperator(ByRef Operator As String) As String
    Select Case Operator
        Case "<"
            Select Case NextChar()
                Case ">"
                    Let ParseOperator = "<>"
                    MoveNext
                Case "="
                    Let ParseOperator = "<="
                    MoveNext
                Case Else: Let ParseOperator = "<"
            End Select
        Case ">"
            Select Case NextChar()
                Case "="
                    Let ParseOperator = ">="
                    MoveNext
                Case Else: Let ParseOperator = ">"
            End Select
        Case Else: Let ParseOperator = Operator
    End Select
End Function
Private Function ParseType(ByRef Value As String) As LexTypes
    Select Case Value
        Case "and", "or", "not": Let ParseType = OperatorLex
        Case "for":              Let ParseType = ForKeywordLex
        Case "in":               Let ParseType = InKeywordLex
        Case "if":               Let ParseType = IfKeywordLex
        Case "true":             Let ParseType = TrueKeywordLex
        Case "false":            Let ParseType = FalseKeywordLex
        Case Else:               Let ParseType = IdentifierLex
    End Select
End Function
Private Sub MoveNext()
    Let Index_ = Index_ + 1
End Sub
'+-------------------------+'
'|   - Helper Methods ->   |'
'+-------------------------+'
