VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Diagnostics"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function Report( _
    ByRef Syntax As String, _
    ByRef ErrLex As Lex, _
    ByRef ErrTyp As String, _
    ByRef ErrMsg As String _
) As String
    If ErrLex.Type_ = EoFLex Then
        Let Report = Syntax & VBA.vbLf
        Let Report = Report & VBA.Space$(VBA.Len(Syntax)) & "^"
        Let Report = Report & VBA.vbLf & ErrTyp & ErrMsg
        Exit Function
    End If
    
    Dim IsStr As Boolean: Let IsStr = ErrLex.Type_ = StringLex
    Let Report = Syntax & VBA.vbLf
    Let Report = Report & VBA.Space$(IIf(IsStr, ErrLex.Position, ErrLex.Position - 1)) & VBA.String$(VBA.Len(ErrLex.Value), "^")
    Let Report = Report & VBA.vbLf & ErrTyp & ErrMsg
End Function
