VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Printer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function Prettify( _
    ByRef Item As Variant, _
    Optional ByRef IndentSize As Byte = 0, _
    Optional ByRef IndentChar As String = " ", _
    Optional ByRef Indent As Byte = 0 _
) As String

    If VBA.TypeName(Item) = "Dictionary" Or VBA.TypeName(Item) = "Dict" Then
        Let Prettify = PrettifyDictionary(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent)
    ElseIf VBA.TypeName(Item) = "Collection" Or VBA.TypeName(Item) = "Coll" Then
        Let Prettify = PrettifyCollection(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent)
    ElseIf VBA.IsArray(Item) Then
        Let Prettify = PrettifyArray(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent)
    Else
        Let Prettify = PrettifyKeyValue(Item)
    End If
End Function

''' jsonify helper '''
'======================================'
' PRETTIFY DICTIONARY '
'======================================'
Private Function PrettifyDictionary( _
    ByVal Dict As Object, _
    Optional ByVal ParentKey As String = "", _
    Optional ByVal IndentSize As Byte = 0, _
    Optional ByVal IndentChar As String = " ", _
    Optional ByVal Indent As Byte = 0 _
) As String
    
    Dim Key As Variant, Index As Long
    Dim Length As Long: Let Length = Dict.Count() - 1
    Dim ArrLen As Long: Let ArrLen = Length + 3
    Dim ArrPos As Long, ArrLst() As String: ReDim ArrLst(ArrPos To ArrLen) As String
    Dim InnerIndented As String: Let InnerIndented = VBA.String$(Indent * IndentSize + IndentSize, IndentChar)
    Dim OuterIndented As String: Let OuterIndented = VBA.String$(Indent * IndentSize, IndentChar)
    Dim InnerStyle As String:       Let InnerStyle = VBA.IIf(IndentSize = 0, ", ", ",")
    Dim OuterStyle As String:       Let OuterStyle = VBA.IIf(IndentSize = 0 And Length <> -1, " ", "")
    
    ArrayAppend ArrLst, ArrPos, ArrLen, OuterIndented & VBA.IIf(ParentKey = "", "{" & _
    OuterStyle, PrettifyKeyValue(ParentKey) & ": {" & OuterStyle)
    
    For Each Key In Dict.Keys()
        If VBA.TypeName(Dict(Key)) = "Dictionary" Or VBA.TypeName(Dict(Key)) = "Dict" Then
            ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyDictionary(Dict(Key), Key, IndentSize, IndentChar, Indent + 1) _
                & VBA.IIf(Index = Length, "", InnerStyle)
        ElseIf VBA.TypeName(Dict(Key)) = "Collection" Or VBA.TypeName(Dict(Key)) = "Coll" Then
            ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyCollection(Dict(Key), Key, IndentSize, IndentChar, Indent + 1) _
                & VBA.IIf(Index = Length, "", InnerStyle)
        ElseIf VBA.IsArray(Dict(Key)) Then
            ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyArray(Dict(Key), Key, IndentSize, IndentChar, Indent + 1) _
                & VBA.IIf(Index = Length, "", InnerStyle)
        Else
            ArrayAppend ArrLst, ArrPos, ArrLen, InnerIndented & PrettifyKeyValue(Key) _
                & ": " & PrettifyKeyValue(Dict(Key)) & VBA.IIf(Index = Length, "", InnerStyle)
        End If
        Let Index = Index + 1
    Next Key
    ArrayAppend ArrLst, ArrPos, ArrLen, VBA.IIf(Length < 0, "}", OuterIndented & OuterStyle + "}")
    
    ReDim Preserve ArrLst(0 To WorksheetFunction.Max(ArrPos - 1, 0)) As String
    Let PrettifyDictionary = VBA.Join(ArrLst, VBA.IIf(IndentSize = 0 Or Length = -1, "", VBA.vbLf))
End Function
'======================================'
' PRETTIFY DICTIONARY '
'======================================'

'======================================'
' PRETTIFY COLLECTION '
'======================================'
Private Function PrettifyCollection( _
    ByVal Coll As Object, _
    Optional ByVal ParentKey As String = "", _
    Optional ByVal IndentSize As Byte = 0, _
    Optional ByVal IndentChar As String = " ", _
    Optional ByVal Indent As Byte = 0 _
) As String
    
    Dim Item As Variant, Index As Long
    Dim Length As Long: Let Length = Coll.Count() - 1
    Dim ArrLen As Long: Let ArrLen = Length + 3
    Dim ArrPos As Long, ArrLst() As String: ReDim ArrLst(ArrPos To ArrLen) As String
    Dim InnerIndented As String: Let InnerIndented = VBA.String$(Indent * IndentSize + IndentSize, IndentChar)
    Dim OuterIndented As String: Let OuterIndented = VBA.String$(Indent * IndentSize, IndentChar)
    Dim Style         As String:         Let Style = VBA.IIf(IndentSize = 0, ", ", ",")
    
    Dim IterSymbol(0 To 1) As String ' print collection as tuple. because vba collection is readonly '
    Let IterSymbol(0) = VBA.IIf(TypeOf Coll Is Collection, "(", "[")
    Let IterSymbol(1) = VBA.IIf(TypeOf Coll Is Collection, ")", "]")
    
    ArrayAppend ArrLst, ArrPos, ArrLen, OuterIndented & VBA.IIf(ParentKey = "", IterSymbol(0), PrettifyKeyValue(ParentKey) & ": " & IterSymbol(0))
    
    For Each Item In Coll
        If VBA.TypeName(Item) = "Dictionary" Or VBA.TypeName(Item) = "Dict" Then
            ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyDictionary(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent + 1) _
                                             & VBA.IIf(Index = Length, "", Style)
        ElseIf VBA.TypeName(Item) = "Collection" Or VBA.TypeName(Item) = "Coll" Then
            ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyCollection(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent + 1) _
                                             & VBA.IIf(Index = Length, "", Style)
        ElseIf VBA.IsArray(Item) Then
            ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyArray(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent + 1) _
                                             & VBA.IIf(Index = Length, "", Style)
        Else
            ArrayAppend ArrLst, ArrPos, ArrLen, InnerIndented & PrettifyKeyValue(Item) _
                                             & VBA.IIf(Index = Length, "", Style)
        End If
        Let Index = Index + 1
    Next Item
    
    ArrayAppend ArrLst, ArrPos, ArrLen, VBA.IIf(Length < 0, IterSymbol(1), OuterIndented & IterSymbol(1))
    
    ReDim Preserve ArrLst(0 To WorksheetFunction.Max(ArrPos - 1, 0)) As String
    Let PrettifyCollection = VBA.Join(ArrLst, VBA.IIf(IndentSize = 0 Or Length = -1, "", VBA.vbLf))
End Function
'======================================'
' PRETTIFY COLLECTION '
'======================================'

'======================================'
' PRETTIFY ARRAY '
'======================================'
Private Function PrettifyArray( _
    ByVal Arr As Variant, _
    Optional ByVal ParentKey As String = "", _
    Optional ByVal IndentSize As Byte = 0, _
    Optional ByVal IndentChar As String = " ", _
    Optional ByVal Indent As Byte = 0, _
    Optional ByVal IsLast As Boolean = True _
) As String

    Dim IsEmpty As Boolean: Let IsEmpty = LBound(Arr, 1) > UBound(Arr, 1)
    Dim ArrLen As Long: Let ArrLen = UBound(Arr) + 2
    Dim ArrPos As Long, ArrLst() As String: ReDim ArrLst(ArrPos To ArrLen) As String
    Dim Indented As String: Let Indented = VBA.String$(Indent * IndentSize, IndentChar)
    
    ArrayAppend ArrLst, ArrPos, ArrLen, Indented & VBA.IIf(ParentKey = "", "[", PrettifyKeyValue(ParentKey) & ": [")
    
    If IsEmpty Then
        ArrayAppend ArrLst, ArrPos, ArrLen, "]" & VBA.IIf(IsLast, "", ",")
    Else
        Dim Dimensions() As Variant: ReDim Dimensions(1 To GetDimensions(Arr)) As Variant
        ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyArrayRecursive(Arr, Dimensions, IndentSize, IndentChar, Indent)
        ArrayAppend ArrLst, ArrPos, ArrLen, Indented & "]" & VBA.IIf(IsLast, "", ",")
    End If
    
    ReDim Preserve ArrLst(0 To WorksheetFunction.Max(ArrPos - 1, 0)) As String
    Let PrettifyArray = VBA.Join(ArrLst, VBA.IIf(IndentSize = 0 Or IsEmpty, "", VBA.vbLf))
End Function

Private Function PrettifyArrayRecursive( _
    ByRef Arr As Variant, _
    ByRef Dimensions As Variant, _
    Optional ByVal IndentSize As Byte = 0, _
    Optional ByVal IndentChar As String = " ", _
    Optional ByVal Indent As Byte = 0, _
    Optional ByVal Depth As Byte = 1 _
) As String

    Dim Length As Long: Let Length = UBound(Arr, Depth)
    Dim ArrLen As Long: Let ArrLen = Length + 2
    Dim ArrPos As Long, ArrLst() As String: ReDim ArrLst(ArrPos To ArrLen) As String
    Dim Indented As String: Let Indented = VBA.String$(Indent * IndentSize + IndentSize, IndentChar)
    Dim Style As String:       Let Style = VBA.IIf(IndentSize = 0, ", ", ",")
    
    Dim Index As Long: For Index = LBound(Arr, Depth) To UBound(Arr, Depth)
        Dimensions(Depth) = Index
        
        If Depth = UBound(Dimensions) Then
            Dim Item As Variant
            If IsObj(Arr, Dimensions) Then
                Set Item = GetObj(Arr, Dimensions)
            Else
                Let Item = GetItm(Arr, Dimensions)
            End If
            
            If VBA.TypeName(Item) = "Dictionary" Or VBA.TypeName(Item) = "Dict" Then
                ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyDictionary(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent + 1) _
                    & VBA.IIf(Index = Length, "", ",")
            ElseIf VBA.TypeName(Item) = "Collection" Or VBA.TypeName(Item) = "Coll" Then
                ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyCollection(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent + 1) _
                    & VBA.IIf(Index = Length, "", ",")
            ElseIf VBA.IsArray(Item) Then
                ' go deeper '
                ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyArray(Item, IndentSize:=IndentSize, IndentChar:=IndentChar, Indent:=Indent _
                    + 1, IsLast:=Index = Length)
            Else
                ' reach the last dimension. this is real element '
                ArrayAppend ArrLst, ArrPos, ArrLen, Indented & PrettifyKeyValue(Item) _
                    & VBA.IIf(Index = Length, "", Style)
            End If
        Else
            ' goto next dimension '
            ArrayAppend ArrLst, ArrPos, ArrLen, Indented & "["
            ArrayAppend ArrLst, ArrPos, ArrLen, PrettifyArrayRecursive(Arr, Dimensions, IndentSize, IndentChar, Indent + 1, Depth + 1)
            ArrayAppend ArrLst, ArrPos, ArrLen, Indented & "]" & VBA.IIf(Index = Length, "", ",")
        End If
    Next
    
    ReDim Preserve ArrLst(0 To WorksheetFunction.Max(ArrPos - 1, 0)) As String
    Let PrettifyArrayRecursive = VBA.Join(ArrLst, VBA.IIf(IndentSize = 0, "", VBA.vbLf))
End Function
'======================================'
' PRETTIFY ARRAY '
'======================================'

'======================================'
' PRETTIFY ARRAY HELPER '
'======================================'
Private Function GetDimensions(ByRef Arr As Variant) As Byte
    
    On Error GoTo Done
    Dim Dimension As Byte: For Dimension = 1 To 60 ' VBA max 60 dimensions '
        Dim Index As Byte: Let Index = LBound(Arr, Dimension)
        Let GetDimensions = Dimension
    Next
Done:
    ' if error happen. goto Tools -> Options -> General -> Error traping: select -> 'break on unhandled errors'
End Function
Private Function GetItm(ByRef Arr As Variant, ByRef Dms As Variant) As Variant
    Select Case UBound(Dms) - LBound(Dms) + 1
        Case 1:  Let GetItm = Arr(Dms(1))
        Case 2:  Let GetItm = Arr(Dms(1), Dms(2))
        Case 3:  Let GetItm = Arr(Dms(1), Dms(2), Dms(3))
        Case 4:  Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4))
        Case 5:  Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5))
        Case 6:  Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6))
        Case 7:  Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7))
        Case 8:  Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8))
        Case 9:  Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9))
        Case 10: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10))
        Case 11: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11))
        Case 12: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12))
        Case 13: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13))
        Case 14: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14))
        Case 15: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15))
        Case 16: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16))
        Case 17: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17))
        Case 18: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18))
        Case 19: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19))
        Case 20: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20))
        Case 21: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21))
        Case 22: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22))
        Case 23: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23))
        Case 24: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24))
        Case 25: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25))
        Case 26: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26))
        Case 27: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27))
        Case 28: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28))
        Case 29: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29))
        Case 30: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30))
        Case 31: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31))
        Case 32: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32))
        Case 33: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33))
        Case 34: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34))
        Case 35: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35))
        Case 36: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36))
        Case 37: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37))
        Case 38: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38))
        Case 39: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39))
        Case 40: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40))
        Case 41: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41))
        Case 42: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42))
        Case 43: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43))
        Case 44: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44))
        Case 45: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45))
        Case 46: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46))
        Case 47: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47))
        Case 48: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48))
        Case 49: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49))
        Case 50: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50))
        Case 51: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51))
        Case 52: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52))
        Case 53: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53))
        Case 54: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54))
        Case 55: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55))
        Case 56: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56))
        Case 57: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57))
        Case 58: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58))
        Case 59: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58), Dms(59))
        Case 60: Let GetItm = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58), Dms(59), Dms(60))
    End Select
End Function
Private Function GetObj(ByRef Arr As Variant, ByRef Dms As Variant) As Variant
    Select Case UBound(Dms) - LBound(Dms) + 1
        Case 1:  Set GetObj = Arr(Dms(1))
        Case 2:  Set GetObj = Arr(Dms(1), Dms(2))
        Case 3:  Set GetObj = Arr(Dms(1), Dms(2), Dms(3))
        Case 4:  Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4))
        Case 5:  Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5))
        Case 6:  Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6))
        Case 7:  Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7))
        Case 8:  Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8))
        Case 9:  Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9))
        Case 10: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10))
        Case 11: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11))
        Case 12: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12))
        Case 13: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13))
        Case 14: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14))
        Case 15: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15))
        Case 16: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16))
        Case 17: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17))
        Case 18: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18))
        Case 19: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19))
        Case 20: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20))
        Case 21: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21))
        Case 22: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22))
        Case 23: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23))
        Case 24: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24))
        Case 25: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25))
        Case 26: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26))
        Case 27: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27))
        Case 28: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28))
        Case 29: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29))
        Case 30: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30))
        Case 31: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31))
        Case 32: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32))
        Case 33: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33))
        Case 34: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34))
        Case 35: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35))
        Case 36: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36))
        Case 37: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37))
        Case 38: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38))
        Case 39: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39))
        Case 40: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40))
        Case 41: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41))
        Case 42: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42))
        Case 43: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43))
        Case 44: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44))
        Case 45: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45))
        Case 46: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46))
        Case 47: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47))
        Case 48: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48))
        Case 49: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49))
        Case 50: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50))
        Case 51: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51))
        Case 52: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52))
        Case 53: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53))
        Case 54: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54))
        Case 55: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55))
        Case 56: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56))
        Case 57: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57))
        Case 58: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58))
        Case 59: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58), Dms(59))
        Case 60: Set GetObj = Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58), Dms(59), Dms(60))
    End Select
End Function
Private Function IsObj(ByRef Arr As Variant, ByRef Dms As Variant) As Boolean
    Select Case UBound(Dms) - LBound(Dms) + 1
        Case 1:  Let IsObj = VBA.IsObject(Arr(Dms(1)))
        Case 2:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2)))
        Case 3:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3)))
        Case 4:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4)))
        Case 5:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5)))
        Case 6:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6)))
        Case 7:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7)))
        Case 8:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8)))
        Case 9:  Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9)))
        Case 10: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10)))
        Case 11: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11)))
        Case 12: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12)))
        Case 13: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13)))
        Case 14: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14)))
        Case 15: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15)))
        Case 16: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16)))
        Case 17: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17)))
        Case 18: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18)))
        Case 19: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19)))
        Case 20: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20)))
        Case 21: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21)))
        Case 22: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22)))
        Case 23: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23)))
        Case 24: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24)))
        Case 25: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25)))
        Case 26: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26)))
        Case 27: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27)))
        Case 28: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28)))
        Case 29: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29)))
        Case 30: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30)))
        Case 31: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31)))
        Case 32: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32)))
        Case 33: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33)))
        Case 34: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34)))
        Case 35: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35)))
        Case 36: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36)))
        Case 37: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37)))
        Case 38: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38)))
        Case 39: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39)))
        Case 40: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40)))
        Case 41: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41)))
        Case 42: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42)))
        Case 43: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43)))
        Case 44: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44)))
        Case 45: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45)))
        Case 46: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46)))
        Case 47: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47)))
        Case 48: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48)))
        Case 49: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49)))
        Case 50: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50)))
        Case 51: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51)))
        Case 52: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52)))
        Case 53: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53)))
        Case 54: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54)))
        Case 55: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55)))
        Case 56: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56)))
        Case 57: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57)))
        Case 58: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58)))
        Case 59: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58), Dms(59)))
        Case 60: Let IsObj = VBA.IsObject(Arr(Dms(1), Dms(2), Dms(3), Dms(4), Dms(5), Dms(6), Dms(7), Dms(8), Dms(9), Dms(10), Dms(11), Dms(12), Dms(13), Dms(14), Dms(15), Dms(16), Dms(17), Dms(18), Dms(19), Dms(20), Dms(21), Dms(22), Dms(23), Dms(24), Dms(25), Dms(26), Dms(27), Dms(28), Dms(29), Dms(30), Dms(31), Dms(32), Dms(33), Dms(34), Dms(35), Dms(36), Dms(37), Dms(38), Dms(39), Dms(40), Dms(41), Dms(42), Dms(43), Dms(44), Dms(45), Dms(46), Dms(47), Dms(48), Dms(49), Dms(50), Dms(51), Dms(52), Dms(53), Dms(54), Dms(55), Dms(56), Dms(57), Dms(58), Dms(59), Dms(60)))
    End Select
End Function
'======================================'
' PRETTIFY ARRAY HELPER '
'======================================'


Private Sub ArrayAppend(ByRef ArrLst() As String, ByRef ArrPos As Long, ByRef ArrLen As Long, ByRef Value As String)
    If ArrPos > ArrLen Then
        Let ArrLen = ArrLen * 2 + 2
        ReDim Preserve ArrLst(LBound(ArrLst) To ArrLen) As String
    End If
    Let ArrLst(ArrPos) = Value
    Let ArrPos = ArrPos + 1
End Sub

Private Function PrettifyKeyValue(ByRef Item As Variant) As String
    Select Case VBA.VarType(Item)
        Case VBA.vbBoolean
            If Item Then
                Let PrettifyKeyValue = "true"
            Else
                Let PrettifyKeyValue = "false"
            End If
        Case VBA.vbString
            If Item = VBA.vbNullString Then
                Let PrettifyKeyValue = """"""
            Else
                Let PrettifyKeyValue = """" & EncodeText(Item) & """"
            End If
        Case VBA.vbEmpty, vbNull
            Let PrettifyKeyValue = "null"
        Case VBA.vbInteger, VBA.vbLong, VBA.vbSingle, VBA.vbDouble, VBA.vbCurrency, VBA.vbDecimal
            Let PrettifyKeyValue = VBA.Replace(Item, ",", ".")
        Case VBA.vbObject
            Select Case VBA.TypeName(Item)
                Case "Empty", "Nothing"
                    Let PrettifyKeyValue = "null"
                Case Else
                    Let PrettifyKeyValue = VBA.TypeName(Item)
            End Select
        Case Else
            Let PrettifyKeyValue = Item
    End Select
End Function
Private Function EncodeText(ByRef Text As Variant) As String
    Dim StrLen As Long: Let StrLen = 4
    Dim StrPos As Long: Let StrPos = 1
    Dim StrTxt As String: Let StrTxt = VBA.Space$(StrLen)

    Dim Index As Long: For Index = 1 To VBA.Len(Text)
        Dim CharS As String: Let CharS = VBA.Mid$(Text, Index, 1)
        Dim CharC As Long: Let CharC = VBA.AscW(CharS)

        If CharC < 0 Then CharC = CharC + 65536

        Select Case CharC
            Case 34 ' " -> \" '
                Let CharS = "\"""
            Case 92 ' \ -> \\ '
                Let CharS = "\\"
            Case 8 ' backspace -> \b '
                Let CharS = "\b"
            Case 12 ' form feed -> \f '
                Let CharS = "\f"
            Case 10 ' line feed -> \n '
                Let CharS = "\n"
            Case 13 ' carriage return -> \r '
                Let CharS = "\r"
            Case 9 ' tab -> \t '
                Let CharS = "\t"
            Case 0 To 31, 127 To 65535 ' non-ascii characters convert to 4-digit hex '
                Let CharS = "\u" & VBA.Right$("0000" & VBA.Hex$(CharC), 4)
        End Select

        StringAppend StrTxt, StrPos, StrLen, CharS
    Next Index

    Let EncodeText = AppendedString(StrTxt, StrPos)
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

