VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Dict"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Dict_ As Object, Iter_ As Collection


Public Sub Add(Key As Variant, Value As Variant)
    Dict_.Add Key, Value
End Sub
Public Sub AddRange(Iterator As Variant)
    ' Dict, Dictionary or Array(Of Array(Of Key, Value?)) '
    If VBA.TypeName(Iterator) = "Dictionary" Or VBA.TypeName(Iterator) = "Dict" Then
        Dim Key As Variant
        For Each Key In Iterator.Keys()
            Me.Add Key, Iterator(Key)
        Next Key
    ElseIf VBA.IsArray(Iterator) Then
        ' if only one value pass -> ["mango"]: this will become Key and Value -> {"mango": "mango"}'
        Dim Item As Variant
        For Each Item In Iterator
            If Not VBA.IsArray(Item) Then VBA.Err.Raise 504, Description:="Expected [Dict, Dictionary or Array(Of Array(Of Key, Value?))]"
            Me.Add Item(LBound(Item)), Item(UBound(Item))
        Next Item
    Else
        VBA.Err.Raise 504, Description:="Expected [Dict, Dictionary or Array(Of Array(Of Key, Value?))]"
    End If
End Sub

Public Function Count() As Long
    Let Count = Dict_.Count()
End Function


Public Property Let CompareMode(ByVal CompMode As VbCompareMethod)
    ' can only change when dictionary is newly created : otherwise raise error '
    If Dict_.Count() > 0 Then VBA.Err.Raise 504, Description:="CompareMode can only change when dictionary is empty"
    Dict_.CompareMode = CompMode
End Property
Public Function ContainsKey(ByVal Key As String) As Boolean
    Let ContainsKey = Dict_.Exists(Key)
End Function
Public Function ContainsValue(ByVal Value As Variant) As Boolean
    Let ContainsValue = False
    
    Dim Val As Variant
    If VBA.IsObject(Value) Then
        For Each Val In Me.Values()
            If Not VBA.IsObject(Val) Then GoTo Continue1
            If Val Is Value Then
                Let ContainsValue = True
                Exit For
            End If
Continue1:
        Next Val
    Else
        For Each Val In Me.Values()
            If VBA.IsObject(Val) Then GoTo Continue2
            If Val = Value Then
                Let ContainsValue = True
                Exit For
            End If
Continue2:
        Next Val
    End If
End Function

Public Property Let Key(OldKey As Variant, NewKey As Variant)
    ' update key. if key not exists, raise error '
    Dict_.Key(OldKey) = NewKey
End Property
Public Function Keys() As Variant
    Let Keys = Dict_.Keys()
End Function
Public Function Values() As Variant
    Let Values = Dict_.Items()
End Function
Public Function Items() As Variant
    Dim Items_() As Variant: ReDim Items_(0 To Me.Count() - 1) As Variant
    Dim Keys As Variant: Let Keys = Me.Keys()
    Dim Vals As Variant: Let Vals = Me.Values()
    
    Dim Index As Long
    For Index = LBound(Keys) To UBound(Vals)
        Let Items_(Index) = Array(Keys(Index), Vals(Index))
    Next Index
    
    Let Items = Items_
End Function

Public Function GetValueOrDefault(ByVal Key As Variant, ByVal Default As Variant) As Variant
    If Me.ContainsKey(Key) Then
        If VBA.IsObject(Dict_(Key)) Then
            Set GetValueOrDefault = Dict_(Key)
        Else
            Let GetValueOrDefault = Dict_(Key)
        End If
    Else
        If VBA.IsObject(Default) Then
            Set GetValueOrDefault = Default
        Else
            Let GetValueOrDefault = Default
        End If
    End If
End Function

Public Sub Remove(Key As Variant)
    Dict_.Remove Key
End Sub
Public Sub RemoveAll()
    Dict_.RemoveAll
End Sub


Private Sub Class_Initialize()
    Set Dict_ = VBA.CreateObject("Scripting.Dictionary")
End Sub
Private Sub Class_Terminate()
    Set Dict_ = Nothing
End Sub

' following function is for [For Each Loop]. donot call it directly: For Each Key In Dict.Keys() -> ...In Dict '
Public Function Enumerator() As IUnknown
Attribute Enumerator.VB_UserMemId = -4
    Set Iter_ = New Collection
    
    Dim Key As Variant
    For Each Key In Me.Keys()
        Iter_.Add Key
    Next Key
    
    Set Enumerator = Iter_.[_NewEnum]
End Function


' following properties are default members: Dict.Item(Key) -> Dict(Key) '
Public Property Get Item(ByVal Key As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    If VBA.IsObject(Dict_(Key)) Then
        Set Item = Dict_(Key)
    Else
        Let Item = Dict_(Key)
    End If
End Property
Public Property Let Item(ByVal Key As Variant, ByVal Value As Variant)
Attribute Item.VB_UserMemId = 0
    If VBA.IsObject(Value) Then
        Set Dict_(Key) = Value
    Else
        Let Dict_(Key) = Value
    End If
End Property
Public Property Set Item(ByVal Key As Variant, ByVal Value As Variant)
Attribute Item.VB_UserMemId = 0
    Set Dict_(Key) = Value
End Property
