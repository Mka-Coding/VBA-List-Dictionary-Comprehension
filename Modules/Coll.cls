VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Coll"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private ArrLst() As Variant, _
          ArrPos As Long, _
          ArrLen As Long, _
          CapLen As Long, _
          Enumer As Collection

Public Sub Add(Item As Variant)
    If ArrPos > ArrLen Then
        Let ArrLen = Me.Capacity() * 2 - 1
        ReDim Preserve ArrLst(0 To ArrLen) As Variant
    End If
    If VBA.IsObject(Item) Then Set ArrLst(ArrPos) = Item Else Let ArrLst(ArrPos) = Item
    Let ArrPos = ArrPos + 1
End Sub

Public Sub AddRange(Iterator As Variant)
    If VBA.TypeName(Iterator) = "Collection" Or VBA.TypeName(Iterator) = "Coll" Or _
       VBA.IsArray(Iterator) Then
        Dim Item As Variant
        For Each Item In Iterator
            Me.Add Item
        Next Item
    Else
        VBA.Err.Raise 504, Description:="Expected [Coll, Collection or Array]"
    End If
End Sub

Public Sub Insert(Item As Variant, Index As Long)
    If Index < 0 Or Index > ArrPos - 1 Then VBA.Err.Raise 504, Description:="Index out of range"
    If ArrPos > ArrLen Then
        Let ArrLen = Me.Capacity() * 2 - 1
        ReDim Preserve ArrLst(0 To ArrLen) As Variant
    End If
    
    Dim Buffer As Long
    For Buffer = ArrPos - 1 To Index Step -1
        If VBA.IsObject(ArrLst(Buffer)) Then
            Set ArrLst(Buffer + 1) = ArrLst(Buffer)
        Else
            Let ArrLst(Buffer + 1) = ArrLst(Buffer)
        End If
    Next Buffer
    
    If VBA.IsObject(Item) Then Set ArrLst(Index) = Item Else Let ArrLst(Index) = Item
    Let ArrPos = ArrPos + 1
End Sub

Public Sub InsertRange(Iterator As Variant, Index As Long)
    If Index > ArrPos - 1 Then VBA.Err.Raise 504, Description:="Index out of range"
    
    Dim Length As Long, ToArray As Variant
    If VBA.TypeName(Iterator) = "Collection" Or _
       VBA.TypeName(Iterator) = "Coll" Then
        Let Length = Iterator.Count()
        Set ToArray = Iterator
    ElseIf VBA.IsArray(Iterator) Then
        If LBound(Iterator) > UBound(Iterator) Then Exit Sub ' empty array '
        Let Length = GetArraySize(Iterator)
        Let ToArray = Iterator
    Else
        VBA.Err.Raise 504, Description:="Expected [Coll, Collection or Array]"
    End If
    
    If Length = 0 Then Exit Sub
    EnsureArraySize Me.Capacity() * 2 - 1, ArrPos + Length - 1

    Dim Buffer As Long                           ' make space for inserted items '
    For Buffer = ArrPos - 1 To Index Step -1
        If VBA.IsObject(ArrLst(Buffer)) Then
            Set ArrLst(Buffer + Length) = ArrLst(Buffer)
        Else
            Let ArrLst(Buffer + Length) = ArrLst(Buffer)
        End If
    Next Buffer

    Dim Item As Variant: Let Buffer = Index
    For Each Item In ToArray
        If VBA.IsObject(Item) Then
            Set ArrLst(Buffer) = Item
        Else
            Let ArrLst(Buffer) = Item
        End If
        Let Buffer = Buffer + 1
    Next Item
    Let ArrPos = ArrPos + Length
End Sub

Private Function GetArraySize(ByRef Arr As Variant) As Long
    Dim DmsSize As New Collection
    On Error GoTo Done
    Dim Dms As Byte: For Dms = 1 To 60           ' VBA max 60 dimensions '
        DmsSize.Add UBound(Arr, Dms) - LBound(Arr, Dms) + 1
    Next
Done:

    Let GetArraySize = DmsSize(1)
    If DmsSize.Count > 1 Then
        For Dms = 2 To DmsSize.Count
            Let GetArraySize = GetArraySize * DmsSize(Dms)
        Next Dms
    End If
End Function

Private Sub EnsureArraySize(ExpectedSize&, RequiredSize&)
    If RequiredSize > ArrLen Then
        If RequiredSize > ExpectedSize Then
            ReDim Preserve ArrLst(0 To RequiredSize) As Variant
            Let ArrLen = RequiredSize
        Else
            ReDim Preserve ArrLst(0 To ExpectedSize) As Variant
            Let ArrLen = ExpectedSize
        End If
    End If
End Sub

Public Function Pop(Optional Index As Variant) As Variant
    If ArrPos = 0 Then VBA.Err.Raise 504, Description:="Coll is empty"
    If VBA.IsMissing(Index) Then
        Let Index = ArrPos - 1
    Else
        If Index > ArrPos - 1 Then VBA.Err.Raise 504, Description:="Index out of range"
    End If
    
    If VBA.IsObject(ArrLst(Index)) Then
        Set Pop = ArrLst(Index)
    Else
        Let Pop = ArrLst(Index)
    End If
    
    Let ArrPos = ArrPos - 1
    If Index < ArrPos Then
        Dim Pos As Long
        For Pos = Index To ArrPos - 1
            If VBA.IsObject(ArrLst(Pos + 1)) Then
                Set ArrLst(Pos) = ArrLst(Pos + 1)
            Else
                Let ArrLst(Pos) = ArrLst(Pos + 1)
            End If
        Next Pos
    End If
    Let ArrLst(ArrPos) = Empty
End Function

Public Sub Remove(ByVal Index As Long, Optional ByVal Count As Long = 1)
    If Index > ArrPos - 1 Then VBA.Err.Raise 504, Description:="Index out of range"
    If Count < 1 Then VBA.Err.Raise 504, Description:="Count must be greater than 0"
    
    If Index < ArrPos - 1 Then
        Dim Pos As Long
        For Pos = Index To ArrPos - 1
            If Pos + Count > ArrPos - 1 Then Exit For
            If VBA.IsObject(ArrLst(Pos + Count)) Then
                Set ArrLst(Pos) = ArrLst(Pos + Count)
            Else
                Let ArrLst(Pos) = ArrLst(Pos + Count)
            End If
            Let ArrLst(Pos + Count) = Empty
        Next Pos
    Else
        Let ArrLst(Index) = Empty
    End If
    
    Let ArrPos = Application.WorksheetFunction.Max(ArrPos - Count, Index)
End Sub

Public Sub RemoveItem(Item As Variant)
    If ArrPos = 0 Then Exit Sub
    
    Dim Index As Long
    If VBA.IsObject(Item) Then
        For Index = ArrPos - 1 To 0 Step -1
            If Not VBA.IsObject(ArrLst(Index)) Then GoTo Continue1
            If ArrLst(Index) Is Item Then
                Me.Remove Index
            End If
Continue1:
        Next Index
    Else
        For Index = ArrPos - 1 To 0 Step -1
            If VBA.IsObject(ArrLst(Index)) Then GoTo Continue2
            If ArrLst(Index) = Item Then
                Me.Remove Index
            End If
Continue2:
        Next Index
    End If
End Sub

Public Function Contains(Item As Variant) As Boolean
    Let Contains = False
    If ArrPos = 0 Then Exit Function
    
    Dim Index As Long
    If VBA.IsObject(Item) Then
        For Index = 0 To ArrPos - 1
            If Not VBA.IsObject(ArrLst(Index)) Then GoTo Continue1
            If ArrLst(Index) Is Item Then
                Let Contains = True
                Exit For
            End If
Continue1:
        Next Index
    Else
        For Index = 0 To ArrPos - 1
            If VBA.IsObject(ArrLst(Index)) Then GoTo Continue2
            If ArrLst(Index) = Item Then
                Let Contains = True
                Exit For
            End If
Continue2:
        Next Index
    End If
End Function

Public Function CountOf(Item As Variant) As Long
    Let CountOf = 0
    If ArrPos = 0 Then Exit Function
    
    Dim Index As Long
    If VBA.IsObject(Item) Then
        For Index = 0 To ArrPos - 1
            If Not VBA.IsObject(ArrLst(Index)) Then GoTo Continue1
            If ArrLst(Index) Is Item Then
                Let CountOf = CountOf + 1
            End If
Continue1:
        Next Index
    Else
        For Index = 0 To ArrPos - 1
            If VBA.IsObject(ArrLst(Index)) Then GoTo Continue2
            If ArrLst(Index) = Item Then
                Let CountOf = CountOf + 1
            End If
Continue2:
        Next Index
    End If
End Function

Public Function IndexOf(Item As Variant) As Long
    Let IndexOf = -1
    If ArrPos = 0 Then Exit Function
    
    Dim Index As Long
    If VBA.IsObject(Item) Then
        For Index = 0 To ArrPos - 1
            If Not VBA.IsObject(ArrLst(Index)) Then GoTo Continue1
            If ArrLst(Index) Is Item Then
                Let IndexOf = Index
                Exit For
            End If
Continue1:
        Next Index
    Else
        For Index = 0 To ArrPos - 1
            If VBA.IsObject(ArrLst(Index)) Then GoTo Continue2
            If ArrLst(Index) = Item Then
                Let IndexOf = Index
                Exit For
            End If
Continue2:
        Next Index
    End If
End Function

Public Function LastIndexOf(Item As Variant) As Long
    Let LastIndexOf = -1
    If ArrPos = 0 Then Exit Function
    
    Dim Index As Long
    If VBA.IsObject(Item) Then
        For Index = ArrPos - 1 To 0 Step -1
            If Not VBA.IsObject(ArrLst(Index)) Then GoTo Continue1
            If ArrLst(Index) Is Item Then
                Let LastIndexOf = Index
                Exit For
            End If
Continue1:
        Next Index
    Else
        For Index = ArrPos - 1 To 0 Step -1
            If VBA.IsObject(ArrLst(Index)) Then GoTo Continue2
            If ArrLst(Index) = Item Then
                Let LastIndexOf = Index
                Exit For
            End If
Continue2:
        Next Index
    End If
End Function

Public Sub Clear()
    Let ArrPos = 0
    Let ArrLen = CapLen
    ReDim ArrLst(ArrPos To ArrLen) As Variant
End Sub

Public Function ToArray() As Variant()
    If ArrPos = 0 Then
        Let ToArray = Array()
    Else
        Let ToArray = ArrLst
        ReDim Preserve ToArray(0 To ArrPos - 1) As Variant
    End If
End Function

Public Function Count() As Long
    Let Count = ArrPos
End Function

Public Property Get Capacity() As Long
    Let Capacity = UBound(ArrLst) - LBound(ArrLst) + 1
End Property

Public Property Let Capacity(ByVal CapValue As Long)
    If ArrPos > 0 Then VBA.Err.Raise 504, Description:="Capacity can only change when coll is empty"
    If CapValue < 1 Then VBA.Err.Raise 504, Description:="Capacity cannot be less than 1"
    
    Let CapLen = CapValue - 1
    Let ArrLen = CapLen
    
    ReDim ArrLst(ArrPos To ArrLen) As Variant
End Property

Private Sub Class_Initialize()
    Let ArrPos = 0
    Let CapLen = 15
    Let ArrLen = 15
    ReDim ArrLst(ArrPos To ArrLen) As Variant
End Sub

Private Sub Class_Terminate()
    Let ArrPos = 0
    Let ArrLen = 0
    Erase ArrLst
End Sub

' same for negative numbers '
' Arg1 -> include, Arg2 -> exclude '
' Slice(8) -> 0 to 7 '
' Slice(2, 7) -> 2 to 6 '
' Slice(0, 8, 2) -> 0 to 7 Step 2 '
' Slide(7, -1, -1) -> 7 to 0 Step -1: reverse list '
Public Function Slice(ParamArray Args() As Variant) As Coll
    Set Slice = New Coll
    
    Dim StartVal As Long, StopVal As Long, StepVal As Long
    Select Case UBound(Args) - LBound(Args) + 1
        Case 0
            VBA.Err.Raise 504, Description:="Slice():" & " too few arguments, (expected 1-3, given 0)"
        Case 1
            Let StartVal = 0
            Let StopVal = Args(0)
            Let StepVal = 1
        Case 2
            Let StartVal = Args(0)
            Let StopVal = Args(1)
            Let StepVal = 1
        Case 3
            Let StartVal = Args(0)
            Let StopVal = Args(1)
            Let StepVal = Args(2)

            If StepVal = 0 Then VBA.Err.Raise 504, Description:="Step cannot be zero" ' validate steps '
        Case Else
            VBA.Err.Raise 504, Description:="Slice(" & VBA.Join(Args, ", ") & "):" & " too many arguments, (expected 1-3, given " & UBound(Args) - LBound(Args) + 1 & ")"
    End Select

    ' calculate the exact number of element '
    Let StopVal = VBA.IIf(StepVal > 0, StopVal - 1, StopVal + 1)

    Dim Index As Long
    For Index = StartVal To StopVal Step StepVal
        Slice.Add ArrLst(Index)
    Next Index
End Function

' following function is for [For Each Loop]. donot call it directly: For Each Item In Coll.ToArray() -> ...In Coll '
Public Function Enumerator() As IUnknown
Attribute Enumerator.VB_UserMemId = -4
    Set Enumer = New Collection
    
    Dim Item As Variant
    For Each Item In Me.ToArray()
        Enumer.Add Item
    Next Item
    
    Set Enumerator = Enumer.[_NewEnum]
End Function

' -1 -> last-item, 0 -> first-item, -2 -> 2nd last-item... '
' following properties are default members: Coll.Item(Index) -> Coll(Index) '
Public Property Get Item(ByVal Index As Long) As Variant
Attribute Item.VB_UserMemId = 0
    If Index < 0 Then Let Index = ArrPos + Index
    If Index > ArrPos - 1 Then VBA.Err.Raise 504, Description:="Index out of range"
    
    If VBA.IsObject(ArrLst(Index)) Then
        Set Item = ArrLst(Index)
    Else
        Let Item = ArrLst(Index)
    End If
End Property
Public Property Let Item(ByVal Index As Long, ByVal NewItem As Variant)
    If Index < 0 Then Let Index = ArrPos + Index
    If Index > ArrPos - 1 Then VBA.Err.Raise 504, Description:="Index out of range"
    
    If VBA.IsObject(NewItem) Then
        Set ArrLst(Index) = NewItem
    Else
        Let ArrLst(Index) = NewItem
    End If
End Property
Public Property Set Item(ByVal Index As Long, ByVal NewItem As Variant)
    If Index < 0 Then Let Index = ArrPos + Index
    If Index > ArrPos - 1 Then VBA.Err.Raise 504, Description:="Index out of range"
    
    Set ArrLst(Index) = NewItem
End Property


