VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "VariantType"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Var_ As Variant


' following properties are default member of this class '
Public Property Get Var() As Variant
Attribute Var.VB_UserMemId = 0
    If VBA.IsObject(Var_) Then
        Set Var = Var_
    Else
        Let Var = Var_
    End If
End Property
Public Property Let Var(ByVal VarValue As Variant)
    If VBA.IsObject(VarValue) Then
        Set Var_ = VarValue
    Else
        Let Var_ = VarValue
    End If
End Property
Public Property Set Var(ByVal VarValue As Variant)
    Set Var_ = VarValue
End Property
