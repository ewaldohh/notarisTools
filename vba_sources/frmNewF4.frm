Attribute VB_Name = "frmNewF4"
Attribute VB_Base = "0{E63352D7-40C9-41F5-B672-53F9041E033A}{7BB14E42-043D-4A89-9B98-533F75B7D766}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Option Explicit
#If VBA7 Then
Private Declare PtrSafe Function HTMLHelp Lib "hhctrl.ocx" Alias "HtmlHelpA" _
    (ByVal hwndCaller As Long, _
     ByVal pszFile As String, _
     ByVal uCommand As Long, _
     dwData As Any) As Long
#Else
Private Declare Function HTMLHelp Lib "hhctrl.ocx" Alias "HtmlHelpA" _
    (ByVal hwndCaller As Long, _
     ByVal pszFile As String, _
     ByVal uCommand As Long, _
     dwData As Any) As Long
#End If
Const HH_DISPLAY_TOPIC As Long = 0
Const HH_HELP_CONTEXT As Long = &HF
Dim SumFooter, SumUpLine, SumNoPageNot, SumKopLine, SumOldLine, SumTTPLine, i As Integer
Private Sub chkGrsDatar_Click()
    If chkGrsDatar.Value = True Then
        Me.cmdApplyy.SetFocus
    Else
        Me.cmdClose.SetFocus
    End If
End Sub
Private Sub chkGrsKiri_Click()
    If chkGrsKiri.Value = True Then
        Me.cmdApplyy.SetFocus
    Else
        Me.cmdClose.SetFocus
    End If
End Sub
Private Sub chkGrsttp_Click()
    If chkGrsttp.Value = True Then
        Me.cmdApplyy.SetFocus
    Else
        Me.cmdClose.SetFocus
    End If
End Sub
Private Sub chkGrsManual_Click()
    If chkGrsManual.Value = True Then
        Me.cmdApplyy.SetFocus
    Else
        Me.cmdClose.SetFocus
    End If
End Sub
Private Sub chkHapusKop_Click()
If chkHapusKop.Value = True Then
        Me.cmdApplyy.SetFocus
    Else
        Me.cmdClose.SetFocus
    End If
End Sub
Private Sub chkNoHalNot_Click()
    If chkNoHalNot.Value = True Then
        Me.cmdApplyy.SetFocus
    Else
        Me.cmdClose.SetFocus
    End If
End Sub
Private Sub chkFooter_Click()
    If chkFooter.Value = True Then
        Me.cmdApplyy.SetFocus
    Else
        Me.cmdClose.SetFocus
    End If
End Sub
'Private Sub chkOldLine_Click()
'If chkOldLine.Value = True Then
'        Me.cmdApplyy.SetFocus
'    Else
'        Me.cmdClose.SetFocus
'    End If
'End Sub
Private Sub cmdApplyy_Click()
Dim wait As String
    If Me.chkGrsDatar.Value = False And _
        Me.chkGrsKiri.Value = False And _
        Me.chkGrsttp.Value = False And _
        Me.chkGrsManual.Value = False And _
        Me.chkFooter.Value = False And _
        Me.chkNoHalNot.Value = False And _
        Me.chkHapusKop.Value = False Then
        'Me.chkOldLine.Value = False Then
        MsgBox "Belum memilih pilihan yang akan dihapus", vbOKOnly, "Pilihan Hapus"
        cmdClose.SetFocus
        Exit Sub
    End If
    'wait = MsgBox("Apakah anda ingin melihat prosesnya?", vbYesNo, "Attention")
    'If wait = vbNo Then
    '    Call waiting
    'End If
    'If chkOldLine.Value = True Then
        'Dim ok2 As String
    '    frmNewF4.Hide
        'ok2 = MsgBox("Hapus Garis program lain?", vbOKCancel, "Hapus Garis")
            'Exit Sub
    '    End If
    '    If ActiveDocument.Shapes.Count <> 0 Then
    '        ActiveDocument.Shapes.SelectAll
    '        ActiveDocument.ActiveWindow.Selection.Delete
    '        Selection.Collapse
    '        ActiveDocument.Paragraphs.Borders.Enable = False
    '        Selection.Find.ClearFormatting
    '        Selection.HomeKey unit:=wdStory, Extend:=wdMove
    '    End If
    '    chkOldLine.Value = False
    'End If
    If chkGrsDatar.Value = True Then
        frmNewF4.hide
        Call RemHoriLine
        chkGrsDatar.Value = False
    End If
    If chkGrsKiri.Value = True Then
        frmNewF4.hide
        Call RemLeftLine
        chkGrsKiri.Value = False
    End If
    If chkGrsttp.Value = True Then
        frmNewF4.hide
        Call RemLeftupLine
        chkGrsttp.Value = False
    End If
    If chkGrsManual.Value = True Then
        frmNewF4.hide
        Call RemManualLine
        chkGrsManual.Value = False
    End If
    If Me.chkNoHalNot.Value = True Then
        Call RemNoHalNot
        If SumNoPageNot = 0 Then
            Call RemNoPageNotaris
        End If
        frmNewF4.hide
        chkNoHalNot.Value = False
    End If
    
    If chkFooter.Value = True Then
        Call NewRemFooterPPAT
        If SumFooter <> 0 Then
            Call RemFooterPPAT
        End If
        frmNewF4.hide
        chkFooter.Value = False
    End If
    If chkHapusKop.Value = True Then
        If SumKopLine = 0 Then
            MsgBox "Tidak ada Kop PPAT yang akan dihapus", vbOKOnly, "Hapus Kop PPAT"
            Me.chkHapusKop.Value = False
            Exit Sub
        End If
        frmNewF4.hide
        Call RemKopPPAT
        chkHapusKop.Value = False
    End If
    Unload Me

End Sub

Private Sub UserForm_Activate()
  
    On Error GoTo errpesan
    Call suruak
    Selection.HomeKey unit:=wdStory
    chkGrsDatar.Value = False
    chkGrsKiri.Value = False
    chkGrsttp.Value = False
    chkGrsManual.Value = False
    chkFooter.Value = False     'Footer PPAT
    chkHapusKop.Value = False
    chkNoHalNot.Value = False
    'chkOldLine.Value = True
    'cmdClose.SetFocus = True
    
    If SumFooter <> 0 Then
        chkFooter.Value = True     'Footer PPAT
    End If
    If SumUpLine <> 0 Then
        chkGrsKiri.Value = True
    End If
    If SumTTPLine <> 0 Then
        chkGrsttp.Value = True
    End If
    If SumNoPageNot <> 0 Then
        chkNoHalNot.Value = True
    End If
    'If SumOldLine <> 0 Then
    '    chkOldLine.Value = True
    'End If
    cmdClose.SetFocus
    Exit Sub

errpesan:
    MsgBox "Error Format !", vbOKOnly, "Error"
    Unload Me
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub UserForm_Initialize()
    SumFooter = 0       'Footer PPAT
    SumUpLine = 0       'Garis Kiri
    SumTTPLine = 0
    SumNoPageNot = 0    'No Halaman Not
    SumKopLine = 0      'Kop PPAT
    'SumOldLine = 0
    If ActiveDocument.Shapes.Count <> 0 Then
        For i = 1 To ActiveDocument.Shapes().Count
            If Left(ActiveDocument.Shapes(i).Name, 10) = "FooterPPAT" Then
                SumFooter = SumFooter + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 6) = "Upline" Then
                SumUpLine = SumUpLine + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 10) = "SumTTPLine" Then
                SumUpLine = SumTTPLine + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 8) = "Nohalnot" Then
                SumNoPageNot = SumNoPageNot + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 7) = "KopLine" Then
                SumKopLine = SumKopLine + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 4) = "Line" Then
                SumOldLine = SumOldLine + 1
            End If
        Next
    End If
End Sub
