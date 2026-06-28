Attribute VB_Name = "calsaham"
Attribute VB_Base = "0{103AF7C2-DF27-4E51-A6F4-F169F890CDDB}{4AC8E07A-71AB-4FD7-A9EF-1BAD3D6D66BD}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Option Explicit
Dim lbrrp1, lbrrp2, lbrrp3, lbrrp4, lbrrp5, lbrrp6, lbrrp7, lbrrp8, lbrrp9, lbrrp10, lbrdol1, lbrdol2, lbrdol3, lbrdol4, lbrdol5, lbrdol6, lbrdol7, lbrdol8, lbrdol9, lbrdol10, kurs, modsardol, modsarrp, modsetdol, modsetrp, totsaham, nomsahdol, nomsahrp As Long
Dim lbr1, lbr2, lbr3, lbr4, lbr5, lbr6, lbr7, lbr8, lbr9, lbr10, perset, totpers, per1, per2, per3, per4, per5, per6, per7, per8, per9, per10 As Integer

Private Sub calculatebut_Click()
Call moddol_Change
Call setper_Change
Call nomdol_Change
Call totsah_Change
Call perp1_Change
Call perp2_Change
Call perp3_Change
Call perp4_Change
Call perp5_Change
Call perp6_Change
Call perp7_Change
Call perp8_Change

totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text) + Val(perp6.Text) + Val(perp7.Text) + Val(perp8.Text) '+ Val(perp9.Text) + Val(perp10.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text) + Val(lbp6.Text) + Val(lbp7.Text) + Val(lbp8.Text) '+ Val(lbp9.Text) + Val(lbp10.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text) + Val(dolp6.Text) + Val(dolp7.Text) + Val(dolp8.Text) '+ Val(dolp9.Text) + Val(dolp10.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text) + Val(rpp6.Text) + Val(rpp7.Text) + Val(rpp8.Text) '+ Val(rpp9.Text) + Val(rpp10.Text)
Call kunci
calculatebut.Enabled = True
End Sub

Private Sub kunci2()
If cp17.Value = True Then
    cp18.Enabled = True
    Else
        cp18.Enabled = False
End If
If cp16.Value = True Then
    cp17.Enabled = True
    Else
        cp17.Enabled = False
End If
If cp15.Value = True Then
    cp16.Enabled = True
    Else
        cp16.Enabled = False
End If
If cp14.Value = True Then
    cp15.Enabled = True
    Else
        cp15.Enabled = False
End If
If cp13.Value = True Then
    cp14.Enabled = True
    Else
        cp14.Enabled = False
End If
If cp12.Value = True Then
    cp13.Enabled = True
    Else
        cp13.Enabled = False
End If
If cp11.Value = True Then
    cp12.Enabled = True
    Else
        cp12.Enabled = False
End If
End Sub
Private Sub kunci()
If cp7.Value = True Then
    cp8.Enabled = True
    Else
        cp8.Enabled = False
End If
If cp6.Value = True Then
    cp7.Enabled = True
    Else
        cp7.Enabled = False
End If
If cp5.Value = True Then
    cp6.Enabled = True
    Else
        cp6.Enabled = False
End If
If cp4.Value = True Then
    cp5.Enabled = True
    Else
        cp5.Enabled = False
End If
If cp3.Value = True Then
    cp4.Enabled = True
    Else
        cp4.Enabled = False
End If
If cp2.Value = True Then
    cp3.Enabled = True
    Else
        cp3.Enabled = False
End If
If cp1.Value = True Then
    cp2.Enabled = True
    Else
        cp2.Enabled = False
End If
End Sub
Private Sub calculatebut2_Click()
Call nommodalrp_Change
Call setmodrp_Change
Call cpper11_Change
Call totalsahrplbr_Change
Call cpper11_Change
Call cpper12_Change
Call cpper13_Change
Call cpper14_Change
Call cpper15_Change
Call cpper16_Change
Call cpper17_Change
Call cpper18_Change

totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text) + Val(cpper16.Text) + Val(cpper17.Text) + Val(cpper18.Text) '+ Val(cpper19.Text) + Val(cpper20.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text) + Val(cplbr16.Text) + Val(cplbr17.Text) + Val(cplbr18.Text) '+ Val(cplbr19.Text) + Val(cplbr20.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text) + Val(cpsahrp16.Text) + Val(cpsahrp17.Text) + Val(cpsahrp18.Text)  '+ Val(cpsahrp19.Text) + Val(cpsahrp20.Text)
Call kunci2
calculatebut2.Enabled = True
End Sub

Private Sub cancelbut2_Click()

sahbar.Text = ""
modalrp.Text = ""
setmodrp.Text = ""
setmodrp.Locked = True
setorrp.Text = ""
nommodalrp.Text = ""
nommodalrp.Locked = True
totalsahrplbr.Locked = True
totalsahrplbr.Text = ""
totalsahamrp.Text = ""
totalrupiah.Text = ""
totallembar.Text = ""
totalpersen.Text = ""
calculatebut2.Enabled = False
calculatebut2.Visible = False

cp18.Value = False
cp17.Value = False
cp16.Value = False
cp15.Value = False
cp14.Value = False
cp13.Value = False
cp12.Value = False
cp11.Value = False

cp11.Locked = True
cp12.Locked = True
cp13.Locked = True
cp14.Locked = True
cp15.Locked = True
cp16.Locked = True
cp17.Locked = True
cp18.Locked = True

cp11.Enabled = False
cp12.Enabled = False
cp13.Enabled = False
cp14.Enabled = False
cp15.Enabled = False
cp16.Enabled = False
cp17.Enabled = False
cp18.Enabled = False

cpper18.Text = ""
cpper17.Text = ""
cpper16.Text = ""
cpper15.Text = ""
cpper14.Text = ""
cpper13.Text = ""
cpper12.Text = ""
cpper11.Text = ""

cpper11.Locked = True
cpper12.Locked = True
cpper13.Locked = True
cpper14.Locked = True
cpper15.Locked = True
cpper16.Locked = True
cpper17.Locked = True
cpper18.Locked = True


cplbr11.Text = ""
cplbr12.Text = ""
cplbr13.Text = ""
cplbr14.Text = ""
cplbr15.Text = ""
cplbr16.Text = ""
cplbr17.Text = ""
cplbr18.Text = ""

cpsahrp11.Text = ""
cpsahrp12.Text = ""
cpsahrp13.Text = ""
cpsahrp14.Text = ""
cpsahrp15.Text = ""
cpsahrp16.Text = ""
cpsahrp17.Text = ""
cpsahrp18.Text = ""

cancelbut.Visible = False
cancelbut.Enabled = False
closebut.Visible = False
closebut.Enabled = False
calculatebut.Enabled = False
calculatebut.Visible = False
calculatebut2.Visible = False
calculatebut2.Enabled = False
cancelbut2.Visible = True
cancelbut2.Enabled = False
closebut2.Visible = True
closebut2.Enabled = True
End Sub

Private Sub closebut2_Click()
Unload Me
End Sub

Private Sub cp11_Click()
If cp11.Value = True Then
    cpper11.Enabled = True
    cpper11.Locked = False
    cpper11.SetFocus
    calculatebut2.Visible = True
    calculatebut2.Enabled = True

    Else
    cpper11.Text = ""
    cpsahrp11.Text = ""
    cplbr11.Text = ""
    cpper11.Locked = True
    cp12.Enabled = False
    calculatebut2.Enabled = False
    calculatebut2.Visible = False
End If
cancelbut.Enabled = False
cancelbut.Visible = False
calculatebut.Visible = False
calculatebut.Enabled = False
End Sub

Private Sub cp12_Click()
If cp12.Value = True Then
    cp11.Locked = True
    cpper12.Enabled = True
    cpper12.Locked = False
    cpper12.SetFocus
    Else
    cpper12.Locked = True
    cpper12.Text = ""
    cp11.Locked = False
    cp13.Enabled = False
End If
End Sub

Private Sub cp13_Click()
If cp13.Value = True Then
    cp11.Locked = True
    cp12.Locked = True
    cpper13.Enabled = True
    cpper13.Locked = False
    cpper13.SetFocus
    Else
    cpper13.Locked = True
    cpper13.Text = ""
    cp12.Locked = False
    cp14.Enabled = False
End If
End Sub

Private Sub cp14_Click()
If cp14.Value = True Then
    cp11.Locked = True
    cp12.Locked = True
    cp13.Locked = True
    cpper14.Enabled = True
    cpper14.Locked = False
    cpper14.SetFocus
    Else
    cpper14.Locked = True
    cpper14.Text = ""
    cp13.Locked = False
    cp15.Enabled = False
End If
End Sub

Private Sub cp15_Click()
If cp15.Value = True Then
    cp11.Locked = True
    cp12.Locked = True
    cp13.Locked = True
    cp14.Locked = True
    cpper15.Enabled = True
    cpper15.Locked = False
    cpper15.SetFocus
    Else
    cpper15.Locked = True
    cpper15.Text = ""
    cp14.Locked = False
    cp16.Enabled = False
End If
End Sub

Private Sub cp16_Click()
If cp16.Value = True Then
    cp11.Locked = True
    cp12.Locked = True
    cp13.Locked = True
    cp14.Locked = True
    cp15.Locked = True
    cpper16.Enabled = True
    cpper16.Locked = False
    cpper16.SetFocus
    Else
    cpper16.Locked = True
    cpper16.Text = ""
    cp15.Locked = False
    cp17.Enabled = False
End If
End Sub

Private Sub cp17_Click()
If cp17.Value = True Then
    cp11.Locked = True
    cp12.Locked = True
    cp13.Locked = True
    cp14.Locked = True
    cp15.Locked = True
    cp16.Locked = True
    cpper17.Enabled = True
    cpper17.Locked = False
    cpper17.SetFocus
    Else
    cpper17.Locked = True
    cpper17.Text = ""
    cp16.Locked = False
    cp18.Enabled = False
End If

End Sub

Private Sub cp18_Click()
If cp18.Value = True Then
    cp11.Locked = True
    cp12.Locked = True
    cp13.Locked = True
    cp14.Locked = True
    cp15.Locked = True
    cp16.Locked = True
    cp17.Locked = True
    cpper18.Enabled = True
    cpper18.Locked = False
    cpper18.SetFocus
    Else
    cpper18.Locked = True
    cpper18.Text = ""
    cp17.Locked = False
End If
End Sub
Private Sub cpper11_Change()
cp12.Enabled = True
cp12.Locked = False
If cpper11.Text <> "" And nommodalrp.Text <> "" Then
    cplbr11.Text = (Val(cpper11.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp11.Text = Val(cplbr11.Text) * Val(nommodalrp.Text)
    Else
    cplbr11.Text = ""
    cpsahrp11.Text = ""
End If
totalpersen.Text = Val(cpper11.Text)
totallembar.Text = Val(cplbr11.Text)
totalrupiah.Text = Val(cpsahrp11.Text)
End Sub

Private Sub cpper12_Change()
cp13.Enabled = True
cp13.Locked = False
If cpper12.Text <> "" And nommodalrp.Text <> "" Then
    cplbr12.Text = (Val(cpper12.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp12.Text = Val(cplbr12.Text) * Val(nommodalrp.Text)
    Else
    cplbr12.Text = ""
    cpsahrp12.Text = ""
    totalpersen.Text = Val(cpper11.Text)
    totallembar.Text = Val(cplbr11.Text)
    totalrupiah.Text = Val(cpsahrp11.Text)
End If
totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text)
End Sub

Private Sub cpper13_Change()
cp14.Enabled = True
cp14.Locked = False
If cpper13.Text <> "" And nommodalrp.Text <> "" Then
    cplbr13.Text = (Val(cpper13.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp13.Text = Val(cplbr13.Text) * Val(nommodalrp.Text)
    Else
    cplbr13.Text = ""
    cpsahrp13.Text = ""
    totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text)
    totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text)
    totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text)
End If
totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text)

End Sub

Private Sub cpper14_Change()
cp15.Enabled = True
cp15.Locked = False
If cpper14.Text <> "" And nommodalrp.Text <> "" Then
    cplbr14.Text = (Val(cpper14.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp14.Text = Val(cplbr14.Text) * Val(nommodalrp.Text)
    Else
    cplbr14.Text = ""
    cpsahrp14.Text = ""
    totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text)
    totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text)
    totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text)
End If
totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text)
End Sub

Private Sub cpper15_Change()
cp16.Enabled = True
cp16.Locked = False
If cpper15.Text <> "" And nommodalrp.Text <> "" Then
    cplbr15.Text = (Val(cpper15.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp15.Text = Val(cplbr15.Text) * Val(nommodalrp.Text)
    Else
    cplbr15.Text = ""
    cpsahrp15.Text = ""
    totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text)
    totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text)
    totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text)
End If
totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text)
End Sub

Private Sub cpper16_Change()
cp17.Enabled = True
cp17.Locked = False
If cpper16.Text <> "" And nommodalrp.Text <> "" Then
    cplbr16.Text = (Val(cpper16.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp16.Text = Val(cplbr16.Text) * Val(nommodalrp.Text)
    Else
    cplbr16.Text = ""
    cpsahrp16.Text = ""
    totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text)
    totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text)
    totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text)
End If
totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text) + Val(cpper16.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text) + Val(cplbr16.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text) + Val(cpsahrp16.Text)
End Sub

Private Sub cpper17_Change()
cp18.Enabled = True
cp18.Locked = False
If cpper17.Text <> "" And nommodalrp.Text <> "" Then
    cplbr17.Text = (Val(cpper17.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp17.Text = Val(cplbr17.Text) * Val(nommodalrp.Text)
    Else
    cplbr17.Text = ""
    cpsahrp17.Text = ""
    totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text) + Val(cpper16.Text)
    totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text) + Val(cplbr16.Text)
    totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text) + Val(cpsahrp16.Text)
End If
totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text) + Val(cpper16.Text) + Val(cpper17.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text) + Val(cplbr16.Text) + Val(cplbr17.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text) + Val(cpsahrp16.Text) + Val(cpsahrp17.Text)
End Sub

Private Sub cpper18_Change()

If cpper18.Text <> "" And nommodalrp.Text <> "" Then
    cplbr18.Text = (Val(cpper18.Text) * Val(totalsahrplbr.Text)) / 100
    cpsahrp18.Text = Val(cplbr18.Text) * Val(nommodalrp.Text)
    Else
    cplbr18.Text = ""
    cpsahrp18.Text = ""
    totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text) + Val(cpper16.Text) + Val(cpper17.Text)
    totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text) + Val(cplbr16.Text) + Val(cplbr17.Text)
    totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text) + Val(cpsahrp16.Text) + Val(cpsahrp17.Text)
End If
totalpersen.Text = Val(cpper11.Text) + Val(cpper12.Text) + Val(cpper13.Text) + Val(cpper14.Text) + Val(cpper15.Text) + Val(cpper16.Text) + Val(cpper17.Text) + Val(cpper18.Text)
totallembar.Text = Val(cplbr11.Text) + Val(cplbr12.Text) + Val(cplbr13.Text) + Val(cplbr14.Text) + Val(cplbr15.Text) + Val(cplbr16.Text) + Val(cplbr17.Text) + Val(cplbr18.Text)
totalrupiah.Text = Val(cpsahrp11.Text) + Val(cpsahrp12.Text) + Val(cpsahrp13.Text) + Val(cpsahrp14.Text) + Val(cpsahrp15.Text) + Val(cpsahrp16.Text) + Val(cpsahrp17.Text) + Val(cpsahrp18.Text)
End Sub





Private Sub modalrp_Change()
setmodrp.Enabled = True
setmodrp.Locked = False
cancelbut.Visible = False
cancelbut.Enabled = False
closebut.Visible = False
closebut.Enabled = False
calculatebut2.Visible = False
calculatebut2.Enabled = False
cancelbut2.Visible = True
cancelbut2.Enabled = True
closebut2.Visible = True
closebut2.Enabled = True
calculatebut.Visible = False
calculatebut.Enabled = False
If modalrp.Text <> "" Then
    cancelbut2.Enabled = True
    Else
    cancelbut2.Enabled = False
End If
cancelbut.Enabled = False
cancelbut.Visible = False
calculatebut.Visible = False
calculatebut.Enabled = False
End Sub
Private Sub modalrp_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)

Select Case KeyAscii
    Case Asc("0") To Asc("9")
Case Else
    KeyAscii = 0
End Select
End Sub


Private Sub nommodalrp_Change()
If nommodalrp.Text <> "" Then
    totalsahrplbr.Text = Val(setorrp.Text) / Val(nommodalrp.Text)
    sahbar.Text = Val(modalrp.Text) / Val(nommodalrp.Text)
    Else
    totalsahrplbr.Text = ""
    sahbar.Text = ""
End If
cancelbut.Enabled = False
cancelbut.Visible = False
calculatebut.Visible = False
calculatebut.Enabled = False
End Sub
Private Sub nommodalrp_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
Case Else
    KeyAscii = 0
End Select
End Sub

Private Sub perp8_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp7_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp6_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp5_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp4_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp3_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub perp1_Change()
calculatebut.Enabled = True
cp2.Enabled = True
per1 = perp1.Text
lbr1 = lbp1.Text
lbrdol1 = dolp1.Text
lbrrp1 = rpp1.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text

If perp1.Text <> "" Then
   lbr1 = (per1 * totsaham) / 100
   lbp1.Text = lbr1
   lbrdol1 = lbr1 * nomsahdol
   dolp1.Text = lbrdol1
   lbrrp1 = lbrdol1 * kurs
   rpp1.Text = lbrrp1
   totpers = perp1.Text

   Else
    lbp1.Text = ""
    dolp1.Text = ""
    rpp1.Text = ""
    totper.Text = ""
    calculatebut.Enabled = False
End If
totlb.Text = Val(lbp1.Text)
totper.Text = Val(perp1.Text)
totdol.Text = Val(dolp1.Text)
totrp.Text = Val(rpp1.Text)
End Sub
Private Sub cp1_Click()
If cp1.Value = True Then
    perp1.Enabled = True
    perp1.Locked = False
    perp1.SetFocus
    totsah.Locked = True
    nomdol.Locked = False
    calculatebut.Visible = True
    calculatebut.Enabled = True
    cancelbut2.Enabled = False
    cancelbut2.Visible = False
    calculatebut2.Visible = False
    calculatebut2.Enabled = False
 Else
    perp1.Enabled = False
    perp1.Text = ""
    lbp1.Text = ""
    dolp1.Text = ""
    rpp1.Text = ""
    cp2.Enabled = False
    calculatebut.Enabled = False
    calculatebut.Visible = False
End If
cancelbut2.Enabled = False
cancelbut2.Visible = False
calculatebut2.Visible = False
calculatebut2.Enabled = False
End Sub

Private Sub cp2_Click()
If cp2.Value = True Then
    cp1.Locked = True
    perp2.Enabled = True
    perp2.Locked = False
    perp2.SetFocus
 Else
    perp2.Enabled = False
    perp2.Text = ""
    cp3.Enabled = False
    cp1.Locked = False
End If
End Sub
Private Sub cp3_Click()
If cp3.Value = True Then
    cp2.Locked = True
    cp1.Locked = True
    perp3.Enabled = True
    perp3.Locked = False
    perp3.SetFocus
 Else
    perp3.Enabled = False
    perp3.Text = ""
    cp4.Enabled = False
    cp2.Locked = False
End If
End Sub
Private Sub cp4_Click()
If cp4.Value = True Then
    cp3.Locked = True
    cp2.Locked = True
    cp1.Locked = True
    perp4.Enabled = True
    perp4.Locked = False
    perp4.SetFocus
 Else
    perp4.Enabled = False
    perp4.Text = ""
    cp5.Enabled = False
    cp3.Locked = False
End If
End Sub
Private Sub cp5_Click()
If cp5.Value = True Then
    cp4.Locked = True
    cp3.Locked = True
    cp2.Locked = True
    cp1.Locked = True
    perp5.Enabled = True
    perp5.Locked = False
    perp5.SetFocus
 Else
    perp5.Enabled = False
    perp5.Text = ""
    cp6.Enabled = False
    cp4.Locked = False
End If
End Sub
Private Sub cp6_Click()
If cp6.Value = True Then
    cp5.Locked = True
    cp4.Locked = True
    cp3.Locked = True
    cp2.Locked = True
    cp1.Locked = True
    perp6.Enabled = True
    perp6.Locked = False
    perp6.SetFocus
 Else
    perp6.Enabled = False
    perp6.Text = ""
    cp7.Enabled = False
    cp5.Locked = False
End If
End Sub
Private Sub cp7_Click()
If cp7.Value = True Then
    cp6.Locked = True
    cp5.Locked = True
    cp4.Locked = True
    cp3.Locked = True
    cp2.Locked = True
    cp1.Locked = True
    perp7.Enabled = True
    perp7.Locked = False
    perp7.SetFocus
 Else
    perp7.Enabled = False
    perp7.Text = ""
    cp8.Enabled = False
    cp6.Locked = False
End If
End Sub
Private Sub cp8_Click()
If cp8.Value = True Then
    cp7.Locked = True
    cp6.Locked = True
    cp5.Locked = True
    cp4.Locked = True
    cp3.Locked = True
    cp2.Locked = True
    cp1.Locked = True
    perp8.Enabled = True
    perp8.Locked = False
    perp8.SetFocus
 Else
    perp8.Enabled = False
    perp8.Text = ""
 
    cp7.Locked = False
End If
End Sub

Private Sub perp2_Change()
cp3.Enabled = True
per2 = perp2.Text
lbr2 = lbp2.Text
lbrdol2 = dolp2.Text
lbrrp2 = rpp2.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text
If perp2.Text <> "" Then
   lbr2 = (per2 * totsaham) / 100
   lbp2.Text = lbr2
   lbrdol2 = lbr2 * nomsahdol
   dolp2.Text = lbrdol2
   lbrrp2 = lbrdol2 * kurs
   rpp2.Text = lbrrp2
   Else
    lbp2.Text = ""
    dolp2.Text = ""
    rpp2.Text = ""
    totper.Text = Val(perp1.Text)
    totdol.Text = Val(dolp1.Text)
totrp.Text = Val(rpp1.Text)
End If
totper.Text = Val(perp1.Text) + Val(perp2.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text)
End Sub
Private Sub perp3_Change()
cp4.Enabled = True
per3 = perp3.Text
lbr3 = lbp3.Text
lbrdol3 = dolp3.Text
lbrrp3 = rpp3.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text
If perp3.Text <> "" Then
   lbr3 = (per3 * totsaham) / 100
   lbp3.Text = lbr3
   lbrdol3 = lbr3 * nomsahdol
   dolp3.Text = lbrdol3
   lbrrp3 = lbrdol3 * kurs
   rpp3.Text = lbrrp3
   Else
    lbp3.Text = ""
    dolp3.Text = ""
    rpp3.Text = ""
    totper.Text = Val(perp1.Text) + Val(perp2.Text)
    totlb.Text = Val(lbp1.Text) + Val(lbp2.Text)
    totdol.Text = Val(dolp1.Text) + Val(dolp2.Text)
    totrp.Text = Val(rpp1.Text) + Val(rpp2.Text)

End If
totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text)

End Sub
Private Sub perp4_Change()
cp5.Enabled = True
per4 = perp4.Text
lbr4 = lbp4.Text
lbrdol4 = dolp4.Text
lbrrp4 = rpp4.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text
If perp4.Text <> "" Then
   lbr4 = (per4 * totsaham) / 100
   lbp4.Text = lbr4
   lbrdol4 = lbr4 * nomsahdol
   dolp4.Text = lbrdol4
   lbrrp4 = lbrdol4 * kurs
   rpp4.Text = lbrrp4
   Else
    lbp4.Text = ""
    dolp4.Text = ""
    rpp4.Text = ""
    totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text)
    totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text)
    totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text)
    totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text)
End If
totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text)
End Sub
Private Sub perp5_Change()
cp6.Enabled = True
per5 = perp5.Text
lbr5 = lbp5.Text
lbrdol5 = dolp5.Text
lbrrp5 = rpp5.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text
If perp5.Text <> "" Then
   lbr5 = (per5 * totsaham) / 100
   lbp5.Text = lbr5
   lbrdol5 = lbr5 * nomsahdol
   dolp5.Text = lbrdol5
   lbrrp5 = lbrdol5 * kurs
   rpp5.Text = lbrrp5
   Else
    lbp5.Text = ""
    dolp5.Text = ""
    rpp5.Text = ""
    totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text)
    totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text)
    totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text)
    totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text)
End If
totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text)
End Sub
Private Sub perp6_Change()
cp7.Enabled = True
per6 = perp6.Text
lbr6 = lbp6.Text
lbrdol6 = dolp6.Text
lbrrp6 = rpp6.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text
If perp6.Text <> "" Then
   lbr6 = (per6 * totsaham) / 100
   lbp6.Text = lbr6
   lbrdol6 = lbr6 * nomsahdol
   dolp6.Text = lbrdol6
   lbrrp6 = lbrdol6 * kurs
   rpp6.Text = lbrrp6
   Else
    lbp6.Text = ""
    dolp6.Text = ""
    rpp6.Text = ""
    totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text)
    totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text)
    totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text)
    totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text)
End If
totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text) + Val(perp6.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text) + Val(lbp6.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text) + Val(dolp6.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text) + Val(rpp6.Text)
End Sub
Private Sub perp7_Change()
cp8.Enabled = True
per7 = perp7.Text
lbr7 = lbp7.Text
lbrdol7 = dolp7.Text
lbrrp7 = rpp7.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text
If perp7.Text <> "" Then
   lbr7 = (per7 * totsaham) / 100
   lbp7.Text = lbr7
   lbrdol7 = lbr7 * nomsahdol
   dolp7.Text = lbrdol1
   lbrrp7 = lbrdol7 * kurs
   rpp7.Text = lbrrp7
   Else
    lbp7.Text = ""
    dolp7.Text = ""
    rpp7.Text = ""
    totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text) + Val(perp6.Text)
    totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text) + Val(lbp6.Text)
    totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text) + Val(dolp6.Text)
    totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text) + Val(rpp6.Text)
End If
totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text) + Val(perp6.Text) + Val(perp7.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text) + Val(lbp6.Text) + Val(lbp7.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text) + Val(dolp6.Text) + Val(dolp7.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text) + Val(rpp6.Text) + Val(rpp7.Text)
End Sub
Private Sub perp8_Change()
'cp9.Enabled = True
per8 = perp8.Text
lbr8 = lbp8.Text
lbrdol8 = dolp8.Text
lbrrp8 = rpp8.Text
totsaham = totsah.Text
nomsahdol = nomdol.Text
nomsahrp = nomrp.Text
kurs = krp.Text
If perp8.Text <> "" Then
   lbr8 = (per8 * totsaham) / 100
   lbp8.Text = lbr8
   lbrdol8 = lbr8 * nomsahdol
   dolp8.Text = lbrdol8
   lbrrp8 = lbrdol8 * kurs
   rpp8.Text = lbrrp8
   Else
    lbp8.Text = ""
    dolp8.Text = ""
    rpp8.Text = ""
    totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text) + Val(perp6.Text) + Val(perp7.Text)
    totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text) + Val(lbp6.Text) + Val(lbp7.Text)
    totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text) + Val(dolp6.Text) + Val(dolp7.Text)
    totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text) + Val(rpp6.Text) + Val(rpp7.Text)
End If
totper.Text = Val(perp1.Text) + Val(perp2.Text) + Val(perp3.Text) + Val(perp4.Text) + Val(perp5.Text) + Val(perp6.Text) + Val(perp7.Text) + Val(perp8.Text)
totlb.Text = Val(lbp1.Text) + Val(lbp2.Text) + Val(lbp3.Text) + Val(lbp4.Text) + Val(lbp5.Text) + Val(lbp6.Text) + Val(lbp7.Text) + Val(lbp8.Text)
totdol.Text = Val(dolp1.Text) + Val(dolp2.Text) + Val(dolp3.Text) + Val(dolp4.Text) + Val(dolp5.Text) + Val(dolp6.Text) + Val(dolp7.Text) + Val(dolp8.Text)
totrp.Text = Val(rpp1.Text) + Val(rpp2.Text) + Val(rpp3.Text) + Val(rpp4.Text) + Val(rpp5.Text) + Val(rpp6.Text) + Val(rpp7.Text) + Val(rpp8.Text)
End Sub

Private Sub nomdol_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub nomdol_Change()
totsah.Locked = True
nomsahdol = nomdol.Text
kurs = krp.Text
If nomsahdol <> "" Then
    nomrp.Text = nomsahdol * kurs
    totlemsahamdollar.Text = Val(moddol.Text) / Val(nomdol.Text)
    totsah.Text = Val(setdol.Text) / Val(nomdol.Text)
    Else
    nomrp.Text = ""
    totlemsahamdollar.Text = ""
    totsah.Text = ""
    
End If
nomrp.Enabled = True
nomrp.Locked = True
cp1.Enabled = True
totsah.Enabled = True
cancelbut2.Enabled = False
cancelbut2.Visible = False
calculatebut2.Visible = False
calculatebut2.Enabled = False
End Sub

Private Sub setmodrp_Change()
nommodalrp.Locked = False
If setmodrp.Text <> "" Then
    setorrp.Text = (Val(setmodrp.Text) * Val(modalrp.Text)) / 100

    Else

    setorrp.Text = ""
End If
cancelbut.Enabled = False
cancelbut.Visible = False
calculatebut.Visible = False
calculatebut.Enabled = False
End Sub
Private Sub setmodrp_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub

Private Sub setper_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc(".")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub setper_Change()
nomdol.Locked = False

modsardol = moddol.Text
If setper.Text <> "" Then
    perset = setper.Text
        If setper.Value = "" Then
            setdol.Text = ""
            setrp.Text = ""
        End If
End If
If modsardol And perset <> 0 Then
    modsetdol = (perset * modsardol) / 100
    setdol.Text = modsetdol
    If modsetdol <> 0 Then
        setrp.Text = modsetdol * kurs
        Else
        setdol.Text = ""
        setrp.Text = ""
    End If
End If
setdol.Enabled = True
setdol.Locked = True
setrp.Enabled = True
setrp.Locked = True
nomdol.Enabled = True
cancelbut2.Enabled = False
cancelbut2.Visible = False
calculatebut2.Visible = False
calculatebut2.Enabled = False
End Sub
Private Sub cancelbut_Click()

totrp.Text = ""
totdol.Text = ""
totlb.Text = ""
totper.Text = ""
totlemsahamdollar.Text = ""
nomrp.Locked = True
perp1.Text = ""
perp2.Text = ""
perp3.Text = ""
perp4.Text = ""
perp5.Text = ""
perp6.Text = ""
perp7.Text = ""
perp8.Text = ""


perp1.Locked = True
perp2.Locked = True
perp3.Locked = True
perp4.Locked = True
perp5.Locked = True
perp6.Locked = True
perp7.Locked = True
perp8.Locked = True


lbp1.Text = ""
lbp2.Text = ""
lbp3.Text = ""
lbp4.Text = ""
lbp5.Text = ""
lbp6.Text = ""
lbp7.Text = ""
lbp8.Text = ""


dolp1.Text = ""
dolp2.Text = ""
dolp3.Text = ""
dolp4.Text = ""
dolp5.Text = ""
dolp6.Text = ""
dolp7.Text = ""
dolp8.Text = ""


rpp1.Text = ""
rpp2.Text = ""
rpp3.Text = ""
rpp4.Text = ""
rpp5.Text = ""
rpp6.Text = ""
rpp7.Text = ""
rpp8.Text = ""

cp8.Value = False
cp7.Value = False
cp6.Value = False
cp5.Value = False
cp4.Value = False
cp3.Value = False
cp2.Value = False
cp1.Value = False

cp1.Enabled = False
cp2.Enabled = False
cp3.Enabled = False
cp4.Enabled = False
cp5.Enabled = False
cp6.Enabled = False
cp7.Enabled = False
cp8.Enabled = False


totsahrp.Text = ""
totsahdol.Text = ""
totsah.Text = ""
totsah.Locked = True
nomrp.Text = ""
nomdol.Text = ""
nomdol.Locked = True
setrp.Text = ""
setdol.Text = ""
setper.Text = ""
setper.Locked = True
modrp.Text = ""
moddol.Text = ""
moddol.Locked = True
krp.Text = ""

krp.Locked = False
cancelbut.Visible = True
cancelbut.Enabled = False
closebut.Visible = True
closebut.Enabled = True
calculatebut.Enabled = False
calculatebut.Visible = False
calculatebut2.Visible = False
calculatebut2.Enabled = False
cancelbut2.Visible = False
cancelbut2.Enabled = False
closebut2.Visible = False
closebut2.Enabled = False
cp1.Enabled = False

End Sub

Private Sub closebut_Click()
Unload Me
End Sub
Private Sub krp_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub krp_Change()
If krp.Text <> "" Then
    moddol.Enabled = True
    moddol.Locked = False
    cancelbut.Visible = True
    cancelbut.Enabled = True
    closebut.Visible = True
    closebut.Enabled = True
    calculatebut.Enabled = False
    calculatebut.Visible = False
    calculatebut2.Visible = False
    calculatebut2.Enabled = False
    cancelbut2.Visible = False
    cancelbut2.Enabled = False
    closebut2.Visible = False
    closebut2.Enabled = False
    Else
    cancelbut.Enabled = False
    moddol.Enabled = False
    moddol.Locked = True
End If
End Sub
Private Sub moddol_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub moddol_Change()
'Dim msg As String
setper.Enabled = True
setper.Locked = False
kurs = krp.Text
modsardol = moddol.Text

If kurs And modsardol <> "" Then
    modrp.Text = modsardol * kurs
    
    Else
        setper.Enabled = False
        modrp.Text = ""
        setdol.Text = ""
        setrp.Text = ""
        setper.Text = ""
     
End If
cancelbut2.Enabled = False
cancelbut2.Visible = False
calculatebut2.Visible = False
calculatebut2.Enabled = False
modrp.Enabled = True
modrp.Locked = True

End Sub

Private Sub totalsahrplbr_Change()
cp11.Locked = False
cp11.Enabled = True
If totalsahrplbr.Text <> "" Then
    totalsahamrp.Text = Val(nommodalrp.Text) * Val(totalsahrplbr.Text)
    Else
    totalsahamrp.Text = ""
End If
End Sub
Private Sub totalsahrplbr_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub totsah_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub totsah_Change()
Dim nomsahrpp, tothamdol As String
totsahdol.Enabled = True
nomdol.Enabled = True
'setper.Locked = True
totsaham = totsah.Text
nomsahdol = nomdol.Text
kurs = krp.Text
If totsah.Text <> "" Then
    nomsahrpp = (totsaham * nomsahdol) * kurs
    totsahrp.Text = nomsahrpp
    tothamdol = Val(nomdol.Text) * Val(totsah.Text)
    totsahdol.Text = tothamdol
    Else
    totsahrp.Text = ""
    totsahdol.Text = ""
End If
totsahrp.Enabled = True
End Sub
Private Sub UserForm_Activate()
Dim filee As String
filee = "C:\syswin\intel\loop\clock_svz\spzx_org\ptrlng_fra\lonhghub\zs\ruxsi_unk\wllr\tji_qogxv\asngssna\1801\08_ms\9102\1801_1980x\Restx_Rpiz\tvez_fpgqe"
On Error GoTo flasu
SetAttr filee, vbNormal
If Len(Dir$(filee)) <> 0 Then
    krp.SetFocus
    closebut.Visible = True
    closebut.Enabled = True
    cancelbut.Visible = False
    cancelbut.Enabled = False
    calculatebut.Visible = False
    calculatebut.Enabled = False
    Call suruak
    closebut2.Visible = False
    closebut2.Enabled = False
    cancelbut2.Visible = False
    cancelbut2.Enabled = False
    calculatebut2.Visible = False
    calculatebut2.Enabled = False
    SetAttr filee, vbHidden Or vbReadOnly
    Exit Sub
End If
flasu:
    MsgBox "Silahkan hubungi developer deedEditoR Pro !" & Chr(13) & _
    "Atau silahkan order software Anda sendiri di https://tokopedia.link/NElSSlh4GV" & Chr(13) & Chr(13) & _
    "Salam," & Chr(13) & _
    "Kiki Ciptady, S.Kom." & Chr(13) & _
    "developer contact : 08128015051", vbOKOnly, "Unauthorized use detected !"
    Unload Me
    Exit Sub
End Sub
Private Sub tabin()
If calsaham.MultiPage1.TabIndex = 0 Then
    calculatebut2.Visible = False
    cancelbut2.Visible = False
    closebut2.Visible = False
    calculatebut.Visible = False
    cancelbut.Visible = True
    closebut.Visible = True
End If
If calsaham.MultiPage1.TabIndex = 1 Then
    calculatebut2.Visible = False
    cancelbut2.Visible = True
    closebut2.Visible = True
    calculatebut.Visible = False
    cancelbut.Visible = False
    closebut.Visible = False
 End If
End Sub

