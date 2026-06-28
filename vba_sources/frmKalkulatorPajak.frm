VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmKalkulatorPajak 
   ClientHeight    =   4500
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmKalkulatorPajak"
Attribute VB_Base = "0{8F6D3A0A-23E4-4D2A-BCF9-8973B4D3C4FF}{8B5F9E0E-4F2A-4D78-BE01-E8A90CC9C2FF}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private tabControl As MSForms.TabStrip
Private lblNJOP As MSForms.Label
Private txtNJOP As MSForms.TextBox
Private lblNPOPTKP As MSForms.Label
Private txtNPOPTKP As MSForms.TextBox
Private btnHitung As MSForms.CommandButton
Private btnBatal As MSForms.CommandButton
Private frameHasil As MSForms.Frame
Private lblHasilPPH As MSForms.Label
Private txtHasilPPH As MSForms.TextBox
Private lblHasilBPHTB As MSForms.Label
Private txtHasilBPHTB As MSForms.TextBox
Private lblHasilTotal As MSForms.Label
Private txtHasilTotal As MSForms.TextBox

Public SelectedTab As Integer

Public Sub ShowTab(tabIndex As Integer)
    SelectedTab = tabIndex
End Sub

Private Sub UserForm_Initialize()
    Me.Caption = "Kalkulator Pajak Notaris & PPAT"
    
    ' Create TabStrip
    Set tabControl = Me.Controls.Add("Forms.TabStrip.1", "tabControl", True)
    With tabControl
        .Top = 10
        .Left = 10
        .Width = 280
        .Height = 30
        .Tabs.Clear
        .Tabs.Add "JualBeli", "Jual Beli"
        .Tabs.Add "Hibah", "Hibah"
        .Tabs.Add "Waris", "Waris"
        .Value = SelectedTab
    End With
    
    ' Create NJOP Input
    Set lblNJOP = Me.Controls.Add("Forms.Label.1", "lblNJOP", True)
    With lblNJOP
        .Caption = "Nilai Transaksi / NJOP (Rp):"
        .Top = 50
        .Left = 15
        .Width = 180
    End With
    
    Set txtNJOP = Me.Controls.Add("Forms.TextBox.1", "txtNJOP", True)
    With txtNJOP
        .Top = 70
        .Left = 15
        .Width = 260
        .Text = ""
    End With
    
    ' Create NPOPTKP Input
    Set lblNPOPTKP = Me.Controls.Add("Forms.Label.1", "lblNPOPTKP", True)
    With lblNPOPTKP
        .Caption = "NPOPTKP (Rp):"
        .Top = 100
        .Left = 15
        .Width = 180
    End With
    
    Set txtNPOPTKP = Me.Controls.Add("Forms.TextBox.1", "txtNPOPTKP", True)
    With txtNPOPTKP
        .Top = 120
        .Left = 15
        .Width = 260
        .Text = "60000000" ' Default 60 million
    End With
    
    ' Create Hitung Button
    Set btnHitung = Me.Controls.Add("Forms.CommandButton.1", "btnHitung", True)
    With btnHitung
        .Caption = "Hitung Pajak"
        .Top = 160
        .Left = 15
        .Width = 120
        .Height = 25
        .Default = True
    End With
    
    ' Create Batal Button
    Set btnBatal = Me.Controls.Add("Forms.CommandButton.1", "btnBatal", True)
    With btnBatal
        .Caption = "Tutup"
        .Top = 160
        .Left = 155
        .Width = 120
        .Height = 25
    End With
    
    ' Create Hasil Frame
    Set frameHasil = Me.Controls.Add("Forms.Frame.1", "frameHasil", True)
    With frameHasil
        .Caption = "Hasil Perhitungan Pajak"
        .Top = 200
        .Left = 10
        .Width = 280
        .Height = 150
    End With
    
    ' Create Hasil PPH
    Set lblHasilPPH = frameHasil.Controls.Add("Forms.Label.1", "lblHasilPPH", True)
    With lblHasilPPH
        .Caption = "PPH (Penjual) 2.5%:"
        .Top = 20
        .Left = 10
        .Width = 120
    End With
    
    Set txtHasilPPH = frameHasil.Controls.Add("Forms.TextBox.1", "txtHasilPPH", True)
    With txtHasilPPH
        .Top = 18
        .Left = 130
        .Width = 130
        .Locked = True
        .BackColor = &H8000000F
    End With
    
    ' Create Hasil BPHTB
    Set lblHasilBPHTB = frameHasil.Controls.Add("Forms.Label.1", "lblHasilBPHTB", True)
    With lblHasilBPHTB
        .Caption = "BPHTB (Pembeli) 5%:"
        .Top = 50
        .Left = 10
        .Width = 120
    End With
    
    Set txtHasilBPHTB = frameHasil.Controls.Add("Forms.TextBox.1", "txtHasilBPHTB", True)
    With txtHasilBPHTB
        .Top = 48
        .Left = 130
        .Width = 130
        .Locked = True
        .BackColor = &H8000000F
    End With
    
    ' Create Hasil Total
    Set lblHasilTotal = frameHasil.Controls.Add("Forms.Label.1", "lblHasilTotal", True)
    With lblHasilTotal
        .Caption = "Total Pajak:"
        .Top = 90
        .Left = 10
        .Width = 120
        .Font.Bold = True
    End With
    
    Set txtHasilTotal = frameHasil.Controls.Add("Forms.TextBox.1", "txtHasilTotal", True)
    With txtHasilTotal
        .Top = 88
        .Left = 130
        .Width = 130
        .Locked = True
        .BackColor = &H8000000F
        .Font.Bold = True
    End With
    
    UpdateNPOPTKP
End Sub

Private Sub tabControl_Change()
    UpdateNPOPTKP
    ClearHasil
End Sub

Private Sub UpdateNPOPTKP()
    Select Case tabControl.Value
        Case 0 ' Jual Beli
            lblHasilPPH.Caption = "PPH (Penjual) 2.5%:"
            lblHasilBPHTB.Caption = "BPHTB (Pembeli) 5%:"
            txtNPOPTKP.Text = "60000000"
            lblNPOPTKP.Caption = "NPOPTKP (Rp):"
        Case 1 ' Hibah
            lblHasilPPH.Caption = "PPH Hibah (0%):"
            lblHasilBPHTB.Caption = "BPHTB Hibah 5%:"
            txtNPOPTKP.Text = "60000000"
            lblNPOPTKP.Caption = "NPOPTKP Hibah (Rp):"
        Case 2 ' Waris
            lblHasilPPH.Caption = "PPH Waris (0%):"
            lblHasilBPHTB.Caption = "BPHTB Waris 5%:"
            txtNPOPTKP.Text = "300000000" ' Default 300 million
            lblNPOPTKP.Caption = "NPOPTKP Waris (Rp):"
    End Select
End Sub

Private Sub ClearHasil()
    txtHasilPPH.Text = ""
    txtHasilBPHTB.Text = ""
    txtHasilTotal.Text = ""
End Sub

Private Sub btnHitung_Click()
    Dim njop As Double
    Dim npoptkp As Double
    Dim pph As Double
    Dim bphtb As Double
    Dim total As Double
    
    On Error Resume Next
    njop = CDbl(txtNJOP.Text)
    npoptkp = CDbl(txtNPOPTKP.Text)
    On Error GoTo 0
    
    If njop <= 0 Then
        MsgBox "Silakan masukkan Nilai Transaksi / NJOP yang valid!", vbExclamation, "Perhatian"
        Exit Sub
    End If
    
    Select Case tabControl.Value
        Case 0 ' Jual Beli
            pph = njop * 0.025
            If njop > npoptkp Then
                bphtb = (njop - npoptkp) * 0.05
            Else
                bphtb = 0
            End If
            
        Case 1 ' Hibah
            pph = 0 ' Direct lineage hibah is 0%
            If njop > npoptkp Then
                bphtb = (njop - npoptkp) * 0.05
            Else
                bphtb = 0
            End If
            
        Case 2 ' Waris
            pph = 0
            If njop > npoptkp Then
                bphtb = (njop - npoptkp) * 0.05
            Else
                bphtb = 0
            End If
    End Select
    
    total = pph + bphtb
    
    txtHasilPPH.Text = Format(pph, "Standard")
    txtHasilBPHTB.Text = Format(bphtb, "Standard")
    txtHasilTotal.Text = Format(total, "Standard")
End Sub

Private Sub btnBatal_Click()
    Unload Me
End Sub
