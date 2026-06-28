Attribute VB_Name = "frmNewF11"

Attribute VB_Base = "0{4B5321C9-CCDD-4B2F-9A47-DEAE72350D0D}{4A383083-EA5F-401F-BBEF-B463371B8C79}"

Attribute VB_GlobalNameSpace = False

Attribute VB_Creatable = False

Attribute VB_PredeclaredId = True

Attribute VB_Exposed = False

Attribute VB_TemplateDerived = False

Attribute VB_Customizable = False





Option Explicit

Dim statInisial As Boolean

Dim xntrnm, xwil, xbts, xModel, xRataKiri, xRataTengah, xkasal As String

Dim JmlHal, jmlFooter, jmlUpline, jmlDwLine, jmlNoHalNot, FSize, lnmulai, jmlUplineInfo As Integer

Dim mBtkAkta, mBtkAkta2, mWilKerja, FName As String

Dim xMin1, xMin2, xMin3, xMin4, xMin5, xMin6 As String

Dim xSal1, xSal2, xSal3, xSal4, xSal5, xSal6 As String

Dim SimpanSementara As String

Private Sub cboBatas_Change()

    cmdSave.Enabled = True

End Sub

Private Sub cboJenisAkta_Change()

    Select Case cboJenisAkta

        Case "Pilih..."

            Call PilihNotarisLayout

        Case "Minuta Akta"

            Call MinutaNotarisLayout

        Case "Salinan Akta"

            Call SalinanNotarisLayout

    End Select

End Sub

Sub PilihNotarisLayout()

    Me.Height = 198

    Me.Width = 310

    frameNotaris.Visible = True

    frameNmNotaris.Visible = False

    cmdClose.Left = Me.frameNotaris.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + frameNotaris.Height - 15

     Label28.Left = Me.frameNotaris.Width - Label28.Width + 6

    Label28.top = Label28.Height + frameNotaris.Height + 30

    imgGaris2.Visible = False

    imgGaris1.Visible = False

    imgGaris3.Visible = False

    imgGaris4.Visible = False

    Label9.Enabled = False

    chkGrsKiri.Enabled = False

    chkGrsDatar.Enabled = False

    lblWarnaGaris.Enabled = False

    cmdSave.Visible = False

    cboWarnaGaris.Clear

    cboWarnaGaris.Enabled = False

    cboWarnaGaris.BackColor = &H8000000F

    cboModelGaris.Clear

    cboModelGaris.Enabled = False

    cboModelGaris.BackColor = &H8000000F

    lblPosHal.Enabled = False

    cboPosHal.Clear

    cboPosHal.Enabled = False

    cboPosHal.BackColor = &H8000000F

    cboMdlHal.Clear

    cboMdlHal.Enabled = False

    cboMdlHal.BackColor = &H8000000F

    chkTampilTTNot.Enabled = False

    chkGrsKiri.Value = False

    chkGrsDatar.Value = False

    chkTampilTTNot.Value = False

    Label15.Enabled = False

    cboModelTT.Enabled = False

    cboModelTT.BackColor = &H8000000F

    cmdApply.Visible = False

End Sub

Sub MinutaNotarisLayout()

    Me.Height = 198

    Me.Width = 310

    Label28.Left = Me.frameNotaris.Width - Label28.Width + 6

    Label28.top = Label28.Height + frameNotaris.Height + 30

    frameNotaris.Visible = True

    frameNmNotaris.Visible = False

    cmdClose.Left = Me.frameNotaris.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + frameNotaris.Height - 15

    cmdApply.Visible = True

    cmdApply.Left = Me.frameNotaris.Width - cmdClose.Width - cmdApply.Width + 5

    cmdApply.top = cmdApply.Height + frameNotaris.Height - 15

    cmdSave.Visible = True

    cmdSave.Enabled = False

    cmdSave.Left = Me.frameNotaris.Left

    cmdSave.top = cmdSave.Height + frameNotaris.Height - 15

    Label9.Enabled = True

    chkGrsKiri.Enabled = True

    chkGrsKiri.Value = xMin1

    chkGrsDatar.Enabled = True

    chkGrsDatar.Value = xMin2

    If xMin3 = "" Then

        lblWarnaGaris.Enabled = False

        cboWarnaGaris.Enabled = False

        cboWarnaGaris.Clear

        cboWarnaGaris.BackColor = &H8000000F

    Else

        lblWarnaGaris.Enabled = True

        cboWarnaGaris.Enabled = True

        cboWarnaGaris.BackColor = vbWhite

        On Error Resume Next

        cboWarnaGaris.Value = xMin3

    End If

    If xMin4 = "" Then

        Me.cboModelGaris.Enabled = False

        Me.cboModelGaris.BackColor = &H8000000F

    Else

        Me.cboModelGaris.Enabled = True

        Me.cboModelGaris.BackColor = vbWhite

        Me.cboModelGaris.Value = xMin4

    End If

    lblPosHal.Enabled = True

    cboPosHal.Enabled = True

    cboPosHal.Clear

    cboPosHal.AddItem "Tanpa Nomor"

    cboPosHal.AddItem "Bawah Tengah"

    cboPosHal.AddItem "Bawah Kanan"

    cboPosHal.AddItem "Atas Tengah"

    cboPosHal.AddItem "Atas Kanan"

    cboPosHal.Value = xMin5

    cboPosHal.BackColor = vbWhite

    If xMin6 = "" Then

        Me.cboMdlHal.Enabled = False

        Me.cboMdlHal.BackColor = &H8000000F

    Else

        cboMdlHal.Enabled = True

        cboMdlHal.BackColor = vbWhite

        cboMdlHal.Clear

        cboMdlHal.AddItem "Style 1"

        cboMdlHal.AddItem "Style 2"

        cboMdlHal.AddItem "Style 3"

        cboMdlHal.Value = xMin6

    End If

    chkTampilTTNot.Enabled = False

    chkTampilTTNot.Value = False

    cmdSave.Enabled = False

End Sub

Sub SalinanNotarisLayout()

    Me.Height = 400

    Me.Width = 310

    Label28.Left = Me.frameNotaris.Width - Label28.Width + 6

    Label28.top = Label28.Height + frameNotaris.Height + 232

    frameNotaris.Visible = True

    frameNmNotaris.Visible = True

    cmdClose.Left = Me.frameNotaris.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + frameNotaris.Height + frameNmNotaris.Height - 15

    cmdApply.Visible = True

    cmdApply.Left = Me.frameNotaris.Width - cmdClose.Width - cmdApply.Width + 5

    cmdApply.top = cmdApply.Height + frameNotaris.Height + frameNmNotaris.Height - 15

    cmdSave.Visible = True

    cmdSave.Left = Me.frameNotaris.Left

    cmdSave.top = cmdSave.Height + frameNotaris.Height + frameNmNotaris.Height - 15

    Label9.Enabled = True

    chkGrsKiri.Enabled = True

    chkGrsKiri.Value = xSal1

    chkGrsDatar.Enabled = True

    chkGrsDatar.Value = xSal2

    If xSal3 = "" Then

        lblWarnaGaris.Enabled = False

        cboWarnaGaris.Enabled = False

        cboWarnaGaris.Clear

        cboWarnaGaris.BackColor = &H8000000F

    Else

        lblWarnaGaris.Enabled = True

        cboWarnaGaris.Enabled = True

        cboWarnaGaris.BackColor = vbWhite

        On Error Resume Next

        cboWarnaGaris.Value = xSal3

    End If

    If xSal4 = "" Then

        Me.cboModelGaris.Enabled = False

        Me.cboModelGaris.BackColor = &H8000000F

    Else

        Me.cboModelGaris.Enabled = True

        Me.cboModelGaris.BackColor = vbWhite

        Me.cboModelGaris.Value = xSal4

    End If

    lblPosHal.Enabled = True

    cboPosHal.Enabled = True

    cboPosHal.Clear

    cboPosHal.AddItem "Tanpa Nomor"

    cboPosHal.AddItem "Bawah Tengah"

    cboPosHal.AddItem "Bawah Kanan"

    cboPosHal.AddItem "Atas Tengah"

    cboPosHal.AddItem "Atas Kanan"

    cboPosHal.Value = xSal5

    cboPosHal.BackColor = vbWhite

    If xSal6 = "" Then

        Me.cboMdlHal.Enabled = False

        Me.cboMdlHal.BackColor = &H8000000F

    Else

        cboMdlHal.Enabled = True

        cboMdlHal.BackColor = vbWhite

        cboMdlHal.Clear

        cboMdlHal.AddItem "Style 1"

        cboMdlHal.AddItem "Style 2"

        cboMdlHal.AddItem "Style 3"

        cboMdlHal.Value = xSal6

    End If

    CheckBox1.Enabled = True

    CheckBox1.Value = True

    CheckBox1.Locked = True

    chkTampilTTNot.Enabled = True

    chkTampilTTNot.Value = True

    chkTampilTTNot.Locked = True

    cmdSave.Enabled = False

End Sub

Private Sub cboMdlHal_Change()

    Select Case cboMdlHal.Value

        Case "Style 1"

            lblStyleHal.Visible = True

            lblStyleHal.Caption = "1"

        Case "Style 2"

            lblStyleHal.Visible = True

            lblStyleHal.Caption = "- 1 -"

        Case "Style 3"

            lblStyleHal.Visible = True

            lblStyleHal.Caption = "[ 1 ]"

        Case Else

            lblStyleHal.Visible = False

    End Select

    cmdSave.Enabled = True

End Sub

Private Sub cboModelGaris_Change()

    Select Case cboModelGaris.Value

        Case "Model 1"

            imgGaris1.Visible = True

            imgGaris2.Visible = False

            imgGaris3.Visible = False

            imgGaris4.Visible = False

        Case "Model 2"

            imgGaris1.Visible = False

            imgGaris2.Visible = True

            imgGaris3.Visible = False

            imgGaris4.Visible = False

        Case "Model 3"

            imgGaris1.Visible = False

            imgGaris2.Visible = False

            imgGaris3.Visible = True

            imgGaris4.Visible = False

        Case "Model 4"

            imgGaris1.Visible = False

            imgGaris2.Visible = False

            imgGaris3.Visible = False

            imgGaris4.Visible = True

        Case Else

            imgGaris1.Visible = False

            imgGaris2.Visible = False

            imgGaris3.Visible = False

            imgGaris4.Visible = False

    End Select

    cmdSave.Enabled = True

End Sub

Private Sub cboModelTT_Change()

    cmdSave.Enabled = True

End Sub

Private Sub cboModelTT_Click()

    Select Case cboModelTT.Value

        Case "Model 1"

            optKiri.Enabled = True

            optTengah.Enabled = True

            optKiri.Value = xRataKiri

            Me.optTengah.Value = xRataTengah

            txtTampilNotaris.Value = txtWilKerjaNot.Value & Chr(13) & Chr(13) & txtNameNot.Value

        Case "Model 2"

            optKiri.Enabled = False

            optTengah.Enabled = False

            optKiri.Value = False

            Me.optTengah.Value = False

            txtTampilNotaris.Value = txtWilKerjaNot.Value

            txtTampilNotaris.TextAlign = fmTextAlignLeft

    End Select

End Sub

Private Sub cboPosHal_Click()

    Select Case cboPosHal

        Case "Tanpa Nomor"

            cboMdlHal.Clear

            cboMdlHal.Enabled = False

            cboMdlHal.BackColor = &H8000000F

        Case Else

            cboMdlHal.Enabled = True

            cboMdlHal.BackColor = vbWhite

            cboMdlHal.Clear

            cboMdlHal.AddItem "Style 1"

            cboMdlHal.AddItem "Style 2"

            cboMdlHal.AddItem "Style 3"

            cboMdlHal.ListIndex = 0

    End Select

    cmdSave.Enabled = True

End Sub

Private Sub cboWarnaGaris_Change()

    cmdSave.Enabled = True

End Sub



Private Sub CheckBox1_Change()

cmdSave.Enabled = True

End Sub



Private Sub CheckBox1_Click()

If CheckBox1.Value = True Then

    TextBox1.Enabled = True

    TextBox1.BackColor = vbWhite

    TextBox1.Value = xkasal

    Label29.Enabled = True

    Else

        TextBox1.Enabled = False

        TextBox1.BackColor = &H8000000F

        Label29.Enabled = False

End If

End Sub



Private Sub chkGrsDatar_Click()

    cmdSave.Enabled = True

End Sub

Private Sub chkGrsKiri_Click()

    If chkGrsKiri.Value = False Then

        cboWarnaGaris.Enabled = False

        cboWarnaGaris.BackColor = &H8000000F

        cboModelGaris.Enabled = False

        cboModelGaris.BackColor = &H8000000F

    Else

        lblWarnaGaris.Enabled = True

        cboWarnaGaris.Enabled = True

        cboWarnaGaris.Clear

        cboWarnaGaris.AddItem "Hitam"

        cboWarnaGaris.AddItem "Merah"

        cboWarnaGaris.AddItem "Biru"

        cboWarnaGaris.AddItem "Hijau"

        If cboJenisAkta.Value = "Minuta Akta" Then

            If xMin3 = "" Then

                cboWarnaGaris.ListIndex = 0

            Else

                cboWarnaGaris.Value = xMin3

            End If

        Else

            If xSal3 = "" Then

                cboWarnaGaris.ListIndex = 0

            Else

                cboWarnaGaris.Value = xSal3

            End If

        End If

        cboWarnaGaris.BackColor = vbWhite

        cboModelGaris.Enabled = True

        cboModelGaris.Clear

        cboModelGaris.AddItem "Model 1"

        cboModelGaris.AddItem "Model 2"

        cboModelGaris.AddItem "Model 3"

        cboModelGaris.AddItem "Model 4"

        If cboJenisAkta.Value = "Minuta Akta" Then

            If xMin4 = "" Then

                cboModelGaris.ListIndex = 0

            Else

                cboModelGaris.Value = xMin4

            End If

        Else

            If xSal4 = "" Then

                cboModelGaris.ListIndex = 0

            Else

                cboModelGaris.Value = xSal4

            End If

        End If

        cboModelGaris.BackColor = vbWhite

        

    End If

    cmdSave.Enabled = True

End Sub



Private Sub chkTampilTTNot_Change()

cmdSave.Enabled = True

End Sub



Private Sub chkTampilTTNot_Click()

    If chkTampilTTNot.Value = True Then

        Label11.Enabled = True

        txtNameNot.Enabled = True

        txtNameNot.BackColor = vbWhite

        txtNameNot.Value = xntrnm

        txtNameNot.Locked = True

        Label12.Enabled = True

        txtWilKerjaNot.Enabled = True

        txtWilKerjaNot.BackColor = vbWhite

        txtWilKerjaNot.Value = xwil

        txtWilKerjaNot.Locked = True

        lblBatas.Enabled = True

        cboBatas.Enabled = True

        cboBatas.BackColor = vbWhite

        cboBatas.Clear

        cboBatas.AddItem "2 Cm"

        cboBatas.AddItem "3 Cm"

        cboBatas.AddItem "4 Cm"

        cboBatas.AddItem "5 Cm"

        cboBatas.AddItem "6 Cm"

        cboBatas.AddItem "7 Cm"

        cboBatas.Value = xbts + " Cm"

        Label15.Enabled = True

        optKiri.Enabled = True

        optKiri.Value = xRataKiri

        optTengah.Enabled = True

        optTengah.Value = xRataTengah

        cboModelTT.Enabled = True

        cboModelTT.BackColor = vbWhite

        cboModelTT.Clear

        cboModelTT.AddItem "Model 1"

        cboModelTT.AddItem "Model 2"

        cboModelTT.Value = xModel

        txtTampilNotaris.Enabled = True

        txtTampilNotaris.BackColor = vbWhite

        cmdSimpan.Enabled = False

        cmdEdit.Enabled = True

        Select Case cboModelTT.Value

            Case "Model 1"

                txtTampilNotaris.Value = txtWilKerjaNot.Value & Chr(13) & Chr(13) & txtNameNot.Value

                If optKiri.Value = True Then

                    txtTampilNotaris.TextAlign = fmTextAlignLeft

                ElseIf optTengah.Value = True Then

                    txtTampilNotaris.TextAlign = fmTextAlignCenter

                End If

            Case "Model 2"

                txtTampilNotaris.Value = txtWilKerjaNot.Value

        End Select

    Else

        Label11.Enabled = False

        txtNameNot.Enabled = False

        txtNameNot.BackColor = &H8000000F

        Label12.Enabled = False

        txtWilKerjaNot.Enabled = False

        txtWilKerjaNot.BackColor = &H8000000F

        lblBatas.Enabled = False

        cboBatas.Enabled = False

        cboBatas.BackColor = &H8000000F

        Label15.Enabled = False

        optKiri.Enabled = False

        optKiri.Value = False

        optTengah.Enabled = False

        optTengah.Value = False

        cboModelTT.Enabled = False

        cboModelTT.BackColor = &H8000000F

        txtTampilNotaris.Enabled = False

        txtTampilNotaris.BackColor = &H8000000F

        cmdSimpan.Enabled = False

        cmdEdit.Enabled = False

    End If

End Sub

Private Sub cmdApply_Click()

    Dim simpan, wait, msgTTPPAT As String

    Dim statTTPPAT As Boolean

    SimpanSementara = "Ya"

    statTTPPAT = False

    frmNewF11.hide

    FName = Selection.Font.Name

    FSize = Selection.Font.Size

    ActiveDocument.Range.ListFormat.ConvertNumbersToText

    Call CekBarisAkhir

    simpan = MsgBox("File akan digaris menggunakan File Sementara" & Chr(13) & _

            "Save As setelah proses selesai")

    If simpan = vbOK Then

        Call SimpanBAK

        Else

            GoTo batal

    End If

    If chkGrsDatar.Value = True Then

            If ActiveDocument.Bookmarks.Exists("TTPPAT") = True Then

                msgTTPPAT = MsgBox("Tanda Tangan para Saksi masih ada!" & Chr(13) & _

                               "Apakah ingin hapus dahulu?", vbYesNo, "PPAT Signatures")

                If msgTTPPAT = vbYes Then

                    ActiveDocument.Bookmarks("TTPPAT").Select

                    Selection.Delete

                    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify

                    Selection.ParagraphFormat.TabStops.ClearAll

                    Selection.HomeKey unit:=wdStory

                    Selection.MoveDown unit:=wdLine, Count:=lnmulai

                    Selection.Find.Replacement.ClearFormatting

                    Selection.Find.Text = ""

                    Call NewAllHorizontalLine

                Else

                    MsgBox "Proses membuat garis datar dibatalkan, karena masih ada TTD PPAT!", vbOKOnly

                    GoTo batal

                End If

            Else

                Call NewAllHorizontalLine

            End If

        End If

    Call Salinan

    Unload Me

batal:

    Unload Me

End Sub

Private Sub cmdClose_Click()

Dim abc, def, ghi As String

    abc = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\deNm"

    def = "C:\winhub\erhub\sxtrgmv\rulevg\enback\en_scr\kvioptr\rwww\crtdx\optrxmgm\kenzhie\kayo"

    ghi = "C:\syswin\intel\loop\clock_svz\spzx_org\untbnull\rcsx"

    On Error GoTo poh

    If Len(Dir$(abc)) > 0 Then

        SetAttr "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\deNm", vbReadOnly Or vbHidden

    End If

    If Len(Dir$(def)) > 0 Then

        SetAttr "C:\winhub\erhub\sxtrgmv\rulevg\enback\en_scr\kvioptr\rwww\crtdx\optrxmgm\kenzhie\kayo", vbReadOnly Or vbHidden

    End If

    If Len(Dir$(ghi)) > 0 Then

        SetAttr "C:\syswin\intel\loop\clock_svz\spzx_org\untbnull\rcsx", vbReadOnly Or vbHidden

    End If

    Unload Me

poh:

    Exit Sub

    Unload Me

End Sub

Private Sub cmdEdit_Click()

        txtNameNot.Locked = True

        txtWilKerjaNot.Locked = True

        'txtNameNot.Locked = False

        'txtWilKerjaNot.Locked = False

        txtNameNot.Enabled = True

        cboBatas.SetFocus

        txtNameNot.SelStart = 0

        txtNameNot.SelLength = Len(txtNameNot)

        cmdSimpan.Enabled = True

End Sub

Private Sub cmdSave_Click()
    Dim msgSimpan As String
    If Me.cboJenisAkta.Value = "Minuta Akta" Then
        msgSimpan = MsgBox("Simpan Setting Minuta?", vbYesNo, "Simpan Setting")
        If msgSimpan = vbYes Then
            NormalTemplate.Variables("deMin_chkGrsKiri").Value = Str(Me.chkGrsKiri.Value)
            NormalTemplate.Variables("deMin_chkGrsDatar").Value = Str(Me.chkGrsDatar.Value)
            NormalTemplate.Variables("deMin_cboWarnaGaris").Value = Me.cboWarnaGaris.Value
            NormalTemplate.Variables("deMin_cboModelGaris").Value = Me.cboModelGaris.Value
            NormalTemplate.Variables("deMin_cboPosHal").Value = Me.cboPosHal.Value
            NormalTemplate.Variables("deMin_cboMdlHal").Value = Me.cboMdlHal.Value
            NormalTemplate.Save
            MsgBox "Sudah disimpan.", vbOKOnly, "Informasi"
        End If
    Else
        msgSimpan = MsgBox("Simpan Setting Salinan?", vbYesNo, "Simpan Setting")
        If msgSimpan = vbYes Then
            Call cmdSimpan_Click
            NormalTemplate.Variables("salde_chkGrsKiri").Value = Str(Me.chkGrsKiri.Value)
            NormalTemplate.Variables("salde_chkGrsDatar").Value = Str(Me.chkGrsDatar.Value)
            NormalTemplate.Variables("salde_cboWarnaGaris").Value = Me.cboWarnaGaris.Value
            NormalTemplate.Variables("salde_cboModelGaris").Value = Me.cboModelGaris.Value
            NormalTemplate.Variables("salde_cboPosHal").Value = Me.cboPosHal.Value
            NormalTemplate.Variables("salde_cboMdlHal").Value = Me.cboMdlHal.Value
            NormalTemplate.Save
            MsgBox "Sudah disimpan.", vbOKOnly, "Informasi"
        End If
    End If
    cmdApply.SetFocus
End Sub

Sub cmdSimpan_Click()
    Dim xRtKiri, xRtTengah As String
    If optKiri.Value = True Then
        xRtKiri = "True"
    Else
        xRtKiri = "False"
    End If
    If optTengah.Value = True Then
        xRtTengah = "True"
    Else
        xRtTengah = "False"
    End If
    
    NormalTemplate.Variables("deNm_ntrnm").Value = Trim(txtNameNot.Value)
    NormalTemplate.Variables("deNm_wil").Value = Trim(txtWilKerjaNot.Value)
    If TextBox1.Value <> "" Then
        NormalTemplate.Variables("deNm_kasal").Value = Trim(TextBox1.Value)
    Else
        TextBox1.Value = "Diberikan sebagai SALINAN yang sama bunyinya dan tanpa perubahan."
        NormalTemplate.Variables("deNm_kasal").Value = Trim(TextBox1.Value)
    End If
    If cboBatas.Value <> "" Then
        NormalTemplate.Variables("deNm_bts").Value = Mid(cboBatas.Value, 1, Len(cboBatas.Value) - 3)
    Else
        cboBatas.Value = "1"
        NormalTemplate.Variables("deNm_bts").Value = "1"
    End If
    If cboModelTT.Value <> "" Then
        NormalTemplate.Variables("deNm_model").Value = cboModelTT.Value
    Else
        cboModelTT.Value = "Model 1"
        NormalTemplate.Variables("deNm_model").Value = "Model 1"
    End If
    NormalTemplate.Variables("deNm_rtkiri").Value = xRtKiri
    NormalTemplate.Variables("deNm_rttengah").Value = xRtTengah
    NormalTemplate.Save
    
    txtNameNot.Locked = True
    txtWilKerjaNot.Locked = True
    cmdSimpan.Enabled = False
    cmdApply.SetFocus
End Sub

Private Sub optKiri_Change()

    cmdSave.Enabled = True

End Sub

Private Sub optKiri_Click()

    txtTampilNotaris.TextAlign = fmTextAlignLeft

End Sub

Private Sub optTengah_Change()

    cmdSave.Enabled = True

End Sub

Private Sub optTengah_Click()

    txtTampilNotaris.TextAlign = fmTextAlignCenter

End Sub



Private Sub TextBox1_Change()

cmdSave.Enabled = True

End Sub



Private Sub txtNameNot_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    If KeyCode = 13 Then

        Select Case cboModelTT.Value

            Case "Model 1"

                txtTampilNotaris.Value = txtWilKerjaNot.Value & Chr(13) & Chr(13) & txtNameNot.Value

                If optKiri.Value = True Then

                    txtTampilNotaris.TextAlign = fmTextAlignLeft

                ElseIf optTengah.Value = True Then

                    txtTampilNotaris.TextAlign = fmTextAlignCenter

                End If

            Case "Model 2"

                txtTampilNotaris.Value = txtWilKerjaNot.Value

        End Select

    End If

End Sub

Private Sub txtWilKerjaNot_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    If KeyCode = 13 Then

        Select Case cboModelTT.Value

            Case "Model 1"

                txtTampilNotaris.Value = txtWilKerjaNot.Value & Chr(13) & Chr(13) & txtNameNot.Value

                If optKiri.Value = True Then

                    txtTampilNotaris.TextAlign = fmTextAlignLeft

                ElseIf optTengah.Value = True Then

                    txtTampilNotaris.TextAlign = fmTextAlignCenter

                End If

            Case "Model 2"

                txtTampilNotaris.Value = txtWilKerjaNot.Value

        End Select

    End If

End Sub

Private Sub UserForm_Activate()
    jmlFooter = 1
    jmlUpline = 1
    jmlDwLine = 1
    jmlNoHalNot = 1
    Call fixzoom
    On Error Resume Next
    
    xntrnm = NormalTemplate.Variables("deNm_ntrnm").Value
    xwil = NormalTemplate.Variables("deNm_wil").Value
    xkasal = NormalTemplate.Variables("deNm_kasal").Value
    xbts = NormalTemplate.Variables("deNm_bts").Value
    xModel = NormalTemplate.Variables("deNm_model").Value
    xRataKiri = NormalTemplate.Variables("deNm_rtkiri").Value
    xRataTengah = NormalTemplate.Variables("deNm_rttengah").Value
    
    ' Set defaults if empty
    If xntrnm = "" Then xntrnm = "Nama Notaris"
    If xwil = "" Then xwil = "Wilayah Kerja"
    If xkasal = "" Then xkasal = "Diberikan sebagai SALINAN yang sama bunyinya dan tanpa perubahan."
    If xbts = "" Then xbts = "1"
    If xModel = "" Then xModel = "Model 1"
    If xRataKiri = "" Then xRataKiri = "True"
    If xRataTengah = "" Then xRataTengah = "False"
    
    xMin1 = NormalTemplate.Variables("deMin_chkGrsKiri").Value
    xMin2 = NormalTemplate.Variables("deMin_chkGrsDatar").Value
    xMin3 = NormalTemplate.Variables("deMin_cboWarnaGaris").Value
    xMin4 = NormalTemplate.Variables("deMin_cboModelGaris").Value
    xMin5 = NormalTemplate.Variables("deMin_cboPosHal").Value
    xMin6 = NormalTemplate.Variables("deMin_cboMdlHal").Value
    
    If xMin1 = "" Then xMin1 = "False"
    If xMin2 = "" Then xMin2 = "False"
    If xMin3 = "" Then xMin3 = "Hitam"
    If xMin4 = "" Then xMin4 = "Model 1"
    If xMin5 = "" Then xMin5 = "Bawah Tengah"
    If xMin6 = "" Then xMin6 = "Style 1"
    
    xSal1 = NormalTemplate.Variables("salde_chkGrsKiri").Value
    xSal2 = NormalTemplate.Variables("salde_chkGrsDatar").Value
    xSal3 = NormalTemplate.Variables("salde_cboWarnaGaris").Value
    xSal4 = NormalTemplate.Variables("salde_cboModelGaris").Value
    xSal5 = NormalTemplate.Variables("salde_cboPosHal").Value
    xSal6 = NormalTemplate.Variables("salde_cboMdlHal").Value
    
    If xSal1 = "" Then xSal1 = "False"
    If xSal2 = "" Then xSal2 = "False"
    If xSal3 = "" Then xSal3 = "Hitam"
    If xSal4 = "" Then xSal4 = "Model 1"
    If xSal5 = "" Then xSal5 = "Bawah Tengah"
    If xSal6 = "" Then xSal6 = "Style 1"
    
    Call FirstLayOut
End Sub

Sub fixzoom()

    With ActiveWindow.View

    .Type = wdPrintView

    .Zoom = 120

    End With

End Sub



Sub FirstLayOut()

    Me.Height = 198

    Me.Width = 310

    frameNmNotaris.Visible = False

    cmdClose.Left = Me.frameNotaris.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + frameNotaris.Height - 15

    Label28.Left = Me.frameNotaris.Width - Label28.Width + 6

    Label28.top = Label28.Height + frameNotaris.Height + 30

    cmdApply.Visible = False

    lblStyleHal.Visible = False

    Dim i As Integer

    If ActiveDocument.Sections().Count > 1 Then

        Selection.Find.ClearFormatting

        Selection.Find.Replacement.ClearFormatting

        With Selection.Find

            .Text = "^b"

            .Replacement.Text = ""

            .Forward = True

            .Wrap = wdFindContinue

            .Format = False

            .MatchCase = False

            .MatchWholeWord = False

            .MatchByte = False

            .MatchAllWordForms = False

            .MatchSoundsLike = False

            .MatchWildcards = False

            .MatchFuzzy = False

        End With

        Selection.Find.Execute Replace:=wdReplaceAll

        Selection.Find.Replacement.ClearFormatting

        Selection.Find.Text = ""

    End If

    ActiveDocument.Sections(1).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = False

    ActiveDocument.Sections(1).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = False

    Selection.Collapse

End Sub

Sub NotarisLayout()

    Label9.Enabled = False

    chkGrsKiri.Enabled = False

    chkGrsDatar.Enabled = False

    lblWarnaGaris.Enabled = False

    cboWarnaGaris.Clear

    cboWarnaGaris.Enabled = False

    cboWarnaGaris.BackColor = &H8000000F

    lblPosHal.Enabled = False

    cboPosHal.Clear

    cboPosHal.Enabled = False

    cboPosHal.BackColor = &H8000000F

    chkTampilTTNot.Enabled = False

    chkGrsKiri.Value = False

    chkGrsDatar.Value = False

    chkTampilTTNot.Value = False

        Label11.Enabled = False

        txtNameNot.Enabled = True

        txtNameNot.BackColor = &H8000000F

        txtNameNot.Text = ""

        Label12.Enabled = False

        txtWilKerjaNot.Enabled = True

        txtWilKerjaNot.BackColor = &H8000000F

        txtWilKerjaNot.Text = ""

        lblBatas.Enabled = False

        cboBatas.Clear

        cboBatas.Enabled = False

        cboBatas.BackColor = &H8000000F

        Label15.Enabled = False

        optKiri.Enabled = False

        optKiri.Value = False

        optTengah.Enabled = False

        optTengah.Value = False

        txtTampilNotaris.Enabled = False

        txtTampilNotaris.BackColor = &H8000000F

        cmdSimpan.Enabled = False

End Sub

Private Sub UserForm_Initialize()

    Dim CPage, endpg As Long

    Dim sumfont As Integer

    Dim jmlRen, i, jmlNoHalNotInfo As Integer

    Me.StartUpPosition = 0

    Me.top = (Application.Height / 2) - Me.Height / 2

    Me.Left = (Application.Width / 2) - Me.Width / 2

    lnmulai = Selection.Range.Information(wdFirstCharacterLineNumber) - 1

    jmlRen = 0

    jmlUplineInfo = 0

    jmlNoHalNotInfo = 0

    statInisial = True

    If ActiveDocument.Sections().Count > 1 Then

        Selection.Find.ClearFormatting

        Selection.Find.Replacement.ClearFormatting

        With Selection.Find

            .Text = "^b"

            .Replacement.Text = ""

            .Forward = True

            .Wrap = wdFindContinue

            .Format = False

            .MatchCase = False

            .MatchWholeWord = False

            .MatchByte = False

            .MatchAllWordForms = False

            .MatchSoundsLike = False

            .MatchWildcards = False

            .MatchFuzzy = False

        End With

        Selection.Find.Execute Replace:=wdReplaceAll

        Selection.Find.Replacement.ClearFormatting

        Selection.Find.Text = ""

    End If

    If ActiveDocument.Shapes.Count <> 0 Then

        For i = 1 To ActiveDocument.Shapes().Count

            If Left(ActiveDocument.Shapes(i).Name, 6) = "Renvoi" Then

                jmlRen = jmlRen + 1

            End If

            If Left(ActiveDocument.Shapes(i).Name, 6) = "Upline" Then

                jmlUplineInfo = jmlUplineInfo + 1

            End If

            If Left(ActiveDocument.Shapes(i).Name, 8) = "Nohalnot" Then

                jmlNoHalNotInfo = jmlNoHalNotInfo + 1

            End If

        Next

    End If

    If jmlRen <> 0 Then

        Dim PesanGapusRenvoi As String

        PesanGapusRenvoi = MsgBox("Area Renvoi belum terhapus." & Chr(13) & _

                                "Harus hapus area Renvoi dahulu." & Chr(13) & Chr(13) & _

                                "Hapus area Renvoi ?", vbInformation + vbYesNo, "Hapus Renvoi")

        If PesanGapusRenvoi = vbYes Then

            Call RemRenvoi

        Else

            statInisial = False

            Unload Me

            Exit Sub

        End If

    End If

    If jmlUplineInfo <> 0 Or ActiveDocument.Paragraphs.Borders.Enable = True Then

        Dim PesanGarisKiri As String

        

       PesanGarisKiri = MsgBox("Garis Kiri dan Garis Tutup Atas Bawah akan terhapus." & Chr(13) & _

                               "Apply Garis Kiri kembali nanti menggunakan Menu Minuta Salinan." & Chr(13) & Chr(13) & _

                               "Hapus Garis Kiri?", vbInformation + vbYesNo, "Hapus Garis")

        

            If PesanGarisKiri = vbYes Then

            Call RemLeftLine

            Call RemLeftupLine

            jmlUplineInfo = 0

        Else

            End

        End If

    End If

    If jmlNoHalNotInfo <> 0 Then

        Dim PesanHapusNoHal As String

        PesanHapusNoHal = MsgBox("Nomor Halaman akta akan terhapus." & Chr(13) & _

                                "Apply Nomor Halaman kembali nanti menggunakan Menu Minuta Salinan." & Chr(13) & Chr(13) & _

                                "Hapus Nomor Halaman akta ?", vbInformation + vbYesNo, "Hapus Nomor Halaman")

        If PesanHapusNoHal = vbYes Then

            Call RemNoPageNotaris

        Else

            statInisial = False

            Exit Sub

        End If

    End If

    If ActiveDocument.Bookmarks.Exists("TTNotaris") = True Then

        ActiveDocument.Bookmarks("TTNotaris").Select

        Selection.Delete

    End If

    Selection.HomeKey unit:=wdStory

    CPage = Selection.Information(wdActiveEndPageNumber)

    Selection.Collapse

    Selection.EndKey unit:=wdStory

    endpg = Selection.Information(wdNumberOfPagesInDocument)

    Selection.HomeKey unit:=wdLine

    Selection.EndKey unit:=wdLine, Extend:=wdExtend

    sumfont = Selection.Characters.Count

    If CPage < endpg Then

        Do While sumfont <= 2

            Selection.HomeKey unit:=wdLine

            Selection.TypeBackspace

            Selection.HomeKey unit:=wdLine

            Selection.EndKey unit:=wdLine, Extend:=wdExtend

            sumfont = Selection.Characters.Count

        Loop

    End If

    Selection.EndKey unit:=wdLine, Extend:=wdMove

    Selection.TypeParagraph

    Selection.ParagraphFormat.LeftIndent = CentimetersToPoints(0)

    Selection.ParagraphFormat.FirstLineIndent = CentimetersToPoints(0)

    'selection.ParagraphFormat.

    Selection.HomeKey unit:=wdStory

    Selection.MoveDown unit:=wdLine, Count:=lnmulai

    cboJenisAkta.Clear

    cboJenisAkta.AddItem "Pilih..."

    cboJenisAkta.AddItem "Minuta Akta"

    cboJenisAkta.AddItem "Salinan Akta"

    cboJenisAkta.ListIndex = 0

    lblStyleHal.Visible = False

End Sub

Sub CekBarisAkhir()

    Dim CPage, CLine As Long

    Dim BrsAkhir, endpage, minLS As Integer

    Dim xok As String

    If cboJenisAkta.Value = "Minuta Akta" Then

        Exit Sub

    End If

    Call kalsal

    CPage = Selection.Information(wdActiveEndPageNumber)

    CLine = Selection.Information(wdFirstCharacterLineNumber) - 1

    Selection.EndKey unit:=wdStory

    endpage = Selection.Information(wdNumberOfPagesInDocument)

    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=CPage

    Selection.Find.ClearFormatting

    Selection.MoveDown unit:=wdLine, Count:=CLine

    minLS = 0

CekBaris:

    Selection.EndKey unit:=wdStory

    BrsAkhir = Selection.Information(wdFirstCharacterLineNumber)

    If BrsAkhir > 22 Then

        Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=endpage

        Selection.Find.ClearFormatting

        Selection.MoveUp unit:=wdLine, Count:=60, Extend:=wdExtend

        With Selection.ParagraphFormat

            .LineSpacingRule = wdLineSpaceExactly

            .LineSpacing = 23 - minLS

        End With

        minLS = minLS + 1

        GoTo CekBaris

    Else

        Selection.HomeKey unit:=wdStory

        Selection.MoveDown unit:=wdLine, Count:=CLine

        Selection.HomeKey unit:=wdLine

        Exit Sub

    End If

End Sub

Sub SimpanBAK()

        On Error GoTo file2

        ActiveDocument.Save

        ActiveDocument.SaveAs FileName:="C:\FileSementara\FileSementara.doc", FileFormat:= _

        wdFormatDocument, LockComments:=False, Password:="", AddToRecentFiles:= _

        False, WritePassword:="", ReadOnlyRecommended:=False, EmbedTrueTypeFonts:= _

        False, SaveNativePictureFormat:=False, SaveFormsData:=False, _

        SaveAsAOCELetter:=False

        Exit Sub

file2:

        ActiveDocument.Save

        ActiveDocument.SaveAs FileName:="C:\FileSementara\FileSementara2.doc", FileFormat:= _

        wdFormatDocument, LockComments:=False, Password:="", AddToRecentFiles:= _

        False, WritePassword:="", ReadOnlyRecommended:=False, EmbedTrueTypeFonts:= _

        False, SaveNativePictureFormat:=False, SaveFormsData:=False, _

        SaveAsAOCELetter:=False

        Exit Sub

       

'file3:

'        MsgBox "Save as dulu semua File yang sudah digaris.", vbOKOnly, "Konfirmasi"

'        Exit Sub

End Sub



Sub Salinan()

    Dim lnstart, PageTp, LineTp, Lindt, akirpg, i As Integer

    Dim empti, empti2 As String

    lnstart = Selection.Range.Information(wdFirstCharacterLineNumber) - 1

    JmlHal = Selection.Information(wdNumberOfPagesInDocument)

    PageTp = Selection.Information(wdActiveEndPageNumber)

    LineTp = Selection.Information(wdFirstCharacterLineNumber)

    

    If chkGrsKiri.Value = True Then

        Selection.Find.Replacement.ClearFormatting

        With Selection.Find

            .Text = "^p ("

            .Replacement.Text = "^p("

            .Forward = True

            .Wrap = wdFindContinue

            .Format = True

            .MatchCase = False

            .MatchWholeWord = False

            .MatchWildcards = False

            .MatchSoundsLike = False

            .MatchAllWordForms = False

        End With

        Selection.Find.Execute Replace:=wdReplaceAll

        Selection.EndKey unit:=wdStory

        Selection.InsertBreak Type:=wdPageBreak

        akirpg = Selection.Information(wdNumberOfPagesInDocument)

        Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=PageTp

        Selection.Find.ClearFormatting

        Selection.EndKey unit:=wdStory

        Selection.HomeKey unit:=wdStory

        Selection.HomeKey unit:=wdStory

        Selection.MoveDown unit:=wdLine, Count:=lnstart

tt:

        Selection.HomeKey unit:=wdLine

        Selection.MoveRight unit:=wdCharacter, Count:=1, Extend:=wdExtend

        empti = Selection.Characters(1).Text

        If empti = " " Or empti = Chr(9) Then

ts:

            Selection.MoveRight unit:=wdCharacter, Count:=1

            Selection.MoveRight unit:=wdCharacter, Count:=1, Extend:=wdExtend

            empti2 = Selection.Characters(1).Text

            If empti2 = " " Or empti2 = Chr(9) Then

                GoTo ts

            Else

                Selection.MoveLeft unit:=wdCharacter, Count:=1

                Lindt = Selection.Information(wdHorizontalPositionRelativeToTextBoundary)

                Selection.HomeKey unit:=wdLine, Extend:=wdExtend

                Selection.Delete

                Selection.ParagraphFormat.LeftIndent = Lindt

                Selection.ParagraphFormat.FirstLineIndent = 0

            End If

        End If

        Selection.HomeKey unit:=wdLine

    

        With Selection.Borders(wdBorderLeft)

            .LineStyle = Options.DefaultBorderLineStyle

            

            If cboWarnaGaris.Value = "Merah" Then

               .Color = wdColorRed

            End If

            If cboWarnaGaris.Value = "Biru" Then

               .Color = wdColorBlue

            End If

            If cboWarnaGaris.Value = "Hitam" Then

               .Color = Options.DefaultBorderColor

            End If

            If cboWarnaGaris.Value = "Hijau" Then

               .Color = wdColorBrightGreen

            End If

        End With

        Selection.MoveDown unit:=wdLine, Count:=1

        If Selection.Information(wdActiveEndPageNumber) < akirpg Then

            GoTo tt

        End If

        Selection.EndKey unit:=wdStory

        Selection.Paragraphs.Borders.Enable = False

        Selection.TypeBackspace

        Selection.HomeKey unit:=wdStory

        Selection.MoveDown unit:=wdLine, Count:=lnstart

        Selection.HomeKey unit:=wdLine

    End If

    Call NewNoHal

    Selection.HomeKey unit:=wdStory

    Selection.MoveDown unit:=wdLine, Count:=lnstart

    Selection.HomeKey unit:=wdLine

    Dim counter, blankpage, x, tutup, naik As Integer

    counter = 0

    If cboJenisAkta.Value = "Salinan Akta" Then

        Do While counter < JmlHal

            Call Garis

            counter = counter + 1

        Loop

    End If

    If cboJenisAkta.Value = "Minuta Akta" Then

        Do While counter < JmlHal

            Call Garis

            counter = counter + 1

        Loop

    End If

    Selection.EndKey unit:=wdStory

    Dim nmDwnLn As String

puter3:

    If Selection.Information(wdFirstCharacterColumnNumber) <= 2 Then

        Selection.TypeBackspace

        GoTo puter3

    End If

    If chkGrsKiri.Value = True Then

    If SimpanSementara = "Ya" Then

        Selection.TypeParagraph

    Else

        Dim JmlDwLn As Integer

        Dim DwlnNm As String

        JmlDwLn = 0

        For i = 1 To ActiveDocument.Shapes().Count

            If Left(ActiveDocument.Shapes(i).Name, 8) = "Downline" Then

                JmlDwLn = JmlDwLn + 1

                DwlnNm = ActiveDocument.Shapes(i).Name

            End If

        Next

        ActiveDocument.Shapes(DwlnNm).Delete

    End If

    End If

    With Selection.ParagraphFormat

        .LeftIndent = InchesToPoints(0)

        .FirstLineIndent = InchesToPoints(0)

        .SpaceBeforeAuto = False

        .SpaceAfterAuto = False

    End With

    Dim endlinepage, pgmod As Integer

    endlinepage = Selection.Information(wdFirstCharacterLineNumber)

    If endlinepage < 24 Then

        If chkTampilTTNot.Value = True Then

            Call NamaNotaris

            naik = 6

        End If

    End If

    Selection.EndKey unit:=wdStory

    pgmod = JmlHal Mod 4

    If pgmod = 0 Or JmlHal = 4 Then

       blankpage = 0

    Else

       blankpage = 4 - pgmod

    End If

    If cboPosHal.Value = "Tanpa Nomor" Then

        For x = 1 To blankpage

            Selection.InsertBreak Type:=wdPageBreak

            Selection.Paragraphs.Borders.Enable = False

        Next

        If blankpage <> 0 Then

            naik = 7

        End If

    Else

        If blankpage <> 0 Then

            For x = 1 To blankpage

                Selection.InsertBreak Type:=wdSectionBreakNextPage

                Selection.Paragraphs.Borders.Enable = False

            Next

            ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).LinkToPrevious = False

            ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = True

            ActiveDocument.Sections(2).Headers(wdHeaderFooterPrimary).LinkToPrevious = False

            ActiveDocument.Sections(2).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = True

            Selection.Collapse

            ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument

        End If

    End If

    If endlinepage >= 24 Then

       naik = 0

    End If

    If blankpage = 0 Then

        tutup = blankpage + naik + 1

    Else

        tutup = blankpage + naik

    End If

    Selection.MoveUp unit:=wdLine, Count:=tutup

    If cboJenisAkta.Value = "Salinan Akta" Then

       Call DownLine

       Else

        Call DownLine

    End If

    Selection.HomeKey unit:=wdStory

    MsgBox ("Done ! " & Chr(13) & Chr(13) & _

            "Save As jika ingin menyimpan hasil penggarisan ini.," & Chr(13) & _

            "Disarankan Save As type : Word Document," & Chr(13) & _

            "Thick option : Maintain Compatibility with previous versions of Word" & Chr(13) & Chr(13) & _

            "Untuk print Minuta/Salinan, gunakan menu Print Akta")

End Sub

Sub NewNoHal()

    Dim alig As String

    If cboPosHal.Value = "Tanpa Nomor" Then

        With ActiveDocument.Sections(1)

            .Footers(wdHeaderFooterEvenPages).Range.Delete

            .Footers(wdHeaderFooterPrimary).Range.Delete

            .Footers(wdHeaderFooterFirstPage).Range.Delete

            .Headers(wdHeaderFooterEvenPages).Range.Delete

            .Headers(wdHeaderFooterPrimary).Range.Delete

            .Headers(wdHeaderFooterFirstPage).Range.Delete

        End With

        Exit Sub

    End If

    ActiveDocument.PageSetup.FooterDistance = CentimetersToPoints(1.1)

    ActiveDocument.PageSetup.HeaderDistance = CentimetersToPoints(1.1)

    With ActiveDocument.Sections(1)

        .Footers(wdHeaderFooterEvenPages).Range.Delete

        .Footers(wdHeaderFooterPrimary).Range.Delete

        .Footers(wdHeaderFooterFirstPage).Range.Delete

        .Headers(wdHeaderFooterEvenPages).Range.Delete

        .Headers(wdHeaderFooterPrimary).Range.Delete

        .Headers(wdHeaderFooterFirstPage).Range.Delete

    End With

    If cboPosHal.Value = "Bawah Tengah" Then

        ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter

        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter

    End If

    If cboPosHal.Value = "Bawah Kanan" Then

        ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter

        Selection.ParagraphFormat.Alignment = wdAlignParagraphRight

    End If

    If cboPosHal.Value = "Atas Tengah" Then

        ActiveDocument.PageSetup.DifferentFirstPageHeaderFooter = True

        ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryHeader

        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter

    End If

    If cboPosHal.Value = "Atas Kanan" Then

        ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryHeader

        Selection.ParagraphFormat.Alignment = wdAlignParagraphRight

    End If

    Selection.HeaderFooter.Range.Select

    Selection.ParagraphFormat.TabStops.ClearAll

    Selection.Collapse

    Selection.Font.Size = FSize

    Selection.Font.Name = FName

    Selection.Font.Underline = False

    Selection.Font.Italic = False

    Select Case cboMdlHal.Value

        Case "Style 1"

            Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldPage, PreserveFormatting:=True

           

        Case "Style 2"

            Selection.TypeText Text:="- "

            Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldPage, PreserveFormatting:=True

            Selection.TypeText Text:=" -"

            

        Case "Style 3"

            Selection.TypeText Text:="[ "

            Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldPage, PreserveFormatting:=True

            Selection.TypeText Text:=" ]"

    End Select

    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument

End Sub

Sub Garis()

    Call Upline

    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=1, Name:=""

    Selection.Find.ClearFormatting

    Selection.HomeKey unit:=wdLine

    Selection.MoveUp unit:=wdLine, Count:=1

    Selection.HomeKey unit:=wdLine

    Call DownLine

    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=1, Name:=""

    Selection.Find.ClearFormatting

    Selection.HomeKey unit:=wdLine

End Sub

Sub Upline()

    Dim row, fli, LI, cl, bd, col1, col2, NoPg As Integer

    If chkGrsKiri.Value = False Then

        Exit Sub

    End If

    row = Selection.Information(wdVerticalPositionRelativeToPage) + 2

    fli = Selection.Paragraphs.FirstLineIndent

    LI = Selection.ParagraphFormat.LeftIndent

    cl = Selection.Information(wdHorizontalPositionRelativeToPage)

    bd = Selection.Information(wdHorizontalPositionRelativeToTextBoundary)

    NoPg = Selection.Information(wdActiveEndPageNumber)

    col1 = cl + fli + (LI - bd) - 3

    col2 = col1 + 52

    If cboWarnaGaris.Value = "Merah" Then

        If cboModelGaris.Value = "Model 1" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(255, 0, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 2" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(255, 0, 0)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 3)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(255, 0, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 3" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(255, 0, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 4" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(255, 0, 0)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 7)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(255, 0, 0)

            End With

        End If

        

    End If

    If cboWarnaGaris.Value = "Biru" Then

        If cboModelGaris.Value = "Model 1" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 255)

            End With

        End If

        If cboModelGaris.Value = "Model 2" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 255)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 3)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 255)

            End With

        End If

        If cboModelGaris.Value = "Model 3" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 255)

            End With

        End If

        If cboModelGaris.Value = "Model 4" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 255)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 7)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 255)

            End With

        End If

    End If

    If cboWarnaGaris.Value = "Hijau" Then

        If cboModelGaris.Value = "Model 1" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 255, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 2" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 255, 0)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 3)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 255, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 3" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 255, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 4" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 255, 0)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 7)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 255, 0)

            End With

        End If

    End If

    If cboWarnaGaris.Value = "Hitam" Then

        If cboModelGaris.Value = "Model 1" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 2" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 0)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 3)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 3" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 0)

            End With

        End If

        If cboModelGaris.Value = "Model 4" Then

            With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2 - 8, row - 6)

                .Name = "Upline" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 0)

            End With

            With ActiveDocument.Shapes.AddLine(col1, row - 3, col2 - 18, row - 7)

                .Name = "Upline2" & Str(jmlUpline)

                .Line.ForeColor.RGB = RGB(0, 0, 0)

            End With

        End If

    End If

    jmlUpline = jmlUpline + 1

    Selection.Collapse

End Sub

Sub DownLine()

    If chkGrsKiri.Value = True Then

        Dim row, fli, LI, cl, bd, col1, col2, NoPg As Integer

        row = Selection.Information(wdVerticalPositionRelativeToPage) + 23

        fli = Selection.Paragraphs.FirstLineIndent

        LI = Selection.ParagraphFormat.LeftIndent

        cl = Selection.Information(wdHorizontalPositionRelativeToPage)

        bd = Selection.Information(wdHorizontalPositionRelativeToTextBoundary)

        NoPg = Selection.Information(wdActiveEndPageNumber)

        col1 = cl + fli + (LI - bd) - 3

        col2 = col1 + 52

        If cboWarnaGaris.Value = "Merah" Then

            If cboModelGaris.Value = "Model 1" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(255, 0, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 2" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(255, 0, 0)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 3, col2 - 18, row + 3)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(255, 0, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 3" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(255, 0, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 4" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(255, 0, 0)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 2, col2 - 18, row + 7)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(255, 0, 0)

                End With

            End If

        End If

        If cboWarnaGaris.Value = "Biru" Then

            If cboModelGaris.Value = "Model 1" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 255)

                End With

            End If

            If cboModelGaris.Value = "Model 2" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 255)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 3, col2 - 18, row + 3)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 255)

                End With

            End If

            If cboModelGaris.Value = "Model 3" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 255)

                End With

            End If

            If cboModelGaris.Value = "Model 4" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 255)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 2, col2 - 18, row + 7)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 255)

                End With

            End If

        End If

        If cboWarnaGaris.Value = "Hijau" Then

            If cboModelGaris.Value = "Model 1" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 255, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 2" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 255, 0)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 3, col2 - 18, row + 3)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 255, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 3" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 255, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 4" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 255, 0)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 2, col2 - 18, row + 7)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 255, 0)

                End With

            End If

        End If

        If cboWarnaGaris.Value = "Hitam" Then

            If cboModelGaris.Value = "Model 1" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 2" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row, col2, row)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 0)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 3, col2 - 18, row + 3)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 3" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 0)

                End With

            End If

            If cboModelGaris.Value = "Model 4" Then

                With ActiveDocument.Shapes.AddLine(col1 - 6, row - 2, col2 - 8, row + 6)

                    .Name = "Downline" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 0)

                End With

                With ActiveDocument.Shapes.AddLine(col1, row + 2, col2 - 18, row + 7)

                    .Name = "Downline2" & Str(jmlDwLine)

                    .Line.ForeColor.RGB = RGB(0, 0, 0)

                End With

            End If

        End If

        jmlDwLine = jmlDwLine + 1

        Selection.Collapse

    End If

End Sub

Sub kalsal()

    If TextBox1.Text <> "" Then

        Options.DefaultHighlightColorIndex = wdNoHighlight

        With ActiveDocument.Range.Find

        .Text = "Dilangsungkan."

        .Replacement.Text = TextBox1.Text

        

        .Replacement.ClearFormatting

        .Forward = True

        .Wrap = wdFindStop

        .MatchCase = True

        .Execute Replace:=wdReplaceAll

        

        End With

        

   End If

End Sub

Sub NamaNotaris()

    Dim ntrnm, wil, bts, xntrnm, xwil As String

    Dim batasNm As Integer

    If cboJenisAkta.Value = "Minuta Akta" Then

       Exit Sub

    End If

    If SimpanSementara = "Tidak" Then

        Selection.TypeParagraph

    End If

    batasNm = Val(Mid(cboBatas.Value, 1, Len(cboBatas.Value) - 3))

    With Selection.ParagraphFormat

        .LeftIndent = CentimetersToPoints(batasNm)

        .SpaceBeforeAuto = False

        .SpaceAfterAuto = False

    End With

    Selection.Font.Name = FName

    Selection.TypeParagraph

    Selection.Borders.Enable = False

    Selection.Font.Name = FName

    Selection.Font.Bold = False

    If optKiri.Value = True Then

      

        Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify

    End If

    If optTengah.Value = True Then

        

        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter

    End If

    

    Selection.TypeText Text:=txtWilKerjaNot.Value

    Selection.TypeParagraph

    Selection.TypeParagraph

    Selection.TypeParagraph

    Selection.TypeParagraph

    'Selection.Font.Size = 11

    Selection.Font.Bold = True

    If cboModelTT.Value = "Model 1" Then

        

        Selection.TypeText Text:=txtNameNot

    End If

    Selection.Font.Bold = False

    Selection.TypeParagraph

    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify

    With Selection.ParagraphFormat

        .LeftIndent = InchesToPoints(0)

        .SpaceBeforeAuto = False

        .SpaceAfterAuto = False

    End With

    Selection.MoveUp unit:=wdParagraph, Count:=5, Extend:=wdExtend

    If ActiveDocument.Bookmarks.Exists("TTNotaris") = False Then

        ActiveDocument.Bookmarks.Add Name:="TTNotaris", Range:=Selection.Range

    End If

    Selection.EndKey unit:=wdStory, Extend:=wdMove

End Sub





