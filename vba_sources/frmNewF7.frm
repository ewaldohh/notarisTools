Attribute VB_Name = "frmNewF7"

Attribute VB_Base = "0{93623ECD-915F-494B-A131-BA711C40AA74}{98C89F64-F5E3-495E-9043-3141AEC4FE41}"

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

Dim FName As String

Dim nm, mBtkAkta, mBtkAkta2, kota, alamat, telp, npwp, skno, sk, tglsk, salinppat As String

Dim JmlHal, lnmulai, SumAS As Integer

Private Sub cboAkta_Change()

    Select Case Trim(cboAkta.Value)

        Case "AJB [Akta Jual Beli]"

            mBtkAkta = "Akta Jual Beli"

            cmdApply.SetFocus

        Case "Tukar Menukar [Akta Tukar Menukar]"

            mBtkAkta = "Akta Tukar Menukar"

            cmdApply.SetFocus

        Case "HIBAH [Akta Hibah]"

            mBtkAkta = "Akta Hibah"

            cmdApply.SetFocus

        Case "APDP/Inbreng [Akta Pemasukan ke Dalam Perusahaan]"

            mBtkAkta = "Akta Pemasukan ke Dalam Perusahaan"

            cmdApply.SetFocus

        Case "APHB [Akta Pembagian Hak Bersama]"

            mBtkAkta = "Akta Pembagian Hak Bersama"

            cmdApply.SetFocus

        Case "APHT [Akta Pemberian Hak Tanggungan]"

            mBtkAkta = "Akta Pemberian Hak Tanggungan"

            cmdApply.SetFocus

        Case "APHGB [Akta Pemberian HGB]"

            mBtkAkta = "Akta Pemberian Hak Guna Bangunan/Hak Pakai atas Tanah Hak Milik"

            cmdApply.SetFocus

        Case "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

            mBtkAkta = "Surat Kuasa Membebankan Hak Tanggungan"

            cmdApply.SetFocus

    End Select

End Sub

Private Sub chkFooter_Click()

    If chkFooter.Value = True Then

        chkKop.Value = False

        Call PilihanFooter

    Else

        If Me.chkTTD.Value = False Then

            Call FirstLayOut

        Else

            Call PilihanTTD

        End If

    End If

End Sub

Private Sub chkKop_Click()

    If chkKop.Value = True Then

        chkFooter.Value = False

        Call PilihanKop

    Else

        If Me.chkTTD.Value = False Then

            Call FirstLayOut

        Else

            Call PilihanTTD

        End If

    End If

End Sub

Private Sub chkTampilPPAT_Change()

    If Me.chkTampilPPAT.Value = True Then

        Me.txtAreaSalinan.Value = salinppat & Chr(13) & Chr(13) & Chr(13) & Chr(13) & Chr(13) & nm

    Else

        Me.txtAreaSalinan.Value = salinppat

    End If

End Sub

Private Sub chkTampilSalinan_Click()

    If chkTampilSalinan.Value = True Then

        Me.txtAreaSalinan.Enabled = True

        Me.txtAreaSalinan.BackColor = vbWhite

        Me.txtSalinanPPAT.Enabled = True

        Me.txtSalinanPPAT.BackColor = vbWhite

        Me.txtAreaSalinan.Value = salinppat

        Me.txtSalinanPPAT.Value = salinppat

        Me.chkTampilPPAT.Value = True

        Me.cmdSave.Enabled = True

    Else

        Me.txtAreaSalinan.Enabled = False

        Me.txtAreaSalinan.BackColor = &H8000000F

        Me.txtSalinanPPAT.Enabled = False

        Me.txtSalinanPPAT.BackColor = &H8000000F

        Me.chkTampilPPAT.Value = False

        Me.txtSalinanPPAT.Value = ""

        Me.txtAreaSalinan.Value = ""

        Me.cmdSave.Enabled = True

    End If

End Sub

Private Sub chkTTD_Click()

    If chkTTD.Value = True Then

        Call PilihanTTD

    Else

        If Me.chkKop.Value = False And Me.chkFooter.Value = False Then

            Call FirstLayOut

        End If

        If Me.chkKop.Value = True Then

            cboAkta.Enabled = False

            cboAkta.Clear

            cboAkta.BackColor = &H8000000F

        End If

    End If

End Sub

Sub PilihanTTD()

    If Me.chkKop.Value = True Then

        cboAkta.Enabled = True

        cboAkta.BackColor = &H80000005

        cboAkta.Clear

        Me.cboAkta.AddItem "Pilih..."

        Me.cboAkta.AddItem "AJB [Akta Jual Beli]"

        Me.cboAkta.AddItem "Tukar Menukar [Akta Tukar Menukar]"

        Me.cboAkta.AddItem "HIBAH [Akta Hibah]"

        Me.cboAkta.AddItem "APDP/Inbreng [Akta Pemasukan ke Dalam Perusahaan]"

        Me.cboAkta.AddItem "APHB [Akta Pembagian Hak Bersama]"

        Me.cboAkta.AddItem "APHT [Akta Pemberian Hak Tanggungan]"

        Me.cboAkta.AddItem "APHGB [Akta Pemberian HGB]"

        Me.cboAkta.AddItem "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

        cboAkta.ListIndex = 0

        Exit Sub

    End If

    If Me.chkFooter.Value = True Then

        Exit Sub

    End If

    Me.Height = 182

    Me.Width = 294

    Me.frameIsi.Visible = True

    Me.frameSalinan.Visible = False

    Me.frameIsi.Height = 65

    Me.frameIsi.Width = 270

    cboAkta.Enabled = True

    cboAkta.BackColor = &H80000005

    cboAkta.Clear

    Me.cboAkta.AddItem "Pilih..."

    Me.cboAkta.AddItem "AJB [Akta Jual Beli]"

    Me.cboAkta.AddItem "Tukar Menukar [Akta Tukar Menukar]"

    Me.cboAkta.AddItem "HIBAH [Akta Hibah]"

    Me.cboAkta.AddItem "APDP/Inbreng [Akta Pemasukan ke Dalam Perusahaan]"

    Me.cboAkta.AddItem "APHB [Akta Pembagian Hak Bersama]"

    Me.cboAkta.AddItem "APHT [Akta Pemberian Hak Tanggungan]"

    Me.cboAkta.AddItem "APHGB [Akta Pemberian HGB]"

    Me.cboAkta.AddItem "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

    cboAkta.ListIndex = 0

    Me.lbl_1_BtkAkta.Visible = True

    Me.lbl_2_NamaPPAT.Visible = True

    Me.lbl_3_DaerahKerja.Visible = False

    Me.lbl_4_SKPPAT.Visible = False

    Me.lbl_8_TglSK.Visible = False

    Me.lbl_5_NoSK.Visible = False

    Me.lbl_6_Alamat.Visible = False

    Me.lbl_7_Telp.Visible = False

    txtNama.Visible = True

    txtKota.Visible = False

    txtSK.Visible = False

    txtTglSK.Visible = False

    txtAlamat.Visible = False

    txtTelp.Visible = False

    txtNama.Locked = True

    txtKota.Locked = True

    txtAlamat.Locked = True

    txtTelp.Locked = True

    txtNama.BackColor = &H80000005

    Me.txtNama.Value = nm

    Label28.Left = Me.framePilihan.Width - Label28.Width + 2

    Label28.top = Label28.Height + framePilihan.Height + 96

    cmdClose.Left = Me.frameIsi.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + framePilihan.Height + frameIsi.Height - 15

    cmdApply.Visible = True

    cmdApply.Enabled = True

    cmdApply.Left = Me.frameIsi.Width - cmdClose.Width - cmdApply.Width + 5

    cmdApply.top = cmdApply.Height + framePilihan.Height + frameIsi.Height - 15

    cmdSave.Visible = True

    If txtNama.Text <> "" Then

        cmdApply.Enabled = True

        cmdSave.Enabled = True

        Else

            cmdApply.Enabled = False

            cmdSave.Enabled = False

    End If

    cboAkta.SetFocus

End Sub

Sub PilihanFooter()

    Me.Height = 328

    Me.Width = 294

    Me.frameIsi.Visible = True

    Me.frameSalinan.Visible = True

    Me.frameIsi.Height = 80

    Me.frameIsi.Width = 270

    Label28.Left = Me.framePilihan.Width - Label28.Width + 6

    Label28.top = Label28.Height + framePilihan.Height + 242

    cboAkta.Enabled = True

    cboAkta.BackColor = &H80000005

    cboAkta.Clear

    Me.cboAkta.AddItem "Pilih..."

    Me.cboAkta.AddItem "AJB [Akta Jual Beli]"

    Me.cboAkta.AddItem "Tukar Menukar [Akta Tukar Menukar]"

    Me.cboAkta.AddItem "HIBAH [Akta Hibah]"

    Me.cboAkta.AddItem "APDP/Inbreng [Akta Pemasukan ke Dalam Perusahaan]"

    Me.cboAkta.AddItem "APHB [Akta Pembagian Hak Bersama]"

    Me.cboAkta.AddItem "APHT [Akta Pemberian Hak Tanggungan]"

    Me.cboAkta.AddItem "APHGB [Akta Pemberian HGB]"

    Me.cboAkta.AddItem "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

    cboAkta.ListIndex = 0

    Me.lbl_1_BtkAkta.Visible = True

    Me.lbl_2_NamaPPAT.Visible = True

    Me.lbl_3_DaerahKerja.Visible = True

    Me.lbl_4_SKPPAT.Visible = False

    Me.lbl_8_TglSK.Visible = False

    Me.lbl_5_NoSK.Visible = False

    Me.lbl_6_Alamat.Visible = False

    Me.lbl_7_Telp.Visible = False

    txtNama.Visible = True

    txtKota.Visible = True

    txtSK.Visible = False

    txtTglSK.Visible = False

    txtAlamat.Visible = False

    txtTelp.Visible = False

    txtNama.Locked = True

    txtKota.Locked = True

    txtAlamat.Locked = True

    txtTelp.Locked = True

    txtSK.Locked = True

    txtTglSK.Locked = True

    txtNama.BackColor = &H80000005

    txtKota.BackColor = &H80000005

    lbl_3_DaerahKerja.Font.Name = "Tahoma"

    lbl_3_DaerahKerja.Font.Size = 8

    txtKota.Font.Name = "Tahoma"

    txtKota.Font.Size = 8

    Me.txtNama.Value = nm

    Me.txtKota.Value = kota

    Me.frameSalinan.Left = Me.frameIsi.Left

    Me.frameSalinan.top = frameSalinan.Height + framePilihan.Height + frameIsi.Height - 110

    Me.chkTampilSalinan.Value = False

    cmdClose.Left = Me.framePilihan.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + framePilihan.Height + frameIsi.Height + frameSalinan.Height - 4

    cmdApply.Visible = True

    cmdApply.Enabled = True

    cmdApply.Left = Me.framePilihan.Width - cmdClose.Width - cmdApply.Width + 5

    cmdApply.top = cmdApply.Height + framePilihan.Height + frameIsi.Height + frameSalinan.Height - 4

    cmdSave.Visible = True

    cmdSave.Enabled = True

    cmdSave.Left = Me.frameIsi.Left

    cmdSave.top = cmdSave.Height + framePilihan.Height + frameIsi.Height + frameSalinan.Height - 4

    Call chkTampilSalinan_Click

    cmdSave.Visible = True

    cboAkta.SetFocus

    If txtNama.Text <> "" Then

        cmdApply.Enabled = True

        cmdSave.Enabled = True

        Else

            cmdApply.Enabled = False

            cmdSave.Enabled = False

    End If

End Sub

Sub FirstLayOut()

    Me.Height = 116

    Me.Width = 294

    frameIsi.Visible = False

    cmdApply.Visible = False

    cmdSave.Visible = False

    cmdSave.Enabled = False

    cmdClose.Left = Me.framePilihan.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + framePilihan.Height - 15

    Label28.Left = Me.framePilihan.Width - Label28.Width + 6

    Label28.top = Label28.Height + framePilihan.Height + 30

End Sub

Sub PilihanKop()

    Me.Height = 328

    Me.Width = 294

    Label28.Left = Me.framePilihan.Width - Label28.Width + 6

    Label28.top = Label28.Height + framePilihan.Height + 242

    Me.frameIsi.Visible = True

    Me.frameSalinan.Visible = False

    Me.frameIsi.Height = 210

    Me.frameIsi.Width = 270

    If chkTTD.Value = False Then

        cboAkta.Enabled = False

        cboAkta.Clear

        cboAkta.BackColor = &H8000000F

    End If

    Me.lbl_1_BtkAkta.Visible = True

    Me.lbl_2_NamaPPAT.Visible = True

    Me.lbl_3_DaerahKerja.Visible = True

    Me.lbl_4_SKPPAT.Visible = True

    Me.lbl_8_TglSK.Visible = True

    Me.lbl_5_NoSK.Visible = True

    Me.lbl_6_Alamat.Visible = True

    Me.lbl_7_Telp.Visible = True

    txtNama.Visible = True

    txtKota.Visible = True

    txtAlamat.Visible = True

    txtSK.Visible = True

    txtNoSK.Visible = True

    txtTglSK.Visible = True

    txtTelp.Visible = True

    Me.lbl_3_DaerahKerja.Caption = "Daerah Kerja"

    Me.lbl_4_SKPPAT.Caption = "SK PPAT"

    txtNama.BackColor = &H80000005

    txtKota.BackColor = &H80000005

    txtAlamat.BackColor = &H80000005

    txtSK.BackColor = &H80000005

    txtTglSK.BackColor = &H80000005

    txtTelp.BackColor = &H80000005

    Me.txtNama.Value = nm

    Me.txtKota.Value = kota

    Me.txtAlamat.Value = alamat

    Me.txtSK.Value = sk

    Me.txtNoSK.Value = skno

    Me.txtTglSK.Value = tglsk

    Me.txtTelp.Value = telp

    cmdClose.Left = Me.framePilihan.Width - cmdClose.Width + 5

    cmdClose.top = cmdClose.Height + framePilihan.Height + frameIsi.Height - 14

    cmdApply.Visible = True

    cmdApply.Enabled = True

    cmdApply.Left = Me.framePilihan.Width - cmdClose.Width - cmdApply.Width + 5

    cmdApply.top = cmdApply.Height + framePilihan.Height + frameIsi.Height - 14

    cmdSave.Visible = True

    cmdSave.Enabled = False

    cmdSave.Left = Me.frameIsi.Left

    cmdSave.top = cmdSave.Height + framePilihan.Height + frameIsi.Height - 14

    

    Me.cmdSave.Enabled = False

    cmdApply.Enabled = True

    txtNama.Locked = True

    txtKota.Locked = True

    txtSK.Locked = False

    txtNoSK.Locked = False

    txtTglSK.Locked = False

    txtAlamat.Locked = False

    txtTelp.Locked = False

End Sub

Private Sub cmdApply_Click()

    If chkFooter.Value = True Or chkTTD.Value = True Then

        If Me.cboAkta.Value = "Pilih..." Then

            MsgBox "Pilih Akta dulu!", vbInformation, "Perhatian"

            cboAkta.SetFocus

            Exit Sub

        End If

    End If

    If chkKop.Value = True Then

        Call cmdKop

    End If

    If chkTTD.Value = True Then

        mNmPPAT = Me.txtNama.Value

        Call cmdTTD

    End If

    If chkFooter.Value = True Then

        Call cmdFooter

    End If

    Unload Me

End Sub

Private Sub cmdClose_Click()

    Unload Me

End Sub

Sub cmdClose_Click2()

    Unload Me

End Sub

Sub cmdFooter()

    Me.hide

    JmlHal = Selection.Information(wdNumberOfPagesInDocument)

    ActiveDocument.PageSetup.FooterDistance = CentimetersToPoints(1)



    With ActiveDocument.Sections(1)

        .Footers(wdHeaderFooterEvenPages).Range.Delete

        .Footers(wdHeaderFooterPrimary).Range.Delete

        .Footers(wdHeaderFooterFirstPage).Range.Delete

        .Footers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = False

    End With

    ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter

    Dim pw, rm, row, lm, Pjg, ph, bm, row2 As Integer

    pw = ActiveDocument.PageSetup.PageWidth

    ph = ActiveDocument.PageSetup.PageHeight

    bm = ActiveDocument.PageSetup.BottomMargin

    rm = ActiveDocument.PageSetup.RightMargin

    row = ph - bm

    lm = ActiveDocument.PageSetup.LeftMargin

    Pjg = pw - lm - rm

    

    With Selection.ParagraphFormat

        .SpaceBefore = 0

        .SpaceBeforeAuto = False

        .SpaceAfter = 0

        .SpaceAfterAuto = False

        .LineSpacingRule = wdLineSpaceSingle

        

    End With

    

    Selection.HeaderFooter.Range.Select

    Selection.ParagraphFormat.TabStops.ClearAll

    Selection.Collapse

    row2 = Selection.Information(wdVerticalPositionRelativeToPage) - 3

    With Selection.HeaderFooter.Shapes.AddLine(lm, row2, pw - rm + 2, row2)

        .Line.Weight = 1

        .Line.Style = msoLineSingle

        .Select

        .RelativeVerticalPosition = wdRelativeVerticalPositionParagraph

        .LayoutInCell = False

        .top = CentimetersToPoints(-0.13)

    End With

    

    Selection.Collapse

    Selection.ParagraphFormat.LeftIndent = CentimetersToPoints(0)

    Selection.ParagraphFormat.FirstLineIndent = CentimetersToPoints(0)

    Selection.Font.Size = 8

    Selection.Font.Name = "Bookman Old Style"

    Selection.Font.Bold = False

    Selection.Font.Underline = False

    Selection.Font.Italic = True

    Selection.TypeText Text:=mBtkAkta

    Selection.Font.Bold = False

    Selection.ParagraphFormat.TabStops.Add Position:=Pjg, Alignment:=wdAlignTabRight

    Selection.TypeText (Chr(9))

    Selection.Font.Size = 8

    Selection.TypeText Text:="Halaman  "

    

    Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldPage, PreserveFormatting:=True

    Selection.TypeText Text:=" dari " & CStr(JmlHal) & " halaman"

    Selection.EndKey unit:=wdLine, Extend:=wdMove

    Selection.TypeParagraph

    'If Left(Trim(Me.cboAkta.Value), 5) = "SKMHT" Or Left(Trim(Me.cboAkta.Value), 5) = "APHGB" Then

    '    Selection.Font.Bold = True

    '    Selection.Font.Size = 8

    '    Selection.TypeText Text:=mBtkAkta2

    '    Selection.TypeParagraph

    'End If

    Selection.Font.Size = 1

    Selection.TypeParagraph

    Selection.Font.Size = 8

    Selection.Font.Bold = True

    Selection.Font.Italic = False

    Selection.TypeText Text:=txtNama.Value

    Selection.TypeParagraph

    Selection.Font.Bold = False

    Selection.TypeText Text:="Daerah Kerja " & txtKota.Value

    Selection.HeaderFooter.Range.Select

    Selection.Font.Name = "Bookman Old Style"

    Selection.Collapse

    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument

    Dim JmKertas, pgmod, blankpage, x As Integer

    JmKertas = Int(JmlHal / 4)

    

    Selection.EndKey unit:=wdStory

    If Me.chkTampilSalinan.Value = True Then

        

        Call AreaSalinan

    End If

    

    pgmod = JmlHal Mod 4

    If pgmod = 0 Or JmlHal = 4 Then

       blankpage = 0

    Else

       blankpage = 4 - pgmod

    End If

    If blankpage <> 0 Then

        For x = 1 To blankpage

            Selection.InsertBreak Type:=wdSectionBreakNextPage

        

        Next

        ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).LinkToPrevious = False

        ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = True

        ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).PageNumbers.RestartNumberingAtSection = False

        Selection.Collapse

        ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument

    End If

    Selection.HomeKey unit:=wdStory



End Sub

Sub AreaSalinan()

    Dim row, row2 As Integer

    Dim i As Integer

    SumAS = 0

    If ActiveDocument.Shapes.Count <> 0 Then

        For i = 1 To ActiveDocument.Shapes().Count

            If ActiveDocument.Shapes(i).Name = "AreaSalinan" Then

                SumAS = SumAS + 1

            End If

        Next

    End If

    If SumAS > 0 Then

        

        ActiveDocument.Shapes("AreaSalinan").Delete

    End If

    Selection.EndKey unit:=wdStory

    Selection.MoveUp unit:=wdLine, Count:=6, Extend:=wdMove

    row = Selection.Information(wdVerticalPositionRelativeToPage)

    With ActiveDocument.Shapes.AddTextbox(msoTextOrientationHorizontal, 15, _

        row, 200, 150)

        .Name = "AreaSalinan"

        .Select

    End With

    

    Selection.ShapeRange.TextFrame.TextRange.Select

    Selection.ShapeRange.TextFrame.MarginTop = 0

    Selection.ShapeRange.TextFrame.MarginBottom = 0

    Selection.ShapeRange.TextFrame.MarginLeft = 0

    Selection.ShapeRange.TextFrame.MarginRight = 0

    Selection.ShapeRange.Select

    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify

    Selection.Font.Size = 10

    Selection.Font.Name = FName

    Selection.Font.Bold = False

    Selection.Font.Underline = False

    Selection.TypeText Text:=Me.txtSalinanPPAT

    If Me.chkTampilPPAT.Value = True Then

        Selection.TypeParagraph

        Selection.TypeParagraph

        Selection.TypeParagraph

        Selection.TypeParagraph

        Selection.TypeParagraph

        Selection.TypeParagraph

        Selection.TypeText Text:=Me.txtNama

    End If

    Selection.ShapeRange.Select

    Selection.ShapeRange.Line.Visible = msoFalse

    Selection.ShapeRange.WrapFormat.Type = wdWrapBehind

    Selection.Collapse

    Selection.EndKey unit:=wdStory

End Sub

Sub cmdKop()

    Dim CekChr As String

    Dim KopLn As Integer

    Me.hide

    

ulang:

    Selection.HomeKey unit:=wdStory, Extend:=wdMove

    Selection.EndKey unit:=wdLine, Extend:=wdExtend

    If Selection.Characters.Count <= 2 Then

        Selection.Delete

        GoTo ulang

    End If

    

    Selection.HomeKey unit:=wdLine, Extend:=wdMove

    Selection.TypeParagraph

    Selection.HomeKey unit:=wdStory, Extend:=wdMove

    With Selection.ParagraphFormat

        .SpaceBefore = 0

        .SpaceBeforeAuto = False

        .SpaceAfter = 8

        .SpaceAfterAuto = False

        .LineSpacingRule = wdLineSpaceExactly

        .LineSpacing = 18

        .Alignment = wdAlignParagraphCenter

    End With

    Selection.Font.Name = FName

    Selection.Font.Bold = True

    Selection.Font.Size = 18

    Selection.TypeText Text:="PEJABAT PEMBUAT AKTA TANAH"

    Selection.TypeParagraph

    Selection.TypeText Text:="( P P A T )"

    Selection.TypeParagraph

    Selection.Font.Size = 18

    Selection.TypeText Text:=txtNama.Value



    With Selection.ParagraphFormat

        .SpaceBefore = 0

        .SpaceBeforeAuto = False

        .SpaceAfter = 0

        .SpaceAfterAuto = False

        .LineSpacingRule = wdLineSpaceExactly

        .LineSpacing = 18

    End With

    Selection.TypeParagraph

    Selection.Font.Size = 12

    Selection.Font.Bold = False

    Selection.Font.AllCaps = True

    Selection.TypeText Text:="DAERAH KERJA " & UCase(Me.txtKota.Value)

    Selection.Font.AllCaps = False

    Selection.Font.Size = 12

    Selection.TypeParagraph

    

    With Selection.ParagraphFormat

        .SpaceBefore = 0

        .SpaceBeforeAuto = False

        .SpaceAfter = 0

        .SpaceAfterAuto = False

        .LineSpacingRule = wdLineSpaceExactly

        .LineSpacing = 14

    End With

    '.LineSpacing = 17

    Selection.Font.Size = 10

    Selection.Font.AllCaps = True

    Selection.Font.Bold = False

    Selection.TypeText Text:="SK. " & Me.txtSK.Value '"Tanggal : " & Me.txtTglSK.Value

    Selection.Font.AllCaps = False

    Selection.TypeText Text:="Nomor : " & Me.txtNoSK.Value

    Selection.TypeText Text:="  Tanggal " & Me.txtTglSK.Value

    Selection.TypeParagraph

    Selection.Font.Size = 10

    Selection.Font.AllCaps = False

    Selection.TypeText Text:=Me.txtAlamat.Value & " " & txtTelp.Value

    Selection.TypeParagraph

    'txtNoSK

    'With Selection.ParagraphFormat

    '    .SpaceBefore = 4

    '    .SpaceBeforeAuto = False

    '    .SpaceAfter = 4

    '    .SpaceAfterAuto = False

    '    .LineSpacingRule = wdLineSpaceExactly

    '    .LineSpacing = 17

    'End With

        

    Selection.TypeParagraph

    Selection.MoveUp unit:=wdLine, Count:=1

    Dim pw, rm, row, lm As Integer

    pw = ActiveDocument.PageSetup.PageWidth

    rm = ActiveDocument.PageSetup.RightMargin

    row = Selection.Information(wdVerticalPositionRelativeToPage) + 5

    lm = ActiveDocument.PageSetup.LeftMargin - 5

    With ActiveDocument.Shapes.AddLine(lm, row, pw - rm, row)

        On Error Resume Next

        .Name = "KopLine"

        .Line.Weight = 2

        '.Line.Style = msoLineSingle

        '.Line.Style = msoLineThickThin

        .Line.Style = msoLineSingle

        .Select

'adakop:

    'Exit Sub

    End With

    Selection.Collapse

    

    With Selection.ParagraphFormat

        .LineSpacingRule = wdLineSpaceExactly

        .LineSpacing = 12

    End With

    Selection.MoveDown unit:=wdLine, Count:=1

    Selection.HomeKey unit:=wdLine, Extend:=wdMove

    Selection.TypeParagraph

    KopLn = Selection.Information(wdFirstCharacterLineNumber) - 1

    Selection.HomeKey unit:=wdStory, Extend:=wdExtend

    If ActiveDocument.Bookmarks.Exists("KopPPAT") = False Then

        ActiveDocument.Bookmarks.Add Name:="KopPPAT", Range:=Selection.Range

    End If

    Selection.HomeKey unit:=wdStory, Extend:=wdMove

    Selection.MoveDown unit:=wdLine, Count:=KopLn

    Selection.Delete

    

End Sub

Private Sub cmdSave_Click()
    Dim simpan As String
    simpan = MsgBox("Data PPAT akan disimpan?", vbYesNo, "Simpan Data")
    If simpan = vbYes Then
        If Me.chkKop.Value = True Then
            NormalTemplate.Variables("topde_Nama").Value = txtNama.Value
            NormalTemplate.Variables("topde_Kota").Value = txtKota.Value
            NormalTemplate.Variables("topde_SK").Value = txtSK.Value
            NormalTemplate.Variables("topde_NoSK").Value = txtNoSK.Value
            NormalTemplate.Variables("topde_TglSK").Value = txtTglSK.Value
            NormalTemplate.Variables("topde_Alamat").Value = txtAlamat.Value
            NormalTemplate.Variables("topde_Telp").Value = txtTelp.Value
            NormalTemplate.Variables("topde_Salinan").Value = salinppat
        End If
        If Me.chkFooter.Value = True Then
            NormalTemplate.Variables("topde_Nama").Value = nm
            NormalTemplate.Variables("topde_Kota").Value = kota
            NormalTemplate.Variables("topde_SK").Value = sk
            NormalTemplate.Variables("topde_NoSK").Value = skno
            NormalTemplate.Variables("topde_TglSK").Value = tglsk
            NormalTemplate.Variables("topde_Alamat").Value = alamat
            NormalTemplate.Variables("topde_Telp").Value = telp
            NormalTemplate.Variables("topde_Salinan").Value = Me.txtSalinanPPAT.Value
        End If
        NormalTemplate.Save
        MsgBox "Sudah Disimpan", vbOKOnly, "Informasi"
        cmdSave.Enabled = False
    End If
End Sub



Sub cmdTTD()

    Me.hide

    Dim BarisAkhir As Integer

    Dim CPage, endpg As Long

    Dim sumfont As Integer

    Dim msgTTPPAT As String

    

        If ActiveDocument.Bookmarks.Exists("TTPPAT") = True Then

            msgTTPPAT = MsgBox("Tanda tangan PPAT masih ada!" & Chr(13) & _

                               "Apakah ingin Anda hapus dahulu?", vbYesNo, "PPAT signatures")

            If msgTTPPAT = vbYes Then

                ActiveDocument.Bookmarks("TTPPAT").Select

                Selection.Delete

                Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify

                Selection.ParagraphFormat.TabStops.ClearAll

                Selection.HomeKey unit:=wdStory

                Selection.MoveDown unit:=wdLine, Count:=lnmulai

                Selection.Find.Replacement.ClearFormatting

                Selection.Find.Text = ""

            Else

                MsgBox "Pembuatan tanda tangan saksi dibatalkan.", vbOKOnly

                Exit Sub

            End If

        End If

    

    Selection.EndKey unit:=wdStory

    Selection.HomeKey unit:=wdLine

    Selection.EndKey unit:=wdLine, Extend:=wdExtend

    sumfont = Selection.Characters.Count

    Do While sumfont <= 2

        Selection.TypeBackspace

        Selection.MoveLeft unit:=wdCharacter, Count:=1

        Selection.HomeKey unit:=wdLine

        Selection.EndKey unit:=wdLine, Extend:=wdExtend

        sumfont = Selection.Characters.Count

    Loop

    

    Selection.MoveRight unit:=wdCharacter, Count:=1, Extend:=wdMove

    Selection.TypeParagraph

    BarisAkhir = Selection.Information(wdFirstCharacterLineNumber)

    

    If BarisAkhir > 9 Then

        Selection.InsertBreak Type:=wdPageBreak

        Selection.HomeKey unit:=wdLine, Extend:=wdMove

    End If

    FName = Selection.Font.Name

    Selection.ParagraphFormat.TabStops.ClearAll

    Selection.TypeParagraph

    

    Select Case cboAkta.Value

        Case "AJB [Akta Jual Beli]"

            Call TTDTipe1

        

        Case "Tukar Menukar [Akta Tukar Menukar]"

            Call TTDTipe2

        

        Case "HIBAH [Akta Hibah]"

            Call TTDTipe1

        

        Case "APDP/Inbreng [Akta Pemasukan ke Dalam Perusahaan]"

            Call TTDTipe1

        

        Case "APHB [Akta Pembagian Hak Bersama]"

            Call TTDTipe3

        

        Case "APHT [Akta Pemberian Hak Tanggungan]"

            Call TTDTipe2

        

        Case "APHGB [Akta Pemberian HGB]"

            Call TTDTipe1

        

        Case "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

            Call TTDTipe4

        

    End Select

    Selection.HomeKey unit:=wdStory

    Selection.MoveDown unit:=wdLine, Count:=lnmulai

    Selection.HomeKey unit:=wdLine

    'Unload Me

End Sub



Private Sub txtAlamat_Change()

    If chkKop.Value = True Then

        cmdSave.Enabled = True

    End If

End Sub

Private Sub txtKota_Change()

    If chkKop.Value = True Then

        cmdSave.Enabled = False

    End If

End Sub

Private Sub txtNama_Change()

    If chkKop.Value = True Then

        cmdSave.Enabled = False

    End If

End Sub



Private Sub txtNoSK_Change()

If chkKop.Value = True Then

        cmdSave.Enabled = True

    End If

End Sub



Private Sub txtSalinanPPAT_Change()

    If Me.chkFooter.Value = True Then

        cmdSave.Enabled = True

    End If

    Me.txtAreaSalinan.Value = Me.txtSalinanPPAT.Value & Chr(13) & Chr(13) & Chr(13) _

            & Chr(13) & Chr(13) & txtNama.Value

End Sub

Private Sub txtSK_Change()

    If chkKop.Value = True Then

        cmdSave.Enabled = True

    End If

End Sub



Private Sub txtTelp_Change()

    If chkKop.Value = True Then

        cmdSave.Enabled = True

    End If

End Sub

Private Sub txtTglSK_Change()

    If chkKop.Value = True Then

        cmdSave.Enabled = True

    End If

End Sub

Private Sub UserForm_Activate()
    jmlFooter = 1
    jmlUpline = 1
    jmlDwLine = 1
    jmlNoHalNot = 1
    Call fixzoom
    On Error Resume Next
    
    nm = NormalTemplate.Variables("topde_Nama").Value
    kota = NormalTemplate.Variables("topde_Kota").Value
    sk = NormalTemplate.Variables("topde_SK").Value
    skno = NormalTemplate.Variables("topde_NoSK").Value
    tglsk = NormalTemplate.Variables("topde_TglSK").Value
    alamat = NormalTemplate.Variables("topde_Alamat").Value
    telp = NormalTemplate.Variables("topde_Telp").Value
    salinppat = NormalTemplate.Variables("topde_Salinan").Value
    
    If nm = "" Then nm = "Nama PPAT"
    If kota = "" Then kota = "Kota Kerja"
    If salinppat = "" Then salinppat = "Diberikan sebagai SALINAN yang sama bunyinya dan tanpa perubahan."
    
    Call FirstLayOut
End Sub

Private Sub UserForm_Initialize()

    If ActiveDocument.Paragraphs.Count < 10 Then

        Exit Sub

    End If

    Dim CPage, endpg, sumfont As Integer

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

    Selection.HomeKey unit:=wdStory

End Sub

