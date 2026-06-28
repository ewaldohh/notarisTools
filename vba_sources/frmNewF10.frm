Attribute VB_Name = "frmNewF10"
Attribute VB_Base = "0{80758A0F-1E31-459E-9847-4430D9B5150B}{7EFACB06-C572-408E-966E-7B6F523572E4}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Option Explicit
Dim xnj, xnw, xnh, xnt, xnb, xnl, xnr, xnfs, xnft, PaperWdt As String
Dim ParCount As Integer

Private Sub cmb_JenisKertas_Change()
    Select Case cmb_JenisKertas
        Case "A4 (Standard Akta)"
            txt_LebarKertas.Value = "21 Cm"
            txt_PanjangKertas.Value = "29.7 Cm"
            cmd_OK.Enabled = True
        Case "Letter/Quarto"
            txt_LebarKertas.Value = "21.59 Cm"
            txt_PanjangKertas.Value = "27.94 Cm"
        Case "Custom"
            txt_LebarKertas.Value = txt_LebarKertas.Value
            txt_PanjangKertas.Value = txt_PanjangKertas.Value
        End Select
End Sub
Private Sub cmb_Style_Change()
    Select Case cmb_Style
        Case "Pilih..."
            Call AutoPageSetup
            'cmd_OK.Enabled = False
            cmd_Simpan.Enabled = False
            If cmb_JenisKertas.Value = "A4 (Standard Akta)" Then
                cmd_OK.Enabled = True
            Else
                cmd_OK.Enabled = False
            End If
        Case "Standard Akta Notaris"
            cmb_JenisKertas.Value = "A4 (Standard Akta)"
            txt_MarginKiri.Value = Trim(Str(6)) + " Cm"
            txt_MarginKanan.Value = Trim(Str(1)) + " Cm"
            txt_MarginAtas.Value = Trim(Str(1.8)) + " Cm"
            txt_MarginBawah.Value = Trim(Str(2.2)) + " Cm"
            cmb_UkuranHuruf.Value = 12
            cmb_JenisHuruf.Value = "Courier New"
            cmd_OK.Enabled = True
            'cmd_Simpan.Enabled = True
        Case "Standard Akta PPAT"
            cmb_JenisKertas.Value = "A4 (Standard Akta)"
            txt_MarginKiri.Value = Trim(Str(5)) + " Cm"
            txt_MarginKanan.Value = Trim(Str(1)) + " Cm"
            txt_MarginAtas.Value = Trim(Str(1.8)) + " Cm"
            txt_MarginBawah.Value = Trim(Str(2.5)) + " Cm"
            cmb_UkuranHuruf.Value = 12
            cmb_JenisHuruf.Value = "Bookman Old Style"
            cmd_OK.Enabled = True
            'cmd_Simpan.Enabled = True
        Case "Style 1 - WP 52 -"
            cmb_JenisKertas.Value = "A4 (Standard Akta)"
            txt_MarginKiri.Value = Trim(Str(6.5)) + " Cm"
            txt_MarginKanan.Value = Trim(Str(1)) + " Cm"
            txt_MarginAtas.Value = Trim(Str(1.8)) + " Cm"
            txt_MarginBawah.Value = Trim(Str(2.2)) + " Cm"
            cmb_UkuranHuruf.Value = 12
            cmb_JenisHuruf.Value = "Courier New"
            cmd_OK.Enabled = True
        Case "Style 2 - WP 63 -"
            cmb_JenisKertas.Value = "A4 (Standard Akta)"
            txt_MarginKiri.Value = Trim(Str(5)) + " Cm"
            txt_MarginKanan.Value = Trim(Str(1)) + " Cm"
            txt_MarginAtas.Value = Trim(Str(1.8)) + " Cm"
            txt_MarginBawah.Value = Trim(Str(2.2)) + " Cm"
            cmb_UkuranHuruf.Value = 10
            cmb_JenisHuruf.Value = "Courier New"
            cmd_OK.Enabled = True
        End Select
End Sub
Private Sub cmd_Close_Click()
    Unload Me
End Sub
Private Sub cmd_Default_Click()
    cmd_OK.Enabled = True
    Dim nj, nw, nh, nt, nb, nl, nr, nfs, nft As String
    
    Open "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\setde" For Input As #1
    'Open GetWinPath & "\setde" For Input As #1
    Line Input #1, nj   ' Jenis Kertas
    Line Input #1, nw   ' Lebar Kertas
    Line Input #1, nh   ' Panjang Kertas
    Line Input #1, nt   ' Batas Atas
    Line Input #1, nb   ' Batas Bawah
    Line Input #1, nl   ' Batas Kiri
    Line Input #1, nr   ' Batas Kanan
    Line Input #1, nfs  ' Ukuran Huruf
    Line Input #1, nft  ' Jenis Huruf

    Close #1
    xnj = Mid(nj, 2, Len(nj) - 2)
    xnw = Val(Mid(nw, 2, Len(nw) - 2))
    xnh = Val(Mid(nh, 2, Len(nh) - 2))
    xnt = Val(Mid(nt, 2, Len(nt) - 2))
    xnb = Val(Mid(nb, 2, Len(nb) - 2))
    xnl = Val(Mid(nl, 2, Len(nl) - 2))
    xnr = Val(Mid(nr, 2, Len(nr) - 2))
    xnfs = Val(Mid(nfs, 2, Len(nfs) - 2))
    xnft = Mid(nft, 2, Len(nft) - 2)
    cmb_Style.Value = "Standard Akta Notaris"
    txt_LebarKertas.Value = xnw & " Cm"
    txt_PanjangKertas.Value = xnh & " Cm"
    txt_MarginAtas.Value = xnt & " Cm"
    txt_MarginBawah.Value = xnb & " Cm"
    txt_MarginKiri.Value = xnl & " Cm"
    txt_MarginKanan.Value = xnr & " Cm"
    cmb_UkuranHuruf.Value = xnfs
    cmb_JenisHuruf.Value = xnft
    cmb_JenisKertas.Value = "A4 (Standard Akta)"
End Sub
Private Sub cmd_OK_Click()
    Dim lbr2, Pjg2, aa, ab, ac, ad, tabx As Single
    Dim UkHuruf2 As Integer
    Dim JnsHuruf2 As String
    Options.ReplaceSelection = True
    Options.MeasurementUnit = wdCentimeters
    Options.AutoCreateNewDrawings = False
    frmNewF10.hide
    lbr2 = Val(Mid(txt_LebarKertas.Value, 1, Len(txt_LebarKertas.Value) - 3))
    Pjg2 = Val(Mid(txt_PanjangKertas.Value, 1, Len(txt_PanjangKertas.Value) - 3))
    aa = Mid(txt_MarginAtas.Value, 1, Len(txt_MarginAtas.Value) - 3)
    ab = Mid(txt_MarginBawah.Value, 1, Len(txt_MarginBawah.Value) - 3)
    If PaperWdt = 21.59 And ParCount > 5 Then
        ac = Val(Mid(txt_MarginKiri.Value, 1, Len(txt_MarginKiri.Value) - 3)) - 0.59
    Else
        ac = Mid(txt_MarginKiri.Value, 1, Len(txt_MarginKiri.Value) - 3)
    End If
    If Me.cmb_Style = "Style 1 - WP 52 -" Then
        ac = Mid(txt_MarginKiri.Value, 1, Len(txt_MarginKiri.Value) - 3)
    End If
    ad = Mid(txt_MarginKanan.Value, 1, Len(txt_MarginKanan.Value) - 3)
    UkHuruf2 = Val(cmb_UkuranHuruf.Value)
    JnsHuruf2 = cmb_JenisHuruf.Value
    
    Selection.WholeStory
    ActiveDocument.DefaultTabStop = CentimetersToPoints(0.8)
    tabx = lbr2 - Val(ac) - Val(ad)
    
    With ActiveDocument.PageSetup
        .LineNumbering.Active = False
        .Orientation = wdOrientPortrait
        .TopMargin = CentimetersToPoints(aa)
        .BottomMargin = CentimetersToPoints(ab)
        .LeftMargin = CentimetersToPoints(ac)
        .RightMargin = CentimetersToPoints(ad)
        .Gutter = InchesToPoints(0)
        .HeaderDistance = InchesToPoints(0.5)
        .FooterDistance = InchesToPoints(0.5)
        .PageWidth = CentimetersToPoints(lbr2)
        .PageHeight = CentimetersToPoints(Pjg2)
        .FirstPageTray = 294
        .OtherPagesTray = 294
        .SectionStart = wdSectionNewPage
        .OddAndEvenPagesHeaderFooter = False
        .DifferentFirstPageHeaderFooter = False
        .VerticalAlignment = wdAlignVerticalTop
        .SuppressEndnotes = False
        .MirrorMargins = False
        .TwoPagesOnOne = False
        .GutterPos = wdGutterPosLeft
    End With
    Selection.WholeStory
    Selection.Font.Size = UkHuruf2
    Selection.Font.Name = cmb_JenisHuruf.Value
    Selection.Font.Spacing = 0
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfter = 0
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceExactly

        If cmb_Style.Value = "Standard Akta PPAT" Then
            .LineSpacing = 22
        Else
            .LineSpacing = 24
        End If
        .WidowControl = False
        .CharacterUnitLeftIndent = PixelsToPoints(0)
        .CharacterUnitRightIndent = PixelsToPoints(0)
        .CharacterUnitFirstLineIndent = PixelsToPoints(0)
        .RightIndent = PixelsToPoints(0)
        .LineUnitBefore = PixelsToPoints(0)
        .LineUnitAfter = PixelsToPoints(0)
        .KeepWithNext = False
    End With
    Selection.WholeStory
    Selection.HomeKey unit:=wdStory
    ActiveWindow.ActivePane.View.Type = wdPrintView
    ActiveWindow.ActivePane.View.Zoom.Percentage = 100
    Call CekPerataan
    If chk_Tabulasi.Value = True Then
        With ActiveDocument.Paragraphs.TabStops
            ActiveDocument.Paragraphs.TabStops.ClearAll
            With ActiveDocument.Paragraphs.TabStops
                .Add Position:=CentimetersToPoints(0.8), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(1.6), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(2.4), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(3.2), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(4), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(4.7), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(5.4), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(6.1), Alignment:=wdAlignTabLeft
                .Add Position:=CentimetersToPoints(6.8), Alignment:=wdAlignTabLeft
            End With
        End With
    End If
    ActiveDocument.Range.ListFormat.ConvertNumbersToText
    Call HapusSemuaBrsKosong
    If chk_HapusHalaman.Value = True Then
        Call hapus_hal
    End If
    Unload Me
End Sub
Private Sub cmd_Simpan_Click()
    Call SimpanSetting
End Sub

Private Sub Frame4_Click()

End Sub

Private Sub scr_LebarKertas_Change()
    Dim na, xNilLbr As String
    
    na = (scr_LebarKertas.Value / 100)
    xNilLbr = Mid(Str(na), 2, 5)
    txt_LebarKertas.Value = xNilLbr + " Cm"
    
    If xNilLbr = 21.59 Then
        cmb_JenisKertas.Value = "Letter/Quarto"
    
    ElseIf xNilLbr = 21 Then
        cmb_JenisKertas.Value = "A4 (Standard Akta)"
    
    Else
        cmb_JenisKertas.Value = "Custom Size"
    End If
End Sub
Private Sub scr_PanjangKertas_Change()
    Dim nf As Single
    Dim xNilPjg As String
    nf = (scr_PanjangKertas.Value / 100)
    xNilPjg = Mid(Str(nf), 2, 5)
    txt_PanjangKertas.Value = xNilPjg + " Cm"
    
    If xNilPjg = 27.94 Then
        cmb_JenisKertas.Value = "Letter/Quarto"
    
    ElseIf xNilPjg = 29.7 Then
        cmb_JenisKertas.Value = "A4 (Standard Akta)"
    Else
        cmb_JenisKertas.Value = "Custom Size"
    End If
    'cmb_JenisKertas.Value = "Custom"
End Sub
Private Sub scr_MarginAtas_Change()
    Dim nb As Single
    Dim xNilMrgAtas As String
    nb = scr_MarginAtas.Value / 100
    xNilMrgAtas = Mid(Str(nb), 2, 4)
    txt_MarginAtas.Value = Val(xNilMrgAtas) & " Cm"
End Sub
Private Sub scr_MarginBawah_Change()
    Dim nc As Single
    Dim xNilMrgBawah As String
    nc = scr_MarginBawah.Value / 100
    xNilMrgBawah = Mid(Str(nc), 2, 4)
    txt_MarginBawah.Value = Val(xNilMrgBawah) & " Cm"
End Sub
Private Sub scr_MarginKanan_Change()
    Dim ne As Single
    Dim xNilMrgKanan As String
    ne = scr_MarginKanan.Value / 100
    xNilMrgKanan = Mid(Str(ne), 2, 4)
    txt_MarginKanan.Value = Val(xNilMrgKanan) & " Cm"
End Sub
Private Sub scr_MarginKiri_Change()
    Dim nd As Single
    Dim xNilMrgKiri As String
    
    nd = scr_MarginKiri.Value / 100
    xNilMrgKiri = Mid(Str(nd), 2, 4)
    txt_MarginKiri.Value = Val(xNilMrgKiri) & " Cm"
End Sub
Private Sub txt_LebarKertas_Change()
    scr_LebarKertas.Value = -(Val(txt_LebarKertas.Value) * 100)
End Sub
Private Sub txt_MarginAtas_Change()
    scr_MarginAtas.Value = -(Val(txt_MarginAtas.Value) * 100)
    If txt_MarginAtas.Value = xnt & " Cm" Then
        cmd_Simpan.Enabled = False
    Else
        cmd_Simpan.Enabled = True
    End If
End Sub
Private Sub txt_MarginBawah_Change()
    scr_MarginBawah.Value = -(Val(txt_MarginBawah.Value) * 100)
        
    If txt_MarginBawah.Value = xnb & " Cm" Then
        cmd_Simpan.Enabled = False
    Else
        cmd_Simpan.Enabled = True
    End If
End Sub
Private Sub txt_MarginKanan_Change()
    scr_MarginKanan.Value = -(Val(txt_MarginKanan.Value) * 100)
    
    If txt_MarginKanan.Value = xnr & " Cm" Then
        cmd_Simpan.Enabled = False
    Else
        cmd_Simpan.Enabled = True
    End If
    
    If txt_MarginKanan.Value = 1 & " Cm" Then
        cmb_Style.Value = "Standard Akta Notaris"
    Else
        cmb_Style.Value = "Custom Style"
    End If
End Sub
Private Sub txt_MarginKiri_Change()
    scr_MarginKiri.Value = -(Val(txt_MarginKiri.Value) * 100)
    
    If txt_MarginKiri.Value = xnl & " Cm" Then
        cmd_Simpan.Enabled = False
    Else
        cmd_Simpan.Enabled = True
    End If
    If txt_MarginKiri.Value = 6 & " Cm" Then
        cmb_Style.Value = "Standard Akta Notaris"
    Else
        cmb_Style.Value = "Custom Style"
    End If
End Sub
Private Sub txt_PanjangKertas_Change()
    On Error GoTo errMsg
    scr_PanjangKertas.Value = -(Val(txt_PanjangKertas.Value) * 100)

    Exit Sub
errMsg:
        MsgBox ("Format dokumen tidak sesuai,  Solusinya  :" & Chr(13) & Chr(13) & _
                "1. Rubah ukuran kertas mejadi A4, Save" & Chr(10) & Chr(13) & _
                "2. Buka kembali file, Re-Format menggunakan Menu Format Akta "), vbInformation, "Error Formating"
End Sub

Private Sub UserForm_Activate()
Dim filee As String
filee = "C:\winhub\erhub\sxtrgmv\rulevg\enback\en_scr\adrsxv"
On Error GoTo flasu
SetAttr filee, vbNormal
If Len(Dir$(filee)) <> 0 Then
    Dim nj, nw, nh, nt, nb, nl, nr, nfs, nft, FNameDefa As String
    Dim SFDefa As Integer
    Call fixzoom
    Call suruak
    SetAttr filee, vbHidden Or vbReadOnly
    On Error Resume Next 'GoTo errMsg
    FNameDefa = Selection.Font.Name
    SFDefa = Selection.Font.Size
    chk_HapusHalaman.Value = True
    chk_Tabulasi.Value = False
    cmb_UkuranHuruf.Value = SFDefa
    cmb_JenisHuruf.Value = FNameDefa
    ParCount = ActiveDocument.Paragraphs.Count
    cmd_Simpan.Enabled = False
    Call AutoPageSetup
    Dim mTandaKoma As Integer
    mTandaKoma = InStr(1, Me.txt_MarginAtas, ",", vbTextCompare)
    If mTandaKoma <> 0 Then
        MsgBox "Format penomoran pada komputer tidak sesuai." & Chr(13) & Chr(13) & _
                "Pilih panah kecil pada Setting, Regional Setting" & Chr(13) & _
                "Ubah format regional setting pada komputer dengan : " & Chr(13) & _
                "English (United States)", vbInformation
        Unload Me
        Exit Sub

    End If

    If cmb_JenisKertas.Value <> "A4 (Standard Akta)" Then
        MsgBox ("Dokumen belum terformat dalam Standard Akta !" & Chr(13) & Chr(13) & _
                "Pilih Format Akta, pilih Standard Aktanya " & Chr(13) & _
                "atau klick tombol Default, Apply !"), vbInformation, "Format Error"
        cmb_Style.Value = "Pilih..."
        cmb_Style.SetFocus
    Else
        If txt_MarginKanan.Value = 1 & " Cm" _
            And txt_MarginKiri = 6 & " Cm" _
            And txt_MarginAtas.Value = 1.8 & " Cm" _
            And txt_MarginBawah.Value = 2.2 & " Cm" Then
            
            cmb_Style.Value = "Standard Akta Notaris"
        Else
            cmb_Style.Value = "Pilih..."
            cmb_Style.SetFocus
        End If
    End If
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

'errMsg:
'        MsgBox ("Format dokumen tidak sesuai,  Solusinya  :" & Chr(13) & Chr(13) & _
'                "1. Re-Format menggunakan menu Format Akta" & Chr(10) & Chr(13) & _
'                "2. Copy paste ketikan ke New File, Save" & Chr(10) & Chr(13) & _
'                "3. Hilangkan/Pindahkan dulu semua bentuk Tabel"), vbInformation, "Error Formating"
    'MsgBox "Error, dokumen tidak sesuai!  Copy paste ketikan ke new file, atau re-format konfigurasi margin, atau ", vbOKOnly, "New File"
        'Unload Me
End Sub
Sub AutoPageSetup()
    Dim PaperHeg, lms, rms, ntm, nbm As Long
    On Error GoTo emer
    lms = Round(PointsToCentimeters(ActiveDocument.PageSetup.LeftMargin), 2)
    rms = Round(PointsToCentimeters(ActiveDocument.PageSetup.RightMargin), 2)
    ntm = Round(PointsToCentimeters(ActiveDocument.PageSetup.TopMargin), 2)
    nbm = Round(PointsToCentimeters(ActiveDocument.PageSetup.BottomMargin), 2)
    PaperWdt = Round(PointsToCentimeters(ActiveDocument.PageSetup.PageWidth), 2)
    PaperHeg = Round(PointsToCentimeters(ActiveDocument.PageSetup.PageHeight), 2)
    txt_LebarKertas.Value = PaperWdt & " Cm"
    txt_PanjangKertas.Value = PaperHeg & " Cm"
    txt_MarginAtas.Value = ntm & " Cm"
    txt_MarginBawah.Value = nbm & " Cm"
    txt_MarginKiri.Value = lms & " Cm"
    txt_MarginKanan.Value = rms & " Cm"
    scr_LebarKertas.Value = -(PaperWdt * 100)
    scr_PanjangKertas.Value = -(PaperHeg * 100)
    scr_MarginAtas.Value = -(ntm * 100)
    scr_MarginBawah.Value = -(nbm * 100)
    scr_MarginKiri.Value = -(lms * 100)
    scr_MarginKanan.Value = -(rms * 100)
emer:
    Exit Sub

End Sub
Sub fixzoom()
    With ActiveWindow.View
    .Type = wdPrintView
    .Zoom = 120
    End With
End Sub


Private Sub UserForm_Initialize()
    Dim JmlJnsFont, i As Integer
    JmlJnsFont = Application.FontNames.Count
    For i = 1 To JmlJnsFont - 1
        cmb_JenisHuruf.AddItem Application.FontNames.Item(i)
    Next i
    cmb_JenisHuruf.AddItem "Default"
    cmb_UkuranHuruf.AddItem "10"
    cmb_UkuranHuruf.AddItem "10.5"
    cmb_UkuranHuruf.AddItem "11"
    cmb_UkuranHuruf.AddItem "11.5"
    cmb_UkuranHuruf.AddItem "12"
    cmb_UkuranHuruf.AddItem "12.5"
    cmb_UkuranHuruf.AddItem "13"
    cmb_UkuranHuruf.AddItem "13.5"
    cmb_UkuranHuruf.AddItem "14"
    cmb_UkuranHuruf.AddItem "14.5"
    cmb_UkuranHuruf.AddItem "15"
    cmb_UkuranHuruf.AddItem "16"
    cmb_UkuranHuruf.AddItem "17"
    cmb_UkuranHuruf.AddItem "18"
    cmb_UkuranHuruf.AddItem "19"
    cmb_UkuranHuruf.AddItem "20"
    cmb_UkuranHuruf.AddItem "21"
    cmb_UkuranHuruf.AddItem "22"
    cmb_UkuranHuruf.AddItem "23"
    cmb_UkuranHuruf.AddItem "24"
    cmb_UkuranHuruf.AddItem "25"
    cmb_UkuranHuruf.ListIndex = 4
    Dim mPWidth, mPHeight As String
    mPWidth = PointsToCentimeters(ActiveDocument.PageSetup.PageWidth)
    mPHeight = PointsToCentimeters(ActiveDocument.PageSetup.PageHeight)
    cmb_JenisKertas.AddItem "A4 (Standard Akta)"
    cmb_JenisKertas.AddItem "Letter/Quarto"
    cmb_JenisKertas.AddItem "Custom Size"
    If Left(mPWidth, 5) = "21.00" And Left(mPHeight, 4) = "29.7" Then
        cmb_JenisKertas.ListIndex = 0
    ElseIf Left(mPWidth, 5) = "21.59" And Left(mPHeight, 5) = "27.94" Then
        cmb_JenisKertas.ListIndex = 1
    Else
        cmb_JenisKertas.ListIndex = 2
    End If
    cmb_Style.AddItem "Pilih..."
    cmb_Style.AddItem "Standard Akta Notaris"
    cmb_Style.AddItem "Standard Akta PPAT"
    cmb_Style.AddItem "Style 1 - WP 52 -"
    cmb_Style.AddItem "Style 2 - WP 63 -"
    cmb_Style.AddItem "Custom Style"
    cmb_Style.ListIndex = 0
End Sub
Sub SimpanSetting()
    Dim simpan, Atten As String
    Dim xnj2, xnw2, xnh2, xnt2, xnb2, xnl2, xnr2, xnfs2, xnft2 As String
    simpan = MsgBox("Format Akta akan berubah, Ingin Disimpan?", vbYesNo, "Simpan Setting")
    If simpan = vbNo Then
       Exit Sub
    Else
        If txt_MarginAtas.Value < "1" Then
        MsgBox ("Batas atas terlalu kecil"), vbOKOnly
        cmd_Simpan.Enabled = False
        cmd_OK.Enabled = False
        Exit Sub
        End If
    End If
        xnj2 = cmb_JenisKertas.Value
        xnw2 = Mid(txt_LebarKertas.Value, 1, Len(txt_LebarKertas.Value) - 3)
        xnh2 = Mid(txt_PanjangKertas.Value, 1, Len(txt_PanjangKertas.Value) - 3)
        xnt2 = Mid(txt_MarginAtas.Value, 1, Len(txt_MarginAtas.Value) - 3)
        xnb2 = Mid(txt_MarginBawah.Value, 1, Len(txt_MarginBawah.Value) - 3)
        xnl2 = Mid(txt_MarginKiri.Value, 1, Len(txt_MarginKiri.Value) - 3)
        xnr2 = Mid(txt_MarginKanan.Value, 1, Len(txt_MarginKanan.Value) - 3)
        xnfs2 = cmb_UkuranHuruf.Value
        xnft2 = cmb_JenisHuruf.Value
        If cmb_JenisKertas.Value <> "A4 (Standard Akta)" Then
            Atten = MsgBox("Ukuran kertas bukan standard Akta. Yakin disimpan?", vbYesNo, "Perhatian!")
            If Atten = vbNo Then
                Exit Sub
            End If
        End If
    
    SetAttr "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\setde", vbNormal
    Open "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\setde" For Output As #1
    
    'SetAttr GetWinPath & "\setde", vbNormal
    'Open GetWinPath & "\setde" For Output As #1
    Write #1, xnj2
    Write #1, xnw2
    Write #1, xnh2
    Write #1, xnt2
    Write #1, xnb2
    Write #1, xnl2
    Write #1, xnr2
    Write #1, xnfs2
    Write #1, xnft2
    Close #1
    
    SetAttr "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\setde", vbReadOnly Or vbHidden
    'SetAttr GetWinPath & "\setde", vbReadOnly Or vbHidden
    MsgBox "Telah Disimpan, Untuk Memanggil Settingan Klick Default ", , "Simpan Setting"
    cmd_Simpan.Enabled = False
End Sub
Sub CekPerataan()
    Dim realpage, Page, Line, endpage As Integer
    realpage = Selection.Information(wdNumberOfPagesInDocument)
    Page = Selection.Information(wdActiveEndPageNumber)
    Line = Selection.Information(wdFirstCharacterLineNumber) - 1
    Selection.EndKey unit:=wdStory
    Selection.InsertBreak Type:=wdPageBreak
    endpage = Selection.Information(wdNumberOfPagesInDocument)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=Page
    Selection.Find.ClearFormatting
    Selection.MoveDown unit:=wdLine, Count:=Line
ulang:
    Call RataJustify
    Call FixIndent
    If Selection.Information(wdActiveEndPageNumber) < endpage Then
        GoTo ulang
    End If
    Selection.EndKey unit:=wdStory
    Selection.TypeBackspace
    Selection.HomeKey unit:=wdStory
    Selection.MoveDown unit:=wdLine, Count:=Line
    Selection.HomeKey unit:=wdLine
End Sub
Sub hapus_hal()
Selection.HomeKey unit:=wdStory
With ActiveDocument.Sections(1)
    .Footers(wdHeaderFooterEvenPages).Range.Delete
    .Headers(wdHeaderFooterEvenPages).Range.Delete
    .Footers(wdHeaderFooterPrimary).Range.Delete
    .Headers(wdHeaderFooterPrimary).Range.Delete
End With
End Sub
Sub RataJustify()
    If Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter Then
    Else
        If Selection.ParagraphFormat.Alignment <> wdAlignParagraphJustify Then
            Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
        End If
    End If
End Sub
Sub HapusBrsKosong()
    Dim sumfont As Integer
    Selection.HomeKey unit:=wdLine
    Selection.EndKey unit:=wdLine, Extend:=wdExtend
    sumfont = Selection.Characters.Count
    If sumfont <= 2 Then
       Selection.TypeBackspace
    Else
       Selection.MoveLeft unit:=wdCharacter, Count:=1
       Selection.MoveDown unit:=wdLine, Count:=1
    End If
End Sub
Sub HapusSemuaBrsKosong()
    Dim ok As String
    Dim realpage, Page, Line, JmlBrs, endpage As Integer
    'ok = MsgBox("Hapus baris kosong di seluruh halaman ?", vbOKCancel, "Hapus Baris")
    'If ok = vbCancel Then
    '    Exit Sub
    'End If
    realpage = Selection.Information(wdNumberOfPagesInDocument)
    Page = Selection.Information(wdActiveEndPageNumber)
    Line = Selection.Information(wdFirstCharacterLineNumber) - 1
    Selection.EndKey unit:=wdStory
    Selection.InsertBreak Type:=wdPageBreak
    endpage = Selection.Information(wdNumberOfPagesInDocument)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=2
    Selection.Find.ClearFormatting
    Selection.MoveUp unit:=wdLine, Count:=1
    JmlBrs = Selection.Information(wdFirstCharacterLineNumber)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=Page
    Selection.Find.ClearFormatting
    Selection.MoveDown unit:=wdLine, Count:=Line
ulang2:
    Call HapusBrsKosong
    If Selection.Information(wdActiveEndPageNumber) < Selection.Information(wdNumberOfPagesInDocument) Then
        GoTo ulang2
    End If
    Selection.EndKey unit:=wdStory
    Selection.TypeBackspace
    Selection.HomeKey unit:=wdStory
    Selection.MoveDown unit:=wdLine, Count:=Line
    Selection.HomeKey unit:=wdLine
End Sub
Sub FixIndent()
    Dim akirhal As Integer
    Dim empti, empti2 As String
    Dim Lindt, LftIndent, FrstLineIndent As Single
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
                LftIndent = Selection.ParagraphFormat.LeftIndent
                Selection.HomeKey unit:=wdLine, Extend:=wdExtend
                Selection.Delete
                If empti2 = "(" Then
                    Selection.HomeKey unit:=wdLine
                    Selection.Delete
                End If
                Selection.ParagraphFormat.LeftIndent = LftIndent
                Selection.ParagraphFormat.FirstLineIndent = -(LftIndent - Lindt)
                Selection.HomeKey unit:=wdLine
                FrstLineIndent = Selection.ParagraphFormat.FirstLineIndent
                If FrstLineIndent > 0 Then
                    Selection.ParagraphFormat.FirstLineIndent = 0
                    Selection.ParagraphFormat.LeftIndent = FrstLineIndent
                    Selection.MoveDown unit:=wdLine, Count:=1
                Else
                    Selection.MoveDown unit:=wdLine, Count:=1
                End If
            End If
        Else
            Selection.HomeKey unit:=wdLine
            FrstLineIndent = Selection.ParagraphFormat.FirstLineIndent
            If FrstLineIndent > 0 Then
               Selection.ParagraphFormat.FirstLineIndent = 0
               Selection.ParagraphFormat.LeftIndent = FrstLineIndent
               Selection.MoveDown unit:=wdLine, Count:=1
            Else
               Selection.MoveDown unit:=wdLine, Count:=1
            End If
        End If
End Sub
