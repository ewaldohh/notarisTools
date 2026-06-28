Attribute VB_Name = "mdlNewLine"
Option Explicit
Public mNmPPAT, FNameTT As String
Dim mPage, SLn As Integer
Dim pw, lm, rm, tabx As Single

'Sub waiting()
'Application.ScreenUpdating = False
'End Sub
Sub NewAllHorizontalLine()
    Dim CPage, CLine, SumPage, SumLine As Integer
    CPage = Selection.Information(wdActiveEndPageNumber)
    CLine = Selection.Information(wdFirstCharacterLineNumber) - 1
    Selection.WholeStory
    Selection.ParagraphFormat.KeepWithNext = True
    Selection.EndKey unit:=wdStory
    Selection.InsertBreak Type:=wdPageBreak
    SumPage = Selection.Information(wdNumberOfPagesInDocument)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=2
    Selection.Find.ClearFormatting
    Selection.Find.Execute Replace:=wdReplaceAll
    Selection.MoveUp unit:=wdLine, Count:=1
    SumLine = Selection.Information(wdFirstCharacterLineNumber)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=CPage
    Selection.Find.ClearFormatting
    Selection.MoveDown unit:=wdLine, Count:=CLine
puter:
    If Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter Then
        Call GarisCenter
    Else
        If Selection.ParagraphFormat.Alignment <> wdAlignParagraphJustify Then
            Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
        End If
        Call GarisHorizontal
    End If
    Selection.MoveUp unit:=wdLine, Count:=2
    Selection.MoveDown unit:=wdLine, Count:=2
    Selection.HomeKey unit:=wdLine
    If Selection.Information(wdActiveEndPageNumber) < SumPage Then
        GoTo puter
    End If
    Selection.EndKey unit:=wdStory
puter2:
    If Selection.Information(wdFirstCharacterColumnNumber) <= 2 Then
        Selection.TypeBackspace
        GoTo puter2
    End If
    Selection.TypeParagraph
    With Selection.ParagraphFormat
        .LeftIndent = InchesToPoints(0)
        .FirstLineIndent = InchesToPoints(0)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    Selection.HomeKey unit:=wdStory
    Selection.MoveDown unit:=wdLine, Count:=CLine
    Selection.HomeKey unit:=wdLine
End Sub
Sub GarisCenter()                                                           '*****  Awal Sub GarisCenter()
    Dim cekpostab As Single                                                 '*****  Membuat variabel bernilai Single
    Dim FName, CekChar1, CekChr2 As String                                  '*****  Membuat variabel bernilai String                                                                           '********************************************************
    pw = ActiveDocument.PageSetup.PageWidth                                 '*****  Memberi nilai var pw = Nilai lebar kertas pada dokument aktif
    lm = ActiveDocument.PageSetup.LeftMargin                                '*****  Memberi nilai var lm = Nilai margin kiri pada dokument aktif
    rm = ActiveDocument.PageSetup.RightMargin                               '*****  Memberi nilai var rm = nilai margin kanan dokument aktif
    tabx = (pw - rm - lm) + 3                                               '*****  Memberi nilai var tabx = (nilai lebar kertas - margin kanan - margin kiri) + 3                                                                          '********************************************************
    Selection.EndKey unit:=wdLine                                           '*****  Pindahkan posisi kursor pada akhir baris
    FName = Selection.Font.Name                                             '*****  Memberi nilai var FName = Nama huruf
    If Selection.ParagraphFormat.Alignment <> wdAlignParagraphCenter _
        And Selection.Information(wdFirstCharacterColumnNumber) >= 3 Then   '*****  Membuat kondisi, Jika paragraf tidak center,                                                                        '*****  dan posisi kursor lebih dari sama dengan 3 karakter, maka :
        Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter        '*****  Jadikan paragraf menjadi center
    End If                                                                  '********************************************************
    If Selection.Information(wdFirstCharacterColumnNumber) <= 3 Then        '*****  Buat kondisi : Jika jumlah karakter kurang dari 3, maka :
        GoTo EndGarisCenter                                                 '*****  Kerjakan routine "EndGarisCenter"
    End If                                                                  '********************************************************
    cekpostab = PointsToCentimeters(Selection.Information _
                (wdHorizontalPositionRelativeToTextBoundary))               '*****  Memberi nilai var cekpostab = posisi kursor berdasarkan jarak area kerja
    Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend        '*****  Seleksi 1 karakter ke arah kiri kursor
    CekChar1 = Selection.Characters(1).Text                                 '*****  Memberi nilai var CekChar1 = Nilai karakter hasil seleksi
    If CekChar1 = Chr(9) And Int(cekpostab) = Int(PointsToCentimeters(tabx)) Then
        GoTo EndGarisCenter
    End If
CekEnter:
    Selection.MoveRight unit:=wdCharacter, Count:=1, Extend:=wdExtend
    CekChr2 = Selection.Characters(1).Text
    If CekChr2 = Chr(13) Then
        Call CreateCenterLine
        GoTo EndGarisCenter
    End If
    Selection.MoveLeft unit:=wdCharacter, Count:=2, Extend:=wdMove
    Selection.EndKey unit:=wdLine, Extend:=wdMove
    Selection.TypeParagraph
    Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
    Selection.EndKey unit:=wdLine, Extend:=wdMove
    GoTo CekEnter
    Exit Sub
EndGarisCenter:
    Selection.MoveDown unit:=wdLine, Count:=1
    Selection.HomeKey unit:=wdLine
Exit Sub
End Sub
Sub CreateCenterLine()                                                      '*******  Awal Sub CreateCenterLine()                                                                       '**************************************************
    Dim JmlSpace1, JmlSpace2, col1, PosCurLine, PosCurPage, _
        JmlDash, col2, JmlGarisTengah, _
        jmlkata, i As Integer                                               'Membuat variabel dengan nilai Integer
    Dim cekcar2, CekChrSpasi, cekchr3, DashStr, CekChr As String            'Membuat variabel dengan nilai String
    Dim cekposisi2 As Single                                                'Membuat variabel dengan nilai Single
    pw = ActiveDocument.PageSetup.PageWidth
    lm = ActiveDocument.PageSetup.LeftMargin
    rm = ActiveDocument.PageSetup.RightMargin
    tabx = (pw - rm - lm) + 3
    Selection.HomeKey unit:=wdLine
    JmlSpace1 = 0
RemoveSpace1:
    Selection.MoveRight unit:=wdCharacter, Count:=1, Extend:=wdExtend
    cekcar2 = Selection.Characters(1).Text
    If cekcar2 = " " Or cekcar2 = Chr(9) Or cekcar2 = "-" Then
        Selection.MoveRight unit:=wdCharacter, Count:=1, Extend:=wdMove
        JmlSpace1 = JmlSpace1 + 1
        GoTo RemoveSpace1
    End If
    If JmlSpace1 > 0 Then
        Selection.HomeKey unit:=wdLine, Extend:=wdMove
        For i = 1 To JmlSpace1
            Selection.Delete
        Next
    End If
    Selection.EndKey unit:=wdLine
    JmlSpace2 = 0
RemoveSpace2:
    Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
    cekcar2 = Selection.Characters(1).Text
    If cekcar2 = " " Or cekcar2 = Chr(9) Or cekcar2 = "-" Then
        JmlSpace2 = JmlSpace2 + 1
        GoTo RemoveSpace2
    End If
    If JmlSpace2 > 0 Then
        Selection.EndKey unit:=wdLine, Extend:=wdMove
        For i = 1 To JmlSpace2
            Selection.TypeBackspace
        Next
    End If
    Selection.HomeKey unit:=wdLine, Extend:=wdMove
    Selection.MoveRight unit:=wdCharacter, Extend:=wdExtend
    CekChrSpasi = Selection.Characters(1).Text
    If CekChrSpasi <> " " Then
        Selection.MoveLeft unit:=wdCharacter, Extend:=wdMove
        Selection.TypeText Text:=" "
    End If
    Selection.EndKey unit:=wdLine
    Selection.TypeText Text:=" "
    col1 = Selection.Information(wdFirstCharacterColumnNumber)
    PosCurLine = Selection.Information(wdFirstCharacterLineNumber)
    PosCurPage = Selection.Information(wdActiveEndPageNumber)
    Selection.Font.Bold = False
    JmlDash = 0
    Do While Selection.Information(wdFirstCharacterColumnNumber) > 2 And JmlDash < 200
        Selection.TypeText Text:="-"
        JmlDash = JmlDash + 1
    Loop
    Selection.TypeBackspace
    Selection.ParagraphFormat.TabStops.Add Position:=tabx, Alignment:=wdAlignTabLeft, _
    Leader:=wdTabLeaderDashes
    col2 = Selection.Information(wdFirstCharacterColumnNumber)
    Selection.MoveLeft unit:=wdWord, Count:=1, Extend:=wdExtend
    cekchr3 = Selection.Words(1).Text
    cekchr3 = Replace(cekchr3, "-", "")
    If cekchr3 = "" Then
        Selection.Delete
    End If
    Selection.Font.Bold = False
    Selection.TypeText (Chr(9))
    Selection.HomeKey unit:=wdLine
    JmlGarisTengah = Int((col2 - col1) / 2)
    DashStr = String(JmlGarisTengah, "-")
    Selection.Font.Bold = False
    Selection.TypeText DashStr
    Selection.EndKey unit:=wdLine
    cekposisi2 = PointsToCentimeters(Selection.Information(wdHorizontalPositionRelativeToTextBoundary))
    If Int(cekposisi2) > Int(PointsToCentimeters(tabx)) Then
        Selection.MoveLeft unit:=wdWord, Count:=1, Extend:=wdMove
        Selection.HomeKey unit:=wdLine, Extend:=wdExtend
        jmlkata = Selection.Words.Count
        Selection.MoveRight unit:=wdWord, Count:=1, Extend:=wdMove
        For i = 1 To jmlkata - 1
            Selection.MoveLeft unit:=wdWord, Count:=1, Extend:=wdExtend
            CekChr = Selection.Words(1).Text
            If CekChr = Chr(9) Then Selection.TypeText " "
            Selection.MoveLeft unit:=wdWord, Count:=1, Extend:=wdMove
        Next i
    End If
    Selection.EndKey unit:=wdLine
End Sub
Sub RemoveCenterLine()
    Dim tabChar, tabcek As String
    Dim tab2 As Single
    pw = ActiveDocument.PageSetup.PageWidth
    lm = ActiveDocument.PageSetup.LeftMargin
    rm = ActiveDocument.PageSetup.RightMargin
    tabx = (pw - rm - lm) + 3
    Selection.HomeKey unit:=wdLine
    Selection.MoveRight unit:=wdWord, Count:=1, Extend:=wdExtend
    tabChar = Selection.Characters(1).Text
    If tabChar = "-" Then
        Selection.Delete unit:=wdWord
    End If
    Selection.EndKey unit:=wdLine
    tab2 = Selection.Information(wdHorizontalPositionRelativeToTextBoundary)
    Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
    tabcek = Selection.Characters(1).Text
    If tabcek = Chr(9) Then
        Selection.Delete
    End If
    Selection.ParagraphFormat.TabStops(tabx).Clear
    Selection.MoveDown unit:=wdLine, Count:=1
    Selection.HomeKey unit:=wdLine
End Sub
Sub F3Line()
    Selection.EndKey unit:=wdLine
    If Selection.Information(wdFirstCharacterColumnNumber) <= 3 Then
        Selection.MoveDown unit:=wdLine, Count:=1
        Selection.HomeKey unit:=wdLine
        Exit Sub
    End If
    If Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter Then
        Call GarisCenter
    Else
        If Selection.ParagraphFormat.Alignment <> wdAlignParagraphJustify Then
            Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
        End If
        Call GarisHorizontal
    End If
End Sub
Sub GarisHorizontal()
    Dim cekpostab, FirstIndent, LftIndent, xFirstIndent, xLftIndent, clmchr, LfIndent As Single
    Dim CekChar1, CekChr2 As String
    Dim prg1st As Variant
    pw = ActiveDocument.PageSetup.PageWidth
    lm = ActiveDocument.PageSetup.LeftMargin
    rm = ActiveDocument.PageSetup.RightMargin
    tabx = (pw - rm - lm) + 3
    Selection.EndKey unit:=wdLine               'Pengecekan akhir baris
    If Selection.Information(wdFirstCharacterColumnNumber) <= 3 Then        'Jika kondisi jumlah karakter dalam 1
        Selection.MoveDown unit:=wdLine, Count:=1                           'baris <= 3 karakter
        Selection.HomeKey unit:=wdLine                                      'maka kursor akan turun, keluar Sub
        Exit Sub
    End If
    cekpostab = PointsToCentimeters(Selection.Information(wdHorizontalPositionRelativeToTextBoundary))
    Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
    CekChar1 = Selection.Characters(1).Text
    If CekChar1 = Chr(9) And Int(cekpostab) = Int(PointsToCentimeters(tabx)) Then
        Selection.MoveDown unit:=wdLine, Count:=1
        Selection.HomeKey unit:=wdLine
        Exit Sub
    End If
    Selection.HomeKey unit:=wdLine
    FirstIndent = PointsToCentimeters(Selection.ParagraphFormat.FirstLineIndent)    'Posisi FirstLine Indent baris pertama
    LftIndent = PointsToCentimeters(Selection.ParagraphFormat.LeftIndent)           'Posisi Left Indent baris kedua
    Selection.MoveDown unit:=wdLine, Count:=1
    Selection.HomeKey unit:=wdLine
    xFirstIndent = PointsToCentimeters(Selection.ParagraphFormat.FirstLineIndent)
    xLftIndent = PointsToCentimeters(Selection.ParagraphFormat.LeftIndent)
    Selection.MoveUp unit:=wdLine, Count:=1
    Selection.HomeKey unit:=wdLine
    Dim HangingPos, CursorPos As Single
    Selection.EndKey unit:=wdLine
    Selection.MoveRight unit:=wdCharacter, Count:=1, Extend:=wdExtend
    CekChr2 = Selection.Characters(1).Text
    If CekChr2 = Chr(13) Then
        If LftIndent > FirstIndent And FirstIndent <> 0 Then
ulangPos:
            Selection.EndKey unit:=wdLine
            HangingPos = PointsToCentimeters(Selection.ParagraphFormat.LeftIndent)
            CursorPos = PointsToCentimeters(Selection.Information(wdHorizontalPositionRelativeToTextBoundary))
            If HangingPos > CursorPos Then
                Selection.ParagraphFormat.TabHangingIndent (-1)
                GoTo ulangPos
            End If
            Call CreateLine
            GoTo Selesai
        Else
            Call CreateLine
            GoTo Selesai
        End If
    End If
    Selection.MoveLeft unit:=wdCharacter, Count:=2, Extend:=wdMove
    If LfIndent >= 0 And FirstIndent = 0 Then
        Selection.EndKey unit:=wdLine
        Selection.TypeParagraph
        Selection.HomeKey unit:=wdLine
        Selection.MoveUp unit:=wdLine, Count:=1
        Selection.EndKey unit:=wdLine
        Call CreateLine
        GoTo Selesai
    End If
    If LftIndent > FirstIndent And FirstIndent <> 0 Then
        Selection.EndKey unit:=wdLine
        Selection.TypeParagraph
        Selection.Range.ListFormat.RemoveNumbers Numbertype:=wdNumberParagraph
        With Selection.ParagraphFormat
            .LeftIndent = CentimetersToPoints(LftIndent)
            .SpaceBeforeAuto = False
            .SpaceAfterAuto = False
        End With
        Selection.EndKey unit:=wdLine
        clmchr = Selection.Information(wdFirstCharacterColumnNumber)
        If clmchr = 1 Then
            Selection.Delete unit:=wdCharacter, Count:=1
        End If
        Selection.HomeKey unit:=wdLine
        Selection.MoveUp unit:=wdLine, Count:=1
        Selection.EndKey unit:=wdLine
        Call CreateLine
        GoTo Selesai
    End If
    If LftIndent < FirstIndent Then
        If xFirstIndent = FirstIndent Then
            Selection.EndKey unit:=wdLine
            Selection.TypeParagraph
            prg1st = Selection.Paragraphs.First
            If Len(prg1st) <> 1 Then
                Selection.ParagraphFormat.FirstLineIndent = CentimetersToPoints(0)
                Selection.MoveUp unit:=wdLine, Count:=1
                Selection.HomeKey unit:=wdLine
                Selection.ParagraphFormat.FirstLineIndent = CentimetersToPoints(0)
                Selection.ParagraphFormat.LeftIndent = CentimetersToPoints(FirstIndent)
            Else
                Selection.MoveUp unit:=wdLine, Count:=1
                Selection.EndKey unit:=wdLine
                Selection.Delete
                Selection.HomeKey unit:=wdLine
                Selection.ParagraphFormat.FirstLineIndent = CentimetersToPoints(0)
                Selection.ParagraphFormat.LeftIndent = CentimetersToPoints(FirstIndent)
            End If
        Else
            Selection.ParagraphFormat.FirstLineIndent = CentimetersToPoints(0)
            Selection.ParagraphFormat.LeftIndent = CentimetersToPoints(FirstIndent)
        End If
        Selection.EndKey unit:=wdLine
        Call CreateLine
        GoTo Selesai
    End If
    Exit Sub
Selesai:
        Selection.HomeKey unit:=wdLine
        Selection.MoveDown unit:=wdLine
    Exit Sub
End Sub
Sub CreateLine()
    Dim JmlSpace, i, PosCurLine, PosCurPage, PosCurPage2, JmlTab, jmlkata, ln2nd As Integer
    Dim cekcar2, cekcar, cekend, CekChr As String
    Dim CekPosChar2, PosCurLine2, cekposisi2 As Single
    pw = ActiveDocument.PageSetup.PageWidth
    lm = ActiveDocument.PageSetup.LeftMargin
    rm = ActiveDocument.PageSetup.RightMargin
    tabx = (pw - rm - lm) + 3
    Selection.EndKey unit:=wdLine
    JmlSpace = 0
RemoveSpace:
    Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
    cekcar2 = Selection.Characters(1).Text
    If cekcar2 = " " Or cekcar2 = Chr(9) Or cekcar2 = "-" Then
        JmlSpace = JmlSpace + 1
        GoTo RemoveSpace
    End If
    If JmlSpace > 0 Then
        Selection.EndKey unit:=wdLine, Extend:=wdMove
        For i = 1 To JmlSpace
            Selection.TypeBackspace
        Next
    End If
    Selection.EndKey unit:=wdLine
    PosCurLine = Selection.Information(wdFirstCharacterLineNumber)
    PosCurPage = Selection.Information(wdActiveEndPageNumber)
    Selection.ParagraphFormat.TabStops.Add Position:=tabx, Alignment:=wdAlignTabLeft, _
    Leader:=wdTabLeaderDashes
    Selection.Font.Bold = False
    If Selection.Information(wdHorizontalPositionRelativeToTextBoundary) < tabx Then
        Selection.Font.Bold = False
        Selection.TypeText (Chr(9))
    Else
        Call AddTab
        Selection.Font.Bold = False
        Selection.TypeText (Chr(9))
    End If
    CekPosChar2 = PointsToCentimeters(Selection.Information(wdHorizontalPositionRelativeToTextBoundary))
    PosCurLine2 = Selection.Information(wdFirstCharacterLineNumber)
    PosCurPage2 = Selection.Information(wdActiveEndPageNumber)
    If Int(CekPosChar2) = Int(PointsToCentimeters(tabx)) And PosCurLine = PosCurLine2 _
        And PosCurPage = PosCurPage2 Then
        Exit Sub
    End If
    cekcar = Selection.Information(wdFirstCharacterColumnNumber)
    If cekcar <= 2 Then
        Selection.MoveLeft unit:=wdCharacter, Count:=1
        Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
        cekend = Selection.Characters(1).Text
        If cekend = " " Then
            Selection.Delete
        End If
        Selection.MoveDown unit:=wdLine, Count:=1
        Selection.HomeKey unit:=wdLine
        Exit Sub
    End If
HapusTab:
    Selection.EndKey unit:=wdLine
    CekPosChar2 = PointsToCentimeters(Selection.Information(wdHorizontalPositionRelativeToTextBoundary))
    If Int(CekPosChar2) < Int(PointsToCentimeters(tabx)) Then
        JmlTab = Selection.ParagraphFormat.TabStops.Count
        Selection.ParagraphFormat.TabStops(JmlTab - 1).Clear
        GoTo HapusTab
    End If
    If Int(CekPosChar2) = Int(PointsToCentimeters(tabx)) And PosCurLine = PosCurLine2 _
        And PosCurPage = PosCurPage2 Then
        Selection.ParagraphFormat.TabStops(JmlTab - 1).Leader = wdTabLeaderDashes
        Exit Sub
    End If
    If Selection.ParagraphFormat.TabStops.Count = 1 Then
        Selection.MoveUp unit:=wdLine, Count:=1, Extend:=wdMove
        CekPosChar2 = PointsToCentimeters(Selection.Information(wdHorizontalPositionRelativeToTextBoundary))
        PosCurLine2 = Selection.Information(wdFirstCharacterLineNumber)
        PosCurPage2 = Selection.Information(wdActiveEndPageNumber)
        Call AddTab
        GoTo HapusTab
    End If
    If Int(CekPosChar2) > Int(PointsToCentimeters(tabx)) Then
        Selection.EndKey unit:=wdLine
        cekposisi2 = PointsToCentimeters(Selection.Information(wdHorizontalPositionRelativeToTextBoundary))
        Selection.MoveLeft unit:=wdWord, Count:=1, Extend:=wdMove
        Selection.HomeKey unit:=wdLine, Extend:=wdExtend
        jmlkata = Selection.Words.Count
        Selection.MoveRight unit:=wdWord, Count:=1, Extend:=wdMove
        For i = 1 To jmlkata - 1
            Selection.MoveLeft unit:=wdWord, Count:=1, Extend:=wdExtend
            CekChr = Selection.Words(1).Text
            ln2nd = Selection.Information(wdFirstCharacterLineNumber)
            If ln2nd <> PosCurLine Then
                Selection.MoveDown unit:=wdLine, Count:=1
                Exit For
            End If
            If CekChr = Chr(9) Then Selection.TypeText " "
            Selection.MoveLeft unit:=wdWord, Count:=1, Extend:=wdMove
        Next i
    End If
End Sub
Sub RemoveHorizontalLine()
    Dim tab1 As Single
    Dim tabcek2 As String
    pw = ActiveDocument.PageSetup.PageWidth
    lm = ActiveDocument.PageSetup.LeftMargin
    rm = ActiveDocument.PageSetup.RightMargin
    tabx = (pw - rm - lm) + 3
    Selection.HomeKey unit:=wdLine
    Selection.EndKey unit:=wdLine
    If Selection.Information(wdFirstCharacterColumnNumber) <= 3 Then
        Selection.MoveDown unit:=wdLine, Count:=1
        Selection.HomeKey unit:=wdLine
        Exit Sub
    End If
    tab1 = Selection.Information(wdHorizontalPositionRelativeToTextBoundary)
    Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
    tabcek2 = Selection.Characters(1).Text
    If tabcek2 = Chr(9) And Int(tab1) = Int(tabx) Then
        Selection.Delete
    End If
    Selection.ParagraphFormat.TabStops(tabx).Clear
    Selection.MoveDown unit:=wdLine, Count:=1
    Selection.HomeKey unit:=wdLine
End Sub
Sub AddTab()
With Selection.Paragraphs.TabStops
    .Add Position:=CentimetersToPoints(0.8), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(1.6), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(2.4), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(3.2), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(4), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(4.7), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(5.4), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(6.1), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(6.8), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(7.5), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(8.2), Alignment:=wdAlignTabLeft
    .Add Position:=CentimetersToPoints(9.9), Alignment:=wdAlignTabLeft
End With
End Sub
Sub TTDTipe1()
    Dim area, tab1, tab2 As Single
    pw = ActiveDocument.PageSetup.PageWidth
    rm = ActiveDocument.PageSetup.RightMargin
    lm = ActiveDocument.PageSetup.LeftMargin
    SLn = Selection.Information(wdFirstCharacterLineNumber) - 1
    area = pw - rm - lm
    tab1 = area / 4
    tab2 = tab1 * 3
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    Selection.ParagraphFormat.TabStops.Add Position:=tab1, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab2, Alignment:=wdAlignTabCenter
    Selection.Font.Name = FNameTT
    Selection.Font.Bold = False
    Selection.Font.Underline = wdUnderlineNone
    Selection.Font.Size = 12
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pihak Pertama"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pihak Kedua"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan" '& String(20, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.TypeText Text:="Pejabat Pembuat Akta Tanah"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.Font.Bold = True
    Selection.TypeText Text:=mNmPPAT
    Selection.Font.Bold = False
    Selection.TypeParagraph
    mPage = Selection.Range.Information(wdActiveEndAdjustedPageNumber)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=1, Name:=mPage
    Selection.Find.ClearFormatting
    Selection.HomeKey unit:=wdLine
    Selection.MoveDown unit:=wdLine, Count:=SLn
    Selection.EndKey unit:=wdStory, Extend:=wdExtend
    Selection.MoveLeft unit:=wdCharacter, Extend:=wdExtend
    If ActiveDocument.Bookmarks.Exists("TTPPAT") = False Then
        ActiveDocument.Bookmarks.Add Name:="TTPPAT", Range:=Selection.Range
    End If
    With Selection.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 20
    End With
    Selection.EndKey unit:=wdStory, Extend:=wdMove
End Sub
Sub TTDTipe2()
    Dim area, tab1, tab2 As Single
    pw = ActiveDocument.PageSetup.PageWidth
    rm = ActiveDocument.PageSetup.RightMargin
    lm = ActiveDocument.PageSetup.LeftMargin
    SLn = Selection.Information(wdFirstCharacterLineNumber) - 1
    area = pw - rm - lm
    tab1 = area / 4
    tab2 = tab1 * 3
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    Selection.ParagraphFormat.TabStops.Add Position:=tab1, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab2, Alignment:=wdAlignTabCenter
    Selection.Font.Name = FNameTT
    Selection.Font.Bold = False
    Selection.Font.Underline = wdUnderlineNone
    Selection.Font.Size = 12
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pihak Pertama"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pihak Kedua"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan" '& String(20, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan" '& String(20, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.TypeText Text:="Pejabat Pembuat Akta Tanah"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.Font.Bold = True
    Selection.TypeText Text:=mNmPPAT
    Selection.Font.Bold = False
    Selection.TypeParagraph
    mPage = Selection.Range.Information(wdActiveEndAdjustedPageNumber)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=1, Name:=mPage
    Selection.Find.ClearFormatting
    Selection.HomeKey unit:=wdLine
    Selection.MoveDown unit:=wdLine, Count:=SLn
    Selection.EndKey unit:=wdStory, Extend:=wdExtend
    Selection.MoveLeft unit:=wdCharacter, Extend:=wdExtend
    If ActiveDocument.Bookmarks.Exists("TTPPAT") = False Then
        ActiveDocument.Bookmarks.Add Name:="TTPPAT", Range:=Selection.Range
    End If
    With Selection.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 20
    End With
    Selection.EndKey unit:=wdStory, Extend:=wdMove
End Sub
Sub TTDTipe3()
    Dim area, tab1, tab2, tab3 As Single
    pw = ActiveDocument.PageSetup.PageWidth
    rm = ActiveDocument.PageSetup.RightMargin
    lm = ActiveDocument.PageSetup.LeftMargin
    SLn = Selection.Information(wdFirstCharacterLineNumber) - 1
    area = pw - rm - lm
    tab1 = area / 6
    tab2 = tab1 * 3
    tab3 = tab1 * 5
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    Selection.ParagraphFormat.TabStops.Add Position:=tab1, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab2, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab3, Alignment:=wdAlignTabCenter
    Selection.Font.Name = FNameTT
    Selection.Font.Bold = False
    Selection.Font.Underline = wdUnderlineNone
    Selection.Font.Size = 12
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pihak Pertama"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pihak Kedua"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pihak Ketiga"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan" '& String(10, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan" '& String(10, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan" '& String(10, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.ParagraphFormat.TabStops.ClearAll
    tab1 = area / 4
    tab2 = tab1 * 3
    Selection.ParagraphFormat.TabStops.Add Position:=tab1, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab2, Alignment:=wdAlignTabCenter
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.TypeText Text:="Pejabat Pembuat Akta Tanah"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.Font.Bold = True
    Selection.TypeText Text:=mNmPPAT
    Selection.Font.Bold = False
    Selection.TypeParagraph
    mPage = Selection.Range.Information(wdActiveEndAdjustedPageNumber)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=1, Name:=mPage
    Selection.Find.ClearFormatting
    Selection.HomeKey unit:=wdLine
    Selection.MoveDown unit:=wdLine, Count:=SLn
    Selection.EndKey unit:=wdStory, Extend:=wdExtend
    Selection.MoveLeft unit:=wdCharacter, Extend:=wdExtend
    If ActiveDocument.Bookmarks.Exists("TTPPAT") = False Then
        ActiveDocument.Bookmarks.Add Name:="TTPPAT", Range:=Selection.Range
    End If
    With Selection.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 20
    End With
    Selection.EndKey unit:=wdStory, Extend:=wdMove
End Sub
Sub TTDTipe4()
    Dim pw, rm, lm, area, tab1, tab2, tab3 As Integer
    pw = ActiveDocument.PageSetup.PageWidth
    rm = ActiveDocument.PageSetup.RightMargin
    lm = ActiveDocument.PageSetup.LeftMargin
    SLn = Selection.Information(wdFirstCharacterLineNumber) - 1
    area = pw - rm - lm
    tab1 = area / 3
    tab2 = tab1 * 2.5
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    Selection.ParagraphFormat.TabStops.Add Position:=tab1, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab2, Alignment:=wdAlignTabCenter
    Selection.Font.Name = FNameTT
    Selection.Font.Bold = False
    Selection.Font.Underline = wdUnderlineNone
    Selection.Font.Size = 12
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Pemberi Kuasa"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Penerima Kuasa"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    tab1 = area / 6
    tab2 = tab1 * 3
    tab3 = tab1 * 5
    Selection.ParagraphFormat.TabStops.ClearAll
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    Selection.ParagraphFormat.TabStops.Add Position:=tab1, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab2, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab3, Alignment:=wdAlignTabCenter
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Persetujuan"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(30, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    tab1 = area / 4
    tab2 = tab1 * 3
    Selection.ParagraphFormat.TabStops.ClearAll
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    Selection.ParagraphFormat.TabStops.Add Position:=tab1, Alignment:=wdAlignTabCenter
    Selection.ParagraphFormat.TabStops.Add Position:=tab2, Alignment:=wdAlignTabCenter
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:="Saksi"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeText (Chr(9))
    Selection.TypeText Text:=String(50, ".")
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.TypeText Text:="Pejabat Pembuat Akta Tanah"
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.TypeParagraph
    Selection.Font.Bold = True
    Selection.TypeText Text:=mNmPPAT
    Selection.Font.Bold = False
    Selection.TypeParagraph
    mPage = Selection.Range.Information(wdActiveEndAdjustedPageNumber)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=1, Name:=mPage
    Selection.Find.ClearFormatting
    Selection.HomeKey unit:=wdLine
    Selection.MoveDown unit:=wdLine, Count:=SLn
    Selection.EndKey unit:=wdStory, Extend:=wdExtend
    Selection.MoveLeft unit:=wdCharacter, Extend:=wdExtend
    If ActiveDocument.Bookmarks.Exists("TTPPAT") = False Then
        ActiveDocument.Bookmarks.Add Name:="TTPPAT", Range:=Selection.Range
    End If
    With Selection.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 20
    End With
    Selection.EndKey unit:=wdStory, Extend:=wdMove
End Sub
Sub HideUnHide()
    Dim JmlChr, BmNm As String
    On Error GoTo errHandler
    If ActiveDocument.ProtectionType = wdNoProtection Then
        JmlChr = Selection.Text

        If Len(JmlChr) > 1 Then
            If Selection.Font.Color = wdColorWhite Then
                Selection.Font.Color = wdColorBlack
            Else
                Selection.Font.Color = wdColorWhite
            End If
        End If
    Else
        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then
            ActiveDocument.Unprotect
        End If
        JmlChr = Selection.Text
        If Len(JmlChr) > 1 Then
            If Selection.Font.Color = wdColorWhite Then
                Selection.Font.Color = wdColorBlack
            Else
                Selection.Font.Color = wdColorWhite
            End If
        End If
    End If
exitHere:
  Exit Sub
errHandler:
  MsgBox "Terjadi kesalahan !" & Chr(13) & _
         "Nomor Error : " & Err.Number & Chr(13) & _
         Err.Description & " in " & VBE.ActiveCodePane.CodeModule & Chr(13) & Chr(13) & _
         "Cek kembali ketikan.", vbOKOnly, "Error command"
  Resume exitHere
End Sub
