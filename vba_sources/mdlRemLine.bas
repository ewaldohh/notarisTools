Attribute VB_Name = "mdlRemLine"
Option Explicit
Dim i As Integer
Sub RemHoriLine()
    Dim ingat As String
    ingat = MsgBox("Hapus garis datar diseluruh halaman?", vbYesNo, "Attention")
    If ingat = vbYes Then
        Call RemoveAllHorizontalLine
        Selection.HomeKey unit:=wdStory
        Selection.Find.Replacement.ClearFormatting
        With Selection.Find
            .Text = "^t^p"
            .Replacement.Text = "^p"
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
        Selection.HomeKey unit:=wdStory
    End If
    If ingat = vbNo Then
    End If
End Sub
Sub RemOldLine()
    Dim okOldLn, ArrOldLn() As String
    Dim JmlOldLn As Integer
    okOldLn = MsgBox("Hapus garis lainnya?", vbOKCancel, "Deleting line")
    If okOldLn = vbCancel Then
        Exit Sub
    End If
    frmNewF4.hide
    JmlOldLn = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 4) = "Line" Then
            JmlOldLn = JmlOldLn + 1
        End If
    Next
    ReDim ArrOldLn(JmlOldLn + 1)
    JmlOldLn = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 4) = "Line" Then
            JmlOldLn = JmlOldLn + 1
            ArrOldLn(JmlOldLn) = ActiveDocument.Shapes(i).Name
        End If
    Next
    For i = 1 To JmlOldLn
        ActiveDocument.Shapes(ArrOldLn(i)).Delete
    Next i
    Selection.Collapse
    ActiveDocument.Paragraphs.Borders.Enable = False
    Selection.HomeKey unit:=wdStory
    Selection.Find.ClearFormatting
    Selection.EndKey unit:=wdStory
    Selection.HomeKey unit:=wdLine
blk:
    Selection.EndKey unit:=wdLine, Extend:=wdExtend
    If Selection.Characters.Count <= 2 Then
        Selection.MoveUp unit:=wdLine, Count:=1
        Selection.HomeKey unit:=wdLine
        GoTo blk
    End If
    Selection.MoveDown unit:=wdLine, Count:=1
    Selection.HomeKey unit:=wdLine
    Selection.EndKey unit:=wdStory, Extend:=wdExtend
    Selection.Delete
    Selection.HomeKey unit:=wdStory
End Sub
Sub RemLeftupLine()
    Dim ok2, ArrUpln(), ArrDwln() As String
    Dim JmLn1, JmLn2, CLine As Integer
    CLine = Selection.Information(wdFirstCharacterLineNumber) - 1
    ok2 = MsgBox("Garis Tutup Atas Bawah akan dihapus," & Chr(13) & _
                 "Garis kembali nanti menggunakan Menu Salinan Minuta", vbOKOnly, "Hapus Garis Tutup")
    If ok2 = vbOK Then
        'Exit Sub
    'End If
    JmLn1 = 0
    JmLn2 = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 6) = "Upline" Then
            JmLn1 = JmLn1 + 1
        End If
        If Left(ActiveDocument.Shapes(i).Name, 8) = "Downline" Then
            JmLn2 = JmLn2 + 1
        End If
    Next
    ReDim ArrUpln(JmLn1 + 1)
    ReDim ArrDwln(JmLn2 + 1)
    JmLn1 = 0
    JmLn2 = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 6) = "Upline" Then
            JmLn1 = JmLn1 + 1
            ArrUpln(JmLn1) = ActiveDocument.Shapes(i).Name
        End If
        If Left(ActiveDocument.Shapes(i).Name, 8) = "Downline" Then
            JmLn2 = JmLn2 + 1
            ArrDwln(JmLn2) = ActiveDocument.Shapes(i).Name
            'Debug.Print ArrDwln(JmLn2)
        End If
    Next
    For i = 1 To JmLn1
        ActiveDocument.Shapes(ArrUpln(i)).Delete
    Next i
    For i = 1 To JmLn2
        ActiveDocument.Shapes(ArrDwln(i)).Delete
    Next i
    End If
End Sub
Sub RemLeftLine()
    Dim ok2, ArrUpln(), ArrDwln() As String
    Dim JmLn1, JmLn2, CLine As Integer
    CLine = Selection.Information(wdFirstCharacterLineNumber) - 1
    'ok2 = MsgBox("Hapus Garis kiri dan Stempel jika ada?  ", vbOKCancel, "Hapus Stempel dan Garis Kiri")
    'If ok2 = vbCancel Then
    '    Exit Sub
    'Else
    Selection.Collapse
    ActiveDocument.Paragraphs.Borders.Enable = False
    Selection.HomeKey unit:=wdStory
    Selection.Find.ClearFormatting
    Selection.EndKey unit:=wdStory
    Selection.HomeKey unit:=wdLine
    Selection.HomeKey unit:=wdStory
    Selection.MoveDown unit:=wdLine, Count:=CLine
    'End If
End Sub
Sub RemNoHalNot()
        Dim r As Integer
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
            ActiveDocument.Sections(1).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = False
            Selection.Collapse
        End If
        With ActiveDocument.Sections(1)
            .Footers(wdHeaderFooterEvenPages).Range.Delete
            .Footers(wdHeaderFooterPrimary).Range.Delete
            .Headers(wdHeaderFooterEvenPages).Range.Delete
            .Headers(wdHeaderFooterPrimary).Range.Delete
        End With
End Sub
Sub NewRemFooterPPAT()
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
            ActiveDocument.Sections(1).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = False
            Selection.Collapse
        End If
        With ActiveDocument.Sections(1)
            .Footers(wdHeaderFooterEvenPages).Range.Delete
            .Footers(wdHeaderFooterPrimary).Range.Delete
        End With
End Sub
Sub RemManualLine()
    Selection.Find.Replacement.ClearFormatting
    With Selection.Find
        .Text = "--"
        .Replacement.Text = ""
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
End Sub
Sub RemFooterPPAT()
    Dim JmF1, JmF2 As Integer
    JmF1 = 0
    JmF2 = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 10) = "FooterPPAT" Then
            JmF1 = JmF1 + 1
        End If
        If Left(ActiveDocument.Shapes(i).Name, 11) = "GarisFooter" Then
            JmF2 = JmF2 + 1
        End If
    Next
    ReDim ArrFooter(JmF1 + 1)
    ReDim ArrGarisFooter(JmF2 + 1)
    JmF1 = 0
    JmF2 = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 10) = "FooterPPAT" Then
            JmF1 = JmF1 + 1
            ArrFooter(JmF1) = ActiveDocument.Shapes(i).Name
        End If
        If Left(ActiveDocument.Shapes(i).Name, 11) = "GarisFooter" Then
            JmF2 = JmF2 + 1
            ArrGarisFooter(JmF2) = ActiveDocument.Shapes(i).Name
        End If
    Next
    For i = 1 To JmF1
        ActiveDocument.Shapes(ArrFooter(i)).Delete
    Next i
    For i = 1 To JmF2
        ActiveDocument.Shapes(ArrGarisFooter(i)).Delete
    Next i
    Selection.Collapse
    Selection.HomeKey unit:=wdStory
End Sub
Sub RemNoPageNotaris()
    Dim jmlNoHal As Integer
    jmlNoHal = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 8) = "Nohalnot" Then
            jmlNoHal = jmlNoHal + 1
        End If
    Next
    ReDim ArrNoHal(jmlNoHal + 1)
    jmlNoHal = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 8) = "Nohalnot" Then
            jmlNoHal = jmlNoHal + 1
            ArrNoHal(jmlNoHal) = ActiveDocument.Shapes(i).Name
        End If
    Next
    For i = 1 To jmlNoHal
        ActiveDocument.Shapes(ArrNoHal(i)).Delete
    Next i
    Selection.Collapse
    Selection.HomeKey unit:=wdStory
End Sub
Sub RemKopPPAT()
    If ActiveDocument.Bookmarks.Exists("KopPPAT") = True Then
        ActiveDocument.Bookmarks("KopPPAT").Select
        Selection.Delete
    End If
    Selection.HomeKey unit:=wdStory, Extend:=wdMove
End Sub
Sub RemoveAllHorizontalLine()
    Dim Page, Line, JmlHal, JmlBrs, CLine As Integer
    Dim pw, lm, rm, tabx, tab2, tab1 As Single
    Dim tabChar, tabcek, tabcek2 As String
    pw = ActiveDocument.PageSetup.PageWidth
    lm = ActiveDocument.PageSetup.LeftMargin
    rm = ActiveDocument.PageSetup.RightMargin
    tabx = (pw - rm - lm) + 3
    Page = Selection.Information(wdActiveEndPageNumber)
    Line = Selection.Information(wdFirstCharacterLineNumber) - 1
    Selection.EndKey unit:=wdStory
    Selection.InsertBreak Type:=wdPageBreak
    JmlHal = Selection.Information(wdNumberOfPagesInDocument)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=2
    Selection.Find.ClearFormatting
    Selection.MoveUp unit:=wdLine, Count:=1
    JmlBrs = Selection.Information(wdFirstCharacterLineNumber)
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=Page
    Selection.Find.ClearFormatting
    Selection.MoveDown unit:=wdLine, Count:=Line
puter2:
    Selection.EndKey unit:=wdLine
    If Selection.Information(wdFirstCharacterColumnNumber) <= 3 Then
        Selection.MoveDown unit:=wdLine, Count:=1
        Selection.HomeKey unit:=wdLine
        If Selection.Information(wdActiveEndPageNumber) < JmlHal Then
            GoTo puter2
        Else
            Selection.EndKey unit:=wdStory
            Selection.TypeBackspace
            Selection.HomeKey unit:=wdStory
            Exit Sub
        End If
    End If
    CLine = Selection.Information(wdFirstCharacterLineNumber)
    If Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter Then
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
    Else
        Selection.HomeKey unit:=wdLine
        Selection.EndKey unit:=wdLine
        tab1 = Selection.Information(wdHorizontalPositionRelativeToTextBoundary)
        Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
        tabcek2 = Selection.Characters(1).Text
        If Selection.Information(wdFirstCharacterLineNumber) < CLine Then
            Selection.EndKey unit:=wdStory
            Selection.TypeBackspace
            Selection.HomeKey unit:=wdStory
            Selection.MoveDown unit:=wdLine, Count:=Line
            Selection.HomeKey unit:=wdLine
            Exit Sub
        End If
        If tabcek2 = Chr(9) And tab1 <= tabx Then
            Selection.Delete
        End If
        Selection.ParagraphFormat.TabStops(tabx).Clear
        Selection.MoveDown unit:=wdLine, Count:=1
        Selection.HomeKey unit:=wdLine
    End If
    Selection.MoveUp unit:=wdLine, Count:=2
    Selection.MoveDown unit:=wdLine, Count:=2
    If Selection.Information(wdActiveEndPageNumber) < JmlHal Then
        GoTo puter2
    End If
End Sub
Sub RemRenvoi()
Dim jmlRen, i As Integer
    Dim ArrJmlRen() As String
    jmlRen = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 6) = "Renvoi" Then
            jmlRen = jmlRen + 1
        End If
    Next
    ReDim ArrJmlRen(jmlRen + 1)
    jmlRen = 0
    For i = 1 To ActiveDocument.Shapes().Count
        If Left(ActiveDocument.Shapes(i).Name, 6) = "Renvoi" Then
            jmlRen = jmlRen + 1
            ArrJmlRen(jmlRen) = ActiveDocument.Shapes(i).Name
        End If
    Next
    For i = 1 To jmlRen
        ActiveDocument.Shapes(ArrJmlRen(i)).Delete
    Next i
    Selection.Collapse
    Exit Sub
End Sub
