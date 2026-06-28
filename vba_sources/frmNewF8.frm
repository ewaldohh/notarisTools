Attribute VB_Name = "frmNewF8"
Attribute VB_Base = "0{560F2E32-AF53-49F2-98B1-95E5AC2C9433}{DD9CC7A5-CCAE-4FD9-BA67-E31E10DDD3B5}"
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
Dim jmlRenvoi, jmlRen, jmlKop As Integer
Dim FontName As String
Private Sub cmbHalCetak_Change()
    If cmbHalCetak.Value <> "" Then
        cmdCetakRenvoi.Caption = "Print !"
    Else
        cmdCetakRenvoi.Caption = "Print Renvoi"
    End If
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=Val(cmbHalCetak.Value)
End Sub
Private Sub cmbHalRenvoi_Change()
    Dim RangeHal2 As String
    Dim tuju As Integer
    RangeHal2 = cmbHalRenvoi.Value
    If RangeHal2 <> "" Then
        tuju = Val(cmbHalRenvoi.Value)
        ActiveDocument.Shapes.Range("Renvoi " & RangeHal2).Select
        Selection.ShapeRange("Renvoi " & RangeHal2).TextFrame.TextRange.Select
        Selection.Collapse
        Unload Me
    End If
End Sub
Private Sub cmdAreaRenvoi_Click()
    Call Renvoi2
    cmdIsiRenvoi.Enabled = True
    cmdHapusRenvoi.Enabled = True
    cmdCetakRenvoi.Enabled = True
    cmdAreaRenvoi.Enabled = False
    cmdIsiRenvoi.SetFocus
    Selection.Collapse
    cmdCetakRenvoi.Enabled = False
End Sub
Private Sub cmdCetakRenvoi_Click()
    Dim Pageaktif, JmlHal, JmlAreaRenvoi, halP, isirenvoi, pgmod, blankpage, _
        x, y, w, z, JmlKertas, halprint, ulang, i, JmF1, JmF2 As Integer
    Dim prnrenvoi, ArrFooter(), ArrGarisFooter() As String
    
    If cmdCetakRenvoi.Caption = "Print Renvoi" Then
        If cmbHalCetak.Enabled = True And cmbHalCetak.Value = "" Then
            MsgBox "Ketik dulu Renvoinya/pilih nomor halaman yang akan diprint !", vbInformation, "Attention"
            cmbHalCetak.SetFocus
            Exit Sub
        End If
    
        Pageaktif = Selection.Information(wdActiveEndPageNumber)
        JmlHal = Selection.Information(wdNumberOfPagesInDocument)
        cmbHalCetak.Enabled = True
        lblHalCetak.Enabled = True
        halP = 1
        Do While halP <= jmlRen
            ActiveDocument.Shapes.Range("Renvoi " & halP).Select
            isirenvoi = Selection.ShapeRange("Renvoi " & halP).TextFrame.TextRange.Characters.Count
            If isirenvoi > 1 Then
                cmbHalCetak.AddItem halP
            End If
            halP = halP + 1
        Loop
        
        Selection.EndKey unit:=wdStory

        pgmod = JmlHal Mod 4
        If pgmod = 0 Or JmlHal = 4 Then
            blankpage = 0
        Else
            blankpage = 4 - pgmod
        End If
    
        If blankpage <> 0 Then
            On Error GoTo exitt
            For x = 1 To blankpage
                Selection.InsertBreak Type:=wdSectionBreakNextPage
            Next
            ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).LinkToPrevious = False
            ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = True
            ActiveDocument.Sections(2).Headers(wdHeaderFooterPrimary).LinkToPrevious = False
            ActiveDocument.Sections(2).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = True
            Selection.Collapse
            ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
            
        End If
        Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=Pageaktif
        Selection.Collapse
    Else
        
        Selection.WholeStory
        Selection.Font.Color = wdColorWhite
        Selection.Collapse
        Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=Int(cmbHalCetak.Value)
    
        JmlHal = Selection.Information(wdNumberOfPagesInDocument)
        JmlKertas = Val(JmlHal / 4)
        halprint = Val(cmbHalCetak.Value)
        x = JmlHal
        y = 1
        w = 2
        z = JmlHal - 1
        prnrenvoi = ""
        ulang = 1
        Do While ulang <= JmlKertas
            ulang = ulang + 1
            If x = halprint Or y = halprint Then
                prnrenvoi = x & "," & y
                ulang = JmlKertas + 1
            Else
                x = x - 2
                y = y + 2
            End If
            If w = halprint Or z = halprint Then
                prnrenvoi = w & "," & z
                ulang = JmlKertas + 1
            Else
                w = w + 2
                z = z - 2
            End If
        Loop
        Call PrintPerPage(prnrenvoi)
        Selection.WholeStory
        Selection.Font.Color = wdColorAutomatic
        Selection.Collapse
        Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Name:=Int(cmbHalCetak.Value)
    End If
exitt:  Exit Sub
        MsgBox "Ketik dulu Renvoinya/pilih nomor halaman yang akan diprint !", vbInformation, "Attention"
End Sub

Private Sub cmdCloseRenvoi_Click()
    Unload Me
End Sub

Private Sub cmdHapusRenvoi_Click()
    Call RemRenvoi
    cmdAreaRenvoi.Enabled = True
    cmdIsiRenvoi.Enabled = False
    cmdCetakRenvoi.Enabled = False
    cmdHapusRenvoi.Enabled = False
    cmbHalCetak.Value = ""
    cmbHalCetak.Enabled = False
    lblHalCetak.Enabled = False
    lblHalRenvoi.Enabled = False
    cmdAreaRenvoi.SetFocus
    Selection.HomeKey unit:=wdStory
    'cmbHalCetak.Value = ""
    MsgBox "Semua area Renvoi sudah dihapus.", vbInformation, "Perhatian"
    Unload Me
    Exit Sub
Unload Me
End Sub
Private Sub cmdIsiRenvoi_Click()
    If lblHalRenvoi.Enabled = False Then
        lblHalRenvoi.Enabled = True
        cmbHalRenvoi.Enabled = True
        cmbHalRenvoi.SetFocus
        'cmdCetakRenvoi.Enabled = True
    Else
        lblHalRenvoi.Enabled = False
        cmbHalRenvoi.Enabled = False
        cmbHalRenvoi.Value = ""
  
    End If
End Sub
Private Sub UserForm_Activate()

    Dim halX, JmlHalRen, i, jmlFootPPAT, jmlUpline, jmlNoHalNotInfo As Integer
    Dim PeringatanHapusGrs As String
    Call suruak
    jmlRen = 0
    jmlFootPPAT = 0
    jmlUpline = 0
    jmlNoHalNotInfo = 0
    jmlKop = 0
    If ActiveDocument.Shapes.Count <> 0 Then
        For i = 1 To ActiveDocument.Shapes().Count
            If Left(ActiveDocument.Shapes(i).Name, 6) = "Renvoi" Then
                jmlRen = jmlRen + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 10) = "FooterPPAT" Then
                jmlFootPPAT = jmlFootPPAT + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 6) = "Upline" Then
                jmlUpline = jmlUpline + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 8) = "Nohalnot" Then
                jmlNoHalNotInfo = jmlNoHalNotInfo + 1
            End If
            If Left(ActiveDocument.Shapes(i).Name, 7) = "KopLine" Then
                jmlKop = jmlKop + 1
            End If
            
        Next
    End If
    jmlRenvoi = 1
    FontName = Selection.Font.Name
    JmlHalRen = Selection.Information(wdNumberOfPagesInDocument)
    cmdAreaRenvoi.SetFocus
    lblHalRenvoi.Enabled = False
    cmbHalRenvoi.Enabled = False
    cmdHapusRenvoi.Enabled = False
    cmdIsiRenvoi.Enabled = False
    cmdCetakRenvoi.Enabled = False
    cmbHalCetak.Enabled = False
    lblHalCetak.Enabled = False
    cmdCetakRenvoi.Caption = "Print Renvoi"
    'CekGrsKiri = ActiveDocument.Paragraphs.Borders.Enable = False
    If jmlNoHalNotInfo <> 0 Then
        Dim PesanHapusNoHal As String
        PesanHapusNoHal = MsgBox("Nomor halaman akta belum dihapus." & Chr(13) & _
                                "Harus hapus nomor halaman dahulu." & Chr(13) & Chr(13) & _
                                "Hapus nomor halaman akta ?", vbInformation + vbYesNo, "Hapus Nomor Halaman")
        If PesanHapusNoHal = vbYes Then
            Call RemNoPageNotaris
        Else
            GoTo keluar
        End If
    End If
    If jmlUpline <> 0 Or ActiveDocument.Paragraphs.Borders.Enable = True Then
        PeringatanHapusGrs = MsgBox("Garis kiri belum dihapus." & Chr(13) _
            & "Hapus garis kiri ?", vbYesNo, "Hapus Garis")
        
        If PeringatanHapusGrs = vbYes Then
            Dim JmLn1, JmLn2 As Integer
            Dim ArrUpln(1 To 100), ArrDwln(1 To 100) As String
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
                End If
                
            Next

            For i = 1 To JmLn1
                ActiveDocument.Shapes(ArrUpln(i)).Delete
            Next i
            For i = 1 To JmLn2
                ActiveDocument.Shapes(ArrDwln(i)).Delete
            Next i

            Selection.Collapse
            ActiveDocument.Paragraphs.Borders.Enable = False
            Selection.HomeKey unit:=wdStory
            
        End If
        If PeringatanHapusGrs = vbNo Then
            Unload Me
        End If
    End If
    cmbHalRenvoi.AddItem ""
    JmlHalRen = Selection.Information(wdNumberOfPagesInDocument)
    For halX = 1 To JmlHalRen
        cmbHalRenvoi.AddItem halX
    Next halX
    cmbHalRenvoi.ListIndex = 0
    If jmlFootPPAT <> 0 Then
    '    MsgBox "Mohon Maaf, untuk Akta PPAT tidak bisa" & Chr(13) _
    '            & "menggunakan menu Renvoi..", vbInformation, "Informasi"
    '    Unload Me
    End If
    If jmlRen <> 0 Then
        cmdAreaRenvoi.Enabled = False
        cmdHapusRenvoi.Enabled = True
        cmdIsiRenvoi.Enabled = True
        cmdCetakRenvoi.Enabled = True
    End If
    Exit Sub
    
keluar:
    MsgBox "Membuat Renvoi dibatalkan.", vbOKOnly, "Informasi"
    Unload Me
End Sub

Sub PrintPerPage(NoPages)
    Dim LebarKertas, PanjangKertas As Integer
    LebarKertas = 16839
    PanjangKertas = 23814
    
    Application.PrintOut FileName:="", Range:=wdPrintRangeOfPages, Item:= _
        wdPrintDocumentContent, Copies:=1, Pages:=NoPages, PageType:= _
        wdPrintAllPages, collate:=True, Background:=True, PrintTofile:=False, _
        Printzoomcolumn:=2, printZoomrow:=1, PrintZoomPaperWidth:=LebarKertas, _
        PrintZoomPaperHeight:=PanjangKertas
        Selection.WholeStory
End Sub
Sub Renvoi2()
Dim akirhal As Integer
    Selection.EndKey unit:=wdStory
    Selection.InsertBreak Type:=wdPageBreak
    akirhal = Selection.Information(wdNumberOfPagesInDocument)
    Selection.HomeKey unit:=wdStory
    
ulg:
    Call AreaRenvoi2
    Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, Count:=1, Name:=""
    Selection.Find.ClearFormatting
    If Selection.Information(wdActiveEndPageNumber) < akirhal Then
        GoTo ulg
    End If
    Selection.Collapse
    Selection.EndKey unit:=wdStory
    Selection.TypeBackspace
    Selection.HomeKey unit:=wdStory
    MsgBox ("Membuat area Renvoi selesai." & Chr(13) & Chr(13) & _
           "Untuk mengisi Renvoi," & Chr(13) & _
           "Klick Mengisi Renvoi, pilih Hal.No"), , "Renvoi Area"
End Sub
Sub AreaRenvoi2()
    Dim rx, ry, lm, tm, bm, x1, x2, y1, y2 As Integer
    rx = ActiveDocument.PageSetup.PageWidth
    ry = ActiveDocument.PageSetup.PageHeight
    lm = ActiveDocument.PageSetup.LeftMargin
    tm = ActiveDocument.PageSetup.TopMargin
    bm = ActiveDocument.PageSetup.BottomMargin
    x1 = 15
    x2 = tm + 10
    y1 = lm - 25
    y2 = ry - bm - tm - 25
    
    With ActiveDocument.Shapes.AddTextbox(msoTextOrientationHorizontal, x1, _
        x2, y1, y2)
        .Name = "Renvoi" & Str(jmlRenvoi)
        .Select
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfter = 0
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceSingle
        .WidowControl = False
        .CharacterUnitLeftIndent = PixelsToPoints(0)
        .CharacterUnitRightIndent = PixelsToPoints(0)
        .CharacterUnitFirstLineIndent = PixelsToPoints(0)
        .RightIndent = PixelsToPoints(0)
        .LineUnitBefore = PixelsToPoints(0)
        .LineUnitAfter = PixelsToPoints(0)
        .KeepWithNext = False
        .Alignment = wdAlignParagraphJustify
    End With
    Selection.Font.Size = 9
    Selection.Font.Name = FontName
    Selection.Font.Bold = False
    Selection.Font.Underline = False
    Selection.ParagraphFormat.TabStops.Add Position:=y1, Alignment:=wdAlignTabLeft, _
         Leader:=wdTabLeaderDashes
    Selection.ShapeRange.Fill.Visible = msoFalse
    Selection.ShapeRange.Line.Visible = msoFalse
    Selection.ShapeRange.TextFrame.MarginTop = 2
    Selection.ShapeRange.TextFrame.MarginBottom = 2
    Selection.ShapeRange.TextFrame.MarginLeft = 2
    Selection.ShapeRange.TextFrame.MarginRight = 2
    Selection.Collapse
    jmlRenvoi = jmlRenvoi + 1
End Sub
Private Sub UserForm_Initialize()
    Dim CPage, endpg As Long
    Dim sumfont As Integer
    If ActiveDocument.Paragraphs.Count < 5 Then
        Exit Sub
    End If
    Call RemNoHalNot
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
