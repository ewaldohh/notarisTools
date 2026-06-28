Attribute VB_Name = "frmNewF12"

Attribute VB_Base = "0{A78EFD0B-F9D2-42A4-9AA7-43A09C045A95}{AA8903C8-4390-42E1-84CB-D4A150DABCD5}"

Attribute VB_GlobalNameSpace = False

Attribute VB_Creatable = False

Attribute VB_PredeclaredId = True

Attribute VB_Exposed = False

Attribute VB_TemplateDerived = False

Attribute VB_Customizable = False



DefInt I

DefLng L

DefStr S



Option Explicit

Dim DeviceData() As DEVMODE_TYPE

Dim PgSisip(), jmlFBMark2, jmlFBMark3 As Integer



Private Declare PtrSafe Function HTMLHelp Lib "hhctrl.ocx" Alias "HtmlHelpA" _

    (ByVal hwndCaller As Long, _

     ByVal pszFile As String, _

     ByVal uCommand As Long, _

     dwData As Any) As Long



Const HH_DISPLAY_TOPIC As Long = 0

Const HH_HELP_CONTEXT As Long = &HF

Private Sub chk_Atas_Click()

    If chk_Atas.Value = True Then

        chk_Bawah.Value = False

    End If

End Sub

Private Sub chk_Bawah_Click()

    If chk_Bawah.Value = True Then

        chk_Atas.Value = False

    End If

End Sub

Private Sub cmb_HalTT_Change()

    If optJenisCetakSisip.Value = False Then

    txt_HalTT.Value = ""

    txt_HalTT.Value = txt_HalTT.Value & cmb_HalTT.Value

    End If

End Sub

Private Sub cmb_JnsPrinter_Change()

    Select Case cmb_JnsPrinter

    Case "Duplex/Lembar"

         'Me.Label12.Enabled = False

         lblKhusus.Enabled = False

         lblSisi.Enabled = False

         chk_Atas.Value = False

         chk_Bawah.Value = False

         chk_Atas.Enabled = False

         chk_Bawah.Enabled = False

         opt_PageTT.Enabled = True

    Case "DeskJet/InkJet"

         'Me.Label12.Enabled = True

         lblKhusus.Enabled = True

         lblSisi.Enabled = True

         chk_Atas.Value = True

         chk_Bawah.Value = False

         chk_Atas.Enabled = True

         chk_Bawah.Enabled = True

         opt_PageTT.Enabled = True

         opt_SemuaHalaman.Value = True

    Case "LaserJet"

         'Me.Label12.Enabled = True

         lblKhusus.Enabled = True

         lblSisi.Enabled = True

         chk_Atas.Value = True

         chk_Bawah.Value = False

         chk_Atas.Enabled = True

         chk_Bawah.Enabled = True

         opt_PageTT.Enabled = True

         opt_SemuaHalaman.Value = True

End Select



End Sub



Private Sub cmb_PageSheet_Change()

    Dim JmlHalAll, JmlKertas, x, y, w, z As Integer

    Dim counter, pg As Integer

    Dim prn1, Lbr, prngjl, prngnp As String

    

    If cmb_PageSheet.Value = "2 page" Then

        JmlHalAll = Selection.Information(wdNumberOfPagesInDocument)

        JmlKertas = Int(JmlHalAll / 4)

        cmb_HalTT.Clear

        cmb_UkuranKertas.Value = "A3"

        cmb_UkuranKertas.Locked = False

        

        x = JmlHalAll

        y = 1

        w = 2

        z = JmlHalAll - 1

        prn1 = ""

        cmb_HalTT.AddItem ""

        For counter = 1 To JmlKertas

            prngjl = x & "," & y

            x = x - 2

            y = y + 2

            prngnp = w & "," & z

            w = w + 2

            z = z - 2

            prn1 = prngjl & "," & prngnp

            cmb_HalTT.AddItem prn1

        Next

    Else

    

        JmlHalAll = Selection.Information(wdNumberOfPagesInDocument)

        'JmlHalAll = txt_JmlHalaman.Value

        cmb_UkuranKertas.Value = "A4"

        cmb_UkuranKertas.Locked = True

        cmb_HalTT.Clear

        

        pg = 0

        For counter = 1 To JmlHalAll

            pg = pg + 1

            cmb_HalTT.AddItem pg

        Next



    End If

End Sub



Private Sub cmd_DefaultPrinter_Click()

    ActivePrinter = cmb_NamaPrinter.Value & " on " & GetPrinterDetails.PortName

End Sub

Private Sub cmd_Properties_Click()

    Dim iRet As Integer

    Dim inMode As DEVMODE_TYPE

    Dim outMode As DEVMODE_TYPE

    Dim sTemp As String

    Dim iMode As Integer

    Dim sTemp2 As String

    Dim PrnListIdx As Integer

    

    PrnListIdx = cmb_NamaPrinter.ListIndex



    If cmb_NamaPrinter.ListIndex = True Then Exit Sub

    sTemp = cmb_NamaPrinter.List(PrnListIdx) & " on " & GetPrinterDetails.PortName & ":"

    iMode = DM_OUT_BUFFER Or DM_IN_PROMPT Or DM_IN_BUFFER

    sTemp2 = VBDevModeToStr(DeviceData(PrnListIdx))

    iRet = VBExtDeviceMode(0, sTemp, DeviceData(PrnListIdx), outMode, iMode)

    If iRet = 1 Then iRet = VBStrToDevMode(VBDevModeToStr(outMode), DeviceData(cmb_NamaPrinter.ListIndex))



End Sub

Private Sub cmdPrint_Click()
    #If Mac Then
        ' Launch macOS system Print Dialog
        Application.Dialogs(wdDialogFilePrint).Show
        Unload Me
        Exit Sub
    #Else
        Dim JmlHal, x, y, w, z, JmlKertas, halprint, ulang, i, r, counter As Integer
        Dim prnpage, prnsisip, prnsisip1, prnsisip2 As String
        Options.PrintReverse = False
        
        If optJenisCetakSisip.Value = True Then
            JmlHal = Selection.Information(wdNumberOfPagesInDocument)
            JmlKertas = Val(JmlHal / 4)
            halprint = Val(cmb_HalTT.Value)
            x = JmlHal
            y = 1
            w = 2
            z = JmlHal - 1
            prnsisip = ""
            ulang = 1
            If chkDuplex.Value = False Then
                For counter = 1 To JmlKertas
                    If x = halprint Or y = halprint Then
                        prnsisip = x & "," & y
                    Else
                        x = x - 2
                        y = y + 2
                    
                    End If
                    If w = halprint Or z = halprint Then
                        prnsisip = w & "," & z
                    Else
                        w = w + 2
                        z = z - 2
                    End If
                Next
            End If
            If chkDuplex.Value = True Then
                For counter = 1 To JmlKertas
                    If x = halprint Or y = halprint Or w = halprint Or z = halprint Then
                        prnsisip = x & "," & y & "," & w & "," & z
                    Else
                        x = x - 2
                        w = w + 2
                        z = z - 2
                        y = y + 2
                    
                    End If
                Next
            End If
            
            For i = 1 To ActiveDocument.Bookmarks().Count
                If Left(ActiveDocument.Bookmarks(i).Name, 4) = "Text" Then
                    If ActiveDocument.Bookmarks(i).Range.Font.Color = wdColorWhite Then
                        ActiveDocument.Bookmarks(i).Range.Font.Color = wdColorBlack
                    Else
                        ActiveDocument.Bookmarks(i).Range.Font.Color = wdColorWhite
                    End If
                End If
            Next
            Call PrintPerPage(prnsisip)
            For i = 1 To ActiveDocument.Bookmarks().Count
                If Left(ActiveDocument.Bookmarks(i).Name, 4) = "Text" Then
                    If ActiveDocument.Bookmarks(i).Range.Font.Color = wdColorWhite Then
                        ActiveDocument.Bookmarks(i).Range.Font.Color = wdColorBlack
                    Else
                        ActiveDocument.Bookmarks(i).Range.Font.Color = wdColorWhite
                    End If
                End If
            Next
            Unload Me
        End If
         
        If optJenisCetakFull1.Value = True Then
            For i = 1 To ActiveDocument.Sections.Count
            ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryHeader
            ActiveDocument.Sections(1).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = False
            ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter
            ActiveDocument.Sections(1).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = False
            If ActiveDocument.Sections.Count > 1 Then
               For r = 2 To ActiveDocument.Sections.Count
                    ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryHeader
                    ActiveDocument.Sections(r).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = True
                    ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter
                    ActiveDocument.Sections(r).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = True
               Next
            End If
            Next
            ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
            If opt_SemuaHalaman = 0 Then
                prnpage = txt_HalTT
                Call PrintPerPage(prnpage)
                Unload Me
            Else
                Select Case cmb_JnsPrinter
                    Case "Duplex/Lembar"
                        Call prndotmatrix
                        Unload Me
                    Case "DeskJet/InkJet"
                        Call PrnLaser5000
                        If chk_Atas.Value = True Then
                            chk_Bawah.Value = True
                            chk_Atas.Value = False
                        Else
                            Unload Me
                        End If
                    Case "LaserJet"
                        Call PrnLaser5SI
                        If chk_Atas.Value = True Then
                            chk_Bawah.Value = True
                            chk_Atas.Value = False
                        Else
                            Unload Me
                        End If
                End Select
            End If
        End If
    #End If
End Sub



Sub PrintPerPage(NoPages)

    Dim LebarKertas, PanjangKertas As Integer

    Dim prnzoom As Integer

    'Debug.Print "Nil Halaman : " & NoPages

    If cmb_UkuranKertas.Value = "Folio" Then

        LebarKertas = 12240

        PanjangKertas = 18720

    End If

   

    If cmb_UkuranKertas.Value = "Letter" Then

        LebarKertas = 12240

        PanjangKertas = 15840

    End If

    

    If cmb_UkuranKertas.Value = "A3" Then

        LebarKertas = 16840

        PanjangKertas = 23818

    End If

    If cmb_UkuranKertas.Value = "A4" Then

        LebarKertas = 11909

        PanjangKertas = 16840

    End If

    

    If cmb_PageSheet = "2 page" Then

        prnzoom = 2

    Else

        prnzoom = 1

    End If

    If optJenisCetakSisip.Value = True Then

        ActiveDocument.PrintFormsData = True

    Else

        ActiveDocument.PrintFormsData = False

    End If



    With Dialogs(wdDialogFilePrintSetup)

        .Printer = cmb_NamaPrinter.Value & " on " & GetPrinterDetails.PortName

        .DoNotSetAsSysDefault = True

        .Execute

    End With

    Application.PrintOut FileName:="", Range:=wdPrintRangeOfPages, Item:= _

        wdPrintDocumentContent, Copies:=1, Pages:=NoPages, PageType:= _

        wdPrintAllPages, collate:=True, Background:=True, PrintTofile:=False, _

        Printzoomcolumn:=prnzoom, printZoomrow:=1, PrintZoomPaperWidth:=LebarKertas, _

        PrintZoomPaperHeight:=PanjangKertas

    ActiveDocument.PrintFormsData = False

End Sub



Sub PrnLaser5000()

    Dim ok, prn, prnpage As String

    Dim counter, x, y As Integer

    

    If chk_Atas.Value = True Then

        ok = MsgBox("Print sisi atas ?", vbOKCancel, "Sisi Atas")

        If ok = vbCancel Then

            MsgBox "Cancel printing!"

            Exit Sub

        End If

        x = Val(txt_JmlHalaman)

        y = 1

        prn = ""

        For counter = 1 To Val(txt_JmlKertas)

            prnpage = x & "," & y

            'Call PrintPerPage(prnpage)

            x = x - 2

            y = y + 2

            prn = prn & prnpage & ","

            If Len(prn) >= 128 Then

                prn = Left(prn, Len(prn) - 1)

                Call PrintPerPage(prn)

                prn = ""

            End If

        Next

            If Len(prn) > 2 Then

            prn = Left(prn, Len(prn) - 1)

            Call PrintPerPage(prn)

            End If

            Exit Sub

    End If

    If chk_Bawah.Value = True Then

        ok = MsgBox("Print sisi bawah ?", vbOKCancel, "Sisi Bawah")

        If ok = vbCancel Then

            'MsgBox "Cancel printing !!!"

            Exit Sub

        End If

        x = Val(txt_JmlHalaman) / 2

        y = x + 1

        prn = ""

        For counter = 1 To Val(txt_JmlKertas)

            prnpage = x & "," & y

            x = x - 2

            y = y + 2

            prn = prn & prnpage & ","

            If Len(prn) >= 128 Then

                prn = Left(prn, Len(prn) - 1)

                Call PrintPerPage(prn)

                prn = ""

            End If

        Next

        If Len(prn) > 2 Then

            prn = Left(prn, Len(prn) - 1)

            Call PrintPerPage(prn)

        End If

        'Unload Me

        Exit Sub

    End If



End Sub

Sub prndotmatrix()

    Dim x, y, w, z, counter, jmhal, JmKertas, pg

    Dim prnpagegjl, prnpagegnp, prn

    



    If cmb_PageSheet = "2 page" Then

        jmhal = Selection.Information(wdNumberOfPagesInDocument)

        JmKertas = Int(jmhal / 4)

        x = jmhal

        y = 1

        w = 2

        z = (jmhal) - 1

        prn = ""

        For counter = 1 To JmKertas

             

            prnpagegjl = x & "," & y

            x = x - 2

            y = y + 2

            prnpagegnp = w & "," & z

            w = w + 2

            z = z - 2

              

            prn = prn & prnpagegjl & "," & prnpagegnp & ","

              

            If Len(prn) >= 128 Then

                prn = Left(prn, Len(prn) - 1)

                Call PrintPerPage(prn)

                prn = ""

            End If

        Next

        If Len(prn) > 2 Then

            prn = Left(prn, Len(prn) - 1)

            Call PrintPerPage(prn)

        End If

        Exit Sub

    

    Else

        jmhal = Selection.Information(wdNumberOfPagesInDocument)

        prn = ""

        pg = 0

        For counter = 1 To jmhal

            pg = pg + 1

            prn = prn & pg & ","

            If Len(prn) >= 128 Then

                prn = Left(prn, Len(prn) - 1)

                Call PrintPerPage(prn)

                prn = ""

            End If

        Next

        If Len(prn) > 2 Then

            prn = Left(prn, Len(prn) - 1)

            Call PrintPerPage(prn)

        End If

        Exit Sub

    End If

End Sub

Sub PrnLaser5SI()

    Dim x, y, w, z, counter As Integer

    Dim ok, prnpage, prn As String

    

    If chk_Atas.Value = True Then

        ok = MsgBox("Print sisi atas?", vbOKCancel, "Sisi Atas")

        If ok = vbCancel Then

            Exit Sub

        End If

        x = (Val(txt_JmlHalaman) / 2) + 2

        y = (Val(txt_JmlHalaman) / 2) - 1

        prn = ""

        For counter = 1 To Val(txt_JmlKertas)

            prnpage = x & "," & y

            x = x + 2

            y = y - 2

            prn = prn & prnpage & ","

            If Len(prn) >= 128 Then

                prn = Left(prn, Len(prn) - 1)

                Call PrintPerPage(prn)

                prn = ""

            End If

        Next

        If Len(prn) > 2 Then

            prn = Left(prn, Len(prn) - 1)

            Call PrintPerPage(prn)

        End If

        Exit Sub

    End If

    If chk_Bawah.Value = True Then

        ok = MsgBox("Print sisi bawah ?", vbOKCancel, "Sisi Bawah")

        If ok = vbCancel Then

            MsgBox "Cancel printing !"

            Exit Sub

        End If

        x = Val(txt_JmlHalaman) / 2

        y = (Val(txt_JmlHalaman) / 2) + 1

        prn = ""

        For counter = 1 To Val(txt_JmlKertas)

            prnpage = x & "," & y

            x = x - 2

            y = y + 2

            prn = prn & prnpage & ","

            If Len(prn) >= 128 Then

                prn = Left(prn, Len(prn) - 1)

                Call PrintPerPage(prn)

                prn = ""

            End If

        Next

        If Len(prn) > 2 Then

            prn = Left(prn, Len(prn) - 1)

            Call PrintPerPage(prn)

        End If

        'Unload Me

        Exit Sub

    End If



End Sub



Private Sub opt_PageTT_Click()

    Dim JmlHalAll, JmlKertas, x, y, w, z, i, Pageaktif, JmlHal As Integer

    Dim counter, pg As Integer

    Dim prn1, Lbr, prngjl, prngnp As String

    JmlHalAll = Selection.Information(wdNumberOfPagesInDocument)

    If optJenisCetakSisip.Value = True Then

    

        Pageaktif = Selection.Information(wdActiveEndPageNumber)

        

    ElseIf optJenisCetakFull1.Value = True Then

        If opt_PageTT.Value = True Then

            cmb_HalTT.Enabled = True

            txt_HalTT.Enabled = True

            cmb_HalTT.BackColor = &H80000005

            txt_HalTT.BackColor = &H80000005

            cmb_HalTT.SetFocus

            cmb_JnsPrinter.Value = "Duplex/Lembar"

            cmb_JnsPrinter.Locked = True

        

        End If

    

        If cmb_PageSheet.Value = "2 page" Then

            

            JmlKertas = Int(JmlHalAll / 4)

            cmb_HalTT.Clear

        

            x = JmlHalAll

            y = 1

            w = 2

            z = JmlHalAll - 1

            prn1 = ""

           

            cmb_HalTT.Clear

            For counter = 1 To JmlKertas

                prngjl = x & "," & y

                x = x - 2

                y = y + 2

                prngnp = w & "," & z

                w = w + 2

                z = z - 2

                prn1 = prngjl & "," & prngnp

                cmb_HalTT.AddItem prn1

            Next

        Else

            JmlHalAll = Selection.Information(wdNumberOfPagesInDocument)

            cmb_HalTT.Clear

            

            pg = 0

            For counter = 1 To JmlHalAll

                

                pg = pg + 1

                cmb_HalTT.AddItem pg

                

            Next



        End If

    End If

    

End Sub



Private Sub opt_SemuaHalaman_Click()

    If opt_SemuaHalaman.Value = True Then

        cmb_HalTT.Enabled = False

        cmb_HalTT.BackColor = &H8000000F

        cmb_HalTT.Value = ""

        cmb_JnsPrinter.Locked = False

        

        txt_HalTT.Enabled = False

        txt_HalTT.BackColor = &H8000000F

        txt_HalTT.Value = ""

    End If

End Sub

Private Sub optJenisCetakFull1_Click()

    'optJenisCetakFull1.Value = True

    opt_SemuaHalaman.Enabled = True

    opt_SemuaHalaman.Value = True

    cmb_JnsPrinter.Locked = False

    opt_PageTT.Caption = "Pilih Halaman"

End Sub



Private Sub optJenisCetakSisip_Click()

    Dim i, jmlFBMark, jmlText, JmlHal, PosPage As Integer

    Dim StatMark As Boolean

    jmlFBMark = 0

    jmlFBMark2 = 0

    jmlFBMark3 = 1

    PosPage = 0

    StatMark = False

    chkDuplex.Visible = True

    

    JmlHal = Selection.Information(wdNumberOfPagesInDocument)

    ReDim PgSisip(JmlHal)

    If optJenisCetakSisip.Value = True Then

        If ActiveDocument.Bookmarks.Count >= 1 Then

            For i = 1 To ActiveDocument.Bookmarks().Count

                If Left(ActiveDocument.Bookmarks(i).Name, 4) = "Text" Then

                    jmlFBMark = jmlFBMark + 1

                    ActiveDocument.Bookmarks(i).Range.Select

                    If ActiveDocument.Bookmarks(i).Range.Font.Color = wdColorWhite Then

                        If PosPage <> Selection.Information(wdActiveEndPageNumber) Then

                            jmlFBMark2 = jmlFBMark2 + 1

                            ActiveDocument.Bookmarks(i).Range.Select

                            PgSisip(jmlFBMark2) = Selection.Information(wdActiveEndPageNumber)

                            PosPage = Selection.Information(wdActiveEndPageNumber)

                        End If

                    End If

                End If

            Next

        End If

        Selection.HomeKey unit:=wdStory, Extend:=wdMove

        If jmlFBMark = 0 Then

            MsgBox "Tidak ada Sisip Kata yang akan diprint." & Chr(13) & Chr(13) & _

                   "Buat area Sisip Kata terlebih dahulu!", vbOKOnly, "Sisip Area"

            optJenisCetakSisip.Value = False

            optJenisCetakFull1.Value = True

            chkDuplex.Visible = False

            Exit Sub

        End If

        If jmlFBMark2 = 0 Then

            MsgBox "Tidak ada Sisip Kata yang diputihkan." & Chr(13) & Chr(13) & _

                   "Putihkan dulu Sisip Kata yang akan diprint!", vbOKOnly, "Print Sisip"

            optJenisCetakSisip.Value = False

            optJenisCetakFull1.Value = True

            chkDuplex.Visible = False

            Exit Sub

        End If

        

        chkDuplex.Enabled = True

        opt_PageTT.Caption = "Halaman Sisip"

        opt_PageTT.Value = True

        opt_SemuaHalaman.Enabled = False

        cmb_HalTT.Enabled = True

        cmb_HalTT.BackColor = &H80000005

        cmb_HalTT.SetFocus

        txt_HalTT.Enabled = False

        txt_HalTT.Value = ""

        txt_HalTT.BackColor = &H8000000F

        'cmb_HalTT.Clear

        cmb_HalTT.AddItem ""

        cmb_HalTT.Clear

        For i = 1 To jmlFBMark2

            cmb_HalTT.AddItem PgSisip(i)

        Next i

    End If

End Sub



Private Sub txt_HalTT_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)

    If txt_HalTT.Value <> "" And KeyCode = 13 Then

        cmdPrint.SetFocus

    End If

End Sub



Private Sub UserForm_Activate()
    On Error Resume Next
    Dim JmlHal, JmlKertas, xjmlhal, i, r As Integer
    Dim jmhal, JmKertas, blankpage, pgmod, x, lnmulai As Integer
    Dim halX, CPage, endpg, sumfont As Integer
    
    lnmulai = Selection.Range.Information(wdFirstCharacterLineNumber) - 1
    jmhal = Selection.Information(wdNumberOfPagesInDocument)
    JmKertas = Int(jmhal / 4)
    Selection.EndKey unit:=wdStory
    pgmod = jmhal Mod 4
    If pgmod = 0 Or jmhal = 4 Then
       blankpage = 0
    Else
       blankpage = 4 - pgmod
    End If
    If blankpage <> 0 Then
        For x = 1 To blankpage
            Selection.InsertBreak Type:=wdSectionBreakNextPage
        Next
        ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter
        ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).LinkToPrevious = False
        ActiveDocument.Sections(2).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = True
        ActiveDocument.Sections(2).Headers(wdHeaderFooterPrimary).LinkToPrevious = False
        ActiveDocument.Sections(2).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = True
        Selection.Collapse
    End If
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Selection.HomeKey unit:=wdStory
    Selection.MoveDown unit:=wdLine, Count:=lnmulai
    JmlHal = Selection.Information(wdNumberOfPagesInDocument)
    JmlKertas = Int(JmlHal / 4)
    optJenisCetakFull1.Value = True
    
    #If Mac Then
        defpr.Value = "System Default Printer"
    #Else
        defpr.Value = DefaultPrinter
    #End If
    defpr.Locked = True
    opt_SemuaHalaman.Value = True
    txt_JmlCetak.Value = "1"
    txt_JmlHalaman.Value = JmlHal & " page"
    txt_JmlHalaman.Locked = True
    txt_JmlKertas.Value = JmlKertas & " lembar"
    txt_JmlKertas.Locked = True
    chkDuplex.Visible = False
    chkDuplex.Enabled = False
    chkDuplex.Value = False
    cmdPrint.SetFocus
    
    For i = 1 To ActiveDocument.Sections.Count
        ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryHeader
        ActiveDocument.Sections(1).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = False
        ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter
        ActiveDocument.Sections(1).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = False
        If ActiveDocument.Sections.Count > 1 Then
           For r = 2 To ActiveDocument.Sections.Count
                ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryHeader
                ActiveDocument.Sections(r).Footers(wdHeaderFooterPrimary).Range.Font.Hidden = True
                ActiveWindow.ActivePane.View.SeekView = wdSeekPrimaryFooter
                ActiveDocument.Sections(r).Headers(wdHeaderFooterPrimary).Range.Font.Hidden = True
           Next
        End If
    Next
    ActiveWindow.ActivePane.View.SeekView = wdSeekMainDocument
    Exit Sub
End Sub



Private Sub UserForm_Initialize()
    Dim sTemp As String
    Dim iRet, x As Integer
    Dim halX, CPage, endpg, sumfont As Integer
    
    #If Mac Then
        cmb_NamaPrinter.AddItem "Default System Printer"
        cmb_NamaPrinter.ListIndex = 0
    #Else
        Dim StrPrinters As Variant
        StrPrinters = ListPrinters
        If IsBounded(StrPrinters) Then
            For x = LBound(StrPrinters) To UBound(StrPrinters)
                cmb_NamaPrinter.AddItem StrPrinters(x)
            Next x
        Else
            cmb_NamaPrinter.AddItem "No printers found"
        End If
        ReDim Preserve DeviceData(cmb_NamaPrinter.ListCount)
    #End If
    
    cmb_JnsPrinter.AddItem "Duplex/Lembar"
    cmb_JnsPrinter.AddItem "DeskJet/InkJet"
    cmb_JnsPrinter.AddItem "LaserJet"
    cmb_JnsPrinter.ListIndex = 0
    
    cmb_UkuranKertas.AddItem "A3"
    cmb_UkuranKertas.AddItem "A4"
    cmb_UkuranKertas.AddItem "Letter"
    cmb_UkuranKertas.AddItem "Folio"
    cmb_UkuranKertas.ListIndex = 0
    
    cmb_PageSheet.AddItem "1 page"
    cmb_PageSheet.AddItem "2 page"
    cmb_PageSheet.ListIndex = 1
End Sub

Private Sub cmdClose_Click()

    Unload Me

End Sub

