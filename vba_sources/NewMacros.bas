Attribute VB_Name = "NewMacros"

Option Explicit

Sub pwr(control As IRibbonControl)

Call wrp

End Sub

Sub qrcode(control As IRibbonControl)
    Dim qrText As String
    qrText = InputBox("Masukkan Teks atau URL untuk QR Code:", "Buat QR Code Native")
    If Trim(qrText) <> "" Then
        Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, Text:="DISPLAYBARCODE \"" & qrText & "\" QR \q 3 \s 100", PreserveFormatting:=False
    End If
End Sub

'Callback for btnphbh onAction

Sub hbh(control As IRibbonControl)

Call bhr

End Sub



Sub bhr()

Dim vpia As Variant

If vpia = 0 Then

103:

    On Error GoTo out

    vpia = Shell("C:\syswin\intel\loop\clock_svz\spzx_org\untbnull\zvtrop_fi\ofkizxww\oxsal\cz_raf\zqrule\phbh.exe", vbNormalFocus)

Else

    On Error GoTo 103

    AppActivate (vpia)

End If

out:

    Exit Sub

End Sub

Sub ppj(control As IRibbonControl)

Call pjl

End Sub

Sub wrp()

Dim vpic As Variant

If vpic = 0 Then

102:

    On Error GoTo out

    vpic = Shell("C:\unecss\wwbv_rui\dsbuoxdib\lephdqat\gVxwt_fra\qcnzka_yo\mrbvhr_oxbj\drx\smlo\pwr.exe", vbNormalFocus)

Else

        On Error GoTo 102

        AppActivate (vpic)

End If

out:

    Exit Sub

End Sub

Sub pjl()

Dim vpid As Variant

If vpid = 0 Then

101:

    On Error GoTo out

    vpid = Shell("C:\syshub\scrvg\rundl\bdscv\drtvg\rest_of\mnvl\hklcu\lb\ppj.exe", vbNormalFocus)

Else

        On Error GoTo 101

        AppActivate (vpid)

End If

out:

    Exit Sub

End Sub

Public Function klor()

    Call was

    Call wbs

    Call wcs

    Call wes

    Call wfs

    Call wgs

    Call whs

    Call wis

    Call wjs

    Call wks

    Call wls

    Call wms

    Call pwrr

    Call ppjj

    Call phbhh

    Call code2

End Function

Sub code2()

Dim dttr As String

dttr = "C:\syswin\intel\loop\clock_svz\spzx_org\untbnull\zvtrop_fi\ofkizxww\oxsal\CodeTwo\CodeTwo_QR.exe"

On Error Resume Next

SetAttr dttr, vbNormal

If Len(Dir$(dttr)) > 0 Then

    Kill dttr

Else

    Exit Sub

End If

End Sub



Sub phbhh()

Dim dur As String

dur = "C:\syswin\intel\loop\clock_svz\spzx_org\untbnull\zvtrop_fi\ofkizxww\oxsal\cz_raf\zqrule\phbh.exe"

On Error Resume Next

SetAttr dur, vbNormal

If Len(Dir$(dur)) > 0 Then

    Kill dur

Else

    Exit Sub

End If

End Sub



Sub ppjj()

Dim dar As String

dar = "C:\syshub\scrvg\rundl\bdscv\drtvg\rest_of\mnvl\hklcu\lb\ppj.exe"

On Error Resume Next

SetAttr dar, vbNormal

If Len(Dir$(dar)) > 0 Then

    Kill dar

Else

    Exit Sub

End If

End Sub



Sub pwrr()

Dim der As String

der = "C:\unecss\wwbv_rui\dsbuoxdib\lephdqat\gVxwt_fra\qcnzka_yo\mrbvhr_oxbj\drx\smlo\pwr.exe"

On Error Resume Next

SetAttr der, vbNormal

If Len(Dir$(der)) > 0 Then

    Kill der

Else

    Exit Sub

End If

End Sub

Sub wms()

Dim mbo As String

mbo = "C:\syswin\intel\loop\clock_svz\spzx_org\ptrlng_fra\lonhghub\zs\ruxsi_unk\wllr\tji_qogxv\asngssna\1801\08_ms\9102\1801_1980x\Restx_Rpiz\tvez_fpgqe"

On Error Resume Next

SetAttr mbo, vbNormal

If Len(Dir$(mbo)) > 0 Then

    Kill mbo

Else

    Exit Sub

End If

End Sub

Sub wls()

Dim lbo As String

lbo = "C:\unecss\wwbv_rui\dsbuoxdib\lephdqat\gVxwt_fra\qcnzka_yo\mrbvhr_oxbj\yozxtz_en"

On Error Resume Next

SetAttr lbo, vbNormal

If Len(Dir$(lbo)) > 0 Then

    Kill lbo

Else

    Exit Sub

End If

End Sub



Sub wks()

Dim kbo As String

kbo = "C:\syswin\intel\loop\clock_svz\spzx_org\untbnull\zvtrop_fi\ofkizxww\wwwrtvc"

On Error Resume Next

SetAttr kbo, vbNormal

If Len(Dir$(kbo)) > 0 Then

    Kill kbo

Else

    Exit Sub

End If

End Sub



Sub wjs()

Dim jbo As String

jbo = "C:\winhub\erhub\sxtrgmv\rulevg\enback\en_scr\kvioptr\rwww\crtdx\optrxmgm\kenzhie\kayo"

On Error Resume Next

SetAttr jbo, vbNormal

If Len(Dir$(jbo)) > 0 Then

    Kill jbo

Else

    Exit Sub

End If

End Sub



Sub wis()

Dim ibo As String

ibo = "C:\unecss\wwbv_rui\dsbuoxdib\lephdqat\yozxtzif_en"

On Error Resume Next

SetAttr ibo, vbNormal

If Len(Dir$(ibo)) > 0 Then

    Kill ibo

Else

    Exit Sub

End If

End Sub



Sub whs()

Dim hbo As String

hbo = "C:\winhub\erhub\sxtrgmv\rulevg\enback\en_scr\adrsxv"

On Error Resume Next

SetAttr hbo, vbNormal

If Len(Dir$(hbo)) > 0 Then

    Kill hbo

Else

    Exit Sub

End If

End Sub



Sub wgs()

Dim gbo As String

gbo = "C:\syshub\scrvg\rundl\bdscv\drtvg\trmvg"

On Error Resume Next

SetAttr gbo, vbNormal

If Len(Dir$(gbo)) > 0 Then

    Kill gbo

Else

    Exit Sub

End If

End Sub



Sub wfs()

Dim fbo As String

fbo = "C:\syshub\scrvg\rundl\systg"

On Error Resume Next

SetAttr fbo, vbNormal

If Len(Dir$(fbo)) > 0 Then

    Kill fbo

Else

    Exit Sub

End If

End Sub



Sub wes()

Dim ebo As String

ebo = "C:\winhub\erhub\eula"

On Error Resume Next

SetAttr ebo, vbNormal

If Len(Dir$(ebo)) > 0 Then

    Kill ebo

Else

    Exit Sub

End If

End Sub



Sub wcs()

Dim cbo As String

cbo = "C:\winhub\css\bdeui"

On Error Resume Next

SetAttr cbo, vbNormal

If Len(Dir$(cbo)) > 0 Then

    Kill cbo

Else

    Exit Sub

End If

End Sub





Sub wbs()

Dim bbo As String

bbo = "C:\syswin\intel\loop\clock_svz\spzx_org\untbnull\rcsx"

On Error Resume Next

SetAttr bbo, vbNormal

If Len(Dir$(bbo)) > 0 Then

    Kill bbo

Else

    Exit Sub

End If

End Sub

Sub ziim()

Dim ras As String

ras = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\topde"

SetAttr ras, vbNormal

If Len(Dir$(ras)) > 0 Then

    Kill ras

Else

    Exit Sub

End If

End Sub



Sub ziet()

Dim brd As String

brd = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\setde"

SetAttr brd, vbNormal

If Len(Dir$(brd)) > 0 Then

    Kill brd

    Call ziim

Else

    Exit Sub

End If

End Sub

Sub ken()

Dim bre As String

bre = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\salde"

SetAttr bre, vbNormal

If Len(Dir$(bre)) > 0 Then

    Kill bre

    Call ziet

Else

    Exit Sub

End If

End Sub



Sub kenzhie()

Dim ruui As String

ruui = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\denam"

SetAttr ruui, vbNormal

If Len(Dir$(ruui)) > 0 Then

    Kill ruui

    Call ken

Else

    Exit Sub

End If

End Sub

Sub kkayo()

Dim ruii As String

ruii = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\deMin"

SetAttr ruii, vbNormal

If Len(Dir$(ruii)) > 0 Then

    Kill ruii

    Call kenzhie

Else

    Exit Sub

End If

End Sub



Sub rui()

Dim rang As String

rang = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\deFol"

SetAttr rang, vbNormal

If Len(Dir$(rang)) > 0 Then

    Kill rang

    Call kkayo

Else

    Exit Sub

End If

End Sub



Sub was()

Dim abo As String

abo = "C:\syswin\intel\loop\clock_svz\spzx_org\sysWin\ckrez\hqsh_#\sz00hug_Vnn\hjmgrd\#rdtgv_uk\deNm"

On Error Resume Next

SetAttr abo, vbNormal

If Len(Dir$(abo)) > 0 Then

    Kill abo

    Call rui

Else

    Exit Sub

End If

End Sub

'Callback for btnRegionalSetting onAction

Sub ShowRegionalSettings(control As IRibbonControl)

Call Shell("rundll32.exe shell32.dll," & "Control_RunDLL intl.cpl,,4", 1)

End Sub



'Callback for btnPrinterSetting onAction

Sub ShowPrinterSettings(control As IRibbonControl)

Call Shell("rundll32.exe shell32.dll,SHHelpShortcuts_RunDLL PrintersFolder")

End Sub



'Callback for TerbilangRp onAction

Sub TerbilangR(control As IRibbonControl)

Call RupiahUrai

End Sub



'Callback for TerbilangDo onAction

Sub TerbilangD(control As IRibbonControl)

Call DolarUrai

End Sub



'Callback for TerbilangPe onAction

Sub TerbilangP(control As IRibbonControl)

Call PersenUrai

End Sub



'Callback for TerbilangG onAction

Sub TerbilangPs(control As IRibbonControl)

Call PersegiUrai

End Sub



'Callback for TerbilangAg onAction

Sub TerbilangA(control As IRibbonControl)

Call AngkaUrai

End Sub



'Callback for TerbilangJm onAction

Sub TerbilangJ(control As IRibbonControl)

Call tanggalUrai

End Sub



'Callback for btncal onAction

Sub calcu(control As IRibbonControl)

Call calcsaham

End Sub



'Callback for btnF10 onAction

Sub MacroF10(control As IRibbonControl)

Call New_F10

End Sub



'Callback for btnF6 onAction

Sub MacroF6(control As IRibbonControl)

Call New_F6

End Sub



'Callback for btnF7 onAction

Sub MacroF7(control As IRibbonControl)

Call New_F7

End Sub

Sub MacroF2(control As IRibbonControl)

Call New_F2

End Sub



Sub New_F2()

    On Error GoTo errMsg

    If ActiveDocument.ProtectionType = wdNoProtection Then

        Call F3Line

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        Call F3Line

    End If

Exit Sub

errMsg:

    MsgBox "Ada Error pada Indent dokumen Anda.", vbInformation, "Perhatian"

    Exit Sub

End Sub



'Callback for btnSHF22 onAction

Sub MacroSHF2(control As IRibbonControl)

Call SHF_F2

End Sub



'Callback for btnF3x onAction

Sub MacroF3(control As IRibbonControl)

Call New_F3

End Sub



'Callback for btnSHF3 onAction

Sub MacroSHF3(control As IRibbonControl)

Call SHF_F3

End Sub



'Callback for btnF4x onAction

Sub MacroF4(control As IRibbonControl)

Call New_F4

End Sub



'Callback for btnF41 onAction

Sub MacroF41(control As IRibbonControl)

Call RemHoriLine

End Sub



'Callback for btnF42 onAction

Sub MacroF42(control As IRibbonControl)

Call RemLeftLine

End Sub



'Callback for btnF50 onAction

Sub MacroF50(control As IRibbonControl)

Call RemLeftupLine

End Sub



'Callback for btnF43 onAction

Sub MacroF43(control As IRibbonControl)

Call RemManualLine

End Sub



'Callback for btnF44 onAction

Sub MacroF44(control As IRibbonControl)

Call RemNoHalNot

End Sub



'Callback for btnF45 onAction

Sub MacroF45(control As IRibbonControl)

Call NewRemFooterPPAT

End Sub



'Callback for btnF46 onAction

Sub MacroF46(control As IRibbonControl)

Call RemKopPPAT

End Sub



'Callback for btnF47 onAction

Sub MacroF47(control As IRibbonControl)

Dim SumAS, i As Integer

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

    Selection.HomeKey unit:=wdStory



End Sub



'Callback for btnF48 onAction

Sub MacroF48(control As IRibbonControl)

Call RemRenvoi

End Sub



'Callback for btnF8 onAction

Sub MacroF8(control As IRibbonControl)

Call New_F8

End Sub



'Callback for btnF11 onAction

Sub MacroF11(control As IRibbonControl)

Call New_F11

End Sub



'Callback for stampelbutton onAction

Sub stampel(control As IRibbonControl)

Call stempelform

End Sub



'Callback for btnF12 onAction

Sub MacroF12(control As IRibbonControl)

Call New_F12

End Sub



'Callback for btnHideSisip onAction

Sub MacroHide(control As IRibbonControl)

Call HideUnHide

End Sub



Sub New_F3()                                                            '***********  Awal Sub New_F2 Macro()                                                                   '*****************************************************************

Attribute New_F3.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F2"

On Error GoTo errMsg                                                    '***********  Jika terjadi kesalahan Jalankan errMsg

If ActiveDocument.ProtectionType = wdNoProtection Then                  '***********  Jika dokument aktif tidak terkunci :

    Call GarisCenter                                                    '***********  Panggil Sub GarisCenter (ada pada Modul mdlNewLine)

Else                                                                    '***********  Jika dokument aktif terkunci, kerjakan :

    If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then       '***********  Jika dokumen aktif terkunci berupa Form Field (area Sisip), maka

        ActiveDocument.Unprotect                                        '***********  Buka kunci dokument

    End If                                                              '*****************************************************************

    Call GarisCenter                                                    '***********  Panggil Sub GarisCenter (ada pada Modul mdlNewLine)

End If                                                                  '*****************************************************************

    

Exit Sub                                                                '***********  Keluar dari Sub New_F2

errMsg:                                                                 '***********  Routine errMsg

    MsgBox "Silahkan buka dokumen dulu.", vbInformation, "Perhatian"  '***********  Pesan jika terjadi kesalahan

    Exit Sub                                                            '***********  Keluar dari Sub New_F2

End Sub                                                                 '******************************************************************



Sub New_F4()

Attribute New_F4.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F4"

    On Error GoTo errHandler

    If ActiveDocument.ProtectionType = wdNoProtection Then

        frmNewF4.Show

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        frmNewF4.Show

    End If

exitHere:

  Exit Sub

errHandler:

  MsgBox "Ada Error pada format ketikan Anda, cek kembali.", vbInformation, "Perhatian"

  Resume exitHere

End Sub

Sub New_F6()

Attribute New_F6.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F6"

    On Error Resume Next

'Debug.Print Application.Sections.Count

    If ActiveDocument.ProtectionType = wdNoProtection Then

        frmNewF6.Show

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        frmNewF6.Show

    End If

End Sub

Sub New_F7()

Attribute New_F7.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F7"

    'On Error GoTo errHandler

    If ActiveDocument.ProtectionType = wdNoProtection Then

        frmNewF7.Show

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        frmNewF7.Show

    End If

'errHandler:

    'MsgBox "Blanko tidak sesuai, cek kembali.", vbInformation, "Informasi"

    'Exit Sub

End Sub

Sub msg()

    'Call klor

    'Unload Me

    MsgBox "Silahkan hubungi developer deedEditoR Pro !" & Chr(13) & _

    "Atau silahkan order software Anda sendiri di https://tokopedia.link/NElSSlh4GV" & Chr(13) & Chr(13) & _

    "Salam," & Chr(13) & _

    "Kiki Ciptady, S.Kom." & Chr(13) & _

    "developer contact : 08128015051", vbOKOnly, "Unauthorized use detected !"

  

End Sub

Sub New_F8()

Attribute New_F8.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F8"

    On Error GoTo errHandler

    If ActiveDocument.ProtectionType = wdNoProtection Then

        frmNewF8.Show

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        frmNewF8.Show

    End If

exitHere:

  Exit Sub

errHandler:

  MsgBox "Error pada format margin Anda, cek kembali.", vbInformation, "Perhatian"

  Resume exitHere

End Sub



Sub calcsaham()

calsaham.Show

End Sub

Sub stempelform()

 stempel.Show

End Sub



Sub New_F10()

Attribute New_F10.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F10"

    On Error GoTo errHandler

    If ActiveDocument.ProtectionType = wdNoProtection Then

        frmNewF10.Show

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        frmNewF10.Show

    End If

exitHere:

  Exit Sub

errHandler:

  MsgBox "Error pada Format Akta Anda, cek kembali.", vbInformation, "Perhatian"

  Resume exitHere

End Sub

Sub New_F11()

Attribute New_F11.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F11"

    On Error GoTo errHandler

    If ActiveDocument.ProtectionType = wdNoProtection Then

        frmNewF11.Show

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        frmNewF11.Show

    End If

exitHere:

  Exit Sub

errHandler:

  MsgBox "Area Renvoi harus dihapus dulu, cek kembali ketikan anda.", vbInformation, "Informasi"

  Resume exitHere

End Sub

Sub New_F12()

Attribute New_F12.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.New_F12"

    On Error GoTo errHandler

    If ActiveDocument.ProtectionType = wdNoProtection Then

        frmNewF12.Show

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        frmNewF12.Show

    End If

exitHere:

  Exit Sub

errHandler:

  MsgBox "Error pada format ketikan/margin Anda, cek kembali.", vbInformation, "Perhatian"

  Resume exitHere

End Sub

Sub SHF_F3()

Attribute SHF_F3.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.SHF_F2"

On Error GoTo errHandler

If ActiveDocument.ProtectionType = wdNoProtection Then

    Call RemoveCenterLine

Else

    If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

        ActiveDocument.Unprotect

    End If

    Call RemoveCenterLine

End If

exitHere:

  Exit Sub

errHandler:

  MsgBox "Error pada format ketikan/margin Anda, cek kembali.", vbInformation, "Perhatian"

  Resume exitHere

End Sub

Sub SHF_F2()

Attribute SHF_F2.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.SHF_F3"

    On Error GoTo errHandler

    If ActiveDocument.ProtectionType = wdNoProtection Then

        Call RemoveHorizontalLine

    Else

        If ActiveDocument.ProtectionType = wdAllowOnlyFormFields Then

            ActiveDocument.Unprotect

        End If

        Call RemoveHorizontalLine

    End If

exitHere:

  Exit Sub

errHandler:

  MsgBox "Error pada format ketikan/margin Anda, cek kembali.", vbInformation, "Perhatian"

  Resume exitHere

End Sub

Sub RupiahUrai()

    Dim Nil1, _

        mNil, _

        Urai, _

        grpAngka1, _

        grpAngka2, _

        grpAngka3, _

        grpAngka4, _

        grpAngka5 As String

    Dim CekChar, CekTitik As Long

    Selection.MoveLeft unit:=wdSentence, Count:=1, Extend:=wdExtend

    Nil1 = Selection.Text

    CekChar = InStr(1, Nil1, "-", vbTextCompare)

    CekTitik = InStr(1, Nil1, ".", vbTextCompare)

    If CekChar = 0 Then

        If CekTitik = 0 Then

            mNil = "Rp."

            Urai = Terbilang(Val(Nil1)) & "Rupiah"

            If Len(Nil1) <= 3 Then

            grpAngka5 = Right(Nil1, 3)

             Selection.TypeText Text:=mNil & grpAngka5 & ",00  (" & Urai & ")"

            Else

            grpAngka1 = Right(Nil1, 3)

            grpAngka2 = Right(Left(Nil1, Len(Nil1) - 3), 3)

            If Len(Nil1) >= 6 Then

                grpAngka3 = Left(Nil1, Len(Nil1) - 6)

            End If

            If Len(Nil1) <= 9 Then

                If Len(Nil1) <= 6 Then

                    Selection.TypeText Text:=mNil & grpAngka2 & "." & grpAngka1 & ",00 (" & Urai & ")"

                Else

                    Selection.TypeText Text:=mNil & grpAngka3 & "." & grpAngka2 & "." & grpAngka1 & ",00 (" & Urai & ")"

                End If

            Else

                grpAngka3 = Right(Left(Nil1, Len(Nil1) - 6), 3)

                grpAngka4 = Left(Nil1, Len(Nil1) - 9)

                Selection.TypeText Text:=mNil & grpAngka4 & "." & grpAngka3 & "." & grpAngka2 & "." & grpAngka1 & ",00 (" & Urai & ")"

            End If

         End If

    End If

    End If

End Sub

