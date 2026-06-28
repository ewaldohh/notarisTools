Attribute VB_Name = "frmNewF6"

Attribute VB_Base = "0{20A20E0A-1024-4A46-B123-64E80513A563}{B570F036-EC18-46B3-B500-A45E80421C46}"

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

Dim mDefaFolder As String



Private Sub cboBtkAkta_Change()

    Me.cmdOpen.SetFocus

End Sub

Private Sub cmdBrowse_Click()

    On Error GoTo err01

    Dim FileNm, FileNmFull As String

    If Me.cboBtkAkta.Value = "Pilih ..." Then

        MsgBox "Pilih Aktanya Dulu!", vbInformation, "Perhatian"

        cboBtkAkta.SetFocus

        Exit Sub

    End If

    Me.hide

    Select Case cboBtkAkta.Value

        Case "AJB [Akta Jual Beli]"

            FileNm = "winhub\01_AJB\"

            

        Case "ATM [Akta Tukar Menukar]"

            FileNm = "winhub\02_ATM\"

        

        Case "HIBAH [Akta Hibah]"

            FileNm = "winhub\03_HIBAH\"

        

        Case "APDP [Akta Pemasukan Dalam Perusahaan]"

            FileNm = "winhub\04_APDP\"

        

        Case "APHB [Akta Pembagian Hak Bersama]"

            FileNm = "winhub\05_APHB\"

        

        Case "APHT [Akta Pemberian Hak Tanggungan]"

            FileNm = "winhub\06_APHT\"

        

        Case "APHGB [Akta Pemberian HGB]"

            FileNm = "winhub\07_APHGB\"

        

        Case "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

            FileNm = "winhub\08_SKMHT\"

    End Select

    NormalTemplate.Variables("deFol").Value = txtFolder.Value
    NormalTemplate.Save
    FileNmFull = Me.txtFolder.Value & FileNm
    Options.DefaultFilePath(wdDocumentsPath) = FileNmFull

    Dialogs(wdDialogFileOpen).Show

    Options.DefaultFilePath(wdDocumentsPath) = ""

    Unload Me

Exit Sub

err01:

    MsgBox "Open File Melalui Explorer" & Chr(13) _

    , vbOKOnly, "Patch not found"

    

    Resume Next



    

    'MsgBox "Folder file PPAT tidak ditemukan.." & Chr(13) & _

    '"Cek melalui Windows Explorer" & Chr(13) _

    ', vbOKOnly, "Patch not found"

    'Resume Next

End Sub

Private Sub cmdClose_Click()

    Unload Me

End Sub

Private Sub cmdOpen_Click()

    On Error GoTo err01

    Dim FileNm, FileNmFull As String

    If Me.cboBtkAkta.Value = "Pilih ..." Then

        MsgBox "Pilih Aktanya Dulu!", vbInformation, "Perhatian"

        cboBtkAkta.SetFocus

        Exit Sub

    End If

    Me.hide

    Select Case cboBtkAkta.Value

        Case "AJB [Akta Jual Beli]"

            FileNm = "01_AJB\AJB_BLANGKO.doc"

            

        Case "ATM [Akta Tukar Menukar]"

            FileNm = "02_ATM\ATM_BLANGKO.doc"

        

        Case "HIBAH [Akta Hibah]"

            FileNm = "03_HIBAH\HIBAH_BLANGKO.doc"

        

        Case "APDP [Akta Pemasukan Dalam Perusahaan]"

            FileNm = "04_APDP\APDP_BLANGKO.doc"

        

        Case "APHB [Akta Pembagian Hak Bersama]"

            FileNm = "05_APHB\APHB_BLANGKO.doc"

        

        Case "APHT [Akta Pemberian Hak Tanggungan]"

            FileNm = "06_APHT\APHT_BLANGKO.doc"

        

        Case "APHGB [Akta Pemberian HGB]"

            FileNm = "07_APHGB\APHGB_BLANGKO.doc"

        

        Case "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

            FileNm = "08_SKMHT\SKMHT_BLANGKO.doc"

    End Select

    NormalTemplate.Variables("deFol").Value = txtFolder.Value
    NormalTemplate.Save
    FileNmFull = Me.txtFolder.Value & FileNm
    Documents.Open FileName:=FileNmFull, ReadOnly:=False

    Unload Me

Exit Sub

err01:

    MsgBox "Folder file PPAT tidak ditemukan." & Chr(13) & _

    "Open melalui Windows Explorer" & Chr(13) _

    , vbOKOnly, "Patch Tidak Ditemukan"

    Resume Next

End Sub

Private Sub UserForm_Activate()
    On Error Resume Next
    Call DefaultFolder
    Me.txtFolder.Value = mDefaFolder
    Exit Sub
End Sub

Sub DefaultFolder()
    Dim xDefaultFolder As String
    On Error Resume Next
    xDefaultFolder = NormalTemplate.Variables("deFol").Value
    If xDefaultFolder = "" Then
        #If Mac Then
            mDefaFolder = "/Users/" & Environ("USER") & "/AktaPPAT/"
        #Else
            mDefaFolder = "C:\AktaPPAT\"
        #End If
    Else
        mDefaFolder = xDefaultFolder
    End If
End Sub

Private Sub UserForm_Initialize()

    cboBtkAkta.Clear

    Me.cboBtkAkta.AddItem "Pilih ..."

    Me.cboBtkAkta.AddItem "AJB [Akta Jual Beli]"

    Me.cboBtkAkta.AddItem "ATM [Akta Tukar Menukar]"

    Me.cboBtkAkta.AddItem "HIBAH [Akta Hibah]"

    Me.cboBtkAkta.AddItem "APDP [Akta Pemasukan Dalam Perusahaan]"

    Me.cboBtkAkta.AddItem "APHB [Akta Pembagian Hak Bersama]"

    Me.cboBtkAkta.AddItem "APHT [Akta Pemberian Hak Tanggungan]"

    Me.cboBtkAkta.AddItem "APHGB [Akta Pemberian HGB]"

    Me.cboBtkAkta.AddItem "SKMHT [Surat Kuasa Membebankan Hak Tanggungan]"

    Me.cboBtkAkta.ListIndex = 0

End Sub

