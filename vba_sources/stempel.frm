VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} stempel 
   ClientHeight    =   4500
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "stempel"
Attribute VB_Base = "0{137C7F1C-7170-4472-9FE3-6E3D7589A30B}{309DEE02-E0EE-4F3A-9C31-131546AEC2E8}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub CommandButton1_Click()
   FormLoadPicture Me.TextBox1, Me.Image1, Me
   If TextBox1.Text <> "" Then
    CommandButton2.Enabled = True
    CommandButton2.SetFocus
    Else
End If
End Sub

Sub FormLoadPicture(TextBoxToFill As MSForms.TextBox, _
  ImageBox As MSForms.Image, objForm As MSForms.UserForm)
    Dim fd As FileDialog
    Dim PicPath As String

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .AllowMultiSelect = False
        If .Show = -1 Then
            PicPath = .SelectedItems(1)
            TextBoxToFill.Text = PicPath
            ImageBox.Picture = LoadPicture(PicPath)
        Else: Exit Sub
        End If
    End With

End Sub

Private Sub CommandButton2_Click()
    Dim imagePath, msg As String
    Dim pic As Shape
 
   ' Dim shp As Shape
    If TextBox1.Text = "" Then
        Exit Sub
    Else
    Selection.InlineShapes.AddPicture FileName:=TextBox1.Text, LinkToFile:=False, SaveWithDocument:=True
    Selection.MoveLeft unit:=wdCharacter, Count:=1, Extend:=wdExtend
    Selection.InlineShapes(1).ConvertToShape.WrapFormat.Type = wdWrapBehind
 For Each pic In ActiveDocument.Shapes
 With pic
 With ActiveDocument.Shapes(1)
 If pic.top = 10 Then
    Else
        .top = Val(TextBox3.Text) ' 230
        .Left = Val(TextBox4.Text) '-200
        .Width = Val(TextBox5.Text) '220
        .Height = Val(TextBox6.Text) '94
        '.LockAnchor = True
        '.LockAspectRatio = msoTrue
    End If
 
    End With
    End With
    
 
 Next
    End If
CommandButton2.Enabled = False
CommandButton4.Enabled = True
CommandButton4.SetFocus
End Sub

Private Sub CommandButton3_Click()
Dim rng As Range
Dim ipagect As Integer, inumpage As Integer
inumpage = ActiveDocument.BuiltInDocumentProperties(wdPropertyPages)
Selection.HomeKey unit:=wdStory

For ipagect = inumpage To 1 Step -1
    If ipagect / 2 = Int(ipagect / 2) Then
        Else
        Call imagecall
        Set rng = ActiveDocument.Range
        Selection.GoTo wdGoToPage, wdGoToAbsolute, ipagect
        rng.Start = Selection.Start
        If ipagect = inumpage Then
            ActiveDocument.Bookmarks("\endofdoc").Select
            rng.End = Selection.Start
        End If
     End If
Next ipagect

CommandButton5.SetFocus
CommandButton3.Enabled = False

End Sub
Sub imagecall()
Dim imagePath As String
    If TextBox2.Text = "" Then
        Exit Sub
    Else
    Selection.InlineShapes.AddPicture FileName:=TextBox2.Text, LinkToFile:=False, SaveWithDocument:=True
    Selection.MoveLeft unit:=wdCharacter, Count:=(1), Extend:=wdExtend
    Selection.InlineShapes(1).ConvertToShape.WrapFormat.Type = wdWrapBehind
    Call posisi
    End If
End Sub
 Sub posisi()
 Dim pic As Shape
 For Each pic In ActiveDocument.Shapes
 With pic 'ActiveDocument.Shapes(1)
 If pic.top = 360 Then
    Else
        '.LockAspectRatio = msoCTrue
        .top = Val(TextBox10.Text) '10
        .Left = Val(TextBox9.Text) '-150
        .Width = Val(TextBox8.Text) '120
        .Height = Val(TextBox7.Text) '35
    End If
End With
Next
End Sub

Private Sub CommandButton4_Click()
FormLoadPicture Me.TextBox2, Me.Image2, Me
If TextBox2.Text <> "" Then
    CommandButton3.Enabled = True
    CommandButton3.SetFocus
    Else
End If
End Sub

Private Sub CommandButton5_Click()
Unload Me
End Sub

Private Sub TextBox10_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub TextBox9_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub TextBox8_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub
Private Sub TextBox7_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub

Private Sub TextBox6_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub

Private Sub TextBox5_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub

Private Sub TextBox4_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub

Private Sub TextBox3_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Select Case KeyAscii
    Case Asc("0") To Asc("9")
    Case Asc("-")
Case Else
    KeyAscii = 0
End Select
End Sub

Private Sub UserForm_Activate()
On Error Resume Next
TextBox1.Text = ""
TextBox2.Text = ""
TextBox3.Value = 360
TextBox4.Value = -20
TextBox5.Value = 220
TextBox6.Value = 94
TextBox10.Value = 60
TextBox9.Value = 30
TextBox8.Value = 120
TextBox7.Value = 35
CommandButton1.SetFocus
CommandButton2.Enabled = False
CommandButton3.Enabled = False
CommandButton4.Enabled = False
Dim sTemp As String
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
errpesan:
MsgBox "Pastikan tidak ada halaman Renvoi" & Chr(13) & Chr(13) & _
    "Error " & Chr(13), vbOKOnly, "Error"
Unload Me
End Sub
