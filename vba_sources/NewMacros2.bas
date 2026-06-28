Attribute VB_Name = "NewMacros2"
Option Explicit

Sub DolarUrai()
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
            mNil = "US$ "
            Urai = Terbilang(Val(Nil1)) & "Dollar Amerika Serikat"
            If Len(Nil1) <= 3 Then
            grpAngka5 = Right(Nil1, 3)
             Selection.TypeText Text:=mNil & grpAngka5 & ".00  (" & Urai & ")"
            Else
            grpAngka1 = Right(Nil1, 3)
            grpAngka2 = Right(Left(Nil1, Len(Nil1) - 3), 3)
            If Len(Nil1) >= 6 Then
                grpAngka3 = Left(Nil1, Len(Nil1) - 6)
            End If
            If Len(Nil1) <= 9 Then
                If Len(Nil1) <= 6 Then
                    Selection.TypeText Text:=mNil & grpAngka2 & "," & grpAngka1 & ".00  (" & Urai & ")"
                Else
                    Selection.TypeText Text:=mNil & grpAngka3 & "," & grpAngka2 & "," & grpAngka1 & ".00 (" & Urai & ")"
                End If
            Else
                grpAngka3 = Right(Left(Nil1, Len(Nil1) - 6), 3)
                grpAngka4 = Left(Nil1, Len(Nil1) - 9)
                Selection.TypeText Text:=mNil & grpAngka4 & "," & grpAngka3 & "," & grpAngka2 & "," & grpAngka1 & ".00 (" & Urai & ")"
            End If
        End If
    End If
    End If
End Sub
Sub AngkaUrai()
    Dim Nil1, _
        Urai, _
        grpAngka1, _
        grpAngka2, _
        grpAngka3, _
        grpAngka4, _
        grpAngka5, _
        kom As String
    Dim CekChar, CekTitik, CekKoma As Long
    Selection.MoveLeft unit:=wdSentence, Count:=1, Extend:=wdExtend
    Nil1 = Selection.Text
    CekChar = InStr(1, Nil1, "-", vbTextCompare)
    CekTitik = InStr(1, Nil1, ".", vbTextCompare)
    CekKoma = InStr(1, Nil1, ",", vbTextCompare)
    'CekPer = InStr(1, Nil1, "/", vbTextCompare)
    
    If CekChar = 0 Then
        If CekTitik = 0 Then
            If CekKoma = 0 Then
                'If CekPer = 0 Then
                Urai = Terbilang(Val(Nil1))
                     If Len(Nil1) <= 3 Then
                        grpAngka5 = Right(Nil1, 3)
                        Selection.TypeText Text:=grpAngka5 & " (" & Urai & ")"
                     Else
                        grpAngka1 = Right(Nil1, 3)
                        grpAngka2 = Right(Left(Nil1, Len(Nil1) - 3), 3)
                            If Len(Nil1) >= 6 Then
                                grpAngka3 = Left(Nil1, Len(Nil1) - 6)
                            End If
                            
                            If Len(Nil1) <= 9 Then
                                If Len(Nil1) <= 6 Then
                                    Selection.TypeText Text:=grpAngka2 & "." & grpAngka1 & " (" & Urai & ")"
                                Else
                                     Selection.TypeText Text:=grpAngka3 & "." & grpAngka2 & "." & grpAngka1 & " (" & Urai & ")"
                                 End If
                             Else
                                grpAngka3 = Right(Left(Nil1, Len(Nil1) - 6), 3)
                                grpAngka4 = Left(Nil1, Len(Nil1) - 9)
                                Selection.TypeText Text:=grpAngka4 & "." & grpAngka3 & "." & grpAngka2 & "." & grpAngka1 & " (" & Urai & ")"
                             End If
                      End If
            Else
            If Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)) <> 0 Then
            Nil1 = Selection.Text
            kom = Terbilang2(Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)))
                grpAngka3 = Right(Nil1, 9)
                Urai = Terbilang(Val(Nil1))
                Selection.TypeText Text:=grpAngka3 & " (" & Urai & "koma " & kom & ")"
             Else
             If Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)) <> 0 Then
             Nil1 = Selection.Text
             kom = Terbilang2(Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 0))) & Terbilang2(Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)))
                grpAngka3 = Right(Nil1, 9)
                Urai = Terbilang(Val(Nil1))
                Selection.TypeText Text:=grpAngka3 & " (" & Urai & "koma " & kom & ")"
             End If
            End If
            End If
        End If
    End If
'mess: MsgBox "Handling program atas terbilang berkoma kurang akurat. Mohon dicek kembali, jika terbilang tidak sesuai.. ketik secara manual", , "Attention"
End Sub
Sub PersenUrai()
    Dim Nil1, _
        Urai, _
        grpAngka1, _
        grpAngka2, _
        grpAngka3, _
        grpAngka4, _
        grpAngka5, _
        kom As String
    Dim CekChar, CekTitik, CekKoma As Long
    Selection.MoveLeft unit:=wdSentence, Count:=1, Extend:=wdExtend
    Nil1 = Selection.Text
    per = " %"
    CekChar = InStr(1, Nil1, "-", vbTextCompare)
    CekTitik = InStr(1, Nil1, ".", vbTextCompare)
    CekKoma = InStr(1, Nil1, ",", vbTextCompare)
    If CekChar = 0 Then
        If CekTitik = 0 Then
            If CekKoma = 0 Then
                Urai = Terbilang(Val(Nil1)) & "persen"
                     If Len(Nil1) <= 3 Then
                        grpAngka5 = Right(Nil1, 3)
                        Selection.TypeText Text:=grpAngka5 & per & " (" & Urai & ")"
                     Else
                        grpAngka1 = Right(Nil1, 3)
                        grpAngka2 = Right(Left(Nil1, Len(Nil1) - 3), 3)
                            If Len(Nil1) >= 6 Then
                                grpAngka3 = Left(Nil1, Len(Nil1) - 6)
                            End If
                     End If
            Else
            
            If Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)) <> 0 Then
            Nil1 = Selection.Text
            kom = Terbilang2(Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)))
                grpAngka5 = Right(Nil1, 9)
                Urai = Terbilang(Val(Nil1))
                Selection.TypeText Text:=grpAngka5 & per & " (" & Urai & "koma " & kom & "persen" & ")"
                
             Else
             If Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)) <> 0 Then
             Nil1 = Selection.Text
             kom = Terbilang2(Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 0))) & Terbilang(Val(Mid(Nil1, InStr(1, Nil1, ",", vbTextCompare) + 1, 6)))
                grpAngka5 = Right(Nil1, 9)
                Urai = Terbilang(Val(Nil1))
                Selection.TypeText Text:=grpAngka5 & per & " (" & Urai & "koma " & kom & "persen" & ")"
                
             End If
            End If
            End If
        End If
    End If
'mess: MsgBox "Handling program atas terbilang berkoma kurang akurat. Mohon dicek kembali, jika terbilang tidak sesuai.. ketik secara manual", , "Attention"
End Sub
Sub PersegiUrai()
    Dim Nil1, _
        perse, _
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
            perse = " m² "
            Urai = Terbilang(Val(Nil1)) & "meter persegi"
            If Len(Nil1) <= 3 Then
            grpAngka5 = Right(Nil1, 3)
             Selection.TypeText Text:=grpAngka5 & perse & "(" & Urai & ")"
            Else
            grpAngka1 = Right(Nil1, 3)
            grpAngka2 = Right(Left(Nil1, Len(Nil1) - 3), 3)
            If Len(Nil1) >= 6 Then
                grpAngka3 = Left(Nil1, Len(Nil1) - 6)
            End If
            If Len(Nil1) <= 9 Then
                If Len(Nil1) <= 6 Then
                    Selection.TypeText Text:=grpAngka2 & "." & grpAngka1 & perse & " (" & Urai & ")"
                Else
                    Selection.TypeText Text:=grpAngka3 & "." & grpAngka2 & "." & grpAngka1 & perse & " (" & Urai & ")"
                End If
            Else
                grpAngka3 = Right(Left(Nil1, Len(Nil1) - 6), 3)
                grpAngka4 = Left(Nil1, Len(Nil1) - 9)
                Selection.TypeText Text:=grpAngka4 & "." & grpAngka3 & "." & grpAngka2 & "." & grpAngka1 & perse & " (" & Urai & ")"
            End If
        End If
        End If
    End If
End Sub
Sub tanggalUrai()
    Dim Nil1, _
        mNil, _
        Urai, _
        TglUrai, _
        PklJam, _
        PklMenit As String
    Dim CekChar, CekTitik As Long
    Selection.MoveLeft unit:=wdSentence, Count:=1, Extend:=wdExtend
    Nil1 = Selection.Text
    CekChar = InStr(1, Nil1, "-", vbTextCompare)
    CekTitik = InStr(1, Nil1, ".", vbTextCompare)
    If CekChar = 0 Then
        PklJam = Terbilang(Val(Left(Nil1, InStr(1, Nil1, ".", vbTextCompare))))
        PklMenit = Terbilang(Val(Mid(Nil1, InStr(1, Nil1, ".", vbTextCompare) + 1, 2)))
        If Val(Mid(Nil1, InStr(1, Nil1, ".", vbTextCompare) + 1, 2)) <> 0 Then
           Selection.TypeText Text:=Nil1 & " WIB (" & PklJam & "lewat " & PklMenit & "menit " & "Waktu Indonesia Barat" & ")"
            Else
                Selection.TypeText Text:=Nil1 & " WIB (" & PklJam & " Waktu Indonesia Barat" & ")"
        End If
    Else
        TglUrai = PenjabaranTanggal(Nil1)
        Selection.TypeText Text:=Nil1 & " (" & TglUrai & ")"
    End If
End Sub
