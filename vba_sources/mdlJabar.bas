Attribute VB_Name = "mdlJabar"
Option Explicit
Public StatCari, StatTampil, SimUpdate As Boolean
Public sql As String
Public Atas, Kiri As Long
Public Function BlnPendek(ByVal xBln As String) As String
    Select Case xBln
        Case "01"
            BlnPendek = "Jan"
        Case "02"
            BlnPendek = "Peb"
        Case "03"
            BlnPendek = "Mar"
        Case "04"
            BlnPendek = "Apr"
        Case "05"
            BlnPendek = "Mei"
        Case "06"
            BlnPendek = "Jun"
        Case "07"
            BlnPendek = "Jul"
        Case "08"
            BlnPendek = "Agust"
        Case "09"
            BlnPendek = "Sept"
        Case "10"
            BlnPendek = "Okt"
        Case "11"
            BlnPendek = "Nov"
        Case "12"
            BlnPendek = "Des"
    End Select
End Function
Public Function CariBln(ByVal xBln As String) As String
    Select Case xBln
        Case "01"
            CariBln = "Januari"
        Case "02"
            CariBln = "Februari"
        Case "03"
            CariBln = "Maret"
        Case "04"
            CariBln = "April"
        Case "05"
            CariBln = "Mei"
        Case "06"
            CariBln = "Juni"
        Case "07"
            CariBln = "Juli"
        Case "08"
            CariBln = "Agustus"
        Case "09"
            CariBln = "September"
        Case "10"
            CariBln = "Oktober"
        Case "11"
            CariBln = "November"
        Case "12"
            CariBln = "Desember"
    End Select
End Function
Public Function BlnKeAngka(ByVal xBln As String) As String
    Select Case xBln
        Case "Januari"
            BlnKeAngka = "01"
        Case "Februari"
            BlnKeAngka = "02"
        Case "Maret"
            BlnKeAngka = "03"
        Case "April"
            BlnKeAngka = "04"
        Case "Mei"
            BlnKeAngka = "05"
        Case "Juni"
            BlnKeAngka = "06"
        Case "Juli"
            BlnKeAngka = "07"
        Case "Agustus"
            BlnKeAngka = "08"
        Case "September"
            BlnKeAngka = "09"
        Case "Oktober"
            BlnKeAngka = "10"
        Case "November"
            BlnKeAngka = "11"
        Case "Desember"
            BlnKeAngka = "12"
    End Select
End Function

Public Function Terbilang(ByVal x As Double) As String
 Dim Isi As Double
 Dim teks As String
 Dim bagian As String
 Dim i As Integer
 Dim tanda As Boolean
 Dim letak(5)
    letak(1) = "ribu "
    letak(2) = "juta "
    letak(3) = "miliar "
    letak(4) = "triliun "
 If (x = 0) Then
    Terbilang = "nol "
    Exit Function
 End If
 If (x < 2000) Then
    tanda = True
 End If
 teks = ""
 If (x >= 1E+15) Then
    Terbilang = "Nilai terlalu besar"
    Exit Function
 End If
 For i = 4 To 1 Step -1
    Isi = Int(x / (10 ^ (3 * i)))
    If (Isi > 0) Then
        bagian = ratusan(Isi, tanda)
        teks = teks & bagian & letak(i)
    End If
    x = x - Isi * (10 ^ (3 * i))
 Next
 teks = teks & ratusan(x, False)
 Terbilang = teks
 End Function
 
Public Function NilAngka(ByVal mNil As String)
    Dim Nil1, Nil2, Nil3, Nil4, Nil5 As String
    On Error Resume Next
    If IsNull(mNil) Then
    NilAngka = "Masih Kosong"
    Else
    Nil1 = Replace(mNil, "Rp.", "")
    Nil2 = Replace(Nil1, ".", "")
    Nil3 = Replace(Nil2, " ", "")
    Nil4 = Replace(Nil3, "-", "")
    Nil5 = Replace(Nil4, ",", "")
    NilAngka = Nil5
    End If
End Function
 Function ratusan(ByVal y As Double, ByVal flag As Boolean) As String
    Dim tmp As Double
    Dim bilang As String
    Dim bag As String
    Dim j As Integer
    Dim angka(9)
        angka(1) = "se"
        angka(2) = "dua "
        angka(3) = "tiga "
        angka(4) = "empat "
        angka(5) = "lima "
        angka(6) = "enam "
        angka(7) = "tujuh "
        angka(8) = "delapan "
        angka(9) = "sembilan "
    Dim posisi(2)
        posisi(1) = "puluh "
        posisi(2) = "ratus "
    bilang = ""
    For j = 2 To 1 Step -1
        tmp = Int(y / (10 ^ j))
        If (tmp > 0) Then
            bag = angka(tmp)
            If (j = 1 And tmp = 1) Then
                y = y - tmp * 10 ^ j
                If (y >= 1) Then
                    posisi(j) = "belas "
                Else
                    angka(y) = "se"
                End If
                bilang = bilang & angka(y) & posisi(j)
                ratusan = bilang
                Exit Function
            Else
                bilang = bilang & bag & posisi(j)
            End If
        End If
        y = y - tmp * 10 ^ j
    Next
    If (flag = False) Then
        angka(1) = "satu "
    End If
        bilang = bilang & angka(y)
        ratusan = bilang
 End Function
Function ratusan2(ByVal y As Double, ByVal flag As Boolean) As String
    'Dim mess As String
    Dim tmp As Double
    Dim bilang As String
    Dim bag As String
    Dim j As Integer
    Dim angka(9)
        angka(1) = "satu "
        angka(2) = "dua "
        angka(3) = "tiga "
        angka(4) = "empat "
        angka(5) = "lima "
        angka(6) = "enam "
        angka(7) = "tujuh "
        angka(8) = "delapan "
        angka(9) = "sembilan "
    Dim posisi(2)
        posisi(1) = ""
        posisi(2) = ""
    bilang = ""
    For j = 2 To 1 Step -1
        tmp = Int(y / (10 ^ j))
        If (tmp > 0) Then
            On Error GoTo mess
            bag = angka(tmp)
            If (j = 1 And tmp = 1) Then
                y = y - tmp * 10 ^ j
                If (y = 1) Then
                   posisi(j) = "satu "
                Else
                    angka(y) = "satu "
                End If
                bilang = bilang & angka(y) & posisi(j)
                ratusan2 = bilang
                Exit Function
            Else
                bilang = bilang & bag & posisi(j)
            End If
        End If
        y = y - tmp * 10 ^ j
    Next
    If (flag = False) Then
        angka(1) = "satu "
    End If
        bilang = bilang & angka(y)
        ratusan2 = bilang
mess:  MsgBox "Handling program atas terbilang berkoma mungkin kurang akurat. Mohon dicek kembali, ketik secara manual jika terbilang tidak sesuai.", , "Informasi"
 End Function
 Public Function Terbilang2(ByVal x As Double) As String
 Dim Isi As Double
 Dim teks As String
 Dim bagian As String
 Dim i As Integer
 Dim tanda As Boolean
 Dim letak(5)
    letak(1) = ""
    letak(2) = ""
    letak(3) = ""
    letak(4) = ""
 If (x = 0) Then
    Terbilang2 = "nol "
    If (x = 1) Then
         Terbilang2 = "satu "
    End If
    Exit Function
 End If
 If (x < 2000) Then
    tanda = True
 End If
 teks = ""
 If (x >= 1E+15) Then
    Terbilang2 = "Nilai terlalu besar"
    Exit Function
 End If
 'For i = 4 To 1 Step -1
 '   Isi = Int(x / (10 ^ (3 * i)))
 '   If (Isi > 0) Then
 '       bagian = ratusan2(Isi, tanda)
 '       teks = teks & bagian & letak(i)
 '   End If
 '   x = x - Isi * (10 ^ (3 * i))
 'Next
 teks = teks & ratusan2(x, False)
 Terbilang2 = teks
 End Function
Public Function PenjabaranTanggal(ByVal TglInput As String)
    On Error Resume Next
    Dim Tgl, Bln, Thn, mTgl, angka, mBln, t, mTglAngka As String
    Dim TglAngka As Double
    Dim xTanggal As Date
    Dim teks, Teks2 As String
    Dim ArrBln(12) As String
    ArrBln(1) = "Januari"
    ArrBln(2) = "Februari"
    ArrBln(3) = "Maret"
    ArrBln(4) = "April"
    ArrBln(5) = "Mei"
    ArrBln(6) = "Juni"
    ArrBln(7) = "Juli"
    ArrBln(8) = "Agustus"
    ArrBln(9) = "September"
    ArrBln(10) = "Oktober"
    ArrBln(11) = "November"
    ArrBln(12) = "Desember"
        mBln = Mid(TglInput, InStr(TglInput, "-") + 1, InStrRev(TglInput, "-") - InStr(TglInput, "-") - 1)
        Bln = ArrBln(mBln) & " "
        angka = Mid(TglInput, InStrRev(TglInput, "-") + 1, 4)
        teks = Terbilang(angka)
        TglAngka = Mid(TglInput, 1, InStr(TglInput, "-") - 1)
        Teks2 = Terbilang(TglAngka)
        PenjabaranTanggal = RTrim(Teks2 & Bln & teks)      'Model 1 angka (penjabaran angka)
        'PenjabaranTanggal = TglAngka & " (" & Trim(Teks2) & ") " & Bln & " " & angka & " (" & Trim(teks) & ")"      'Model 2 (Pisah2)
End Function
Public Function NamaHari(ByVal intHari As Integer) As String
    Dim mHari
    Select Case intHari
        Case 1
            NamaHari = "Minggu"
        Case 2
            NamaHari = "Senin"
        Case 3
            NamaHari = "Selasa"
        Case 4
            NamaHari = "Rabu"
        Case 5
            NamaHari = "Kamis"
        Case 6
            NamaHari = "Jumat"
        Case 7
            NamaHari = "Sabtu"
    End Select
End Function

