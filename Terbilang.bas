Attribute VB_Name = "ModTerbilang"
Option Explicit

' =TERBILANG(A1)    -> Tujuh ribu lima ratus rupiah
' =TERBILANG(A1,1)  -> TUJUH RIBU LIMA RATUS RUPIAH
' =TERBILANG(A1,2)  -> Tujuh Ribu Lima Ratus Rupiah
Public Function TERBILANG(ByVal n As Double, Optional ByVal gaya As Integer = 0) As String
    Dim x As Double, hasil As String
    x = Int(Abs(n))
    If x >= 1E+15 Then
        TERBILANG = "angka terlalu besar"
        Exit Function
    End If
    If x = 0 Then hasil = "nol" Else hasil = Application.Trim(Sebut(x))
    If n < 0 And x > 0 Then hasil = "minus " & hasil
    hasil = hasil & " rupiah"
    Select Case gaya
        Case 1: TERBILANG = UCase(hasil)
        Case 2: TERBILANG = StrConv(hasil, vbProperCase)
        Case Else: TERBILANG = UCase(Left(hasil, 1)) & Mid(hasil, 2)
    End Select
End Function

Private Function Sebut(ByVal n As Double) As String
    Dim a
    a = Array("", "satu", "dua", "tiga", "empat", "lima", "enam", _
              "tujuh", "delapan", "sembilan", "sepuluh", "sebelas")
    Select Case n
        Case Is < 12: Sebut = a(n)
        Case Is < 20: Sebut = a(n - 10) & " belas"
        Case Is < 100: Sebut = Bagi(n, 10, "puluh")
        Case Is < 200: Sebut = "seratus " & Sebut(n - 100)
        Case Is < 1000: Sebut = Bagi(n, 100, "ratus")
        Case Is < 2000: Sebut = "seribu " & Sebut(n - 1000)
        Case Is < 1000000#: Sebut = Bagi(n, 1000, "ribu")
        Case Is < 1000000000#: Sebut = Bagi(n, 1000000#, "juta")
        Case Is < 1000000000000#: Sebut = Bagi(n, 1000000000#, "miliar")
        Case Else: Sebut = Bagi(n, 1000000000000#, "triliun")
    End Select
End Function

Private Function Bagi(ByVal n As Double, ByVal d As Double, ByVal nama As String) As String
    Dim q As Double
    q = Int(n / d)
    Bagi = Sebut(q) & " " & nama & " " & Sebut(n - q * d)
End Function
