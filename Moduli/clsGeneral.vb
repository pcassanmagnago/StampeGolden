Imports System.Xml
Imports System.IO
Imports System.Collections

Public Class clsGeneral

    Public Shared Function ValidateCF(ByVal strCod As String) As Integer
        Dim Right() As Integer = New Integer(36) {0, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25}
        Dim Odd() As Integer = New Integer(36) {0, 1, 0, 5, 7, 9, 13, 15, 17, 19, 21, 1, 0, 5, 7, 9, 13, 15, 17, 19, 21, 2, 4, 18, 20, 11, 3, 6, 8, 12, 14, 16, 10, 22, 25, 24, 23}
        Dim Ctrl() As Char = New Char(26) {"", "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z"}
        Dim Car() As Char = New Char(36) {"", "0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "A", "B", "C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W", "X", "Y", "Z"}
        Dim i As Integer
        Dim j As Integer
        Dim intSum As Integer = 0
        Dim intIndex As Integer

        If strCod.Length = 16 Then
            For i = 1 To strCod.Length - 1
                For j = 1 To Car.Length
                    If UCase(strCod.Chars(i - 1)) = UCase(Car(j)) Then
                        intIndex = j
                        Exit For
                    End If
                Next j

                If i Mod 2 = 0 Then  'pari
                    intSum = intSum + Right(intIndex)
                Else                'dispari
                    intSum = intSum + Odd(intIndex)
                End If
            Next i
            intSum = intSum Mod 26
            If UCase(strCod.Chars(15)) = UCase(Ctrl(intSum + 1)) Then
                Return 0
            Else
                Return -1
            End If
        Else
            Return -1
        End If

        Return 0

    End Function

    Public Shared Function ValidatePI(ByVal strPIva As String) As Integer
        Dim i As Integer
        Dim intSum As Integer = 0
        Dim intApp As Integer

        If strPIva.Length = 11 Then
            For i = 0 To strPIva.Length - 2
                If (i + 1) Mod 2 = 0 Then 'pari
                    intApp = Integer.Parse(strPIva.Chars(i)) * 2
                    If intApp > 10 Then
                        intApp = (intApp \ 10) + (intApp - (intApp \ 10) * 10)
                    End If
                    intSum = intSum + intApp
                Else 'dispari
                    intSum = intSum + Integer.Parse(strPIva.Chars(i))
                End If
            Next i
            intSum = 10 - (intSum - (intSum \ 10) * 10)
            intSum = (intSum - (intSum \ 10) * 10)
            If intSum = Integer.Parse(strPIva.Chars(10)) Then
                Return 0
            Else
                Return -1
            End If
        Else
            Return -1
        End If

        Return 0

    End Function

    Public Shared Function Apici(ByVal strStringa As String) As String

        If strStringa Is Nothing Then strStringa = ""

        Return strStringa.Replace("'", "''")

    End Function

    Public Shared Function setValue(ByVal strStringa As String, ByVal strDefaultValue As String) As String
        If strStringa Is Nothing Then
            Return strDefaultValue
        End If
        If strStringa.Trim = "" Then
            Return strDefaultValue
        End If
        Return strStringa
    End Function

    Public Shared Function NumeroInLettere(ByVal Numero As Decimal) As String
        Numero = FormatNumber(Numero, 2)
        If Numero = 0 Then NumeroInLettere = "Zero" : Exit Function
        Dim Frazione1, Frazione2, Frazione3, Esp As Integer
        Dim InLettere As String
        Dim Temp As Double
        Static Cifra(28) As String
        Cifra(1) = ""
        Cifra(2) = "uno"
        Cifra(3) = "due"
        Cifra(4) = "tre"
        Cifra(5) = "quattro"
        Cifra(6) = "cinque"
        Cifra(7) = "sei"
        Cifra(8) = "sette"
        Cifra(9) = "otto"
        Cifra(10) = "nove"
        Cifra(11) = "dieci"
        Cifra(12) = "undici"
        Cifra(13) = "dodici"
        Cifra(14) = "tredici"
        Cifra(15) = "quattordici"
        Cifra(16) = "quindici"
        Cifra(17) = "sedici"
        Cifra(18) = "diciassette"
        Cifra(19) = "diciotto"
        Cifra(20) = "diciannove"
        Cifra(21) = "venti"
        Cifra(22) = "trenta"
        Cifra(23) = "quaranta"
        Cifra(24) = "cinquanta"
        Cifra(25) = "sessanta"
        Cifra(26) = "settanta"
        Cifra(27) = "ottanta"
        Cifra(28) = "novanta"

        For Esp = 3 To 0 Step -1
            Temp = Numero / 1000 ^ Esp
            Frazione1 = Int(Temp)
            If Frazione1 > 0 Then
                Frazione2 = Frazione1
                If Frazione2 > 99 Then
                    Temp = Frazione2 / 100
                    Frazione3 = Int(Temp)
                    Frazione2 = Frazione2 - Frazione3 * 100
                    If Frazione3 = 1 Then
                        InLettere = InLettere + "cento"
                    Else
                        InLettere = InLettere + Cifra(Frazione3 + 1) + "cento"
                    End If
                End If
                If Frazione2 <= 20 Then
                    InLettere = InLettere + Cifra(Frazione2 + 1)
                Else
                    Temp = Frazione2 / 10
                    Frazione3 = Int(Temp)
                    InLettere = InLettere + Cifra(Frazione3 + 19)
                    Frazione2 = Frazione2 - Frazione3 * 10
                    If Frazione2 = 1 Or Frazione2 = 8 Then
                        InLettere = Left(InLettere, Len(InLettere) - 1)
                    End If
                    InLettere = InLettere + Cifra(Frazione2 + 1)
                End If
                Select Case Esp
                    Case 1
                        If Frazione1 = 1 Then
                            InLettere = Left(InLettere, Len(InLettere) - 3) + "mille"
                        Else
                            InLettere = InLettere + "mila"
                        End If
                    Case 2
                        If Frazione1 = 1 Then
                            InLettere = Left(InLettere, Len(InLettere) - 3) + "unmilione"
                        Else
                            InLettere = InLettere + "milioni"
                        End If
                    Case 3
                        If Frazione1 = 1 Then
                            InLettere = "unmiliardo"
                        Else
                            InLettere = InLettere + "miliardi"
                        End If
                End Select
                Numero = Numero - Frazione1 * 1000 ^ Esp
            End If
        Next

        ' ## 15/12/2007 - Simone - Aggiungo alla fine la cifra dei decimali ##

        Dim strNumero As String = Decimal.Parse(FormatNumber(Numero, 2)).ToString

        If strNumero = "0" Then
            InLettere = InLettere + "/00"
        Else
            If Not IsDBNull(strNumero.Split(",")(1)) Then
                If strNumero.Split(",")(1).Length = 2 Then
                    InLettere = InLettere + "/" + strNumero.Split(",")(1).ToString
                Else
                    InLettere = InLettere + "/" + strNumero.Split(",")(1).ToString + "0"
                End If
            End If

        End If

        Return InLettere
    End Function




End Class
