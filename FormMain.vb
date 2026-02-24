Imports System.IO
Imports CrystalDecisions.Shared
Imports CrystalDecisions.CrystalReports.Engine
Imports System.Configuration
Imports Tamir.SharpSsh
Imports System.Net

Public Class FormMain

    Protected bAlimentare As Boolean
    Protected bNonAlimentare As Boolean
    Protected bUnico As Boolean

    Private Sub Form1_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load


        Log("iniziostampe", "inizio")
        ' Imposta una cartella TEMP custom per Crystal Reports
        Dim customTempPath As String = System.Configuration.ConfigurationSettings.AppSettings("PathEsportaReport").ToString & "Temp\"
        If Not System.IO.Directory.Exists(customTempPath) Then
            System.IO.Directory.CreateDirectory(customTempPath)
        End If

        ' Forza le variabili d'ambiente TEMP e TMP
        Environment.SetEnvironmentVariable("TEMP", customTempPath)
        Environment.SetEnvironmentVariable("TMP", customTempPath)

        System.IO.File.AppendAllText(System.Configuration.ConfigurationSettings.AppSettings("PathEsportaReport").ToString & "debug_export.log", "TEMP impostato a: " & Environment.GetEnvironmentVariable("TEMP") & vbCrLf)
        EsportaTutto()
        Log("finestampe", "inizio")
        Me.Close()
    End Sub

    Private Sub EsportaTutto()
        Dim oSelect As clsSelect
        Dim ds As New DataSet
        Dim intCount As Integer
        Dim Anno As String = ""
        Dim Numero As String = "0"
        Dim Tipo As String = ""
        Dim strTipoDoc As String = ""
        Dim oReport As frmReport



        oSelect = New clsSelect(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        'oSelect.Text = "SELECT top 25000 Anno,Numero,Tipo FROM TestateDoc where Tipo in ('FV','SCO','NTC','LC','FVES','NTCES') and (isnull(Esportato,0)=0 or isnull(Inviato,0)=0)  and totale is not null and DataOra>= '20260125'"
        oSelect.Text = "SELECT top 25000 Anno,Numero,Tipo FROM TestateDoc where Tipo in ('FV','SCO','NTC','LC','FVES','NTCES') and (isnull(Inviato,0)=0)  and totale is not null and DataOra>= '20260125'"
        ds.Clear()
        Dim i As Integer = 0

        If oSelect.Execute(ds, intCount) = 0 Then

            If intCount > 0 Then

                For i = 0 To intCount - 1

                    Anno = ds.Tables(0).Rows(i).Item("Anno")
                    Numero = ds.Tables(0).Rows(i).Item("Numero")
                    Tipo = ds.Tables(0).Rows(i).Item("Tipo")

                    Select Case Tipo
                        Case "BOL"
                            strTipoDoc = "BOLLA"
                        Case "FV"
                            strTipoDoc = "FATTURA"
                        Case "SCO"
                            strTipoDoc = "SCONTRINO"
                        Case "FIERA"
                            strTipoDoc = "FIERA"
                        Case "CORSI"
                            strTipoDoc = "CORSI"
                        Case "LC"
                            strTipoDoc = "LC"
                        Case "NTC"
                            strTipoDoc = "NTC"
                        Case "FVES"
                            strTipoDoc = "FVES"
                        Case "NTCES"
                            strTipoDoc = "NTCES"

                    End Select

                    oReport = New frmReport
                    oReport.Anno = Anno
                    oReport.Numero = Numero
                    oReport.Report = strTipoDoc

                    'stampaPiking(Anno, Numero, Tipo)


                Next
            End If
        Else
            Dim a As String = oSelect.Log
            'MsgBox("query non eseguita: " & a)
        End If
    End Sub

    Private Sub stampaPiking(ByVal intAnno As Integer, ByVal intNum As Integer, ByVal strTipo As String)
        Dim oReport As New frmReport


        oReport.Anno = intAnno
        oReport.Numero = intNum
        oReport.Tipo = strTipo



        bAlimentare = False
        bNonAlimentare = False
        bUnico = False
        isDocumentoMisto(intAnno, intNum, strTipo)
        If bUnico Then

            oReport.Magazzino = "M3"
            oReport.SelectionFormula = "{TestateDoc.Anno} = '" & intAnno & "' and  {TestateDoc.Tipo} = '" & strTipo & "' and {TestateDoc.Numero} =" & intNum
            oReport.Report = "PRELIEVOPACCHIORIZZONTALE"
        Else
            If bAlimentare And bNonAlimentare Then

                oReport.SelectionFormula = "{TestateDoc.Anno} = '" & intAnno & "' and  {TestateDoc.Tipo} = '" & strTipo & "' and {TestateDoc.Numero} =" & intNum
                oReport.Report = "PRELIEVOMISTOUBIC"
            Else
                If bNonAlimentare Then

                    oReport.SelectionFormula = "{TestateDoc.Anno} = '" & intAnno & "' and  {TestateDoc.Tipo} = '" & strTipo & "' and {TestateDoc.Numero} =" & intNum
                    oReport.Report = "PRELIEVONONALIMENTARIUBIC"
                ElseIf bAlimentare Then

                    oReport.SelectionFormula = "{TestateDoc.Anno} = '" & intAnno & "' and  {TestateDoc.Tipo} = '" & strTipo & "' and {TestateDoc.Numero} =" & intNum
                    oReport.Report = "PRELIEVOALIMENTARIUBIC"
                End If

            End If
        End If

    End Sub

    Private Function isDocumentoMisto(ByVal strAnno As String, ByVal strNumero As String, ByVal strTipo As String) As Boolean
        Dim oSelect As clsSelect
        Dim ds As New DataSet
        Dim intCount As Integer
        Dim i As Integer
        Dim flag As Boolean

        oSelect = New clsSelect(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        oSelect.Text = "Select * from v_RigheDocStampaAlimentari where Anno='" & strAnno & "' and Numero=" & strNumero & " and Tipo='" & strTipo & "' and ( Notizia<>'OMAGGIO' or  Notizia='OMAGGIO' and flgSoloOmaggi=1 ) and FlagServizio<>'S'"
        ds.Clear()

        If oSelect.Execute(ds, intCount) = 0 Then
            If intCount > 0 Then
                flag = True
                bAlimentare = True
            Else
                flag = False
            End If
        Else
            flag = False
        End If

        oSelect = New clsSelect(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        oSelect.Text = "Select * from v_RigheDocStampaNonAlimentari where Anno='" & strAnno & "' and Numero=" & strNumero & " and Tipo='" & strTipo & "' and ( Notizia<>'OMAGGIO' or  Notizia='OMAGGIO' and flgSoloOmaggi=1 )and FlagServizio<>'S'"
        ds.Clear()

        If oSelect.Execute(ds, intCount) = 0 Then
            If intCount > 0 Then
                If flag = False Then
                    flag = False
                Else
                    flag = True
                End If
                bNonAlimentare = True
            Else
                flag = False
            End If
        Else
            flag = False
        End If

        oSelect = New clsSelect(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        oSelect.Text = "select * from T_PACCHI_OrdMacroPrel with(nolock) where AnnoDoc ='" & strAnno & "' and numerodoc=" & strNumero & " and tipodoc='" & strTipo & "' and Deposito ='M3'"
        ds.Clear()

        If oSelect.Execute(ds, intCount) = 0 Then
            If intCount > 0 Then
                bUnico = True
            Else
                bUnico = False
            End If
        Else
            bUnico = False
        End If

        Return flag
    End Function



End Class
