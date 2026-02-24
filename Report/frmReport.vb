Imports CrystalDecisions.Shared
Imports CrystalDecisions.CrystalReports.Engine
Imports System.Configuration
Imports Tamir.SharpSsh
Imports System.Threading

Public Class frmReport
    Inherits System.Windows.Forms.Form

#Region " ## Variabili ## "
    Private strAnno As String
    Private intNumero As String
    Private strReport As String
    Private strSelFormula As String
    Private strSelFormulaLIVAACQ As String
    Private strSelFormulaLIVAVEN As String
    Private bolIncludiRegistri As Boolean = False
    Private strCodCliente As String
    Private strTipo As String
    Private strPDFPath As String
    Private strMagazzino As String
    Private bNonStampare As Boolean = False
    Private bNonEsportare As Boolean = False
#End Region

#Region " ## Proprietà ## "

    Public Property SelectionFormula() As String
        Get

        End Get
        Set(ByVal Value As String)
            strSelFormula = Value
        End Set
    End Property
    Public Property IncludiRegistri() As Boolean
        Get

        End Get
        Set(ByVal Value As Boolean)
            bolIncludiRegistri = Value
        End Set
    End Property
    Public Property SelectionFormulaLIVAACQ() As String
        Get

        End Get
        Set(ByVal Value As String)
            strSelFormulaLIVAACQ = Value
        End Set
    End Property
    Public Property SelectionFormulaLIVAVEN() As String
        Get

        End Get
        Set(ByVal Value As String)
            strSelFormulaLIVAVEN = Value
        End Set
    End Property
    Public Property Anno() As String
        Get
            Return strAnno
        End Get
        Set(ByVal Value As String)
            strAnno = Value
        End Set
    End Property
    Public Property Numero() As Integer
        Get
            Return intNumero
        End Get
        Set(ByVal Value As Integer)
            intNumero = Value
        End Set
    End Property
    Public Property Tipo() As String
        Get
            Return strTipo
        End Get
        Set(ByVal Value As String)
            strTipo = Value
        End Set
    End Property
    Public Property Report() As String
        Get
            Return strReport
        End Get
        Set(ByVal Value As String)
            strReport = Value
            If strReport <> "" Then
                Visualizza()
            End If
        End Set
    End Property
    Public Property CodCliente() As String
        Get
            Return strCodCliente
        End Get
        Set(ByVal Value As String)
            strCodCliente = Value
        End Set
    End Property
    Public WriteOnly Property NonStampare()
        Set(ByVal value)
            bNonStampare = value
        End Set
    End Property
    Public WriteOnly Property NonEsportare()
        Set(ByVal value)
            bNonEsportare = value
        End Set
    End Property
    Public Property Magazzino() As String
        Get
            Return strMagazzino
        End Get
        Set(ByVal Value As String)
            strMagazzino = Value
        End Set
    End Property
#End Region

#Region " Codice generato da Progettazione Windows Form "

    Public Sub New()
        MyBase.New()

        'Chiamata richiesta da Progettazione Windows Form.
        InitializeComponent()

        'Aggiungere le eventuali istruzioni di inizializzazione dopo la chiamata a InitializeComponent()

    End Sub

    'Form esegue l'override del metodo Dispose per pulire l'elenco dei componenti.
    Protected Overloads Overrides Sub Dispose(ByVal disposing As Boolean)
        If disposing Then
            If Not (components Is Nothing) Then
                components.Dispose()
            End If
        End If
        MyBase.Dispose(disposing)
    End Sub

    'Richiesto da Progettazione Windows Form
    Private components As System.ComponentModel.IContainer

    'NOTA: la procedura che segue è richiesta da Progettazione Windows Form.
    'Può essere modificata in Progettazione Windows Form.  
    'Non modificarla nell'editor del codice.
    Friend WithEvents rptView As CrystalDecisions.Windows.Forms.CrystalReportViewer
    <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(frmReport))
        Me.rptView = New CrystalDecisions.Windows.Forms.CrystalReportViewer
        Me.SuspendLayout()
        '
        'rptView
        '
        Me.rptView.ActiveViewIndex = -1
        Me.rptView.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle
        Me.rptView.DisplayGroupTree = False
        Me.rptView.Dock = System.Windows.Forms.DockStyle.Fill
        Me.rptView.EnableDrillDown = False
        Me.rptView.Location = New System.Drawing.Point(0, 0)
        Me.rptView.Name = "rptView"
        Me.rptView.SelectionFormula = ""
        Me.rptView.Size = New System.Drawing.Size(822, 578)
        Me.rptView.TabIndex = 0
        Me.rptView.ViewTimeSelectionFormula = ""
        '
        'frmReport
        '
        Me.AutoScaleBaseSize = New System.Drawing.Size(5, 13)
        Me.ClientSize = New System.Drawing.Size(822, 578)
        Me.Controls.Add(Me.rptView)
        Me.Icon = CType(resources.GetObject("$this.Icon"), System.Drawing.Icon)
        Me.Name = "frmReport"
        Me.Text = "GM 2005 - Stampa Documenti"
        Me.WindowState = System.Windows.Forms.FormWindowState.Maximized
        Me.ResumeLayout(False)

    End Sub

#End Region

#Region " ## Funzioni Generiche ## "

    Private Sub callGetElencoScadenze(ByVal codice As String)
        Dim oExecScad As New clsInsert
        Dim intCountDelete As Integer = 0
        oExecScad.Text = "DELETE  FROM tmp_ScadenzeDoc where utente='" + Utente + "'"
        oExecScad.Execute(intCountDelete)

        Dim oSelectDatiDocumento As New clsSelect
        Dim ds As New DataSet
        Dim sql As String
        Dim intCount As Integer = 0
        Dim CodPagamento As String = ""
        Dim DataFattura As New DateTime
        Dim importoFattura As Double = 0
        Dim importoIva As Double = 0
        sql = "SELECT * FROM TestateDoc WHERE ANNO='" & _
        strAnno & "' AND TIPO='" & codice & _
        "' AND NUMERO= " & intNumero.ToString
        oSelectDatiDocumento.Text = sql
        If oSelectDatiDocumento.Execute(ds, intCount) = 0 Then
            If intCount > 0 Then
                CodPagamento = ds.Tables(0).Rows(0).Item("CodPagamento")
                DataFattura = ds.Tables(0).Rows(0).Item("Data")
                importoFattura = ds.Tables(0).Rows(0).Item("totale")
                If IsDBNull(ds.Tables(0).Rows(0).Item("ImpAliquota")) = True Then
                    importoIva = 0
                Else
                    importoIva = ds.Tables(0).Rows(0).Item("ImpAliquota")
                End If
            End If
        End If

        Dim oExecInsertTmpScadenze As New clsInsert
        intCount = 0
        oExecInsertTmpScadenze.Text = "insert into tmp_ScadenzeDoc" + _
                 " select '" + Utente + "' as utente,*  from   dbo.getelencopagamenti('" & _
                 DataFattura.ToString("dd/MM/yyyy") & "'," & _
                 Replace(importoFattura.ToString, ",", ".") & "," & _
                 Replace(importoIva.ToString, ",", ".") & ", '" & CodPagamento & "','" & _
                 codice & "')"

        oExecInsertTmpScadenze.Execute(intCount)
    End Sub
    Private Function getElencoSezioni() As Collection
        Dim sezione As New Collection

        Dim oSelect As New clsSelect
        Dim ds As New DataSet
        Dim sql As String
        Dim intCount As Integer = 0
        Dim i As Integer
        sql = "SELECT codice FROM c_sezioni"
        oSelect.Text = sql
        If oSelect.Execute(ds, intCount) = 0 Then
            If intCount > 0 Then
                For i = 1 To intCount
                    sezione.Add(ds.Tables(0).Rows(i - 1).Item("Codice"))
                Next
            End If
        End If

        Return sezione
    End Function

#Region " ## Visualizza ## "
    Private Sub Visualizza()

        Dim MyReport As Object
        Dim subRepDoc As New ReportDocument

        Dim sezioni As Collection = New Collection
        Try
            Select Case strReport.ToUpper

                Case "FATTURA"
                    callGetElencoScadenze("FV")
                    MyReport = New rptFatturaOld
                    strTipo = "FV"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "NTC"
                    callGetElencoScadenze("NTC")
                    MyReport = New rptFatturaOld
                    strTipo = "NTC"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "BOLLA"
                    callGetElencoScadenze("BOL")
                    MyReport = New rptFatturaOld
                    strTipo = "BOL"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "BDEP"
                    callGetElencoScadenze("BDEP")
                    MyReport = New rptFatturaOld
                    strTipo = "BDEP"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "SCONTRINO"
                    callGetElencoScadenze("SCO")

                    MyReport = New rptFatturaOld
                    strTipo = "SCO"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "BAS"
                    callGetElencoScadenze("BAS")

                    MyReport = New rptFatturaOld
                    strTipo = "BAS"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "LC"
                    callGetElencoScadenze("LC")
                    MyReport = New rptFatturaOld

                    strTipo = "LC"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "BASNTC"
                    callGetElencoScadenze("BASNTC")
                    MyReport = New rptFatturaOld
                    strTipo = "BASNTC"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "FVES"
                    callGetElencoScadenze("FVES")
                    MyReport = New rptFatturaOld
                    strTipo = "FVES"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "NTCES"
                    callGetElencoScadenze("NTCES")
                    MyReport = New rptFatturaOld
                    strTipo = "NTCES"
                    MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and            {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                Case "PRELIEVOALIMENTARIUBIC"
                    'MyReport = New rptPrelievoAlimentariOrdinato
                    'MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                    MyReport = New rptPrelievoPacchiOrizzontaleOrdinato
                    MyReport.RecordSelectionFormula = "{V_PACCHI_TestataStampa.Anno} = '" & strAnno & "' and  {V_PACCHI_TestataStampa.Tipo} = '" & strTipo & "' and {V_PACCHI_TestataStampa.Numero} =" & intNumero & " and {V_PACCHI_TestataStampa.Magazzino} ='M2'"
                Case "PRELIEVONONALIMENTARIUBIC"
                    'MyReport = New rptPrelievoOrdinato
                    'MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                    MyReport = New rptPrelievoPacchiOrizzontaleOrdinato
                    MyReport.RecordSelectionFormula = "{V_PACCHI_TestataStampa.Anno} = '" & strAnno & "' and  {V_PACCHI_TestataStampa.Tipo} = '" & strTipo & "' and {V_PACCHI_TestataStampa.Numero} =" & intNumero & " and {V_PACCHI_TestataStampa.Magazzino} ='M'"
                Case "PRELIEVOMISTOUBIC"
                    'MyReport = New rptPrelievoOrdinato
                    'MyReport.RecordSelectionFormula = "{v_TestateDocStampa.Tipo} = '" & strTipo & "' and {v_TestateDocStampa.Anno} = '" & strAnno & "' and {v_TestateDocStampa.Numero} = " & intNumero & ""
                    MyReport = New rptPrelievoPacchiOrizzontaleMisto
                    MyReport.RecordSelectionFormula = "{V_PACCHI_TestataStampa.Anno} = '" & strAnno & "' and  {V_PACCHI_TestataStampa.Tipo} = '" & strTipo & "' and {V_PACCHI_TestataStampa.Numero} =" & intNumero
                Case "PRELIEVOPACCHIORIZZONTALE"
                    MyReport = New rptPrelievoPacchiOrizzontale
                    'MyReport = New rptOrdiniFcPacchi
                    MyReport.RecordSelectionFormula = "{V_PACCHI_TestataStampa.Anno} = '" & strAnno & "' and  {V_PACCHI_TestataStampa.Tipo} = '" & strTipo & "' and {V_PACCHI_TestataStampa.Numero} =" & intNumero & " and {V_PACCHI_TestataStampa.Magazzino} ='" & strMagazzino & "'"

            End Select

            Dim crSections As Sections
            Dim crSection As Section
            Dim crReportObjects As ReportObjects
            Dim crReportObject As ReportObject
            Dim crSubreportObject As SubreportObject
            Dim crDatabase As Database
            Dim crTables As Tables
            Dim crTable As Table
            Dim crLogOnInfo As TableLogOnInfo
            Dim crConnInfo As New ConnectionInfo

            Dim SottoSottoReport As ReportDocument

            crDatabase = MyReport.Database
            crTables = crDatabase.Tables

            'Loop through each table and set the connection info 
            'Pass the connection info to the logoninfo object then apply the 
            'logoninfo to the main report 

            For Each crTable In crTables
                With crConnInfo
                    .ServerName = strDBServer
                    .DatabaseName = strDBDatabase
                    .UserID = strDBUser
                    .Password = strDBPassword
                End With
                crLogOnInfo = crTable.LogOnInfo
                crLogOnInfo.ConnectionInfo = crConnInfo
                crTable.ApplyLogOnInfo(crLogOnInfo)
                crTable.Location = strDBDatabase & ".dbo." & crTable.Location.Substring(crTable.Location.LastIndexOf(".") + 1)
            Next

            'Set the sections collection with report sections 
            crSections = MyReport.ReportDefinition.Sections

            'Loop through each section and find all the report objects 
            'Loop through all the report objects to find all subreport objects, then set the 
            'logoninfo to the subreport 

            For Each crSection In crSections
                crReportObjects = crSection.ReportObjects
                For Each crReportObject In crReportObjects
                    If crReportObject.Kind = ReportObjectKind.SubreportObject Then

                        'If you find a subreport, typecast the reportobject to a subreport object 
                        crSubreportObject = CType(crReportObject, SubreportObject)

                        'Open the subreport 
                        subRepDoc = crSubreportObject.OpenSubreport(crSubreportObject.SubreportName)




                        crDatabase = subRepDoc.Database
                        crTables = crDatabase.Tables


                        'Loop through each table and set the connection info 
                        'Pass the connection info to the logoninfo object then apply the 
                        'logoninfo to the subreport 

                        For Each crTable In crTables
                            With crConnInfo
                                .ServerName = strDBServer
                                .DatabaseName = strDBDatabase
                                .UserID = strDBUser
                                .Password = strDBPassword
                            End With
                            crLogOnInfo = crTable.LogOnInfo
                            crLogOnInfo.ConnectionInfo = crConnInfo
                            crTable.ApplyLogOnInfo(crLogOnInfo)
                            crTable.Location = strDBDatabase & ".dbo." & crTable.Location.Substring(crTable.Location.LastIndexOf(".") + 1)
                        Next
                        'crTable.Location = strDBDatabase & "." & crTable.Location.Substring(crTable.Location.LastIndexOf(".") + 1)

                    End If
                Next
            Next

            ' Set the ReportDocument to the viewer 
            ' The report previews when the form is constructed 
            If strReport.ToUpper = "FATTURA" Or strReport.ToUpper = "FVES" Or strReport.ToUpper = "SCONTRINO" Or strReport.ToUpper = "BOLLA" Then

                'se select top 1 numbolla from v_righedocstampa where anno=anno and numero=numero and tipo=tipo
                'uguale a 0 nascondi la sezione come sotto
                'MyReport.Section9.SectionFormat.EnableSuppress = True            

                Dim oSelect As clsSelect
                Dim ds As New DataSet
                Dim intcount As Integer
                Dim strlog As String

                oSelect = New clsSelect(Globale.strDBServer, Globale.strDBDatabase, Globale.strDBUser, Globale.strDBPassword, Globale.intDBTimeout)
                oSelect.Text = "Select Top 1 NumBolla from v_righedocstampa where Anno = '" & clsGeneral.Apici(strAnno) & "' and Numero = " & intNumero & " and Tipo = '" & clsGeneral.Apici(strTipo) & "' and tipo<>'SCO'"
                If oSelect.Execute(ds, intcount) = 0 Then
                    If intcount > 0 Then
                        If ds.Tables(0).Rows(0).Item("NumBolla") > 0 Then
                            MyReport.Section8.SectionFormat.EnableSuppress = False
                        Else
                            MyReport.Section8.SectionFormat.EnableSuppress = True
                        End If
                    End If
                Else
                    strlog = oSelect.Log
                    'MsgBox(strlog, MsgBoxStyle.Critical, "frmReport - Visualizza")
                End If

                ds.Dispose()

            End If

            Select Case strReport.ToUpper
                Case "FATTURA", "NTC", "SCONTRINO", "LC", "BOLLA", "BDEP", "FVES", "NTCES", "PRELIEVOALIMENTARIUBIC", "PRELIEVONONALIMENTARIUBIC", "PRELIEVOMISTOUBIC", "PRELIEVOPACCHIORIZZONTALE"

                    If strReport.ToUpper = "PRELIEVOALIMENTARIUBIC" Or strReport.ToUpper = "PRELIEVONONALIMENTARIUBIC" Or strReport.ToUpper = "PRELIEVOMISTOUBIC" Or strReport.ToUpper = "PRELIEVOPACCHIORIZZONTALE" Then
                        EsportaReportLocale(MyReport, True)
                    Else
                        EsportaReportLocale(MyReport, False)
                    End If


                    'If strReport.ToUpper <> "PRELIEVOALIMENTARIUBIC" And strReport.ToUpper <> "PRELIEVONONALIMENTARIUBIC" And strReport.ToUpper <> "PRELIEVOMISTOUBIC" And strReport.ToUpper <> "PRELIEVOPACCHIORIZZONTALE" Then
                    '    ArchivaReportSuNAS()
                    'End If


                    Dim thStampa As ThreadSFTP = New ThreadSFTP(strAnno, strTipo, intNumero)
                    If strReport.ToUpper = "PRELIEVOALIMENTARIUBIC" Or strReport.ToUpper = "PRELIEVONONALIMENTARIUBIC" Or strReport.ToUpper = "PRELIEVOMISTOUBIC" Or strReport.ToUpper = "PRELIEVOPACCHIORIZZONTALE" Then
                        thStampa.UploadStorage(True)
                    Else
                        thStampa.UploadStorage(False)
                    End If


                Case Else
                    rptView.ReportSource = MyReport

            End Select
        Catch ex As Exception
            DitruggiReport(MyReport, subRepDoc)
        Finally
            DitruggiReport(MyReport, subRepDoc)
        End Try

    End Sub

    Private Sub DitruggiReport(ByRef MyRep As Object, ByRef MysubRep As ReportDocument)
        Try
            MysubRep.Close()
            MyRep.Close()
        Catch ex As Exception
        End Try

        Try
            MysubRep.Dispose()
            MyRep.Dispose()
        Catch ex As Exception
        End Try

        Try
            GC.Collect()
        Catch ex As Exception
        End Try

        Try
            GC.WaitForPendingFinalizers()
        Catch ex As Exception
        End Try

    End Sub

    Private Sub EsportaReportLocale(ByVal myReport As Object, ByVal isPiking As Boolean)
        rptView.ReportSource = myReport
        Dim crExportOptions As ExportOptions
        Dim crDiskFileDestinationOptions As New DiskFileDestinationOptions
        Dim crFormatTypeOptions As New PdfRtfWordFormatOptions
        Dim strFileName As String
        strFileName = strTipo & "-" & strAnno & "-" & CInt(intNumero)

        ' AGGIUNGI QUESTO LOGGING
        Dim logPath As String = System.Configuration.ConfigurationSettings.AppSettings("PathEsportaReport").ToString & "debug_export.log"
        System.IO.File.AppendAllText(logPath, "=== INIZIO ESPORTAZIONE ===" & vbCrLf)
        System.IO.File.AppendAllText(logPath, "Data/Ora: " & DateTime.Now.ToString() & vbCrLf)
        System.IO.File.AppendAllText(logPath, "isPiking: " & isPiking.ToString() & vbCrLf)
        System.IO.File.AppendAllText(logPath, "strFileName: " & strFileName & vbCrLf)

        If isPiking = False Then
            Try
                Dim pathConfig As String = System.Configuration.ConfigurationSettings.AppSettings("PathEsportaReport").ToString
                System.IO.File.AppendAllText(logPath, "PathEsportaReport da config: " & pathConfig & vbCrLf)
                crDiskFileDestinationOptions.DiskFileName = System.IO.Path.Combine(pathConfig, strFileName & ".pdf")
            Catch ex As Exception
                System.IO.File.AppendAllText(logPath, "ERRORE lettura config: " & ex.Message & vbCrLf)
                crDiskFileDestinationOptions.DiskFileName = System.IO.Path.Combine(Application.StartupPath, strFileName & ".pdf")
            End Try
        End If

        ' AGGIUNGI ANCHE QUESTO
        System.IO.File.AppendAllText(logPath, "Percorso finale: " & crDiskFileDestinationOptions.DiskFileName & vbCrLf)
        System.IO.File.AppendAllText(logPath, "File già esiste? " & System.IO.File.Exists(crDiskFileDestinationOptions.DiskFileName).ToString() & vbCrLf)
        System.IO.File.AppendAllText(logPath, "Directory esiste? " & System.IO.Directory.Exists(System.IO.Path.GetDirectoryName(crDiskFileDestinationOptions.DiskFileName)).ToString() & vbCrLf)

        strPDFPath = crDiskFileDestinationOptions.DiskFileName
        crFormatTypeOptions.UsePageRange = False
        crExportOptions = myReport.ExportOptions
        With crExportOptions
            .ExportDestinationType = ExportDestinationType.DiskFile
            .ExportFormatType = ExportFormatType.PortableDocFormat
            .DestinationOptions = crDiskFileDestinationOptions
            .FormatOptions = crFormatTypeOptions
        End With
        Try
            Log(strFileName, "esporta")

            ' METODO ALTERNATIVO - Export to Stream invece di Export diretto
            System.IO.File.AppendAllText(logPath, "Tentativo export to stream..." & vbCrLf)

            Dim reportDoc As ReportDocument = CType(myReport, ReportDocument)
            Dim stream As System.IO.Stream = reportDoc.ExportToStream(ExportFormatType.PortableDocFormat)

            Using fileStream As New System.IO.FileStream(crDiskFileDestinationOptions.DiskFileName, IO.FileMode.Create)
                stream.CopyTo(fileStream)
            End Using
            stream.Close()

            Log(strFileName, "dopo esporta")
            System.IO.File.AppendAllText(logPath, "SUCCESSO con stream!" & vbCrLf & vbCrLf)
        Catch ex As Exception
            System.IO.File.AppendAllText(logPath, "ERRORE EXPORT: " & ex.Message & vbCrLf & ex.StackTrace & vbCrLf & vbCrLf)
        End Try
    End Sub



    Public Sub ArchivaReportSuNAS()
        Dim strDestinationPath As String
        Dim strFileName As String

        strFileName = strTipo & "-" & strAnno & "-" & CInt(intNumero)
        strDestinationPath = System.IO.Path.Combine(LeggiParametro("PercorsoPdf"), strAnno & "\" & GetMeseDocumento(strAnno, intNumero, strTipo) & "\" & strFileName & ".pdf")
        Log(strFileName, "esporta")
        Try
            Microsoft.VisualBasic.FileIO.FileSystem.CopyFile(strPDFPath, strDestinationPath, True)
            SetDocumentoEsportato(Anno, Numero, strTipo, True)
            System.IO.File.Delete(strPDFPath)
        Catch ex As Exception
            Log(strFileName, "err esporta: " + ex.Message)
            'MessageBox.Show("Errore nell'archiviazione su nas del documento " & strTipo & " Numero " & intNumero, "Errore Archiaviazione su NAS", MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try

    End Sub

#End Region

#End Region

End Class
