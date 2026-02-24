''  Luca    06/05/2005      Aggiunte variabili globali per permessi di modifica cancellazione anagrafiche
''  Andrea  17/10/2005      Aggiunta parametro tipo GM2005
''  Andrea  18/10/2005      Aggiunta parametro ScontoEditore per visualizzare gli sconti nella 
''                          vendita e nel reso cliente
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

#Region "Associazioni campi tabella Articoli in base alla versione GM"

'           GM2005 Base                 GM2005 GEN

'           Codice                      Codice
'           Titolo                      Descrizione
'           Autore                      Descrizione2
'           CodArgomento                Categoria2
'           CodCollana                  ''
'           NCollana                    ''
'           CodNotizia                  Categoria3
'           Ean13                       Ean13
'           Isbn                        ''
'           PrezzoE                     PrezzoAcq
'           PrezzoF                     PrezzoVen
'           CatMerce                    ''
'           CodEditore                  Produttore
'           CodAliquota                 CodAliquota
'           DataIns                     DataIns
'           DataMod                     DataMod
'           CodCategoria                Categoria1
'           DataPP                      ''
'           Sottoconto                  Sottoconto
'           ''                          CodFornitore


#End Region
Imports Tamir.SharpSsh

Module Globale
    Public strDBServer As String = System.Configuration.ConfigurationSettings.AppSettings.Get("Server")
    Public strDBUser As String = System.Configuration.ConfigurationSettings.AppSettings.Get("User")
    Public strDBPassword As String = System.Configuration.ConfigurationSettings.AppSettings.Get("Password")
    Public strDBDatabase As String = System.Configuration.ConfigurationSettings.AppSettings.Get("Database")
    Public strFTPUser As String = System.Configuration.ConfigurationSettings.AppSettings("FTPUserName").ToString()
    Public strFTPPwd As String = System.Configuration.ConfigurationSettings.AppSettings("FTPPassword").ToString()
    Public strFTPUploadPath As String = System.Configuration.ConfigurationSettings.AppSettings("PDFUploadPath").ToString()
    Public strFTPAddress As String = System.Configuration.ConfigurationSettings.AppSettings("FTPAddress").ToString()
    Public strSshHostKey As String = System.Configuration.ConfigurationSettings.AppSettings("SshHostKey").ToString()
    Public strStorageUser As String = System.Configuration.ConfigurationSettings.AppSettings("StorageUserName").ToString()
    Public strStoragePwd As String = System.Configuration.ConfigurationSettings.AppSettings("StoragePassword").ToString()
    Public strStorageUploadPath As String = System.Configuration.ConfigurationSettings.AppSettings("StorageUploadPath").ToString()
    Public strStorageUploadPathPiking As String = System.Configuration.ConfigurationSettings.AppSettings("StorageUploadPathPiking").ToString()
    Public strStorageAddress As String = System.Configuration.ConfigurationSettings.AppSettings("StorageAddress").ToString()

   
    Public intDBTimeout As Integer = 600

    Public Magazzino As String = "1"
    Public Utente As String = "auto"
    Public sshCp As SshTransferProtocolBase = Nothing


    Public Function LeggiParametro(ByVal parametro As String) As String
        Dim dbVista As New clsSelect(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        Dim MyDs As New DataSet
        Dim Conta As Int32
        Dim Ritorno As Int32

        dbVista.Text = "SELECT [dbo].[LeggiParam]('" + parametro + "') as valore"
        Ritorno = dbVista.Execute(MyDs, Conta)
        If Ritorno = 0 Then
            If Conta = 1 Then
                Return MyDs.Tables(0).Rows(0).Item("valore")
            End If
        End If
        Return ""
    End Function

    Public Sub SetDocumentoEsportato(ByVal anno As String, ByVal Numero As String, ByVal Tipo As String, ByVal bEspo As Boolean)
        Dim MyInsert As New clsInsert(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        Dim Count As Integer
        Dim sql As String
        If bEspo Then
            sql = "Update TestateDoc set Esportato=1 where Anno='" & anno & "' and Numero='" & Numero & "' and Tipo='" & Tipo & "' "
        Else
            sql = "Update TestateDoc set Esportato=0 where Anno='" & anno & "' and Numero='" & Numero & "' and Tipo='" & Tipo & "' "
        End If

        MyInsert.Text = sql
        If MyInsert.Execute(Count) <> 0 Then
            MessageBox.Show("Insert Error." + MyInsert.Log, Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Stop)
        End If
        MyInsert = Nothing
    End Sub

    Public Sub SetDocumentoInviato(ByVal anno As String, ByVal Numero As String, ByVal Tipo As String, ByVal bInv As Boolean)
        Dim MyInsert As New clsInsert(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        Dim Count As Integer
        Dim sql As String
        If bInv Then
            sql = "Update TestateDoc set Inviato=1 where Anno='" & anno & "' and Numero='" & Numero & "' and Tipo='" & Tipo & "' "
        Else
            sql = "Update TestateDoc set Inviato=0 where Anno='" & anno & "' and Numero='" & Numero & "' and Tipo='" & Tipo & "' "
        End If

        MyInsert.Text = sql
        If MyInsert.Execute(Count) <> 0 Then
            MessageBox.Show("Insert Error." + MyInsert.Log, Application.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Stop)
        End If
        MyInsert = Nothing
    End Sub

    Public Function GetMeseDocumento(ByVal strAnno As String, ByVal intNumero As String, ByVal Tipo As String) As String
        Dim oSelect As clsSelect
        Dim ds As New DataSet
        Dim intCount As Integer
        Dim dataDoc As Date
        oSelect = New clsSelect(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)
        oSelect.Text = "Select Data From TestateDoc Where Anno='" & strAnno & "' and tipo='" & Tipo & "' and Numero=" & intNumero
        ds.Clear()

        If oSelect.Execute(ds, intCount) = 0 Then
            If intCount > 0 Then
                dataDoc = ds.Tables(0).Rows(0).Item("Data")
            End If
        End If

        Return Format(Month(dataDoc), "00")
    End Function

    Public Sub ConnettiSftp()
        
        Try
            sshCp = New Sftp(strFTPAddress, strFTPUser, strFTPPwd)
            sshCp.Connect()
        Catch ex As Exception
            Log("connetti", ex.Message)
            sshCp = Nothing
        End Try

    End Sub

    Public Sub ChiudiConnessioneSftp()
        Try
            sshCp.Close()
        Catch ex As Exception
            Log("chiudi connessione", ex.Message)
            sshCp = Nothing
        End Try
    End Sub

    Public Sub Log(ByVal Codice As String, ByVal Testo As String)
        Dim oStored As clsExec
        Dim POut As New Collection
        Dim intCount As Integer

        oStored = New clsExec(strDBServer, strDBDatabase, strDBUser, strDBPassword, intDBTimeout)

        oStored.StoredName = "S_LOG_Stampe"


        oStored.Add("@@Codice", clsStored.DirectionType.INPUTPARAMETER, SqlDbType.VarChar, 50, Codice)
        oStored.Add("@@Testo", clsStored.DirectionType.INPUTPARAMETER, SqlDbType.VarChar, 50, Testo)

        If oStored.Execute(POut, intCount) = 0 Then

        Else
            Dim strLog As String = "Execution Stored failed. " + oStored.Log

        End If


    End Sub
End Module
