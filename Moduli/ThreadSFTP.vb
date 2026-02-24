Imports CrystalDecisions.Shared
Imports CrystalDecisions.CrystalReports.Engine
Imports System.Configuration
Imports Tamir.SharpSsh
Imports WinSCP


Public Class ThreadSFTP
    ' State information used in the task.
    Private strAnno As String = Nothing
    Private strTipo As String = Nothing
    Private intNumero As Integer = Nothing


    ' The constructor obtains the state information.
    Public Sub New(ByVal anno As String, ByVal tipo As String, ByVal numero As Integer)
        strAnno = anno
        strTipo = tipo
        intNumero = numero
    End Sub


    ' The thread procedure performs the task, such as formatting 
    ' and printing a document.
    Public Sub ThreadProc()
        UploadSFTP()
    End Sub

    Public Sub UploadSFTP()
        Dim strFileName As String
        Dim strSrcPath As String

        ''Recupero il nome del file
        strFileName = GetFtpFileName(strAnno, intNumero, strTipo)
        strSrcPath = System.IO.Path.Combine(LeggiParametro("PercorsoPdf"), strAnno & "\" & GetMeseDocumento(strAnno, intNumero, strTipo) & "\" & strFileName)
        Try
            ' Setup session options
            Dim sessionOptions As New SessionOptions
            With sessionOptions
                .Protocol = Protocol.Sftp
                .HostName = strFTPAddress
                .UserName = strFTPUser
                .Password = strFTPPwd
                .SshHostKeyFingerprint = strSshHostKey
            End With

            Using session As New Session
                ' Connect
                session.Open(sessionOptions)

                ' Upload files
                Dim transferOptions As New TransferOptions
                transferOptions.TransferMode = TransferMode.Binary

                Dim transferResult As TransferOperationResult
                transferResult = session.PutFiles(strSrcPath, "pdf/" & strAnno & "/" & strFileName, False, transferOptions)

                ' Throw on any error
                transferResult.Check()

                ' Print results
                For Each transfer In transferResult.Transfers
                    SetDocumentoInviato(strAnno, intNumero, strTipo, True)
                    Log(strFileName, "inviato")
                Next
            End Using

        Catch e As Exception
            Try
                ' Setup session options
                Dim sessionOptions As New SessionOptions
                With sessionOptions
                    .Protocol = Protocol.Sftp
                    .HostName = strFTPAddress
                    .UserName = strFTPUser
                    .Password = strFTPPwd
                    .SshHostKeyFingerprint = strSshHostKey
                End With

                Using session As New Session
                    ' Connect
                    session.Open(sessionOptions)

                    ' Upload files
                    Dim transferOptions As New TransferOptions
                    transferOptions.TransferMode = TransferMode.Binary

                    Dim transferResult As TransferOperationResult
                    transferResult = session.PutFiles(strSrcPath, "pdf/" & strAnno & "/" & strFileName, False, transferOptions)

                    ' Throw on any error
                    transferResult.Check()

                    ' Print results
                    For Each transfer In transferResult.Transfers
                        SetDocumentoInviato(strAnno, intNumero, strTipo, True)
                        Log(strFileName, "inviato")
                    Next
                End Using

            Catch e1 As Exception
                Log(strFileName, "err upload: " + e1.Message)

            End Try

        End Try

    

        'Try
        '    If sshCp Is Nothing Then
        '        Try
        '            sshCp = New Sftp(strFTPAddress, strFTPUser, strFTPPwd)
        '            sshCp.Connect()
        '        Catch ex As Exception
        '            Log(strFileName, "err upload: " + ex.Message)
        '            sshCp = Nothing
        '        End Try
        '    Else
        '        If sshCp.Connected = False Then
        '            sshCp.Connect()
        '        End If
        '    End If
        '    strSrcPath = System.IO.Path.Combine(LeggiParametro("PercorsoPdf"), strAnno & "\" & GetMeseDocumento(strAnno, intNumero, strTipo) & "\" & strFileName)
        '    sshCp.Put(strSrcPath, "pdf/" & strAnno & "/" & strFileName)
        '    SetDocumentoInviato(strAnno, intNumero, strTipo, True)
        '    Log(strFileName, "inviato")
        'Catch ex As Exception
        '    Try
        '        If sshCp Is Nothing Then
        '            Try
        '                sshCp = New Sftp(strFTPAddress, strFTPUser, strFTPPwd)
        '                sshCp.Connect()
        '            Catch ex2 As Exception
        '                Log(strFileName, "err upload: " + ex2.Message)
        '                sshCp = Nothing
        '            End Try
        '        Else
        '            If sshCp.Connected = False Then
        '                sshCp.Connect()
        '            End If
        '        End If
        '        strSrcPath = System.IO.Path.Combine(LeggiParametro("PercorsoPdf"), strAnno & "\" & GetMeseDocumento(strAnno, intNumero, strTipo) & "\" & strFileName)
        '        sshCp.Put(strSrcPath, "pdf/" & strAnno & "/" & strFileName)
        '        SetDocumentoInviato(strAnno, intNumero, strTipo, True)
        '        Log(strFileName, "inviato")
        '    Catch ex3 As Exception
        '        'MessageBox.Show("Errore caricamento file su SFTP (" & ex.Message & ")", "Errore invio SFTP", MessageBoxButtons.OK, MessageBoxIcon.Error)
        '        Log(strFileName, "err upload: " + ex3.Message)
        '    End Try

        'Finally
        '    'sshCp = Nothing
        'End Try

    End Sub
    Public Sub UploadStorage(ByVal piking As Boolean)
        Dim strFileName As String
        Dim strSrcPath As String

        ''Recupero il nome del file
        strFileName = GetFtpFileName(strAnno, intNumero, strTipo)
        If piking Then
            Try
                strSrcPath = System.IO.Path.Combine(System.Configuration.ConfigurationSettings.AppSettings("PathEsportaReportPiking").ToString, strFileName)
            Catch ex As Exception
                strSrcPath = System.IO.Path.Combine(Application.StartupPath, strFileName)
            End Try
        Else
            strSrcPath = System.IO.Path.Combine(System.Configuration.ConfigurationSettings.AppSettings("PathEsportaReport").ToString, strFileName)
        End If

        'strSrcPath = System.IO.Path.Combine("C:\GM\", strAnno & "\" & GetMeseDocumento(strAnno, intNumero, strTipo) & "\" & strFileName)
        Try
            ' Setup session options
            Dim sessionOptions As New SessionOptions
            With sessionOptions
                .Protocol = Protocol.Ftp
                .HostName = strStorageAddress
                .UserName = strStorageUser
                .Password = strStoragePwd
            End With

            Using session As New Session
                ' Connect
                session.Open(sessionOptions)

                ' Upload files
                Dim transferOptions As New TransferOptions
                transferOptions.TransferMode = TransferMode.Binary

                Dim transferResult As TransferOperationResult
                'MsgBox(strSrcPath)
                'MsgBox(strStorageUploadPath)
                If piking = True Then
                    
                    transferResult = session.PutFiles(strSrcPath, strStorageUploadPathPiking & strAnno & "/" & strFileName, False, transferOptions)

                Else
                    transferResult = session.PutFiles(strSrcPath, strStorageUploadPath & strAnno & "/" & strFileName, False, transferOptions)
                End If

                'transferResult = session.PutFiles(strSrcPath, "prova20201112/" & strFileName, False, transferOptions)
                ' Throw on any error
                transferResult.Check()

                ' Print results
                For Each transfer In transferResult.Transfers
                    SetDocumentoInviato(strAnno, intNumero, strTipo, True)
                    Log(strFileName, "inviato")
                    System.IO.File.Delete(strSrcPath)
                Next
            End Using

        Catch e As Exception
            Try
                ' Setup session options
                Dim sessionOptions As New SessionOptions
                With sessionOptions
                    .Protocol = Protocol.Ftp
                    .HostName = strStorageAddress
                    .UserName = strStorageUser
                    .Password = strStoragePwd
                    .FtpSecure = FtpSecure.Explicit
                End With

                Using session As New Session
                    ' Connect
                    session.Open(sessionOptions)

                    ' Upload files
                    Dim transferOptions As New TransferOptions
                    transferOptions.TransferMode = TransferMode.Binary

                    Dim transferResult As TransferOperationResult
                    If piking = True Then
                        transferResult = session.PutFiles(strSrcPath, strStorageUploadPathPiking & strAnno & "/" & strFileName, False, transferOptions)
                        Log(strFileName, "piking")
                    Else
                        transferResult = session.PutFiles(strSrcPath, strStorageUploadPath & strAnno & "/" & strFileName, False, transferOptions)
                    End If

                    ' Throw on any error
                    transferResult.Check()

                    ' Print results
                    For Each transfer In transferResult.Transfers
                        SetDocumentoInviato(strAnno, intNumero, strTipo, True)
                        Log(strFileName, "inviato")
                        If piking = True Then
                            System.IO.File.Delete(strSrcPath)
                        End If
                    Next
                End Using

            Catch e1 As Exception
                Log(strFileName, "err upload: " + e1.Message)

            End Try

        End Try
    End Sub

    Public Sub DownloadSFTP()
        Dim strFileName As String
        Dim strSrcPath As String

        ''Recupero il nome del file
        strFileName = GetFtpFileName(strAnno, intNumero, strTipo)
        strSrcPath = System.IO.Path.Combine(LeggiParametro("PercorsoPdf"), strAnno & "\" & GetMeseDocumento(strAnno, intNumero, strTipo) & "\" & strFileName)
        MsgBox(strSrcPath)
        MsgBox("pdf/" & strAnno & "/" & strFileName)
        Try
            ' Setup session options
            Dim sessionOptions As New SessionOptions
            With sessionOptions
                .Protocol = Protocol.Sftp
                .HostName = strFTPAddress
                .UserName = strFTPUser
                .Password = strFTPPwd
                .SshHostKeyFingerprint = strSshHostKey
            End With

            Using session As New Session
                ' Connect
                session.Open(sessionOptions)

                ' Upload files
                Dim transferOptions As New TransferOptions
                transferOptions.TransferMode = TransferMode.Binary

                Dim transferResult As TransferOperationResult
                transferResult = session.GetFiles("pdf/" & strAnno & "/" & strFileName, strSrcPath, False, transferOptions)

                ' Throw on any error
                transferResult.Check()


            End Using

        Catch e As Exception
            MsgBox("errore")

        End Try
    End Sub

    Public Function GetFtpFileName(ByVal strAnno As String, ByVal intNumero As Integer, ByVal Tipo As String) As String
        Return Tipo & "-" & strAnno & "-" & (intNumero) & ".pdf"
    End Function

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



End Class
