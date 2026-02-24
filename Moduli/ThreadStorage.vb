Public Class ThreadStorage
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

    Public Sub ThreadProc()
        Upload()
    End Sub

    Public Function GetFileName(ByVal strAnno As String, ByVal intNumero As Integer, ByVal Tipo As String) As String
        Return Tipo & "-" & strAnno & "-" & (intNumero) & ".pdf"
    End Function

    Public Sub Upload()

        Dim strFileName As String
        Dim strSrcPath As String

        ''Recupero il nome del file
        strFileName = GetFileName(strAnno, intNumero, strTipo)
        strSrcPath = System.IO.Path.Combine(LeggiParametro("PercorsoPdf"), strAnno & "\" & GetMeseDocumento(strAnno, intNumero, strTipo) & "\" & strFileName)
        Dim clsRequestInvio As System.Net.FtpWebRequest
        Dim clsRequestDelete As System.Net.FtpWebRequest
        Dim clsStreamInvio As System.IO.Stream
        Dim intChunk As Integer, intOffset As Integer
        Try


            clsRequestInvio = DirectCast(System.Net.WebRequest.Create(strStorageAddress & strStorageUploadPath & strFileName), System.Net.FtpWebRequest)
            clsRequestInvio.KeepAlive = False
            clsRequestInvio.UsePassive = True
            clsRequestInvio.Credentials = New System.Net.NetworkCredential(strStorageUser, strStoragePwd)
            clsRequestDelete = DirectCast(System.Net.WebRequest.Create(strStorageAddress & strStorageUploadPath & strFileName), System.Net.FtpWebRequest)
            clsRequestDelete.Credentials = New System.Net.NetworkCredential(strStorageUser, strStoragePwd)

            'delete file
            'Try
            '    clsRequestDelete.Method = System.Net.WebRequestMethods.Ftp.DeleteFile
            '    clsRequestDelete.GetResponse()
            'Catch ex As Exception

            'End Try

            ' read in file...
            Dim bFile() As Byte = System.IO.File.ReadAllBytes(System.IO.Path.Combine(strSrcPath, strFileName))

            ' upload file...
            clsRequestInvio.Method = System.Net.WebRequestMethods.Ftp.UploadFile
            clsStreamInvio = clsRequestInvio.GetRequestStream()

            clsStreamInvio.Write(bFile, 0, bFile.Length)
        Catch ex As Exception

        Finally
            If clsStreamInvio IsNot Nothing Then
                clsStreamInvio.Close()
                clsStreamInvio.Dispose()
            End If
        End Try



    End Sub





    


End Class
