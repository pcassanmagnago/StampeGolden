'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''
''  clsInsImage.vb
''  Classe di inserimento immagini nel database.
''  Data Creazione:   27/10/2005
''  Autore: Luca
''  
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''  Data Modifica		Autore	Descrizione
''
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Imports System.Data.SqlClient

Public Class clsInsImage

    Inherits clsInsert

    Private Const TABLENAME As String = "ImmaginiArt"

    Public Sub New(ByVal DBPath As String, ByVal DBName As String, ByVal UID As String, _
                     ByVal Psw As String, ByVal Timeout As Integer)
        MyBase.New(DBPath, DBName, UID, Psw, Timeout)
        MyBase.DbName = DBName
        MyBase.Path = DBPath
        MyBase.UserName = UID
        MyBase.Password = Psw
        MyBase.Timeout = Timeout
    End Sub

    Public Function InsImage(ByVal CodeArt As String, ByVal Image() As Byte, ByVal Name As String) As Integer
        If MyBase.Connect() = 0 Then
            If InsertImage(CodeArt, Image, Name) = 0 Then
                If MyBase.Disconnect = 0 Then
                    Return 0
                Else
                    Return -1
                End If
            Else
                Return -1
            End If
        Else
            Return -1
        End If
    End Function

    Private Function InsertImage(ByVal CodeArt As String, ByVal Image() As Byte, ByVal Name As String) As Integer
        Dim da As SqlDataAdapter
        Dim ds As New DataSet
        Dim myRow As DataRow
        Dim MyCB As SqlCommandBuilder

        Try
            da = New SqlDataAdapter("SELECT * FROM " + TABLENAME, oSQLConn)
            da.MissingSchemaAction = MissingSchemaAction.Add
        Catch ex As Exception
            strLog = ex.Message
            Return -1
        End Try
        Try
            MyCB = New SqlCommandBuilder(da)
        Catch ex As Exception
            strLog = ex.Message
            Return -1
        End Try
        Try
            da.Fill(ds, TABLENAME)
        Catch ex As Exception
            strLog = ex.Message
            Return -1
        End Try
        myRow = ds.Tables(TABLENAME).NewRow()
        myRow("CodArticolo") = CodeArt
        myRow("Foto") = Image
        myRow("NomeFoto") = Name
        myRow("DataIns") = System.DateTime.Now.ToString
        ds.Tables(TableName).Rows.Add(myRow)
        Try
            da.Update(ds, TABLENAME)
        Catch ex As Exception
            strLog = ex.Message
            Return -1
        End Try

        ds = Nothing
        da = Nothing
        MyCB = Nothing
        Return 0
    End Function
End Class
