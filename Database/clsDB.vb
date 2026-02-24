'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''
''  clsDB.vb
''  Implementazione di clsDB 
''  Classe di interfacciamento con il database.
''  Data Creazione:   01/10/2004
''  Autore: Luca
''  
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''  Data Modifica		Autore	Descrizione
''  13/12/2004          Luca    Aggiunta metodo read con parametro Index(indice tabella dataset) per la modifica di un dataset già esistente.
''  21/12/2004          Luca    Modifica Read per riempimento dataset con più tabelle; cancellato clear della tabella se non ci sono record da inserire
''  28/11/2005          Andrea  Aggiunta proprietà CommandTimeout nella Write
''  28/11/2005          Andrea  Impostata la proprietà ConnectionTimeout a 30
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Imports System.Data.SqlClient

Public Class clsDB
    Private strPath As String       'db path
    Private strDbName As String     'db name
    Private strUserName As String   'user name
    Private strPass As String       'password
    Private intTimeout As Integer   'connection timeout
    Protected WithEvents oSQLConn As SqlClient.SqlConnection
    Protected intState As ConnectionState
    Protected strLog As String        'Exception string

    Public Property Path() As String
        Get
            Return strPath
        End Get
        Set(ByVal Value As String)
            strPath = Value
        End Set
    End Property
    Public Property DbName() As String
        Get
            Return strDbName
        End Get
        Set(ByVal Value As String)
            strDbName = Value
        End Set
    End Property
    Public Property UserName() As String
        Get
            Return strUserName
        End Get
        Set(ByVal Value As String)
            strUserName = Value
        End Set
    End Property
    Public Property Password() As String
        Get
            Return strPass
        End Get
        Set(ByVal Value As String)
            strPass = Value
        End Set
    End Property
    Public Property Timeout() As Integer
        Get
            Return intTimeout
        End Get
        Set(ByVal Value As Integer)
            intTimeout = Value
        End Set
    End Property
    Public ReadOnly Property Log() As String
        Get
            Return strLog
        End Get
    End Property

    Public Sub New()
        strPath = ""
        strUserName = ""
        strPass = ""
        intTimeout = 0
        intState = ConnectionState.Closed
    End Sub

    Public Function Connect() As Integer
        If (strPath <> "") And (intTimeout > 0) And (intState = ConnectionState.Closed) Then
            oSQLConn = New SqlConnection            
            oSQLConn.ConnectionString = "data source=" + strPath + ";" + _
                                        "initial catalog=" + strDbName + ";" + _
                                        "user id=" + strUserName + ";" + _
                                        "pwd =" + strPass + ";" + _
                                        "Connect Timeout=30"
            '            oSQLConn.ConnectionString = "data source=" + strPath + ";" + _
            '                                       "initial catalog=" + strDbName + ";" + _
            '                                      "persist security info=False;" + _
            '                                     "user id=" + strUserName + ";" + _
            '                                    "pwd =" + strPass + ";packet size=4096;" + _
            ''                                   "Network Library=dbmssocn;" + _
            '                                 "Connect Timeout=" + intTimeout.ToString

            Try
                oSQLConn.Open()
                intState = oSQLConn.State
                Return 0
            Catch ex As Exception
                strLog = "CONNECT EXCEPTION" + vbCrLf + ex.Message
                Return -1
            End Try
        Else
            strLog = "DB Path non valido o DB Timeout nullo o Connessione ancora attiva."
            Return -1
        End If
    End Function
    Public Function Disconnect() As Integer
        If intState = ConnectionState.Open Then
            Try
                oSQLConn.Close()
                intState = ConnectionState.Closed
                oSQLConn.Dispose()
                Return 0
            Catch ex As Exception
                strLog = "DISCONNECT EXCEPTION" + vbCrLf + ex.Message
                Return -1
            End Try
        Else
            Return -1
        End If
    End Function
    Public Function Read(ByVal strSQL As String, ByRef Ds As DataSet, ByRef Count As Int32) As Integer
        Dim ad As SqlDataAdapter
        Dim SQLComm As SqlCommand
        Dim ret As Integer = 0

        If (intState = ConnectionState.Open) Then
            Try
                ad = New SqlDataAdapter
                ad.SelectCommand = New SqlCommand(strSQL, oSQLConn)
                ad.SelectCommand.CommandTimeout = intTimeout
            Catch exc As Exception
                strLog = "COMMAND EXCEPTION" + exc.Message
                ret = -1
                Ds.Clear()
            Finally
                Try
                    Count = ad.Fill(Ds)
                    If Count = 0 Then
                        Ds.Clear()
                    End If
                Catch fillExc As Exception
                    ret = -1
                    strLog = fillExc.Message
                End Try
            End Try
        Else
            strLog = "DB Connection closed."
            ret = -1
        End If
        Return ret
    End Function
    Public Function Read(ByVal strSQL As String, ByRef Ds As DataSet, ByVal Index As Integer, ByRef Count As Int32) As Integer
        Dim SQLComm As SqlCommand
        Dim da As SqlDataAdapter
        Dim ret As Integer = 0

        If (intState = ConnectionState.Open) Then
            Try
                da = New SqlDataAdapter                
                da.SelectCommand = New SqlCommand(strSQL, oSQLConn)
                da.SelectCommand.CommandTimeout = intTimeout
            Catch exc As Exception
                strLog = "COMMAND EXCEPTION" + exc.Message
                ret = -1
                Ds.Tables(Index).Clear()
            Finally
                Try
                    Count = da.Fill(Ds.Tables(Index))
                    'If Count = 0 Then
                    '    Ds.Tables(Index).Clear()
                    'End If
                Catch fillExc As Exception
                    ret = -1
                    strLog = fillExc.Message
                End Try
            End Try
        Else
            strLog = "DB Connection closed."
            ret = -1
        End If
        Return ret
    End Function
    Public Function Write(ByVal strSQL As String, ByRef intRows As Int32) As Integer
        Dim cmd As SqlCommand
        Dim retval As Integer = 0

        If (intState = ConnectionState.Open) Then
            Try
                cmd = New SqlCommand(strSQL, oSQLConn)
                cmd.CommandTimeout = intDBTimeout
                intRows = cmd.ExecuteNonQuery()
                If intRows = -1 Then
                    retval = -1
                    intRows = 0
                End If
            Catch exc As Exception
                retval = -1
                intRows = 0
                strLog = "WRITE EXCEPTION" + exc.Message
            Finally
                cmd.Dispose()
            End Try
        Else
            retval = -1
            intRows = 0
            strLog = "DB Connection closed."
        End If
        Return retval

    End Function

    Private Sub StateChange(ByVal sender As Object, ByVal e As System.Data.StateChangeEventArgs) Handles oSQLConn.StateChange
        intState = e.CurrentState
    End Sub

End Class
