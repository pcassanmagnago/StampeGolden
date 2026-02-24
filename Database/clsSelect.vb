'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''
''  clsSelect.vb
''  Implementazione di clsSelect
''  Classe di gestione delle viste (Select) sul database.
''  Data Creazione:   01/10/2004
''  Autore: Luca
''  
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
''  Data Modifica		Autore	Descrizione
''  15/10/2004          Almir   Aggiunta New senza parametri
''  13/12/2004          Luca    Aggiunta metodo Execute con parametro Index(indice tabella dataset) per la modifica di un dataset già esistente.
'''''''''''''''''''''''''''''''''''''''''''''''''''''''''''

Public Class clsSelect
    Inherits clsDB

    Private strSQL As String

    Public Property Text() As String
        Get
            Return strSQL
        End Get
        Set(ByVal Value As String)
            strSQL = Value
        End Set
    End Property

    Public Sub New(ByVal DBPath As String, ByVal DBName As String, ByVal UID As String, _
                     ByVal Psw As String, ByVal Timeout As Integer)
        MyBase.New()
        MyBase.DbName = DBName
        MyBase.Path = DBPath
        MyBase.UserName = UID
        MyBase.Password = Psw
        MyBase.Timeout = Timeout
    End Sub
    Public Sub New()
        'almir 15/10/2004
        'Prende i valori dalla variabili globali
        MyBase.New()
        MyBase.DbName = strDBDatabase
        MyBase.Path = strDBServer
        MyBase.UserName = strDBUser
        MyBase.Password = strDBPassword
        MyBase.Timeout = intDBTimeout

    End Sub
    Public Function Execute(ByRef Ds As DataSet, ByRef Count As Int32) As Integer
        If MyBase.Connect() = 0 Then
            If MyBase.Read(strSQL, Ds, Count) = 0 Then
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
    Public Function Execute(ByRef Ds As DataSet, ByVal Index As Integer, ByRef Count As Int32) As Integer
        If MyBase.Connect() = 0 Then
            If MyBase.Read(strSQL, Ds, Index, Count) = 0 Then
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
End Class
