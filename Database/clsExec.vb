'Almir 15/10/2004
'La Sub New senza parametri

Public Class clsExec
    Inherits clsStored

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

    Public Overloads Function Execute(ByRef ParamOut As Collection, ByRef Count As Int32) As Integer
        If MyBase.Connect() = 0 Then
            If MyBase.Execute(ParamOut, Count) = 0 Then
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
    Public Overloads Function Execute(ByRef Ds As DataSet, ByRef Count As Int32) As Integer
        If MyBase.Connect() = 0 Then
            If MyBase.Execute(Ds, Count) = 0 Then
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
