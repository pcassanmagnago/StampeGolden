' 12/07/2005 ' Tiziana ' Commentato blocco if che fa la clear del dataset se questo non ha righe
''  07/10/2005  Luca    Aggiunta proprietà CommandTimeout
''  28/11/2005  Andrea  Modificata proprietà CommandTimeout, passato valore app.config 

Imports System.Data.SqlClient

Public Class clsStored
    Inherits clsDB

    Public Enum DirectionType
        INPUTPARAMETER = 0
        OUTPUTPARAMETER = 1
        INOUTPARAMETER = 2
        RETURNVALUE = 3
    End Enum
    Private Structure ParamType
        Dim Name As String
        Dim Value As Object
        Dim Type As SqlDbType
        Dim Dimension As Integer
        Dim Direction As DirectionType
        Dim Scale As Integer
    End Structure

    Private strName As String   'nome della stored procedure
    Private cParameters As Collection
    Private intCmdTimeout As Integer = intDBTimeout

    Public Property StoredName() As String
        Get
            Return strName
        End Get
        Set(ByVal Value As String)
            strName = Value
        End Set
    End Property
    Public Property CommandTimeout() As Integer
        Get
            Return intcmdtimeout
        End Get
        Set(ByVal Value As Integer)
            If Not IsNothing(Value) Then
                intCmdTimeout = Value
            End If
        End Set
    End Property

    Public Sub New()
        MyBase.New()
        cParameters = New Collection
    End Sub
    Public Function Add(ByVal strName As String, ByVal InputPar As DirectionType, _
                        ByVal sType As SqlDbType, ByVal intDim As Integer, _
                        Optional ByVal strValue As Object = Nothing) As Integer
        Dim s As ParamType

        s.Name = strName
        If (InputPar = DirectionType.INOUTPARAMETER) Or (InputPar = DirectionType.INPUTPARAMETER) Then
            s.Value = strValue
        End If
        s.Direction = InputPar
        s.Type = sType
        s.Dimension = intDim
        s.Scale = 0
        cParameters.Add(s)
        Return 0
    End Function

    Public Function AddScale(ByVal strName As String, ByVal InputPar As DirectionType, _
                            ByVal sType As SqlDbType, ByVal intDim As Integer, _
                            ByVal intScale As Integer, Optional ByVal strValue As Object = Nothing) As Integer
        Dim s As ParamType

        s.Name = strName
        If (InputPar = DirectionType.INOUTPARAMETER) Or (InputPar = DirectionType.INPUTPARAMETER) Then
            s.Value = strValue
        End If
        s.Direction = InputPar
        s.Type = sType
        s.Dimension = intDim
        s.Scale = intScale
        cParameters.Add(s)
        Return 0
    End Function

    Public Overloads Function Execute(ByRef ParamOut As Collection, ByRef Count As Int32) As Integer
        Dim i As Integer
        Dim oSQLComm As SqlCommand
        Dim Param As SqlParameter
        Dim cParam As ParamType

        If (cParameters.Count > 0) And (strName <> "") Then
            If (intState = ConnectionState.Open) Then
                Try
                    oSQLComm = New SqlCommand(strName, osqlconn)
                    oSQLComm.CommandType = CommandType.StoredProcedure
                    oSQLComm.CommandTimeout = intCmdTimeout
                    For i = 1 To cParameters.Count
                        cParam = cParameters(i)
                        Param = New SqlParameter
                        Param.ParameterName = cParam.Name
                        Param.Value = cParam.Value
                        Param.SqlDbType = cParam.Type
                        Param.Size = cParam.Dimension
                        If cParam.Type.Equals(SqlDbType.Decimal) Then
                            Param.Scale = cParam.Scale
                        End If
                        Select Case cParam.Direction
                            Case DirectionType.INPUTPARAMETER
                                Param.Direction = ParameterDirection.Input
                            Case DirectionType.OUTPUTPARAMETER
                                Param.Direction = ParameterDirection.Output
                            Case DirectionType.INOUTPARAMETER
                                Param.Direction = ParameterDirection.InputOutput
                            Case DirectionType.RETURNVALUE
                                Param.Direction = ParameterDirection.ReturnValue
                        End Select
                        oSQLComm.Parameters.Add(Param)
                    Next i
                    oSQLComm.ExecuteNonQuery()
                    For i = 0 To oSQLComm.Parameters.Count - 1
                        If (oSQLComm.Parameters(i).Direction = ParameterDirection.Output) Or _
                            (oSQLComm.Parameters(i).Direction = ParameterDirection.InputOutput) Or _
                            (oSQLComm.Parameters(i).Direction = ParameterDirection.ReturnValue) Then
                            cParam.Dimension = oSQLComm.Parameters(i).Size
                            cParam.Direction = oSQLComm.Parameters(i).Direction
                            cParam.Name = oSQLComm.Parameters(i).ParameterName
                            cParam.Type = oSQLComm.Parameters(i).SqlDbType
                            cParam.Value = oSQLComm.Parameters(i).Value
                            ParamOut.Add(cParam)
                        End If
                    Next i
                    Count = ParamOut.Count
                Catch ex As Exception
                    'strlog = "EXECUTE STORED ERROR: " + ex.Message
                    strlog = ex.Message
                    Return -1
                Finally
                    oSQLComm.Dispose()
                End Try
            Else
                Return -1
            End If
        Else
            Return -1
        End If
    End Function
    Public Overloads Function Execute(ByRef Ds As DataSet, ByRef Count As Int32) As Integer
        Dim i As Integer
        Dim oSQLAd As SqlDataAdapter
        Dim Param As SqlParameter
        Dim cParam As ParamType
        Dim retVal As Integer = 0

        If (cParameters.Count > 0) And (strName <> "") Then
            If (intState = ConnectionState.Open) Then
                Try
                    oSQLAd = New SqlDataAdapter
                    oSQLAd.SelectCommand = New SqlCommand(strName, osqlconn)
                    oSQLAd.SelectCommand.CommandType = CommandType.StoredProcedure
                    oSQLAd.SelectCommand.CommandTimeout = intCmdTimeout
                    For i = 1 To cParameters.Count
                        cParam = cParameters(i)
                        Param = New SqlParameter
                        Param.ParameterName = cParam.Name
                        Param.Value = cParam.Value
                        Param.SqlDbType = cParam.Type
                        Param.Size = cParam.Dimension
                        If cParam.Type.Equals(SqlDbType.Decimal) Then
                            Param.Scale = cParam.Scale
                        End If
                        Select Case cParam.Direction
                            Case DirectionType.INPUTPARAMETER
                                Param.Direction = ParameterDirection.Input
                            Case DirectionType.OUTPUTPARAMETER
                                Param.Direction = ParameterDirection.Output
                            Case DirectionType.INOUTPARAMETER
                                Param.Direction = ParameterDirection.InputOutput
                            Case DirectionType.RETURNVALUE
                                Param.Direction = ParameterDirection.ReturnValue
                        End Select
                        oSQLAd.SelectCommand.Parameters.Add(Param)
                    Next i
                Catch ex As Exception
                    'strlog = "EXECUTE STORED ERROR: " + ex.Message
                    strlog = ex.Message
                Finally
                    Try
                        Count = oSQLAd.Fill(Ds)
                        'If Count = 0 Then
                        '    Ds.Clear()
                        'End If
                        oSQLAd.Dispose()
                    Catch excc As Exception
                        retVal = -1
                        strlog = excc.Message
                    End Try
                End Try
            Else
                retVal = -1
            End If
        Else
            retVal = -1
        End If
        Return retVal
    End Function
    Public Function Clear() As Integer
        Dim i As Integer

        Dim intLen As Integer = cParameters.Count

        For i = 0 To intLen - 1
            cParameters.Remove(cParameters.Count)
        Next i
        Return 0
    End Function
End Class
