
Public Class ModelIncapacidad

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region

    Public Sub New()
    End Sub

    Public Function ActualizarFecRtaeps(ByVal numRad As String) As Boolean
        Try

            Dim fechaActual As Date = Date.Now

            sql = "UPDATE " & database & "..RTAEPS SET " &
                "FECACTEST = '" & fechaActual.ToString("yyyy-MM-dd") & "' " &
                "WHERE NUMRAD = '" & numRad.Trim() & "'"
            cls.Ejecutar(sql)
            Debug.WriteLine(sql)
            Return True
        Catch ex As Exception

            Return False
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try
    End Function

End Class
