
Public Class GestionarError

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region

#Region "Acciones Forma"
    Public Sub New()

    End Sub

#End Region

    Public Sub GuardarErrorBD(nivel As String, mensaje As String, usuario As String)
        Try
            If mensaje.Length > 999 Then
                mensaje = mensaje.Substring(0, 999)
            End If

            sql = "INSERT INTO " & database & "..LOGS_APP (NIVEL, FECHA_EJECUCION, USUARIO_EJECUCION, MENSAJE) " &
                " VALUES " &
                " ('" & nivel.ToString().Trim() & "', '" & DateTime.Now & "', '" & usuario.ToString().Trim() & "', '" & mensaje.ToString().Trim() & "')"
            cls.Ejecutar(sql)
        Catch ex As Exception

        End Try
    End Sub

End Class
