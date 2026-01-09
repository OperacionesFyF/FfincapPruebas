Imports System.Data.SqlClient
Public Class clsDatos
    Public Function CrearDS(ByVal query As String) As DataSet
        Try
            Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
            Dim adp As New SqlDataAdapter(query, Conn)
            Dim ds As New DataSet
            adp.Fill(ds)
            Return ds
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try
    End Function
    Public Function CrearDSFormWeb(ByVal query As String) As DataSet
        Try
            Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstrFormWeb").ConnectionString)
            Dim adp As New SqlDataAdapter(query, Conn)
            Dim ds As New DataSet
            adp.Fill(ds)
            Return ds
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try
    End Function

    Public Function CrearDSParametros(ByVal query As String, Optional ByVal parametros As List(Of SqlParameter) = Nothing) As DataSet
        Try
            Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
            Dim cmd As New SqlCommand(query, Conn)
            If parametros IsNot Nothing AndAlso parametros.Count > 0 Then
                For Each parametro In parametros
                    cmd.Parameters.Add(parametro)
                Next
            End If
            Dim adp As New SqlDataAdapter(cmd)
            Dim ds As New DataSet
            adp.Fill(ds)
            Return ds
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try

    End Function
    Public Function Ejecutar(ByVal strlSql As String) As Short
        Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
        Try
            Dim cmd As New SqlCommand(strlSql, Conn)
            Conn.Open()
            Dim res As Short = cmd.ExecuteNonQuery()
            Conn.Close()
            Return res
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        Finally
            If (Conn.State <> ConnectionState.Closed) Then
                Conn.Close()
            End If
        End Try
    End Function
    Public Function EjecutarFormWeb(ByVal strlSql As String) As Short
        Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstrFormWeb").ConnectionString)
        Try
            Dim cmd As New SqlCommand(strlSql, Conn)
            Conn.Open()
            Dim res As Short = cmd.ExecuteNonQuery()
            Conn.Close()
            Return res
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        Finally
            If (Conn.State <> ConnectionState.Closed) Then
                Conn.Close()
            End If
        End Try
    End Function
    Public Function EjecutarScalar(ByVal strlSql As String) As Object
        Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
        Try
            Dim cmd As New SqlCommand(strlSql, Conn)
            Conn.Open()
            Dim result As Object = cmd.ExecuteScalar()
            Conn.Close()
            If IsDBNull(result) OrElse result Is Nothing Then
                Return 0
            Else
                Return result
            End If
        Catch ex As Exception
            Throw New System.Exception("Error en EjecutarScalar: " & ex.Message)
        Finally
            If (Conn.State <> ConnectionState.Closed) Then
                Conn.Close()
            End If
        End Try
    End Function
    Public Function EjecutarConParametros(ByVal query As String, Optional ByVal parametros As List(Of SqlParameter) = Nothing) As Short
        Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
        Try
            Dim cmd As New SqlCommand(query, Conn)
            If parametros IsNot Nothing AndAlso parametros.Count > 0 Then
                For Each parametro In parametros
                    cmd.Parameters.Add(parametro)
                Next
            End If
            Conn.Open()
            Dim res As Short = cmd.ExecuteNonQuery()
            Conn.Close()
            Return res
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error en EjecutarConParametros: " & ex.Message)
        Finally
            If Conn.State <> ConnectionState.Closed Then Conn.Close()
        End Try
    End Function
    Public Sub EjecutarSP(nombreSP As String, parametros As List(Of SqlParameter))
        Dim connString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

        Using conn As New SqlConnection(connString)
            Using cmd As New SqlCommand(nombreSP, conn)
                cmd.CommandType = CommandType.StoredProcedure
                cmd.CommandTimeout = 120

                If parametros IsNot Nothing Then
                    For Each param As SqlParameter In parametros
                        cmd.Parameters.Add(param)
                    Next
                End If

                Try
                    conn.Open()
                    cmd.ExecuteNonQuery()
                Catch ex As SqlException
                    Throw New Exception($"Error al ejecutar SP {nombreSP}: {ex.Message}", ex)
                Finally
                    If conn.State = ConnectionState.Open Then
                        conn.Close()
                    End If
                End Try
            End Using
        End Using
    End Sub

    Public Function CargarDT(ByVal query As String) As DataTable
        Try
            Dim Conn As New SqlConnection(System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString)
            Dim adp As New SqlDataAdapter(query, Conn)
            Dim dt As New DataTable
            adp.Fill(dt)
            Return dt
        Catch ex As Exception
            Throw New System.Exception("Error en CargarDT: " & ex.Message)
        End Try
    End Function
    Public Function EjecutarSPConResultado(nombreSP As String, parametros As List(Of SqlParameter)) As DataSet
        Dim ds As New DataSet()
        Dim connString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

        Using conn As New SqlConnection(connString)
            Using cmd As New SqlCommand(nombreSP, conn)
                cmd.CommandType = CommandType.StoredProcedure
                cmd.CommandTimeout = 120

                If parametros IsNot Nothing Then
                    For Each param As SqlParameter In parametros
                        cmd.Parameters.Add(param)
                    Next
                End If

                Try
                    conn.Open()
                    Using adapter As New SqlDataAdapter(cmd)
                        adapter.Fill(ds)
                    End Using
                Catch ex As SqlException
                    Throw New Exception($"Error al ejecutar SP {nombreSP}: {ex.Message}", ex)
                Finally
                    If conn.State = ConnectionState.Open Then
                        conn.Close()
                    End If
                End Try
            End Using
        End Using

        Return ds
    End Function
End Class
