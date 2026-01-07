Imports System.Data.SqlClient
Imports System.IO

Public Class DescargaBdRadicaciones
    Inherits System.Web.UI.Page

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Dim contadorIncap As Integer

        Try

            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

            Dim query As String = "EXEC sp_DescargaBdRadicaciones"

            Using connection As New SqlConnection(connectionString)
                Using command As New SqlCommand(query, connection)
                    connection.Open()

                    Using reader As SqlDataReader = command.ExecuteReader()
                        Using sw As New StringWriter()
                            ' Escribir las columnas
                            For i As Integer = 0 To reader.FieldCount - 1
                                sw.Write($"{reader.GetName(i)};")
                            Next
                            sw.WriteLine()

                            ' Escribir los datos
                            While reader.Read()
                                contadorIncap = contadorIncap + 1
                                For i As Integer = 0 To reader.FieldCount - 1
                                    'sw.Write($"{reader(i).ToString()};")
                                    sw.Write($"{reader(i)};")
                                Next
                                sw.WriteLine()
                            End While

                            Dim uploadFolder As String = Server.MapPath("~/Upload/")
                            If Not Directory.Exists(uploadFolder) Then
                                Directory.CreateDirectory(uploadFolder)
                            End If

                            Dim fileName As String = Path.Combine(uploadFolder, "Datos.csv")

                            File.WriteAllText(fileName, sw.ToString())

                            'Descargar el archivo CSV
                            Response.Clear()
                            Response.ContentType = "text/csv"
                            Response.AddHeader("Content-Disposition", "attachment;filename=Datos.csv")
                            Response.TransmitFile(fileName)
                            Response.Flush()
                            Response.End()
                        End Using
                    End Using
                End Using
            End Using

        Catch ex As Exception

            Debug.WriteLine($"Error: {ex.Message}<br />")
            Debug.WriteLine($"StackTrace: {ex.StackTrace}")

        End Try

        Debug.WriteLine("cantidad incaps" & contadorIncap)

    End Sub

End Class
