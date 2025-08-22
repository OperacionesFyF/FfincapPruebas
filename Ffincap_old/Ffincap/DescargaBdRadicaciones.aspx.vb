Imports System.Data.SqlClient
Imports System.IO

Public Class DescargaBdRadicaciones
    Inherits System.Web.UI.Page

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Dim contadorIncap As Integer

        Try

            Dim connectionString As String = System.Configuration.ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

            Dim query As String = "SELECT R.NUMRAD, R.NO_RADICACION, R.NIT, R.NUMERO_IDENTIFICACION, CASE WHEN R.FECHA_RECEPCION IS NOT NULL THEN FORMAT(R.FECHA_RECEPCION, 'yyyy-MM-dd') ELSE NULL END AS FECHA_RECEPCION, 
                         CASE WHEN R.FECHA_INICIO_INCAPACIDAD IS NOT NULL THEN FORMAT(R.FECHA_INICIO_INCAPACIDAD, 'yyyy-MM-dd') ELSE NULL END AS FECHA_INICIO_INCAPACIDAD, 
                         CASE WHEN R.FECHA_FIN_INCAPACIDAD IS NOT NULL THEN FORMAT(R.FECHA_FIN_INCAPACIDAD, 'yyyy-MM-dd') ELSE NULL END AS FECHA_FIN_INCAPACIDAD, R.DIAS_INCAPACIDAD, R.DIAGNOSTICO, R.ORIGEN_ENFERMEDAD, 
                         R.TIPO_CONTINGENCIA, R.TIPO_ATENCION, R.TRAMITE, R.TOTAL_DOCUMENTOS_ENTREGADOS, R.ESTADO_INCAPACIDAD, CASE WHEN R.FECRECEMP IS NOT NULL THEN FORMAT(R.FECRECEMP, 'yyyy-MM-dd') ELSE NULL END AS FECRECEMP, 
                         R.PRORGA, REPLACE(REPLACE(R.OBSERV, ';', '-'), '""', '') AS OBSERV, REPLACE(REPLACE(R.TXTMEDNUMIDE, ';', '-'), '""', '') AS TXTMEDNUMIDE, REPLACE(REPLACE(R.TXTMEDNOM, ';', '-'), '""', '') AS TXTMEDNOM, 
                         REPLACE(REPLACE(R.TXTMEDRM, ';', '-'), '""', '') AS TXTMEDRM, REPLACE(REPLACE(R.TXTMEDTELCTO, ';', '-'), '""', '') AS TXTMEDTELCTO, REPLACE(REPLACE(R.TXTNUMINCEPS, ';', '-'), '""', '') AS TXTNUMINCEPS, 
                         R.TIPLOT, R.CAUDEV, R.FLGREL, CASE WHEN R.FECCAU IS NOT NULL THEN FORMAT(R.FECCAU, 'yyyy-MM-dd') ELSE NULL END AS FECCAU, 
                         R.VALINC, CASE WHEN R.FECINCEPS IS NOT NULL THEN FORMAT(R.FECINCEPS, 'yyyy-MM-dd') ELSE NULL END AS FECINCEPS, EM.NIT_EMPRESA, EM.TIPO_EMPLEADO, EM.TIPO_IDENTIFICACION, 
                         EM.NUMERO_IDENTIFICACION AS NUMERO_IDENTIFICACION_DOS, REPLACE(REPLACE(EM.APELLIDOS_NOMBRES, ';', '-'), '""', '') AS APELLIDOS_NOMBRES, CASE WHEN EM.FECHA_NACIMIENTO IS NOT NULL THEN FORMAT(EM.FECHA_NACIMIENTO, 'yyyy-MM-dd') ELSE NULL END AS FECHA_NACIMIENTO, EM.NO_CARNE, EM.AREA, 
                         CASE WHEN EM.FECHA_INGRESO IS NOT NULL THEN FORMAT(EM.FECHA_INGRESO, 'yyyy-MM-dd') ELSE NULL END AS FECHA_INGRESO, EM.IBC, EM.TURNO, EM.CARGO, EM.CENTRO_COSTO, EM.DIRECCION, EM.TELEFONO, EM.CELULAR, EM.EMAIL, 
                         EM.CODEPS, EM.CODAFP, EM.CODARL, EP.NIT AS NIT_DOS, EP.EMPRESA, EP.NOMFIR, EP.DESCAR, EP.CODEMP, EP.RUTALOGO, RT.NUMLOTE, RT.NUMRAD AS NUMRAD_DOS, RT.NUMDIAREC, RT.VALAPR, RT.ULTNUMDIAREC, RT.ULTVALAPR, 
                         RT.CAUDEV AS CAUDEV_DOS, REPLACE(REPLACE(RT.OBSERV, ';', '-'), '""', '') AS OBSERV_DOS, REPLACE(REPLACE(RT.NUMAUTPAG, ';', '-'), '""', '') AS NUMAUTPAG, CASE WHEN RT.FECCOB IS NOT NULL THEN FORMAT(RT.FECCOB, 'yyyy-MM-dd') ELSE NULL END AS FECCOB, REPLACE(REPLACE(RT.NUMCOMPAG, ';', '-'), '""', '') AS NUMCOMPAG, 
                         CASE WHEN RT.FECPAG IS NOT NULL THEN FORMAT(RT.FECPAG, 'yyyy-MM-dd') ELSE NULL END AS FECPAG, CASE WHEN RT.FECACTEST IS NOT NULL THEN FORMAT(RT.FECACTEST, 'yyyy-MM-dd') ELSE NULL END AS FECACTEST
                         FROM RADICACIONES AS R INNER JOIN EMPLEADO AS EM ON EM.NUMERO_IDENTIFICACION = R.NUMERO_IDENTIFICACION AND EM.NIT_EMPRESA = R.NIT INNER JOIN
                         EMPRESAS AS EP ON EP.NIT = R.NIT INNER JOIN RTAEPS AS RT ON RT.NUMRAD = R.NUMRAD"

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
