Imports System.Data
Imports System.Data.OleDb
Imports System.IO
Imports iText.Layout.Element
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Public Class CargaFormulario
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString


#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            cargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarArchivo()
        Try
            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Dim existioDato As Boolean = False
            Using conn As New SqlClient.SqlConnection(database)
                conn.Open()
                Using reader As New StreamReader(csvFilePath)
                    Dim leeCsvEncabezado As Boolean = False
                    Do While Not reader.EndOfStream
                        Dim line As String = reader.ReadLine().Trim()
                        If String.IsNullOrEmpty(line) Then Continue Do
                        If Not leeCsvEncabezado Then
                            leeCsvEncabezado = True
                            Continue Do
                        End If
                        Dim dataParts As String() = line.Split(";"c)
                        If dataParts.Length < 28 Then Continue Do
                        Dim numRadicacionWeb As String = dataParts(0).Trim()
                        Dim checkSQL As String = "SELECT COUNT(*) FROM RADICACIONES_FORMULARIOS WHERE NUM_RADICACION_WEB = @NUM_RADICACION_WEB"
                        Using checkCmd As New SqlClient.SqlCommand(checkSQL, conn)
                            checkCmd.Parameters.AddWithValue("@NUM_RADICACION_WEB", numRadicacionWeb)
                            Dim count As Integer = Convert.ToInt32(checkCmd.ExecuteScalar())
                            If count > 0 Then Continue Do
                        End Using
                        Dim insertSQL As String = "
                            INSERT INTO RADICACIONES_FORMULARIOS 
                            (NUM_RADICACION_WEB, ORIGEN_FORMULARIO, NIT, NUMERO_IDENTIFICACION, FECHA_FF, FECHA_RECEP_EMPRESA, FECHA_INICIA_INCAP, FECHA_FINAL_INCAP, 
                             FECHA_CAUSACION, DIAS_INCAPACIDAD, DIAGNOSTICO, CODEPS, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE, OBSERVACION, 
                             TOTAL_DOC_ENTREGADOS, DOCUMENTO_ANEXO, OBSERVACIONES_DOCS, FEC_RADICACION_SIST, DOC_INCAP_MEDICA, DOC_RESUMEN_ATENCION, 
                             DOC_FOTO_CEDULA, DOC_REG_CIV_NACIMIENTO, DOC_FURIPS, DOC_INCAP_MEDICA_MADRE) 
                            VALUES 
                            (@NUM_RADICACION_WEB, @ORIGEN_FORMULARIO, @NIT, @NUMERO_IDENTIFICACION, @FECHA_FF, @FECHA_RECEP_EMPRESA, @FECHA_INICIA_INCAP, @FECHA_FINAL_INCAP, 
                             @FECHA_CAUSACION, @DIAS_INCAPACIDAD, @DIAGNOSTICO, @CODEPS, @ORIGEN_ENFERMEDAD, @TIPO_CONTINGENCIA, @TIPO_ATENCION, @TRAMITE, @OBSERVACION, 
                             @TOTAL_DOC_ENTREGADOS, @DOCUMENTO_ANEXO, @OBSERVACIONES_DOCS, @FEC_RADICACION_SIST, @DOC_INCAP_MEDICA, @DOC_RESUMEN_ATENCION, 
                             @DOC_FOTO_CEDULA1, @DOC_FOTO_CEDULA, @DOC_FURIPS, @DOC_INCAP_MEDICA_MADRE)"
                        Using cmd As New SqlClient.SqlCommand(insertSQL, conn)
                            cmd.Parameters.AddWithValue("@NUM_RADICACION_WEB", dataParts(0))
                            cmd.Parameters.AddWithValue("@ORIGEN_FORMULARIO", dataParts(2))
                            cmd.Parameters.AddWithValue("@NIT", dataParts(3))
                            cmd.Parameters.AddWithValue("@NUMERO_IDENTIFICACION", dataParts(4))
                            cmd.Parameters.AddWithValue("@FECHA_FF", parseDate(dataParts(5)))
                            cmd.Parameters.AddWithValue("@FECHA_RECEP_EMPRESA", parseDate(dataParts(6)))
                            cmd.Parameters.AddWithValue("@FECHA_INICIA_INCAP", parseDate(dataParts(7)))
                            cmd.Parameters.AddWithValue("@FECHA_FINAL_INCAP", parseDate(dataParts(8)))
                            cmd.Parameters.AddWithValue("@FECHA_CAUSACION", parseDate(dataParts(9)))
                            cmd.Parameters.AddWithValue("@DIAS_INCAPACIDAD", dataParts(10))
                            cmd.Parameters.AddWithValue("@DIAGNOSTICO", dataParts(11))
                            cmd.Parameters.AddWithValue("@CODEPS", dataParts(12))
                            cmd.Parameters.AddWithValue("@ORIGEN_ENFERMEDAD", dataParts(13))
                            cmd.Parameters.AddWithValue("@TIPO_CONTINGENCIA", dataParts(14))
                            cmd.Parameters.AddWithValue("@TIPO_ATENCION", dataParts(15))
                            cmd.Parameters.AddWithValue("@TRAMITE", dataParts(16))
                            cmd.Parameters.AddWithValue("@OBSERVACION", dataParts(17))
                            cmd.Parameters.AddWithValue("@TOTAL_DOC_ENTREGADOS", dataParts(18))
                            cmd.Parameters.AddWithValue("@DOCUMENTO_ANEXO", dataParts(19))
                            cmd.Parameters.AddWithValue("@OBSERVACIONES_DOCS", dataParts(20))
                            cmd.Parameters.AddWithValue("@FEC_RADICACION_SIST", parseDate(dataParts(21)))
                            cmd.Parameters.AddWithValue("@DOC_INCAP_MEDICA", dataParts(22))
                            cmd.Parameters.AddWithValue("@DOC_RESUMEN_ATENCION", dataParts(23))
                            cmd.Parameters.AddWithValue("@DOC_FOTO_CEDULA1", dataParts(24))
                            cmd.Parameters.AddWithValue("@DOC_FOTO_CEDULA", dataParts(25))
                            cmd.Parameters.AddWithValue("@DOC_FURIPS", dataParts(26))
                            cmd.Parameters.AddWithValue("@DOC_INCAP_MEDICA_MADRE", dataParts(27))
                            cmd.ExecuteNonQuery()
                        End Using
                        mdIncap.ActualizarFecRtaeps(dataParts(0).Trim())
                        existioDato = True
                    Loop
                End Using
            End Using
            If existioDato Then
                ocultarProcesamientoOk()
                reportarExito("Archivo cargado exitosamente.")
            Else
                reportarAdvertencia("No se encontraron registros válidos para cargar.")
            End If
            File.Delete(csvFilePath)
        Catch ex As Exception
            reportarError("Error: " & ex.Message)
        End Try
    End Sub
    Private Function parseDate(value As String) As Object
        Dim parsedDate As DateTime
        If DateTime.TryParse(value.Trim(), parsedDate) Then
            Return parsedDate
        Else
            Return DBNull.Value
        End If
    End Function
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
        For Each ctrl As Control In controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo As String In prefijos
                    If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                        ctrl.Visible = False
                        Exit For
                    End If
                Next
            End If
            If ctrl.HasControls() Then
                OcultarControles(ctrl.Controls, prefijos)
            End If
        Next
    End Sub
#End Region
#Region "Control Error - Advertencia"
    Private Sub reportarError(ByVal pi_sError As String)
        Try
            Me.lblError.Text = pi_sError
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub
    Private Sub inicializarError()
        Try
            Me.lblError.Visible = False
            Me.imgError.Visible = False
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub
    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertencia.Text = pi_sMensaje
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub
    Private Sub inicializarAdvertencia()
        Try
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub
    Private Sub reportarExito(ByVal pi_sMensaje As String)
        Try
            Me.lblExito.Text = pi_sMensaje
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
    Private Sub inicializarExito()
        Try
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
#End Region
#Region "Control Log"
#End Region
End Class