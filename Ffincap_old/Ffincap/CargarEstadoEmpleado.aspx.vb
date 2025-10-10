Imports System.Data
Imports System.Data.OleDb
Imports System.Globalization
Imports System.IO
Imports DocumentFormat.OpenXml.Drawing.Diagrams
Imports iText.Layout.Element
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Public Class CargarEstadoEmpleado
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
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
            Dim nombre As String = Session("nombre")
            If Not FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If

            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If

            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)

            Dim existioDato As Boolean = False
            Dim insertsHusi As New System.Text.StringBuilder()
            Dim epsProcesadas As New HashSet(Of String)()

            Using reader As New StreamReader(csvFilePath)
                Dim leeCsvEncabezado As Boolean = False
                Dim batchCount As Integer = 0
                Dim batchSize As Integer = 500

                Do While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()?.Trim()
                    If String.IsNullOrEmpty(line) Then Continue Do
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue Do
                    End If

                    Dim dp As String() = line.Split(";"c)
                    If dp.Length < 11 Then Continue Do


                    Dim secuencial = dp(0).Trim()
                    Dim nit = dp(1).Trim()
                    Dim identificacion = dp(2).Trim()
                    Dim nombres = dp(3).Trim()
                    Dim concepto = dp(4).Trim()
                    Dim nombreconcepto = dp(5).Trim()
                    Dim cantidad = dp(6).Trim()
                    Dim valor As String = dp(7).Trim()
                    Dim fecha_acumula = ConvertirFecha(dp(8).Trim(), "FECHA_ACUMULA")
                    Dim obsercaciones = dp(9).Trim()
                    Dim NunInc As String = dp(10).Trim()


                    insertsHusi.AppendLine($"
    INSERT INTO {database}..CONTABILIDAD (
        SECUENCIAL_INCAPACIDAD, NIT, NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, CONCEPTO, NOMBRE_CONCEPTO,
        CANTIDAD, VALOR, OBSERVACIONES, FECHA_ACUMULA, NUMERO_INCAPACIDAD
    ) VALUES (
        '{secuencial.Replace("'", "''")}',
        '{nit.Replace("'", "''")}',
        '{identificacion.Replace("'", "''")}',
        '{nombres.Replace("'", "''")}',
        '{concepto}',
        '{nombreconcepto.Replace("'", "''")}',
        '{cantidad.Replace("'", "''")}',
        '{valor.Replace("'", "''")}',
        '{obsercaciones.Replace("'", "''")}',
        {If(fecha_acumula.HasValue, $"'{fecha_acumula.Value:yyyy-MM-dd}'", "NULL")},
        '{NunInc.Replace("'", "''")}'
    );
")

                    batchCount += 1
                    existioDato = True
                    If batchCount >= batchSize Then
                        cls.Ejecutar(insertsHusi.ToString())
                        insertsHusi.Clear()
                        batchCount = 0
                    End If
                Loop
            End Using
            If existioDato AndAlso insertsHusi.Length > 0 Then
                cls.Ejecutar(insertsHusi.ToString())
            End If

            If existioDato Then
                For Each eps In epsProcesadas
                    mdIncap.ActualizarFecRtaeps(eps)
                Next
                ocultarProcesamientoOk()
                reportarExito("Archivo: " & FileUploader.FileName & " fue cargado exitosamente.")
            Else
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            End If

            File.Delete(csvFilePath)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


    Private Function ConvertirFecha(valor As String, campo As String) As Date?
        If String.IsNullOrWhiteSpace(valor) Then Return Nothing

        ' Si tiene un rango como "2/07/2018 - 05/07/2017", tomar solo la primera fecha
        Dim fechaLimpia As String = valor.Split("-"c)(0).Trim()

        Dim formatos() As String = {"dd/MM/yyyy", "d/M/yyyy", "d/MM/yyyy", "dd/M/yyyy"}

        Dim fechaConvertida As Date
        If Date.TryParseExact(fechaLimpia, formatos, Globalization.CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, fechaConvertida) Then
            Return fechaConvertida
        Else
            Throw New Exception($"La fecha '{valor}' en el campo '{campo}' no tiene el formato válido 'dd/MM/yyyy'.")
        End If
    End Function




    Private Function limpiarValorEntero(valorTexto As String) As Integer
        Try
            If String.IsNullOrWhiteSpace(valorTexto) Then Return 0
            valorTexto = valorTexto.Replace("$", "").Replace(".", "").Replace(",", "").Trim()
            Return Integer.Parse(valorTexto)
        Catch
            Return 0
        End Try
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