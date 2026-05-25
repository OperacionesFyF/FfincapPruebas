Imports System.Data.SqlClient
Imports System.IO
Public Class CargarCaja
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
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
            If Not Me.FileUploader.HasFile Then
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

            Dim totalLeidas As Integer = 0
            Dim exitosos As Integer = 0
            Dim omitidos As Integer = 0
            Dim registrosOmitidos As New List(Of String)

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
                    If dataParts.Length < 5 Then Continue Do

                    ' ── Validar que los campos clave no estén vacíos ──────
                    Dim reciboCaja As String = dataParts(0).Trim()
                    Dim nit As String = dataParts(1).Trim()
                    Dim fechaStr As String = dataParts(2).Trim()
                    Dim nombreEntidad As String = dataParts(3).Trim()
                    Dim valorStr As String = dataParts(4).Trim()

                    If String.IsNullOrEmpty(reciboCaja) OrElse
                   String.IsNullOrEmpty(nit) OrElse
                   String.IsNullOrEmpty(fechaStr) OrElse
                   String.IsNullOrEmpty(nombreEntidad) Then
                        omitidos += 1
                        registrosOmitidos.Add(
                        $"Línea con campos vacíos omitida: [{line}]|")
                        Continue Do
                    End If

                    ' ── Validar fecha ─────────────────────────────────────
                    Dim fechaPago As Date
                    If Not Date.TryParse(fechaStr, fechaPago) Then
                        omitidos += 1
                        registrosOmitidos.Add(
                        $"Recibo: {reciboCaja}  NIT: {nit} - Fecha inválida: [{fechaStr}]|")
                        Continue Do
                    End If

                    ' ── Validar NIT numérico ──────────────────────────────
                    Dim nitLong As Long
                    If Not Long.TryParse(nit, nitLong) Then
                        omitidos += 1
                        registrosOmitidos.Add(
                        $"Recibo: {reciboCaja} - NIT no numérico: [{nit}]|")
                        Continue Do
                    End If

                    ' ── Validar valor pagado ──────────────────────────────
                    Dim valorPagado As Integer
                    If Not Integer.TryParse(valorStr, valorPagado) Then
                        omitidos += 1
                        registrosOmitidos.Add(
                        $"Recibo: {reciboCaja}  NIT: {nit} - Valor inválido: [{valorStr}]|")
                        Continue Do
                    End If

                    totalLeidas += 1

                    Using con As New SqlConnection(connectionString)
                        con.Open()
                        Using cmd As New SqlCommand("sp_ProcesarCargaCaja", con)
                            cmd.CommandType = CommandType.StoredProcedure

                            cmd.Parameters.AddWithValue("@RECIBO_CAJA", reciboCaja)
                            cmd.Parameters.AddWithValue("@NIT", nitLong)
                            cmd.Parameters.AddWithValue("@FECHA_PAGO", fechaPago.ToString("yyyy-MM-dd"))
                            cmd.Parameters.AddWithValue("@NOMBRE_ENTIDAD", nombreEntidad)
                            cmd.Parameters.AddWithValue("@VALOR_PAGADO", valorPagado)

                            Dim retParam As New SqlParameter("@ReturnValue", SqlDbType.Int)
                            retParam.Direction = ParameterDirection.ReturnValue
                            cmd.Parameters.Add(retParam)

                            cmd.ExecuteNonQuery()

                            Dim resultado As Integer = CInt(retParam.Value)
                            Select Case resultado
                                Case 1
                                    exitosos += 1
                                Case 0
                                    exitosos += 1  ' En CAJA pero sin estado 14 en HISPAGOS
                                Case -1
                                    omitidos += 1
                                    registrosOmitidos.Add(
            $"Recibo: {reciboCaja}  NIT: {nit}  Entidad: {nombreEntidad} - Duplicado en CAJA|")
                                Case -2
                                    omitidos += 1
                                    registrosOmitidos.Add(
            $"Recibo: {reciboCaja}  NIT: {nit}  Entidad: {nombreEntidad} - No existe en CAJA|")
                                Case -3
                                    omitidos += 1
                                    registrosOmitidos.Add(
            $"Recibo: {reciboCaja}  NIT: {nit}  Valor: {valorPagado} - No existe combinación exacta en HISPAGOS|")
                            End Select
                        End Using
                    End Using
                Loop
            End Using

            ActualizarInterfaz(totalLeidas, exitosos, omitidos, registrosOmitidos)

            If totalLeidas = 0 Then
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            ElseIf exitosos = 0 Then
                reportarAdvertencia("Todos los registros ya existen, ninguno fue insertado.")
            Else
                reportarExito($"Archivo cargado. {exitosos} registro(s) insertado(s)." &
                          If(omitidos > 0, $" {omitidos} omitido(s) por duplicado.", ""))
            End If

            File.Delete(csvFilePath)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub ActualizarInterfaz(totalLeidas As Integer, exitosas As Integer, errores As Integer, registrosOmitidos As List(Of String))
        Try
            txtTotalLeidas.Text = totalLeidas.ToString()
            txtNumCargaExitosa.Text = exitosas.ToString()
            txtNumCargaError.Text = errores.ToString()

            If registrosOmitidos.Count > 0 Then
                txtNumRadCargaError.Text = String.Join(Environment.NewLine, registrosOmitidos)
            Else
                txtNumRadCargaError.Text = "Ninguno"
            End If

            lblTotalLeidas.Visible = True
            lblNumCargaExitosa.Visible = True
            lblNumCargaError.Visible = True
            lblNumRadCargaError.Visible = True
            txtTotalLeidas.Visible = True
            txtNumCargaExitosa.Visible = True
            txtNumCargaError.Visible = True
            txtNumRadCargaError.Visible = True
        Catch ex As Exception
            reportarError($"Error actualizando interfaz: {ex.Message}")
        End Try
    End Sub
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