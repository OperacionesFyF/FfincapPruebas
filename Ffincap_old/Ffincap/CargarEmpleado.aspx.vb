Imports System.IO
Public Class CargarEmpleado
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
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
            If Not Me.FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Dim totalEmpleadosLeidos As Integer = 0
            Dim empleadosCargaExitosas As Integer = 0
            Dim numEmpleadosNoCargas As Integer = 0
            Dim empleadosNoCargas As String = ""
            Dim fechaHoraColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.Now, TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time"))
            Dim fechaActual As String = fechaHoraColombia.ToString("yyyy-MM-dd HH:mm:ss")
            Dim fechaActualFinDate As Date = Date.Now.AddDays(1080)
            Using reader As New StreamReader(csvFilePath)
                Dim leeCsvEncabezado As Boolean = False
                Do While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Exit Do
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue Do
                    End If
                    Dim dataParts As String() = line.Split(";"c)
                    totalEmpleadosLeidos += 1
                    Dim nit As String = dataParts(1).Trim()
                    Dim identificacion As String = dataParts(2).Trim()
                    Dim sql As String = $"SELECT COUNT(*) AS CANTIDAD FROM {database}..EMPRESAS WHERE NIT = '{nit}'"
                    ds = cls.CrearDS(sql)
                    Dim nitExiste As Integer = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                    sql = $"SELECT count(*) AS NUMERO_IDENTIFICACION FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION='{identificacion}' AND NIT_EMPRESA = '{nit}'"
                    ds = cls.CrearDS(sql)
                    Dim empleadoExiste As Integer = Integer.Parse(ds.Tables(0).Rows(0)("NUMERO_IDENTIFICACION").ToString())
                    Dim nitValida As Boolean = nitExiste > 0
                    If empleadoExiste = 0 AndAlso nitValida Then
                        sql = $"INSERT INTO {database}..EMPLEADO (NIT_EMPRESA,TIPO_EMPLEADO,TIPO_IDENTIFICACION,NUMERO_IDENTIFICACION,APELLIDOS_NOMBRES,FECHA_NACIMIENTO,NO_CARNE,AREA,FECHA_INGRESO,IBC,TURNO,CARGO,CENTRO_COSTO,DIRECCION,TELEFONO,CELULAR,EMAIL,CODEPS,CODAFP,CODARL) VALUES ('{nit}','{dataParts(3).Trim()}','{dataParts(4).Trim()}','{identificacion}','{dataParts(5).Trim()}','{dataParts(6).Trim()}','{dataParts(7).Trim()}','{dataParts(8).Trim()}','{dataParts(9).Trim()}','{dataParts(10).Trim()}','{dataParts(11).Trim()}','{dataParts(12).Trim()}','{dataParts(13).Trim()}','{dataParts(14).Trim()}','{dataParts(15).Trim()}','{dataParts(16).Trim()}','{dataParts(17).Trim()}','{dataParts(18).Trim()}','{dataParts(19).Trim()}','{dataParts(20).Trim()}')"
                        cls.Ejecutar(sql)
                        Dim sqlLog As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES ('Se agrego el empleado {dataParts(5).Trim().Replace("'", "''")} con el siguiente numero de identificacion: {identificacion} para la empresa con NIT {nit} en la fecha {fechaActual}', '{fechaActual}', 'INFO', '{Session("usuario").ToString().Replace("'", "''")}', 'CargaEmpleado', '{identificacion}')"
                        cls.Ejecutar(sqlLog)
                        sql = $"UPDATE {database}..HISTORICO_EPSS SET ESTADO = '0' WHERE NUM_IDENTIFICACION_EMPLEADO = '{identificacion}'"
                        cls.Ejecutar(sql)
                        sql = $"INSERT INTO {database}..HISTORICO_EPSS (NUM_IDENTIFICACION_EMPLEADO,CODEPS,FECHA_INICIAL,FECHA_FINAL,ESTADO) VALUES ('{identificacion}', '{dataParts(18).Trim()}', '{fechaActual}', '{fechaActualFinDate:yyyy-MM-dd}', '1')"
                        cls.Ejecutar(sql)
                        Dim sqlLogE As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES ('Se registro la eps con codigo {dataParts(18).Trim()} para el empleado {dataParts(5).Trim().Replace("'", "''")} con el siguiente numero de identificacion: {identificacion} para la empresa con NIT {nit} en la fecha {fechaActual}', '{fechaActual}', 'INFO', '{Session("usuario").ToString().Replace("'", "''")}', 'CargaEmpleado', '{identificacion}')"
                        cls.Ejecutar(sqlLogE)
                        empleadosCargaExitosas += 1
                    Else
                        numEmpleadosNoCargas += 1
                        empleadosNoCargas &= If(String.IsNullOrEmpty(empleadosNoCargas), "", ",") & identificacion
                    End If
                Loop
            End Using
            ocultarProcesamientoOk()
            reportarExito($"Archivo: {FileUploader.PostedFile.FileName}<br>Cargado exitosamente.")
            Me.txtTotalLeidas.Text = totalEmpleadosLeidos
            Me.txtNumCargaExitosa.Text = empleadosCargaExitosas
            Me.txtNumCargaError.Text = numEmpleadosNoCargas
            Me.txtNumRadCargaError.Text = empleadosNoCargas
            For Each ctrl As Control In New Control() {lblTotalLeidas, lblNumCargaExitosa, lblNumCargaError, lblNumRadCargaError, txtTotalLeidas, txtNumCargaExitosa, txtNumCargaError, txtNumRadCargaError}
                ctrl.Visible = True
            Next
            File.Delete(csvFilePath)
        Catch ex As Exception
            reportarError(ex.Message)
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