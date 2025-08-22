Imports System.Data
Imports System.IO
Imports System.Data.OleDb
Imports Azure.Storage.Files.Shares
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Security.Policy
Imports iText.Layout.Element
Public Class CargarAutSinPago
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim azureFile As New AzureFile
    Dim gestionarError As New GestionarError
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_oad(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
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
            CargarArchivo()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnResultado_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnResultado.Click
        Try
            Response.Redirect("~/ListadoCargaAutSinPago.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub CargarArchivo()
        Try
            Dim existioDato As Boolean = False
            Dim fechaActual As Date = Date.Now
            Dim totalIncapLeidas As Integer = 0
            Dim incapCargaExitosas As Integer = 0
            Dim incapNoCargas As Integer = 0
            Dim numRadIncapNoCargas As String = ""
            Dim nit As String = "0"
            Dim usuario As String = Session("usuario")
            sql = $"DELETE FROM {database}..AUT_SIN_PAGO_RES_CARGA WHERE USUARIO_CARGA = '{usuario}'"
            ds = cls.CrearDS(sql)
            sql = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) VALUES ('Se eliminó registro en AUT_SIN_PAGO_RES_CARGA para USUARIO_CARGA: {usuario}', GETDATE(), 'INFO', '{usuario}', 'EliminarAutSinPago')"
            cls.Ejecutar(sql)
            If Not Me.FileUploader.HasFile Then Exit Sub
            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then
                Directory.CreateDirectory(uploadFolderPath)
            End If
            Dim csvFileName As String = Path.GetFileName(FileUploader.FileName)
            Dim csvFilePath As String = Path.Combine(uploadFolderPath, csvFileName)
            FileUploader.SaveAs(csvFilePath)
            Using reader As New StreamReader(csvFilePath)
                Dim leeCsvEncabezado As Boolean = False
                While Not reader.EndOfStream
                    Dim line As String = reader.ReadLine()
                    If String.IsNullOrWhiteSpace(line) Then Exit While
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue While
                    End If
                    Dim dataParts As String() = line.Split(";"c)
                    If dataParts.Length < 5 Then Continue While
                    Dim cedula As String = dataParts(1).Trim()
                    Dim fechaInicio As Date = CDate(dataParts(2).Trim())
                    Dim fechaFinal As Date = CDate(dataParts(3).Trim())
                    Dim observacion As String = dataParts(4).Trim()
                    nit = dataParts(0).Trim()
                    totalIncapLeidas += 1
                    Dim estadoIncapacidad As String = ""
                    Dim estadoIncap As String = ""
                    Dim diagnosticoIncap As String = ""
                    Dim numRadIncap As String = ""
                    Dim noRadicadoIncap As String = ""
                    sql = $"SELECT * FROM {database}..RADICACIONES WHERE NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{cedula}' AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio:yyyy-MM-dd}' AND FECHA_FIN_INCAPACIDAD = '{fechaFinal:yyyy-MM-dd}'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count > 0 Then
                        Dim row = ds.Tables(0).Rows(0)
                        Dim valorIncap As Integer = Integer.Parse(row("VALINC").ToString())
                        estadoIncap = row("ESTADO_INCAPACIDAD").ToString()
                        diagnosticoIncap = row("DIAGNOSTICO").ToString()
                        numRadIncap = row("NUMRAD").ToString()
                        noRadicadoIncap = row("NO_RADICACION").ToString()
                        Dim diferenciaDias As Integer = (fechaFinal - fechaInicio).Days + 1
                        estadoIncapacidad = If((estadoIncap = "2" OrElse estadoIncap = "3" OrElse estadoIncap = "12") AndAlso
                                            (diferenciaDias = 1 OrElse diferenciaDias = 2) AndAlso valorIncap <= 1,
                                            "Ok",
                                            If(diferenciaDias > 2, "Dias no permitidos", "Valor no permitido"))
                        sql = $"SELECT TOP 1 FECHA_FIN_INCAPACIDAD FROM {database}..RADICACIONES WHERE NUMERO_IDENTIFICACION = '{cedula}' AND NIT = '{nit}' AND NO_RADICACION <> '{noRadicadoIncap}' AND DIAGNOSTICO = '{diagnosticoIncap}' ORDER BY FECHA_FIN_INCAPACIDAD DESC"
                        dsDos = cls.CrearDS(sql)
                        If dsDos.Tables(0).Rows.Count > 0 Then
                            Dim fechaFinProrroga As Date = CDate(dsDos.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD"))
                            Dim diff As Integer = (fechaInicio - fechaFinProrroga).Days
                            If diff >= 0 AndAlso diff + 1 <= 31 Then
                                estadoIncapacidad = "Es una prorroga"
                            End If
                        End If
                        sql = $"INSERT INTO AUT_SIN_PAGO_RES_CARGA (NUMRAD,NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,OBSERV,ESTADO_CARGA,FECUSUARIOCARGA,USUARIO_CARGA) " &
                          $"VALUES ('{numRadIncap}','{noRadicadoIncap}','{nit}','{cedula}','{fechaInicio:yyyy-MM-dd}','{fechaFinal:yyyy-MM-dd}','{observacion}','{estadoIncapacidad}','{fechaActual:yyyy-MM-dd}','{usuario}')"
                        cls.Ejecutar(sql)
                        Dim logMsg As New StringBuilder()
                        logMsg.Append($"Se hizo una carga de autorizacion sin pago para la incapacidad con numero de radicado: {noRadicadoIncap}, ")
                        logMsg.Append($"para la empresa con Nit: {nit}, del empleado con numero de identificacion: {cedula}, ")
                        logMsg.Append($"de la incapacidad que inicia el: {fechaInicio:yyyy-MM-dd}, y finaliza: {fechaFinal:yyyy-MM-dd}, ")
                        logMsg.Append($"con las observaciones {observacion}, el estado de carga es {estadoIncapacidad}")
                        sql = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                          $"VALUES ('{logMsg}', GETDATE(), 'INFO', '{usuario}', 'Carga AutSinPago', '{noRadicadoIncap}')"
                        cls.Ejecutar(sql)
                        incapCargaExitosas += 1
                        existioDato = True
                    Else
                        estadoIncapacidad = "No existe incap"
                        incapNoCargas += 1
                        If numRadIncapNoCargas <> "" Then numRadIncapNoCargas &= " | "
                        numRadIncapNoCargas &= $"CC: {cedula} - FecIni: {fechaInicio:yyyy-MM-dd} - {estadoIncapacidad}"
                    End If
                End While
            End Using
            If Not existioDato Then
                reportarAdvertencia("Deben existir datos en el archivo a cargar.")
            Else
                Dim logMsg As New StringBuilder()
                logMsg.Append("Se insertó un registro en AUD_RADICA_RESULTADO_CARGA con los siguientes datos: ")
                logMsg.Append($"Usuario: {usuario}, Fecha: {fechaActual:yyyy-MM-dd}, NIT: {nit}")
                Dim mensajeEscapado As String = logMsg.ToString().Replace("'", "''")
                sql = $"INSERT INTO {database}..AUD_RADICA_RESULTADO_CARGA (USUARIO, FECHA, NIT) " &
                 $"VALUES ('{usuario}', '{fechaActual:yyyy-MM-dd}', '{nit}')"
                cls.Ejecutar(sql)
                sql = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                 $"VALUES ('{mensajeEscapado}', GETDATE(), 'INFO', '{usuario}', 'AUD_RADICA_RESULTADO_CARGA', '{nit}')"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito($"Archivo: {FileUploader.FileName} fue cargado exitosamente.")
                txtTotalLeidas.Text = totalIncapLeidas
                txtNumCargaExitosa.Text = incapCargaExitosas
                txtNumCargaError.Text = incapNoCargas
                txtNumRadCargaError.Text = numRadIncapNoCargas
                lblTotalLeidas.Visible = True
                lblNumCargaExitosa.Visible = True
                lblNumCargaError.Visible = True
                lblNumRadCargaError.Visible = True
                txtTotalLeidas.Visible = True
                txtNumCargaExitosa.Visible = True
                txtNumCargaError.Visible = True
                txtNumRadCargaError.Visible = True
                btnResultado.Visible = True
            End If
        Catch ex As Exception
            reportarError("Se produjo un error durante la carga: " & ex.Message)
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
End Class