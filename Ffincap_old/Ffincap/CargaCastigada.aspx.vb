Imports System.Data
Imports System.IO
Imports System.Data.OleDb
Imports Azure.Storage.Files.Shares
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Security.Policy
Imports iText.Layout.Element
Public Class CargaCastigada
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
            Response.Redirect("~/ListadoCargaCastigada.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub CargarArchivo()
        Try
            Dim existioDato As Boolean = False
            Dim totalIncapLeidas As Integer = 0
            Dim incapCargaExitosas As Integer = 0
            Dim incapNoCargas As Integer = 0
            Dim numRadIncapNoCargas As String = ""
            Dim nit As String = "0"
            Dim usuario As String = Session("usuario")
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
                    If String.IsNullOrWhiteSpace(line) Then Continue While
                    If Not leeCsvEncabezado Then
                        leeCsvEncabezado = True
                        Continue While
                    End If

                    Dim dataParts As String() = line.Split(";"c)
                    If dataParts.Length < 7 Then
                        ' fila con columnas faltantes
                        incapNoCargas += 1
                        Continue While
                    End If

                    Dim nitTemp As String = dataParts(0).Trim()
                    Dim cedula As String = dataParts(1).Trim()
                    Dim fechaInicioStr As String = dataParts(2).Trim()
                    Dim fechaFinalStr As String = dataParts(3).Trim()
                    Dim observacion As String = dataParts(4).Trim()
                    Dim Secuencial As String = dataParts(5).Trim()
                    Dim fechaCastigoStr As String = dataParts(6).Trim()

                    ' Validaciones básicas de presencia
                    If String.IsNullOrEmpty(nitTemp) OrElse String.IsNullOrEmpty(cedula) OrElse
                   String.IsNullOrEmpty(fechaInicioStr) OrElse String.IsNullOrEmpty(fechaFinalStr) OrElse
                   String.IsNullOrEmpty(Secuencial) Then
                        incapNoCargas += 1
                        If numRadIncapNoCargas <> "" Then numRadIncapNoCargas &= " | "
                        numRadIncapNoCargas &= $"CC: {cedula} - FecIni: {fechaInicioStr} - Datos incompletos"
                        Continue While
                    End If

                    Dim fechaInicio As Date
                    Dim fechaFinal As Date
                    If Not Date.TryParse(fechaInicioStr, fechaInicio) Then
                        incapNoCargas += 1
                        If numRadIncapNoCargas <> "" Then numRadIncapNoCargas &= " | "
                        numRadIncapNoCargas &= $"CC: {cedula} - FecIni: {fechaInicioStr} - Fecha inicio inválida"
                        Continue While
                    End If
                    If Not Date.TryParse(fechaFinalStr, fechaFinal) Then
                        incapNoCargas += 1
                        If numRadIncapNoCargas <> "" Then numRadIncapNoCargas &= " | "
                        numRadIncapNoCargas &= $"CC: {cedula} - FecFin: {fechaFinalStr} - Fecha fin inválida"
                        Continue While
                    End If

                    ' Parse de fechaCastigo (columna 7). Si falla, se toma ahora.
                    Dim fechaCastigo As Date
                    If Not Date.TryParse(fechaCastigoStr, fechaCastigo) Then
                        fechaCastigo = DateTime.Now
                    End If

                    nit = nitTemp
                    totalIncapLeidas += 1

                    Dim estadoIncapacidad As String = ""
                    Dim estadoIncap As String = ""
                    Dim noRadicadoIncap As String = ""

                    sql = $"SELECT * FROM {database}..HISTORIAL_HUSI " &
                      $"WHERE NIT = '{nit}' AND NO_IDENTIFICACION = '{cedula}' " &
                      $"AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio:yyyy-MM-dd}' " &
                      $"AND FECHA_FIN_INCAPACIDAD = '{fechaFinal:yyyy-MM-dd}' " &
                      $"AND SECUENCIAL_KACTUS = '{Secuencial}'"
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows.Count > 0 Then
                        Dim row = ds.Tables(0).Rows(0)
                        Dim valorIncap As Integer = 0
                        Integer.TryParse(row("VALOR_HUSI").ToString(), valorIncap)
                        estadoIncap = row("ESTADO_FINAL_PROCESO").ToString()
                        noRadicadoIncap = row("NO_RADICACION").ToString()

                        ' Si el estado actual es GASTO o CXC entonces lo marcamos como Ok (y procedemos a castigar)
                        estadoIncapacidad = If(estadoIncap.ToUpper().Trim() = "GASTO" OrElse estadoIncap.ToUpper().Trim() = "CXC", "Ok", "Valor no permitido")

                        ' <-- CORRECCIÓN: actualizar cuando sea "Ok" (es decir, cuando el estado esté permitido) -->
                        If estadoIncapacidad = "Ok" Then
                            ' Sanitizar observación para evitar errores de comillas
                            observacion = observacion.Replace("'", "''")

                            Dim updateSql1 As String = $"UPDATE {database}..HISTORIAL_HUSI SET " &
                           $"OBSERVACIONES = '{observacion}', " &
                           $"FECHA_CASTIGO = '{fechaCastigo:yyyy-MM-dd}', " &
                           $"ESTADO_FINAL_PROCESO = 'CASTIGADA' " &
                           $"WHERE SECUENCIAL_KACTUS = '{Secuencial}'"
                            cls.Ejecutar(updateSql1)

                            Dim updateSql2 As String = $"UPDATE {database}..CONTABILIDAD SET " &
                           $"OBSERVACIONES = '{observacion}', " &
                           $"ESTADO_PROCESO_INICIAL = 'CASTIGADA' " &
                           $"WHERE SECUENCIAL_INCAPACIDAD = '{Secuencial}'"
                            cls.Ejecutar(updateSql2)

                            Dim logMsg As New StringBuilder()
                            logMsg.Append($"Se hizo una carga cambio de estado a castigada para el numero de radicado: {noRadicadoIncap}, ")
                            logMsg.Append($"para la empresa con Nit: {nit}, del empleado con numero de identificacion: {cedula}, ")
                            logMsg.Append($"de la incapacidad que inicia el: {fechaInicio:yyyy-MM-dd}, y finaliza: {fechaFinal:yyyy-MM-dd}, ")
                            logMsg.Append($"con las observaciones {observacion}, el estado de carga es {estadoIncapacidad}")

                            Dim insertLogSql = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                           $"VALUES ('{logMsg.ToString()}', GETDATE(), 'INFO', '{usuario}', 'Carga AutSinPago', '{noRadicadoIncap}')"
                            cls.Ejecutar(insertLogSql)

                            incapCargaExitosas += 1
                            existioDato = True
                        Else
                            ' Estado no permitido
                            incapNoCargas += 1
                            If numRadIncapNoCargas <> "" Then numRadIncapNoCargas &= " | "
                            numRadIncapNoCargas &= $"CC: {cedula} - Sec: {Secuencial} - Estado actual: {estadoIncap}"
                        End If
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
                ocultarProcesamientoOk()
                reportarExito($"Archivo: {FileUploader.FileName} fue cargado exitosamente.")
                txtTotalLeidas.Text = totalIncapLeidas.ToString()
                txtNumCargaExitosa.Text = incapCargaExitosas.ToString()
                txtNumCargaError.Text = incapNoCargas.ToString()
                txtNumRadCargaError.Text = numRadIncapNoCargas
                lblNumRadCargaError.Text = numRadIncapNoCargas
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