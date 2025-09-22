Imports System.ComponentModel.Composition
Imports System.Data.SqlClient
Imports System.Globalization
Imports System.Security.Policy
Imports Azure
Imports Azure.Core
Imports Azure.Storage
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Public Class RegistrarIncapacidades
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Dim numeroRadicado As String
            Dim tramite As String
            sql = "SELECT NIT FROM " & database & "..empresas " &
                " WHERE CODEMP ='" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            Me.txtNit.Text = ds.Tables(0).Rows(0).Item("NIT").ToString
            Me.hdfNitSesion.Value = ds.Tables(0).Rows(0).Item("NIT").ToString
            If Not IsPostBack Then
                numeroRadicado = Session("numRadicado")
                tramite = Request.QueryString.Item("tramite")
                sql = "SELECT DIADES " &
                    " FROM " & database & "..DIAGNOSTICOS GROUP BY DIADES"
                ds = cls.CrearDS(sql)
                Me.ddlDiagnostico.DataSource = ds
                Me.ddlDiagnostico.DataTextField = "DIADES"
                Me.ddlDiagnostico.DataBind()
                sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD " &
                   " FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD "
                ds = cls.CrearDS(sql)
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA " &
                    " FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('1','4','5','6') "
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_ATENCION " &
                    " FROM " & database & "..TIPOS_ATENCION "
                ds = cls.CrearDS(sql)
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '1' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
                btnSubirPDF.Visible = True
                If numeroRadicado <> "" Then
                    If tramite = "devuelta" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarDevuelta()
                        Button1.Visible = True
                    ElseIf tramite = "tramite" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarTramite()
                        Button1.Visible = True
                    ElseIf tramite = "rechazada" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarRechazo()
                        Button1.Visible = True
                    ElseIf tramite = "autorizaPago" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarAutorizaPago()
                        Button1.Visible = True
                    ElseIf tramite = "autorizaSinPago" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarAutorizaSinPago()
                        Button1.Visible = True
                    ElseIf tramite = "listadoPagos" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoPago()
                        Button1.Visible = True
                    ElseIf tramite = "listadoPagosTotales" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoPagoTotal()
                        Button1.Visible = True
                    ElseIf tramite = "listadoReenviadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoReenviadas()
                        Button1.Visible = True
                    ElseIf tramite = "listadoIncapTotales" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarlistadoIncapTotales()
                        Button1.Visible = True
                    ElseIf tramite = "listadoRepetidas" Then
                        Me.hdfNumRad.Value = 0
                        Me.hdfNumRadicado.Value = numeroRadicado
                        cargarlistadoRepetidas()
                        Button1.Visible = True
                    ElseIf tramite = "listadoAutorizadasSinPago" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarlistadoAutorizadasSinPago()
                        Button1.Visible = True
                    ElseIf tramite = "listadoEliminadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoEliminadas()
                        Button1.Visible = True
                    ElseIf tramite = "eliminar" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarParaEliminar()
                        Button1.Visible = True
                    ElseIf tramite = "listadoRechazadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                        cargarListadoRechazadas()
                        Button1.Visible = True
                    ElseIf tramite = "listadoReprocesadas" Then
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                    Else
                        Me.hdfNumRad.Value = numeroRadicado
                        cargardetalle()
                    End If
                ElseIf Request.QueryString.Item("regIncapInterac") = "si" Then
                    cargarDetalleRegNueEmpl()
                End If
                Session.Remove("numRadicado")
            End If
        Catch ex As Exception
        End Try
    End Sub
#Region "Acciones objetos"
    Private Sub RegistrarLog(mensaje As String, nivel As String, usuario As String, proceso As String, identificador As String)
        Try
            Dim sqlLog As String =
            "INSERT INTO logs (log_message, Nivel, USUARIO, PROCESO, IDENTIFICADOR, Fecha) " &
            "VALUES (@mensaje, @nivel, @usuario, @proceso, @identificador, GETDATE())"

            Dim parametros As New List(Of SqlParameter) From {
            New SqlParameter("@mensaje", mensaje),
            New SqlParameter("@nivel", nivel),
            New SqlParameter("@usuario", usuario),
            New SqlParameter("@proceso", proceso),
            New SqlParameter("@identificador", identificador)
        }

            cls.EjecutarConParametros(sqlLog, parametros)
        Catch
        End Try
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '6'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
            cls.Ejecutar(sql)
            RegistrarLog(
                    $"Se elimino la radicación: No_radicacion={Me.hdfNumRadicado.Value}, NIT={ Me.hdfNitSesion.Value.Trim()}, cedula={Me.txtNumIdentificacion.Text}, FechaInicio={Me.txtFecInicia.Text}, FechaFin={ Me.txtFecFinal.Text},Estado =6, NUMRAD={Me.hdfNumRad.Value.Trim() }",
                    "INFO",
                    If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "FormularioWebHusi"),
                    "ELIMINAR REGISTRO",
                    Me.hdfNumRadicado.Value
                )
            mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
            ocultarProcesamientoOk()
            Me.imgErrorDos.Visible = False
            Me.lblErrorDos.Visible = False
            Me.imgAdvertenciaDos.Visible = False
            Me.lblAdvertenciaDos.Visible = False
            Me.imgExitoDos.Visible = False
            Me.lblExitoDos.Visible = False
            reportarExito("Se eliminó la incapacidad seleccionada.")
            Me.hdfNombreGestion.Value = "PasoEstadoASeis"
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnDescargarPDF_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Me.hdfNitSesion.Value
            Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
            Dim numRadicado As String = Me.hdfNumRadicado.Value & ".pdf"
            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"
            Dim shareClient As New ShareClient(connectionString, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
            If fileClient.Exists() Then
                btnSubirPDF.Visible = False
                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", "attachment; filename=" & numRadicado)

                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                Response.End()
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo PDF no se encontró en Azure Files. Puede subirlo manualmente.');", True)

            End If

        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Ocurrió un error al descargar el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Protected Sub btnSubirPDF_Click(sender As Object, e As EventArgs)
        divUploadControls.Visible = True
    End Sub
    Protected Sub btnConfirmarSubida_Click(sender As Object, e As EventArgs)
        Try
            If fuPDF.HasFile Then
                Dim extension As String = System.IO.Path.GetExtension(fuPDF.FileName).ToLower()

                If extension = ".pdf" Then
                    Dim nit As String = Me.hdfNitSesion.Value
                    Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
                    Dim numRadicado As String = Me.hdfNumRadicado.Value & ".pdf"
                    Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
                    Dim shareName As String = "soportes"
                    Dim shareClient As New ShareClient(connectionString, shareName)
                    Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
                    directoryClient.CreateIfNotExists()
                    Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
                    Dim totalBytes As Long = fuPDF.PostedFile.ContentLength
                    fileClient.Create(totalBytes)
                    Dim bufferSize As Integer = 4 * 1024 * 1024
                    Dim buffer(bufferSize - 1) As Byte
                    Dim bytesRead As Integer = 0
                    Dim position As Long = 0

                    Using inputStream As IO.Stream = fuPDF.PostedFile.InputStream
                        Do
                            bytesRead = inputStream.Read(buffer, 0, bufferSize)
                            If bytesRead > 0 Then
                                Using ms As New IO.MemoryStream(buffer, 0, bytesRead)
                                    fileClient.UploadRange(New HttpRange(position, bytesRead), ms)
                                End Using
                                position += bytesRead
                            End If
                        Loop While bytesRead > 0
                    End Using

                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo PDF se ha subido correctamente a Azure Files.');", True)
                    fuPDF.Visible = False
                    btnConfirmarSubida.Visible = False
                    btnSubirPDF.Visible = False
                Else
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Por favor seleccione un archivo PDF.');", True)
                End If
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Por favor seleccione un archivo para subir.');", True)
            End If
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Error al subir el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = Me.hdfNumRadicado.Value = "0"
            Dim nitEmpresa As String = Me.hdfNitSesion.Value
            Dim nombre As String
            Dim diasIncapacidad As String
            Dim diagnostico As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim prorroga As String
            Dim numDocumentos As Integer
            Dim estadoIncapacidad As String
            Dim fecRadEps As Date
            Dim numRadEps As String
            Dim documentos As String
            Dim finalDocumentos As New List(Of String)
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Dim fechaFinProrroga As DateTime
            Dim empConsul As Integer = 0
            Dim empNitConsul As Integer = 0
            Dim numRadicado As String = Session("numRadicado")
            Dim Nit As String = Session("nit")
            ocultarMensajes()
            If nuevoRegistro Then
                If Me.txtNumRadicado.Text = "" Or Me.ddlDiagnostico.SelectedValue = "" Or Me.txtNumIdentificacion.Text = "" Or Me.txtFecFF.Text = "" Or Me.ddlOriEnfermedad.SelectedValue = "" Or Me.txtFecRecEmp.Text = "" Or Me.ddlTipoContin.SelectedValue = "" Or Me.txtFecInicia.Text = "" Or Me.ddlTipoAte.SelectedValue = "" Or Me.txtFecFinal.Text = "" Or Me.ddlTramite.SelectedValue = "" Or Me.txtValIncap.Text = "" Or Me.ddlProrroga.SelectedValue = "" Or Me.txtFecCausacion.Text = "" Or Me.checkIncapacidad.Checked = "False" And Me.checkHisClinica.Checked = "False" And Me.checkFotocCedula.Checked = "False" And Me.checkCerRecNacido.Checked = "False" And Me.checkRegCivNacido.Checked = "False" And Me.checkOtros.Checked = "False" Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                Else
                    sql = " SELECT TOP 1 NUMRAD FROM " & database & "..RADICACIONES " &
                                " WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                    ds = cls.CrearDS(sql)
                    If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        reportarAdvertencia("La incapacidad con número de radicado: " & Me.txtNumRadicado.Text & ", ya existe.")
                    Else
                        Dim fecRecEmpValid As DateTime
                        Dim fecCausalValid As DateTime
                        Dim resFecCausalValid As String = ""
                        If DateTime.TryParse(Me.txtFecRecEmp.Text, fecRecEmpValid) Then
                            If DateTime.TryParse(Me.txtFecCausacion.Text, fecCausalValid) Then
                                If fecRecEmpValid <= fecCausalValid Then
                                    resFecCausalValid = "Ok"
                                Else
                                    reportarAdvertencia("Error, la fecha de empresa debe ser menor o igual a la fecha de causación.")
                                End If
                            Else
                                reportarAdvertencia("No se logro convertir la fecha de causación.")
                            End If
                        Else
                            reportarAdvertencia("No se logro convertir la fecha de recepción empresa.")
                        End If
                        If resFecCausalValid <> "Ok" Then
                        ElseIf resFecCausalValid = "Ok" Then
                            sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                                " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
                            ds = cls.CrearDS(sql)
                            empConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                            sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                                " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " NIT_EMPRESA = '" & Me.txtNit.Text & "'"
                            dsDos = cls.CrearDS(sql)
                            empNitConsul = Integer.Parse(dsDos.Tables(0).Rows(0)("CANTIDAD").ToString())
                            If empConsul <= 0 Then
                                reportarAdvertencia("Empleado no existe.")
                            ElseIf empConsul > 0 And empNitConsul <= 0 Then
                                reportarAdvertencia("Empleado existe pero esta con otro nit.")
                            ElseIf empConsul > 0 And empNitConsul > 0 Then
                                If Me.checkIncapacidad.Checked Then
                                    finalDocumentos.Add("1")
                                    numDocumentos = numDocumentos + 1
                                End If
                                If Me.checkHisClinica.Checked Then
                                    finalDocumentos.Add("2")
                                    numDocumentos = numDocumentos + 1
                                End If
                                If Me.checkFotocCedula.Checked Then
                                    finalDocumentos.Add("3")
                                    numDocumentos = numDocumentos + 1
                                End If
                                If Me.checkCerRecNacido.Checked Then
                                    finalDocumentos.Add("4")
                                    numDocumentos = numDocumentos + 1
                                End If
                                If Me.checkRegCivNacido.Checked Then
                                    finalDocumentos.Add("5")
                                    numDocumentos = numDocumentos + 1
                                End If
                                If Me.checkOtros.Checked Then
                                    finalDocumentos.Add("7")
                                    numDocumentos = numDocumentos + 1
                                End If
                                documentos = String.Join(",", finalDocumentos)
                                sql = "SELECT ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                                    " WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Me.ddlOriEnfermedad.SelectedValue & "'"
                                ds = cls.CrearDS(sql)
                                origenEnfermedad = ds.Tables(0).Rows(0)("ORIGEN_ENFERMEDAD").ToString()
                                sql = "SELECT TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                                    " WHERE DESCRIPCION_TIPO_CONTINGENCIA = '" & Me.ddlTipoContin.SelectedValue & "'"
                                ds = cls.CrearDS(sql)
                                tipoContingencia = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString()
                                sql = "SELECT TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                                    " WHERE DESCRIPCION_TIPO_ATENCION = '" & Me.ddlTipoAte.SelectedValue & "'"
                                ds = cls.CrearDS(sql)
                                tipoAtencion = ds.Tables(0).Rows(0)("TIPO_ATENCION").ToString()
                                sql = "SELECT TRAMITE FROM " & database & "..TRAMITES" &
                                    " WHERE DESCRIPCION_TRAMITE = '" & Me.ddlTramite.SelectedValue & "'"
                                ds = cls.CrearDS(sql)
                                tramite = ds.Tables(0).Rows(0)("TRAMITE").ToString()
                                Dim tipoTramite As String = ""
                                If origenEnfermedad = "1" Then
                                    If tipoContingencia = "1" Then
                                        If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                            If tramite = "1" Then
                                                tipoTramite = "ok"
                                            Else
                                                tipoTramite = "tramiteIncon"
                                            End If
                                        Else
                                            tipoTramite = "atencionIncon"
                                        End If
                                    ElseIf tipoContingencia = "4" Then
                                        If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                            If tramite = "1" Then
                                                tipoTramite = "ok"
                                            Else
                                                tipoTramite = "tramiteIncon"
                                            End If
                                        Else
                                            tipoTramite = "atencionIncon"
                                        End If
                                    ElseIf tipoContingencia = "5" Then
                                        If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                            If tramite = "2" Then
                                                tipoTramite = "ok"
                                            Else
                                                tipoTramite = "tramiteIncon"
                                            End If
                                        Else
                                            tipoTramite = "atencionIncon"
                                        End If
                                    ElseIf tipoContingencia = "6" Then
                                        If tipoAtencion = "1" Then
                                            If tramite = "3" Then
                                                tipoTramite = "ok"
                                            Else
                                                tipoTramite = "tramiteIncon"
                                            End If
                                        Else
                                            tipoTramite = "atencionIncon"
                                        End If
                                    Else
                                        tipoTramite = "contingenciaIncon"
                                    End If
                                ElseIf origenEnfermedad = "2" Then
                                    If tipoContingencia = "3" Then
                                        If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                            If tramite = "1" Then
                                                tipoTramite = "ok"
                                            Else
                                                tipoTramite = "tramiteIncon"
                                            End If
                                        Else
                                            tipoTramite = "atencionIncon"
                                        End If
                                    ElseIf tipoContingencia = "2" Then
                                        If tipoAtencion = "1" Or tipoAtencion = "2" Then
                                            If tramite = "1" Then
                                                tipoTramite = "ok"
                                            Else
                                                tipoTramite = "tramiteIncon"
                                            End If
                                        Else
                                            tipoTramite = "atencionIncon"
                                        End If
                                    Else
                                        tipoTramite = "contingenciaIncon"
                                    End If
                                Else
                                    tipoTramite = "origenIncon"
                                End If
                                If tipoTramite = "origenIncon" Or tipoTramite = "contingenciaIncon" Or tipoTramite = "atencionIncon" Or tipoTramite = "tramiteIncon" Then
                                    If tipoTramite = "origenIncon" Then
                                        reportarAdvertencia("El origen de enfermedad no es coherente con los otros tipos.")
                                    ElseIf tipoTramite = "contingenciaIncon" Then
                                        reportarAdvertencia("El tipo de contingencia no es coherente con los otros tipos.")
                                    ElseIf tipoTramite = "atencionIncon" Then
                                        reportarAdvertencia("El tipo de atención no es coherente con los otros tipos.")
                                    ElseIf tipoTramite = "tramiteIncon" Then
                                        reportarAdvertencia("El trámite no es coherente con los otros tipos.")
                                    End If
                                ElseIf tipoTramite = "ok" Then
                                    sql = "SELECT DIAGNOSTICO FROM " & database & "..DIAGNOSTICOS" &
                                    " WHERE DIADES = '" & Me.ddlDiagnostico.SelectedValue & "'"
                                    ds = cls.CrearDS(sql)
                                    diagnostico = ds.Tables(0).Rows(0)("DIAGNOSTICO").ToString()
                                    Dim diferenciaDias As Integer = 0
                                    sql = " SELECT TOP 1 FECHA_FIN_INCAPACIDAD FROM " & database & "..RADICACIONES " &
                                        " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text.ToString().Trim() & "' AND " &
                                        " NIT = '" & nitEmpresa & "' AND " &
                                        " DIAGNOSTICO = '" & diagnostico &
                                        "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                                    dsDos = cls.CrearDS(sql)
                                    If dsDos.Tables(0).Rows.Count > 0 Then
                                        If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) Then
                                        Else
                                            reportarError("No se logro convertir la fecha inicio: " & Me.txtFecInicia.Text)
                                        End If
                                        If DateTime.TryParse(dsDos.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"), fechaFinProrroga) Then
                                        Else
                                            reportarError("No se logro convertir la fecha final de la prorroga: " & dsDos.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
                                        End If
                                        If fechaInicio >= fechaFinProrroga Then
                                            diferenciaDias = (fechaInicio - fechaFinProrroga).Days
                                            If diferenciaDias >= 0 And (diferenciaDias + 1) <= 31 Then
                                                prorroga = "S"
                                            Else
                                                prorroga = "N"
                                            End If
                                        Else
                                            prorroga = "N"
                                        End If
                                    Else
                                        prorroga = "N"
                                    End If
                                    ' Inserta en RADICACIONES
                                    sql = "INSERT INTO " & database & "..RADICACIONES (" &
                                          "NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECRECEMP, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, FECCAU, " &
                                          "DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, TIPO_ATENCION, TRAMITE, PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, " &
                                          "TXTNUMINCEPS, TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, VALINC, TIPLOT, CAUDEV, FLGREL) VALUES (" &
                                          $"'{Me.txtNumRadicado.Text}', '{nitEmpresa}', '{Me.txtNumIdentificacion.Text}', '{Me.txtFecFF.Text}', '{Me.txtFecRecEmp.Text}', " &
                                          $"'{Me.txtFecInicia.Text}', '{Me.txtFecFinal.Text}', '{Me.txtDiasInc.Text}', '{Me.txtFecCausacion.Text}', '{diagnostico}', " &
                                          $"'{origenEnfermedad}', '{tipoContingencia}', '{tipoAtencion}', '{tramite}', '{prorroga}', '{Me.txtObservacion.Text.ToUpper}', " &
                                          $"'{Me.txtNumIdenMedico.Text}', '{Me.txtNomMedico.Text.ToUpper}', '{Me.txtRMMedico.Text}', '{Me.txtNumTelMedico.Text}', '', " &
                                          $"'{numDocumentos}', '1', '{Me.txtValIncap.Text}', '0', '0', 'S')"
                                    cls.Ejecutar(sql)

                                    ' Log inserción
                                    Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                          "('Se creó una nueva incapacidad con número de radicación: " & Me.txtNumRadicado.Text &
                                          ", empresa NIT: " & nitEmpresa &
                                          ", identificación: " & Me.txtNumIdentificacion.Text &
                                          ", recepción: " & Me.txtFecFF.Text &
                                          ", inicio: " & Me.txtFecInicia.Text &
                                          ", fin: " & Me.txtFecFinal.Text &
                                          ", días: " & Me.txtDiasInc.Text &
                                          ", diagnóstico: " & diagnostico &
                                          ", origen enfermedad: " & origenEnfermedad &
                                          "', SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time', 'INFO', '" & Session("usuario") & "', 'InsertarRadicacion', '" & Me.txtNumRadicado.Text & "')"
                                    cls.Ejecutar(logSql)

                                    sql = " SELECT TOP 1 NUMRAD FROM " & database & "..RADICACIONES " &
                                        " WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                                        " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                        " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                        " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                                    ds = cls.CrearDS(sql)
                                    Me.hdfNumRad.Value = ds.Tables(0).Rows(0)("NUMRAD").ToString()
                                    sql = "INSERT INTO " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION,DOCUMENTO_ANEXO) " &
                                    " VALUES " &
                                    " ('" & Me.hdfNumRad.Value & "', '" & documentos & "')"
                                    cls.Ejecutar(sql)
                                    Dim logSqlInsert As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                    "('Se insertó un documento anexo para el numero de radicacion: " & Me.hdfNumRad.Value &
                                    ", DOCUMENTO_ANEXO: " & documentos &
                                    "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                                    "', 'InsertarDocumentoAnexo', '" & Me.hdfNumRad.Value & "')"
                                    cls.Ejecutar(logSqlInsert)
                                    sql = "INSERT INTO " & database & "..RTAEPS (NUMLOTE,NUMRAD,NUMDIAREC,ULTNUMDIAREC,FECCOB,FECPAG) " &
                                        " VALUES " &
                                        " ('" & Me.hdfNumRad.Value & "', '" & Me.hdfNumRad.Value & "', '0', '0', NULL, NULL)"
                                    cls.Ejecutar(sql)
                                    Dim logSqlInsertR As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                    "('Se insertó un nuevo registro en RTAEPS - NUMLOTE: " & Me.hdfNumRad.Value &
                                    ", NUMRAD: " & Me.hdfNumRad.Value &
                                    ", NUMDIAREC: 0, ULTNUMDIAREC: 0, FECCOB: NULL, FECPAG: NULL" &
                                    "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                                    "', 'InsertarRTAEPS', '" & Me.hdfNumRad.Value & "')"
                                    cls.Ejecutar(logSqlInsertR)
                                    ocultarProcesamientoOk()
                                    reportarExito("Se registró correctamente")



                                    sql = $"SELECT TOP 1 * FROM {database}..RECURSOS_HUMANOS WHERE " &
                                      $"NIT = '{nitEmpresa}' AND NUMERO_IDENTIFICACION = '{Me.txtNumIdentificacion.Text}' AND (" &
                                      $"FECHA_INICIO = '{Me.txtFecInicia.Text}' OR " &
                                      $"DATEADD(DAY, 1, FECHA_INICIO) = '{Me.txtFecInicia.Text}' OR " &
                                      $"DATEADD(DAY, -1, FECHA_INICIO) = '{Me.txtFecInicia.Text}' OR " &
                                      $"DATEADD(DAY, NUMERO_DIAS, FECHA_INICIO) = '{Me.txtFecInicia.Text}' OR " &
                                      $"FECHA_FIN = '{Me.txtFecFinal.Text}' OR " &
                                      $"DATEADD(DAY, 1, FECHA_FIN) = '{Me.txtFecFinal.Text}' OR " &
                                      $"DATEADD(DAY, -1, FECHA_FIN) = '{Me.txtFecFinal.Text}') " &
                                      "ORDER BY CASE " &
                                      $"WHEN FECHA_INICIO = '{Me.txtFecInicia.Text}' THEN 0 " &
                                      $"WHEN DATEADD(DAY, NUMERO_DIAS, FECHA_INICIO) = '{Me.txtFecInicia.Text}' THEN 1 ELSE 2 END"
                                    Dim dsRH = cls.CrearDS(sql)

                                    If dsRH.Tables(0).Rows.Count > 0 Then
                                        Dim rowRH As DataRow = dsRH.Tables(0).Rows(0)
                                        Dim noRad As String = Me.txtNumRadicado.Text
                                        Dim numRadicacion As String = rowRH("SECUENCIAL_INCAPACIDAD").ToString()
                                        Dim cedula As String = rowRH("NUMERO_IDENTIFICACION").ToString()
                                        Dim valorDouble As Double = Convert.ToDouble(rowRH("VALOR_INCAP"))
                                        Dim nombres As String = rowRH("APELLIDOS_NOMBRES").ToString()
                                        Dim entidad As String = rowRH("NOMBRE_ENTIDAD").ToString()
                                        Dim observaciones As String = rowRH("OBSERVACIONES").ToString()
                                        Dim numIncap As String = rowRH("NUMERO_INCAPACIDAD").ToString()
                                        Dim nombreConcepto As String = rowRH("NOMBRE_CONCEPTO").ToString()
                                        Dim rango As String = rowRH("RANGO").ToString()

                                        ' Año de la fecha inicio
                                        Dim ano As String = ""
                                        If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) Then
                                            ano = fechaInicio.Year.ToString()
                                        Else
                                            reportarError("Fecha de inicio inválida: " & Me.txtFecInicia.Text)
                                            Exit Sub
                                        End If

                                        ' Descripción de la contingencia
                                        Dim descripcionContingencia As String = ""
                                        If tipoContingencia <> "" Then
                                            Dim dsCont = cls.CrearDS($"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '{tipoContingencia}'")
                                            If dsCont.Tables(0).Rows.Count > 0 Then
                                                descripcionContingencia = dsCont.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
                                            End If
                                        End If


                                        sql = $"INSERT INTO {database}..HISTORIAL_HUSI (" &
                                              "NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, APELLIDOS_NOMBRES, " &
                                              "FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, OBSERVACIONES, ANO_RECEPCION, " &
                                              "NO_INCAPACIDAD, TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL, PERIODO_PLANTILLA, ESTADO_FINAL_PROCESO) VALUES (" &
                                              $"'{noRad}', '{numRadicacion}', '{nitEmpresa}', '{entidad}', '{valorDouble}', '{cedula}', '{nombres}', " &
                                              $"'{Me.txtFecInicia.Text}', '{Me.txtFecFinal.Text}', '{Me.txtDiasInc.Text}', '{observaciones}', '{ano}', " &
                                              $"'{numIncap}', '{nombreConcepto}', '{descripcionContingencia}', 'CXC', '{rango}', 'CXC')"
                                        cls.Ejecutar(sql)

                                        cls.Ejecutar($"DELETE FROM {database}..Recursos_Humanos WHERE SECUENCIAL_INCAPACIDAD = '{numRadicacion}'")
                                        Dim sqlBuscaHistorial As String = $"SELECT VALOR_APROBADO FROM {database}..HISTORIAL_HUSI WHERE SECUENCIAL_KACTUS = '{numRadicacion}' AND NO_IDENTIFICACION = '{cedula}'"
                                        ds = cls.CrearDS(sqlBuscaHistorial)
                                        If ds.Tables(0).Rows.Count > 0 Then

                                            Dim valorAprobado As Decimal

                                            Decimal.TryParse(ds.Tables(0).Rows(0)("VALOR_APROBADO").ToString().Replace(",", "."), Globalization.NumberStyles.Any, CultureInfo.InvariantCulture, valorAprobado)
                                            Dim valordi As Decimal
                                            Dim sqlValor As String = $"SELECT SUM(VALOR) AS TOTAL_VALOR FROM {database}..CONTABILIDAD WHERE SECUENCIAL_INCAPACIDAD = '{numRadicacion}' AND NUMERO_IDENTIFICACION = '{cedula}'"
                                            Dim dsValor As DataSet = cls.CrearDS(sqlValor)
                                            Dim totalValor As Decimal = 0
                                            If dsValor IsNot Nothing AndAlso dsValor.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(dsValor.Tables(0).Rows(0)("TOTAL_VALOR")) Then
                                                totalValor = Convert.ToDecimal(dsValor.Tables(0).Rows(0)("TOTAL_VALOR"))
                                                valordi = valorAprobado - totalValor
                                            End If
                                            Dim diferencia As Decimal = valorAprobado - totalValor
                                            Dim sqlActualiza As String = $"UPDATE {database}..HISTORIAL_HUSI 
                                SET VALOR_DIFERENCIA_EPS_CONTABILIDAD = {diferencia.ToString().Replace(",", ".")}, 
                                    VALOR_CONTABILIDAD = {totalValor},
                                    DIF_VALOR_EPS_HUSI ={valordi}
                                WHERE SECUENCIAL_KACTUS = '{numRadicacion}' 
                                  AND NO_IDENTIFICACION = '{cedula}'"
                                            cls.Ejecutar(sqlActualiza)
                                        End If

                                    End If


                                    Me.btnRegisNuevo.Visible = True
                                End If
                            End If
                        End If
                    End If
                End If
            ElseIf Request.QueryString.Item("tramite") = "listadoRepetidas" Then
                RegistrarRadicacion()
            ElseIf Request.QueryString.Item("tramite") = "listadoIncapTotales" Then
                If Me.hdfNitSesion.Value.Trim() = "" Or Me.hdfNumRadicado.Value = "" Then
                    reportarAdvertencia("La petición debe tener nit y número de radicado.")
                Else
                    registrarLisTotal()
                End If
            Else
                If Request.QueryString.Item("tramite") = "devuelta" Then
                    If ValidarCampos() Then
                        Dim causalDevolucion As String = ObtenerCausalDevolucion()
                        ActualizarRtaeps(causalDevolucion)
                        RegistrarLogRtaeps(causalDevolucion)
                        ActualizarRadicaciones()
                        RegistrarLogRadicaciones()
                        ActualizarFechaRtaeps()
                        Me.hdfNombreGestion.Value = "PasoEstadoDosATres"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Request.QueryString.Item("tramite") = "tramite" Then
                    ActualizarRadicacion()
                ElseIf Request.QueryString.Item("tramite") = "rechazada" Then
                    If Me.ddlCausalRechazo.SelectedValue = "" Or Me.txtOservacionesDos.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        Dim rechazo As String
                        sql = "SELECT CODREC FROM " & database & "..TIPOSREC" &
                                " WHERE DESREC = '" & Me.ddlCausalRechazo.SelectedValue.Trim() & "'"
                        ds = cls.CrearDS(sql)
                        rechazo = ds.Tables(0).Rows(0)("CODREC").ToString()

                        sql = " UPDATE " & database & "..RTAEPS SET " &
                                " CAUDEV = '" & rechazo & "', " &
                                " OBSERV = '" & Me.txtOservacionesDos.Text.Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim logSqlUpdateRTAEPS As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                            "('Se actualizó pago de la incapacidad con numero de radicacion web : " & Me.hdfNumRad.Value.Trim() &
                            ", por la causal de rechazo: " & rechazo &
                            ", con las observaciones: " & Me.txtOservacionesDos.Text.Trim() &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                            "', 'ActualizarRTAEPS', '" & Me.hdfNumRadicado.Value & "')"
                        cls.Ejecutar(logSqlUpdateRTAEPS)
                        sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '4'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                        cls.Ejecutar(sql)
                        Dim logSqlUpdateRADICACIONES As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                            "('Se actualizó la incapacidad con numero de radicacion: " & Me.hdfNumRadicado.Value &
                            ", y numero de radicacion web: " & Me.hdfNumRad.Value.Trim() &
                            ",el nuevo estado es : 4" &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                            "', 'ActualizarRadicaciones', '" & Me.hdfNumRadicado.Value & "')"
                        cls.Ejecutar(logSqlUpdateRADICACIONES)
                        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                        Me.hdfNombreGestion.Value = "PasoEstadoDosACuatro"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Request.QueryString.Item("tramite") = "autorizaPago" Then
                    If Me.txtNumDiasRec.Text.Trim() = "" Or Me.txtValorAprobado.Text.Trim() = "" Or Me.txtNumAutPago.Text.Trim() = "" Or Me.txtFechaCobro.Text.Trim() = "" Or Me.txtObservacionesTres.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        Dim diasInc As Integer = 0
                        Dim numDiasRec As Integer = 0
                        Dim resulValidDiasRec As String = ""
                        Dim Radicado As String = Session("numRadicado")
                        If Me.txtDiasInc.Text = "" Or Me.txtNumDiasRec.Text = "" Then
                        Else
                            If Integer.TryParse(Me.txtDiasInc.Text, diasInc) AndAlso Integer.TryParse(Me.txtNumDiasRec.Text, numDiasRec) Then
                                If numDiasRec <= diasInc Then
                                    Me.lblAdvertencia.Text = ""
                                    Me.lblAdvertencia.Visible = False
                                    Me.imgAdvertencia.Visible = False

                                    resulValidDiasRec = "Ok"
                                Else
                                    reportarAdvertencia("El número de días reconocidos debe ser igual o menor a los días de la incapacidad.")
                                End If
                            Else
                                reportarError("No se logro convertir el número de días y número de días reconocidos.")
                            End If
                        End If
                        If resulValidDiasRec = "Ok" Then
                            sql = " UPDATE " & database & "..RTAEPS SET " &
                                " NUMDIAREC = '" & Me.txtNumDiasRec.Text & "', " &
                                " ULTNUMDIAREC = '" & Me.txtNumDiasRec.Text & "', " &
                                " VALAPR = '" & Me.txtValorAprobado.Text & "', " &
                                " ULTVALAPR = '" & Me.txtValorAprobado.Text & "', " &
                                " NUMAUTPAG = '" & Me.txtNumAutPago.Text.ToUpper() & "', " &
                                " FECCOB = '" & Me.txtFechaCobro.Text & "', " &
                                " OBSERV = '" & Me.txtObservacionesTres.Text.Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                            cls.Ejecutar(sql)
                            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                           "('Se autorizo para pago para el numero de radicado: " & Me.hdfNumRad.Value.Trim() &
                           ", para los dias : " & Me.txtNumDiasRec.Text.Trim() &
                           ", con un valor: " & Me.txtValorAprobado.Text.Trim() &
                           "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                           "', 'ActualizarRTAEPS', '" & Me.hdfNumRadicado.Value & "')"
                            cls.Ejecutar(logSql)
                            sql = "SELECT VALINC FROM " & database & "..RADICACIONES " &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                            ds = cls.CrearDS(sql)
                            Dim valorEsperado As Integer = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim())
                            Dim valorReconocidoEps As Integer = Integer.Parse(Me.txtValorAprobado.Text.Trim())
                            Dim variacionCincoPorc As Integer = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim()) * 0.05
                            If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                                'Estado 5
                                sql = " UPDATE " & database & "..RADICACIONES SET " &
                                    " ESTADO_INCAPACIDAD = '5'" &
                                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                    " NO_RADICACION = '" & Me.txtNumRadicado.Text & "' AND " &
                                    " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                                cls.Ejecutar(sql)
                                Dim logSqlUpdate As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                    "('Se actualizó el estado de incapacidad  a 5 en del numero de radicacion: " & Me.txtNumRadicado.Text.Trim() &
                                    ", de la empresa con Nit: " & Me.hdfNitSesion.Value.Trim() &
                                    ", para el empleado con numero de identificacion: " & Me.txtNumIdentificacion.Text &
                                    ", en donde su incapacidad tiene fecha de inicio: " & Me.txtFecInicia.Text &
                                    ", y fecha final: " & Me.txtFecFinal.Text &
                                    "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                                    "', 'ActualizarEstadoIncapacidad', '" & Me.txtNumRadicado.Text.Trim() & "')"
                                cls.Ejecutar(logSqlUpdate)
                                mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                                Me.hdfNombreGestion.Value = "PasoEstadoDosACinco"
                                ocultarProcesamientoOk()
                                reportarExito("Se actualizó correctamente")
                                Me.btnRegresar.Visible = True
                            ElseIf valorReconocidoEps < (valorEsperado - variacionCincoPorc) Then
                                'Estado 10 
                                sql = " UPDATE " & database & "..RADICACIONES SET " &
                                    " ESTADO_INCAPACIDAD = '10'" &
                                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                    " NO_RADICACION = '" & Me.txtNumRadicado.Text & "' AND " &
                                    " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                                cls.Ejecutar(sql)
                                Dim logSqlUpdates As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                    "('Se actualizo el estado a 10 de la incapacidad con numero de radicado: " & Me.txtNumRadicado.Text &
                                    ", para la empresa con numero Nit: " & Me.hdfNitSesion.Value.Trim() &
                                    ", y el empleado con numero de identificacion: " & Me.txtNumIdentificacion.Text &
                                    ", con una incapacidad que inicia el dia: " & Me.txtFecInicia.Text &
                                    ", y termina: " & Me.txtFecFinal.Text &
                                    "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                                    "', 'ActualizarEstadoIncapacidad', '" & Me.txtNumRadicado.Text & "')"
                                cls.Ejecutar(logSqlUpdates)
                                mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                                Me.hdfNombreGestion.Value = "PasoEstadoDosADiez"
                                ocultarProcesamientoOk()
                                reportarExito("Se actualizó correctamente")
                                Me.btnRegresar.Visible = True
                            End If
                        Else
                        End If
                    End If
                ElseIf Request.QueryString.Item("tramite") = "autorizaSinPago" Then
                    If Me.txtObservacionesTres.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        sql = " UPDATE " & database & "..RTAEPS SET " &
                                " NUMDIAREC = '0', " &
                                " ULTNUMDIAREC = '0', " &
                                " VALAPR = '0', " &
                                " ULTVALAPR = '0', " &
                                " NUMAUTPAG = '0', " &
                                " FECCOB = '" & Date.Now.ToString("yyyy-MM-dd") & "', " &
                                " OBSERV = '" & Me.txtObservacionesTres.Text.Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value & "'"
                        cls.Ejecutar(sql)
                        Dim logSqlRtaeps As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                            "('Se actualizó la incapacidad  para el numero de radicacion: " & Me.hdfNumRadicado.Value() &
                            ", con fecha de cobro: " & Date.Now.ToString("yyyy-MM-dd") &
                            ", y observaciones: " & Replace(Me.txtObservacionesTres.Text.Trim(), "'", "''") &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                            "', 'ActualizarRTAEPS', '" & Me.hdfNumRadicado.Value.Trim() & "')"
                        cls.Ejecutar(logSqlRtaeps)
                        sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '9'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                        cls.Ejecutar(sql)
                        Dim logSqlRadicaciones As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                              "('Se actualizó el estado de la incapacidad a 9 para el número de radicación: " & Me.hdfNumRad.Value.Trim() &
                              ", para la empresa con NIT: " & Me.hdfNitSesion.Value.Trim() &
                              ", para el empleado con número de identificación: " & Me.txtNumIdentificacion.Text &
                              ", para la fecha de inicio de incapacidad: " & Convert.ToDateTime(Me.txtFecInicia.Text).ToString("yyyy-MM-dd") &
                              ", y fecha fin: " & Convert.ToDateTime(Me.txtFecFinal.Text).ToString("yyyy-MM-dd") &
                              "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                              "', 'ActualizarEstadoIncapacidad', '" & Me.hdfNumRadicado.Value.Trim() & "')"
                        cls.Ejecutar(logSqlRadicaciones)
                        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                        Me.hdfNombreGestion.Value = "PasoEstadoDosANueve"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Request.QueryString.Item("tramite") = "listadoPagos" Then
                    If Me.txtNumComproPago.Text.Trim() = "" Or Me.txtFechaPagoLis.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        ' === Conversión segura de fechas ===
                        Dim fechaCobro As DateTime
                        Dim fechaPago As DateTime

                        If Not DateTime.TryParseExact(Me.txtFechaCobro.Text.Trim(),
                                                      "dd/MM/yyyy",
                                                      Globalization.CultureInfo.InvariantCulture,
                                                      Globalization.DateTimeStyles.None,
                                                      fechaCobro) Then
                            reportarError("Formato inválido en Fecha Cobro: " & Me.txtFechaCobro.Text)
                            Exit Sub
                        End If

                        If Not DateTime.TryParseExact(Me.txtFechaPagoLis.Text.Trim(),
                                                      "dd/MM/yyyy",
                                                      Globalization.CultureInfo.InvariantCulture,
                                                      Globalization.DateTimeStyles.None,
                                                      fechaPago) Then
                            reportarError("Formato inválido en Fecha Pago: " & Me.txtFechaPagoLis.Text)
                            Exit Sub
                        End If

                        Dim estadoIncapAct As String
                        Dim valorEsperado As Integer
                        sql = " SELECT ESTADO_INCAPACIDAD, VALINC FROM " & database & "..RADICACIONES " &
                              " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        ds = cls.CrearDS(sql)
                        estadoIncapAct = ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString()
                        valorEsperado = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString())

                        sql = "INSERT INTO " & database & "..HISPAGOS " &
                              "(NUMLOTE,NUMRAD,NUMDIAREC,VALAPR,NUMAUTPAG,FECCOB,OBSERV,NUMCOMPAG,FECPAG) VALUES (" &
                              "'" & Me.hdfNumRad.Value.Trim() & "', " &
                              "'" & Me.hdfNumRad.Value.Trim() & "', " &
                              "'" & Me.txtNumDiasRec.Text & "', " &
                              "'" & Me.txtValorAprobado.Text.Replace(",", ".") & "', " &
                              "'" & Me.txtNumAutPago.Text & "', " &
                              "'" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                              "'" & Me.txtObservacionesTres.Text & "', " &
                              "'" & Me.txtNumComproPago.Text & "', " &
                              "'" & fechaPago.ToString("yyyy-MM-dd") & "')"
                        cls.Ejecutar(sql)
                        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                          "VALUES ('Se insertó un nuevo registro un nuevo pago para el numero de radicacion: " & Me.hdfNumRad.Value.Trim() &
                          ", para la cantidad de dias: " & Me.txtNumDiasRec.Text &
                          ", con un valor de: " & Me.txtValorAprobado.Text &
                          ", con el numero de autorizacion pago: " & Me.txtNumAutPago.Text &
                          ", su fecha de cobro: " & Me.txtFechaCobro.Text &
                          ", con numero de comprobante: " & Me.txtNumComproPago.Text &
                          ", y fecha de pago: " & Me.txtFechaPagoLis.Text &
                          "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'listadoPagos', '" & Me.hdfNumRadicado.Value & "')"
                        cls.Ejecutar(logSql)
                        Dim sqlValinc As String = "SELECT VALINC FROM " & database & "..RADICACIONES WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim valinc As Double = Convert.ToDouble(cls.EjecutarScalar(sqlValinc))
                        Dim sqlPagos As String = "SELECT COALESCE(SUM(VALAPR), 0) FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim valapr As Double = Convert.ToDouble(cls.EjecutarScalar(sqlPagos))
                        Dim sqldIAS As String = "SELECT COALESCE(SUM(NUMDIAREC), 0) FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim numdiarec As Double = Convert.ToDouble(cls.EjecutarScalar(sqldIAS))
                        Dim variacionCincoPorcT As Double = valinc * 0.05
                        Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorcT), "7", "11")
                        Dim descripcionEstado As String = If(nuevoEstado = "7", "PAGADA", "CXC PAGO PARCIAL")


                        sql = "UPDATE " & database & "..RADICACIONES SET ESTADO_INCAPACIDAD = '" & nuevoEstado & "' WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)

                        sql = "UPDATE " & database & "..HISTORIAL_HUSI SET ESTADO_CARGUE_INICIAL = '" & descripcionEstado & "' WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "'"
                        cls.Ejecutar(sql)

                        Dim logMessagess As String = "El nuevo estado es : " & nuevoEstado & " para la incapacidad con numero de radicacion " & Me.hdfNumRadicado.Value
                        Dim logSqlss As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                          "VALUES ('" & logMessagess.Replace("'", "''") & "',(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'listadoPagos', " & Me.hdfNumRadicado.Value & ")"
                        cls.Ejecutar(logSqlss)

                        sql = "UPDATE " & database & "..RTAEPS SET " &
                              "VALAPR = '" & valapr.ToString().Replace(",", ".") & "', " &
                              "NUMDIAREC = '" & numdiarec & "', " &
                              "NUMCOMPAG = '" & Me.txtNumComproPago.Text.Trim() & "', " &
                              "FECPAG = '" & fechaPago.ToString("yyyy-MM-dd") & "' " &
                              "WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)

                        sql = "UPDATE " & database & "..HISTORIAL_HUSI SET ESTADO_CARGUE_INICIAL = '" & descripcionEstado & "'  WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "'"
                        cls.Ejecutar(sql)

                        Dim logSqls As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                          "VALUES ('Se actualizó pago para la incapacidad con numero de radicacion : " & Me.hdfNumRadicado.Value &
                          ", NUMCOMPAG: " & Me.txtNumComproPago.Text.Trim() &
                          ", FECPAG: " & Me.txtFechaPagoLis.Text &
                          "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarRTAEPS', '" & Me.hdfNumRadicado.Value & "')"
                        cls.Ejecutar(logSqls)

                        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                        Dim sqlRtaeps As String = "SELECT NUMDIAREC, VALAPR, NUMCOMPAG, FECPAG " &
                          "FROM " & database & "..RTAEPS " &
                          "WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        Dim dsRtaeps As DataSet = cls.CrearDS(sqlRtaeps)
                        If dsRtaeps.Tables(0).Rows.Count > 0 Then
                            Dim diasReconocidos As String = dsRtaeps.Tables(0).Rows(0)("NUMDIAREC").ToString()
                            Dim valorAprobado As Double = Convert.ToDouble(dsRtaeps.Tables(0).Rows(0)("VALAPR"))
                            Dim rcHusi As String = dsRtaeps.Tables(0).Rows(0)("NUMCOMPAG").ToString()
                            Dim fecPagContab As String = dsRtaeps.Tables(0).Rows(0)("FECPAG").ToString()

                            Dim sqlValorHusi As String = "SELECT TOP 1 VALOR_HUSI FROM " & database & "..HISTORIAL_HUSI " &
                                                         "WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' " &
                                                         "AND ISNULL(RC_HUSI, '') <> ''"
                            Dim valorHusi As Double = Convert.ToDouble(cls.EjecutarScalar(sqlValorHusi))
                            Dim diferencia As Double = valorHusi - valorAprobado

                            sql = "UPDATE " & database & "..HISTORIAL_HUSI SET " &
                                  "DIAS_RECONOCIDOS = '" & diasReconocidos & "', " &
                                  "VALOR_APROBADO = '" & valorAprobado.ToString().Replace(",", ".") & "', " &
                                  "RC_HUSI = '" & rcHusi & "', " &
                                  "FECHA_PAGO_CONTABILIZACIÓN = '" & fecPagContab & "', " &
                                  "DIF_VALOR_EPS_HUSI = '" & diferencia.ToString().Replace(",", ".") & "' " &
                                  "WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' " &
                                  "AND ISNULL(FECHA_PAGO_CONTABILIZACIÓN, '') = ''"
                            cls.Ejecutar(sql)
                        End If


                        sql = "SELECT * FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        ds = cls.CrearDS(sql)
                        If ds.Tables(0).Rows.Count = 0 Then
                            reportarAdvertenciaDos("No existe ningún pago en la incapacidad: " & Me.hdfNumRadicado.Value)
                        End If
                        grdConfi.DataSource = ds
                        grdConfi.DataBind()
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If

                ElseIf Request.QueryString.Item("tramite") = "listadoReenviadas" Then
                    If Me.ddlCausalDevol.SelectedValue = "" Or Me.txtObservacionesUno.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        Dim causalDevolucíon As String
                        sql = "SELECT CODDEV FROM " & database & "..TIPOSDEV" &
                                " WHERE DESDEV = '" & Me.ddlCausalDevol.SelectedValue.Trim() & "'"
                        ds = cls.CrearDS(sql)
                        causalDevolucíon = ds.Tables(0).Rows(0)("CODDEV").ToString()

                        sql = " UPDATE " & database & "..RTAEPS SET " &
                                " CAUDEV = '" & causalDevolucíon & "', " &
                                " OBSERV = '" & Me.txtObservacionesUno.Text.Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim logSql1 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                            "VALUES ('Se actualizó CAUDEV en RTAEPS - NUMRAD: " & Me.hdfNumRad.Value.Trim() &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarCausalDevolucion', '" & Me.hdfNumRad.Value.Trim() & "')"
                        cls.Ejecutar(logSql1)
                        sql = " UPDATE " & database & "..RADICACIONES SET " &
                                " ESTADO_INCAPACIDAD = '3'" &
                                " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                                " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                                " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
                        cls.Ejecutar(sql)
                        Dim logSql2 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                            "VALUES ('Estado de incapacidad actualizado a 3 en RADICACIONES la incapacidad con numero de radicacion web : " & Me.hdfNumRad.Value.Trim() &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarEstadoIncapacidad', '" & Me.hdfNumRadicado.Value & "')"
                        cls.Ejecutar(logSql2)
                        Me.hdfNombreGestion.Value = "ActualizadoEstadoTres"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Request.QueryString.Item("tramite") = "listadoAutorizadasSinPago" Then

                    If Me.txtObservacionesTres.Text.Trim() = "" Then
                        reportarAdvertencia("Todos los campos deben estar completos.")
                    Else
                        sql = " UPDATE " & database & "..RTAEPS SET " &
                                " OBSERV = '" & Me.txtObservacionesTres.Text.ToString().ToUpper().Trim() & "' " &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                        cls.Ejecutar(sql)
                        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                           "VALUES ('Se actualizó obervaciones  en RTAEPS  de la incapacidad con numero de radicacion web: " & Me.hdfNumRad.Value.Trim() &
                           "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarObservacionRTAEPS', '" & Me.hdfNumRad.Value.Trim() & "')"
                        cls.Ejecutar(logSql)
                        Me.hdfNombreGestion.Value = "ActualizadoEstadoNueve"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                ElseIf Me.txtNumRadicado.Text = "" Or Me.ddlDiagnostico.SelectedValue = "" Or Me.txtNumIdentificacion.Text = "" Or Me.txtFecFF.Text = "" Or Me.ddlOriEnfermedad.SelectedValue = "" Or Me.txtNumIncEps.Text = "" Or Me.txtFecRecEmp.Text = "" Or Me.ddlTipoContin.SelectedValue = "" Or Me.txtFecInicia.Text = "" Or Me.ddlTipoAte.SelectedValue = "" Or Me.txtFecFinal.Text = "" Or Me.ddlTramite.SelectedValue = "" Or Me.txtValIncap.Text = "" Or Me.ddlProrroga.SelectedValue = "" Or Me.txtFecCausacion.Text = "" Or Me.checkIncapacidad.Checked = "False" And Me.checkHisClinica.Checked = "False" And Me.checkFotocCedula.Checked = "False" And Me.checkCerRecNacido.Checked = "False" And Me.checkRegCivNacido.Checked = "False" And Me.checkOtros.Checked = "False" Or Me.txtFecRadEps.Text = "" Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                Else
                    Dim checks As Dictionary(Of CheckBox, String) = New Dictionary(Of CheckBox, String) From {
                            {Me.checkIncapacidad, "1"},
                            {Me.checkHisClinica, "2"},
                            {Me.checkFotocCedula, "3"},
                            {Me.checkCerRecNacido, "4"},
                            {Me.checkRegCivNacido, "5"},
                            {Me.checkOtros, "7"}
                        }
                    For Each kvp As KeyValuePair(Of CheckBox, String) In checks
                        If kvp.Key.Checked Then
                            finalDocumentos.Add(kvp.Value)
                            numDocumentos += 1
                        End If
                    Next
                    documentos = String.Join(",", finalDocumentos)
                    sql = "SELECT NIT_EMPRESA, APELLIDOS_NOMBRES FROM " & database & "..EMPLEADO" &
                            " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
                    ds = cls.CrearDS(sql)
                    nitEmpresa = ds.Tables(0).Rows(0)("NIT_EMPRESA").ToString()
                    nombre = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                    sql = "SELECT ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                            " WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Me.ddlOriEnfermedad.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    origenEnfermedad = ds.Tables(0).Rows(0)("ORIGEN_ENFERMEDAD").ToString()
                    sql = "SELECT TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                            " WHERE DESCRIPCION_TIPO_CONTINGENCIA = '" & Me.ddlTipoContin.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    tipoContingencia = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString()
                    sql = "SELECT TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                            " WHERE DESCRIPCION_TIPO_ATENCION = '" & Me.ddlTipoAte.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    tipoAtencion = ds.Tables(0).Rows(0)("TIPO_ATENCION").ToString()
                    sql = "SELECT TRAMITE FROM " & database & "..TRAMITES" &
                            " WHERE DESCRIPCION_TRAMITE = '" & Me.ddlTramite.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    tramite = ds.Tables(0).Rows(0)("TRAMITE").ToString()
                    If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) AndAlso DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                        Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                        Dim diferenciaEnDias As Integer = diferencia.Days + 1
                        diasIncapacidad = diferenciaEnDias.ToString()
                    Else
                        reportarError("No se lograron convertir las fechas")
                    End If
                    sql = "SELECT DIAGNOSTICO FROM " & database & "..DIAGNOSTICOS" &
                            " WHERE DIADES = '" & Me.ddlDiagnostico.SelectedValue & "'"
                    ds = cls.CrearDS(sql)
                    diagnostico = ds.Tables(0).Rows(0)("DIAGNOSTICO").ToString()
                    estadoIncapacidad = Me.hdfEstadoIncapacidad.Value
                    fecRadEps = Me.txtFecRadEps.Text
                    numRadEps = Me.txtNumIncEps.Text
                    If estadoIncapacidad = "1" Then
                        If Not String.IsNullOrEmpty(Me.txtNumIncEps.Text) And Not String.IsNullOrEmpty(Me.txtFecRadEps.Text) Then
                            estadoIncapacidad = "2"
                            fecRadEps = Me.txtFecRadEps.Text
                            numRadEps = Me.txtNumIncEps.Text
                            sql = "UPDATE " & database & "..RADICACIONES SET " &
                                " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                                " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                                " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                                " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                                " DIAGNOSTICO = '" & diagnostico & "'," &
                                " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                                " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                                " TIPO_ATENCION = '" & tipoAtencion & "'," &
                                " TRAMITE = '" & tramite & "'," &
                                " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                                " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                                " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                                " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                                " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                                " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                                " TXTNUMINCEPS = '" & Me.txtNumIncEps.Text.ToUpper & "'," &
                                " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                                " ESTADO_INCAPACIDAD = '" & estadoIncapacidad & "'," &
                                " VALINC = '" & Me.txtValIncap.Text & "'," &
                                " FECINCEPS = '" & CDate(fecRadEps.ToString()).ToString("yyyy-MM-dd") & "'" &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                                " NO_RADICACION = '" & Me.hdfNumRadicado.Value.ToString().Trim() & "'"
                            cls.Ejecutar(sql)
                            Dim logSql1 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                            "VALUES ('Actualización de la incapacidad RADICACIONES con el numero de radicacion web: " & Me.hdfNumRad.Value.Trim() &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarRadicacion', '" & Me.hdfNumRadicado.Value.Trim() & "')"
                            cls.Ejecutar(logSql1)
                            sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                            " DOCUMENTO_ANEXO = '" & documentos & "'" &
                            " WHERE NO_RADICACION = '" & numRadicado & "'"
                            cls.Ejecutar(sql)
                            Dim logSql2 As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                            "VALUES ('Actualización en RADICACIONES_DOCUMENTOS_ANEXOS - NO_RADICACION: " & numRadicado.Trim() &
                            "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarDocumentosAnexos', '" & numRadicado.Trim() & "')"
                            cls.Ejecutar(logSql2)
                            mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
                            Me.hdfNombreGestion.Value = "PasoEstadoUnoADos"
                            ocultarProcesamientoOk()
                            reportarExito("Se actualizó correctamente")
                            Me.btnRegresar.Visible = True
                        Else
                            reportarError("No se logro pasar al estado 2 debido al número de radicación de la eps y fecha de radición.")
                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function ObtenerCodigoRechazo() As String
        Dim sql As String = "SELECT CODREC FROM " & database & "..TIPOSREC" &
                        " WHERE DESREC = '" & Me.ddlCausalRechazo.SelectedValue.Trim() & "'"
        Dim ds As DataSet = cls.CrearDS(sql)
        Return ds.Tables(0).Rows(0)("CODREC").ToString()
    End Function
    Private Sub ActualizarRadicacion()
        If Me.txtFecRadEps.Text = "" Or Me.txtNumIncEps.Text.Trim() = "" Then
            reportarAdvertencia("Todos los campos deben estar completos.")
        Else
            Dim sql As String = "UPDATE " & database & "..RADICACIONES SET " &
                            "FECINCEPS = '" & Me.txtFecRadEps.Text & "', " &
                            "TXTNUMINCEPS = '" & Me.txtNumIncEps.Text.ToUpper & "', " &
                            "ESTADO_INCAPACIDAD = '2' " &
                            "WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                            "NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                            "NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                            "NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                            "FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                            "FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
            cls.Ejecutar(sql)
            InsertarLog("la incapacidad para el empleado con numero de radicado : " & Me.hdfNumRadicado.Value &
                    ", con un numero de radicacion web: " & Me.hdfNumRad.Value.Trim() &
                    ", y que se radico en la eps el dia : " & Me.txtFecRadEps.Text &
                    ", por lo cual el nuevo estado de la incapacidad es : 2")
            ocultarProcesamientoOk()
            reportarExito("Se actualizó correctamente")
        End If
    End Sub
    Private Sub InsertarLog(logMessage As String)
        Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                           "('" & logMessage & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" &
                           Session("usuario") & "', 'ActualizarRadicaciones', '" & Me.hdfNumRadicado.Value & "')"
        cls.Ejecutar(logSql)
    End Sub
    Private Sub ActualizarRtaeps(causalDevolucion As String)
        Dim sql As String = "UPDATE " & database & "..RTAEPS SET " &
                        " CAUDEV = '" & causalDevolucion & "', " &
                        " OBSERV = '" & Me.txtObservacionesUno.Text.Trim() & "' " &
                        " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
        cls.Ejecutar(sql)
    End Sub
    Private Sub RegistrarLogRtaeps(causalDevolucion As String)
        Dim logSqlUpdateRTAEPS As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                       "('Se actualizó pagos para el numero de radicacion: " & Me.hdfNumRad.Value.Trim() &
                                       ", con la causa de devolucion: " & causalDevolucion &
                                       ", y con las obervaciones: " & Me.txtObservacionesUno.Text.Trim() &
                                       "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" &
                                       Session("usuario") & "', 'ActualizarRTAEPS', '" & Me.hdfNumRadicado.Value & "')"
        cls.Ejecutar(logSqlUpdateRTAEPS)
    End Sub
    Private Sub ActualizarRadicaciones()
        Dim sql As String = "UPDATE " & database & "..RADICACIONES SET " &
                        " ESTADO_INCAPACIDAD = '3' " &
                        " WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "' AND " &
                        " NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "' AND " &
                        " NIT = '" & Me.hdfNitSesion.Value.Trim() & "' AND " &
                        " NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "' AND " &
                        " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "' AND " &
                        " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'"
        cls.Ejecutar(sql)
    End Sub
    Private Sub RegistrarLogRadicaciones()
        Dim logSqlUpdateRADICACIONES As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                             "('Se actualizo la incapacidad con numero de radicado: " & Me.hdfNumRadicado.Value &
                                             ", numero de radicacion web: " & Me.hdfNumRad.Value.Trim() &
                                             " y el nuevo estado es : 3" &
                                             "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" &
                                             Session("usuario") & "', 'ActualizarRadicaciones', '" & Me.hdfNumRadicado.Value & "')"
        cls.Ejecutar(logSqlUpdateRADICACIONES)
    End Sub
    Private Sub ActualizarFechaRtaeps()
        mdIncap.ActualizarFecRtaeps(Me.hdfNumRad.Value)
    End Sub
    Private Function ValidarCampos() As Boolean
        If Me.ddlCausalDevol.SelectedValue = "" Or Me.txtObservacionesUno.Text.Trim() = "" Then
            reportarAdvertencia("Todos los campos deben estar completos.")
            Return False
        End If
        Return True
    End Function
    Private Function ObtenerCausalDevolucion() As String
        Dim sql As String = "SELECT CODDEV FROM " & database & "..TIPOSDEV WHERE DESDEV = '" & Me.ddlCausalDevol.SelectedValue.Trim() & "'"
        Dim ds As DataSet = cls.CrearDS(sql)
        Return ds.Tables(0).Rows(0)("CODDEV").ToString()
    End Function
    Private Sub RegistrarRadicacion()
        If String.IsNullOrWhiteSpace(hdfNitSesion.Value) OrElse String.IsNullOrWhiteSpace(hdfNumRadicado.Value) Then
            reportarAdvertencia("La petición debe tener NIT y número de radicado.")
            Exit Sub
        End If

        ' Validar campos obligatorios
        Dim camposObligatorios = {
        txtNumRadicado.Text, ddlDiagnostico.SelectedValue, txtNumIdentificacion.Text,
        txtFecFF.Text, ddlOriEnfermedad.SelectedValue, txtFecRecEmp.Text,
        ddlTipoContin.SelectedValue, txtFecInicia.Text, ddlTipoAte.SelectedValue,
        txtFecFinal.Text, ddlTramite.SelectedValue, txtValIncap.Text,
        ddlProrroga.SelectedValue, txtFecCausacion.Text
    }

        If camposObligatorios.Any(Function(c) String.IsNullOrWhiteSpace(c)) OrElse
       Not {checkIncapacidad, checkHisClinica, checkFotocCedula, checkCerRecNacido, checkRegCivNacido, checkOtros}.Any(Function(chk) chk.Checked) Then
            reportarAdvertencia("Todos los campos deben estar completos.")
            Exit Sub
        End If
        Dim sql = $"SELECT TOP 1 NUMRAD FROM {database}..RADICACIONES 
                WHERE NO_RADICACION = '{txtNumRadicado.Text.Trim()}' 
                AND NIT = '{txtNit.Text}' 
                AND NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}' 
                AND FECHA_INICIO_INCAPACIDAD = '{txtFecInicia.Text}' 
                AND FECHA_FIN_INCAPACIDAD = '{txtFecFinal.Text}'"
        Dim ds = cls.CrearDS(sql)
        If ds.Tables(0).Rows.Count > 0 Then
            reportarAdvertencia($"La incapacidad con número de radicado: {txtNumRadicado.Text} ya existe.")
            Exit Sub
        End If
        Dim checks As New Dictionary(Of CheckBox, String) From {
        {checkIncapacidad, "1"}, {checkHisClinica, "2"}, {checkFotocCedula, "3"},
        {checkCerRecNacido, "4"}, {checkRegCivNacido, "5"}, {checkOtros, "7"}}
        Dim documentos = String.Join(",", checks.Where(Function(kvp) kvp.Key.Checked).Select(Function(kvp) kvp.Value))
        Dim numDocumentos = documentos.Split(","c).Length
        Dim nitEmpresa = ObtenerDato($"SELECT NIT_EMPRESA FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}'", "NIT_EMPRESA")
        Dim diagnostico = ObtenerDato($"SELECT DIAGNOSTICO FROM {database}..DIAGNOSTICOS WHERE DIADES = '{ddlDiagnostico.SelectedValue}'", "DIAGNOSTICO")
        Dim origenEnfermedad = ObtenerDato($"SELECT ORIGEN_ENFERMEDAD FROM {database}..ORIGEN_ENFERMEDADES WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '{ddlOriEnfermedad.SelectedValue}'", "ORIGEN_ENFERMEDAD")
        Dim tipoContingencia = ObtenerDato($"SELECT TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE DESCRIPCION_TIPO_CONTINGENCIA = '{ddlTipoContin.SelectedValue}'", "TIPO_CONTINGENCIA")
        Dim tipoAtencion = ObtenerDato($"SELECT TIPO_ATENCION FROM {database}..TIPOS_ATENCION WHERE DESCRIPCION_TIPO_ATENCION = '{ddlTipoAte.SelectedValue}'", "TIPO_ATENCION")
        Dim tramite = ObtenerDato($"SELECT TRAMITE FROM {database}..TRAMITES WHERE DESCRIPCION_TRAMITE = '{ddlTramite.SelectedValue}'", "TRAMITE")
        sql = $"
                INSERT INTO {database}..RADICACIONES 
                (NO_RADICACION, NIT, NUMERO_IDENTIFICACION, FECHA_RECEPCION, FECRECEMP, FECHA_INICIO_INCAPACIDAD, 
                 FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, FECCAU, DIAGNOSTICO, ORIGEN_ENFERMEDAD, TIPO_CONTINGENCIA, 
                 TIPO_ATENCION, TRAMITE, PRORGA, OBSERV, TXTMEDNUMIDE, TXTMEDNOM, TXTMEDRM, TXTMEDTELCTO, 
                 TXTNUMINCEPS, TOTAL_DOCUMENTOS_ENTREGADOS, ESTADO_INCAPACIDAD, VALINC, TIPLOT, CAUDEV, FLGREL)
                VALUES
                ('{txtNumRadicado.Text}', '{nitEmpresa}', '{txtNumIdentificacion.Text}', '{txtFecFF.Text}', '{txtFecRecEmp.Text}', 
                 '{txtFecInicia.Text}', '{txtFecFinal.Text}', '{txtDiasInc.Text}', '{txtFecCausacion.Text}', '{diagnostico}', 
                 '{origenEnfermedad}', '{tipoContingencia}', '{tipoAtencion}', '{tramite}', '{ddlProrroga.SelectedValue}', 
                 '{txtObservacion.Text.ToUpper}', '{txtNumIdenMedico.Text}', '{txtNomMedico.Text.ToUpper}', 
                 '{txtRMMedico.Text}', '{txtNumTelMedico.Text}', '0', '{numDocumentos}', '1', 
                 '{txtValIncap.Text}', '0', '0', 'S')"
        cls.Ejecutar(sql)
        Dim log = $"
            INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
            VALUES (
            'Nueva incapacidad radicado: {txtNumRadicado.Text}, empresa: {nitEmpresa}, empleado: {txtNumIdentificacion.Text}',
            SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
            'INFO', '{Session("usuario")}', 'InsertarRadicaciones', '{txtNumRadicado.Text}')"
        cls.Ejecutar(log)
        sql = $"SELECT TOP 1 NUMRAD FROM {database}..RADICACIONES 
            WHERE NO_RADICACION = '{txtNumRadicado.Text}' 
            AND NUMERO_IDENTIFICACION = '{txtNumIdentificacion.Text}' 
            ORDER BY FECHA_FIN_INCAPACIDAD DESC"
        ds = cls.CrearDS(sql)
        hdfNumRad.Value = ds.Tables(0).Rows(0)("NUMRAD").ToString()
        sql = $"INSERT INTO {database}..RADICACIONES_DOCUMENTOS_ANEXOS 
            (NO_RADICACION, DOCUMENTO_ANEXO) 
            VALUES ('{hdfNumRad.Value}', '{documentos}')"
        cls.Ejecutar(sql)
        log = $"
                INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR)
                VALUES (
                'Documentos anexos para radicado {hdfNumRad.Value}: {documentos}',
                SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
                'INFO', '{Session("usuario")}', 'InsertarDocumentoAnexo', '{hdfNumRad.Value}')"
        cls.Ejecutar(log)
    End Sub
    Private Function ObtenerDato(query As String, campo As String) As String
        Dim ds = cls.CrearDS(query)
        If ds.Tables(0).Rows.Count > 0 Then
            Return ds.Tables(0).Rows(0)(campo).ToString()
        End If
        Return ""
    End Function
    Private Sub registrarLisTotal()
        Try
            Dim numRadicado As String
            Dim nitEmpresa As String = Me.hdfNitSesion.Value
            Dim nombre As String
            Dim diasIncapacidad As String
            Dim diagnostico As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim numDocumentos As Integer
            Dim estadoIncapacidad As String
            Dim fecRadEps As String
            Dim numRadEps As String
            Dim documentos As String
            Dim finalDocumentos As New List(Of String)
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Dim empConsul As Integer = 0
            Dim empNitConsul As Integer = 0
            If Me.txtNumRadicado.Text = "" Or Me.ddlDiagnostico.SelectedValue = "" Or Me.txtNumIdentificacion.Text = "" Or Me.txtFecFF.Text = "" Or Me.ddlOriEnfermedad.SelectedValue = "" Or Me.txtFecRecEmp.Text = "" Or Me.ddlTipoContin.SelectedValue = "" Or Me.txtFecInicia.Text = "" Or Me.ddlTipoAte.SelectedValue = "" Or Me.txtFecFinal.Text = "" Or Me.ddlTramite.SelectedValue = "" Or Me.txtValIncap.Text = "" Or Me.ddlProrroga.SelectedValue = "" Or Me.txtFecCausacion.Text = "" Or Me.checkIncapacidad.Checked = "False" And Me.checkHisClinica.Checked = "False" And Me.checkFotocCedula.Checked = "False" And Me.checkCerRecNacido.Checked = "False" And Me.checkRegCivNacido.Checked = "False" And Me.checkOtros.Checked = "False" Then
                reportarAdvertencia("Todos los campos deben estar completos.")
            Else
                If Me.checkIncapacidad.Checked Then
                    finalDocumentos.Add("1")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkHisClinica.Checked Then
                    finalDocumentos.Add("2")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkFotocCedula.Checked Then
                    finalDocumentos.Add("3")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkCerRecNacido.Checked Then
                    finalDocumentos.Add("4")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkRegCivNacido.Checked Then
                    finalDocumentos.Add("5")
                    numDocumentos = numDocumentos + 1
                End If
                If Me.checkOtros.Checked Then
                    finalDocumentos.Add("7")
                    numDocumentos = numDocumentos + 1
                End If
                documentos = String.Join(",", finalDocumentos)
                sql = "SELECT NIT_EMPRESA, APELLIDOS_NOMBRES FROM " & database & "..EMPLEADO" &
                        " WHERE NUMERO_IDENTIFICACION = '" & Me.txtNumIdentificacion.Text & "'"
                ds = cls.CrearDS(sql)
                nitEmpresa = ds.Tables(0).Rows(0)("NIT_EMPRESA").ToString()
                nombre = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                sql = "SELECT ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                        " WHERE DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Me.ddlOriEnfermedad.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                origenEnfermedad = ds.Tables(0).Rows(0)("ORIGEN_ENFERMEDAD").ToString()
                sql = "SELECT TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                        " WHERE DESCRIPCION_TIPO_CONTINGENCIA = '" & Me.ddlTipoContin.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                tipoContingencia = ds.Tables(0).Rows(0)("TIPO_CONTINGENCIA").ToString()
                Debug.WriteLine("tipoContingencia: " & sql)
                sql = "SELECT TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                        " WHERE DESCRIPCION_TIPO_ATENCION = '" & Me.ddlTipoAte.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                tipoAtencion = ds.Tables(0).Rows(0)("TIPO_ATENCION").ToString()
                sql = "SELECT TRAMITE FROM " & database & "..TRAMITES" &
                        " WHERE DESCRIPCION_TRAMITE = '" & Me.ddlTramite.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                tramite = ds.Tables(0).Rows(0)("TRAMITE").ToString()
                If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) AndAlso DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                    Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                    Dim diferenciaEnDias As Integer = diferencia.Days + 1
                    diasIncapacidad = diferenciaEnDias.ToString()
                Else
                    diasIncapacidad = "0"
                    reportarError("No se lograron convertir las fechas")
                End If
                sql = "SELECT DIAGNOSTICO FROM " & database & "..DIAGNOSTICOS" &
                        " WHERE DIADES = '" & Me.ddlDiagnostico.SelectedValue & "'"
                ds = cls.CrearDS(sql)
                diagnostico = ds.Tables(0).Rows(0)("DIAGNOSTICO").ToString()
                estadoIncapacidad = Me.hdfEstadoIncapacidad.Value
                fecRadEps = Me.txtFecRadEps.Text
                numRadEps = Me.txtNumIncEps.Text
                If estadoIncapacidad = "1" Then
                    fecRadEps = "1999-01-01"
                    If Me.txtNumIncEps.Text.ToString().Trim() <> "" Or Me.txtNumIncEps.Text.ToString().Trim() <> "0" Or Me.txtNumIncEps.Text.ToString().Trim() <> "1" Then
                        numRadEps = Me.txtNumIncEps.Text.ToUpper
                    Else
                        numRadEps = ""
                    End If
                    If Me.hdfNumRadicado.Value <> Me.txtNumRadicado.Text.ToString().Trim() Then
                        sql = "SELECT COUNT(*) AS CONTADOR FROM " & database & "..RADICACIONES " &
                            "WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                            "NIT = '" & Me.txtNit.Text.ToString().Trim() & "'"
                        ds = cls.CrearDS(sql)
                        Dim consulNoRadic As Integer = Integer.Parse(ds.Tables(0).Rows(0)("CONTADOR").ToString())
                        If consulNoRadic > 0 Then
                            reportarAdvertencia("El número radicación " & Me.txtNumRadicado.Text.ToString().Trim() & " ya fue registrado en la empresa seleccionada.")
                        Else
                            sql = "UPDATE " & database & "..RADICACIONES SET " &
                            " NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "'," &
                            " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                            " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                            " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                            " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                            " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                            " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                            " DIAGNOSTICO = '" & diagnostico & "'," &
                            " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                            " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                            " TIPO_ATENCION = '" & tipoAtencion & "'," &
                            " TRAMITE = '" & tramite & "'," &
                            " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                            " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                            " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                            " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                            " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                            " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                            " TXTNUMINCEPS = '" & numRadEps & "'," &
                            " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                            " VALINC = '" & Me.txtValIncap.Text & "'," &
                            " FECINCEPS = '" & fecRadEps & "'" &
                            " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                            " NIT = '" & nitEmpresa.Trim() & "'"
                            cls.Ejecutar(sql)
                            sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                            " DOCUMENTO_ANEXO = '" & documentos & "'" &
                            " WHERE NO_RADICACION = '" & numRadicado & "'"
                            cls.Ejecutar(sql)
                            Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                            ocultarProcesamientoOk()
                            reportarExito("Se actualizó correctamente")
                            Me.btnRegresar.Visible = True
                        End If
                    Else
                        sql = "UPDATE " & database & "..RADICACIONES SET " &
                        " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                        " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                        " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                        " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                        " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                        " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                        " DIAGNOSTICO = '" & diagnostico & "'," &
                        " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                        " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                        " TIPO_ATENCION = '" & tipoAtencion & "'," &
                        " TRAMITE = '" & tramite & "'," &
                        " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                        " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                        " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                        " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                        " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                        " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                        " TXTNUMINCEPS = '" & numRadEps & "'," &
                        " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                        " VALINC = '" & Me.txtValIncap.Text & "'," &
                        " FECINCEPS = '" & fecRadEps & "'" &
                        " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                        " NO_RADICACION = '" & Me.hdfNumRadicado.Value.ToString().Trim() & "'"
                        cls.Ejecutar(sql)
                        sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                        " DOCUMENTO_ANEXO = '" & documentos & "'" &
                        " WHERE NO_RADICACION = '" & numRadicado & "'"
                        cls.Ejecutar(sql)
                        Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                        ocultarProcesamientoOk()
                        reportarExito("Se actualizó correctamente")
                        Me.btnRegresar.Visible = True
                    End If
                Else
                    If Me.hdfNumRadicado.Value <> Me.txtNumRadicado.Text.ToString().Trim() Then
                        sql = "SELECT COUNT(*) AS CONTADOR FROM " & database & "..RADICACIONES " &
                            "WHERE NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "' AND " &
                            "NIT = '" & Me.txtNit.Text.ToString().Trim() & "'"
                        ds = cls.CrearDS(sql)
                        Dim consulNoRadic As Integer = Integer.Parse(ds.Tables(0).Rows(0)("CONTADOR").ToString())
                        If consulNoRadic > 0 Then
                            reportarAdvertencia("El número radicación " & Me.txtNumRadicado.Text.ToString().Trim() & " ya fue registrado en la empresa seleccionada.")
                        Else
                            If Me.txtFecRadEps.Text.ToString().Trim() = "" Or Me.txtNumIncEps.Text.ToString().Trim() = "" Then
                                reportarAdvertencia("El número radicación EPS y la fecha de radicación EPS deben estar completos.")
                            Else
                                sql = "UPDATE " & database & "..RADICACIONES SET " &
                                " NO_RADICACION = '" & Me.txtNumRadicado.Text.ToString().Trim() & "'," &
                                " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                                " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                                " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                                " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                                " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                                " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                                " DIAGNOSTICO = '" & diagnostico & "'," &
                                " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                                " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                                " TIPO_ATENCION = '" & tipoAtencion & "'," &
                                " TRAMITE = '" & tramite & "'," &
                                " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                                " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                                " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                                " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                                " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                                " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                                " TXTNUMINCEPS = '" & Me.txtNumIncEps.Text.ToUpper & "'," &
                                " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                                " ESTADO_INCAPACIDAD = '" & estadoIncapacidad & "'," &
                                " VALINC = '" & Me.txtValIncap.Text & "'," &
                                " FECINCEPS = '" & CDate(fecRadEps.ToString()).ToString("yyyy-MM-dd") & "'" &
                                " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                                " NIT = '" & nitEmpresa.Trim() & "'"
                                cls.Ejecutar(sql)
                                sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                                " DOCUMENTO_ANEXO = '" & documentos & "'" &
                                " WHERE NO_RADICACION = '" & numRadicado & "'"
                                cls.Ejecutar(sql)
                                Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                                ocultarProcesamientoOk()
                                reportarExito("Se actualizó correctamente")
                                Me.btnRegresar.Visible = True
                            End If
                        End If
                    Else
                        If Me.txtFecRadEps.Text.ToString().Trim() = "" Or Me.txtNumIncEps.Text.ToString().Trim() = "" Then
                            reportarAdvertencia("El número radicación EPS y la fecha de radicación EPS deben estar completos.")
                        Else
                            sql = "UPDATE " & database & "..RADICACIONES SET " &
                            " FECHA_RECEPCION = '" & Me.txtFecFF.Text & "'," &
                            " FECRECEMP = '" & Me.txtFecRecEmp.Text & "'," &
                            " FECHA_INICIO_INCAPACIDAD = '" & Me.txtFecInicia.Text & "'," &
                            " FECHA_FIN_INCAPACIDAD = '" & Me.txtFecFinal.Text & "'," &
                            " DIAS_INCAPACIDAD = '" & diasIncapacidad & "'," &
                            " FECCAU = '" & Me.txtFecCausacion.Text & " '," &
                            " DIAGNOSTICO = '" & diagnostico & "'," &
                            " ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'," &
                            " TIPO_CONTINGENCIA = '" & tipoContingencia & "'," &
                            " TIPO_ATENCION = '" & tipoAtencion & "'," &
                            " TRAMITE = '" & tramite & "'," &
                            " PRORGA = '" & Me.ddlProrroga.SelectedValue & "'," &
                            " OBSERV = '" & Me.txtObservacion.Text.ToUpper & "'," &
                            " TXTMEDNUMIDE = '" & Me.txtNumIdenMedico.Text & "'," &
                            " TXTMEDNOM = '" & Me.txtNomMedico.Text.ToUpper & "'," &
                            " TXTMEDRM = '" & Me.txtRMMedico.Text & "'," &
                            " TXTMEDTELCTO = '" & Me.txtNumTelMedico.Text & "'," &
                            " TXTNUMINCEPS = '" & Me.txtNumIncEps.Text.ToUpper & "'," &
                            " TOTAL_DOCUMENTOS_ENTREGADOS = '" & numDocumentos.ToString() & "'," &
                            " ESTADO_INCAPACIDAD = '" & estadoIncapacidad & "'," &
                            " VALINC = '" & Me.txtValIncap.Text & "'," &
                            " FECINCEPS = '" & CDate(fecRadEps.ToString()).ToString("yyyy-MM-dd") & "'" &
                            " WHERE NUMRAD = '" & Me.hdfNumRad.Value.ToString().Trim() & "' AND " &
                            " NO_RADICACION = '" & Me.hdfNumRadicado.Value.ToString().Trim() & "'"
                            cls.Ejecutar(sql)
                            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                "('Se actualizó la radicación - NO_RADICACION: " & Me.txtNumRadicado.Text.ToString().Trim() &
                                ", NUMRAD: " & Me.hdfNumRad.Value.ToString().Trim() &
                                ", NIT: " & nitEmpresa.Trim() &
                                "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                                "', 'ActualizarRadicacion', '" & Me.hdfNumRad.Value.ToString().Trim() & "')"
                            cls.Ejecutar(logSql)
                            sql = "UPDATE " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS SET " &
                            " DOCUMENTO_ANEXO = '" & documentos & "'" &
                            " WHERE NO_RADICACION = '" & numRadicado & "'"
                            cls.Ejecutar(sql)
                            Dim logSqlAnexos As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                                "('Se actualizaron documentos anexos - NO_RADICACION: " & numRadicado &
                                "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") &
                                "', 'ActualizarDocumentosAnexos', '" & numRadicado & "')"
                            cls.Ejecutar(logSqlAnexos)
                            Me.hdfNombreGestion.Value = "ActualizadoListadoTotal"
                            ocultarProcesamientoOk()
                            reportarExito("Se actualizó correctamente")
                            Me.btnRegresar.Visible = True
                        End If
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegisNuevo_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegisNuevo.Click
        Try
            Response.Redirect("~/RegistrarIncapacidades.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Dim tramite As String = Request.QueryString.Item("tramite")
            If tramite = "devuelta" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "rechazada" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "tramite" Then
                Response.Redirect("~/ListadoIncapacidades.aspx", False)
            ElseIf tramite = "autorizaPago" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "autorizaSinPago" Then
                Response.Redirect("~/ListadoTramites.aspx", False)
            ElseIf tramite = "listadoReenviadas" Then
                Response.Redirect("~/ListadoReenvioIncapacidades.aspx", False)
            ElseIf tramite = "listadoPagos" Then
                Response.Redirect("~/ListadoPagos.aspx", False)
            ElseIf tramite = "listadoPagosTotales" Then
                Response.Redirect("~/listadoPagosTotales.aspx", False)
            ElseIf tramite = "listadoIncapTotales" Then
                Response.Redirect("~/ListadoIncapacidadesTotales.aspx", False)
            ElseIf tramite = "listadoRechazadas" Then
                Response.Redirect("~/ListadoRechazadasIncapacidades.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub DiasAutorizados_TextChanged(sender As Object, ByVal e As EventArgs)
        Try
            Dim diasInc As Integer = 0
            Dim numDiasRec As Integer = 0
            If Me.txtDiasInc.Text = "" Or Me.txtNumDiasRec.Text = "" Then
            Else
                If Integer.TryParse(Me.txtDiasInc.Text, diasInc) AndAlso Integer.TryParse(Me.txtNumDiasRec.Text, numDiasRec) Then
                    If numDiasRec <= diasInc Then
                        Me.lblAdvertencia.Text = ""
                        Me.lblAdvertencia.Visible = False
                        Me.imgAdvertencia.Visible = False
                    Else
                        reportarAdvertencia("El número de días reconocidos debe ser igual o menor a los días de la incapacidad.")
                    End If
                Else
                    reportarError("No se logro convertir el número de días y número de días reconocidos.")
                End If
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub Usuario_TextChanged(sender As Object, ByVal e As EventArgs)
        Try
            Dim numeroIdentif As String = Me.txtNumIdentificacion.Text.ToString().Trim()
            Dim nombre As String
            Dim eps As String
            Dim afp As String
            Dim arl As String
            Dim empConsul As Integer = 0
            Dim empNitConsul As Integer = 0
            ocultarMensajes()
            If numeroIdentif = "" Then
                Me.txtNombre.Text = ""
                Me.txtEps.Text = ""
                Me.txtAfp.Text = ""
                Me.txtArl.Text = ""
            Else
                Me.txtNombre.Text = ""
                Me.txtEps.Text = ""
                Me.txtAfp.Text = ""
                Me.txtArl.Text = ""
                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                    " WHERE NUMERO_IDENTIFICACION = '" & numeroIdentif & "'"
                ds = cls.CrearDS(sql)
                empConsul = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO" &
                    " WHERE NUMERO_IDENTIFICACION = '" & numeroIdentif & "' AND " &
                    " NIT_EMPRESA = '" & Me.txtNit.Text & "'"
                dsDos = cls.CrearDS(sql)
                empNitConsul = Integer.Parse(dsDos.Tables(0).Rows(0)("CANTIDAD").ToString())
                If empConsul <= 0 Then
                    Dim numDocumentos As Integer
                    Dim documentos As String = ""
                    Dim finalDocumentos As New List(Of String)
                    Try
                        If Me.checkIncapacidad.Checked Then
                            finalDocumentos.Add("1")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkHisClinica.Checked Then
                            finalDocumentos.Add("2")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkFotocCedula.Checked Then
                            finalDocumentos.Add("3")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkCerRecNacido.Checked Then
                            finalDocumentos.Add("4")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkRegCivNacido.Checked Then
                            finalDocumentos.Add("5")
                            numDocumentos = numDocumentos + 1
                        End If
                        If Me.checkOtros.Checked Then
                            finalDocumentos.Add("7")
                            numDocumentos = numDocumentos + 1
                        End If
                        documentos = String.Join(",", finalDocumentos)
                    Catch ex As Exception
                    End Try
                    Session("cc") = numeroIdentif
                    Session("noRadic") = Me.txtNumRadicado.Text
                    Session("nitSel") = Me.txtNit.Text
                    Session("nombre") = Me.txtNombre.Text
                    Session("fecFF") = Me.txtFecFF.Text
                    Session("fecRecEmp") = Me.txtFecRecEmp.Text
                    Session("fecInicia") = Me.txtFecInicia.Text
                    Session("fecFinal") = Me.txtFecFinal.Text
                    Session("diasInc") = Me.txtDiasInc.Text
                    Session("fecCausacion") = Me.txtFecCausacion.Text
                    Session("diagnostico") = Me.ddlDiagnostico.Text
                    Session("eps") = Me.txtEps.Text
                    Session("afp") = Me.txtAfp.Text
                    Session("arl") = Me.txtArl.Text
                    Session("ddlOriEnfermedad") = Me.ddlOriEnfermedad.Text
                    Session("ddlTipoContin") = Me.ddlTipoContin.Text
                    Session("ddlTipoAte") = Me.ddlTipoAte.Text
                    Session("ddlTramite") = Me.ddlTramite.Text
                    Session("ddlProrroga") = Me.ddlProrroga.Text
                    Session("numIdenMedico") = Me.txtNumIdenMedico.Text
                    Session("nomMedico") = Me.txtNomMedico.Text
                    Session("rMMedico") = Me.txtRMMedico.Text
                    Session("numTelMedico") = Me.txtNumTelMedico.Text
                    Session("numDocEnt") = Me.txtNumDocEnt.Text
                    Session("totalDocEnt") = documentos
                    Session("observacion") = Me.txtObservacion.Text
                    Session("valIncap") = Me.txtValIncap.Text
                    Session("numIncEps") = Me.txtNumIncEps.Text
                    Response.Redirect("~/RegistrarEmpleados.aspx?regIncapInterac=si", False)
                ElseIf empConsul > 0 And empNitConsul <= 0 Then
                    reportarAdvertencia("Empleado existe pero esta con otro nit.")
                ElseIf empConsul > 0 And empNitConsul > 0 Then
                    sql = "SELECT NIT_EMPRESA,APELLIDOS_NOMBRES,CODEPS,CODAFP,CODARL FROM " & database & "..EMPLEADO" &
                        " WHERE NUMERO_IDENTIFICACION = '" & numeroIdentif & "' AND " &
                        " NIT_EMPRESA = '" & Me.txtNit.Text & "'"
                    ds = cls.CrearDS(sql)
                    nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES")
                    Me.txtNombre.Text = nombre.ToString
                    eps = ds.Tables(0).Rows(0).Item("CODEPS")
                    afp = ds.Tables(0).Rows(0).Item("CODAFP")
                    arl = ds.Tables(0).Rows(0).Item("CODARL")
                    sql = "SELECT upper(NOMBRE_EPS) as NOMBRE_EPS FROM " & database & "..EPSS " &
                        " WHERE EPS ='" & eps & "'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count <> 0 Then
                        eps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
                        Me.txtEps.Text = eps.ToString
                    End If
                    sql = "SELECT upper(NOMBRE_AFP) as NOMBRE_AFP FROM " & database & "..AFPS " &
                        " WHERE AFP ='" & afp & "'"
                    ds = cls.CrearDS(sql)
                    afp = ds.Tables(0).Rows(0).Item("NOMBRE_AFP").ToString
                    Me.txtAfp.Text = afp.ToString
                    sql = "SELECT upper(NOMBRE_ARL) NOMBRE_ARL FROM " & database & "..ARLS " &
                        " WHERE ARL ='" & arl & "'"
                    ds = cls.CrearDS(sql)
                    arl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
                    Me.txtArl.Text = arl.ToString
                End If
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub Fecha_Inici_Fin_Changed(sender As Object, ByVal e As EventArgs)
        Try
            Dim fechaInicio As DateTime
            Dim fechaFinal As DateTime
            Me.errorFecInicia.Text = ""
            If Me.txtFecInicia.Text = "" Or Me.txtFecFinal.Text = "" Then
            Else
                If DateTime.TryParse(Me.txtFecInicia.Text, fechaInicio) Then
                    If DateTime.TryParse(Me.txtFecFinal.Text, fechaFinal) Then
                        If fechaInicio <= fechaFinal Then
                            Dim diferencia As TimeSpan = fechaFinal - fechaInicio
                            Dim diferenciaEnDias As Integer = diferencia.Days + 1
                            Me.txtDiasInc.Text = diferenciaEnDias.ToString()
                        Else
                            Me.errorFecInicia.Text = "Fecha inicial debe ser menor"
                        End If
                    Else
                        reportarError("No se lograron convertir las fechas de inicio y fin")
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub Fecha_Causacion_Changed(sender As Object, ByVal e As EventArgs)
        Try
            Dim fechaRecEmpr As DateTime
            Dim fechaCausacion As DateTime
            Me.errorFecCausacion.Text = ""
            If Me.txtFecRecEmp.Text = "" Or Me.txtFecCausacion.Text = "" Then
            Else
                If DateTime.TryParse(Me.txtFecRecEmp.Text, fechaRecEmpr) Then
                    If DateTime.TryParse(Me.txtFecCausacion.Text, fechaCausacion) Then
                        If fechaRecEmpr <= fechaCausacion Then
                            Me.errorFecCausacion.Text = ""
                        Else
                            Me.errorFecCausacion.Text = "Fecha rec. empresa debe ser menor"
                        End If
                    Else
                        reportarError("No se lograron convertir las fechas de inicio y fin")
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
        Catch ex As Exception
            reportarErrorDos(ex.Message)
        End Try
    End Sub
    Protected Sub ddlOriEnfermedad_IndexChanged(sender As Object, e As EventArgs)
        Try
            If Me.ddlOriEnfermedad.SelectedValue = "Comun" Then
                sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD " &
                   " FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD "
                ds = cls.CrearDS(sql)
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA " &
                    " FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('1','4','5','6')"
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_ATENCION " &
                    " FROM " & database & "..TIPOS_ATENCION "
                ds = cls.CrearDS(sql)
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '1' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            ElseIf Me.ddlOriEnfermedad.SelectedValue = "Profesional" Then
                sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD " &
                   " FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY ORIGEN_ENFERMEDAD DESC"
                ds = cls.CrearDS(sql)
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA " &
                    " FROM " & database & "..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA IN ('2','3')"
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_ATENCION " &
                    " FROM " & database & "..TIPOS_ATENCION "
                ds = cls.CrearDS(sql)
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '1' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub ddlOriConting_IndexChanged(sender As Object, e As EventArgs)
        Try
            If Me.ddlTipoContin.SelectedValue = "Maternidad" Then
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '2' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            ElseIf Me.ddlTipoContin.SelectedValue = "Paternidad" Then
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '3' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            Else
                sql = "SELECT DESCRIPCION_TRAMITE " &
                    " FROM " & database & "..TRAMITES WHERE TRAMITE = '1' "
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim numRadicado As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Dim numIdPago As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(1)
            Session("numRadicado") = numRadicado
            Session("numIdPago") = numIdPago
            Response.Redirect("~/RegistrarAjusteIncapacidad.aspx?", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub cargardetalle()
        Try
            Dim numRad As String
            Dim numRadicado As String
            Dim nitEmpresa As String
            Dim numIdentificacion As String
            Dim nombre As String
            Dim fecFF As Date
            Dim fecRecEmp As Date
            Dim fecInicia As Date
            Dim fecFinal As Date
            Dim diasIncapacidad As String
            Dim fecCausacion As Date
            Dim diagnostico As String
            Dim eps As String
            Dim afp As String
            Dim arl As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim prorroga As String
            Dim numIdentiMedico As String
            Dim nombreMedico As String
            Dim rmMedico As String
            Dim telMedico As String
            Dim numIncapEps As String
            Dim observaciones As String
            Dim valorIncap As String
            Dim fecIncEps As Date
            Dim fecCamSistem As Date
            Dim numDocumentos As String
            Dim estadoIncapacidad As String
            Dim documentos As String
            sql = "SELECT TOP 1 * FROM " & database & "..RADICACIONES " &
                " WHERE NUMRAD = '" & Session("numRadicado") & "'"
            ds = cls.CrearDS(sql)
            numRad = ds.Tables(0).Rows(0).Item("NUMRAD")
            numRadicado = ds.Tables(0).Rows(0).Item("NO_RADICACION")
            nitEmpresa = ds.Tables(0).Rows(0).Item("NIT")
            numIdentificacion = ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION")
            fecFF = CDate(ds.Tables(0).Rows(0).Item("FECHA_RECEPCION"))
            fecRecEmp = CDate(ds.Tables(0).Rows(0).Item("FECRECEMP"))
            fecInicia = CDate(ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD"))
            fecFinal = CDate(ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
            diasIncapacidad = ds.Tables(0).Rows(0).Item("DIAS_INCAPACIDAD")
            fecCausacion = CDate(ds.Tables(0).Rows(0).Item("FECCAU"))
            diagnostico = ds.Tables(0).Rows(0).Item("DIAGNOSTICO")
            origenEnfermedad = ds.Tables(0).Rows(0).Item("ORIGEN_ENFERMEDAD")
            tipoContingencia = ds.Tables(0).Rows(0).Item("TIPO_CONTINGENCIA")
            tipoAtencion = ds.Tables(0).Rows(0).Item("TIPO_ATENCION")
            tramite = ds.Tables(0).Rows(0).Item("TRAMITE")
            prorroga = ds.Tables(0).Rows(0).Item("PRORGA")
            numIdentiMedico = ds.Tables(0).Rows(0).Item("TXTMEDNUMIDE")
            nombreMedico = ds.Tables(0).Rows(0).Item("TXTMEDNOM")
            rmMedico = ds.Tables(0).Rows(0).Item("TXTMEDRM")
            telMedico = ds.Tables(0).Rows(0).Item("TXTMEDTELCTO")
            numIncapEps = ds.Tables(0).Rows(0).Item("TXTNUMINCEPS")
            observaciones = ds.Tables(0).Rows(0).Item("OBSERV")
            valorIncap = ds.Tables(0).Rows(0).Item("VALINC").ToString()
            fecIncEps = CDate(ds.Tables(0).Rows(0).Item("FECINCEPS"))
            numDocumentos = ds.Tables(0).Rows(0).Item("TOTAL_DOCUMENTOS_ENTREGADOS").ToString()
            estadoIncapacidad = ds.Tables(0).Rows(0).Item("ESTADO_INCAPACIDAD").ToString()
            sql = "SELECT TOP 1 APELLIDOS_NOMBRES,CODEPS,CODAFP,CODARL FROM " & database & "..EMPLEADO " &
                " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "'"
            ds = cls.CrearDS(sql)
            nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES")
            eps = ds.Tables(0).Rows(0).Item("CODEPS")
            afp = ds.Tables(0).Rows(0).Item("CODAFP")
            arl = ds.Tables(0).Rows(0).Item("CODARL")
            sql = "SELECT TOP 1 NOMBRE_EPS FROM " & database & "..EPSS WHERE EPS = " &
                "(SELECT CODEPS FROM " & database & "..HISTORICO_EPSS WHERE NUM_IDENTIFICACION_EMPLEADO = '" &
                numIdentificacion & "' AND '" & fecInicia.ToString("yyyy-MM-dd") & "' >= FECHA_INICIAL AND ' " &
                fecFinal.ToString("yyyy-MM-dd") & "' <= FECHA_FINAL )"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                eps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
            Else
                eps = "No encontrada"
            End If
            sql = "SELECT TOP 1 NOMBRE_AFP FROM " & database & "..AFPS " &
                " WHERE AFP ='" & afp & "'"
            ds = cls.CrearDS(sql)
            afp = ds.Tables(0).Rows(0).Item("NOMBRE_AFP").ToString
            sql = "SELECT TOP 1 NOMBRE_ARL FROM " & database & "..ARLS " &
                " WHERE ARL ='" & arl & "'"
            ds = cls.CrearDS(sql)
            arl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
            sql = "SELECT TOP 1 DOCUMENTO_ANEXO FROM " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS " &
                " WHERE NO_RADICACION ='" & numRad & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                documentos = ds.Tables(0).Rows(0).Item("DOCUMENTO_ANEXO").ToString
                Dim numDocus As String() = documentos.Split(New Char() {","c}, StringSplitOptions.RemoveEmptyEntries)
                For Each docu As String In numDocus
                    Select Case docu
                        Case "1"
                            Me.checkIncapacidad.Checked = True
                        Case "2"
                            Me.checkHisClinica.Checked = True
                        Case "3"
                            Me.checkFotocCedula.Checked = True
                        Case "4"
                            Me.checkCerRecNacido.Checked = True
                        Case "5"
                            Me.checkRegCivNacido.Checked = True
                        Case "7"
                            Me.checkOtros.Checked = True
                    End Select
                Next
            End If
            sql = "SELECT DIADES FROM " & database & "..DIAGNOSTICOS" &
                            " WHERE DIAGNOSTICO = '" & diagnostico & "'"
            ds = cls.CrearDS(sql)
            diagnostico = ds.Tables(0).Rows(0)("DIADES").ToString()
            sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD " &
                  "FROM " & database & "..ORIGEN_ENFERMEDADES " &
                  "WHERE ORIGEN_ENFERMEDAD IN ('1','2') " &
                  "ORDER BY " &
                  " CASE WHEN ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "' THEN 0 ELSE 1 END, " &
                  " DESCRIPCION_ORIGEN_ENFERMEDAD"
            ds = cls.CrearDS(sql)
            Me.ddlOriEnfermedad.DataSource = ds
            Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
            Me.ddlOriEnfermedad.DataBind()
            If tipoContingencia = "1" Or tipoContingencia = "4" Or tipoContingencia = "5" Or tipoContingencia = "6" Then
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA " &
                  "FROM " & database & "..TIPOS_CONTINGENCIAS " &
                  "WHERE TIPO_CONTINGENCIA IN ('1','4','5','6') " &
                  "ORDER BY " &
                  "  CASE WHEN TIPO_CONTINGENCIA = '" & tipoContingencia & "' THEN 0 ELSE 1 END, " &
                  "  DESCRIPCION_TIPO_CONTINGENCIA"
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                If tipoContingencia = "5" Then
                    sql = "SELECT DESCRIPCION_TRAMITE " &
                          "FROM " & database & "..TRAMITES " &
                          "WHERE TRAMITE IN ('2') " &
                          "ORDER BY " &
                          " CASE WHEN TRAMITE = '" & tramite & "' THEN 0 ELSE 1 END, " &
                          " DESCRIPCION_TRAMITE"
                    ds = cls.CrearDS(sql)
                    Me.ddlTramite.DataSource = ds
                    Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                    Me.ddlTramite.DataBind()
                ElseIf tipoContingencia = "6" Then
                    sql = "SELECT DESCRIPCION_TRAMITE " &
                          "FROM " & database & "..TRAMITES " &
                          "WHERE TRAMITE IN ('3') " &
                          "ORDER BY " &
                          " CASE WHEN TRAMITE = '" & tramite & "' THEN 0 ELSE 1 END, " &
                          " DESCRIPCION_TRAMITE"
                    ds = cls.CrearDS(sql)
                    Me.ddlTramite.DataSource = ds
                    Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                    Me.ddlTramite.DataBind()
                ElseIf tipoContingencia = "1" Or tipoContingencia = "4" Then
                    sql = "SELECT DESCRIPCION_TRAMITE " &
                          "FROM " & database & "..TRAMITES " &
                          "WHERE TRAMITE IN ('1') " &
                          "ORDER BY " &
                          " CASE WHEN TRAMITE = '" & tramite & "' THEN 0 ELSE 1 END, " &
                          " DESCRIPCION_TRAMITE"
                    ds = cls.CrearDS(sql)
                    Me.ddlTramite.DataSource = ds
                    Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                    Me.ddlTramite.DataBind()
                End If
            ElseIf tipoContingencia = "2" Or tipoContingencia = "3" Then
                sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA " &
                  "FROM " & database & "..TIPOS_CONTINGENCIAS " &
                  "WHERE TIPO_CONTINGENCIA IN ('2','3') " &
                  "ORDER BY " &
                  "  CASE WHEN TIPO_CONTINGENCIA = '" & tipoContingencia & "' THEN 0 ELSE 1 END, " &
                  "  DESCRIPCION_TIPO_CONTINGENCIA"
                ds = cls.CrearDS(sql)
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
                sql = "SELECT DESCRIPCION_TRAMITE " &
                      "FROM " & database & "..TRAMITES " &
                      "WHERE TRAMITE IN ('1') " &
                      "ORDER BY " &
                      " CASE WHEN TRAMITE = '" & tramite & "' THEN 0 ELSE 1 END, " &
                      " DESCRIPCION_TRAMITE"
                ds = cls.CrearDS(sql)
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            End If
            sql = "SELECT DESCRIPCION_TIPO_ATENCION " &
                  "FROM " & database & "..TIPOS_ATENCION " &
                  "WHERE TIPO_ATENCION IN ('1','2') " &
                  "ORDER BY " &
                  " CASE WHEN TIPO_ATENCION = '" & tipoAtencion & "' THEN 0 ELSE 1 END, " &
                  " DESCRIPCION_TIPO_ATENCION"
            ds = cls.CrearDS(sql)
            Me.ddlTipoAte.DataSource = ds
            Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
            Me.ddlTipoAte.DataBind()
            sql = "SELECT TOP 1 FECACTEST FROM " & database & "..RTAEPS" &
                    " WHERE NUMRAD = '" & numRad & "'"
            dsDos = cls.CrearDS(sql)
            fecCamSistem = CDate(dsDos.Tables(0).Rows(0)("FECACTEST").ToString())
            Me.txtNumRadicado.Text = numRadicado
            Me.txtNit.Text = nitEmpresa
            Me.txtNumIdentificacion.Text = numIdentificacion
            Me.txtNombre.Text = nombre
            Me.txtFecFF.Text = fecFF.ToString("yyyy-MM-dd")
            Me.txtFecRecEmp.Text = fecRecEmp.ToString("yyyy-MM-dd")
            Me.txtFecInicia.Text = fecInicia.ToString("yyyy-MM-dd")
            Me.txtFecFinal.Text = fecFinal.ToString("yyyy-MM-dd")
            Me.txtDiasInc.Text = diasIncapacidad
            Me.txtFecCausacion.Text = fecCausacion.ToString("yyyy-MM-dd")
            Me.txtFecCamSis.Text = fecCamSistem.ToString("yyyy-MM-dd")
            Me.ddlDiagnostico.Text = diagnostico
            Me.txtEps.Text = eps
            Me.txtAfp.Text = afp
            Me.txtArl.Text = arl
            Me.ddlProrroga.Text = prorroga
            Me.txtNumIdenMedico.Text = numIdentiMedico
            Me.txtNomMedico.Text = nombreMedico
            Me.txtRMMedico.Text = rmMedico
            Me.txtNumTelMedico.Text = telMedico
            Me.txtNumDocEnt.Text = numDocumentos
            Me.txtObservacion.Text = observaciones
            Me.txtValIncap.Text = valorIncap
            Me.txtNumIncEps.Text = numIncapEps
            Me.hdfNumRad.Value = numRad
            Me.hdfNumRadicado.Value = numRadicado
            Me.hdfEstadoIncapacidad.Value = estadoIncapacidad
            If estadoIncapacidad = "1" Then
                Me.txtFecRadEps.Text = ""
            Else
                Me.txtFecRadEps.Text = fecIncEps.ToString("yyyy-MM-dd")
            End If
            Me.btnRegistrar.Text = "Registrar"
            Me.btnEliminar.Visible = False
            Me.txtNumRadicado.Enabled = False
            Me.txtNumIdentificacion.Enabled = False
            Me.txtNumIncEps.Enabled = True
            Me.txtFecRadEps.Enabled = True
            If Request.QueryString.Item("tramite") = "devuelta" Then
                sql = "SELECT DESDEV FROM " & database & "..TIPOSDEV "
                ds = cls.CrearDS(sql)
                Me.ddlCausalDevol.DataSource = ds
                Me.ddlCausalDevol.DataTextField = "DESDEV"
                Me.ddlCausalDevol.DataBind()
            ElseIf Request.QueryString.Item("tramite") = "rechazada" Then
                sql = "SELECT DESREC FROM " & database & "..TIPOSREC "
                ds = cls.CrearDS(sql)
                Me.ddlCausalRechazo.DataSource = ds
                Me.ddlCausalRechazo.DataTextField = "DESREC"
                Me.ddlCausalRechazo.DataBind()
            ElseIf Request.QueryString.Item("tramite") = "autorizaSinPago" Then
            ElseIf Request.QueryString.Item("tramite") = "listadoPagos" Then
                sql = "SELECT TOP 1 * FROM " & database & "..RTAEPS" &
                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count <> 0 Then
                    Me.txtNumDiasRec.Text = ds.Tables(0).Rows(0)("NUMDIAREC").ToString()
                    Me.txtValorAprobado.Text = ds.Tables(0).Rows(0)("VALAPR").ToString()
                    Me.txtNumAutPago.Text = ds.Tables(0).Rows(0)("NUMAUTPAG").ToString()
                    If ds.Tables(0).Rows(0).Item("FECCOB").ToString <> "" Then
                        Me.txtFechaCobro.Text = CDate(ds.Tables(0).Rows(0).Item("FECCOB")).ToString("yyyy-MM-dd")
                    End If
                    Me.txtObservacionesTres.Text = ds.Tables(0).Rows(0)("OBSERV").ToString()
                End If
                sql = "SELECT *" &
                    " FROM " & database & "..HISPAGOS " &
                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertenciaDos("No existe ningún pago en la incapacidad: " & Me.hdfNumRadicado.Value)
                End If
                grdConfi.DataSource = ds
                grdConfi.DataBind()
            ElseIf Request.QueryString.Item("tramite") = "listadoPagosTotales" Then
                sql = " SELECT SUM(NUMDIAREC) AS NUMDIAREC,SUM(VALAPR) AS VALAPR FROM " & database & "..HISPAGOS " &
                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
                ds = cls.CrearDS(sql)
                Me.txtNumDiasRec.Text = ds.Tables(0).Rows(0)("NUMDIAREC").ToString()
                Me.txtValorAprobado.Text = ds.Tables(0).Rows(0)("VALAPR").ToString()
                sql = "SELECT TOP 1 * FROM " & database & "..RTAEPS" &
                    " WHERE NUMRAD = '" & Session("numRadicado") & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count <> 0 Then
                    Me.txtNumAutPago.Text = ds.Tables(0).Rows(0)("NUMAUTPAG").ToString()
                    If ds.Tables(0).Rows(0).Item("FECCOB").ToString <> "" Then
                        Me.txtFechaCobro.Text = CDate(ds.Tables(0).Rows(0).Item("FECCOB")).ToString("yyyy-MM-dd")
                    End If
                    Me.txtNumDiasRec.Text = ds.Tables(0).Rows(0)("NUMDIAREC").ToString()
                    Me.txtValorAprobado.Text = ds.Tables(0).Rows(0)("VALAPR").ToString()
                    Me.txtObservacionesTres.Text = ds.Tables(0).Rows(0)("OBSERV").ToString()
                    Me.txtNumComproPago.Text = ds.Tables(0).Rows(0)("NUMCOMPAG").ToString()
                    If ds.Tables(0).Rows(0).Item("FECPAG").ToString <> "" Then
                        Me.txtFechaPagoLis.Text = CDate(ds.Tables(0).Rows(0).Item("FECPAG")).ToString("yyyy-MM-dd")
                    End If
                End If
                sql = "SELECT *" &
                    " FROM " & database & "..HISPAGOS " &
                    " WHERE NUMRAD = '" & Session("numRadicado") & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertenciaDos("No existe ningún pago en la incapacidad: " & Me.hdfNumRadicado.Value)
                End If
                grdConfi.DataSource = ds
                grdConfi.DataBind()
            ElseIf Request.QueryString.Item("tramite") = "listadoAutorizadasSinPago" Then
                sql = "SELECT TOP 1 *" &
                    " FROM " & database & "..RTAEPS " &
                    " WHERE NUMRAD = '" & Session("numRadicado") & "'"
                ds = cls.CrearDS(sql)
                Me.txtObservacionesTres.Text = ds.Tables(0).Rows(0)("OBSERV").ToString()
            ElseIf Request.QueryString.Item("tramite") = "listadoEliminadas" Or Request.QueryString.Item("tramite") = "eliminar" Then
                sql = "SELECT TOP 1 * FROM " & database & "..RTAEPS" &
                    " WHERE NUMRAD = '" & Session("numRadicado") & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count <> 0 Then
                    Me.txtNumAutPago.Text = ds.Tables(0).Rows(0)("NUMAUTPAG").ToString()
                    If ds.Tables(0).Rows(0).Item("FECCOB").ToString <> "" Then
                        Me.txtFechaCobro.Text = CDate(ds.Tables(0).Rows(0).Item("FECCOB")).ToString("yyyy-MM-dd")
                    End If
                    Me.txtNumDiasRec.Text = ds.Tables(0).Rows(0)("NUMDIAREC").ToString()
                    Me.txtValorAprobado.Text = ds.Tables(0).Rows(0)("VALAPR").ToString()
                    Me.txtObservacionesTres.Text = ds.Tables(0).Rows(0)("OBSERV").ToString()
                    Me.txtNumComproPago.Text = ds.Tables(0).Rows(0)("NUMCOMPAG").ToString()
                    If ds.Tables(0).Rows(0).Item("FECPAG").ToString <> "" Then
                        Me.txtFechaPagoLis.Text = CDate(ds.Tables(0).Rows(0).Item("FECPAG")).ToString("yyyy-MM-dd")
                    End If
                End If
                sql = "SELECT *" &
                    " FROM " & database & "..HISPAGOS " &
                    " WHERE NUMRAD = '" & Session("numRadicado") & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertenciaDos("No existe ningún pago en la incapacidad: " & Me.hdfNumRadicado.Value)
                End If
                grdConfi.DataSource = ds
                grdConfi.DataBind()
            ElseIf Request.QueryString.Item("tramite") = "listadoIncapTotales" Then
                Me.txtNumRadicado.Enabled = True
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarDetalleRegNueEmpl()
        Try
            Dim eps As String
            Dim afp As String
            Dim arl As String
            Dim nombre As String
            sql = "SELECT APELLIDOS_NOMBRES,CODEPS,CODAFP,CODARL FROM " & database & "..EMPLEADO " &
                " WHERE NUMERO_IDENTIFICACION = '" & Session("cc") & "'"
            ds = cls.CrearDS(sql)
            nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES")
            eps = ds.Tables(0).Rows(0).Item("CODEPS")
            afp = ds.Tables(0).Rows(0).Item("CODAFP")
            arl = ds.Tables(0).Rows(0).Item("CODARL")
            sql = "SELECT TOP 1 EP.NOMBRE_EPS AS NOMBRE_EPS FROM " & database & "..EPSS EP " &
                "INNER JOIN " & database & "..HISTORICO_EPSS ON EP.EPS = CODEPS WHERE NUM_IDENTIFICACION_EMPLEADO = '" &
                Session("cc") & "' AND ESTADO = '1'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                eps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
                Me.txtEps.Text = eps
            End If
            sql = "SELECT NOMBRE_AFP FROM " & database & "..AFPS " &
                " WHERE AFP ='" & afp & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                afp = ds.Tables(0).Rows(0).Item("NOMBRE_AFP").ToString
                Me.txtAfp.Text = afp
            End If
            sql = "SELECT NOMBRE_ARL FROM " & database & "..ARLS " &
                " WHERE ARL ='" & arl & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                arl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
                Me.txtArl.Text = arl
            End If
            sql = "SELECT DIADES FROM " & database & "..DIAGNOSTICOS ORDER BY " &
                " CASE WHEN DIADES = '" & Session("diagnostico") &
                " ' THEN 0 ELSE 1 END, DIADES ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlDiagnostico.DataSource = ds
                Me.ddlDiagnostico.DataTextField = "DIADES"
                Me.ddlDiagnostico.DataBind()
            End If
            sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES ORDER BY " &
                " CASE WHEN DESCRIPCION_ORIGEN_ENFERMEDAD = '" & Session("ddlOriEnfermedad") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_ORIGEN_ENFERMEDAD ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlOriEnfermedad.DataSource = ds
                Me.ddlOriEnfermedad.DataTextField = "DESCRIPCION_ORIGEN_ENFERMEDAD"
                Me.ddlOriEnfermedad.DataBind()
            End If
            sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS ORDER BY " &
                " CASE WHEN DESCRIPCION_TIPO_CONTINGENCIA = '" & Session("ddlTipoContin") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_TIPO_CONTINGENCIA ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlTipoContin.DataSource = ds
                Me.ddlTipoContin.DataTextField = "DESCRIPCION_TIPO_CONTINGENCIA"
                Me.ddlTipoContin.DataBind()
            End If
            sql = "SELECT DESCRIPCION_TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION ORDER BY " &
                " CASE WHEN DESCRIPCION_TIPO_ATENCION = '" & Session("ddlTipoAte") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_TIPO_ATENCION ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlTipoAte.DataSource = ds
                Me.ddlTipoAte.DataTextField = "DESCRIPCION_TIPO_ATENCION"
                Me.ddlTipoAte.DataBind()
            End If
            sql = "SELECT DESCRIPCION_TRAMITE FROM " & database & "..TRAMITES ORDER BY " &
                " CASE WHEN DESCRIPCION_TRAMITE = '" & Session("ddlTramite") &
                " ' THEN 0 ELSE 1 END, DESCRIPCION_TRAMITE ASC "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                Me.ddlTramite.DataSource = ds
                Me.ddlTramite.DataTextField = "DESCRIPCION_TRAMITE"
                Me.ddlTramite.DataBind()
            End If
            Try
                Dim documentos As String = Session("totalDocEnt")
                If documentos <> "" Then
                    Dim numDocus As String() = documentos.Split(New Char() {","c}, StringSplitOptions.RemoveEmptyEntries)
                    For Each docu As String In numDocus
                        Select Case docu
                            Case "1"
                                Me.checkIncapacidad.Checked = True
                            Case "2"
                                Me.checkHisClinica.Checked = True
                            Case "3"
                                Me.checkFotocCedula.Checked = True
                            Case "4"
                                Me.checkCerRecNacido.Checked = True
                            Case "5"
                                Me.checkRegCivNacido.Checked = True
                            Case "7"
                                Me.checkOtros.Checked = True
                        End Select
                    Next
                End If
            Catch ex As Exception
            End Try
            Me.txtNumRadicado.Text = Session("noRadic")
            Me.txtNit.Text = Session("nitSel")
            Me.txtNumIdentificacion.Text = Session("cc")
            Me.txtNombre.Text = nombre
            Me.txtFecFF.Text = Session("fecFF")
            Me.txtFecRecEmp.Text = Session("fecRecEmp")
            Me.txtFecInicia.Text = Session("fecInicia")
            Me.txtFecFinal.Text = Session("fecFinal")
            Me.txtDiasInc.Text = Session("diasInc")
            Me.txtFecCausacion.Text = Session("fecCausacion")
            Me.ddlProrroga.Text = Session("ddlProrroga")
            Me.txtNumIdenMedico.Text = Session("numIdenMedico")
            Me.txtNomMedico.Text = Session("nomMedico")
            Me.txtRMMedico.Text = Session("rMMedico")
            Me.txtNumTelMedico.Text = Session("numTelMedico")
            Me.txtNumDocEnt.Text = Session("numDocEnt")
            Me.txtObservacion.Text = Session("observacion")
            Me.txtValIncap.Text = Session("valIncap")
            Me.txtNumIncEps.Text = Session("numIncEps")
            Me.hdfNumRad.Value = 0
            Me.hdfNumRadicado.Value = "0"
            Me.hdfEstadoIncapacidad.Value = 0
            Me.btnEliminar.Visible = False
            Me.txtNumIncEps.Enabled = False
            Me.txtFecRadEps.Enabled = False
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub bloquearCampos()
        Me.txtNumRadicado.Enabled = False
        Me.txtNit.Enabled = False
        Me.txtNumIdentificacion.Enabled = False
        Me.txtNombre.Enabled = False
        Me.txtFecFF.Enabled = False
        Me.txtFecRecEmp.Enabled = False
        Me.txtFecInicia.Enabled = False
        Me.txtFecFinal.Enabled = False
        Me.txtDiasInc.Enabled = False
        Me.txtFecCausacion.Enabled = False
        Me.ddlDiagnostico.Enabled = False
        Me.txtEps.Enabled = False
        Me.txtAfp.Enabled = False
        Me.txtArl.Enabled = False
        Me.ddlOriEnfermedad.Enabled = False
        Me.ddlTipoContin.Enabled = False
        Me.ddlTipoAte.Enabled = False
        Me.ddlTramite.Enabled = False
        Me.ddlProrroga.Enabled = False
        Me.txtNumIdenMedico.Enabled = False
        Me.txtNomMedico.Enabled = False
        Me.txtRMMedico.Enabled = False
        Me.txtNumTelMedico.Enabled = False
        Me.txtNumIncEps.Enabled = False
        Me.txtNumDocEnt.Enabled = False
        Me.txtObservacion.Enabled = False
        Me.txtValIncap.Enabled = False
        Me.lblFecRadEps.Enabled = False
        Me.checkIncapacidad.Enabled = False
        Me.checkHisClinica.Enabled = False
        Me.checkFotocCedula.Enabled = False
        Me.checkCerRecNacido.Enabled = False
        Me.checkRegCivNacido.Enabled = False
        Me.checkOtros.Enabled = False
        Me.txtFecRadEps.Enabled = False
        Me.lblCausalDevol.Visible = False
        Me.ddlCausalDevol.Visible = False
        Me.lblObservacionesUno.Visible = False
        Me.txtObservacionesUno.Visible = False
        Me.errorCausalDevol.Visible = False
        Me.errorObservacionesUno.Visible = False
        Me.lblCausalRechazo.Visible = False
        Me.ddlCausalRechazo.Visible = False
        Me.lblOservacionesDos.Visible = False
        Me.txtOservacionesDos.Visible = False
        Me.errorCausalRechazo.Visible = False
        Me.errorOservacionesDos.Visible = False
        Me.lblNumDiasRec.Visible = False
        Me.txtNumDiasRec.Visible = False
        Me.lblValorAprobado.Visible = False
        Me.txtValorAprobado.Visible = False
        Me.lblNumAutPago.Visible = False
        Me.txtNumAutPago.Visible = False
        Me.lblFechaCobro.Visible = False
        Me.txtFechaCobro.Visible = False
        Me.lblObservacionesTres.Visible = False
        Me.txtObservacionesTres.Visible = False
        Me.errorNumDiasRec.Visible = False
        Me.errorValorAprobado.Visible = False
        Me.errorNumAutPago.Visible = False
        Me.errorFechaCobro.Visible = False
        Me.errorObservacionesTres.Visible = False
    End Sub
    Private Sub cargarTramite()
        Try
            bloquearCampos()
            Me.txtFecRadEps.Enabled = True
            Me.txtNumIncEps.Enabled = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarDevuelta()
        Try
            bloquearCampos()
            Me.lblCausalDevol.Visible = True
            Me.ddlCausalDevol.Visible = True
            Me.lblObservacionesUno.Visible = True
            Me.txtObservacionesUno.Visible = True
            Me.errorCausalDevol.Visible = True
            Me.errorObservacionesUno.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarRechazo()
        Try
            bloquearCampos()
            Me.lblCausalRechazo.Visible = True
            Me.ddlCausalRechazo.Visible = True
            Me.lblOservacionesDos.Visible = True
            Me.txtOservacionesDos.Visible = True
            Me.errorCausalRechazo.Visible = True
            Me.errorOservacionesDos.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarAutorizaPago()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.errorNumDiasRec.Visible = True
            Me.errorValorAprobado.Visible = True
            Me.errorNumAutPago.Visible = True
            Me.errorFechaCobro.Visible = True
            Me.errorObservacionesTres.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarAutorizaSinPago()
        Try
            bloquearCampos()
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.errorObservacionesTres.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoPago()
        Try
            bloquearCampos()
            grdConfi.Columns(9).Visible = False
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.txtNumDiasRec.Enabled = True
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.txtValorAprobado.Enabled = True
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.txtNumAutPago.Enabled = True
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.txtFechaCobro.Enabled = True
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.txtObservacionesTres.Enabled = True
            Me.lblNumComproPago.Visible = True
            Me.txtNumComproPago.Visible = True
            Me.lblFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoPagoTotal()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = False
            Me.txtNumDiasRec.Visible = False
            Me.lblValorAprobado.Visible = False
            Me.txtValorAprobado.Visible = False
            Me.lblNumAutPago.Visible = False
            Me.txtNumAutPago.Visible = False
            Me.lblFechaCobro.Visible = False
            Me.txtFechaCobro.Visible = False
            Me.lblObservacionesTres.Visible = False
            Me.txtObservacionesTres.Visible = False
            Me.lblNumComproPago.Visible = False
            Me.txtNumComproPago.Visible = False
            Me.lblFechaPagoLis.Visible = False
            Me.txtFechaPagoLis.Visible = False
            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = False
            Me.btnRegisNuevo.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoReenviadas()
        Try
            bloquearCampos()
            Me.lblCausalDevol.Visible = True
            Me.ddlCausalDevol.Visible = True
            Me.lblObservacionesUno.Visible = True
            Me.txtObservacionesUno.Visible = True
            Me.errorCausalDevol.Visible = True
            Me.errorObservacionesUno.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
            sql = " SELECT CAUDEV,OBSERV FROM " & database & "..RTAEPS " &
                    " WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
            ds = cls.CrearDS(sql)
            Me.txtObservacionesUno.Text = ds.Tables(0).Rows(0)("OBSERV")
            sql = "SELECT DESDEV FROM " & database & "..TIPOSDEV ORDER BY " &
                    " CASE WHEN CODDEV = " & ds.Tables(0).Rows(0)("CAUDEV") & " THEN 0 ELSE 1 END, DESDEV "
            ds = cls.CrearDS(sql)
            Me.ddlCausalDevol.DataSource = ds
            Me.ddlCausalDevol.DataTextField = "DESDEV"
            Me.ddlCausalDevol.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarlistadoIncapTotales()
        Try
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarlistadoRepetidas()
        Try
            Dim numRadicado As String
            Dim nitEmpresa As String
            Dim numIdentificacion As String
            Dim nombre As String
            Dim fecFF As Date
            Dim fecRecEmp As Date
            Dim fecInicia As Date
            Dim fecFinal As Date
            Dim diasIncapacidad As String
            Dim fecCausacion As Date
            Dim diagnostico As String
            Dim eps As String
            Dim afp As String
            Dim arl As String
            Dim origenEnfermedad As String
            Dim tipoContingencia As String
            Dim tipoAtencion As String
            Dim tramite As String
            Dim prorroga As String
            Dim numIdentiMedico As String
            Dim nombreMedico As String
            Dim rmMedico As String
            Dim telMedico As String
            Dim numIncapEps As String
            Dim observaciones As String
            Dim valorIncap As String
            Dim numDocumentos As String
            Dim estadoIncapacidad As String
            sql = "SELECT *" &
                " FROM " & database & "..RADICACIONES_REPETIDAS " &
                " WHERE NIT = '" & Session("nit") & "' AND " &
                " NO_RADICACION = '" & Session("numRadicado") & "'"
            ds = cls.CrearDS(sql)
            numRadicado = ds.Tables(0).Rows(0).Item("NO_RADICACION")
            nitEmpresa = ds.Tables(0).Rows(0).Item("NIT")
            numIdentificacion = ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION")
            fecFF = CDate(ds.Tables(0).Rows(0).Item("FECHA_RECEPCION"))
            fecRecEmp = CDate(ds.Tables(0).Rows(0).Item("FECRECEMP"))
            fecInicia = CDate(ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD"))
            fecFinal = CDate(ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
            diasIncapacidad = ds.Tables(0).Rows(0).Item("DIAS_INCAPACIDAD")
            fecCausacion = CDate(ds.Tables(0).Rows(0).Item("FECCAU"))
            diagnostico = ds.Tables(0).Rows(0).Item("DIAGNOSTICO")
            origenEnfermedad = ds.Tables(0).Rows(0).Item("ORIGEN_ENFERMEDAD")
            tipoContingencia = ds.Tables(0).Rows(0).Item("TIPO_CONTINGENCIA")
            tipoAtencion = ds.Tables(0).Rows(0).Item("TIPO_ATENCION")
            tramite = ds.Tables(0).Rows(0).Item("TRAMITE")
            prorroga = ds.Tables(0).Rows(0).Item("PRORGA")
            numIdentiMedico = ds.Tables(0).Rows(0).Item("TXTMEDNUMIDE")
            nombreMedico = ds.Tables(0).Rows(0).Item("TXTMEDNOM")
            rmMedico = ds.Tables(0).Rows(0).Item("TXTMEDRM")
            telMedico = ds.Tables(0).Rows(0).Item("TXTMEDTELCTO")
            numIncapEps = ds.Tables(0).Rows(0).Item("TXTNUMINCEPS")
            observaciones = ds.Tables(0).Rows(0).Item("OBSERV")
            valorIncap = ds.Tables(0).Rows(0).Item("VALINC").ToString()
            numDocumentos = ds.Tables(0).Rows(0).Item("TOTAL_DOCUMENTOS_ENTREGADOS").ToString()
            estadoIncapacidad = ds.Tables(0).Rows(0).Item("ESTADO_INCAPACIDAD").ToString()
            sql = "SELECT APELLIDOS_NOMBRES,CODEPS,CODAFP,CODARL FROM " & database & "..EMPLEADO " &
                " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                nombre = ds.Tables(0).Rows(0).Item("APELLIDOS_NOMBRES")
                eps = ds.Tables(0).Rows(0).Item("CODEPS")
                afp = ds.Tables(0).Rows(0).Item("CODAFP")
                arl = ds.Tables(0).Rows(0).Item("CODARL")
            Else
                nombre = "EMPLEADO NO REGISTRADO"
                eps = "99"
                afp = "99"
                arl = "99"
            End If
            sql = "SELECT NOMBRE_EPS FROM " & database & "..EPSS " &
                " WHERE EPS ='" & eps & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                eps = ds.Tables(0).Rows(0).Item("NOMBRE_EPS").ToString
            End If
            sql = "SELECT NOMBRE_AFP FROM " & database & "..AFPS " &
                " WHERE AFP ='" & afp & "'"
            ds = cls.CrearDS(sql)
            afp = ds.Tables(0).Rows(0).Item("NOMBRE_AFP").ToString
            sql = "SELECT NOMBRE_ARL FROM " & database & "..ARLS " &
                " WHERE ARL ='" & arl & "'"
            ds = cls.CrearDS(sql)
            arl = ds.Tables(0).Rows(0).Item("NOMBRE_ARL").ToString
            sql = "SELECT DIADES FROM " & database & "..DIAGNOSTICOS" &
                            " WHERE DIAGNOSTICO = '" & diagnostico & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                diagnostico = ds.Tables(0).Rows(0)("DIADES").ToString()
            Else
                diagnostico = "9999-Nombre Diagnostico no legible"
            End If
            sql = "SELECT DESCRIPCION_ORIGEN_ENFERMEDAD FROM " & database & "..ORIGEN_ENFERMEDADES " &
                    " WHERE ORIGEN_ENFERMEDAD = '" & origenEnfermedad & "'"
            ds = cls.CrearDS(sql)
            origenEnfermedad = ds.Tables(0).Rows(0)("DESCRIPCION_ORIGEN_ENFERMEDAD").ToString()
            sql = "SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM " & database & "..TIPOS_CONTINGENCIAS " &
                    " WHERE TIPO_CONTINGENCIA = '" & tipoContingencia & "'"
            ds = cls.CrearDS(sql)
            tipoContingencia = ds.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
            sql = "SELECT DESCRIPCION_TIPO_ATENCION FROM " & database & "..TIPOS_ATENCION" &
                    " WHERE TIPO_ATENCION = '" & tipoAtencion & "'"
            ds = cls.CrearDS(sql)
            tipoAtencion = ds.Tables(0).Rows(0)("DESCRIPCION_TIPO_ATENCION").ToString()
            sql = "SELECT DESCRIPCION_TRAMITE FROM " & database & "..TRAMITES" &
                    " WHERE TRAMITE = '" & tramite & "'"
            ds = cls.CrearDS(sql)
            tramite = ds.Tables(0).Rows(0)("DESCRIPCION_TRAMITE").ToString()
            Me.txtNumRadicado.Text = numRadicado
            Me.txtNit.Text = nitEmpresa
            Me.txtNumIdentificacion.Text = numIdentificacion
            Me.txtNombre.Text = nombre
            Me.txtFecFF.Text = fecFF.ToString("yyyy-MM-dd")
            Me.txtFecRecEmp.Text = fecRecEmp.ToString("yyyy-MM-dd")
            Me.txtFecInicia.Text = fecInicia.ToString("yyyy-MM-dd")
            Me.txtFecFinal.Text = fecFinal.ToString("yyyy-MM-dd")
            Me.txtDiasInc.Text = diasIncapacidad
            Me.txtFecCausacion.Text = fecCausacion.ToString("yyyy-MM-dd")
            Me.ddlDiagnostico.Text = diagnostico
            Me.txtEps.Text = eps
            Me.txtAfp.Text = afp
            Me.txtArl.Text = arl
            Me.ddlOriEnfermedad.Text = origenEnfermedad
            Me.ddlTipoContin.Text = tipoContingencia
            Me.ddlTipoAte.Text = tipoAtencion
            Me.ddlTramite.Text = tramite
            Me.ddlProrroga.Text = prorroga
            Me.txtNumIdenMedico.Text = numIdentiMedico
            Me.txtNomMedico.Text = nombreMedico
            Me.txtRMMedico.Text = rmMedico
            Me.txtNumTelMedico.Text = telMedico
            Me.txtNumIncEps.Text = numIncapEps
            Me.txtNumDocEnt.Text = numDocumentos
            Me.txtObservacion.Text = observaciones
            Me.txtValIncap.Text = valorIncap
            Me.hdfNumRadicado.Value = numRadicado
            Me.hdfEstadoIncapacidad.Value = estadoIncapacidad
            Me.btnRegistrar.Text = "Registrar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarlistadoAutorizadasSinPago()
        Try
            bloquearCampos()
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.errorObservacionesTres.Visible = True
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoEliminadas()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.txtNumDiasRec.Enabled = False
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.txtValorAprobado.Enabled = False
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.txtNumAutPago.Enabled = False
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.txtFechaCobro.Enabled = False
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.txtObservacionesTres.Enabled = False
            Me.lblNumComproPago.Visible = True
            Me.txtNumComproPago.Visible = True
            Me.txtNumComproPago.Enabled = False
            Me.lblFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Enabled = False
            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = False
            Me.btnRegisNuevo.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarParaEliminar()
        Try
            bloquearCampos()
            Me.lblNumDiasRec.Visible = True
            Me.txtNumDiasRec.Visible = True
            Me.txtNumDiasRec.Enabled = False
            Me.lblValorAprobado.Visible = True
            Me.txtValorAprobado.Visible = True
            Me.txtValorAprobado.Enabled = False
            Me.lblNumAutPago.Visible = True
            Me.txtNumAutPago.Visible = True
            Me.txtNumAutPago.Enabled = False
            Me.lblFechaCobro.Visible = True
            Me.txtFechaCobro.Visible = True
            Me.txtFechaCobro.Enabled = False
            Me.lblObservacionesTres.Visible = True
            Me.txtObservacionesTres.Visible = True
            Me.txtObservacionesTres.Enabled = False
            Me.lblNumComproPago.Visible = True
            Me.txtNumComproPago.Visible = True
            Me.txtNumComproPago.Enabled = False
            Me.lblFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Visible = True
            Me.txtFechaPagoLis.Enabled = False
            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = True
            Me.btnRegisNuevo.Visible = False
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarListadoRechazadas()
        Try
            bloquearCampos()


            Me.lblCausalRechazo.Visible = True
            Me.ddlCausalRechazo.Visible = True
            Me.lblOservacionesDos.Visible = True
            Me.txtOservacionesDos.Visible = True
            Me.lblFecRtaEpsAct.Visible = True
            Me.txtFecRtaEpsAct.Visible = True
            Me.errorCausalRechazo.Visible = True
            Me.errorOservacionesDos.Visible = True
            Me.errorFecRtaEpsAct.Visible = True


            Me.btnRegistrar.Visible = False
            Me.btnEliminar.Visible = False
            Me.btnRegresar.Visible = True


            Me.ddlCausalRechazo.Enabled = True
            Me.txtOservacionesDos.Enabled = False
            Me.txtFecRtaEpsAct.Enabled = False

            ' --- 1. Obtener datos actuales del rechazo ---
            Dim sql1 As String = "SELECT CAUDEV, OBSERV, FECACTEST FROM " & database & "..RTAEPS " &
                             "WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
            Dim ds1 As DataSet = cls.CrearDS(sql1)

            If ds1 IsNot Nothing AndAlso ds1.Tables.Count > 0 AndAlso ds1.Tables(0).Rows.Count > 0 Then
                Dim row = ds1.Tables(0).Rows(0)
                Me.txtOservacionesDos.Text = row("OBSERV").ToString()
                Me.txtFecRtaEpsAct.Text = CDate(row("FECACTEST")).ToString("yyyy-MM-dd")

                ' --- 2. Cargar lista de causales de rechazo, ordenando con la actual primero ---
                Dim codRecActual As String = row("CAUDEV").ToString()
                Dim sql2 As String = "SELECT DESREC FROM " & database & "..TIPOSREC " &
                                 "ORDER BY CASE WHEN CODREC = " & codRecActual & " THEN 0 ELSE 1 END, DESREC"
                Dim ds2 As DataSet = cls.CrearDS(sql2)

                Me.ddlCausalRechazo.DataSource = ds2
                Me.ddlCausalRechazo.DataTextField = "DESREC"
                Me.ddlCausalRechazo.DataBind()
            Else
                Throw New Exception("No se encontraron datos para el número de radicado.")
            End If

            Dim emailUsuario As String = Session("Email").ToString()
            Dim sql3 As String = "SELECT IDPERFIL FROM " & database & "..USUARIOS WHERE EMAIL = '" & emailUsuario & "'"
            Dim ds3 As DataSet = cls.CrearDS(sql3)

            If ds3 IsNot Nothing AndAlso ds3.Tables.Count > 0 AndAlso ds3.Tables(0).Rows.Count > 0 Then
                Dim Idperfil As String = ds3.Tables(0).Rows(0)("IDPERFIL").ToString()
                Me.btnActualizar.Visible = (Idperfil = "1")
            Else
                Me.btnActualizar.Visible = False
            End If

        Catch ex As Exception
            reportarError("Error en cargarListadoRechazadas: " & ex.Message)
        End Try
    End Sub


    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnActualizar.Click
        Try
            Dim Caudal As String = Me.ddlCausalRechazo.SelectedValue


            Dim sql As String = "SELECT CODREC FROM " & database & "..TIPOSREC WHERE DESREC = '" & Caudal & "'"
            Dim ds As DataSet = cls.CrearDS(sql)

            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                Throw New Exception("No se encontró CODREC para la descripción '" & Caudal & "'.")
            End If

            Dim Desrec As String = ds.Tables(0).Rows(0)("CODREC").ToString()

            sql = "UPDATE " & database & "..RTAEPS SET CAUDEV = '" & Desrec & "' WHERE NUMRAD = '" & Me.hdfNumRad.Value.Trim() & "'"
            cls.CrearDS(sql)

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
    Private Sub ocultarMensajes()
        Try
            Me.lblError.Text = ""
            Me.lblError.Visible = False
            Me.imgError.Visible = False
            Me.lblAdvertencia.Text = ""
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
            Me.lblExito.Text = ""
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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
    Private Sub reportarErrorDos(ByVal pi_sError As String)
        Try
            Me.lblErrorDos.Text = pi_sError
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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
    Private Sub inicializarErrorDos()
        Try
            Me.lblErrorDos.Visible = False
            Me.imgErrorDos.Visible = False
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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
    Private Sub reportarAdvertenciaDos(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertenciaDos.Text = pi_sMensaje
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
        Catch ex As Exception
            Me.lblAdvertenciaDos.Text = ex.Message
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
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
    Private Sub inicializarAdvertenciaDos()
        Try
            Me.lblAdvertenciaDos.Visible = False
            Me.imgAdvertenciaDos.Visible = False
        Catch ex As Exception
            Me.lblAdvertenciaDos.Text = ex.Message
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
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
    Private Sub reportarExitoDos(ByVal pi_sMensaje As String)
        Try
            Me.lblExitoDos.Text = pi_sMensaje
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
        Catch ex As Exception
            Me.lblExitoDos.Text = ex.Message
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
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
    Private Sub inicializarExitoDos()
        Try
            Me.lblExitoDos.Visible = False
            Me.imgExitoDos.Visible = False
        Catch ex As Exception
            Me.lblExitoDos.Text = ex.Message
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
        End Try
    End Sub
#End Region
End Class