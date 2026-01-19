Imports System.Data.SqlClient

Public Class ListadoCargaPagos
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargarListado()
                CargarEstado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptar.Click
        Try
            Dim id As String = Me.hdfId.Value
            Dim nit As String = Me.hdfNit.Value
            Dim noRadicacion As String = Me.hdfNumRadicado.Value
            Dim identificacion As String = Me.hdfNumIdentificacion.Value
            Dim fecInicio As String = Me.hdfFecInicio.Value
            sql = "DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                "WHERE ID = '" & id & "' AND " &
                "NIT = '" & nit & "' AND " &
                "USUARIO_CARGA = '" & Session("usuario") & "' "
            cls.CrearDS(sql)
            cargarListado()
            If identificacion.Trim() <> "" Then
                reportarExito("Se borro correctamente el pago de " & identificacion & " con fecha inicial " & fecInicio)
            Else
                reportarExito("Se borro correctamente el pago.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
        Me.myModal.Style("display") = "none"
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        Me.myModal.Style("display") = "none"
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT * " &
                " FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarEstado()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT ESTADO_CARGA FROM PAGOS_RESULTADO_CARGA GROUP BY ESTADO_CARGA ORDER BY COUNT(*) DESC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEstado.DataSource = reader
                ddlEstado.DataTextField = "ESTADO_CARGA"
                ddlEstado.DataValueField = "ESTADO_CARGA"
                ddlEstado.DataBind()
                reader.Close()
            End Using
            ddlEstado.Items.Insert(0, New ListItem("--Seleccionar ESTADO--", ""))
        Catch ex As Exception
            reportarError("Error al cargar ESTADO: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            queryInicio = "SELECT * FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            queryInicioBase = "SELECT * FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_INICIO = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.ddlEstado.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " ESTADO_CARGA = '" & Me.ddlEstado.Text.Trim() & "' "
            End If
            ds = cls.CrearDS(queryInicio)
            If queryInicio = queryInicioBase Then
                ds = cls.CrearDS(queryInicioBase)
            End If
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearIncapacidad_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text
            If estadoCarga = "No existe incap" Then
                Response.Redirect("~/RegistrarIncapacidades.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Dim identificacion As String = filaSeleccionar.Cells(3).Text.Trim()
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text.Trim()
            Dim nit As String = filaSeleccionar.Cells(1).Text.Trim()
            Dim fechaInicio As DateTime
            Dim fechaFin As DateTime
            Dim fechaCobro As DateTime
            Dim fechaPago As DateTime
            If estadoCarga <> "Ok" Then
                Exit Sub
            End If
            If Not DateTime.TryParse(filaSeleccionar.Cells(4).Text.ToString(), fechaInicio) Then
                reportarError("No se logró convertir la fecha de inicio: " & filaSeleccionar.Cells(4).Text)
                Exit Sub
            End If
            If Not DateTime.TryParse(filaSeleccionar.Cells(5).Text.ToString(), fechaFin) Then
                reportarError("No se logró convertir la fecha final: " & filaSeleccionar.Cells(5).Text)
                Exit Sub
            End If
            If Not DateTime.TryParse(filaSeleccionar.Cells(8).Text.ToString(), fechaCobro) Then
                reportarError("No se logró convertir la fecha de cobro: " & filaSeleccionar.Cells(8).Text)
                Exit Sub
            End If
            If Not DateTime.TryParse(filaSeleccionar.Cells(10).Text.ToString(), fechaPago) Then
                reportarError("No se logró convertir la fecha pago: " & filaSeleccionar.Cells(10).Text)
                Exit Sub
            End If
            Dim numDiasReconocidos As Integer = 0
            Dim valorPagado As Decimal = 0
            If Not Integer.TryParse(filaSeleccionar.Cells(6).Text.ToString().Trim(), numDiasReconocidos) Then
                reportarError("No se logró convertir el número de días reconocidos")
                Exit Sub
            End If

            If Not Decimal.TryParse(filaSeleccionar.Cells(9).Text.ToString().Trim(), valorPagado) Then
                reportarError("No se logró convertir el valor pagado")
                Exit Sub
            End If
            Dim numAutorizacion As String = filaSeleccionar.Cells(7).Text.ToString().Trim()
            Dim observaciones As String = filaSeleccionar.Cells(11).Text.ToString().Trim()
            Dim numComprobante As String = filaSeleccionar.Cells(12).Text.ToString().Trim()
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@Id", id))
            parametros.Add(New SqlParameter("@Identificacion", identificacion))
            parametros.Add(New SqlParameter("@Nit", nit))
            parametros.Add(New SqlParameter("@FechaInicio", fechaInicio))
            parametros.Add(New SqlParameter("@FechaFin", fechaFin))
            parametros.Add(New SqlParameter("@FechaCobro", fechaCobro))
            parametros.Add(New SqlParameter("@FechaPago", fechaPago))
            parametros.Add(New SqlParameter("@NumDiasReconocidos", numDiasReconocidos))
            parametros.Add(New SqlParameter("@NumAutorizacion", numAutorizacion))
            parametros.Add(New SqlParameter("@ValorPagado", valorPagado))
            parametros.Add(New SqlParameter("@Observaciones", observaciones))
            parametros.Add(New SqlParameter("@NumComprobante", numComprobante))
            parametros.Add(New SqlParameter("@Usuario", Session("usuario").ToString()))
            Dim paramMensaje As New SqlParameter("@Mensaje", SqlDbType.VarChar, 500)
            paramMensaje.Direction = ParameterDirection.Output
            parametros.Add(paramMensaje)
            Dim paramExito As New SqlParameter("@Exito", SqlDbType.Bit)
            paramExito.Direction = ParameterDirection.Output
            parametros.Add(paramExito)
            cls.EjecutarSP("sp_CargarPagoIncapacidad", parametros)
            Dim mensaje As String = If(paramMensaje.Value IsNot DBNull.Value, paramMensaje.Value.ToString(), "")
            Dim exito As Boolean = If(paramExito.Value IsNot DBNull.Value, Convert.ToBoolean(paramExito.Value), False)
            If exito Then
                vertificarCorrecciones()
                cargarListado()
                reportarExito(mensaje)
            Else
                reportarError(mensaje)
            End If

        Catch ex As SqlException
            reportarError("Error de base de datos: " & ex.Message)
        Catch ex As Exception
            reportarError("Error al cargar el pago: " & ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCorregirFechas_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Dim noRadicado As String = filaSeleccionar.Cells(2).Text
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text
            If estadoCarga <> "Ok" Then
                Session("noRadicado") = noRadicado
                Session("id") = id
                Response.Redirect("~/RegistrarCorrecCargaPagos.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttEliminar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim identificacion As String = filaSeleccionar.Cells(3).Text
            Dim fecInicio As String = filaSeleccionar.Cells(4).Text
            Me.myModal.Style("display") = "block"
            Me.tituloModal.InnerText = "Eliminar pago"
            Me.textoContenModal.InnerText = "¿Desea borrar el pago de " & identificacion & " con fecha inicial " & fecInicio & " ?"
            Me.hdfId.Value = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Me.hdfNumRadicado.Value = filaSeleccionar.Cells(2).Text
            Me.hdfNumIdentificacion.Value = filaSeleccionar.Cells(3).Text
            Me.hdfFecInicio.Value = filaSeleccionar.Cells(4).Text
            Me.hdfNit.Value = filaSeleccionar.Cells(1).Text
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            sql = "SELECT COUNT(*) AS Cargados " &
              "FROM " & database & "..PAGOS_RESULTADO_CARGA " &
              "WHERE USUARIO_CARGA = '" & Session("usuario") & "' AND ESTADO_CARGA='Ok'"
            ds = cls.CrearDS(sql)
            Dim cargados As Integer = ds.Tables(0).Rows(0)("Cargados")
            If cargados = 0 Then
                reportarAdvertencia("No hay pagos en estado 'Ok' para cargar")
                Exit Sub
            End If
            sql = "SELECT * " &
              "FROM " & database & "..PAGOS_RESULTADO_CARGA " &
              "WHERE USUARIO_CARGA = '" & Session("usuario") & "' AND ESTADO_CARGA='Ok'"
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            Dim exitosos As Integer = 0
            Dim errores As Integer = 0
            Dim mensajesError As New List(Of String)
            For Each row As DataRow In dataTable.Rows
                Try
                    Dim fechaInicio As DateTime
                    Dim fechaFin As DateTime
                    Dim fechaCobro As DateTime
                    Dim fechaPago As DateTime
                    If Not DateTime.TryParse(row("FECHA_INICIO").ToString(), fechaInicio) Then
                        mensajesError.Add("Error en fecha inicio para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not DateTime.TryParse(row("FECHA_FIN").ToString(), fechaFin) Then
                        mensajesError.Add("Error en fecha fin para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not DateTime.TryParse(row("FECHA_COBRO").ToString(), fechaCobro) Then
                        mensajesError.Add("Error en fecha cobro para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not DateTime.TryParse(row("FECHA_PAGO").ToString(), fechaPago) Then
                        mensajesError.Add("Error en fecha pago para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    Dim numDiasReconocidos As Integer = 0
                    Dim valorPagado As Decimal = 0
                    If Not Integer.TryParse(row("DIAS_RECONOCIDOS").ToString().Trim(), numDiasReconocidos) Then
                        mensajesError.Add("Error en días reconocidos para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    If Not Decimal.TryParse(row("VALOR_PAGADO").ToString().Trim(), valorPagado) Then
                        mensajesError.Add("Error en valor pagado para ID " & row("ID").ToString())
                        errores += 1
                        Continue For
                    End If
                    Dim parametros As New List(Of SqlParameter)()
                    parametros.Add(New SqlParameter("@Id", row("ID").ToString()))
                    parametros.Add(New SqlParameter("@Identificacion", row("NUMERO_IDENTIFICACION").ToString().Trim()))
                    parametros.Add(New SqlParameter("@Nit", row("NIT").ToString().Trim()))
                    parametros.Add(New SqlParameter("@FechaInicio", fechaInicio))
                    parametros.Add(New SqlParameter("@FechaFin", fechaFin))
                    parametros.Add(New SqlParameter("@FechaCobro", fechaCobro))
                    parametros.Add(New SqlParameter("@FechaPago", fechaPago))
                    parametros.Add(New SqlParameter("@NumDiasReconocidos", numDiasReconocidos))
                    parametros.Add(New SqlParameter("@NumAutorizacion", row("NO_AUTORIZADOR").ToString().Trim()))
                    parametros.Add(New SqlParameter("@ValorPagado", valorPagado))
                    parametros.Add(New SqlParameter("@Observaciones", row("OBSERVACION_EPS_ARL").ToString().Trim()))
                    parametros.Add(New SqlParameter("@NumComprobante", row("RC_NO_COMPROBANTE_PAGO").ToString().Trim()))
                    parametros.Add(New SqlParameter("@Usuario", Session("usuario").ToString()))
                    Dim paramMensaje As New SqlParameter("@Mensaje", SqlDbType.VarChar, 500)
                    paramMensaje.Direction = ParameterDirection.Output
                    parametros.Add(paramMensaje)
                    Dim paramExito As New SqlParameter("@Exito", SqlDbType.Bit)
                    paramExito.Direction = ParameterDirection.Output
                    parametros.Add(paramExito)
                    cls.EjecutarSP("sp_CargarPagoIncapacidad", parametros)
                    Dim exito As Boolean = If(paramExito.Value IsNot DBNull.Value,
                                          Convert.ToBoolean(paramExito.Value), False)
                    If exito Then
                        exitosos += 1
                    Else
                        Dim mensaje As String = If(paramMensaje.Value IsNot DBNull.Value,
                                               paramMensaje.Value.ToString(), "Error desconocido")
                        mensajesError.Add("ID " & row("ID").ToString() & ": " & mensaje)
                        errores += 1
                    End If
                Catch ex As Exception
                    mensajesError.Add("ID " & row("ID").ToString() & ": " & ex.Message)
                    errores += 1
                End Try
            Next
            vertificarCorrecciones()
            cargarListado()
            If exitosos > 0 And errores = 0 Then
                reportarExito("Se cargaron exitosamente " & exitosos & " pago(s)")
            ElseIf exitosos > 0 And errores > 0 Then
                reportarAdvertencia("Se cargaron " & exitosos & " pago(s) exitosamente. " &
                              errores & " pago(s) con errores. Revisar log para detalles.")
                For Each msgError As String In mensajesError
                    Debug.WriteLine(msgError)
                Next
            Else
                reportarError("No se pudo cargar ningún pago. Errores: " & String.Join("; ", mensajesError))
            End If

        Catch ex As Exception
            reportarError("Error general al cargar pagos: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnActualizar.Click
        vertificarCorrecciones()
        cargarListado()
    End Sub
    Private Sub vertificarCorrecciones()
        Try
            sql = "SELECT * " &
                " FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            For Each row As DataRow In dataTable.Rows
                Dim id As String = row("ID").ToString()
                Dim numRadicacion As String = row("NO_RADICACION").ToString()
                Dim numIdentificacion As String = row("NUMERO_IDENTIFICACION").ToString()
                Dim nit As String = row("NIT").ToString()
                Dim fechaInicio As String = CDate(row("FECHA_INICIO").ToString()).ToString("yyyy-MM-dd")
                Dim fechaFinal As String = CDate(row("FECHA_FIN").ToString()).ToString("yyyy-MM-dd")
                Dim estadoCargaInicial As String = row("ESTADO_CARGA").ToString()
                Dim estadoCarga As String = row("ESTADO_CARGA").ToString()
                If estadoCargaInicial = "Ok" Then
                ElseIf estadoCargaInicial = "LMA SIN VL" Then
                    sql = " SELECT VALINC FROM " & database & "..RADICACIONES " &
                        " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " & " FECHA_INICIO_INCAPACIDAD = '" &
                        fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows(0)("VALINC").ToString() = "0" Or ds.Tables(0).Rows(0)("VALINC").ToString() = "1" Then
                    Else
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Estado no admitido" Then
                    sql = " SELECT ESTADO_INCAPACIDAD FROM " & database & "..RADICACIONES " &
                        " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " & " FECHA_INICIO_INCAPACIDAD = '" &
                        fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "2" Or ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "11" Or ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "12" Then
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Existe en tabla" Then
                    sql = " DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                        " WHERE ESTADO_CARGA IN ('Existe en tabla') AND " &
                        " USUARIO_CARGA = '" & Session("usuario") & "' AND " &
                        " NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                        " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                        " FECHA_INICIO = '" & fechaInicio & "' AND " &
                        " FECHA_FIN = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)
                ElseIf estadoCargaInicial = "No existe incap" Then
                    sql = " SELECT * FROM " & database & "..RADICACIONES " &
                        " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " & " FECHA_INICIO_INCAPACIDAD = '" &
                        fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count > 0 Then
                        numRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                        estadoCarga = "Ok"
                        sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                          "NO_RADICACION = '" & numRadicacion.Trim() & "' " &
                          "WHERE  NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                          "FECHA_INICIO = '" & fechaInicio & "' AND " &
                          "FECHA_FIN = '" & fechaFinal & "' AND " &
                          "USUARIO_CARGA = '" & Session("usuario") & "' "
                        cls.Ejecutar(sql)
                    End If
                End If
                If estadoCarga <> estadoCargaInicial Then
                    sql = " UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                      " ESTADO_CARGA = '" & estadoCarga.Trim() & "'" &
                      " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                      " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                      " FECHA_INICIO = '" & fechaInicio & "' AND " &
                      " FECHA_FIN = '" & fechaFinal & "' "
                    cls.Ejecutar(sql)
                End If
            Next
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
End Class