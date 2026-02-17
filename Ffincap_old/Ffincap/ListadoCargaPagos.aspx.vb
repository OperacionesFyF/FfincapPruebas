Imports System.Data.SqlClient
Imports System.IO
Imports Microsoft.Reporting.WebForms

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
                CargarNI()
                CargarEntidad()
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
    Private Sub CargarNI()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT DISTINCT E.EMPRESA " &
                               "FROM " & database & "..EMPRESAS E " &
                               "INNER JOIN " & database & "..PAGOS_RESULTADO_CARGA P ON E.NIT = P.NIT " &
                               "WHERE P.USUARIO_CARGA = '" & Session("usuario") & "' " &
                               "ORDER BY E.EMPRESA"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"
                ddlEMPRESA.DataValueField = "EMPRESA"
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("--Seleccionar Empresa--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT 
                    P.ID,
                    P.NIT,
                    P.NO_RADICACION,
                    P.NUMERO_IDENTIFICACION,
                    P.FECHA_INICIO,
                    P.FECHA_FIN,
                    P.DIAS_RECONOCIDOS,
                    P.NO_AUTORIZADOR,
                    P.VALOR_PAGADO,
                    P.FECHA_PAGO,
                    P.OBSERVACION_EPS_ARL,
                    P.RC_NO_COMPROBANTE_PAGO,
                    P.ESTADO_CARGA,
                    R.ORIGEN_ENFERMEDAD,
                    R.ESTADO_INCAPACIDAD " &
                " FROM " & database & "..PAGOS_RESULTADO_CARGA   P " &
                " LEFT JOIN RADICACIONES R  ON  P.NO_RADICACION= R.NO_RADICACION "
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
            reportarError("Error al cargar ESTADO " & ex.Message)
        End Try
    End Sub
    Private Sub CargarEntidad()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT OBSERVACION_EPS_ARL FROM PAGOS_RESULTADO_CARGA GROUP BY OBSERVACION_EPS_ARL ORDER BY COUNT(*) DESC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlentidad.DataSource = reader
                ddlentidad.DataTextField = "OBSERVACION_EPS_ARL"
                ddlentidad.DataValueField = "OBSERVACION_EPS_ARL"
                ddlentidad.DataBind()
                reader.Close()
            End Using
            ddlentidad.Items.Insert(0, New ListItem("--Seleccionar Entidad--", ""))
        Catch ex As Exception
            reportarError("Error al cargar EntidadO: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim nitEmpresa As String = ""
            If Me.ddlEMPRESA.SelectedValue.Trim() <> "" Then
                Dim queryNit As String = "SELECT NIT FROM " & database & "..EMPRESAS WHERE EMPRESA = '" & Me.ddlEMPRESA.SelectedValue.Trim() & "' "
                Dim dsNit As DataSet = cls.CrearDS(queryNit)
                If dsNit.Tables(0).Rows.Count > 0 Then
                    nitEmpresa = dsNit.Tables(0).Rows(0)("NIT").ToString().Trim()
                End If
            End If
            queryInicio = "SELECT 
                P.ID,
                P.NIT,
                P.NO_RADICACION,
                P.NUMERO_IDENTIFICACION,
                P.FECHA_INICIO,
                P.FECHA_FIN,
                P.DIAS_RECONOCIDOS,
                P.NO_AUTORIZADOR,
                P.VALOR_PAGADO,
                P.FECHA_PAGO,
                P.OBSERVACION_EPS_ARL,
                P.RC_NO_COMPROBANTE_PAGO,
                P.ESTADO_CARGA,
                R.ORIGEN_ENFERMEDAD,
                R.ESTADO_INCAPACIDAD 
            FROM " & database & "..PAGOS_RESULTADO_CARGA P 
            LEFT JOIN " & database & "..RADICACIONES R 
                ON P.NO_RADICACION = R.NO_RADICACION 
                AND P.NIT = R.NIT
                AND P.NUMERO_IDENTIFICACION = R.NUMERO_IDENTIFICACION
            WHERE 1=1 "
            queryInicioBase = queryInicio
            If nitEmpresa <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.NIT = '" & nitEmpresa & "' "
            End If
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If

            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.FECHA_INICIO = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.ddlEstado.SelectedValue.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.ESTADO_CARGA = '" & Me.ddlEstado.SelectedValue.Trim() & "' "
            End If
            If Me.ddlentidad.SelectedValue.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " P.OBSERVACION_EPS_ARL = '" & Me.ddlentidad.SelectedValue.Trim() & "' "
            End If
            ds = cls.CrearDS(queryInicio)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCambiarNit_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text
            Dim Nit As String = filaSeleccionar.Cells(1).Text
            Dim noRadicacion As String = filaSeleccionar.Cells(2).Text
            If estadoCarga = "Nit diferente" Then
                sql = $"UPDATE {database}..RADICACIONES " &
              $"SET NIT = '{Nit}' " &
              $"WHERE NO_RADICACION = '{noRadicacion}' "
                cls.Ejecutar(sql)
                reportarExito("Se actualizó el nit para la incacidad: " & noRadicacion)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearIncapacidad_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(14).Text
            If estadoCarga = "No existe incap" Or estadoCarga = "Doble Pago" Then
                Response.Redirect("~/RegistrarIncapacidades.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function obtenerFilaEstado(sender As Object, ByRef fila As GridViewRow, ByRef estado As String) As Boolean
        Dim boton As ImageButton = CType(sender, ImageButton)
        Dim celda As TableCell = boton.Parent
        fila = CType(celda.Parent, GridViewRow)
        estado = fila.Cells(14).Text
        Return True
    End Function
    Protected Sub imgbttCargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim fila As GridViewRow = Nothing
            Dim estado As String = ""
            If Not obtenerFilaEstado(sender, fila, estado) Then
                reportarError("No se pudo obtener la fila")
                Exit Sub
            End If
            Dim numRadicacion As String = fila.Cells(2).Text
            sql = $"SELECT ESTADO_INCAPACIDAD 
                FROM {database}..RADICACIONES 
                WHERE NO_RADICACION = '{numRadicacion}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró la radicación")
                myModal.Style("display") = "none"
                Exit Sub
            End If
            Dim ESTADO_INCAPACIDAD As String = ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString()
            Me.hdfAccionModal.Value = "ACTUALIZAR"
            If estado = "Fechas diferentes" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Fechas diferentes"
                textoContenModal.InnerText = $"¿Desea conservar las fechas de la incapacidad {numRadicacion}?"
                hdfNumRadicado.Value = numRadicacion
                Exit Sub
            End If
            If estado = "Nit diferente" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Nit diferentes"
                textoContenModal.InnerText = $"¿Desea conservar el nit que tiene la incapacidad {numRadicacion}?"
                hdfNumRadicado.Value = numRadicacion
                Exit Sub
            End If
            If estado = "Estado no permitido" AndAlso ESTADO_INCAPACIDAD = "7" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Estado no permitido"
                textoContenModal.InnerText = $"¿Desea agregar un nuevo pago a la incapacidad {numRadicacion} que está en estado 7?"
                hdfNumRadicado.Value = numRadicacion
                Exit Sub
            End If
            If estado = "Doble Pago" AndAlso ESTADO_INCAPACIDAD = "7" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Doble Pago"
                textoContenModal.InnerText = $"¿Acepta este doble pago con numero de radicacion {numRadicacion} que está en estado 7?"
                hdfNumRadicado.Value = numRadicacion
                Exit Sub
            End If
            If estado = "Menores dias pagados" Then
                myModal.Style("display") = "block"
                tituloModal.InnerText = "Menores dias pagados"
                textoContenModal.InnerText = $"¿Acepta que este  pago con numero de radicacion {numRadicacion} sea menores dias pagados?"
                hdfNumRadicado.Value = numRadicacion
                Exit Sub
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCorregirFechas_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim noRadicacion As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(1).ToString()
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text
            Dim Nit As String = filaSeleccionar.Cells(1).Text
            Dim sqlBuscarNumRad As String =
            "SELECT TOP 1 NUMRAD FROM " & database & "..RADICACIONES " &
           "WHERE NO_RADICACION = '" & noRadicacion.Trim() & "'"
            Dim dsBuscar As DataSet = cls.CrearDS(sqlBuscarNumRad)
            If dsBuscar.Tables(0).Rows.Count > 0 Then
                Dim numRad As String = dsBuscar.Tables(0).Rows(0)("NUMRAD").ToString()
                Session("numRadicado") = numRad
                Session("nitSel") = Nit
                Response.Redirect("~/DetalleCargaPagos.aspx", False)
            Else
                reportarError("No se encontró la radicación en la base de datos.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub mostrarModal(titulo As String, contenido As String)
        myModal.Style("display") = "block"
        tituloModal.InnerText = titulo
        textoContenModal.InnerText = contenido
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptarModal.Click
        Try
            If Me.hdfAccionModal.Value = "ELIMINAR" Then
                Dim id As String = Me.hdfId.Value
                If String.IsNullOrEmpty(id) Then
                    reportarError("No se pudo obtener el ID del registro a eliminar")
                    myModal.Style("display") = "none"
                    Return
                End If
                Dim queryEliminar As String = "DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE ID = '" & id & "'"
                Dim resultado As Integer = cls.Ejecutar(queryEliminar)
                If resultado > 0 Then
                    reportarExito("El registro se eliminó correctamente")
                Else
                    reportarAdvertencia("No se pudo eliminar el registro")
                End If
            ElseIf Me.hdfAccionModal.Value = "ACTUALIZAR" Then
                sql = $"SELECT NIT FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarError("No se encontró la empresa")
                    myModal.Style("display") = "none"
                    Exit Sub
                End If
                Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
                sql = $"UPDATE {database}..PAGOS_RESULTADO_CARGA " &
                  $"SET ESTADO_CARGA = 'Ok' " &
                  $"WHERE NO_RADICACION = '{hdfNumRadicado.Value}' "
                cls.Ejecutar(sql)
                reportarExito("Se actualizó correctamente la incapacidad: " & hdfNumRadicado.Value)
            End If
            cargarBusqueda()
            myModal.Style("display") = "none"
            Me.hdfAccionModal.Value = ""
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        myModal.Style("display") = "none"
    End Sub
    Protected Sub imgbttEliminar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim identificacion As String = filaSeleccionar.Cells(3).Text
            Dim fecInicio As String = filaSeleccionar.Cells(4).Text
            Me.hdfAccionModal.Value = "ELIMINAR"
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
    Protected Sub btnConfirmarEliminar_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim id As String = Me.hdfId.Value

            If String.IsNullOrEmpty(id) Then
                reportarError("No se pudo obtener el ID del registro a eliminar")
                Return
            End If
            Dim queryEliminar As String = "DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE ID = '" & id & "'"
            Dim resultado As Integer = cls.Ejecutar(queryEliminar)
            If resultado > 0 Then
                reportarExito("El registro se eliminó correctamente")
                Me.myModal.Style("display") = "none"
                cargarBusqueda()
            Else
                reportarAdvertencia("No se pudo eliminar el registro")
            End If
        Catch ex As Exception
            reportarError("Error al eliminar: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            sql = "SELECT COUNT(*) AS Cargados " &
              "FROM " & database & "..PAGOS_RESULTADO_CARGA " &
              "WHERE  ESTADO_CARGA='Ok'"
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
                    parametros.Add(New SqlParameter("@NO_RADICACION", row("NO_RADICACION").ToString().Trim()))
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
                reportarError("No se pudo cargar ningún pago por que ningun nit tiene todos los registro ok . ")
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
                    " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                    " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal &
                    "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows(0)("VALINC").ToString() = "0" Or ds.Tables(0).Rows(0)("VALINC").ToString() = "1" Then
                    Else
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Estado no admitido" Then
                    sql = " SELECT * FROM " & database & "..RADICACIONES " &
                    " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                    " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal &
                    "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "2" Or
                   ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "11" Or
                   ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "12" Then
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Fechas diferentes" Or estadoCargaInicial = "Nit diferente" Then
                    sql = "SELECT ESTADO_INCAPACIDAD " &
                      "FROM " & database & "..RADICACIONES " &
                      "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' " &
                      "AND NIT = '" & nit & "' " &
                      "AND FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' " &
                      "AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' " &
                      "AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)
                    If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        estadoCarga = "Ok"
                    Else
                        estadoCarga = "Fechas diferentes"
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
                          " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                          " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows.Count > 0 Then
                        numRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                        estadoCarga = "Ok"
                        sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                             "NO_RADICACION = '" & numRadicacion.Trim() & "' " &
                              "ESTADO_CARGA = '" & estadoCarga.Trim() & "' " &
                              "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                              "FECHA_INICIO = '" & fechaInicio & "' AND " &
                              "FECHA_FIN = '" & fechaFinal & "' AND " &
                              "USUARIO_CARGA = '" & Session("usuario") & "' "
                        cls.Ejecutar(sql)
                    Else
                        sql = " SELECT * FROM " & database & "..RADICACIONES " &
                              " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                              " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' "
                        ds = cls.CrearDS(sql)

                        If ds.Tables(0).Rows.Count > 0 Then
                            numRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                            Dim nuevaFechaFin As String = CDate(ds.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD").ToString()).ToString("yyyy-MM-dd")
                            estadoCarga = "Ok"

                            sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                                  "ESTADO_CARGA = '" & estadoCarga.Trim() & "' " &
                                  "NO_RADICACION = '" & numRadicacion.Trim() & "', " &
                                  "FECHA_FIN = '" & nuevaFechaFin & "' " &
                                  "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                                  "FECHA_INICIO = '" & fechaInicio & "' AND " &
                                  "FECHA_FIN = '" & fechaFinal & "' AND " &
                                  "USUARIO_CARGA = '" & Session("usuario") & "' "
                            cls.Ejecutar(sql)
                        End If
                    End If
                End If
                If estadoCarga <> estadoCargaInicial Then
                    sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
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
    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        descargarExcelPAGOS_RESULTADO_CARGA()
    End Sub
    Private Sub descargarExcelPAGOS_RESULTADO_CARGA()
        Try
            Dim sql As String = $"SELECT P.NO_RADICACION, P.NIT, E.EMPRESA, P.NUMERO_IDENTIFICACION, P.FECHA_INICIO, P.FECHA_FIN, R.DIAS_INCAPACIDAD, R.TIPO_CONTINGENCIA, P.OBSERVACION_EPS_ARL, P.DIAS_RECONOCIDOS, P.NO_AUTORIZADOR, P.VALOR_PAGADO, P.RC_NO_COMPROBANTE_PAGO,
                     P.FECHA_PAGO, P.ESTADO_CARGA 
                     FROM {database}..PAGOS_RESULTADO_CARGA P 
                     LEFT JOIN RADICACIONES R ON P.NO_RADICACION = R.NO_RADICACION AND P.NIT = R.NIT
                     LEFT JOIN EMPRESAS E ON P.NIT = E.NIT  
                     ORDER BY P.NO_RADICACION DESC"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros en PAGOS_RESULTADO_CARGA para exportar.")
                Return
            End If
            Dim wb As New ClosedXML.Excel.XLWorkbook()
            Dim ws = wb.Worksheets.Add("PAGOS_RESULTADO_CARGA")
            ws.Cell(1, 1).InsertTable(ds.Tables(0))
            Dim fileName = $"PAGOS_RESULTADO_CARGA_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            Dim filePath = Server.MapPath("~/TempExcel/" & fileName)
            Dim carpetaTemporal = Path.GetDirectoryName(filePath)
            If Not Directory.Exists(carpetaTemporal) Then Directory.CreateDirectory(carpetaTemporal)
            wb.SaveAs(filePath)
            Response.Clear()
            Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            Response.TransmitFile(filePath)
            Response.End()
        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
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