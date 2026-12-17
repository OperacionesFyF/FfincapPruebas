Imports System.Data.SqlClient
Public Class ListadoRecibosCaja
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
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

                Session("modalAbierto") = Nothing
                Session("modalDevolverAbierto") = Nothing
                Session("detalleModal") = Nothing
                Session("detalleDevolver") = Nothing
                cargarListado()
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
            Session("modalAbierto") = Nothing
            Session("modalDevolverAbierto") = Nothing
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub CargarNI()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT EMPRESA, NIT " &
                               "FROM " & database & "..EMPRESAS order by empresa asc"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"
                ddlEMPRESA.DataValueField = "NIT"
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("--Seleccionar Empresa--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub
    Private Sub CargarEntidad()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "         
            SELECT Nombre_Eps AS NombreEntidad, seclot
            FROM epss
            UNION ALL
            SELECT nombre_arl AS NombreEntidad, seclot
            FROM arls
            ORDER BY NombreEntidad ASC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEntidad.DataSource = reader
                ddlEntidad.DataTextField = "NombreEntidad"
                ddlEntidad.DataValueField = "NombreEntidad"
                ddlEntidad.DataBind()
                reader.Close()
            End Using
            ddlEntidad.Items.Insert(0, New ListItem("--Entidad--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Entidad: " & ex.Message)
        End Try
    End Sub
    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim imgButton As ImageButton = DirectCast(sender, ImageButton)
            Dim row As GridViewRow = DirectCast(imgButton.NamingContainer, GridViewRow)
            Dim nit As String = row.Cells(2).Text.Trim()
            Dim reciboCaja As String = row.Cells(1).Text.Trim()
            grdDetallePagos.PageIndex = 0
            Session("modalAbierto") = "1"

            CargarDetallePagos(nit, reciboCaja)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal", "abrirModal();", True)

        Catch ex As Exception
            reportarError("Error al cargar detalle: " & ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles grdConfi.RowCommand
        If e.CommandName = "SeleccionarFila" Then
            Try
                Dim partes As String() = e.CommandArgument.ToString().Split("|"c)
                Dim reciboCaja As String = partes(0)
                Dim nit As String = partes(1)
                Dim nombreEntidad As String = partes(2)
                cargarDatosEnModal(reciboCaja, nit, nombreEntidad)
            Catch ex As Exception
                reportarError(ex.Message)
            End Try
        ElseIf e.CommandName = "DevolverFila" Then
            Try
                Dim partes As String() = e.CommandArgument.ToString().Split("|"c)
                Dim reciboCaja As String = partes(0)
                Dim nit As String = partes(1)
                Dim nombreEntidad As String = partes(2)
                cargarDatosParaDevolver(reciboCaja, nit, nombreEntidad)
            Catch ex As Exception
                reportarError("Error al preparar devolución: " & ex.Message)
            End Try
        End If
    End Sub

    Private Sub cargarDatosParaDevolver(ByVal reciboCaja As String, ByVal nit As String, ByVal nombreEntidad As String)
        Session("modalDevolverAbierto") = Nothing
        Session("modalAbierto") = Nothing

        Dim nitLong As Long
        If Not Long.TryParse(nit, nitLong) Then
            reportarAdvertencia("NIT inválido.")
            Return
        End If

        Using cn As New SqlConnection(connectionString)
            cn.Open()

            ' Validar que el recibo pertenezca realmente a CAJA
            Dim existeEnCaja As Boolean = False
            Dim queryValidar As String =
        "SELECT COUNT(*) FROM " & database & "..caja " &
        "WHERE RECIBO_CAJA = @RECIBO_CAJA AND NIT = @NIT AND NOMBRE_ENTIDAD = @NOMBRE_ENTIDAD"
            Using cmdValidar As New SqlCommand(queryValidar, cn)
                cmdValidar.Parameters.AddWithValue("@RECIBO_CAJA", reciboCaja)
                cmdValidar.Parameters.AddWithValue("@NIT", nitLong)
                cmdValidar.Parameters.AddWithValue("@NOMBRE_ENTIDAD", nombreEntidad)
                existeEnCaja = (Convert.ToInt32(cmdValidar.ExecuteScalar()) > 0)
            End Using

            If Not existeEnCaja Then
                reportarAdvertencia("El registro no corresponde a un recibo de caja válido.")
                Return
            End If

            ' Buscar en HISPAGOS por NUMCOMPAG y OBSERV, asociados al NIT vía RADICACIONES
            Dim queryDetalle As String =
        "SELECT H.IDPAGO, H.NUMCOMPAG, H.NUMRAD, H.OBSERV, H.VALAPR, H.FECPAG, " &
        "       R.NO_RADICACION, R.ESTADO_INCAPACIDAD " &
        "FROM " & database & "..HISPAGOS H " &
        "INNER JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
        "WHERE H.NUMCOMPAG = @NUMCOMPAG AND H.OBSERV = @OBSERV AND R.NIT = @NIT " &
        "ORDER BY H.IDPAGO ASC"

            Dim dt As New DataTable()
            Using cmdDetalle As New SqlCommand(queryDetalle, cn)
                cmdDetalle.Parameters.AddWithValue("@NUMCOMPAG", reciboCaja)
                cmdDetalle.Parameters.AddWithValue("@OBSERV", nombreEntidad)
                cmdDetalle.Parameters.AddWithValue("@NIT", nit)
                Using da As New SqlDataAdapter(cmdDetalle)
                    da.Fill(dt)
                End Using
            End Using

            If dt.Rows.Count = 0 Then
                reportarAdvertencia("No se encontraron registros de HISPAGOS asociados a este recibo.")
                Return
            End If

            Session("detalleDevolver") = dt
            grdDetalleDevolver.DataSource = dt
            grdDetalleDevolver.DataBind()
        End Using

        hfDevReciboCaja.Value = reciboCaja
        hfDevNit.Value = nit
        hfDevNombreEntidad.Value = nombreEntidad

        Session("modalDevolverAbierto") = "1"
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalDevolver", "abrirModalDevolver();", True)
    End Sub

    Protected Sub grdDetalleDevolver_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            grdDetalleDevolver.PageIndex = e.NewPageIndex
            Dim dt As DataTable = TryCast(Session("detalleDevolver"), DataTable)
            If dt IsNot Nothing Then
                grdDetalleDevolver.DataSource = dt
                grdDetalleDevolver.DataBind()
            End If
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalDevolver", "abrirModalDevolver();", True)
        Catch ex As Exception
            reportarError("Error al paginar detalle de devolución: " & ex.Message)
        End Try
    End Sub

    Protected Sub btnAceptarDevolver_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim reciboCaja As String = hfDevReciboCaja.Value
            Dim nit As String = hfDevNit.Value
            Dim nombreEntidad As String = hfDevNombreEntidad.Value

            If String.IsNullOrEmpty(reciboCaja) OrElse String.IsNullOrEmpty(nit) Then
                reportarAdvertencia("No hay un recibo seleccionado para devolver.")
                Return
            End If

            Dim nitLong As Long
            If Not Long.TryParse(nit, nitLong) Then
                reportarAdvertencia("NIT inválido.")
                Return
            End If

            Using cn As New SqlConnection(connectionString)
                cn.Open()
                Dim tran As SqlTransaction = cn.BeginTransaction()

                Try
                    ' Revalidar existencia en CAJA dentro de la transacción
                    Dim existeEnCaja As Boolean = False
                    Dim queryValidar As String =
                "SELECT COUNT(*) FROM " & database & "..caja " &
                "WHERE RECIBO_CAJA = @RECIBO_CAJA AND NIT = @NIT AND NOMBRE_ENTIDAD = @NOMBRE_ENTIDAD"
                    Using cmdValidar As New SqlCommand(queryValidar, cn, tran)
                        cmdValidar.Parameters.AddWithValue("@RECIBO_CAJA", reciboCaja)
                        cmdValidar.Parameters.AddWithValue("@NIT", nitLong)
                        cmdValidar.Parameters.AddWithValue("@NOMBRE_ENTIDAD", nombreEntidad)
                        existeEnCaja = (Convert.ToInt32(cmdValidar.ExecuteScalar()) > 0)
                    End Using

                    If Not existeEnCaja Then
                        tran.Rollback()
                        reportarAdvertencia("El registro no corresponde a un recibo de caja válido.")
                        Return
                    End If

                    Dim queryEstado14 As String =
                "UPDATE R SET R.ESTADO_INCAPACIDAD = 14 " &
                "FROM " & database & "..RADICACIONES R " &
                "INNER JOIN " & database & "..HISPAGOS H ON H.NUMRAD = R.NUMRAD " &
                "WHERE H.NUMCOMPAG = @NUMCOMPAG AND H.OBSERV = @OBSERV AND R.NIT = @NIT"
                    Using cmdEstado As New SqlCommand(queryEstado14, cn, tran)
                        cmdEstado.Parameters.AddWithValue("@NUMCOMPAG", reciboCaja)
                        cmdEstado.Parameters.AddWithValue("@OBSERV", nombreEntidad)
                        cmdEstado.Parameters.AddWithValue("@NIT", nit)
                        cmdEstado.ExecuteNonQuery()
                    End Using

                    Dim queryBorrarTesoreria As String =
                    "DELETE FROM " & database & "..TESORERIA " &
                    "WHERE RECIBO_CAJA = @RECIBO_CAJA AND NIT = @NIT AND NOMBRE_ENTIDAD = @NOMBRE_ENTIDAD"
                    Using cmdBorrar As New SqlCommand(queryBorrarTesoreria, cn, tran)
                        cmdBorrar.Parameters.AddWithValue("@RECIBO_CAJA", reciboCaja)
                        cmdBorrar.Parameters.AddWithValue("@NIT", nitLong)
                        cmdBorrar.Parameters.AddWithValue("@NOMBRE_ENTIDAD", nombreEntidad)
                        cmdBorrar.ExecuteNonQuery()
                    End Using

                    If nit.Trim() = "860015536" Then
                        Dim queryLimpiarHispagos As String =
                    "UPDATE H SET H.NUMCOMPAG = NULL " &
                    "FROM " & database & "..HISPAGOS H " &
                    "INNER JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                    "WHERE H.NUMCOMPAG = @NUMCOMPAG AND H.OBSERV = @OBSERV AND R.NIT = @NIT"
                        Using cmdLimpiar As New SqlCommand(queryLimpiarHispagos, cn, tran)
                            cmdLimpiar.Parameters.AddWithValue("@NUMCOMPAG", reciboCaja)
                            cmdLimpiar.Parameters.AddWithValue("@OBSERV", nombreEntidad)
                            cmdLimpiar.Parameters.AddWithValue("@NIT", nit)
                            cmdLimpiar.ExecuteNonQuery()
                        End Using
                    End If

                    tran.Commit()
                Catch exTran As Exception
                    tran.Rollback()
                    Throw
                End Try
            End Using

            reportarExito("El recibo de caja fue devuelto correctamente.")
            Session("modalDevolverAbierto") = Nothing
            Session("detalleDevolver") = Nothing
            Session("modalAbierto") = Nothing
            Session("detalleModal") = Nothing
            hfDevReciboCaja.Value = ""
            hfDevNit.Value = ""
            hfDevNombreEntidad.Value = ""
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModalDevolver", "cerrarModalDevolver();", True)
            cargarListado()
        Catch ex As Exception
            reportarError("Error al devolver recibo: " & ex.Message)
        End Try
    End Sub


    Private Sub cargarDatosEnModal(reciboCaja As String, nit As String, nombreEntidad As String)
        Session("modalAbierto") = Nothing
        Session("modalDevolverAbierto") = Nothing

        Using cn As New SqlConnection(connectionString)
            cn.Open()
            Dim query As String =
    "SELECT RECIBO_CAJA, NIT, FECHA_PAGO, NOMBRE_ENTIDAD, VALOR_PAGADO
 FROM " & database & "..caja
 WHERE RECIBO_CAJA = @RECIBO_CAJA AND NIT = @NIT AND NOMBRE_ENTIDAD = @NOMBRE_ENTIDAD"

            Using cmd As New SqlCommand(query, cn)
                cmd.Parameters.AddWithValue("@RECIBO_CAJA", reciboCaja)
                cmd.Parameters.AddWithValue("@NIT", nit)
                cmd.Parameters.AddWithValue("@NOMBRE_ENTIDAD", nombreEntidad)
                Using dr As SqlDataReader = cmd.ExecuteReader()
                    If dr.Read() Then
                        hfReciboCaja.Value = reciboCaja
                        hfNitOriginal.Value = dr("NIT").ToString()
                        hfNombreEntidadOriginal.Value = dr("NOMBRE_ENTIDAD").ToString()

                        txtModalReciboCaja.Text = dr("RECIBO_CAJA").ToString()
                        txtModalNit.Text = dr("NIT").ToString()
                        txtModalFechaPago.Text = If(IsDBNull(dr("FECHA_PAGO")), "", Convert.ToDateTime(dr("FECHA_PAGO")).ToString("yyyy-MM-dd"))
                        txtModalNombreEntidad.Text = dr("NOMBRE_ENTIDAD").ToString()
                        txtModalValorPagado.Text = If(IsDBNull(dr("VALOR_PAGADO")), "", dr("VALOR_PAGADO").ToString())
                    Else
                        reportarAdvertencia("No se encontró el recibo: " & reciboCaja)
                        Return
                    End If
                End Using
            End Using
        End Using

        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModalEditar",
        "var m=document.getElementById('modalEditar');" &
        "m.classList.add('show'); m.style.display='flex';", True)
    End Sub
    Private Sub CargarDetallePagos(ByVal nit As String, ByVal reciboCaja As String)
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String =
                "SELECT " &
                "    H.NUMCOMPAG, " &
                "    R.NO_RADICACION, " &
                "    R.ESTADO_INCAPACIDAD, " &
                "    H.NUMRAD, " &
                "    H.FECPAG, " &
                "    H.VALAPR, " &
                "    H.OBSERV, " &
                "    H.IDPAGO " &
                "FROM " & database & "..HISPAGOS H " &
                "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                "WHERE H.NUMCOMPAG = @NUMCOMPAG AND R.NIT = @NIT " &
                "ORDER BY H.IDPAGO ASC"

                Dim cmd As New SqlCommand(sql, con)
                cmd.Parameters.AddWithValue("@NUMCOMPAG", reciboCaja)
                cmd.Parameters.AddWithValue("@NIT", nit)

                Dim da As New SqlDataAdapter(cmd)
                Dim dt As New DataTable()
                con.Open()
                da.Fill(dt)
                con.Close()

                If dt.Rows.Count = 0 Then
                    reportarAdvertencia("No se encontraron pagos asociados a este recibo.")
                    Session("detalleModal") = Nothing
                    grdDetallePagos.DataSource = Nothing
                    grdDetallePagos.DataBind()
                    Return
                End If

                Session("detalleModal") = dt

                grdDetallePagos.DataSource = dt
                grdDetallePagos.DataBind()
            End Using
        Catch ex As Exception
            reportarError("Error al cargar detalle de pagos: " & ex.Message)
        End Try
    End Sub

    Protected Sub grdDetallePagos_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            grdDetallePagos.PageIndex = e.NewPageIndex
            Dim dt As DataTable = TryCast(Session("detalleModal"), DataTable)
            If dt IsNot Nothing Then
                grdDetallePagos.DataSource = dt
                grdDetallePagos.DataBind()
            End If
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal", "abrirModal();", True)

        Catch ex As Exception
            reportarError("Error al paginar detalle: " & ex.Message)
        End Try
    End Sub
    Public Function ObtenerEstadoHisPagos(ByVal nit As String, ByVal reciboCaja As String, ByVal valorPagado As Decimal) As String
        Try
            Using con As New SqlConnection(connectionString)
                Dim query As String =
                    "SELECT R.ESTADO_INCAPACIDAD, H.VALAPR " &
                    "FROM " & database & "..HISPAGOS H " &
                    "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                    "WHERE R.NIT = @NIT AND H.NUMCOMPAG = @NUMCOMPAG"
                Dim cmd As New SqlCommand(query, con)
                cmd.Parameters.AddWithValue("@NIT", nit)
                cmd.Parameters.AddWithValue("@NUMCOMPAG", reciboCaja)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                Dim totalValapr As Decimal = 0
                Dim totalRegistros As Integer = 0
                Dim registrosEstado14 As Integer = 0
                While reader.Read()
                    totalRegistros += 1
                    Dim valapr As Decimal = 0
                    If Not IsDBNull(reader("VALAPR")) Then
                        valapr = Convert.ToDecimal(reader("VALAPR"))
                    End If
                    totalValapr += valapr
                    Dim estado As String = ""
                    If Not IsDBNull(reader("ESTADO_INCAPACIDAD")) Then
                        estado = reader("ESTADO_INCAPACIDAD").ToString().Trim()
                    End If
                    If estado = "14" Then
                        registrosEstado14 += 1
                    End If
                End While
                reader.Close()
                If totalRegistros = 0 Then
                    Return "Pendiente"
                End If
                If registrosEstado14 = totalRegistros Then
                    Return "Sin cargar"
                End If
                If totalValapr = valorPagado Then
                    If registrosEstado14 > 0 Then
                        Return "Incompleto"
                    Else
                        Return "Completo"
                    End If
                End If
                Return "Pendiente"
            End Using
        Catch ex As Exception
            Return "Error: " & ex.Message
        End Try
    End Function
    Public Function ColorEstado(ByVal estado As String) As String
        Select Case estado
            Case "Completo" : Return "#d4edda"
            Case "Incompleto" : Return "#fff3cd"
            Case "Sin cargar" : Return "#f8d7da"
            Case Else : Return "#e2e3e5"
        End Select
    End Function
    Protected Sub grdConfi_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                Dim drv As DataRowView = TryCast(e.Row.DataItem, DataRowView)
                If drv Is Nothing Then Return
                Dim nit As String = ""
                If Not IsDBNull(drv("NIT")) Then nit = drv("NIT").ToString().Trim()
                Dim reciboCaja As String = ""
                If Not IsDBNull(drv("RECIBO_CAJA")) Then reciboCaja = drv("RECIBO_CAJA").ToString().Trim()
                Dim valorPagado As Decimal = 0
                If Not IsDBNull(drv("VALOR_PAGADO")) Then
                    valorPagado = Convert.ToDecimal(drv("VALOR_PAGADO"))
                End If
                Dim estado As String = ObtenerEstadoHisPagos(nit, reciboCaja, valorPagado)
                Dim lblEstado As Label = TryCast(e.Row.FindControl("lblEstadoPago"), Label)
                If lblEstado IsNot Nothing Then
                    lblEstado.Text = estado
                    lblEstado.BackColor = System.Drawing.ColorTranslator.FromHtml(ColorEstado(estado))
                End If
            Catch ex As Exception
            End Try
        End If
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT *" &
            " FROM " & database & "..caja"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen Tipos de rechazos registrados.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Session("filtroRecibo") = txtBusqueda.Text.Trim().ToUpper()
            Session("filtroNIT") = ddlEMPRESA.SelectedValue
            Session("filtroFecha") = txtBusFecIni.Text.Trim()
            Session("Entidad") = ddlEntidad.SelectedValue
            Session("filtroEstado") = ddlEstado.SelectedValue
            ejecutarBusqueda()
        Catch ex As Exception
            reportarError("Error en búsqueda: " & ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Session("modalAbierto") = Nothing
            Session("modalDevolverAbierto") = Nothing
            Me.grdConfi.PageIndex = e.NewPageIndex
            ejecutarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub ejecutarBusqueda()
        Try
            Dim recibo As String = If(Session("filtroRecibo") IsNot Nothing, Session("filtroRecibo").ToString(), "")
            Dim entidad As String = If(Session("Entidad") IsNot Nothing, Session("Entidad").ToString(), "")
            Dim nit As String = If(Session("filtroNIT") IsNot Nothing, Session("filtroNIT").ToString(), "")
            Dim fechaTexto As String = If(Session("filtroFecha") IsNot Nothing, Session("filtroFecha").ToString(), "")
            Dim filtroEstado As String = If(Session("filtroEstado") IsNot Nothing, Session("filtroEstado").ToString(), "")
            Dim dt As DataTable
            Using con As New SqlConnection(connectionString)
                Dim sql As String =
                "SELECT * FROM " & database & "..caja " &
                "WHERE RECIBO_CAJA LIKE @RECIBO " &
                "AND (@NIT = '' OR NIT = @NIT) " &
                "AND NOMBRE_ENTIDAD LIKE @Entidad"
                Dim fechaValida As DateTime
                Dim tieneFecha As Boolean = DateTime.TryParse(fechaTexto, fechaValida)
                If tieneFecha Then
                    sql &= " AND FECHA_PAGO = @FECHA"
                End If
                Dim cmd As New SqlCommand(sql, con)
                cmd.Parameters.AddWithValue("@RECIBO", "%" & recibo & "%")
                cmd.Parameters.AddWithValue("@Entidad", "%" & entidad & "%")
                cmd.Parameters.AddWithValue("@NIT", nit)
                If tieneFecha Then
                    cmd.Parameters.AddWithValue("@FECHA", fechaValida)
                End If
                Dim da As New SqlDataAdapter(cmd)
                Dim ds As New DataSet()
                con.Open()
                da.Fill(ds)
                dt = ds.Tables(0)
            End Using
            If filtroEstado <> "" Then
                Dim filasAEliminar As New List(Of DataRow)
                For Each fila As DataRow In dt.Rows
                    Dim nitFila As String = If(IsDBNull(fila("NIT")), "", fila("NIT").ToString().Trim())
                    Dim reciboCaja As String = If(IsDBNull(fila("RECIBO_CAJA")), "", fila("RECIBO_CAJA").ToString().Trim())
                    Dim valorPagado As Decimal = 0
                    If Not IsDBNull(fila("VALOR_PAGADO")) Then
                        valorPagado = Convert.ToDecimal(fila("VALOR_PAGADO"))
                    End If
                    Dim estadoFila As String = ObtenerEstadoHisPagos(nitFila, reciboCaja, valorPagado)
                    If estadoFila <> filtroEstado Then
                        filasAEliminar.Add(fila)
                    End If
                Next
                For Each fila As DataRow In filasAEliminar
                    dt.Rows.Remove(fila)
                Next
            End If
            If dt.Rows.Count = 0 Then
                reportarAdvertencia("No se encontraron resultados.")
            End If
            grdConfi.DataSource = dt
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError("Error en búsqueda: " & ex.Message)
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

    Protected Sub btnActualizarModal_Click(ByVal sender As Object, ByVal e As EventArgs)
        Try
            Dim reciboCajaOriginal As String = hfReciboCaja.Value
            Dim nitOriginal As String = hfNitOriginal.Value
            Dim reciboCajaNuevo As String = txtModalReciboCaja.Text.Trim()

            If String.IsNullOrEmpty(reciboCajaOriginal) Then
                reportarAdvertencia("No se ha seleccionado ningún recibo para editar.")
                Return
            End If
            If String.IsNullOrEmpty(reciboCajaNuevo) Then
                reportarAdvertencia("El Recibo Caja no puede estar vacío.")
                Return
            End If

            Dim nit As Long
            If Not Long.TryParse(txtModalNit.Text.Trim(), nit) Then
                reportarAdvertencia("El NIT debe ser numérico.")
                Return
            End If

            Dim valorPagado As Integer
            If Not Integer.TryParse(txtModalValorPagado.Text.Trim(), valorPagado) Then
                reportarAdvertencia("El Valor Pagado debe ser numérico.")
                Return
            End If

            Dim fechaPago As DateTime
            Dim tieneFecha As Boolean = DateTime.TryParse(txtModalFechaPago.Text.Trim(), fechaPago)

            Using cn As New SqlConnection(connectionString)
                cn.Open()

                Dim nombreEntidadOriginal As String = hfNombreEntidadOriginal.Value

                Dim queryCaja As String =
"UPDATE " & database & "..caja SET
    RECIBO_CAJA = @RECIBO_CAJA_NUEVO,
    NIT = @NIT,
    FECHA_PAGO = @FECHA_PAGO,
    NOMBRE_ENTIDAD = @NOMBRE_ENTIDAD,
    VALOR_PAGADO = @VALOR_PAGADO
 WHERE RECIBO_CAJA = @RECIBO_CAJA_ORIGINAL
   AND NIT = @NIT_ORIGINAL
   AND NOMBRE_ENTIDAD = @NOMBRE_ENTIDAD_ORIGINAL"

                Using cmd As New SqlCommand(queryCaja, cn)
                    cmd.Parameters.AddWithValue("@RECIBO_CAJA_NUEVO", reciboCajaNuevo)
                    cmd.Parameters.AddWithValue("@NIT", nit)
                    cmd.Parameters.AddWithValue("@FECHA_PAGO", If(tieneFecha, CType(fechaPago, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@NOMBRE_ENTIDAD", txtModalNombreEntidad.Text.Trim())
                    cmd.Parameters.AddWithValue("@VALOR_PAGADO", valorPagado)
                    cmd.Parameters.AddWithValue("@RECIBO_CAJA_ORIGINAL", reciboCajaOriginal)
                    cmd.Parameters.AddWithValue("@NIT_ORIGINAL", nitOriginal)
                    cmd.Parameters.AddWithValue("@NOMBRE_ENTIDAD_ORIGINAL", nombreEntidadOriginal)
                    cmd.ExecuteNonQuery()
                End Using

                Dim existenPagos As Boolean = False
                Dim querySelect As String =
            "SELECT COUNT(*) " &
            "FROM " & database & "..HISPAGOS H " &
            "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
            "WHERE H.NUMCOMPAG = @NUMCOMPAG AND R.NIT = @NIT"

                Using cmdSelect As New SqlCommand(querySelect, cn)
                    cmdSelect.Parameters.AddWithValue("@NUMCOMPAG", reciboCajaOriginal)
                    cmdSelect.Parameters.AddWithValue("@NIT", nitOriginal)
                    Dim count As Integer = Convert.ToInt32(cmdSelect.ExecuteScalar())
                    existenPagos = (count > 0)
                End Using

                If existenPagos Then
                    Dim queryUpdateHis As String =
                "UPDATE H SET " &
                "    H.NUMCOMPAG = @RECIBO_CAJA_NUEVO " &
                "FROM " & database & "..HISPAGOS H " &
                "INNER JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                "WHERE H.NUMCOMPAG = @NUMCOMPAG AND R.NIT = @NIT"

                    Using cmdUpdateHis As New SqlCommand(queryUpdateHis, cn)
                        cmdUpdateHis.Parameters.AddWithValue("@RECIBO_CAJA_NUEVO", reciboCajaNuevo)
                        cmdUpdateHis.Parameters.AddWithValue("@NUMCOMPAG", reciboCajaOriginal)
                        cmdUpdateHis.Parameters.AddWithValue("@NIT", nitOriginal)
                        cmdUpdateHis.ExecuteNonQuery()
                    End Using
                End If
            End Using

            reportarExito("Recibo de caja actualizado correctamente.")
            Session("modalAbierto") = Nothing
            Session("detalleModal") = Nothing
            Session("modalDevolverAbierto") = Nothing
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModalEditar", "cerrarModalEditar();", True)
            cargarListado()
        Catch ex As Exception
            reportarError("Error al actualizar recibo: " & ex.Message)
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