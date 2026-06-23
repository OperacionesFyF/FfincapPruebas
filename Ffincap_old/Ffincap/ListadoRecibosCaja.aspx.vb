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
                Dim numeroIdent As String = e.CommandArgument.ToString()
                cargarDatosEnModal(numeroIdent)
            Catch ex As Exception
                reportarError(ex.Message)
            End Try
        End If
    End Sub
    Private Sub cargarDatosEnModal(numeroIdent As String)
        Using cn As New SqlConnection(connectionString)
            cn.Open()
            Dim query As String =
            "SELECT NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, TELEFONO,
                    EMAIL, EMAIL_JEFE, IDENTIFICACION_JEFE, ACTIVO
             FROM empleados_form
             WHERE NUMERO_IDENTIFICACION = @NUMERO_IDENTIFICACION"

            Using cmd As New SqlCommand(query, cn)
                cmd.Parameters.AddWithValue("@NUMERO_IDENTIFICACION", numeroIdent)
                Using dr As SqlDataReader = cmd.ExecuteReader()
                    If dr.Read() Then
                        hfNumeroIdent.Value = numeroIdent
                        Session("empleadoEditando") = numeroIdent

                        txtModalNumIdent.Text = dr("NUMERO_IDENTIFICACION").ToString()
                        txtModalApellidosNombres.Text = dr("APELLIDOS_NOMBRES").ToString()
                        txtModalTelefono.Text = dr("TELEFONO").ToString()
                        txtModalEmail.Text = dr("EMAIL").ToString()
                        txtModalEmailJefe.Text = dr("EMAIL_JEFE").ToString()
                        txtModalIdentJefe.Text = If(IsDBNull(dr("IDENTIFICACION_JEFE")), "",
                                                        dr("IDENTIFICACION_JEFE").ToString())
                        txtModalActivo.Text = dr("ACTIVO").ToString()
                    Else
                        reportarAdvertencia("No se encontró el empleado: " & numeroIdent)
                        Return
                    End If
                End Using
            End Using
        End Using
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal",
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