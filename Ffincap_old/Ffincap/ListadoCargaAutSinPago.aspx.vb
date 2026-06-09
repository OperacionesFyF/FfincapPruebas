Imports System.Data.SqlClient

Public Class ListadoCargaAutSinPago
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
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
    Protected Sub imgbttCargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = CType(sender, ImageButton)
            Dim filaSeleccionar As GridViewRow = CType(lbttEditar.NamingContainer, GridViewRow)
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0).ToString()
            Dim numRadicacion As String = filaSeleccionar.Cells(1).Text
            Dim nit As String = filaSeleccionar.Cells(2).Text
            Dim identificacion As String = filaSeleccionar.Cells(3).Text
            Dim estadoCarga As String = filaSeleccionar.Cells(6).Text
            Dim fechaInicio As DateTime
            Dim fechaFin As DateTime
            If estadoCarga = "Ok" Then
                If Not DateTime.TryParse(filaSeleccionar.Cells(4).Text, fechaInicio) Then
                    reportarError("No se logró convertir la fecha de inicio: " & filaSeleccionar.Cells(4).Text)
                    Exit Sub
                End If
                If Not DateTime.TryParse(filaSeleccionar.Cells(5).Text, fechaFin) Then
                    reportarError("No se logró convertir la fecha final: " & filaSeleccionar.Cells(5).Text)
                    Exit Sub
                End If
                sql = $"SELECT * FROM {database}..AUT_SIN_PAGO_RES_CARGA 
                    WHERE NO_RADICACION = '{numRadicacion}' 
                      AND NIT = '{nit}' 
                      AND ID = '{id}' 
                      AND NUMERO_IDENTIFICACION = '{identificacion}' "

                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarError("No se encontraron datos para actualizar.")
                    Exit Sub
                End If
                sql = $"UPDATE {database}..RADICACIONES SET 
                        ESTADO_INCAPACIDAD = '9' 
                   WHERE NO_RADICACION = '{numRadicacion}' 
                     AND NIT = '{nit}' 
                     AND NUMERO_IDENTIFICACION = '{identificacion}' 
                     AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio:yyyy-MM-dd}' 
                     AND FECHA_FIN_INCAPACIDAD = '{fechaFin:yyyy-MM-dd}'"
                cls.Ejecutar(sql)
                Dim logMessage As String = $"Se actualizó la incapacidad a estado 9 para el número de radicación: '{numRadicacion}', " &
                                       $"empresa con NIT: '{nit}', empleado con identificación: '{identificacion}', " &
                                       $"para la incapacidadad con fechas desde '{fechaInicio:yyyy-MM-dd}' hasta '{fechaFin:yyyy-MM-dd}'"
                sql = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                   VALUES ('{logMessage}', SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time', 
                           'INFO', '{Session("usuario")}', 'ActualizarRadicaciones', '{numRadicacion}')"
                cls.Ejecutar(sql)
                With ds.Tables(0).Rows(0)
                    sql = $"UPDATE {database}..RTAEPS SET 
                            NUMDIAREC = '0', 
                            ULTNUMDIAREC = '0', 
                            VALAPR = '0', 
                            ULTVALAPR = '0', 
                            NUMAUTPAG = '0', 
                            FECCOB = '{Now:yyyy-MM-dd}', 
                            OBSERV = '{ .Item("OBSERV").ToString().Trim()}' 
                       WHERE NUMRAD = '{ .Item("NUMRAD").ToString()}'"
                    cls.Ejecutar(sql)
                    mdIncap.ActualizarFecRtaeps(.Item("NUMRAD").ToString())
                    sql = $"DELETE FROM {database}..AUT_SIN_PAGO_RES_CARGA 
                       WHERE NO_RADICACION = '{numRadicacion}' 
                         AND NUMRAD = '{ .Item("NUMRAD").ToString()}' 
                         AND NUMERO_IDENTIFICACION = '{identificacion}' 
                         AND FECHA_INICIO_INCAPACIDAD = '{fechaInicio:yyyy-MM-dd}' 
                         AND FECHA_FIN_INCAPACIDAD = '{fechaFin:yyyy-MM-dd}' 
                         AND ESTADO_CARGA = 'Ok'"
                    cls.CrearDS(sql)
                End With
                sql = $"SELECT * FROM {database}..AUT_SIN_PAGO_RES_CARGA WHERE USUARIO_CARGA = '{Session("usuario")}'"
                ds = cls.CrearDS(sql)
                grdConfi.DataSource = If(ds.Tables(0).Rows.Count > 0, ds, Nothing)
                grdConfi.DataBind()
                btnCargar.Visible = ds.Tables(0).Rows.Count > 0
                reportarExito($"Se cambió correctamente la incapacidad {numRadicacion} al estado 9.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub CargarEstado()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT ESTADO_CARGA FROM AUT_SIN_PAGO_RES_CARGA GROUP BY ESTADO_CARGA ORDER BY COUNT(*) DESC"
                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEstado.DataSource = reader
                ddlEstado.DataTextField = "ESTADO_CARGA"
                ddlEstado.DataValueField = "ESTADO_CARGA"
                ddlEstado.DataBind()
                reader.Close()
            End Using
            ddlEstado.Items.Insert(0, New ListItem("--ESTADO--", ""))
        Catch ex As Exception
            reportarError("Error al cargar ESTADO " & ex.Message)
        End Try
    End Sub
    Private Sub CargarNI()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT DISTINCT E.EMPRESA " &
                               "FROM " & database & "..EMPRESAS E " &
                               "INNER JOIN " & database & "..AUT_SIN_PAGO_RES_CARGA P ON E.NIT = P.NIT " &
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
            ddlEMPRESA.Items.Insert(0, New ListItem("--Empresa--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptar.Click
        Try
            Dim id As String = hdfId.Value
            Dim nit As String = hdfNit.Value
            Dim numRadicacion As String = hdfNumRadicado.Value
            Dim identificacion As String = hdfNumIdentificacion.Value
            Dim fechaInicioTexto As String = hdfFecInicio.Value
            Dim fechaInicio As DateTime

            If Not DateTime.TryParseExact(fechaInicioTexto, "dd/MM/yyyy",
                              Globalization.CultureInfo.InvariantCulture,
                              Globalization.DateTimeStyles.None, fechaInicio) Then
                reportarError("Formato de fecha inválido: " & fechaInicioTexto)
                Exit Sub
            End If
            Dim fechaInicioSql As String = fechaInicio.ToString("yyyy-MM-dd")
            Dim usuario As String = Session("usuario").ToString()
            sql = $"DELETE FROM {database}..AUT_SIN_PAGO_RES_CARGA 
                WHERE ID = '{id}' 
                AND NUMERO_IDENTIFICACION = '{identificacion}' 
                AND NO_RADICACION = '{numRadicacion}' 
                AND NIT = '{nit}' 
                AND FECHA_INICIO_INCAPACIDAD = '{fechaInicioSql}' "
            Debug.WriteLine("SQL: " & sql)
            cls.CrearDS(sql)
            cargarListado()
            Dim mensaje As String = If(identificacion.Trim() <> "",
                                   $"Se borró correctamente el pago de {identificacion} con fecha inicial {fechaInicioTexto}.",
                                   "Se borró correctamente el pago.")
            reportarExito(mensaje)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
        myModal.Style("display") = "none"
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        Me.myModal.Style("display") = "none"
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT * " &
                " FROM " & database & "..AUT_SIN_PAGO_RES_CARGA "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                Me.btnCargar.Visible = False
                reportarAdvertencia("No existen incapacidades cargadas de su parte.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim condiciones As New List(Of String)
            Dim usuario As String = Session("usuario").ToString()
            Dim nitEmpresa As String = ""
            If Me.ddlEMPRESA.SelectedValue.Trim() <> "" Then
                Dim queryNit As String = "SELECT NIT FROM " & database & "..EMPRESAS WHERE EMPRESA = '" & Me.ddlEMPRESA.SelectedValue.Trim() & "' "
                Dim dsNit As DataSet = cls.CrearDS(queryNit)
                If dsNit.Tables(0).Rows.Count > 0 Then
                    nitEmpresa = dsNit.Tables(0).Rows(0)("NIT").ToString().Trim()
                End If
            End If
            Dim baseQuery As String = $"SELECT * FROM {database}..AUT_SIN_PAGO_RES_CARGA"
            If txtBusNumRad.Text.Trim() <> "" Then
                condiciones.Add($"NO_RADICACION = '{txtBusNumRad.Text.Trim()}'")
            End If
            If txtBusNumIdent.Text.Trim() <> "" Then
                condiciones.Add($"NUMERO_IDENTIFICACION = '{txtBusNumIdent.Text.Trim()}'")
            End If
            If txtBusFecIni.Text.Trim() <> "" Then
                condiciones.Add($"FECHA_INICIO_INCAPACIDAD = '{txtBusFecIni.Text.Trim()}'")
            End If
            If Me.ddlEstado.SelectedValue.Trim() <> "" Then
                condiciones.Add($"ESTADO_CARGA = '" & Me.ddlEstado.SelectedValue.Trim() & "' ")
            End If

            If nitEmpresa <> "" Then
                condiciones.Add($"NIT = '" & nitEmpresa & "' ")
            End If

            Dim finalQuery As String = baseQuery
            If condiciones.Count > 0 Then
                finalQuery &= " AND " & String.Join(" AND ", condiciones)
            End If
            ds = cls.CrearDS(finalQuery)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            Dim resultadoCarg As Boolean = False
            sql = "SELECT * FROM " & database & "..AUT_SIN_PAGO_RES_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "'"
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            For Each row As DataRow In dataTable.Rows
                Dim estadoCarga As String = row("ESTADO_CARGA").ToString()
                If estadoCarga <> "Ok" Then Continue For
                Dim numRadicacion As String = row("NO_RADICACION").ToString()
                Dim nit As String = row("NIT").ToString()
                Dim cedula As String = row("NUMERO_IDENTIFICACION").ToString()
                Dim fechaInicioIncapStr As String = row("FECHA_INICIO_INCAPACIDAD").ToString()
                Dim fechaInicioSelec As DateTime
                If Not DateTime.TryParse(fechaInicioIncapStr, fechaInicioSelec) Then
                    reportarError("Fecha inválida: " & fechaInicioIncapStr)
                    Continue For
                End If
                sql = "SELECT * FROM " & database & "..AUT_SIN_PAGO_RES_CARGA " &
                  "WHERE NO_RADICACION = '" & numRadicacion & "' AND " &
                  "NIT = '" & nit & "' AND " &
                  "FECHA_INICIO_INCAPACIDAD = '" & fechaInicioSelec.ToString("yyyy-MM-dd") & "' AND " &
                  "USUARIO_CARGA = '" & Session("usuario") & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarError("No se encontraron datos para la radicación: " & numRadicacion)
                    Continue For
                End If
                Dim reg As DataRow = ds.Tables(0).Rows(0)
                Dim fechaInicio As DateTime, fechaFin As DateTime
                If Not DateTime.TryParse(reg("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicio) Then
                    reportarError("Fecha inicio inválida en registro: " & reg("FECHA_INICIO_INCAPACIDAD").ToString())
                    Continue For
                End If
                If Not DateTime.TryParse(reg("FECHA_FIN_INCAPACIDAD").ToString(), fechaFin) Then
                    reportarError("Fecha fin inválida en registro: " & reg("FECHA_FIN_INCAPACIDAD").ToString())
                    Continue For
                End If
                sql = "UPDATE " & database & "..RADICACIONES SET ESTADO_INCAPACIDAD = '9' " &
                  "WHERE NO_RADICACION = '" & numRadicacion & "' AND " &
                  "NIT = '" & nit & "' AND " &
                  "NUMERO_IDENTIFICACION = '" & cedula & "' AND " &
                  "FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "' AND " &
                  "FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "'"
                cls.Ejecutar(sql)
                Dim logMsg As String = $"Se actualizo el estado de la incapacidad con numero de incapacidad {numRadicacion} de la empresa con nit {nit}, para el empleado con numero de indentificacion {cedula}, de la incapacidad que inicia el {fechaInicio:yyyy-MM-dd} y termna el {fechaFin:yyyy-MM-dd}"
                sql = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES " &
                  $"('{logMsg}', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '{Session("usuario")}', 'CARGA AUT SIN PAGO', '{numRadicacion}')"
                cls.Ejecutar(sql)
                Dim observacion As String = reg("OBSERV").ToString().Trim()
                Dim numRad As String = reg("NUMRAD").ToString()
                sql = "UPDATE " & database & "..RTAEPS SET " &
                  "NUMDIAREC = '0', ULTNUMDIAREC = '0', VALAPR = '0', ULTVALAPR = '0', NUMAUTPAG = '0', " &
                  "FECCOB = '" & Date.Now.ToString("yyyy-MM-dd") & "', OBSERV = '" & observacion & "' " &
                  $"WHERE NUMRAD = '{numRad}'"
                cls.Ejecutar(sql)
                mdIncap.ActualizarFecRtaeps(numRad)
                sql = "DELETE FROM " & database & "..AUT_SIN_PAGO_RES_CARGA " &
                  $"WHERE NO_RADICACION = '{numRadicacion}' AND NUMRAD = '{numRad}' AND NUMERO_IDENTIFICACION = '{cedula}' AND " &
                  $"FECHA_INICIO_INCAPACIDAD = '{fechaInicio:yyyy-MM-dd}' AND FECHA_FIN_INCAPACIDAD = '{fechaFin:yyyy-MM-dd}' AND ESTADO_CARGA = 'Ok'"
                cls.Ejecutar(sql)
                logMsg = $"Se elimino de carga de autoriza para pago la incapacidad con numero de radicacion {numRadicacion}"
                sql = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) VALUES " &
                  $"('{logMsg}', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '{Session("usuario")}', 'CARGA AUT SIN PAGO')"
                cls.Ejecutar(sql)
                resultadoCarg = True
            Next
            sql = "SELECT * FROM " & database & "..AUT_SIN_PAGO_RES_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "'"
            ds = cls.CrearDS(sql)
            grdConfi.DataSource = If(ds.Tables(0).Rows.Count > 0, ds, Nothing)
            grdConfi.DataBind()
            btnCargar.Visible = (ds.Tables(0).Rows.Count > 0)
            If resultadoCarg Then
                reportarExito("Se cargaron correctamente las incapacidades.")
            Else
                reportarAdvertencia("No se subió ninguna incapacidad debido a su estado de carga.")
            End If
        Catch ex As Exception
            reportarError("Error al cargar incapacidades: " & ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCorregirProrroga_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim numRadicado As String = filaSeleccionar.Cells(1).Text
            Dim nit As String = filaSeleccionar.Cells(2).Text
            Dim identificacion As String = filaSeleccionar.Cells(3).Text
            Dim fecInicioRaw As String = filaSeleccionar.Cells(4).Text
            Dim fecFinalRaw As String = filaSeleccionar.Cells(5).Text
            Dim estadoCarga As String = filaSeleccionar.Cells(6).Text

            Dim fecInicio As String = DateTime.ParseExact(fecInicioRaw.Trim(), "dd/MM/yyyy",
                                  System.Globalization.CultureInfo.InvariantCulture).ToString("yyyy-MM-dd")
            Dim fecFinal As String = DateTime.ParseExact(fecFinalRaw.Trim(), "dd/MM/yyyy",
                                 System.Globalization.CultureInfo.InvariantCulture).ToString("yyyy-MM-dd")

            Session("numRadicado") = numRadicado
            Session("nit") = nit
            Session("identificacion") = identificacion
            Session("fecInicio") = fecInicio
            Session("fecFinal") = fecFinal

            If estadoCarga = "Es una prorroga" Then
                Response.Redirect("~/RegistrarCorrecProrroga.aspx", False)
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
            Me.tituloModal.InnerText = "Eliminar cambio de estado"
            Me.textoContenModal.InnerText = "¿Desea borrar el cambio de estado de " & identificacion & " con fecha inicial " & fecInicio & " ?"
            Me.hdfId.Value = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Me.hdfNumRadicado.Value = filaSeleccionar.Cells(1).Text
            Me.hdfNit.Value = filaSeleccionar.Cells(2).Text
            Me.hdfNumIdentificacion.Value = filaSeleccionar.Cells(3).Text
            Me.hdfFecInicio.Value = filaSeleccionar.Cells(4).Text
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim maestra As Control
            Dim pagina As Control
            Dim content As Control
            Dim controles As Control
            Dim ocultar As Boolean
            For Each maestra In Page.Controls
                For Each pagina In maestra.Controls
                    For Each content In pagina.Controls
                        If content.ID = "ContentPlaceHolder2" Then
                            For Each controles In content.Controls
                                ocultar = False
                                If Not controles.ID Is Nothing Then
                                    If controles.ID.ToString.Substring(0, 3) = "lbl" Then
                                        ocultar = True
                                    ElseIf controles.ID.ToString.Substring(0, 3) = "txt" Then
                                        ocultar = True
                                    ElseIf controles.ID.ToString.Substring(0, 3) = "img" Then
                                        ocultar = True
                                    ElseIf controles.ID.ToString.Substring(0, 3) = "tbl" Then
                                        ocultar = True
                                    ElseIf controles.ID.ToString.Substring(0, 3) = "btn" Then
                                        ocultar = True
                                    ElseIf controles.ID.ToString.Substring(0, 3) = "ddl" Then
                                        ocultar = True
                                    ElseIf controles.ID.ToString.Substring(0, 2) = "gv" Then
                                        ocultar = True
                                    End If
                                    If ocultar Then
                                        controles.Visible = False
                                    End If
                                End If
                            Next
                        End If
                    Next
                Next
            Next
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