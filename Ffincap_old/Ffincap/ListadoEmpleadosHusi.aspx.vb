Imports System.Data.SqlClient
Imports System.IO
Imports Azure.Storage.Files.Shares
Public Class ListadoEmpleadosHusi
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

    Private connectionStringAzure As String = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
    Private shareName As String = "soportes"

#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Request.QueryString("vistaPDF") = "true" Then
            Return
        End If
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargarListado()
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

#End Region
#Region "Funciones usuario"
    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
                ds = cls.CrearDS(sql)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No se encontró la empresa.")
                    Exit Sub
                End If
                Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()
                Dim numeroIdent = DataBinder.Eval(e.Row.DataItem, "NUMERO_IDENTIFICACION").ToString()
                Dim numeroRadicacion = DataBinder.Eval(e.Row.DataItem, "NO_RADICACION").ToString()
                Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
                Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")
                Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
                If btnUnirYDescargarPdfs IsNot Nothing Then
                    Try
                        btnUnirYDescargarPdfs.Visible = fileClient.Exists()
                    Catch ex As Exception
                        btnUnirYDescargarPdfs.Visible = False
                    End Try
                End If
            Catch ex As Exception
            End Try
        End If
    End Sub

    Private Sub cargarListado()
        Try
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(database & "..SP_ListadoEmpleadosHusi", conn)
                    cmd.CommandType = CommandType.StoredProcedure
                    cmd.Parameters.AddWithValue("@CODEMP", Session("empresa"))
                    cmd.Parameters.AddWithValue("@ApellidosNombres", DBNull.Value)
                    cmd.Parameters.AddWithValue("@NumeroIdentificacion", DBNull.Value)
                    cmd.Parameters.AddWithValue("@Email", DBNull.Value)
                    cmd.Parameters.AddWithValue("@EmailJefe", DBNull.Value)
                    cmd.Parameters.AddWithValue("@IdentificacionJefe", DBNull.Value)

                    Dim adapter As New SqlDataAdapter(cmd)
                    ds = New DataSet()
                    adapter.Fill(ds)
                    If ds.Tables(0).Rows.Count = 0 Then
                        reportarAdvertencia("No existen empleados registradas.")
                        Exit Sub
                    End If
                    grdConfi.DataSource = ds
                    grdConfi.DataBind()

                End Using
            End Using
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(database & "..SP_ListadoEmpleadosHusi", conn)
                    cmd.CommandType = CommandType.StoredProcedure
                    cmd.Parameters.AddWithValue("@CODEMP", Session("empresa"))
                    If Me.txtBusNumIdent.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@NumeroIdentificacion", Me.txtBusNumIdent.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@NumeroIdentificacion", DBNull.Value)
                    End If
                    If Me.txtApellidosN.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@ApellidosNombres", Me.txtApellidosN.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@ApellidosNombres", DBNull.Value)
                    End If
                    If Me.txtEmailJefe.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@EmailJefe", Me.txtEmailJefe.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@EmailJefe", DBNull.Value)
                    End If
                    If Me.txtIdentificacionJefe.Text.Trim() <> "" Then
                        cmd.Parameters.AddWithValue("@IdentificacionJefe", Me.txtIdentificacionJefe.Text.Trim())
                    Else
                        cmd.Parameters.AddWithValue("@IdentificacionJefe", DBNull.Value)
                    End If

                    Dim adapter As New SqlDataAdapter(cmd)
                    ds = New DataSet()
                    adapter.Fill(ds)
                    If ds.Tables(0).Rows.Count = 0 Then
                        reportarAdvertencia("No existe ningún tipo de empleados que cumpla las condiciones de búsqueda.")
                        Exit Sub
                    End If
                    Me.grdConfi.DataSource = ds
                    Me.grdConfi.DataBind()
                End Using
            End Using
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


    Protected Sub imgbttDetalleSeleccion_Click(noRadicacion As String, numeroIdent As String)
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Using cn As New SqlConnection(connectionString)
            cn.Open()
            Dim selectQuery As String = "
                SELECT *                 
                FROM empleados_form 
                    WHERE NUMERO_IDENTIFICACION = @NUMERO_IDENTIFICACION"
            Using cmd As New SqlCommand(selectQuery, cn)
                cmd.Parameters.AddWithValue("@NUMERO_IDENTIFICACION", numeroIdent)
                Using dr As SqlDataReader = cmd.ExecuteReader()
                    If dr.Read() Then
                        hfNoRadicacion.Value = noRadicacion
                        hfNumeroIdent.Value = numeroIdent
                        txtIDENTIFICACION.Text = dr("NUMERO_IDENTIFICACION").ToString()
                    End If
                End Using
            End Using
        End Using
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal", "document.getElementById('modalEditar').classList.add('show'); document.getElementById('modalEditar').style.display='flex';", True)

    End Sub
    Protected Sub btnActualizarModal_Click(sender As Object, e As EventArgs)
        Try
            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@NUMERO_IDENTIFICACION", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@APELLIDOS_NOMBRES", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@TELEFONO", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@EMAIL", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@EMAIL_JEFE", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@IDENTIFICACION_JEFE", txtIDENTIFICACION.Text.Trim()))
            Dim diasCalculados As Integer = 0
            Dim fecIniCalc As Date
            Dim fecFinCalc As Date

            If Date.TryParse(txtModalFechaIni.Text, fecIniCalc) AndAlso
               Date.TryParse(txtModalFechaFin.Text, fecFinCalc) AndAlso
               fecFinCalc >= fecIniCalc Then
                diasCalculados = (fecFinCalc - fecIniCalc).Days + 1
                txtModalDias.Text = diasCalculados.ToString()
            Else
                If Not Integer.TryParse(txtModalDias.Text, diasCalculados) Then
                    diasCalculados = 0
                End If
            End If
            parametros.Add(New SqlParameter("@NUMERO_IDENTIFICACION", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@APELLIDOS_NOMBRES", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@TELEFONO", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@EMAIL", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@EMAIL_JEFE", txtIDENTIFICACION.Text.Trim()))
            parametros.Add(New SqlParameter("@IDENTIFICACION_JEFE", txtIDENTIFICACION.Text.Trim()))
            Dim dsResultado = cls.EjecutarSPConResultado("SP_ActualizarEmpleado", parametros)
            If dsResultado.Tables.Count > 0 AndAlso dsResultado.Tables(0).Rows.Count > 0 Then
                Dim resultado As DataRow = dsResultado.Tables(0).Rows(0)
                Dim exito As Boolean = CBool(resultado("Exito"))
                Dim mensaje As String = resultado("Mensaje").ToString()
                If exito Then
                    Dim script As String = String.Format(
                    "document.getElementById('modalEditar').classList.remove('show'); " &
                    "alert(' {0}');",
                   mensaje.Replace("'", "\'"))
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaExito", script, True)
                    CargarGridFormularios(CDate(txtFecDesde.Text), CDate(txtFecHasta.Text), txtModalNIT.Text)
                    RegistrarLog($"Registro actualizado exitosamente: {hfNoRadicacion.Value} - {txtIDENTIFICACION.Text}",
                       "INFO",
                       Session("usuario").ToString(),
                       "ActualizarRegistro",
                       hfNoRadicacion.Value)
                Else

                    Dim script As String = String.Format(
                    "alert(' Error: {0}');",
                    mensaje.Replace("'", "\'"))
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaError", script, True)
                    RegistrarLog($"Error al actualizar {hfNoRadicacion.Value}: {mensaje}",
                       "ERROR",
                       Session("usuario").ToString(),
                       "ActualizarRegistro",
                       hfNoRadicacion.Value)
                End If
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaNoRespuesta",
                "alert(' No se obtuvo respuesta del procedimiento almacenado');", True)
            End If
        Catch ex As Exception
            Dim mensajeError As String = ex.Message.Replace("'", "\'").Replace(vbCrLf, " ").Replace(vbLf, " ")
            Dim script As String = String.Format("alert(' Error al actualizar registro: {0}');", mensajeError)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alertaExcepcion", script, True)
            RegistrarLog($"Error crítico en btnActualizarModal_Click: {ex.Message} | StackTrace: {ex.StackTrace}",
               "ERROR",
               Session("usuario").ToString(),
               "ActualizarRegistro",
               If(hfNoRadicacion.Value IsNot Nothing, hfNoRadicacion.Value, ""))
        End Try
    End Sub


    Protected Sub btnLimpiar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLimpiar.Click
        Try
            txtBusNumIdent.Text = String.Empty
            txtApellidosN.Text = String.Empty
            txtEmail.Text = String.Empty
            txtEmailJefe.Text = String.Empty
            txtIdentificacionJefe.Text = String.Empty
            cargarListado()
        Catch ex As Exception
            reportarError("Error al limpiar filtros: " & ex.Message)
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