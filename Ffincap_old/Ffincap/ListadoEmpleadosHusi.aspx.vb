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
        If Request.QueryString("vistaPDF") = "true" Then Return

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
                Dim numeroIdent As String = DataBinder.Eval(e.Row.DataItem, "NUMERO_IDENTIFICACION").ToString()
                Dim numeroRadicacion As String = DataBinder.Eval(e.Row.DataItem, "NO_RADICACION").ToString()

                Dim shareClient As New ShareClient(connectionStringAzure, shareName)
                Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient($"{nit}/{numeroIdent}")
                Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numeroRadicacion & ".pdf")

                Dim btnUnirYDescargarPdfs As ImageButton = CType(e.Row.FindControl("UnirYDescargarPdfs"), ImageButton)
                If btnUnirYDescargarPdfs IsNot Nothing Then
                    Try
                        btnUnirYDescargarPdfs.Visible = fileClient.Exists()
                    Catch
                        btnUnirYDescargarPdfs.Visible = False
                    End Try
                End If
            Catch
                ' silencioso por fila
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
                        ' Guardar en hidden field para postback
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

        ' Abrir modal
        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirModal",
        "var m=document.getElementById('modalEditar');" &
        "m.classList.add('show'); m.style.display='flex';", True)
    End Sub

    Protected Sub btnActualizarModal_Click(sender As Object, e As EventArgs)
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()


            Dim numeroIdentEmpleado As String = hfNumeroIdent.Value
            If String.IsNullOrEmpty(numeroIdentEmpleado) AndAlso Session("empleadoEditando") IsNot Nothing Then
                numeroIdentEmpleado = Session("empleadoEditando").ToString()
            End If
            If String.IsNullOrEmpty(numeroIdentEmpleado) Then
                reportarError("Error: no se pudo identificar el empleado a actualizar.")
                Exit Sub
            End If
            If txtModalApellidosNombres.Text.Trim() = "" Then
                reportarError("El campo Apellidos y Nombres es obligatorio.")
                GoTo ReabrirModal
            End If
            If txtModalEmail.Text.Trim() = "" Then
                reportarError("El campo Email es obligatorio.")
                GoTo ReabrirModal
            End If


            Using cn As New SqlConnection(connectionString)
                cn.Open()
                Using cmd As New SqlCommand("SP_ActualizarEmpleado", cn)
                    cmd.CommandType = CommandType.StoredProcedure

                    cmd.Parameters.AddWithValue("@NUMERO_IDENTIFICACION", hfNumeroIdent.Value)
                    cmd.Parameters.AddWithValue("@APELLIDOS_NOMBRES", txtModalApellidosNombres.Text.Trim())
                    cmd.Parameters.AddWithValue("@TELEFONO", txtModalTelefono.Text.Trim())
                    cmd.Parameters.AddWithValue("@EMAIL", txtModalEmail.Text.Trim())
                    cmd.Parameters.AddWithValue("@EMAIL_JEFE", txtModalEmailJefe.Text.Trim())
                    cmd.Parameters.AddWithValue("@IDENTIFICACION_JEFE",
                    If(txtModalIdentJefe.Text.Trim() = "",
                       CObj(DBNull.Value),
                       CObj(txtModalIdentJefe.Text.Trim())))

                    cmd.ExecuteNonQuery()
                End Using
            End Using

            reportarExito("Empleado actualizado correctamente.")
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "cerrarModalOk",
            "cerrarModal();", True)
            cargarListado()
            Return

ReabrirModal:
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "reabrirModal",
            "var m=document.getElementById('modalEditar');" &
            "m.classList.add('show'); m.style.display='flex';", True)

        Catch ex As Exception
            reportarError("Error al actualizar: " & ex.Message)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "reabrirModalEx",
            "var m=document.getElementById('modalEditar');" &
            "m.classList.add('show'); m.style.display='flex';", True)
        End Try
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
                        reportarAdvertencia("No existen empleados registrados.")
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
                    cmd.Parameters.AddWithValue("@NumeroIdentificacion",
                        If(Me.txtBusNumIdent.Text.Trim() <> "", CObj(Me.txtBusNumIdent.Text.Trim()), DBNull.Value))
                    cmd.Parameters.AddWithValue("@ApellidosNombres",
                        If(Me.txtApellidosN.Text.Trim() <> "", CObj(Me.txtApellidosN.Text.Trim()), DBNull.Value))
                    cmd.Parameters.AddWithValue("@Email",
                        If(Me.txtEmail.Text.Trim() <> "", CObj(Me.txtEmail.Text.Trim()), DBNull.Value))
                    cmd.Parameters.AddWithValue("@EmailJefe",
                        If(Me.txtEmailJefe.Text.Trim() <> "", CObj(Me.txtEmailJefe.Text.Trim()), DBNull.Value))
                    cmd.Parameters.AddWithValue("@IdentificacionJefe",
                        If(Me.txtIdentificacionJefe.Text.Trim() <> "", CObj(Me.txtIdentificacionJefe.Text.Trim()), DBNull.Value))

                    Dim adapter As New SqlDataAdapter(cmd)
                    ds = New DataSet()
                    adapter.Fill(ds)

                    If ds.Tables(0).Rows.Count = 0 Then
                        reportarAdvertencia("No existe ningún empleado que cumpla las condiciones de búsqueda.")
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
#End Region

#Region "Control Error - Advertencia"
    Private Sub reportarError(ByVal pi_sError As String)
        Me.lblError.Text = pi_sError
        Me.lblError.Visible = True
        Me.imgError.Visible = True
    End Sub
    Private Sub inicializarError()
        Me.lblError.Visible = False
        Me.imgError.Visible = False
    End Sub
    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        Me.lblAdvertencia.Text = pi_sMensaje
        Me.lblAdvertencia.Visible = True
        Me.imgAdvertencia.Visible = True
    End Sub
    Private Sub inicializarAdvertencia()
        Me.lblAdvertencia.Visible = False
        Me.imgAdvertencia.Visible = False
    End Sub
    Private Sub reportarExito(ByVal pi_sMensaje As String)
        Me.lblExito.Text = pi_sMensaje
        Me.lblExito.Visible = True
        Me.imgExito.Visible = True
    End Sub
    Private Sub inicializarExito()
        Me.lblExito.Visible = False
        Me.imgExito.Visible = False
    End Sub
#End Region

End Class