Partial Class ListadoAuditoria

    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then
            CargarLogs()
        End If
    End Sub

    Private Sub CargarLogs()
        Try
            sql = "select * from AUDITORIA_ACCIONES_USUARIO order by FECHA desc"
            ds = cls.CrearDS(sql)

            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                gvLogs.DataSource = ds
                gvLogs.DataBind()
            Else
                gvLogs.DataSource = Nothing
                gvLogs.DataBind()
                lblMensaje.Text = "No se encontraron registros."
            End If

        Catch ex As Exception
            lblMensaje.Text = "Error al cargar los logs: " & ex.Message
        End Try
    End Sub

    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            Dim filtroUsuario As String = txtBusUsuario.Text.Trim()
            Dim filtroFecha As String = txtBusFecha.Text.Trim()

            ' Consulta base SIN ORDER BY aún
            Dim sql As String = "SELECT * FROM AUDITORIA_ACCIONES_USUARIO"

            ' Construir condiciones WHERE
            Dim condiciones As New List(Of String)()

            If Not String.IsNullOrEmpty(filtroUsuario) Then
                condiciones.Add("USUARIO LIKE '%" & filtroUsuario & "%'")
            End If

            If Not String.IsNullOrEmpty(filtroFecha) Then
                condiciones.Add("CONVERT(date, FECHA) = '" & filtroFecha & "'")
            End If

            ' Agregar WHERE si hay condiciones
            If condiciones.Count > 0 Then
                sql &= " WHERE " & String.Join(" AND ", condiciones)
            End If

            ' Agregar ORDER BY al final
            sql &= " ORDER BY FECHA DESC"

            ds = cls.CrearDS(sql)

            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                gvLogs.DataSource = ds
                gvLogs.DataBind()
                lblMensaje.Text = ""
            Else
                gvLogs.DataSource = Nothing
                gvLogs.DataBind()
                lblMensaje.Text = "No se encontraron resultados."
            End If

        Catch ex As Exception
            lblMensaje.Text = "Error al buscar en los logs: " & ex.Message
        End Try
    End Sub

    ' Método para paginar el GridView
    Protected Sub gvLogs_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        gvLogs.PageIndex = e.NewPageIndex
        CargarLogs()
    End Sub

End Class
