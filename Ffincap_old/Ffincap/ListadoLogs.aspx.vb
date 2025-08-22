Imports System.Data
Imports System.Data.SqlClient
Imports System.Configuration

Partial Class ListadoLogs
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

    ' Método para cargar todos los logs en el GridView
    Private Sub CargarLogs()
        Try
            sql = "SELECT Id, log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR FROM Logs ORDER BY Fecha DESC"
            ds = cls.CrearDS(sql) ' Se usa CrearDS para obtener un DataSet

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

    ' Método para buscar en los logs
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            Dim filtroRad As String = txtBusNumRad.Text.Trim()
            Dim filtroIdent As String = txtBusNumIdent.Text.Trim()
            Dim filtroUsuario As String = txtBusUsuario.Text.Trim()
            Dim filtroFecha As String = txtBusFecha.Text.Trim()

            sql = "SELECT Id, log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR FROM Logs WHERE 1=1"

            If Not String.IsNullOrEmpty(filtroRad) Then
                sql &= " AND IDENTIFICADOR LIKE '%" & filtroRad & "%'"
            End If

            If Not String.IsNullOrEmpty(filtroIdent) Then
                sql &= " AND IDENTIFICADOR LIKE '%" & filtroIdent & "%'"
            End If

            If Not String.IsNullOrEmpty(filtroUsuario) Then
                sql &= " AND USUARIO LIKE '%" & filtroUsuario & "%'"
            End If

            If Not String.IsNullOrEmpty(filtroFecha) Then
                sql &= " AND CONVERT(date, Fecha) = '" & filtroFecha & "'"
            End If

            ds = cls.CrearDS(sql) ' Se usa CrearDS para obtener un DataSet

            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                gvLogs.DataSource = ds
                gvLogs.DataBind()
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
