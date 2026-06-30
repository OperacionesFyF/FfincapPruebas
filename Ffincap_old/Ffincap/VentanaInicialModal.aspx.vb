Public Class VentanaInicialModal
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                sql = "SELECT EMPRESA " &
      "FROM " & database & "..EMPRESAS " &
      "WHERE CODEMP IN (" & Session("EmpresaSelec") & ") " &
      "ORDER BY " &
      "CASE WHEN NIT = '1' THEN 0 WHEN ISNUMERIC(SUBSTRING(EMPRESA, 1, 1)) = 1 THEN 2 ELSE 1 END, EMPRESA ASC "
                ds = cls.CrearDS(sql)
                Me.ddlEmpresa.DataSource = ds
                Me.ddlEmpresa.DataTextField = "EMPRESA"
                Me.ddlEmpresa.DataBind()
            End If
        Catch ex As Exception
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnSeleccionar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnSeleccionar.Click
        Try
            sql = "SELECT NIT,CODEMP,RUTALOGO ,empresa FROM " & database & "..EMPRESAS " &
                    " WHERE EMPRESA = '" & Me.ddlEmpresa.SelectedValue.Trim() & "'"
            ds = cls.CrearDS(sql)
            Session("empresa") = ds.Tables(0).Rows(0)("CODEMP").ToString()
            Session("logoSeleccionado") = ds.Tables(0).Rows(0)("RUTALOGO").ToString()
            Session("empresaNombre") = ds.Tables(0).Rows(0)("empresa").ToString()
            Response.Redirect("~/Inicial.aspx", False)
        Catch ex As Exception
            'reportarError(ex.Message)
        End Try
    End Sub
#End Region
End Class
