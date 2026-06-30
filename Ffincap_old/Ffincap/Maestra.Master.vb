Public Class Maestra
    Inherits System.Web.UI.MasterPage
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Session("Session_name") Is Nothing Then
                Response.Redirect("~/Login.aspx", False)
            End If
            If Session("MostrarMenu") = "1" Then
                cargarMenu()
                Me.lblUsuario.Text = Session("usuario")
                Me.lblRutaLogo.Text = Session("empresaNombre")
            End If
        Catch ex As Exception
        End Try
    End Sub
#End Region
    Private Sub cargarMenu()
        Try
            sql = "EXEC " & database & "..SPGETMENU '" & Session("idperfil") & "'"
            ds = cls.CrearDS(sql)
            Me.hdfMenuDescripcion.Value = ""
            Me.hdfMenuMenu.Value = ""
            Me.hdfMenuSubMenu.Value = ""
            Me.hdfMenuSubMenuSub.Value = ""
            Me.hdfMenuLink.Value = ""
            Me.hdfMenuOrden.Value = ""
            Me.hdfMenuSubOrden.Value = ""
            Me.hdfMenuSubOrdenSub.Value = ""
            Me.ImagenlogoEmpSel.ImageUrl = ""
            For i = 0 To ds.Tables(0).Rows.Count - 1
                Me.hdfMenuDescripcion.Value &= ds.Tables(0).Rows(i).Item("DESCRIPCION").ToString() & ";"
                Me.hdfMenuMenu.Value &= ds.Tables(0).Rows(i).Item("MENU").ToString() & ";"
                Me.hdfMenuSubMenu.Value &= ds.Tables(0).Rows(i).Item("SUBMENU").ToString() & ";"
                Me.hdfMenuSubMenuSub.Value &= ds.Tables(0).Rows(i).Item("SUBMENUSUB").ToString() & ";"
                Me.hdfMenuLink.Value &= ds.Tables(0).Rows(i).Item("LINK").ToString() & ";"
                Me.hdfMenuOrden.Value &= ds.Tables(0).Rows(i).Item("ORDEN").ToString() & ";"
                Me.hdfMenuSubOrden.Value &= ds.Tables(0).Rows(i).Item("SUBORDEN").ToString() & ";"
                Me.hdfMenuSubOrdenSub.Value &= ds.Tables(0).Rows(i).Item("SUBORDENSUB").ToString() & ";"
            Next
            Me.ImagenlogoEmpSel.Visible = False
            If Session("logoSeleccionado") <> "" Then
                Me.ImagenlogoEmpSel.ImageUrl = Session("logoSeleccionado")
                Me.ImagenlogoEmpSel.Visible = True
            End If
        Catch ex As Exception
        End Try
    End Sub
End Class