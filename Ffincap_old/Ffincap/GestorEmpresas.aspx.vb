Imports System.Data.SqlClient

Public Class GestorEmpresas
    Inherits System.Web.UI.Page
    Dim cls As New clsDatos
    Dim sql As String
    Dim sqlLog As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
    Private ReadOnly codigosFundacion As New List(Of Integer) From {
        3, 5, 8, 7, 10, 11, 28, 12, 13, 18, 24, 19, 20, 21, 22, 23, 99, 1, 35, 31
    }
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                EvaluarRedireccionPorEmpresa()
            End If
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub EvaluarRedireccionPorEmpresa()
        Try
            Dim idEmpresa As Integer = If(Session("EMPRESA") IsNot Nothing, CInt(Session("EMPRESA")), 0)
            If codigosFundacion.Contains(idEmpresa) Then
                Response.Redirect("ProcesoDriveFundacion.aspx")
            ElseIf idEmpresa = 9 Then
                Response.Redirect("GestionarFormWeb.aspx")
            ElseIf idEmpresa = 30 Then
                Response.Redirect("ProcesoDriveSai.aspx")
            ElseIf idEmpresa = 34 Then
                Response.Redirect("ProcesoDriveTalma.aspx")
            ElseIf idEmpresa = 32 Then
                Response.Redirect("ProcesoDriveQuala.aspx")
            ElseIf idEmpresa = 17 Then
                Response.Redirect("ProcesoDriveDavita.aspx")
            Else
                CargarEmpresas()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub CargarEmpresas()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String
                Dim cmd As New SqlCommand()
                cmd.Connection = con
                Dim idPerfil As Integer = If(Session("idperfil") IsNot Nothing, CInt(Session("idperfil")), 0)
                Dim idEmpresa As Integer = If(Session("EMPRESA") IsNot Nothing, CInt(Session("EMPRESA")), 0)
                If idPerfil = 4 Then
                    sql = "SELECT UPPER(EMPRESA) AS EMPRESA, NIT FROM EMPRESAS WHERE codemp = @empresa ORDER BY EMPRESA"
                    cmd.Parameters.AddWithValue("@empresa", idEmpresa)
                ElseIf idPerfil = 4 AndAlso idEmpresa = 2 Then
                    sql = "SELECT UPPER(EMPRESA) AS EMPRESA, NIT FROM EMPRESAS WHERE codemp IN ('3','5','8','7','10','11','28','12','13','18','24','19','20','21','22','23','99','1','35','31') ORDER BY EMPRESA"
                ElseIf idEmpresa = 2 Then
                    sql = "SELECT UPPER(EMPRESA) AS EMPRESA, NIT FROM EMPRESAS WHERE codemp IN ('3','5','8','7','10','11','28','12','13','18','24','19','20','21','22','23','99','1','35','31') ORDER BY EMPRESA"
                Else
                    sql = "SELECT UPPER(EMPRESA) AS EMPRESA, NIT FROM EMPRESAS ORDER BY EMPRESA"
                End If
                cmd.CommandText = sql
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"
                ddlEMPRESA.DataValueField = "NIT"
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("--Seleccionar EMPRESA--", ""))
        Catch ex As Exception
            reportarError("Error al cargar EPS: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            CargarGestor()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub CargarGestor()
        Try
            Dim nitSeleccionado As String = ddlEMPRESA.SelectedValue.Trim()
            If String.IsNullOrEmpty(nitSeleccionado) Then
                reportarAdvertencia("Por favor seleccione una empresa.")
                Exit Sub
            End If
            Dim nitsFundacion As New List(Of String) From {
           "800070965", "800226175", "830054090", "830501720", "860007335", "860013626", "860079456", "860501448", "860502036", "890300383", "900164089", "900716160", "900780571", "901040215", "901043534", "901196014", "901489480", "901521912", "901528731"
        }

            If nitSeleccionado = "892400643" Then
                Response.Redirect("ProcesoDriveSai.aspx")
            ElseIf nitSeleccionado = "800106962" Then
                Response.Redirect("ProcesoDriveOMNITEMPUS.aspx")
            ElseIf nitsFundacion.Contains(nitSeleccionado) Then
                Response.Redirect("ProcesoDriveFundacion.aspx")
            ElseIf nitSeleccionado = "860015536" Then
                Response.Redirect("GestionarFormWeb.aspx")
            ElseIf nitSeleccionado = "800139545" Then
                Response.Redirect("ProcesoDriveTalma.aspx")
            ElseIf nitSeleccionado = "860074450" Then
                Response.Redirect("ProcesoDriveQuala.aspx")
            ElseIf nitSeleccionado = "900532504" Then
                Response.Redirect("ProcesoDriveDavita.aspx")
            Else
                reportarAdvertencia("La empresa seleccionada no tiene un proceso asignado.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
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