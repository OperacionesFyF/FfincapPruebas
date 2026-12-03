Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Public Class ReporteIncapacidadesEstados
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds, ds2 As DataSet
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
                CargarEstado()
            End If
        Catch ex As Exception
            reportarError("Load2 - " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Private Sub CargarEstado()
        Try
            Dim perfilUsuario As Integer = 0
            If Session("idperfil") IsNot Nothing Then
                perfilUsuario = Convert.ToInt32(Session("idperfil"))
            End If

            Using con As New SqlConnection(connectionString)
                Dim sql As String = ""
                If perfilUsuario = 4 Then
                    sql = "SELECT ESTADO_INCAPACIDAD, UPPER(DESCIPCION_ESTADO_INCAPACIDAD) AS DESCIPCION_ESTADO_INCAPACIDAD 
                       FROM estados_incapacidad 
                       WHERE ESTADO_INCAPACIDAD = 3 
                       ORDER BY DESCIPCION_ESTADO_INCAPACIDAD;"
                Else
                    sql = "SELECT ESTADO_INCAPACIDAD, UPPER(DESCIPCION_ESTADO_INCAPACIDAD) AS DESCIPCION_ESTADO_INCAPACIDAD 
                       FROM estados_incapacidad 
                       WHERE ESTADO_INCAPACIDAD NOT IN (20, 8, 6) 
                       ORDER BY DESCIPCION_ESTADO_INCAPACIDAD;"
                End If

                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()

                cblEstados.DataSource = reader
                cblEstados.DataTextField = "DESCIPCION_ESTADO_INCAPACIDAD"
                cblEstados.DataValueField = "ESTADO_INCAPACIDAD"
                cblEstados.DataBind()

                reader.Close()
            End Using
        Catch ex As Exception
            reportarError("Error al cargar Estados: " & ex.Message)
        End Try
    End Sub


    Protected Sub btnBuscar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBuscar.Click
        Try
            ' --- Validar que al menos un estado esté seleccionado ---
            Dim estadosSeleccionados As New List(Of String)()
            For Each item As ListItem In cblEstados.Items
                If item.Selected Then
                    estadosSeleccionados.Add(item.Value)
                End If
            Next

            If estadosSeleccionados.Count = 0 Then
                reportarAdvertencia("Debe seleccionar al menos un estado.")
                Exit Sub
            End If

            Dim codemp As String = Session("empresa")?.ToString().Trim()
            Dim Email As String = Session("Email")?.ToString().Trim()
            Dim nit As String = ""

            Dim sqlNIT As String = "SELECT NIT FROM " & database & "..empresas WHERE CODEMP = '" & codemp & "'"
            Dim dsNIT As DataSet = cls.CrearDS(sqlNIT)
            If dsNIT IsNot Nothing AndAlso dsNIT.Tables.Count > 0 AndAlso dsNIT.Tables(0).Rows.Count > 0 Then
                nit = dsNIT.Tables(0).Rows(0)("NIT").ToString().Trim()
            End If

            Dim parametros As New Dictionary(Of String, Object)
            parametros.Add("FI", txtFechaInicial.Text.Trim())
            parametros.Add("FF", txtFechaFinal.Text.Trim())
            parametros.Add("NUMEROIDENTIFICACION", txtNumeroIdentificacion.Text.Trim())

            ' --- Estados como cadena separada por comas ---
            parametros.Add("ESTADO", String.Join(",", estadosSeleccionados))

            Dim codempresaFinal As String = ""
            Select Case nit
                Case "2"
                    parametros.Add("Fundacion", "True")
                    codempresaFinal = ""
                Case "1"
                    parametros.Add("Fundacion", "False")
                    codempresaFinal = ""
                Case Else
                    parametros.Add("Fundacion", "False")
                    codempresaFinal = codemp
            End Select

            parametros.Add("CODEMPRESA", codempresaFinal)

            Session("ReportePath") = "/FFincap/InformeEstados"
            Session("ParametrosReporte") = parametros
            Response.Redirect("~/frmReporte.aspx", False)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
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