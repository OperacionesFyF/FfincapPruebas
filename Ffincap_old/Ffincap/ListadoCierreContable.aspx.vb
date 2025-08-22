Imports System.IO
Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports PdfSharp.Pdf.IO

Public Class ListadoCierreContable
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString


#End Region

#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Request.QueryString("vistaPDF") = "true" Then
            MostrarPdfDesdeAzure()
            Return
        End If


        If Request.QueryString("vistaExcel") = "true" Then
            MostrarexcelDesdeAzure()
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


    Private Sub MostrarPdfDesdeAzure()
        Try
            Dim nit As String = Request.QueryString("nit")
            Dim URL_ARCHIVO As String = Request.QueryString("URL_ARCHIVO")
            Dim NOMBRE_ARCHIVO As String = Request.QueryString("NOMBRE_ARCHIVO")

            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(URL_ARCHIVO) OrElse String.IsNullOrEmpty(NOMBRE_ARCHIVO) Then
                Throw New Exception("Parámetros inválidos.")
            End If

            Dim rutaDirectorio As String = Path.GetDirectoryName(URL_ARCHIVO).Replace("\", "/")
            Dim nombreArchivo As String = Path.GetFileName(URL_ARCHIVO)

            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"

            Dim shareClient As New ShareClient(connectionString, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(rutaDirectorio)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(nombreArchivo)

            If fileClient.Exists() Then
                Dim downloadResponse = fileClient.Download()

                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", $"inline; filename={nombreArchivo}")

                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using

                Response.Flush()
                HttpContext.Current.ApplicationInstance.CompleteRequest()
            Else
                Response.Write("<script>alert('El archivo PDF no se encontró.'); window.close();</script>")
            End If

        Catch ex As Exception
            Response.Write("<script>alert('Error al mostrar el PDF: " & ex.Message.Replace("'", "\'") & "'); window.close();</script>")
        End Try
    End Sub

    Private Sub MostrarexcelDesdeAzure()
        Try
            Dim nit As String = Request.QueryString("nit")
            Dim URL_ARCHIVO As String = Request.QueryString("URL_EXCEL")
            Dim NOMBRE_ARCHIVO As String = Request.QueryString("NOMBRE_EXCEL")

            If String.IsNullOrEmpty(nit) OrElse String.IsNullOrEmpty(URL_ARCHIVO) OrElse String.IsNullOrEmpty(NOMBRE_ARCHIVO) Then
                Throw New Exception("Parámetros inválidos.")
            End If

            Dim rutaDirectorio As String = URL_ARCHIVO.Substring(0, URL_ARCHIVO.LastIndexOf("/"))
            Dim nombreArchivo As String = URL_ARCHIVO.Substring(URL_ARCHIVO.LastIndexOf("/") + 1)

            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"

            Dim shareClient As New ShareClient(connectionString, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(rutaDirectorio)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(nombreArchivo)

            If Not fileClient.Exists().Value Then
                Response.Write("<script>alert('El archivo Excel no se encontró.'); window.close();</script>")
                Return
            End If


            Dim downloadResponse = fileClient.Download()
            Using memoryStream As New IO.MemoryStream()
                downloadResponse.Value.Content.CopyTo(memoryStream)
                memoryStream.Position = 0


                Response.Clear()
                Response.Buffer = True
                Response.BufferOutput = True
                Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                Response.AddHeader("Content-Disposition", $"attachment; filename=""{nombreArchivo}""")
                memoryStream.WriteTo(Response.OutputStream)
                Response.Flush()
                HttpContext.Current.ApplicationInstance.CompleteRequest()
            End Using

        Catch ex As Exception
            Response.Write("<script>alert('Error al mostrar el excel: " & ex.Message.Replace("'", "\'") & "'); window.close();</script>")
        End Try
    End Sub

    Protected Sub grdConfi_RowCommand(sender As Object, e As GridViewCommandEventArgs) Handles grdConfi.RowCommand
        If e.CommandName = "VerPDF" Then
            Try
                Dim args() As String = e.CommandArgument.ToString().Split("|"c)
                Dim nit As String = args(0)
                Dim urlArchivo As String = args(1)
                Dim nombreArchivo As String = args(2)

                Dim url As String = $"{Request.Url.AbsolutePath}?vistaPDF=true&nit={nit}&URL_ARCHIVO={urlArchivo}&NOMBRE_ARCHIVO={nombreArchivo}"
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "abrirPDF", $"window.open('{url}', '_blank');", True)

            Catch ex As Exception
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", $"alert('Error al abrir el PDF: {ex.Message.Replace("'", "\'")}');", True)
            End Try
        End If

        If e.CommandName = "vistaExcel" Then
            Try
                Dim args() As String = e.CommandArgument.ToString().Split("|"c)
                Dim nit As String = args(0)
                Dim urlArchivo As String = args(1)
                Dim nombreArchivo As String = args(2)

                Dim url As String = $"{Request.Url.AbsolutePath}?vistaExcel=true&nit={nit}&URL_EXCEL={urlArchivo}&NOMBRE_EXCEL={nombreArchivo}"
                Response.Redirect(url, False)

            Catch ex As Exception
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", $"alert('Error al abrir el Excel: {ex.Message.Replace("'", "\'")}');", True)
            End Try
        End If

    End Sub




#End Region

#Region "Funciones usuario"

    Private Sub cargarListado()
        Try

            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró la empresa.")
                Exit Sub
            End If

            Dim nit As String = ds.Tables(0).Rows(0)("NIT").ToString()

            sql = "SELECT TOP 100 * FROM " & database & "..CIERRES_CONTABLES WHERE NIT = '" & nit & "' ORDER BY FECHA_CIERRE DESC"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen cierres contables registradas.")
            End If


            grdConfi.DataSource = ds
            grdConfi.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub




    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim queryFinalBase As String
            sql = "SELECT NIT " &
            " FROM " & database & "..EMPRESAS " &
                " WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sql)
            nit = ds.Tables(0).Rows(0)("NIT").ToString()
            queryInicio = "SELECT TOP 200 * FROM " & database & ".. CIERRES_CONTABLES WHERE NIT = '" & nit & "' "
            queryInicioBase = "SELECT TOP 200 * FROM " & database & ".. CIERRES_CONTABLES WHERE NIT = '" & nit & "' "
            queryFinalBase = " ORDER BY FECHA_CIERRE DESC"
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " ID = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " ANIO= '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_CIERRE= '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_REGISTRO = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If

            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio & queryFinalBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún cierre contable que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            Else
                ds = cls.CrearDS(queryInicioBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún cierre contable que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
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