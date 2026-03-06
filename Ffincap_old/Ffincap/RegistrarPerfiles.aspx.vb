Public Class RegistrarPerfiles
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
            Dim idPerfil As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                CargarOpciones()
                idPerfil = Session("tipo")
                If idPerfil <> "" Then
                    Me.hdfPerfil.Value = idPerfil
                    cargardetalle()
                    Session.Remove("tipo")
                End If
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"

    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            If String.IsNullOrWhiteSpace(Me.txtCodPerfil.Text) OrElse
       String.IsNullOrWhiteSpace(Me.txtPerfil.Text) OrElse
       String.IsNullOrWhiteSpace(Me.txtEstado.Text) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If

            Dim idPerfil As String = Me.txtCodPerfil.Text
            Dim descripcion As String = Me.txtPerfil.Text.ToUpper()
            Dim estado As String = Me.txtEstado.Text
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "desconocido")
            Dim fechaSql As String = "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time')"

            If Me.hdfPerfil.Value = "0" OrElse String.IsNullOrEmpty(Me.hdfPerfil.Value) Then
                RegistrarPerfil(idPerfil, descripcion, estado, usuario, fechaSql)
                GuardarOpcionesSeleccionadas(idPerfil, usuario, fechaSql)
                reportarExito("Se registró correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoPerfiles.aspx'; }, 3000);", True)
            Else
                Dim idExistente As String = Me.hdfPerfil.Value
                ActualizarPerfil(idExistente, descripcion, estado, usuario, fechaSql)
                GuardarOpcionesSeleccionadas(idPerfil, usuario, fechaSql)
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoPerfiles.aspx'; }, 3000);", True)
            End If

            ocultarProcesamientoOk()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub RegistrarPerfil(id As String, descripcion As String, estado As String, usuario As String, fechaSql As String)
        Dim sqlInsert As String = $"INSERT INTO {database}..PERFILES (IDPERFIL, DESCRIPCION, ESTADO) " &
                              $"VALUES ('{id}', '{descripcion}', '{estado}')"
        cls.Ejecutar(sqlInsert)

        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           $"VALUES ('Nuevo perfil creado: IDPERFIL={id}, DESCRIPCION={descripcion}, ESTADO={estado}', " &
                           $"{fechaSql}, 'INFO', '{usuario}', 'RegistrarPerfil')"
        cls.Ejecutar(logSql)

    End Sub
    Private Sub ActualizarPerfil(id As String, descripcion As String, estado As String, usuario As String, fechaSql As String)
        Dim sqlUpdate As String = $"UPDATE {database}..PERFILES SET " &
                              $"DESCRIPCION = '{descripcion}', ESTADO = '{estado}' WHERE IDPERFIL = '{id}'"
        cls.Ejecutar(sqlUpdate)

        Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           $"VALUES ('Perfil actualizado: IDPERFIL={id}, NUEVA_DESCRIPCION={descripcion}, NUEVO_ESTADO={estado}', " &
                           $"{fechaSql}, 'INFO', '{usuario}', 'ActualizarPerfil')"
        cls.Ejecutar(logSql)
    End Sub
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..PERFILES" &
                " WHERE IDPERFIL = '" & Me.hdfPerfil.Value & "'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el perfil seleccionado.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoPerfiles.aspx'; }, 3000);", True)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            Dim idPerfil As Integer
            Dim nombrePerfil As String
            Dim estado As Integer


            sql = "SELECT * FROM " & database & "..PERFILES " &
              " WHERE IDPERFIL = '" & Me.hdfPerfil.Value & "'"
            ds = cls.CrearDS(sql)
            idPerfil = CInt(ds.Tables(0).Rows(0).Item("IDPERFIL"))
            nombrePerfil = ds.Tables(0).Rows(0).Item("DESCRIPCION").ToString
            estado = CInt(ds.Tables(0).Rows(0).Item("ESTADO"))

            Me.txtCodPerfil.Text = idPerfil
            Me.txtPerfil.Text = nombrePerfil
            Me.txtEstado.Text = estado

            Me.txtCodPerfil.Enabled = False
            Me.btnRegistrar.Text = "Actualizar"
            Me.btnEliminar.Visible = True
            CargarOpciones()
            Dim sqlOpcionesPerfil As String = $"SELECT IDOPCION FROM OPCIONESXPERFILES WHERE IDPERFIL = '{idPerfil}'"
            Dim dsOpcionesPerfil As DataSet = cls.CrearDS(sqlOpcionesPerfil)

            For Each row As DataRow In dsOpcionesPerfil.Tables(0).Rows
                Dim idOpcion As String = row("IDOPCION").ToString()
                For Each item As ListItem In chkOpciones.Items
                    If item.Value = idOpcion Then
                        item.Selected = True
                        Exit For
                    End If
                Next
            Next

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub CargarOpciones()
        Dim sql As String = "SELECT CONCAT (CAST (IDOPCION AS VARCHAR (5)),' - ',DESCRIPCION) AS LINK,IDOPCION  FROM OPCIONES ORDER BY IDOPCION"
        Dim ds As DataSet = cls.CrearDS(sql)
        Dim dt As DataTable = ds.Tables(0)

        chkOpciones.Items.Clear()
        For Each row As DataRow In dt.Rows
            Dim texto As String = If(String.IsNullOrWhiteSpace(row("LINK").ToString()), row("DESCRIPCION").ToString(), row("LINK").ToString())
            Dim item As New ListItem(texto, row("IDOPCION").ToString())
            chkOpciones.Items.Add(item)
        Next
    End Sub


    Private Sub GuardarOpcionesSeleccionadas(idPerfil As String, usuario As String, fechaSql As String)
        For Each item As ListItem In chkOpciones.Items
            If item.Selected Then
                Dim idOpcion As String = item.Value
                Dim sqlExiste As String = $"SELECT COUNT(*) AS Cantidad FROM OPCIONESXPERFILES WHERE IDPERFIL = '{idPerfil}' AND IDOPCION = '{idOpcion}'"
                Dim dsExiste As DataSet = cls.CrearDS(sqlExiste)
                Dim cantidad As Integer = Convert.ToInt32(dsExiste.Tables(0).Rows(0)("Cantidad"))
                If cantidad = 0 Then
                    Dim sqlInsert As String = $"INSERT INTO OPCIONESXPERFILES (IDPERFIL, IDOPCION, ESTADO) VALUES ('{idPerfil}', '{idOpcion}', '1')"
                    cls.Ejecutar(sqlInsert)

                    Dim logSql As String = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                                       $"VALUES ('Asociada opción IDOPCION={idOpcion} a IDPERFIL={idPerfil}', " &
                                       $"{fechaSql}, 'INFO', '{usuario}', 'GuardarOpcionesSeleccionadas')"
                    cls.Ejecutar(logSql)
                End If
            End If
        Next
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