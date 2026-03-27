Imports System.Data.SqlClient
Public Class RegistrarPerfiles
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim databaseO As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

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
            ' Validar campos obligatorios básicos
            If String.IsNullOrWhiteSpace(Me.txtCodPerfil.Text) OrElse
           String.IsNullOrWhiteSpace(Me.txtPerfil.Text) OrElse
           String.IsNullOrWhiteSpace(Me.txtEstado.Text) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If

            ' Validar que al menos un día esté seleccionado
            If Not chkLunes.Checked AndAlso Not chkMartes.Checked AndAlso
           Not chkMiercoles.Checked AndAlso Not chkJueves.Checked AndAlso
           Not chkViernes.Checked AndAlso Not chkSabado.Checked AndAlso
           Not chkDomingo.Checked Then
                reportarAdvertencia("Debe seleccionar al menos un día de la semana.")
                Exit Sub
            End If

            ' Validar horas
            If String.IsNullOrWhiteSpace(txtHoraInicio.Text) Then
                reportarAdvertencia("Debe ingresar la hora de inicio.")
                Exit Sub
            End If

            If String.IsNullOrWhiteSpace(txtHoraFin.Text) Then
                reportarAdvertencia("Debe ingresar la hora de fin.")
                Exit Sub
            End If

            ' Validar que hora fin sea mayor que hora inicio
            Dim horaInicioTime As TimeSpan = TimeSpan.Parse(txtHoraInicio.Text)
            Dim horaFinTime As TimeSpan = TimeSpan.Parse(txtHoraFin.Text)

            If horaFinTime <= horaInicioTime Then
                reportarAdvertencia("La hora fin debe ser mayor que la hora inicio.")
                Exit Sub
            End If

            Dim idPerfil As String = Me.txtCodPerfil.Text
            Dim descripcion As String = Me.txtPerfil.Text.ToUpper()
            Dim estado As String = Me.txtEstado.Text
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "desconocido")
            Dim fechaSql As String = "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time')"

            If Me.hdfPerfil.Value = "0" OrElse String.IsNullOrEmpty(Me.hdfPerfil.Value) Then
                RegistrarPerfil(idPerfil, descripcion, estado, usuario, fechaSql)
                reportarExito("Se registró correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay",
                "setTimeout(function() { window.location.href = 'ListadoPerfiles.aspx'; }, 3000);", True)
            Else
                Dim idExistente As String = Me.hdfPerfil.Value
                ActualizarPerfil(idExistente, descripcion, estado, usuario, fechaSql)
                reportarExito("Se actualizó correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay",
                "setTimeout(function() { window.location.href = 'ListadoPerfiles.aspx'; }, 3000);", True)
            End If

            ocultarProcesamientoOk()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub RegistrarPerfil(id As String, descripcion As String, estado As String,
                           usuario As String, fechaSql As String)

        Using conn As New SqlConnection(databaseO)
            conn.Open()
            Dim transaction As SqlTransaction = conn.BeginTransaction()

            Try
                ' 1. Insertar en PERFILES
                Dim sqlInsert As String = "INSERT INTO PERFILES (IDPERFIL, DESCRIPCION, ESTADO) " &
                                  "VALUES (@id, @descripcion, @estado)"

                Using cmd As New SqlCommand(sqlInsert, conn, transaction)
                    cmd.Parameters.AddWithValue("@id", id)
                    cmd.Parameters.AddWithValue("@descripcion", descripcion)
                    cmd.Parameters.AddWithValue("@estado", estado)
                    cmd.ExecuteNonQuery()
                End Using

                ' 2. Insertar en HorariosAcceso
                Dim sqlInsertH As String = "
            INSERT INTO HorariosAcceso (
                IDPERFIL, 
                HoraInicio, 
                HoraFin, 
                Lunes, 
                Martes, 
                Miércoles, 
                Jueves, 
                Viernes, 
                Sábado, 
                Domingo, 
                Activo
            ) VALUES (
                @id, 
                @horaInicio, 
                @horaFin, 
                @lunes, 
                @martes, 
                @miercoles, 
                @jueves, 
                @viernes, 
                @sabado, 
                @domingo, 
                @activo
            )"

                Using cmd As New SqlCommand(sqlInsertH, conn, transaction)
                    cmd.Parameters.AddWithValue("@id", id)
                    cmd.Parameters.AddWithValue("@horaInicio", txtHoraInicio.Text)
                    cmd.Parameters.AddWithValue("@horaFin", txtHoraFin.Text)
                    cmd.Parameters.AddWithValue("@lunes", If(chkLunes.Checked, 1, 0))
                    cmd.Parameters.AddWithValue("@martes", If(chkMartes.Checked, 1, 0))
                    cmd.Parameters.AddWithValue("@miercoles", If(chkMiercoles.Checked, 1, 0))
                    cmd.Parameters.AddWithValue("@jueves", If(chkJueves.Checked, 1, 0))
                    cmd.Parameters.AddWithValue("@viernes", If(chkViernes.Checked, 1, 0))
                    cmd.Parameters.AddWithValue("@sabado", If(chkSabado.Checked, 1, 0))
                    cmd.Parameters.AddWithValue("@domingo", If(chkDomingo.Checked, 1, 0))
                    cmd.Parameters.AddWithValue("@activo", estado)
                    cmd.ExecuteNonQuery()
                End Using

                ' 3. Insertar las opciones seleccionadas
                GuardarOpcionesSeleccionadasEnTransaccion(id, usuario, fechaSql, conn, transaction)

                ' 4. Log de la operación
                Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                               "VALUES (@mensaje, " & fechaSql & ", 'INFO', @usuario, 'RegistrarPerfil')"

                Using cmd As New SqlCommand(logSql, conn, transaction)
                    Dim diasTexto As String = ObtenerDiasSeleccionadosTexto()
                    Dim mensaje As String = $"Nuevo perfil creado: IDPERFIL={id}, DESCRIPCION={descripcion}, " &
                                   $"ESTADO={estado}, HORARIO={txtHoraInicio.Text}-{txtHoraFin.Text}, DIAS={diasTexto}"

                    cmd.Parameters.AddWithValue("@mensaje", mensaje)
                    cmd.Parameters.AddWithValue("@usuario", usuario)
                    cmd.ExecuteNonQuery()
                End Using

                transaction.Commit()

            Catch ex As Exception
                transaction.Rollback()
                Throw
            End Try
        End Using
    End Sub

    Private Sub ActualizarPerfil(id As String, descripcion As String, estado As String,
                            usuario As String, fechaSql As String)

        Using conn As New SqlConnection(databaseO)
            conn.Open()
            Dim transaction As SqlTransaction = conn.BeginTransaction()

            Try
                ' 1. Actualizar PERFILES
                Dim sqlUpdate As String = "UPDATE PERFILES SET DESCRIPCION = @descripcion, ESTADO = @estado " &
                                  "WHERE IDPERFIL = @id"

                Using cmd As New SqlCommand(sqlUpdate, conn, transaction)
                    cmd.Parameters.AddWithValue("@id", id)
                    cmd.Parameters.AddWithValue("@descripcion", descripcion)
                    cmd.Parameters.AddWithValue("@estado", estado)
                    cmd.ExecuteNonQuery()
                End Using

                ' 2. Verificar si ya existe un horario para este perfil
                Dim sqlCheck As String = "SELECT COUNT(*) FROM HorariosAcceso WHERE IDPERFIL = @id"
                Dim existeHorario As Integer = 0

                Using cmd As New SqlCommand(sqlCheck, conn, transaction)
                    cmd.Parameters.AddWithValue("@id", id)
                    existeHorario = CInt(cmd.ExecuteScalar())
                End Using

                If existeHorario > 0 Then
                    ' Actualizar horario existente
                    Dim sqlUpdateH As String = "
                UPDATE HorariosAcceso SET 
                    HoraInicio = @horaInicio,
                    HoraFin = @horaFin,
                    Lunes = @lunes,
                    Martes = @martes,
                    Miércoles = @miercoles,
                    Jueves = @jueves,
                    Viernes = @viernes,
                    Sábado = @sabado,
                    Domingo = @domingo,
                    Activo = @activo
                WHERE IDPERFIL = @id"

                    Using cmd As New SqlCommand(sqlUpdateH, conn, transaction)
                        cmd.Parameters.AddWithValue("@id", id)
                        cmd.Parameters.AddWithValue("@horaInicio", txtHoraInicio.Text)
                        cmd.Parameters.AddWithValue("@horaFin", txtHoraFin.Text)
                        cmd.Parameters.AddWithValue("@lunes", If(chkLunes.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@martes", If(chkMartes.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@miercoles", If(chkMiercoles.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@jueves", If(chkJueves.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@viernes", If(chkViernes.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@sabado", If(chkSabado.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@domingo", If(chkDomingo.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@activo", estado)
                        cmd.ExecuteNonQuery()
                    End Using
                Else
                    ' Insertar nuevo horario
                    Dim sqlInsertH As String = "
                INSERT INTO HorariosAcceso (
                    IDPERFIL, HoraInicio, HoraFin, 
                    Lunes, Martes, Miércoles, Jueves, Viernes, Sábado, Domingo, 
                    Activo
                ) VALUES (
                    @id, @horaInicio, @horaFin, 
                    @lunes, @martes, @miercoles, @jueves, @viernes, @sabado, @domingo, 
                    @activo
                )"

                    Using cmd As New SqlCommand(sqlInsertH, conn, transaction)
                        cmd.Parameters.AddWithValue("@id", id)
                        cmd.Parameters.AddWithValue("@horaInicio", txtHoraInicio.Text)
                        cmd.Parameters.AddWithValue("@horaFin", txtHoraFin.Text)
                        cmd.Parameters.AddWithValue("@lunes", If(chkLunes.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@martes", If(chkMartes.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@miercoles", If(chkMiercoles.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@jueves", If(chkJueves.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@viernes", If(chkViernes.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@sabado", If(chkSabado.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@domingo", If(chkDomingo.Checked, 1, 0))
                        cmd.Parameters.AddWithValue("@activo", estado)
                        cmd.ExecuteNonQuery()
                    End Using
                End If

                ' 3. Actualizar las opciones seleccionadas
                ' Primero eliminar todas las opciones actuales del perfil
                Dim sqlDeleteOpciones As String = "DELETE FROM OPCIONESXPERFILES WHERE IDPERFIL = @id"
                Using cmd As New SqlCommand(sqlDeleteOpciones, conn, transaction)
                    cmd.Parameters.AddWithValue("@id", id)
                    cmd.ExecuteNonQuery()
                End Using

                ' Luego insertar las nuevas opciones seleccionadas
                GuardarOpcionesSeleccionadasEnTransaccion(id, usuario, fechaSql, conn, transaction)

                ' 4. Log de la operación
                Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                               "VALUES (@mensaje, " & fechaSql & ", 'INFO', @usuario, 'ActualizarPerfil')"

                Using cmd As New SqlCommand(logSql, conn, transaction)
                    Dim diasTexto As String = ObtenerDiasSeleccionadosTexto()
                    Dim mensaje As String = $"Perfil actualizado: IDPERFIL={id}, DESCRIPCION={descripcion}, " &
                                   $"ESTADO={estado}, HORARIO={txtHoraInicio.Text}-{txtHoraFin.Text}, DIAS={diasTexto}"

                    cmd.Parameters.AddWithValue("@mensaje", mensaje)
                    cmd.Parameters.AddWithValue("@usuario", usuario)
                    cmd.ExecuteNonQuery()
                End Using

                transaction.Commit()

            Catch ex As Exception
                transaction.Rollback()
                Throw
            End Try
        End Using
    End Sub

    ' Nuevo método para guardar opciones usando transacción
    Private Sub GuardarOpcionesSeleccionadasEnTransaccion(idPerfil As String, usuario As String,
                                                      fechaSql As String, conn As SqlConnection,
                                                      transaction As SqlTransaction)
        For Each item As ListItem In chkOpciones.Items
            If item.Selected Then
                Dim idOpcion As String = item.Value
                Dim sqlInsert As String = "INSERT INTO OPCIONESXPERFILES (IDPERFIL, IDOPCION, ESTADO) " &
                                     "VALUES (@idPerfil, @idOpcion, '1')"

                Using cmd As New SqlCommand(sqlInsert, conn, transaction)
                    cmd.Parameters.AddWithValue("@idPerfil", idPerfil)
                    cmd.Parameters.AddWithValue("@idOpcion", idOpcion)
                    cmd.ExecuteNonQuery()
                End Using

                ' Insertar log para cada opción
                Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                                  "VALUES (@mensaje, " & fechaSql & ", 'INFO', @usuario, 'GuardarOpcionesSeleccionadas')"

                Using cmd As New SqlCommand(logSql, conn, transaction)
                    cmd.Parameters.AddWithValue("@mensaje", $"Asociada opción IDOPCION={idOpcion} a IDPERFIL={idPerfil}")
                    cmd.Parameters.AddWithValue("@usuario", usuario)
                    cmd.ExecuteNonQuery()
                End Using
            End If
        Next
    End Sub


    Private Function ObtenerDiasSeleccionadosTexto() As String
        Dim dias As New List(Of String)

        If chkLunes.Checked Then dias.Add("L")
        If chkMartes.Checked Then dias.Add("M")
        If chkMiercoles.Checked Then dias.Add("X")
        If chkJueves.Checked Then dias.Add("J")
        If chkViernes.Checked Then dias.Add("V")
        If chkSabado.Checked Then dias.Add("S")
        If chkDomingo.Checked Then dias.Add("D")

        Return String.Join(",", dias)
    End Function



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
            Dim sqlHorario As String = "SELECT HoraInicio, HoraFin, Lunes, Martes, Miércoles, Jueves, Viernes, Sábado, Domingo " &
                                 "FROM HorariosAcceso WHERE IDPERFIL = '" & idPerfil & "'"
            Dim dsHorario As DataSet = cls.CrearDS(sqlHorario)

            If dsHorario IsNot Nothing AndAlso dsHorario.Tables.Count > 0 AndAlso dsHorario.Tables(0).Rows.Count > 0 Then
                Dim rowH As DataRow = dsHorario.Tables(0).Rows(0)

                Dim horaInicio As TimeSpan = CType(rowH("HoraInicio"), TimeSpan)
                Dim horaFin As TimeSpan = CType(rowH("HoraFin"), TimeSpan)
                txtHoraInicio.Text = horaInicio.ToString("hh\:mm")
                txtHoraFin.Text = horaFin.ToString("hh\:mm")

                chkLunes.Checked = (rowH("Lunes") IsNot DBNull.Value AndAlso CBool(rowH("Lunes")))
                chkMartes.Checked = (rowH("Martes") IsNot DBNull.Value AndAlso CBool(rowH("Martes")))
                chkMiercoles.Checked = (rowH("Miércoles") IsNot DBNull.Value AndAlso CBool(rowH("Miércoles")))
                chkJueves.Checked = (rowH("Jueves") IsNot DBNull.Value AndAlso CBool(rowH("Jueves")))
                chkViernes.Checked = (rowH("Viernes") IsNot DBNull.Value AndAlso CBool(rowH("Viernes")))
                chkSabado.Checked = (rowH("Sábado") IsNot DBNull.Value AndAlso CBool(rowH("Sábado")))
                chkDomingo.Checked = (rowH("Domingo") IsNot DBNull.Value AndAlso CBool(rowH("Domingo")))
            End If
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