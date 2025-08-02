Imports System
Imports System.Configuration
Imports System.Configuration.Provider
Imports System.Collections.Specialized
Imports System.Data
Imports System.Data.Sql
Imports System.Data.SqlClient
Imports System.Diagnostics
Imports System.Globalization
Imports System.Web.Security
Imports System.Web

Public NotInheritable Class Mr_Provider
	Inherits RoleProvider

	Private ReadOnly eventSource As String = "Mr_Provider"
	Private ReadOnly eventLog As String = "ERPTGDATAADMIN"
	Private ReadOnly exceptionMessage As String = "Ha ocurrido una excepción. Por favor revise el log de eventos."
	Private pConnectionStringSettings As ConnectionStringSettings
	Private ReadOnly MiBase As String = ConfigurationManager.AppSettings.Get("MyBase")
	Private connectionString As String
	Private pWriteExceptionsToEventLog As Boolean = False

	Public Property WriteExceptionsToEventLog As Boolean
		Get
			Return pWriteExceptionsToEventLog
		End Get
		Set(value As Boolean)
			pWriteExceptionsToEventLog = value
		End Set
	End Property

	Public Overrides Sub Initialize(name As String, config As NameValueCollection)
		If config Is Nothing Then Throw New ArgumentNullException("config")
		If name Is Nothing OrElse name.Length = 0 Then name = "Mr_Provider"

		If String.IsNullOrEmpty(config("description")) Then
			config.Remove("description")
			config.Add("description", "Role Provider TG")
		End If
		MyBase.Initialize(name, config)

		If config("applicationName") Is Nothing OrElse config("applicationName").Trim() = "" Then
			pApplicationName = System.Web.Hosting.HostingEnvironment.ApplicationVirtualPath
		Else
			pApplicationName = config("applicationName")
		End If

		If config("writeExceptionsToEventLog") IsNot Nothing Then
			If config("writeExceptionsToEventLog").ToUpper() = "TRUE" Then
				pWriteExceptionsToEventLog = True
			End If
		End If
		pConnectionStringSettings = ConfigurationManager.ConnectionStrings(config("connectionStringName"))

		If pConnectionStringSettings Is Nothing OrElse pConnectionStringSettings.ConnectionString.Trim() = "" Then
			Throw New ProviderException("La cadena de conexión no puede estar en blanco.")
		End If
		connectionString = pConnectionStringSettings.ConnectionString
	End Sub

	Private pApplicationName As String

	Public Overrides Property ApplicationName As String
		Get
			Return pApplicationName
		End Get
		Set(value As String)
			pApplicationName = value
		End Set
	End Property

	Public Overrides Sub AddUsersToRoles(usernames As String(), rolenames As String())
		For Each rolename As String In rolenames
			If Not RoleExists(rolename) Then
				Throw New ProviderException("El nombre del rol no se ha encontrado.")
			End If
		Next
		For Each username As String In usernames
			If username.Contains(",") Then
				Throw New ArgumentException("El nombre del usuario no puede contener comas.")
			End If
			For Each rolename As String In rolenames
				If IsUserInRole(username, rolename) Then
					Throw New ProviderException("El usuario ya pertenece al rol.")
				End If
			Next
		Next

		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Insert Into TbRol_Usuario (ROL_Codigo, USA_Codigo) Select Convert(BigInt, @RN), (Select USA_Codigo From TbUsuarioAplic Where USA_Alias =  @UN And CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));", conn)
		Dim userParm As SqlParameter = cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100)
		Dim roleParm As SqlParameter = cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3)
		Dim mBse As SqlParameter = cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50)
		Dim tran As SqlTransaction = Nothing
		Try
			conn.Open()
			tran = conn.BeginTransaction()
			cmd.Transaction = tran
			For Each username As String In usernames
				For Each rolename As String In rolenames
					userParm.Value = username
					roleParm.Value = rolename
					mBse.Value = MiBase
					cmd.ExecuteNonQuery()
				Next
			Next
			tran.Commit()
		Catch e As SqlException
			Try
				tran.Rollback()
			Catch
			End Try
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "AddUsersToRoles")
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
	End Sub

	Public Overrides Sub CreateRole(rolename As String)
		If rolename.Contains(",") Then
			Throw New ArgumentException("El nombre del Rol no puede contener comas.")
		End If
		If RoleExists(rolename) Then
			Throw New ProviderException("El nombre del rol ya existe.")
		End If

		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Insert Into TbRol (ROL_Descripcion) Values(@RN)", conn)
		cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3).Value = rolename
		Try
			conn.Open()
			cmd.ExecuteNonQuery()
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "CreateRole")
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
	End Sub

	Public Overrides Function DeleteRole(ByVal rolename As String, ByVal throwOnPopulatedRole As Boolean) As Boolean
		If Not RoleExists(rolename) Then
			Throw New ProviderException("El rol no existe.")
		End If
		If throwOnPopulatedRole AndAlso GetUsersInRole(rolename).Length > 0 Then
			Throw New ProviderException("No se puede borrar un rol popular.")
		End If
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Delete From TbRol_Usuario Where ROL_Codigo = @RN", conn)
		cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3).Value = rolename
		Dim cmd2 As New SqlCommand("Delete From TbRol WHERE ROL_Codigo = @RN", conn)
		cmd2.Parameters.Add("@RN", SqlDbType.VarChar, 3).Value = rolename

		Dim tran As SqlTransaction = Nothing
		Try
			conn.Open()
			tran = conn.BeginTransaction()
			cmd.Transaction = tran
			cmd2.Transaction = tran
			cmd2.ExecuteNonQuery()
			cmd.ExecuteNonQuery()
			tran.Commit()
		Catch e As SqlException
			Try
				tran.Rollback()
			Catch
			End Try
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "DeleteRole")
				Return False
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
		Return True
	End Function

	Public Overrides Function GetAllRoles() As String()
		Dim tmpRoleNames As String = ""
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select ROL_Codigo From TBRol;", conn)
		Dim reader As SqlDataReader = Nothing
		Try
			conn.Open()
			reader = cmd.ExecuteReader()
			Do While reader.Read()
				tmpRoleNames &= reader.GetString(0) & ","
			Loop
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetAllRoles")
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		If tmpRoleNames.Length > 0 Then
			tmpRoleNames = tmpRoleNames.Substring(0, tmpRoleNames.Length - 1)
			Return tmpRoleNames.Split(CChar(","))
		End If

		Return New String() {}
	End Function

	Public Overrides Function GetRolesForUser(ByVal username As String) As String()
		Dim tmpRoleNames As String = ""
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select RU.ROL_Codigo From TBRol_Usuario As RU, TBUsuarioAplic As UA WHERE RU.USA_CODIGO = UA.USA_CODIGO And UA.USA_ALIAS = @UN And UA.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim reader As SqlDataReader = Nothing
		Try
			conn.Open()
			reader = cmd.ExecuteReader()
			Do While reader.Read()
				tmpRoleNames &= reader.GetValue(0).ToString & ","
			Loop
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetRolesForUser")
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try

		If tmpRoleNames.Length > 0 Then
			tmpRoleNames = tmpRoleNames.Substring(0, tmpRoleNames.Length - 1)
			Return tmpRoleNames.Split(CChar(","))
		End If
		Return New String() {}
	End Function

	Public Overrides Function GetUsersInRole(ByVal rolename As String) As String()
		Dim tmpUserNames As String = ""
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select UA.USA_Nombre From TBRol_Usuario As RU, TBUsuarioAplic As UA WHERE RU.USA_Codigo = UA.USA_Codigo And RU.ROL_Codigo = @RN And USA.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3).Value = rolename
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim reader As SqlDataReader = Nothing
		Try
			conn.Open()
			reader = cmd.ExecuteReader()
			Do While reader.Read()
				tmpUserNames &= reader.GetString(0) & ","
			Loop
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetUsersInRole")
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		If tmpUserNames.Length > 0 Then
			tmpUserNames = tmpUserNames.Substring(0, tmpUserNames.Length - 1)
			Return tmpUserNames.Split(CChar(","))
		End If
		Return New String() {}
	End Function

	Public Overrides Function IsUserInRole(ByVal username As String, ByVal rolename As String) As Boolean
		Dim userIsInRole As Boolean = False
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select Count(*) From TBRol_Usuario As RU, TBUsuarioAplic As UA Where RU.USA_Codigo = UA.USA_Codigo And UA.USA_Alias = @UN And R.ROL_Codigo = @RN And USA.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3).Value = rolename
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
		Try
			conn.Open()
			Dim numRecs As Integer = CType(cmd.ExecuteScalar(), Integer)
			If numRecs > 0 Then
				userIsInRole = True
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "IsUserInRole")
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
		Return userIsInRole
	End Function

	Public Overrides Sub RemoveUsersFromRoles(ByVal usernames As String(), ByVal rolenames As String())
		For Each rolename As String In rolenames
			If Not RoleExists(rolename) Then
				Throw New ProviderException("No se encontró el Rol")
			End If
		Next

		For Each username As String In usernames
			For Each rolename As String In rolenames
				If Not IsUserInRole(username, rolename) Then
					Throw New ProviderException("El usuario no esta en el rol.")
				End If
			Next
		Next

		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Delete From TbRol_Usuario Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN And CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK)) And ROL_Codigo = @RN;", conn)
		Dim userParm As SqlParameter = cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100)
		Dim roleParm As SqlParameter = cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3)
		Dim mBseParm As SqlParameter = cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50)
		Dim tran As SqlTransaction = Nothing

		Try
			conn.Open()
			tran = conn.BeginTransaction
			cmd.Transaction = tran
			For Each username As String In usernames
				For Each rolename As String In rolenames
					userParm.Value = username
					roleParm.Value = rolename
					mBseParm.Value = MiBase
					cmd.ExecuteNonQuery()
				Next
			Next
			tran.Commit()
		Catch e As SqlException
			Try
				tran.Rollback()
			Catch
			End Try
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "RemoveUsersFromRoles")
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
	End Sub

	Public Overrides Function RoleExists(ByVal rolename As String) As Boolean
		Dim exists As Boolean = False
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select Count(*) From TbRol Where ROL_Codigo = @RN;", conn)
		cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3).Value = rolename
		Try
			conn.Open()
			Dim numRecs As Integer = CType(cmd.ExecuteScalar(), Integer)
			If numRecs > 0 Then
				exists = True
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "RoleExists")
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
		Return exists
	End Function

	Public Overrides Function FindUsersInRole(ByVal rolename As String, ByVal usernameToMatch As String) As String()
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select US.USA_Alias From TbUsuarioAplic As US Where US.USA_Codigo = (Select USA_Codigo TbRol_Usuario Where ROL_Codigo = @RN) And USA_Alias = @UN And US.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = usernameToMatch
		cmd.Parameters.Add("@RN", SqlDbType.VarChar, 3).Value = rolename
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim tmpUserNames As String = ""
		Dim reader As SqlDataReader = Nothing

		Try
			conn.Open()
			reader = cmd.ExecuteReader()
			Do While reader.Read()
				tmpUserNames &= reader.GetString(0) & ","
			Loop
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "FindUsersInRole")
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try

		If tmpUserNames.Length > 0 Then
			tmpUserNames = tmpUserNames.Substring(0, tmpUserNames.Length - 1)
			Return tmpUserNames.Split(CChar(","))
		End If
		Return New String() {}
	End Function

	Private Sub WriteToEventLog(e As SqlException, action As String)
		Dim log As EventLog = New EventLog()
		log.Source = eventSource
		log.Log = EventLog
		Dim message As String = exceptionMessage & vbCrLf & vbCrLf
		message &= "Acción: " & action & vbCrLf & vbCrLf
		message &= "Excepción: " & e.ToString()
		log.WriteEntry(message)
	End Sub

End Class
