Imports System
Imports System.Collections.Specialized
Imports System.Configuration
Imports System.Configuration.Provider
Imports System.Data
Imports System.Data.Sql
Imports System.Data.SqlClient
Imports System.Diagnostics
Imports System.Globalization
Imports System.Security.Cryptography
Imports System.Text
Imports System.Web
Imports System.Web.Configuration
Imports System.Web.Security

Public NotInheritable Class Ms_Provider
	Inherits MembershipProvider

	Private ReadOnly newPasswordLength As Integer = 8
	Private ReadOnly eventSource As String = "MS_Provider"
	Private ReadOnly eventLog As String = "ERPTGDATACLIENTE"
	Private ReadOnly exceptionMessage As String = "A Ocurrido una Excepción. Por favor revise el log de eventos."
	Private ReadOnly MiBase As String = ConfigurationManager.AppSettings.Get("MyBase")
	Private connectionString As String
	Private ReadOnly machineKey As MachineKeySection
	Private pWriteExceptionsToEventLog As Boolean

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
		If name Is Nothing OrElse name.Length = 0 Then name = "Ms_Provider"

		If String.IsNullOrEmpty(config("description")) Then
			config.Remove("description")
			config.Add("description", "Membership Provider ERP TGDATA")
		End If

		MyBase.Initialize(name, config)

		pApplicationName = GetConfigValue(config("applicationName"), System.Web.Hosting.HostingEnvironment.ApplicationVirtualPath)
		pMaxInvalidPasswordAttempts = Convert.ToInt32(GetConfigValue(config("maxInvalidPasswordAttempts"), "3"))
		pPasswordAttemptWindow = Convert.ToInt32(GetConfigValue(config("passwordAttemptWindow"), "10"))
		pMinRequiredNonAlphanumericCharacters = Convert.ToInt32(GetConfigValue(config("minRequiredAlphaNumericCharacters"), "1"))
		pMinRequiredPasswordLength = Convert.ToInt32(GetConfigValue(config("minRequiredPasswordLength"), "7"))
		pPasswordStrengthRegularExpression = Convert.ToString(GetConfigValue(config("passwordStrengthRegularExpression"), ""))
		pEnablePasswordReset = Convert.ToBoolean(GetConfigValue(config("enablePasswordReset"), "True"))
		pEnablePasswordRetrieval = Convert.ToBoolean(GetConfigValue(config("enablePasswordRetrieval"), "True"))
		pRequiresQuestionAndAnswer = Convert.ToBoolean(GetConfigValue(config("requiresQuestionAndAnswer"), "False"))
		pRequiresUniqueEmail = Convert.ToBoolean(GetConfigValue(config("requiresUniqueEmail"), "True"))
		pWriteExceptionsToEventLog = Convert.ToBoolean(GetConfigValue(config("writeExceptionsToEventLog"), "True"))

		Dim temp_format As String = config("passwordFormat")
		If temp_format Is Nothing Then
			temp_format = "Hashed"
		End If

		Select Case temp_format
			Case "Hashed"
				pPasswordFormat = MembershipPasswordFormat.Hashed
			Case "Encrypted"
				pPasswordFormat = MembershipPasswordFormat.Encrypted
			Case "Clear"
				pPasswordFormat = MembershipPasswordFormat.Clear
			Case Else
				Throw New ProviderException("Formato para Password no soportado.")
		End Select


		Dim ConnectionStringSettings As ConnectionStringSettings = ConfigurationManager.ConnectionStrings(config("connectionStringName"))

		If ConnectionStringSettings Is Nothing OrElse ConnectionStringSettings.ConnectionString.Trim() = "" Then
			Throw New ProviderException("El cadena de Conexión no puede estar en blanco")
		End If
		connectionString = ConnectionStringSettings.ConnectionString
	End Sub

	Private Function GetConfigValue(configValue As String, defaultValue As String) As String
		If String.IsNullOrEmpty(configValue) Then Return defaultValue
		Return configValue
	End Function

	Private pApplicationName As String
	Private pEnablePasswordReset As Boolean
	Private pEnablePasswordRetrieval As Boolean
	Private pRequiresQuestionAndAnswer As Boolean
	Private pRequiresUniqueEmail As Boolean
	Private pMaxInvalidPasswordAttempts As Integer
	Private pPasswordAttemptWindow As Integer
	Private pPasswordFormat As MembershipPasswordFormat

	Public Overrides Property ApplicationName As String
		Get
			Return pApplicationName
		End Get
		Set(value As String)
			pApplicationName = value
		End Set
	End Property

	Public Overrides ReadOnly Property EnablePasswordReset As Boolean
		Get
			Return pEnablePasswordReset
		End Get
	End Property

	Public Overrides ReadOnly Property EnablePasswordRetrieval As Boolean
		Get
			Return pEnablePasswordRetrieval
		End Get
	End Property

	Public Overrides ReadOnly Property RequiresQuestionAndAnswer As Boolean
		Get
			Return pRequiresQuestionAndAnswer
		End Get
	End Property

	Public Overrides ReadOnly Property RequiresUniqueEmail As Boolean
		Get
			Return pRequiresUniqueEmail
		End Get
	End Property

	Public Overrides ReadOnly Property MaxInvalidPasswordAttempts As Integer
		Get
			Return pMaxInvalidPasswordAttempts
		End Get
	End Property

	Public Overrides ReadOnly Property PasswordAttemptWindow As Integer
		Get
			Return pPasswordAttemptWindow
		End Get
	End Property

	Public Overrides ReadOnly Property PasswordFormat As MembershipPasswordFormat
		Get
			Return pPasswordFormat
		End Get
	End Property

	Private pMinRequiredNonAlphanumericCharacters As Integer

	Public Overrides ReadOnly Property MinRequiredNonAlphanumericCharacters() As Integer
		Get
			Return pMinRequiredNonAlphanumericCharacters
		End Get
	End Property

	Private pMinRequiredPasswordLength As Integer

	Public Overrides ReadOnly Property MinRequiredPasswordLength() As Integer
		Get
			Return pMinRequiredPasswordLength
		End Get
	End Property

	Private pPasswordStrengthRegularExpression As String

	Public Overrides ReadOnly Property PasswordStrengthRegularExpression() As String
		Get
			Return pPasswordStrengthRegularExpression
		End Get
	End Property

	'Cambiar Password -->MembershipProvider.ChangePassword
	Public Overrides Function ChangePassword(username As String, oldPwd As String, newPwd As String) As Boolean
		If Not ValidateUser(username, oldPwd) Then Return False
		Dim args As New ValidatePasswordEventArgs(username, newPwd, True)
		OnValidatingPassword(args)

		If args.Cancel Then
			If args.FailureInformation IsNot Nothing Then
				Throw args.FailureInformation
			Else
				Throw New ProviderException("Cambio de Password cancelado debido a un fallo en la validación del nuevo Password.")
			End If
		End If

		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Update TBDetalle_SeguridadUsuarios Set DSU_Psswrd = @Psw, DSU_UCPsswrd= @UCPsw Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN And CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));", conn)
		cmd.Parameters.Add("@Psw", SqlDbType.VarChar, 255).Value = EncodePassword(newPwd)
		cmd.Parameters.Add("@UCPsw", SqlDbType.DateTime).Value = DateTime.Now
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim rowsAffected As Integer = 0
		Try
			conn.Open()
			rowsAffected = cmd.ExecuteNonQuery()
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "ChangePassword")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try

		If rowsAffected > 0 Then
			Return True
		End If
		Return False
	End Function

	'Cambiar Pregunta y Respuesta de Password --> MembershipProvider.ChangePasswordQuestionAndAnswer
	Public Overrides Function ChangePasswordQuestionAndAnswer(username As String, password As String, newPwdQuestion As String, newPwdAnswer As String) As Boolean
		If Not ValidateUser(username, password) Then Return False
		Dim conn As New SqlConnection(connectionString)

		Dim cmd As New SqlCommand("Update TbDetalle_SeguridadUsuarios Set DSU_PQstion = @PswQ, DSU_PAnswer = @PswA Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN And CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));", conn)
		cmd.Parameters.Add("@PswQ", SqlDbType.VarChar, 255).Value = newPwdQuestion
		cmd.Parameters.Add("@PswA", SqlDbType.VarChar, 255).Value = EncodePassword(newPwdAnswer)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
		Dim rowsAffected As Integer = 0
		Try
			conn.Open()
			rowsAffected = cmd.ExecuteNonQuery()
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "ChangePasswordQuestionAndAnswer")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try

		If rowsAffected > 0 Then
			Return True
		End If
		Return False
	End Function


	Public Overrides Function CreateUser(ByVal username As String, ByVal password As String, ByVal email As String, ByVal passwordQuestion As String, ByVal passwordAnswer As String,
											ByVal isApproved As Boolean, ByVal providerUserKey As Object, ByRef status As MembershipCreateStatus) As MembershipUser
		status = MembershipCreateStatus.Success
		Return GetUser(username, False)
	End Function


	'Borrar Usuario -- > MembershipProvider.DeleteUser
	Public Overrides Function DeleteUser(username As String, deleteAllRelatedData As Boolean) As Boolean
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Delete From TbUsuarioAplic Where USA_Alias = @UN And CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim rowsAffected As Integer = 0
		Try
			conn.Open()
			rowsAffected = cmd.ExecuteNonQuery()
			If deleteAllRelatedData Then
				' Process commands to delete all data for the user in the database.
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "DeleteUser")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
		If rowsAffected > 0 Then Return True
		Return False
	End Function

	'Obtener Lista de Usuarios --> MembershipProvider.GetAllUsers
	Public Overrides Function GetAllUsers(ByVal pageIndex As Integer, ByVal pageSize As Integer, ByRef totalRecords As Integer) As MembershipUserCollection
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select Count(*) FROM TBUsuarioAplic WHERE CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
		Dim users As New MembershipUserCollection()
		Dim reader As SqlDataReader = Nothing
		totalRecords = 0

		Try
			conn.Open()
			totalRecords = CInt(cmd.ExecuteScalar())
			If totalRecords <= 0 Then Return users
			'                                0            1             2           3              4             5            6               7               8               9              10
			cmd.CommandText = "Select UA.USA_Codigo, UA.USA_Alias, UA.USA_Email, DU.DSU_PQstion, DU.DSU_Aprvdo, DU.DSU_Actvo, DU.DSU_FCrcion, DU.DSU_FULgin, DU.DSU_FUActvdad, DU.DSU_UCPsswrd, DU.DSU_FUBlqueo From TbUsuariosAplic UA, TbDetalle_SeguridadUsuarios As DU Where UA.USA_Codigo = DU.USA_Codigo AND UA.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK) Order By USA_Nombre Asc"
			cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
			reader = cmd.ExecuteReader()


			Dim counter As Integer = 0
			Dim startIndex As Integer = pageSize * pageIndex
			Dim endIndex As Integer = startIndex + pageSize - 1
			Do While reader.Read()
				If counter >= startIndex Then
					Dim u As MembershipUser
					u = GetUserFromReader(reader)
					users.Add(u)
				End If
				If counter >= endIndex Then cmd.Cancel()
				counter += 1
			Loop
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetAllUsers")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		Return users
	End Function

	'Obtener Número de Usuarios en Línea --> MembershipProvider.GetNumberOfUserOnLine
	Public Overrides Function GetNumberOfUsersOnline() As Integer
		Dim onlineSpan As New TimeSpan(0, System.Web.Security.Membership.UserIsOnlineTimeWindow, 0)
		Dim compareTime As DateTime = DateTime.Now.Subtract(onlineSpan)
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select Count(*) From TbDetalle_SeguridadUsuarios As DS, TBUSUARIOAPLIC AS UA Where UA.USA_CODIGO = DS.USA_CODIGO AND DS.DSU_EEnLnea = 1 AND UA.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
		Dim numOnline As Integer = 0
		Try
			conn.Open()
			numOnline = CInt(cmd.ExecuteScalar())
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetNumberOfUsersOnline")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
		Return numOnline
	End Function

	'Obtener Password --> MembershipProvider.GetPassword
	Public Overrides Function GetPassword(username As String, answer As String) As String
		If Not EnablePasswordRetrieval Then
			Throw New ProviderException("No esta habilitado retornar password")
		End If
		If PasswordFormat = MembershipPasswordFormat.Hashed Then
			Throw New ProviderException("No se puede retornar password Hashed")
		End If

		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select DSU_Psswrd, DSU_PAnswer, DSU_Actvo From TBDetalle_SeguridadUsuarios " &
												" Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @NU AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));", conn)
		cmd.Parameters.Add("@NU", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim password As String = ""
		Dim passwordAnswer As String = ""
		Dim reader As SqlDataReader = Nothing

		Try
			conn.Open()
			reader = cmd.ExecuteReader(CommandBehavior.SingleRow)
			If reader.HasRows Then
				reader.Read()
				If reader.GetBoolean(2) Then Throw New MembershipPasswordException("El usuario Solicitado esta Bloqueado.")
				password = reader.GetString(0)
				passwordAnswer = reader.GetString(1)
			Else
				Throw New MembershipPasswordException("No se encontró el usuario solicitado.")
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetPassword")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		If RequiresQuestionAndAnswer AndAlso Not CheckPassword(answer, passwordAnswer) Then
			UpdateFailureCount(username, "passwordAnswer")
			Throw New MembershipPasswordException("Respuesta de Password Incorrecta")
		End If
		If PasswordFormat = MembershipPasswordFormat.Encrypted Then
			password = UnEncodePassword(password)
		End If
		Return password
	End Function

	'Obtener Usuario --> MembershipProvider.GetUser(String, Boolean)
	Public Overloads Overrides Function GetUser(ByVal username As String, ByVal userIsOnline As Boolean) As MembershipUser
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select U.USA_Codigo, U.USA_Alias, U.USA_Email, P.DSU_PQstion, " &
						"P.DSU_Aprvdo, P.DSU_Actvo, P.DSU_FCrcion, P.DSU_FULgin, P.DSU_UActvdad, P.DSU_UCPsswrd, " &
						"P.DSU_FUBlqueo From TbUsuarioAplic As U, TbDetalle_SeguridadUsuarios As P " &
						"Where P.USA_Codigo = U.USA_Codigo And U.USA_Alias = @NU AND U.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK)", conn)
		cmd.Parameters.Add("@NU", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim u As MembershipUser = Nothing
		Dim reader As SqlDataReader = Nothing
		Try
			conn.Open()
			reader = cmd.ExecuteReader()
			If reader.HasRows Then
				reader.Read()
				u = GetUserFromReader(reader)
				If userIsOnline Then
					Dim updateCmd As New SqlCommand("Update TbDetalle_SeguridadUsuarios Set DSU_UActvdad = Getdate() WHere USA_Codigo = @CU", conn)
					updateCmd.Parameters.Add("@CU", SqlDbType.BigInt).Value = reader.GetValue(0)
					updateCmd.ExecuteNonQuery()
				End If
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetUser(String, Boolean)")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		Return u
	End Function

	'Obtener Usuario --> MembershipProvider.GetUser(Object, Boolean)
	Public Overloads Overrides Function GetUser(ByVal providerUserKey As Object, ByVal userIsOnline As Boolean) As MembershipUser
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select U.USA_Codigo, U.USA_Alias, U.USA_Email, P.DSU_PQstion, " &
						"P.DSU_Aprvdo, P.DSU_Actvo, P.DSU_FCrcion, P.DSU_FULgin, P.DSU_UActvdad, P.DSU_UCPsswrd, " &
						"P.DSU_FUBlqueo From TBUsuarioAplic As U, TbDetalle_SeguridadUsuarios As P " &
						"Where P.USA_Codigo = U.USA_Codigo And U.USA_Codigo = @CP AND U.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@CP", SqlDbType.BigInt).Value = providerUserKey
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim u As MembershipUser = Nothing
		Dim reader As SqlDataReader = Nothing
		Try
			conn.Open()
			reader = cmd.ExecuteReader()
			If reader.HasRows Then
				reader.Read()
				u = GetUserFromReader(reader)
				If userIsOnline Then
					Dim updateCmd As New SqlCommand("Update TBDetalle_SeguridadUsuarios Set DSU_UActvdad = Getdate() Where USA_Codigo = @CP;", conn)
					updateCmd.Parameters.Add("@CP", SqlDbType.BigInt).Value = providerUserKey
					updateCmd.ExecuteNonQuery()
				End If
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetUser(Object, Boolean)")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		Return u
	End Function

	'Obtiene un Usuario desde un DataReader --> MembershipUser.GetUserFromReader -->MembershipUser.GetUser
	Private Function GetUserFromReader(ByVal reader As SqlDataReader) As MembershipUser
		Dim providerUserKey As Object = reader.GetValue(0) 'Codigo de Persona
		Dim username As String = reader.GetString(1) 'Alias
		Dim email As String = reader.GetString(2) 'Email
		Dim passwordQuestion As String = ""
		If reader.GetValue(3) IsNot DBNull.Value Then passwordQuestion = reader.GetString(3) 'Pregunta de Password
		Dim comment As String = "Sin Comentarios"
		Dim isApproved As Boolean
		If reader.GetValue(4) IsNot DBNull.Value Then isApproved = reader.GetBoolean(4)
		Dim isLockedOut As Boolean
		If reader.GetValue(5) IsNot DBNull.Value Then isLockedOut = reader.GetBoolean(5)
		Dim creationDate As DateTime
		If reader.GetValue(6) IsNot DBNull.Value Then creationDate = reader.GetDateTime(6)
		Dim lastLoginDate As New DateTime()
		If reader.GetValue(7) IsNot DBNull.Value Then lastLoginDate = reader.GetDateTime(7)
		Dim lastActivityDate As DateTime
		If reader.GetValue(8) IsNot DBNull.Value Then lastActivityDate = reader.GetDateTime(8)
		Dim lastPasswordChangedDate As DateTime
		If reader.GetValue(9) IsNot DBNull.Value Then lastPasswordChangedDate = reader.GetDateTime(9)
		Dim lastLockedOutDate As New DateTime()
		If reader.GetValue(10) IsNot DBNull.Value Then lastLockedOutDate = reader.GetDateTime(10)
		Dim u As New MembershipUser("Ms_Provider", username, providerUserKey, email, passwordQuestion, comment,
												isApproved, isLockedOut, creationDate, lastLoginDate, lastActivityDate,
												lastPasswordChangedDate, lastLockedOutDate)
		Return u
	End Function

	'Desbloquear Usuario --> MembershipProvider.UnlockUser
	Public Overrides Function UnlockUser(ByVal username As String) As Boolean
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Update TbDetalle_SeguridadUsuarios Set DSU_Actvo = 0, DSU_FUBlqueo = Getdate() Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim rowsAffected As Integer = 0
		Try
			conn.Open()
			rowsAffected = cmd.ExecuteNonQuery()
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "UnlockUser")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
		If rowsAffected > 0 Then Return True
		Return False
	End Function

	'Obtener el Nick Name del Usuario a partir del Email --> MembershipProvider.GetUserNameByEmail
	Public Overrides Function GetUserNameByEmail(email As String) As String
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select USA_Alias From TbUsuarioAplic Where USA_Email = @EM AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@EM", SqlDbType.VarChar, 128).Value = email
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim username As String = ""
		Try
			conn.Open()
			username = cmd.ExecuteScalar().ToString()
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "GetUserNameByEmail")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
		If username Is Nothing Then username = ""
		Return username
	End Function

	'Resetear Password --> MembershipProvider.ResetPassword
	Public Overrides Function ResetPassword(ByVal username As String, ByVal answer As String) As String
		If Not EnablePasswordReset Then
			Throw New NotSupportedException("Cambio de Password no está habilitado.")
		End If
		If answer Is Nothing AndAlso RequiresQuestionAndAnswer Then
			UpdateFailureCount(username, "passwordAnswer")
			Throw New ProviderException("Se requiere respuesta a pregunta para cambiar Password.")
		End If

		Dim newPassword As String = System.Web.Security.Membership.GeneratePassword(newPasswordLength, MinRequiredNonAlphanumericCharacters)
		Dim Args As New ValidatePasswordEventArgs(username, newPassword, True)
		OnValidatingPassword(Args)
		If Args.Cancel Then
			If Args.FailureInformation IsNot Nothing Then
				Throw Args.FailureInformation
			Else
				Throw New MembershipPasswordException("Cambio de Password cancelado debido a la falta de validación.")
			End If
		End If

		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select DSU_PAnswer, DSU_Actvo From TbDetalle_SeguridadUsuarios Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK))", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim rowsAffected As Integer = 0
		Dim passwordAnswer As String
		Dim reader As SqlDataReader = Nothing
		Try
			conn.Open()
			reader = cmd.ExecuteReader(CommandBehavior.SingleRow)
			If reader.HasRows Then
				reader.Read()
				If reader.GetBoolean(1) Then Throw New MembershipPasswordException("El usuario solicitado está bloqueado.")
				passwordAnswer = reader.GetString(0)
			Else
				Throw New MembershipPasswordException("El Nick Name solicitado no se encuentra registrado.")
			End If

			If RequiresQuestionAndAnswer AndAlso Not CheckPassword(answer, passwordAnswer) Then
				UpdateFailureCount(username, "passwordAnswer")
				Throw New MembershipPasswordException("Respuesta de Password Incorrecta.")
			End If

			Dim updateCmd As New SqlCommand("Update TBDetalle_SeguridadUsuarios Set DSU_Psswrd = @PW, DSU_UCPsswrd = Getdate() Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK)) And DSU_Actvo = 0;", conn)
			updateCmd.Parameters.Add("@PW", SqlDbType.VarChar, 255).Value = EncodePassword(newPassword)
			updateCmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
			updateCmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
			rowsAffected = updateCmd.ExecuteNonQuery()
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "ResetPassword")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		If rowsAffected > 0 Then
			Return newPassword
		Else
			Throw New MembershipPasswordException("No se encontró el usuario o está bloqueado. Password no cambiado.")
		End If
	End Function

	'Actualizar Usuario --> MembershipProvider.UpdateUser
	Public Overrides Sub UpdateUser(ByVal user As MembershipUser)
		Dim conn As New SqlConnection(connectionString) 'OJO ESTA RUTINA TOCA MODIFICARLA
		Dim cmd As New SqlCommand("UPDATE Usuarios SET Aprvdo = @Ap WHERE Nck_Nme_Usrio = @NN AND Nmbre_Aplccion = @NA", conn)
		Dim cmd2 As New SqlCommand("UPDATE Personas SET Email = @EM WHERE Cdgo_Prsna = @CP", conn)
		cmd.Parameters.Add("@Ap", SqlDbType.Bit).Value = user.IsApproved
		cmd.Parameters.Add("@NN", SqlDbType.VarChar, 255).Value = user.UserName
		cmd.Parameters.Add("@NA", SqlDbType.VarChar, 255).Value = pApplicationName
		cmd2.Parameters.Add("@EM", SqlDbType.VarChar, 128).Value = user.Email
		cmd2.Parameters.Add("@CP", SqlDbType.BigInt).Value = user.ProviderUserKey
		Try
			conn.Open()
			cmd.ExecuteNonQuery()
			cmd2.ExecuteNonQuery()
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				'WriteToEventLog(e, "UpdateUser")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			conn.Close()
		End Try
	End Sub

	'Validar Usuario --> MembershipProvider.ValidateUser
	Public Overrides Function ValidateUser(username As String, password As String) As Boolean
		Dim isValid As Boolean = False
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select DSU_Psswrd From TBDetalle_SeguridadUsuarios Where USA_Codigo = (Select USA_Codigo From TbUsuarioAPlic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK)) AND DSU_ACTVO = 0 AND DSU_APRVDO = 1;", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim reader As SqlDataReader = Nothing
		Dim isApproved As Boolean
		Dim pwd As String
		Try
			conn.Open()
			reader = cmd.ExecuteReader(CommandBehavior.SingleRow)
			If reader.HasRows Then
				reader.Read()
				pwd = reader.GetString(0)
				isApproved = True
			Else
				Return False
			End If
			reader.Close()
			If CheckPassword(password, pwd) Then
				If isApproved Then
					isValid = True
					Dim updateCmd As New SqlCommand("Update TbDetalle_SeguridadUsuarios Set DSU_FULgin = Getdate(), DSU_IPFlldos = 0, DSU_IAFlldos = 0, DSU_EEnLnea = 1 Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));", conn)
					updateCmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
					updateCmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
					updateCmd.ExecuteNonQuery()
				End If
			Else
				conn.Close()
				UpdateFailureCount(username, "password")
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "ValidateUser")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		Return isValid
	End Function

	'Actualiza el contador de fallos --> MembershipProvider.UpdateFailureCount
	Private Sub UpdateFailureCount(username As String, failureType As String)
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select Isnull(DSU_IPFlldos, 0), Isnull(DSU_FIPFlldos, GETDATE()), Isnull(DSU_IAFlldos, 0), Isnull(DSU_FIAFlldos, GETDATE()) " &
									"From TBDetalle_SeguridadUsuarios Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase

		Dim reader As SqlDataReader = Nothing
		Dim windowStart As New DateTime()
		Dim failureCount As Integer = 0

		Try
			conn.Open()
			reader = cmd.ExecuteReader(CommandBehavior.SingleRow)
			If reader.HasRows Then
				reader.Read()
				If failureType = "password" Then
					failureCount = reader.GetInt32(0)
					windowStart = reader.GetDateTime(1)
				End If
				If failureType = "passwordAnswer" Then
					failureCount = reader.GetInt32(2)
					windowStart = reader.GetDateTime(3)
				End If
			End If
			reader.Close()
			Dim windowEnd As DateTime = windowStart.AddMinutes(PasswordAttemptWindow)
			If failureCount = 0 OrElse DateTime.Now > windowEnd Then
				If failureType = "password" Then
					cmd.CommandText = "Update TbDetalle_SeguridadUsuarios Set DSU_IPFlldos = @IP, DSU_FIPFlldos = Getdate() Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));"
				End If
				If failureType = "passwordAnswer" Then
					cmd.CommandText = "Update TbDetalle_SeguridadUsuarios Set DSU_IAFlldos = @IP, DSU_FIAFlldos = Getdate() Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));"
				End If
				cmd.Parameters.Clear()
				cmd.Parameters.Add("@IP", SqlDbType.Int).Value = 1
				cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
				cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
				If cmd.ExecuteNonQuery() < 0 Then Throw New ProviderException("No se pudo actualizar el recuento de Intentos Fallidos.")
			Else
				failureCount += 1
				If failureCount >= MaxInvalidPasswordAttempts Then
					cmd.CommandText = "Update TbDetalle_SeguridadUsuarios Set DSU_Actvo = @AC, DSU_FUBlqueo = Getdate() Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));"
					cmd.Parameters.Clear()
					cmd.Parameters.Add("@AC", SqlDbType.Bit).Value = True
					cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
					cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
					If cmd.ExecuteNonQuery() < 0 Then Throw New ProviderException("No se puede bloquear el usuario.")
				Else
					If failureType = "password" Then
						cmd.CommandText = "Update TbDetalle_SeguridadUsuarios Set DSU_IPFlldos = @IP Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));"
					End If
					If failureType = "passwordAnswer" Then
						cmd.CommandText = "Update TbDetalle_SeguridadUsuarios Set DSU_IAFlldos = @IP Where USA_Codigo = (Select USA_Codigo From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK));"
					End If
					cmd.Parameters.Clear()
					cmd.Parameters.Add("@IP", SqlDbType.Int).Value = failureCount
					cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = username
					cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
					If cmd.ExecuteNonQuery() < 0 Then Throw New ProviderException("No se pudo actualizar el contador de intentos fallidos.")
				End If
			End If
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "UpdateFailureCount")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
	End Sub

	'Verificar Password --> CheckPassword
	Private Function CheckPassword(password As String, dbpassword As String) As Boolean
		Dim pass1 As String = password
		Dim pass2 As String = dbpassword
		Select Case PasswordFormat
			Case MembershipPasswordFormat.Encrypted
                pass2 = UnEncodePassword(dbpassword)
			Case MembershipPasswordFormat.Hashed
				pass1 = EncodePassword(password)
		End Select
		If pass1 = pass2 Then
			Return True
		End If
		Return False
	End Function

	'Encriptar Password Hashes--> EncodePassword
    Private Function EncodePassword(password As String) As String
        Dim encodedPassword As String = password
        Select Case PasswordFormat
            Case MembershipPasswordFormat.Clear
            Case MembershipPasswordFormat.Encrypted
                encodedPassword = Convert.ToBase64String(EncryptPassword(Encoding.Unicode.GetBytes(password)))
            Case MembershipPasswordFormat.Hashed
				Dim hash As New HMACSHA1() With {.Key = HexToByte(machineKey.ValidationKey)}
				encodedPassword = Convert.ToBase64String(hash.ComputeHash(Encoding.Unicode.GetBytes(password)))
            Case Else
                Throw New ProviderException("Formato de Password no soportado.")
        End Select
        Return encodedPassword
    End Function

    'Encriptar Password Hashes--> EncodePassword
    Public Function EncPassword(password As String) As String
		Dim encodedPassword As String
		encodedPassword = Convert.ToBase64String(EncryptPassword(Encoding.Unicode.GetBytes(password)))
		Return encodedPassword
    End Function

	'Desencriptar Password --> UnEncodePassword
	Private Function UnEncodePassword(encodedPassword As String) As String
		Dim password As String = encodedPassword
		Select Case PasswordFormat
			Case MembershipPasswordFormat.Clear
			Case MembershipPasswordFormat.Encrypted
				password = Encoding.Unicode.GetString(DecryptPassword(Convert.FromBase64String(password)))
			Case MembershipPasswordFormat.Hashed
				Throw New ProviderException("No se puede Desencriptar un password Hashes")
			Case Else
				Throw New ProviderException("Formato de Password no soportado.")
		End Select
			Return password
	End Function

    'DesEncriptar Password Hashes--> EncodePassword
    Public Function DecPassword(password As String) As String
		Dim DecodedPassword As String
		DecodedPassword = Encoding.Unicode.GetString(DecryptPassword(Convert.FromBase64String(password)))
        Return DecodedPassword
    End Function

	'Convertir Hexas a Bytes --> HexToByte
	Private Function HexToByte(hexString As String) As Byte()
		Dim ReturnBytes((hexString.Length \ 2) - 1) As Byte
		For i As Integer = 0 To ReturnBytes.Length - 1
			ReturnBytes(i) = Convert.ToByte(hexString.Substring(i * 2, 2), 16)
		Next
		Return ReturnBytes
	End Function


	'Buscar Usuarios por Nombre --> MembershipProvider.FindUsersByName
	Public Overrides Function FindUsersByName(usernameToMatch As String, pageIndex As Integer, pageSize As Integer, ByRef totalRecords As Integer) As MembershipUserCollection
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select Count(*) From TbUsuarioAplic Where USA_Alias = @UN AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK)", conn)
		cmd.Parameters.Add("@UN", SqlDbType.VarChar, 100).Value = usernameToMatch
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
		Dim users As New MembershipUserCollection()
		Dim reader As SqlDataReader = Nothing
		Try
			conn.Open()
			totalRecords = CInt(cmd.ExecuteScalar())
			If totalRecords <= 0 Then Return users
			cmd.CommandText = "Select U.USA_Codigo, U.USA_Alias, U.USA_Email, P.DSU_PQstion, P.DSU_Aprvdo, P.DSU_Actvo, P.DSU_FCrcion, P.DSU_FULgin, P.DSU_UActvdad, P.DSU_UCPsswrd, " &
						"P.DSU_FUBlqueo FROM TbUsuarioAplic As U, TbDetalle_SeguridadUsuarios As P Where P.USA_Codigo = U.USA_Codigo And U.USA_Alias = @UN Order By U.USA_Alias Asc"
			reader = cmd.ExecuteReader()
			Dim counter As Integer = 0
			Dim startIndex As Integer = pageSize * pageIndex
			Dim endIndex As Integer = startIndex + pageSize - 1
			Do While reader.Read()
				If counter >= startIndex Then
					Dim u As MembershipUser = GetUserFromReader(reader)
					users.Add(u)
				End If
				If counter >= endIndex Then cmd.Cancel()
				counter += 1
			Loop
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "FindUsersByName")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		Return users
	End Function

	''Buscar Usuarios por Email --> MembershipProvider.FindUsersByEmail
	Public Overrides Function FindUsersByEmail(emailToMatch As String, pageIndex As Integer, pageSize As Integer, ByRef totalRecords As Integer) As MembershipUserCollection
		Dim conn As New SqlConnection(connectionString)
		Dim cmd As New SqlCommand("Select Count(*) From TbUsuarioAplic Where USA_Email = @EM AND CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK);", conn)
		cmd.Parameters.Add("@EM", SqlDbType.VarChar, 128).Value = emailToMatch
		cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
		Dim users As New MembershipUserCollection()
		Dim reader As SqlDataReader = Nothing
		totalRecords = 0
		Try
			conn.Open()
			totalRecords = CInt(cmd.ExecuteScalar())
			If totalRecords <= 0 Then Return users
			cmd.CommandText = "Select U.USA_Codigo, U.USA_Alias, U.USA_Email, P.DSU_PQstion, P.DSU_Aprvdo, P.DSU_Actvo, P.DSU_FCrcion, P.DSU_FULgin, P.DSU_UActvdad, P.DSU_UCPsswrd, " &
						"P.DSU_FUBlqueo FROM TbUsuarioAplic As U, TbDetalle_SeguridadUsuarios As P Where P.USA_Codigo = U.USA_Codigo And U.USA_Alias = @UN AND U.CERP_CODIGO = (Select CERP_CODIGO From TBCLIENTES_ERP Where Cerp_Key = @MK) Order By U.USA_Alias Asc"
			cmd.Parameters.Add("@MK", SqlDbType.VarChar, 50).Value = MiBase
			reader = cmd.ExecuteReader()
			Dim counter As Integer = 0
			Dim startIndex As Integer = pageSize * pageIndex
			Dim endIndex As Integer = startIndex + pageSize - 1
			Do While reader.Read()
				If counter >= startIndex Then
					Dim u As MembershipUser = GetUserFromReader(reader)
					users.Add(u)
				End If
				If counter >= endIndex Then cmd.Cancel()
				counter += 1
			Loop
		Catch e As SqlException
			If WriteExceptionsToEventLog Then
				WriteToEventLog(e, "FindUsersByEmail")
				Throw New ProviderException(exceptionMessage)
			Else
				Throw e
			End If
		Finally
			If reader IsNot Nothing Then reader.Close()
			conn.Close()
		End Try
		Return users
	End Function

	'Escribir en el log de eventos --> WriteToEventLog
	Private Sub WriteToEventLog(e As SqlException, action As String)
		Dim log As New EventLog()
		log.Source = eventSource
		log.Log = eventLog
		Dim message As String = "Se produjo una excepción al acceder a la base de datos." & vbCrLf & vbCrLf
		message &= "Acción: " & action & vbCrLf & vbCrLf
		message &= "Excepción: " & e.ToString()
		log.WriteEntry(message)
	End Sub

End Class


