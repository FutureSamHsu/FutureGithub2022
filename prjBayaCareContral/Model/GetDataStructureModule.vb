Module GetDataStructureModule
    Public Function GetDepartment(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As department_t) As Boolean '取得部門資料
        '設定預設值
        GetDepartment = False
        Try
            Dim sSql As String = "SELECT * FROM department_t WHERE no = " & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.department_name = adoDataSet.Tables("TmpCode").Rows(0)("department_name")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modfy_t = adoDataSet.Tables("TmpCode").Rows(0)("modfy_t")
                tBuf.employee_no = adoDataSet.Tables("TmpCode").Rows(0)("employee_no")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepartment = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepartment = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDepartment]" & "Exception:" & ex.Message)
            GetDepartment = False
        End Try
    End Function
    Public Function GetDepartment(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sName As String, ByRef tBuf As department_t) As Boolean '取得部門資料
        '設定預設值
        GetDepartment = False
        Try
            Dim sSql As String = "SELECT * FROM department_t WHERE department_name = '" & sName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.department_name = adoDataSet.Tables("TmpCode").Rows(0)("department_name")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modfy_t = adoDataSet.Tables("TmpCode").Rows(0)("modfy_t")
                tBuf.employee_no = adoDataSet.Tables("TmpCode").Rows(0)("employee_no")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepartment = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepartment = False
            End If

        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDepartment]" & "Exception:" & ex.Message)
            GetDepartment = False
        End Try
    End Function
    Public Function GetDepJobTitle(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sName As String, ByRef tBuf As dep_job_title_t) As Boolean '取得職務資料
        '設定預設值
        GetDepJobTitle = False
        Try
            Dim sSql As String = "SELECT * FROM dep_job_title_t WHERE job_name = '" & sName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.department_no = adoDataSet.Tables("TmpCode").Rows(0)("department_no")
                tBuf.job_name = adoDataSet.Tables("TmpCode").Rows(0)("job_name")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.job_status = adoDataSet.Tables("TmpCode").Rows(0)("job_status")
                tBuf.access_status = adoDataSet.Tables("TmpCode").Rows(0)("access_status")
                tBuf.function_status = adoDataSet.Tables("TmpCode").Rows(0)("job_status")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepJobTitle = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepJobTitle = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDepJobTitle]" & "Exception:" & ex.Message)
            GetDepJobTitle = False
        End Try
    End Function
    Public Function GetDepJobTitle(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As dep_job_title_t) As Boolean '取得職務資料
        '設定預設值
        GetDepJobTitle = False
        Try
            Dim sSql As String = "SELECT * FROM dep_job_title_t WHERE no = " & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.department_no = adoDataSet.Tables("TmpCode").Rows(0)("department_no")
                tBuf.job_name = adoDataSet.Tables("TmpCode").Rows(0)("job_name")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.job_status = adoDataSet.Tables("TmpCode").Rows(0)("job_status")
                tBuf.access_status = adoDataSet.Tables("TmpCode").Rows(0)("access_status")
                tBuf.function_status = adoDataSet.Tables("TmpCode").Rows(0)("job_status")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepJobTitle = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepJobTitle = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDepJobTitle]" & "Exception:" & ex.Message)
            GetDepJobTitle = False
        End Try
    End Function
    Public Function GetDepJobTitle(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nDepartmentNo As Int32, ByVal sName As String, ByRef tBuf As dep_job_title_t) As Boolean '取得職務資料
        '設定預設值
        GetDepJobTitle = False
        Try
            Dim sSql As String = "SELECT * FROM dep_job_title_t WHERE department_no =" & nDepartmentNo & " AND job_name = '" & sName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.department_no = adoDataSet.Tables("TmpCode").Rows(0)("department_no")
                tBuf.job_name = adoDataSet.Tables("TmpCode").Rows(0)("job_name")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.job_status = adoDataSet.Tables("TmpCode").Rows(0)("job_status")
                tBuf.access_status = adoDataSet.Tables("TmpCode").Rows(0)("access_status")
                tBuf.function_status = adoDataSet.Tables("TmpCode").Rows(0)("job_status")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepJobTitle = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDepJobTitle = False
            End If

        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDepJobTitle]" & "Exception:" & ex.Message)
            GetDepJobTitle = False
        End Try
    End Function
    Public Function GetEmployeeData(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As employee_t) As Boolean '取得員工資料
        '設定預設值
        GetEmployeeData = False
        Try
            Dim sSql As String = "SELECT * FROM employee_t WHERE no = " & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.employee_sn = adoDataSet.Tables("TmpCode").Rows(0)("employee_sn")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.access_card_no = adoDataSet.Tables("TmpCode").Rows(0)("access_card_no")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.description = adoDataSet.Tables("TmpCode").Rows(0)("description")
                tBuf.password = adoDataSet.Tables("TmpCode").Rows(0)("password")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmployeeData = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmployeeData = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetEmployeeData]" & "Exception:" & ex.Message)
            GetEmployeeData = False
        End Try
    End Function
    Public Function GetEmployeeData(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sEmployeeSn As String, ByVal sEmployeeName As String, ByRef tBuf As employee_t) As Boolean '取得員工資料
        '設定預設值
        GetEmployeeData = False
        Try
            Dim sSql As String
            If String.IsNullOrEmpty(sEmployeeSn) = True And String.IsNullOrEmpty(sEmployeeName) = True Then
                sSql = "SELECT * FROM employee_t WHERE no =0"
            ElseIf String.IsNullOrEmpty(sEmployeeSn) = True And String.IsNullOrEmpty(sEmployeeName) = False Then
                sSql = "SELECT * FROM employee_t WHERE name ='" & sEmployeeName & "'"
            ElseIf String.IsNullOrEmpty(sEmployeeSn) = False And String.IsNullOrEmpty(sEmployeeName) = True Then
                sSql = "SELECT * FROM employee_t WHERE employee_sn ='" & sEmployeeSn & "'"
            Else
                sSql = "SELECT * FROM employee_t WHERE employee_sn ='" & sEmployeeSn & "' AND  name ='" & sEmployeeName & "'"
            End If
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.employee_sn = adoDataSet.Tables("TmpCode").Rows(0)("employee_sn")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.access_card_no = adoDataSet.Tables("TmpCode").Rows(0)("access_card_no")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.description = adoDataSet.Tables("TmpCode").Rows(0)("description")
                tBuf.password = adoDataSet.Tables("TmpCode").Rows(0)("password")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmployeeData = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmployeeData = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetEmployeeData]" & "Exception:" & ex.Message)
            GetEmployeeData = False
        End Try
    End Function
    Public Function GetEmployeeAcc(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sAccCard As String, ByRef tBuf As employee_t) As Boolean '取得員工資料
        '設定預設值
        GetEmployeeAcc = False
        Try
            Dim sSql As String = "SELECT * FROM employee_t WHERE access_card_no = '" & sAccCard & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.employee_sn = adoDataSet.Tables("TmpCode").Rows(0)("employee_sn")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.access_card_no = adoDataSet.Tables("TmpCode").Rows(0)("access_card_no")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.description = adoDataSet.Tables("TmpCode").Rows(0)("description")
                tBuf.password = adoDataSet.Tables("TmpCode").Rows(0)("password")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmployeeAcc = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmployeeAcc = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetEmployeeAcc]" & "Exception:" & ex.Message)
            GetEmployeeAcc = False
        End Try
    End Function
    Public Function GetEmp_group(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As emp_group_t) As Boolean '取得員工群組資料
        '設定預設值
        GetEmp_group = False
        Try
            Dim sSql As String = "SELECT * FROM emp_group_t WHERE employee_no = " & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.department_no = adoDataSet.Tables("TmpCode").Rows(0)("department_no")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.employee_no = adoDataSet.Tables("TmpCode").Rows(0)("employee_no")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmp_group = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEmp_group = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetEmp_group]" & "Exception:" & ex.Message)
            GetEmp_group = False
        End Try
    End Function
    Public Function GetFnGroup(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As fn_group_t) As Boolean '功能目錄第一層
        '設定預設值
        GetFnGroup = False
        Try
            Dim sSql As String = "SELECT * FROM fn_group_t WHERE no = " & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.group_name = adoDataSet.Tables("TmpCode").Rows(0)("group_name")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnGroup]" & "Exception:" & ex.Message)
            GetFnGroup = False
        End Try
    End Function
    Public Function GetFnGroup(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nDepJobNo As Int32, ByVal nIndex As Int32, ByRef tBuf As fn_group_t) As Boolean '功能目錄第一層
        '設定預設值
        GetFnGroup = False
        Try
            Dim sSql As String = "SELECT * FROM fn_group_t WHERE dep_job_title_no=" & nDepJobNo & " AND  no = " & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.group_name = adoDataSet.Tables("TmpCode").Rows(0)("group_name")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnGroup]" & "Exception:" & ex.Message)
            GetFnGroup = False
        End Try
    End Function
    Public Function GetFnGroup(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sGroupName As String, ByVal nIndex As Int32, ByRef tBuf As fn_group_t) As Boolean '功能目錄第一層
        '設定預設值
        GetFnGroup = False
        Try
            Dim sSql As String = "SELECT * FROM fn_group_t WHERE group_name='" & sGroupName & "' AND  no = " & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.group_name = adoDataSet.Tables("TmpCode").Rows(0)("group_name")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnGroup]" & "Exception:" & ex.Message)
            GetFnGroup = False
        End Try
    End Function
    Public Function GetFnGroup(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sGroupName As String, ByRef tBuf As fn_group_t) As Boolean '功能目錄第一層
        '設定預設值
        GetFnGroup = False
        Try
            Dim sSql As String = "SELECT * FROM fn_group_t WHERE group_name='" & sGroupName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.group_name = adoDataSet.Tables("TmpCode").Rows(0)("group_name")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnGroup]" & "Exception:" & ex.Message)
            GetFnGroup = False
        End Try
    End Function
    Public Function GetFnGroup(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nDepJobNo As Int32, ByVal sGroupName As String, ByRef tBuf As fn_group_t) As Boolean '功能目錄第一層
        '設定預設值
        GetFnGroup = False
        Try
            Dim sSql As String = "SELECT * FROM fn_group_t WHERE dep_job_title_no=" & nDepJobNo & " AND  group_name = '" & sGroupName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.group_name = adoDataSet.Tables("TmpCode").Rows(0)("group_name")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroup = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnGroup]" & "Exception:" & ex.Message)
            GetFnGroup = False
        End Try
    End Function
    Public Function GetFnGroupData(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nDepJobNo As Int32, ByRef tBuf As fn_group_t) As Boolean '功能目錄第一層
        '設定預設值
        GetFnGroupData = False
        Try
            Dim sSql As String = "SELECT * FROM fn_group_t WHERE dep_job_title_no=" & nDepJobNo
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.group_name = adoDataSet.Tables("TmpCode").Rows(0)("group_name")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroupData = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnGroupData = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnGroupData]" & "Exception:" & ex.Message)
            GetFnGroupData = False
        End Try
    End Function
    Public Function GetFnPage(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sPageName As String, ByRef tBuf As fn_page_t) As Boolean '功能目錄第二層
        '設定預設值
        GetFnPage = False
        Try
            Dim sSql As String = "SELECT * FROM fn_page_t WHERE fn_page_name='" & sPageName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.fn_group_no = adoDataSet.Tables("TmpCode").Rows(0)("fn_group_no")
                tBuf.fn_page_name = adoDataSet.Tables("TmpCode").Rows(0)("fn_page_name")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnPage = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnPage = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnPage]" & "Exception:" & ex.Message)
            GetFnPage = False
        End Try
    End Function
    Public Function GetFnPage(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As fn_page_t) As Boolean '功能目錄第二層
        '設定預設值
        GetFnPage = False
        Try
            Dim sSql As String = "SELECT * FROM fn_page_t WHERE  no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.fn_group_no = adoDataSet.Tables("TmpCode").Rows(0)("fn_group_no")
                tBuf.fn_page_name = adoDataSet.Tables("TmpCode").Rows(0)("fn_page_name")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnPage = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnPage = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnPage]" & "Exception:" & ex.Message)
            GetFnPage = False
        End Try
    End Function
    Public Function GetFnPage(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nFnGroupNo As Int32, ByVal sPageName As String, ByRef tBuf As fn_page_t) As Boolean '功能目錄第二層
        '設定預設值
        GetFnPage = False
        Try
            Dim sSql As String = "SELECT * FROM fn_page_t WHERE fn_group_no=" & nFnGroupNo & " AND fn_page_name ='" & sPageName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.fn_group_no = adoDataSet.Tables("TmpCode").Rows(0)("fn_group_no")
                tBuf.fn_page_name = adoDataSet.Tables("TmpCode").Rows(0)("fn_page_name")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnPage = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnPage = False
            End If

        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnPage]" & "Exception:" & ex.Message)
            GetFnPage = False
        End Try
    End Function
    Public Function GetFnList(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sListName As String, ByRef tBuf As fn_list_t) As Boolean '功能目錄第三層
        '設定預設值
        GetFnList = False
        Try
            Dim sSql As String = "SELECT * FROM fn_list_t WHERE fn_list_name='" & sListName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.fn_group_no = adoDataSet.Tables("TmpCode").Rows(0)("fn_group_no")
                tBuf.function_page_no = adoDataSet.Tables("TmpCode").Rows(0)("fn_group_no")
                tBuf.fn_list_name = adoDataSet.Tables("TmpCode").Rows(0)("fn_page_name")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnList = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnList = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnList]" & "Exception:" & ex.Message)
            GetFnList = False
        End Try
    End Function
    Public Function GetFnList(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As fn_list_t) As Boolean '功能目錄第三層
        '設定預設值
        GetFnList = False
        Try
            Dim sSql As String = "SELECT * FROM fn_list_t WHERE  no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.fn_group_no = adoDataSet.Tables("TmpCode").Rows(0)("fn_group_no")
                tBuf.function_page_no = adoDataSet.Tables("TmpCode").Rows(0)("fn_group_no")
                tBuf.fn_list_name = adoDataSet.Tables("TmpCode").Rows(0)("fn_page_name")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                tBuf.sort = adoDataSet.Tables("TmpCode").Rows(0)("sort")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnList = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetFnList = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetFnList]" & "Exception:" & ex.Message)
            GetFnList = False
        End Try
    End Function
    Public Function GetDefNo(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sName As String) As Int32 '場域資訊
        '設定預設值
        GetDefNo = 0
        Try
            Dim sSql As String = "SELECT * FROM default_setting_t WHERE name='" & sName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                GetDefNo = adoDataSet.Tables("TmpCode").Rows(0)("no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDefNo = 0
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDefNo]" & "Exception:" & ex.Message)
            GetDefNo = 0
        End Try
    End Function
    Public Function GetDefaultSetting(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As default_setting_t) As Boolean '場域資訊
        '設定預設值
        GetDefaultSetting = False
        Try
            Dim sSql As String = "SELECT * FROM default_setting_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.floor = adoDataSet.Tables("TmpCode").Rows(0)("floor")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDefaultSetting = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDefaultSetting = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDefaultSetting]" & "Exception:" & ex.Message)
            GetDefaultSetting = False
        End Try
    End Function
    Public Function GetDefaultSetting(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sName As String, ByRef tBuf As default_setting_t) As Boolean '場域資訊
        '設定預設值
        GetDefaultSetting = False
        Try
            Dim sSql As String = "SELECT * FROM default_setting_t WHERE name='" & sName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.floor = adoDataSet.Tables("TmpCode").Rows(0)("floor")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDefaultSetting = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDefaultSetting = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDefaultSetting]" & "Exception:" & ex.Message)
            GetDefaultSetting = False
        End Try
    End Function
    Public Function GetDefaultSettingByFloor(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nFloor As Int32, ByRef tBuf As default_setting_t) As Boolean '場域資訊
        '設定預設值
        GetDefaultSettingByFloor = False
        Try
            Dim sSql As String = "SELECT * FROM default_setting_t WHERE floor=" & nFloor
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.floor = adoDataSet.Tables("TmpCode").Rows(0)("floor")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDefaultSettingByFloor = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetDefaultSettingByFloor = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetDefaultSettingByFloor]" & "Exception:" & ex.Message)
            GetDefaultSettingByFloor = False
        End Try
    End Function
    Public Function GetAccessCtlListData(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As access_ctl_list_t) As Boolean ''門禁讀卡機資料
        '設定預設值
        GetAccessCtlListData = False
        Try
            Dim sSql As String = "SELECT * FROM access_ctl_list_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.card_reader_num = adoDataSet.Tables("TmpCode").Rows(0)("card_reader_num")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.type = adoDataSet.Tables("TmpCode").Rows(0)("type")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.door_status = adoDataSet.Tables("TmpCode").Rows(0)("door_status")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessCtlListData = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessCtlListData = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetAccessCtlListData]" & "Exception:" & ex.Message)
            GetAccessCtlListData = False
        End Try
    End Function
    Public Function GetAccessCtlListData(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sCard_reader_num As String, ByRef tBuf As access_ctl_list_t) As Boolean ''門禁讀卡機資料
        '設定預設值
        GetAccessCtlListData = False
        Try
            Dim sSql As String = "SELECT * FROM access_ctl_list_t WHERE card_reader_num='" & sCard_reader_num & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.card_reader_num = adoDataSet.Tables("TmpCode").Rows(0)("card_reader_num")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.type = adoDataSet.Tables("TmpCode").Rows(0)("type")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.door_status = adoDataSet.Tables("TmpCode").Rows(0)("door_status")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessCtlListData = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessCtlListData = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetAccessCtlListData]" & "Exception:" & ex.Message)
            GetAccessCtlListData = False
        End Try
    End Function
    Public Function GetAccessCtlListData(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sCheck As String, ByVal sIp As String, ByRef tBuf As access_ctl_list_t) As Boolean ''門禁讀卡機資料
        '設定預設值
        GetAccessCtlListData = False
        Try
            Dim sSql As String = "SELECT * FROM access_ctl_list_t WHERE ip_address='" & sIp & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.card_reader_num = adoDataSet.Tables("TmpCode").Rows(0)("card_reader_num")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.type = adoDataSet.Tables("TmpCode").Rows(0)("type")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.door_status = adoDataSet.Tables("TmpCode").Rows(0)("door_status")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessCtlListData = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessCtlListData = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetAccessCtlListData]" & "Exception:" & ex.Message)
            GetAccessCtlListData = False
        End Try
    End Function
    Public Function GetAccessPermission(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nJobno As Int32, ByRef tBuf As access_ctl_permission_t) As Boolean ''門禁讀卡機資料
        '設定預設值
        GetAccessPermission = False
        Try
            Dim sSql As String = "SELECT * FROM access_ctl_permission_t WHERE dep_job_title_no=" & nJobno
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.access_ctl_list_no = adoDataSet.Tables("TmpCode").Rows(0)("access_ctl_list_no")
                tBuf.dep_job_title_no = adoDataSet.Tables("TmpCode").Rows(0)("dep_job_title_no")
                tBuf.permission = adoDataSet.Tables("TmpCode").Rows(0)("permission")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessPermission = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetAccessPermission = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetAccessPermission]" & "Exception:" & ex.Message)
            GetAccessPermission = False
        End Try
    End Function
    Public Function GetPbxMap(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As pbx_map_t) As Boolean '分機分配對應表資料
        '設定預設值
        GetPbxMap = False
        Try
            Dim sSql As String = "SELECT * FROM pbx_map_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.ext_num = adoDataSet.Tables("TmpCode").Rows(0)("ext_num")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.recording_type = adoDataSet.Tables("TmpCode").Rows(0)("recording_type")
                tBuf.explanation = adoDataSet.Tables("TmpCode").Rows(0)("explanation")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMap = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMap = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetPbxMap]" & "Exception:" & ex.Message)
            GetPbxMap = False
        End Try
    End Function
    Public Function GetPbxMap(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sExt_num As String, ByRef tBuf As pbx_map_t) As Boolean '分機分配對應表資料
        '設定預設值
        GetPbxMap = False
        Try
            Dim sSql As String
            sSql = "SELECT * FROM pbx_map_t WHERE ext_num ='" & sExt_num & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.ext_num = adoDataSet.Tables("TmpCode").Rows(0)("ext_num")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.recording_type = adoDataSet.Tables("TmpCode").Rows(0)("recording_type")
                tBuf.explanation = adoDataSet.Tables("TmpCode").Rows(0)("explanation")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMap = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMap = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetPbxMap]" & "Exception:" & ex.Message)
            GetPbxMap = False
        End Try
    End Function
    Public Function GetPbxMap(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sExt_num As String, ByVal sIp_address As String, ByRef tBuf As pbx_map_t) As Boolean '分機分配對應表資料
        '設定預設值
        GetPbxMap = False
        Try
            Dim sSql As String
            If String.IsNullOrEmpty(sExt_num) = True And String.IsNullOrEmpty(sIp_address) = True Then
                sSql = "SELECT * FROM pbx_map_t WHERE no =0"
            ElseIf String.IsNullOrEmpty(sExt_num) = True And String.IsNullOrEmpty(sIp_address) = False Then
                sSql = "SELECT * FROM pbx_map_t WHERE ip_address ='" & sIp_address & "'"
            ElseIf String.IsNullOrEmpty(sExt_num) = False And String.IsNullOrEmpty(sIp_address) = True Then
                sSql = "SELECT * FROM pbx_map_t WHERE ext_num ='" & sExt_num & "'"
            Else
                sSql = "SELECT * FROM pbx_map_t WHERE ext_num ='" & sExt_num & "' AND  ip_address ='" & sIp_address & "'"
            End If
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.ext_num = adoDataSet.Tables("TmpCode").Rows(0)("ext_num")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.recording_type = adoDataSet.Tables("TmpCode").Rows(0)("recording_type")
                tBuf.explanation = adoDataSet.Tables("TmpCode").Rows(0)("explanation")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMap = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMap = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetPbxMap]" & "Exception:" & ex.Message)
            GetPbxMap = False
        End Try
    End Function
    Public Function GetPbxMapByRoomNo(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nRoom_list_no As Int32, ByRef tBuf As pbx_map_t) As Boolean '分機分配對應表資料
        '設定預設值
        GetPbxMapByRoomNo = False
        Try
            Dim sSql As String
            sSql = "SELECT * FROM pbx_map_t WHERE room_list_no =" & nRoom_list_no
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.ext_num = adoDataSet.Tables("TmpCode").Rows(0)("ext_num")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.recording_type = adoDataSet.Tables("TmpCode").Rows(0)("recording_type")
                tBuf.explanation = adoDataSet.Tables("TmpCode").Rows(0)("explanation")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMapByRoomNo = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetPbxMapByRoomNo = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetPbxMapByRoomNo]" & "Exception:" & ex.Message)
            GetPbxMapByRoomNo = False
        End Try
    End Function
    Public Function GetThermal(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As thermal_t) As Boolean '體溫熱像儀管理表
        '設定預設值
        GetThermal = False
        Try
            Dim sSql As String = "SELECT * FROM thermal_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.temperature = adoDataSet.Tables("TmpCode").Rows(0)("temperature")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetThermal = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetThermal = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetThermal]" & "Exception:" & ex.Message)
            GetThermal = False
        End Try
    End Function
    Public Function GetThermal(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sIp_address As String, ByRef tBuf As thermal_t) As Boolean '體溫熱像儀管理表
        '設定預設值
        GetThermal = False
        Try
            Dim sSql As String = "SELECT * FROM thermal_t WHERE ip_address='" & sIp_address & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.temperature = adoDataSet.Tables("TmpCode").Rows(0)("temperature")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetThermal = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetThermal = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetThermal]" & "Exception:" & ex.Message)
            GetThermal = False
        End Try
    End Function
    Public Function GetIot(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As iot_t) As Boolean '環控管理表
        '設定預設值
        GetIot = False
        Try
            Dim sSql As String = "SELECT * FROM iot_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.hcho_alert = adoDataSet.Tables("TmpCode").Rows(0)("hcho_alert")
                tBuf.co2_alert = adoDataSet.Tables("TmpCode").Rows(0)("co2_alert")
                tBuf.pm10_alert = adoDataSet.Tables("TmpCode").Rows(0)("pm10_alert")
                tBuf.temperature_alert = adoDataSet.Tables("TmpCode").Rows(0)("temperature_alert")
                tBuf.humidity_alert = adoDataSet.Tables("TmpCode").Rows(0)("humidity_alert")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.hcho_replace = adoDataSet.Tables("TmpCode").Rows(0)("hcho_replace")
                tBuf.co2_replace = adoDataSet.Tables("TmpCode").Rows(0)("co2_replace")
                tBuf.pm10_replace = adoDataSet.Tables("TmpCode").Rows(0)("pm10_replace")
                tBuf.temperature_replace = adoDataSet.Tables("TmpCode").Rows(0)("temperature_replace")
                tBuf.humidity_replace = adoDataSet.Tables("TmpCode").Rows(0)("humidity_replace")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetIot = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetIot = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetIot]" & "Exception:" & ex.Message)
            GetIot = False
        End Try
    End Function
    Public Function GetIot(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sIp_address As String, ByRef tBuf As iot_t) As Boolean '環控管理表
        '設定預設值
        GetIot = False
        Try
            Dim sSql As String = "SELECT * FROM iot_t WHERE ip_address='" & sIp_address & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                tBuf.hcho_alert = adoDataSet.Tables("TmpCode").Rows(0)("hcho_alert")
                tBuf.co2_alert = adoDataSet.Tables("TmpCode").Rows(0)("co2_alert")
                tBuf.pm10_alert = adoDataSet.Tables("TmpCode").Rows(0)("pm10_alert")
                tBuf.temperature_alert = adoDataSet.Tables("TmpCode").Rows(0)("temperature_alert")
                tBuf.humidity_alert = adoDataSet.Tables("TmpCode").Rows(0)("humidity_alert")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.hcho_replace = adoDataSet.Tables("TmpCode").Rows(0)("hcho_replace")
                tBuf.co2_replace = adoDataSet.Tables("TmpCode").Rows(0)("co2_replace")
                tBuf.pm10_replace = adoDataSet.Tables("TmpCode").Rows(0)("pm10_replace")
                tBuf.temperature_replace = adoDataSet.Tables("TmpCode").Rows(0)("temperature_replace")
                tBuf.humidity_replace = adoDataSet.Tables("TmpCode").Rows(0)("humidity_replace")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetIot = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetIot = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetIot]" & "Exception:" & ex.Message)
            GetIot = False
        End Try
    End Function
    Public Function GetRoom(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As room_list_t) As Boolean '房間列表
        '設定預設值
        GetRoom = False
        Try
            Dim sSql As String = "SELECT * FROM room_list_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.room_name = adoDataSet.Tables("TmpCode").Rows(0)("room_name")
                tBuf.room_no = adoDataSet.Tables("TmpCode").Rows(0)("room_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRoom = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRoom = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetRoom]" & "Exception:" & ex.Message)
            GetRoom = False
        End Try
    End Function
    Public Function GetRoom(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sRoom_no As String, ByRef tBuf As room_list_t) As Boolean '房間列表
        '設定預設值
        GetRoom = False
        Try
            Dim sSql As String
            sSql = "SELECT * FROM room_list_t WHERE room_no='" & sRoom_no & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.room_name = adoDataSet.Tables("TmpCode").Rows(0)("room_name")
                tBuf.room_no = adoDataSet.Tables("TmpCode").Rows(0)("room_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRoom = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRoom = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetRoom]" & "Exception:" & ex.Message)
            GetRoom = False
        End Try
    End Function
    Public Function GetRoomLightSet(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As room_light_setting_t) As Boolean '房間列表
        '設定預設值
        GetRoomLightSet = False
        Try
            Dim sSql As String = "SELECT * FROM room_light_setting_t WHERE room_list_no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.light_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("light_setting_no")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.customer_mama_no = adoDataSet.Tables("TmpCode").Rows(0)("customer_mama_no")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRoomLightSet = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRoomLightSet = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetRoomLightSet]" & "Exception:" & ex.Message)
            GetRoomLightSet = False
        End Try
    End Function
    Public Function GetLightSetting(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As light_setting_t) As Boolean '燈號控制設定列表列表
        '設定預設值
        GetLightSetting = False
        Try
            Dim sSql As String = "SELECT * FROM light_setting_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.code = adoDataSet.Tables("TmpCode").Rows(0)("code")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.r = adoDataSet.Tables("TmpCode").Rows(0)("r")
                tBuf.g = adoDataSet.Tables("TmpCode").Rows(0)("g")
                tBuf.b = adoDataSet.Tables("TmpCode").Rows(0)("b")
                tBuf.light_type = adoDataSet.Tables("TmpCode").Rows(0)("light_type")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetLightSetting = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetLightSetting = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetLightSetting]" & "Exception:" & ex.Message)
            GetLightSetting = False
        End Try
    End Function
    Public Function GetLightSetting(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sLightNmae As String, ByRef tBuf As light_setting_t) As Boolean '燈號控制設定列表列表
        '設定預設值
        GetLightSetting = False
        Try
            Dim sSql As String = "SELECT * FROM light_setting_t WHERE name='" & sLightNmae & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.code = adoDataSet.Tables("TmpCode").Rows(0)("code")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.r = adoDataSet.Tables("TmpCode").Rows(0)("r")
                tBuf.g = adoDataSet.Tables("TmpCode").Rows(0)("g")
                tBuf.b = adoDataSet.Tables("TmpCode").Rows(0)("b")
                tBuf.light_type = adoDataSet.Tables("TmpCode").Rows(0)("light_type")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetLightSetting = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetLightSetting = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetLightSetting]" & "Exception:" & ex.Message)
            GetLightSetting = False
        End Try
    End Function
    Public Function GetLightSettingByCode(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nCode As Int32, ByRef tBuf As light_setting_t) As Boolean '燈號控制設定列表列表
        '設定預設值
        GetLightSettingByCode = False
        Try
            Dim sSql As String = "SELECT * FROM light_setting_t WHERE code=" & nCode
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.code = adoDataSet.Tables("TmpCode").Rows(0)("code")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.r = adoDataSet.Tables("TmpCode").Rows(0)("r")
                tBuf.g = adoDataSet.Tables("TmpCode").Rows(0)("g")
                tBuf.b = adoDataSet.Tables("TmpCode").Rows(0)("b")
                tBuf.light_type = adoDataSet.Tables("TmpCode").Rows(0)("light_type")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetLightSettingByCode = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetLightSettingByCode = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetLightSettingByCode]" & "Exception:" & ex.Message)
            GetLightSettingByCode = False
        End Try
    End Function
    Public Function GetCustomerMama(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMama = False
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMama = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMama = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMama]" & "Exception:" & ex.Message)
            GetCustomerMama = False
        End Try
    End Function
    Public Function GetCustomerMama(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sMamaName As String, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMama = False
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE name='" & sMamaName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMama = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMama = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMama]" & "Exception:" & ex.Message)
            GetCustomerMama = False
        End Try
    End Function
    Public Function GetCustomerMamaById(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sMamaId As String, ByVal sCheck_in As String, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMamaById = False
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE id_card_no='" & sMamaId & "' AND check_in_t like '" & sCheck_in & "%'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaById = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaById = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMamaById]" & "Exception:" & ex.Message)
            GetCustomerMamaById = False
        End Try
    End Function
    Public Function GetCustomerMamaByDate(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nRoomlistno As Int32, ByVal sMamaId As String, ByVal sCheck_in As String, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMamaByDate = False
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE room_list_no=" & nRoomlistno & " AND id_card_no='" & sMamaId & "' AND check_in_t <= '" & sCheck_in & "' AND stay_in_a_hotel=1 ORDER BY check_in_t desc "
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByDate = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByDate = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMamaByDate]" & "Exception:" & ex.Message)
            GetCustomerMamaByDate = False
        End Try
    End Function
    Public Function GetCustomerMamaByAPP(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sMamaId As String, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMamaByAPP = False
        Dim sDate As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE id_card_no='" & sMamaId & "' AND check_in_t <= '" & sDate & "' AND check_out_t>='" & sDate & "' ORDER BY check_in_t DESC "
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByAPP = True
            Else
                GetCustomerMamaByAPP = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMamaByAPP]" & "Exception:" & ex.Message)
            GetCustomerMamaByAPP = False
        End Try
    End Function
    Public Function GetCustomerMamaByRoom(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nRoom_list_no As Int32, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMamaByRoom = False
        Dim sDate As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE room_list_no=" & nRoom_list_no & " AND check_in_t <= '" & sDate & "' AND check_out_t>='" & sDate & "' ORDER BY check_in_t DESC "
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByRoom = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByRoom = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMamaByRoom]" & "Exception:" & ex.Message)
            GetCustomerMamaByRoom = False
        End Try
    End Function
    Public Function GetCustomerMamaByIdRoom(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sMamaId As String, ByVal nRoom_list_no As Int32, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMamaByIdRoom = False
        Dim sDate As String = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE id_card_no='" & sMamaId & "' AND room_list_no=" & nRoom_list_no & " AND check_in_t <= '" & sDate & "' AND check_out_t>='" & sDate & "' ORDER BY check_in_t DESC "
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByIdRoom = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByIdRoom = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMamaByIdRoom]" & "Exception:" & ex.Message)
            GetCustomerMamaByIdRoom = False
        End Try
    End Function
    Public Function GetCustomerMamaByRepeat(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sMamaId As String, sCheck_in As String, ByVal sCheck_out As String, ByRef tBuf As customer_mama_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCustomerMamaByRepeat = False
        Try
            Dim sSql As String = "SELECT * FROM customer_mama_t WHERE id_card_no='" & sMamaId & "' AND check_in_t <= '" & sCheck_in & "' AND check_out_t>='" & sCheck_out & "' ORDER BY check_in_t DESC "
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.pregnancy_type = adoDataSet.Tables("TmpCode").Rows(0)("pregnancy_type")
                tBuf.app_url = adoDataSet.Tables("TmpCode").Rows(0)("app_url")
                tBuf.qrcode_url = adoDataSet.Tables("TmpCode").Rows(0)("qrcode_url")
                tBuf.stay_in_a_hotel = adoDataSet.Tables("TmpCode").Rows(0)("stay_in_a_hotel")
                tBuf.change_room_t = adoDataSet.Tables("TmpCode").Rows(0)("change_room_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.authcode = adoDataSet.Tables("TmpCode").Rows(0)("authcode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCustomerMamaByRepeat = True
            Else
                GetCustomerMamaByRepeat = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCustomerMamaByRepeat]" & "Exception:" & ex.Message)
            GetCustomerMamaByRepeat = False
        End Try
    End Function
    Public Function GetCompanion(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sCardNum As String, ByRef tBuf As customer_companion_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCompanion = False
        Try
            Dim sSql As String = "SELECT * FROM customer_companion_t WHERE access_card_no='" & sCardNum & "' AND check_in_t <='" & DateTime.Now.AddDays(1).ToString("yyyy-MM-dd") & "' AND check_out_t>='" & DateTime.Now.ToString("yyyy-MM-dd") & "' ORDER BY no DESC "
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.customer_mama_no = adoDataSet.Tables("TmpCode").Rows(0)("customer_mama_no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.phone = adoDataSet.Tables("TmpCode").Rows(0)("phone")
                tBuf.relationship = adoDataSet.Tables("TmpCode").Rows(0)("relationship")
                tBuf.move_in = adoDataSet.Tables("TmpCode").Rows(0)("move_in")
                tBuf.access_card_no = adoDataSet.Tables("TmpCode").Rows(0)("access_card_no")
                tBuf.access_card_status = adoDataSet.Tables("TmpCode").Rows(0)("access_card_status")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.card_serial_num = adoDataSet.Tables("TmpCode").Rows(0)("card_serial_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCompanion = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCompanion = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCompanion]" & "Exception:" & ex.Message)
            GetCompanion = False
        End Try
    End Function
    Public Function GetCompanion(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sCardNum As String, ByVal sCheckDt As String, ByRef tBuf As customer_companion_t) As Boolean '入住媽媽資料主檔
        '設定預設值
        GetCompanion = False
        Try
            Dim sSql As String = "SELECT * FROM customer_companion_t WHERE access_card_no='" & sCardNum & "' AND check_in_t <='" & sCheckDt & "' AND check_out_t>='" & sCheckDt & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.customer_mama_no = adoDataSet.Tables("TmpCode").Rows(0)("customer_mama_no")
                tBuf.room_list_no = adoDataSet.Tables("TmpCode").Rows(0)("room_list_no")
                tBuf.id_card_no = adoDataSet.Tables("TmpCode").Rows(0)("id_card_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.check_in_t = adoDataSet.Tables("TmpCode").Rows(0)("check_in_t")
                tBuf.check_out_t = adoDataSet.Tables("TmpCode").Rows(0)("check_out_t")
                tBuf.phone = adoDataSet.Tables("TmpCode").Rows(0)("phone")
                tBuf.relationship = adoDataSet.Tables("TmpCode").Rows(0)("relationship")
                tBuf.move_in = adoDataSet.Tables("TmpCode").Rows(0)("move_in")
                tBuf.access_card_no = adoDataSet.Tables("TmpCode").Rows(0)("access_card_no")
                tBuf.access_card_status = adoDataSet.Tables("TmpCode").Rows(0)("access_card_status")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.card_serial_num = adoDataSet.Tables("TmpCode").Rows(0)("card_serial_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCompanion = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCompanion = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCompanion]" & "Exception:" & ex.Message)
            GetCompanion = False
        End Try
    End Function
    Public Function GetBabyData(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nCustomer_mama_no As Int32, ByVal sName As String, ByRef tBuf As customer_baby_t) As Boolean '取得camera 群組
        '設定預設值
        GetBabyData = False
        Try
            Dim sSql As String = "SELECT * FROM customer_baby_t WHERE customer_mama_no =" & nCustomer_mama_no & " AND name ='" & sName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.customer_mama_no = adoDataSet.Tables("TmpCode").Rows(0)("customer_mama_no")
                tBuf.camera_no = adoDataSet.Tables("TmpCode").Rows(0)("camera_no")
                tBuf.name = adoDataSet.Tables("TmpCode").Rows(0)("name")
                tBuf.gender = adoDataSet.Tables("TmpCode").Rows(0)("gender")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetBabyData = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetBabyData = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetBabyData]" & "Exception:" & ex.Message)
            GetBabyData = False
        End Try
    End Function
    Public Function GetCamera_group(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sCamera_group_name As String, ByRef tBuf As camera_group_t) As Boolean '取得camera 群組
        '設定預設值
        GetCamera_group = False
        Try
            Dim sSql As String = "SELECT * FROM camera_group_t WHERE camera_group_name='" & sCamera_group_name & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.camera_group_name = adoDataSet.Tables("TmpCode").Rows(0)("camera_group_name")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera_group = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera_group = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCamera_group]" & "Exception:" & ex.Message)
            GetCamera_group = False
        End Try
    End Function
    Public Function GetCamera_group(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As camera_group_t) As Boolean '取得camera 群組
        '設定預設值
        GetCamera_group = False
        Try
            Dim sSql As String = "SELECT * FROM camera_group_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.camera_group_name = adoDataSet.Tables("TmpCode").Rows(0)("camera_group_name")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera_group = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera_group = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCamera_group]" & "Exception:" & ex.Message)
            GetCamera_group = False
        End Try
    End Function
    Public Function GetCamera(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As camera_t) As Boolean '取得camera 群組
        '設定預設值
        GetCamera = False
        Try
            Dim sSql As String = "SELECT * FROM camera_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.camera_group_no = adoDataSet.Tables("TmpCode").Rows(0)("camera_group_no")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.area_desc = adoDataSet.Tables("TmpCode").Rows(0)("area_desc")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCamera]" & "Exception:" & ex.Message)
            GetCamera = False
        End Try
    End Function
    Public Function GetCamera(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sIp As String, ByRef tBuf As camera_t) As Boolean '取得camera 群組
        '設定預設值
        GetCamera = False
        Try
            Dim sSql As String = "SELECT * FROM camera_t WHERE ip_address='" & sIp & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.camera_group_no = adoDataSet.Tables("TmpCode").Rows(0)("camera_group_no")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.area_desc = adoDataSet.Tables("TmpCode").Rows(0)("area_desc")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCamera]" & "Exception:" & ex.Message)
            GetCamera = False
        End Try
    End Function
    Public Function GetCamera(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sType As String, ByVal sName As String, ByRef tBuf As camera_t) As Boolean '取得camera 群組
        '設定預設值
        GetCamera = False
        Try
            Dim sSql As String = "SELECT * FROM camera_t WHERE camera_group_no=4 and area_desc='" & sName & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.default_setting_no = adoDataSet.Tables("TmpCode").Rows(0)("default_setting_no")
                tBuf.camera_group_no = adoDataSet.Tables("TmpCode").Rows(0)("camera_group_no")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.area_desc = adoDataSet.Tables("TmpCode").Rows(0)("area_desc")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.modify_t = adoDataSet.Tables("TmpCode").Rows(0)("modify_t")
                tBuf.ip_address = adoDataSet.Tables("TmpCode").Rows(0)("ip_address")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCamera]" & "Exception:" & ex.Message)
            GetCamera = False
        End Try
    End Function
    Public Function GetCamera_groupLike(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sCamera_group_name As String, ByRef tBuf As camera_group_t) As Boolean '取得camera 群組
        '設定預設值
        GetCamera_groupLike = False
        Try
            Dim sSql As String = "SELECT * FROM camera_group_t WHERE camera_group_name like '%" & sCamera_group_name & "%'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.camera_group_name = adoDataSet.Tables("TmpCode").Rows(0)("camera_group_name")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera_groupLike = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetCamera_groupLike = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetCamera_groupLike]" & "Exception:" & ex.Message)
            GetCamera_groupLike = False
        End Try
    End Function
    Public Function GetRtsp(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sIp As String, ByRef tBuf As room_rtsp_t) As Boolean '取得camera 群組
        '設定預設值
        GetRtsp = False
        Try
            Dim sSql As String = "SELECT * FROM room_rtsp_t WHERE camip='" & sIp & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_no = adoDataSet.Tables("TmpCode").Rows(0)("room_no")
                tBuf.rtsp_url = adoDataSet.Tables("TmpCode").Rows(0)("rtsp_url")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.camip = adoDataSet.Tables("TmpCode").Rows(0)("camip")
                tBuf.camws = adoDataSet.Tables("TmpCode").Rows(0)("camws")
                tBuf.aescode = adoDataSet.Tables("TmpCode").Rows(0)("aescode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRtsp = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetRtsp = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetRtsp]" & "Exception:" & ex.Message)
            GetRtsp = False
        End Try
    End Function
    Public Function GetTest(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sIp As String, ByRef tBuf As room_rtsp_t) As Boolean '取得camera 群組
        '設定預設值
        GetTest = False
        Try
            Dim sSql As String = "SELECT * FROM room_rtsp_t WHERE camip='" & sIp & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.room_no = adoDataSet.Tables("TmpCode").Rows(0)("room_no")
                tBuf.rtsp_url = adoDataSet.Tables("TmpCode").Rows(0)("rtsp_url")
                tBuf.status = adoDataSet.Tables("TmpCode").Rows(0)("status")
                tBuf.camip = adoDataSet.Tables("TmpCode").Rows(0)("camip")
                tBuf.camws = adoDataSet.Tables("TmpCode").Rows(0)("camws")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetTest = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetTest = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetRtsp]" & "Exception:" & ex.Message)
            GetTest = False
        End Try
    End Function
    Public Function GetMaterial(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As material_t) As Boolean '取得素材檔
        '設定預設值
        GetMaterial = False
        Try
            Dim sSql As String = "SELECT * FROM material_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.title_name = adoDataSet.Tables("TmpCode").Rows(0)("title_name")
                tBuf.material_type = adoDataSet.Tables("TmpCode").Rows(0)("material_type")
                tBuf.sec_of_time = adoDataSet.Tables("TmpCode").Rows(0)("sec_of_time")
                tBuf.filename = adoDataSet.Tables("TmpCode").Rows(0)("filename")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.mod_t = adoDataSet.Tables("TmpCode").Rows(0)("mod_t")
                tBuf.del_t = adoDataSet.Tables("TmpCode").Rows(0)("del_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetMaterial = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetMaterial = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetMaterial]" & "Exception:" & ex.Message)
            GetMaterial = False
        End Try
    End Function
    Public Function GetMaterial(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sTitle As String, ByRef tBuf As material_t) As Boolean '取得素材檔
        '設定預設值
        GetMaterial = False
        Try
            Dim sSql As String = "SELECT * FROM material_t WHERE title_name='" & sTitle & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.title_name = adoDataSet.Tables("TmpCode").Rows(0)("title_name")
                tBuf.material_type = adoDataSet.Tables("TmpCode").Rows(0)("material_type")
                tBuf.sec_of_time = adoDataSet.Tables("TmpCode").Rows(0)("sec_of_time")
                tBuf.filename = adoDataSet.Tables("TmpCode").Rows(0)("filename")
                tBuf.created_t = adoDataSet.Tables("TmpCode").Rows(0)("created_t")
                tBuf.mod_t = adoDataSet.Tables("TmpCode").Rows(0)("mod_t")
                tBuf.del_t = adoDataSet.Tables("TmpCode").Rows(0)("del_t")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetMaterial = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetMaterial = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetMaterial]" & "Exception:" & ex.Message)
            GetMaterial = False
        End Try
    End Function
    Public Function GetUpdate_info(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As update_info_t) As Boolean '取得更新發佈資訊表
        '設定預設值
        GetUpdate_info = False
        Try
            Dim sSql As String = ""
            sSql = "SELECT * FROM update_info_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.update_date = adoDataSet.Tables("TmpCode").Rows(0)("update_date")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.iot_no = adoDataSet.Tables("TmpCode").Rows(0)("iot_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetUpdate_info = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetUpdate_info = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetUpdate_info]" & "Exception:" & ex.Message)
            GetUpdate_info = False
        End Try
    End Function
    Public Function GetUpdate_info(ByVal sDbCon As MySqlConnector.MySqlConnection, ByRef tBuf As update_info_t) As Boolean '取得更新發佈資訊表
        '設定預設值
        GetUpdate_info = False
        Try
            Dim sSql As String = ""
            sSql = "SELECT * FROM update_info_t ORDER BY update_date DESC Limit 1"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.update_date = adoDataSet.Tables("TmpCode").Rows(0)("update_date")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.iot_no = adoDataSet.Tables("TmpCode").Rows(0)("iot_no")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetUpdate_info = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetUpdate_info = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetUpdate_info]" & "Exception:" & ex.Message)
            GetUpdate_info = False
        End Try
    End Function
    Public Function GetEditUpdate_info(ByVal sDbCon As MySqlConnector.MySqlConnection, ByRef tBuf As update_info_edit_t) As Boolean '取得更新發佈資訊表
        '設定預設值
        GetEditUpdate_info = False
        Try
            Dim sSql As String = ""
            sSql = "SELECT * FROM update_info_edit_t ORDER BY update_date DESC Limit 1"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.update_date = adoDataSet.Tables("TmpCode").Rows(0)("update_date")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.iot_no = adoDataSet.Tables("TmpCode").Rows(0)("iot_no")
                tBuf.update_state = adoDataSet.Tables("TmpCode").Rows(0)("update_state")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEditUpdate_info = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEditUpdate_info = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetEditUpdate_info]" & "Exception:" & ex.Message)
            GetEditUpdate_info = False
        End Try
    End Function
    Public Function GetEditUpdate_info(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nIndex As Int32, ByRef tBuf As update_info_edit_t) As Boolean '取得更新發佈資訊表
        '設定預設值
        GetEditUpdate_info = False
        Try
            Dim sSql As String = ""
            sSql = "SELECT * FROM update_info_edit_t WHERE no=" & nIndex
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.update_date = adoDataSet.Tables("TmpCode").Rows(0)("update_date")
                tBuf.employee_num = adoDataSet.Tables("TmpCode").Rows(0)("employee_num")
                tBuf.iot_no = adoDataSet.Tables("TmpCode").Rows(0)("iot_no")
                tBuf.update_state = adoDataSet.Tables("TmpCode").Rows(0)("update_state")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEditUpdate_info = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetEditUpdate_info = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetEditUpdate_info]" & "Exception:" & ex.Message)
            GetEditUpdate_info = False
        End Try
    End Function
    Public Function GetNowplayInfo(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal nNowplayno As Int32, ByVal nPlaymode As Int32, ByRef tBuf As now_play_info_t) As Boolean '取得目前播放清單
        '設定預設值
        GetNowplayInfo = False
        Try
            Dim sSql As String = ""
            sSql = "SELECT * FROM now_play_info_t WHERE nowplayno=" & nNowplayno & " AND playmode=" & nPlaymode
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.nowplayno = adoDataSet.Tables("TmpCode").Rows(0)("nowplayno")
                tBuf.playmode = adoDataSet.Tables("TmpCode").Rows(0)("playmode")
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetNowplayInfo = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetNowplayInfo = False
            End If
        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetNowplayInfo]" & "Exception:" & ex.Message)
            GetNowplayInfo = False
        End Try
    End Function
    Public Function GetMessagecode(ByVal sDbCon As MySqlConnector.MySqlConnection, ByVal sMessagecode As String, ByRef tBuf As messagecode_t) As Boolean '取得錯誤訊息
        '設定預設值
        GetMessagecode = False
        Try
            Dim sSql As String = "SELECT * FROM messagecode_t WHERE messagecode = '" & sMessagecode & "'"
            Dim adoAdapter As New MySqlConnector.MySqlDataAdapter(sSql, sDbCon)
            Dim adoDataSet As New DataSet
            adoAdapter.Fill(adoDataSet, "TmpCode")
            If adoDataSet.Tables("TmpCode").Rows.Count > 0 Then
                tBuf.no = adoDataSet.Tables("TmpCode").Rows(0)("no")
                tBuf.messagecode = adoDataSet.Tables("TmpCode").Rows(0)("messagecode")
                tBuf.messagename = adoDataSet.Tables("TmpCode").Rows(0)("messagename")

                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetMessagecode = True
            Else
                adoDataSet.Dispose()
                adoAdapter.Dispose()
                adoDataSet = Nothing
                adoAdapter = Nothing
                GetMessagecode = False
            End If

        Catch ex As Exception
            Call WriteLogFile("D:\Log4Api\", "[GetMessagecode]" & "Exception:" & ex.Message)
            GetMessagecode = False
        End Try
    End Function
End Module

